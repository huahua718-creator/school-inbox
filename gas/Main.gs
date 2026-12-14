// LIFF 使用 POST 傳送 ID token，避免憑證進入 URL、瀏覽器歷史與連線紀錄。
const MAX_FILE_BYTES = 15 * 1024 * 1024;
const OTHER_TASK_ID = 'OTHER';
const OTHER_TASK_NAME = '其他／臨時檔案（由 AI 自動歸檔）';
const OFFICE_TYPES = {
  doc: 'application/msword',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  xls: 'application/vnd.ms-excel',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  pdf: 'application/pdf'
};
const IMAGE_TYPES = {
  jpg: 'image/jpeg', jpeg: 'image/jpeg', png: 'image/png', gif: 'image/gif', webp: 'image/webp',
  heic: 'image/heic', heif: 'image/heif', avif: 'image/avif', bmp: 'image/bmp',
  tif: 'image/tiff', tiff: 'image/tiff', ico: 'image/x-icon', jfif: 'image/jpeg', dng: 'image/x-adobe-dng'
};
class PublicError extends Error {}

function doGet() {
  return json_({ status: 'success', service: 'coordinator-file-helper-per-subject-sheets' });
}

function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents;
    if (!raw || raw.length > MAX_FILE_BYTES * 4 / 3 + 8192) throw new PublicError('請求大小不符。');
    let body;
    try { body = JSON.parse(raw); } catch (_) { throw new PublicError('無法讀取請求。'); }
    if (!body || !['init', 'upload'].includes(body.action)) throw new PublicError('不支援的操作。');
    const line = verifyLine_(body.idToken);
    const result = body.action === 'init' ? init_(line) : upload_(line, body);
    return json_(Object.assign({ status: 'success' }, result));
  } catch (error) {
    if (!(error instanceof PublicError)) console.error(error.message);
    return json_({ status: 'error', message: error instanceof PublicError ?
      error.message : '收件服務暫時無法完成操作，請稍後重試或聯絡召集人。' });
  }
}

function json_(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}

function verifyLine_(token) {
  if (typeof token !== 'string' || !token || token.length > 4000) {
    throw new PublicError('請重新開啟收件頁，完成 LINE 登入。');
  }
  const clientId = property_('LINE_LOGIN_CHANNEL_ID');
  const reply = UrlFetchApp.fetch('https://api.line.me/oauth2/v2.1/verify', {
    method: 'post', payload: { id_token: token, client_id: clientId }, muteHttpExceptions: true
  });
  if (reply.getResponseCode() >= 500 || reply.getResponseCode() === 429) {
    throw new Error('LINE 身分驗證暫時無法使用。');
  }
  if (reply.getResponseCode() !== 200) throw new PublicError('LINE 登入已失效，請重新開啟收件頁。');
  const line = JSON.parse(reply.getContentText());
  if (String(line.aud) !== clientId || !/^U[a-f0-9]{32}$/.test(line.sub || '')) {
    throw new PublicError('LINE 身分驗證失敗。');
  }
  return line;
}

function tasksForSubjectTeacher_(subject, teacher, subOpenTasks) {
  return subOpenTasks
    .filter(task => task.task_id !== OTHER_TASK_ID && isTeacherEligibleForTask_(teacher, task))
    .map(task => ({
      taskKey: subject.subject_id + '::' + task.task_id,
      taskId: task.task_id,
      taskName: task.task_name,
      subjectId: subject.subject_id,
      subjectName: subject.subject_name,
      teacherId: teacher.teacher_id,
      deadline: date_(task.deadline)
    }));
}

function init_(line) {
  const master = masterDb_();
  const masterCfg = masterConfig_(master);
  const subjects = activeSubjects_(master);
  const boundSubjects = [];
  const boundTasks = [];
  const unboundList = [];
  let boundTeacherName = '';
  let boundTeacherId = '';

  subjects.forEach(subject => {
    if (!subject.spreadsheet_id) return;
    let subDb;
    try {
      subDb = subjectDb_(subject);
    } catch (error) {
      console.warn('init 略過無法開啟之科別試算表 %s：%s', subject.subject_id, error.message);
      return;
    }
    const teachers = activeTeachers_(subDb);
    const open = openTasks_(subDb);
    const bound = teachers.find(row => row.line_user_id === line.sub);
    if (bound) {
      if (!boundTeacherName) {
        boundTeacherName = bound.name;
        boundTeacherId = bound.teacher_id;
      }
      boundSubjects.push({
        subjectId: subject.subject_id,
        subjectName: subject.subject_name,
        teacherId: bound.teacher_id
      });
      tasksForSubjectTeacher_(subject, bound, open).forEach(t => boundTasks.push(t));
    } else {
      teachers.filter(row => !row.line_user_id).forEach(row => {
        const tTasks = tasksForSubjectTeacher_(subject, row, open);
        tTasks.push({
          taskKey: 'OTHER',
          taskId: OTHER_TASK_ID,
          taskName: OTHER_TASK_NAME,
          subjectId: subject.subject_id,
          subjectName: subject.subject_name,
          teacherId: row.teacher_id,
          deadline: ''
        });
        unboundList.push({
          key: subject.subject_id + '::' + row.teacher_id,
          id: row.teacher_id,
          subjectId: subject.subject_id,
          subjectName: subject.subject_name,
          name: row.name,
          group: subject.subject_name + (row.group ? '・' + row.group : ''),
          subjects: [{ subjectId: subject.subject_id, subjectName: subject.subject_name, teacherId: row.teacher_id }],
          openTasks: tTasks
        });
      });
    }
  });

  if (boundSubjects.length > 0) {
    boundTasks.push({
      taskKey: 'OTHER',
      taskId: OTHER_TASK_ID,
      taskName: OTHER_TASK_NAME,
      subjectId: boundSubjects.length === 1 ? boundSubjects[0].subjectId : '',
      subjectName: boundSubjects.length === 1 ? boundSubjects[0].subjectName : '',
      teacherId: boundSubjects.length === 1 ? boundSubjects[0].teacherId : '',
      deadline: ''
    });
    return {
      teacherId: boundTeacherId,
      teacherName: boundTeacherName,
      displayName: line.name || '',
      isBound: true,
      requiresBindCode: bool_(masterCfg.REQUIRE_BIND_CODE),
      subjects: boundSubjects,
      teacherList: [],
      openTasks: boundTasks
    };
  }

  return {
    teacherId: '',
    teacherName: '',
    displayName: line.name || '',
    isBound: false,
    requiresBindCode: bool_(masterCfg.REQUIRE_BIND_CODE),
    subjects: [],
    teacherList: unboundList,
    openTasks: []
  };
}

function teacherForUpload_(subDb, masterCfg, userId, body) {
  const roster = activeTeachers_(subDb);
  const bound = roster.find(row => row.line_user_id === userId);
  const requestedId = String(body.teacherId || '').trim();
  const matching = roster.filter(row => row.teacher_id === requestedId);
  const teacher = bound || (matching.length === 1 ? matching[0] : null);
  if (!teacher || !teacher.teacher_id || !teacher.name ||
      (teacher.line_user_id && teacher.line_user_id !== userId)) {
    throw new PublicError('您不在此科別的在職教師名單中，或身分尚未綁定，請聯絡召集人。');
  }
  if (!bound) {
    const cell = sheet_(subDb, '教師名單').getRange(teacher.rowNumber, 3);
    if (bool_(masterCfg.REQUIRE_BIND_CODE)) {
      const code = String(body.bindCode || '').trim().toUpperCase();
      if (!/^[A-F0-9]{16}$/.test(code) || cell.getNote() !== hash_(code)) {
        throw new PublicError('首次綁定碼不符，請向該科召集人確認。');
      }
    }
    teacher.bindingCell = cell;
  }
  return teacher;
}

function fileStem_(value, max) {
  return Array.from(String(value || '').replace(/[\u0000-\u001f\u007f/\\:*?"<>|]/g, '_')
    .trim().replace(/^\.+|[. ]+$/g, '')).slice(0, max).join('');
}

function fileData_(body) {
  const ext = String(body.fileExtension || '').toLowerCase();
  const stem = fileStem_(body.customFileName, 100);
  const mime = (Object.prototype.hasOwnProperty.call(OFFICE_TYPES, ext) && OFFICE_TYPES[ext]) ||
    (Object.prototype.hasOwnProperty.call(IMAGE_TYPES, ext) && IMAGE_TYPES[ext]);
  if (!mime || !stem) throw new PublicError('請確認檔案格式並填寫檔名。');
  const base64 = body.base64Data;
  if (typeof base64 !== 'string' || !base64 || base64.length > MAX_FILE_BYTES * 4 / 3 ||
      base64.length % 4 || /[^A-Za-z0-9+/=]/.test(base64) || /=/.test(base64.slice(0, -2))) {
    throw new PublicError('檔案資料不符，單檔須在 15 MB 以內。');
  }
  let bytes;
  try { bytes = Utilities.base64Decode(base64); } catch (_) { throw new PublicError('無法讀取檔案資料。'); }
  if (!bytes.length || bytes.length > MAX_FILE_BYTES) throw new PublicError('檔案不可空白或超過 15 MB。');
  const original = String(body.originalFileName || '').replace(/[\u0000-\u001f\u007f]/g, '').slice(0, 255);
  return { mime, ext, stem, bytes, original: original || stem + '.' + ext };
}

function upload_(line, body) {
  if (typeof body.uploadId !== 'string' || !/^[a-f0-9-]{36}$/i.test(body.uploadId)) {
    throw new PublicError('請重新選取檔案。');
  }
  const subjectId = String(body.subjectId || '').trim().toUpperCase();
  if (!subjectId) {
    throw new PublicError('請選擇送件科別或收件項目。');
  }
  const requestKey = hash_(line.sub + ':' + subjectId + ':' + body.uploadId);
  const fileData = fileData_(body);

  return withLock_(() => {
    const master = masterDb_();
    const masterCfg = masterConfig_(master);
    const subject = subjectMap_(master).get(subjectId);
    if (!subject) throw new PublicError('找不到對應的啟用科別，請聯絡管理者。');

    const subDb = subjectDb_(subject);
    const subCfg = subjectConfig_(subDb, masterCfg);
    const submissions = sheet_(subDb, '收件紀錄');
    const colCount = SUBJECT_SCHEMA['收件紀錄'].length;
    const count = submissions.getLastRow() - 1;

    // 冪等重試：若先前同一筆 uploadId 已寫入收據（第 7 欄 file_id 備註），直接回傳原收據不重複建檔。
    if (count > 0) {
      const notes = submissions.getRange(2, 7, count, 1).getNotes();
      const previous = notes.findIndex(row => row[0] === requestKey);
      if (previous !== -1) {
        const record = submissions.getRange(previous + 2, 1, 1, colCount).getValues()[0];
        if (record[6]) return receipt_(record, subject);
      }
    }

    const teacher = teacherForUpload_(subDb, masterCfg, line.sub, body);
    const other = body.taskId === OTHER_TASK_ID;
    let task = null;
    let folderName = '';

    if (other) {
      folderName = subCfg.INBOX_FOLDER_NAME;
      if (!folderName) throw new PublicError('尚未設定待整理資料夾名稱，請聯絡召集人。');
    } else {
      task = openTasks_(subDb).find(row => row.task_id === String(body.taskId || '').trim());
      if (!task) throw new PublicError('此項目已關閉或不存在，請重新開啟收件頁。');
      if (!isTeacherEligibleForTask_(teacher, task)) {
        throw new PublicError('您不在此項目的應繳名單內，無法上傳。');
      }
      folderName = task.target_folder_name;
      if (!folderName || folderName === subCfg.INBOX_FOLDER_NAME) {
        throw new PublicError('此項目的歸檔位置尚未設定，請聯絡召集人。');
      }
    }

    const rootFolder = subjectRootFolder_(subCfg, subject.subject_name);
    let folder;
    try {
      folder = child_(rootFolder, folderName, true);
    } catch (e) {
      throw new PublicError('無法建立或存取本科目標資料夾，請聯絡召集人確認權限。');
    }

    const now = new Date();
    const prefix = (other ? [] : [fileStem_(task.task_name, 65)]).concat(fileStem_(teacher.name, 45), fileData.stem).join('_');
    const ext = '.' + fileData.ext;
    const repeated = rows_(subDb, '收件紀錄', SUBJECT_SCHEMA).some(row =>
      String(row.teacher_id) === teacher.teacher_id &&
      String(row.task_id) === body.taskId
    );
    const stamp = Utilities.formatDate(now, TZ, 'HHmm');
    let candidate = repeated || folder.getFilesByName(prefix + ext).hasNext() ? prefix + '_' + stamp : prefix;
    let suffix = 2;
    const base = candidate;
    while (folder.getFilesByName(candidate + ext).hasNext()) candidate = base + '_' + suffix++;
    const savedName = candidate + ext;

    const destination = submissions.getLastRow() + 1;
    ensureRows_(submissions, destination);
    const receiptCell = submissions.getRange(destination, 7);
    let storedFile;
    let committed = false;

    try {
      receiptCell.setNote(requestKey);
      storedFile = folder.createFile(Utilities.newBlob(fileData.bytes, fileData.mime, savedName));
      const record = [
        now,
        teacher.teacher_id,
        teacher.name,
        body.taskId,
        fileData.original,
        savedName,
        storedFile.getId(),
        storedFile.getUrl(),
        other ? 'PENDING_AI' : 'SORTED',
        folderName,
        folder.getId()
      ];
      if (teacher.bindingCell) teacher.bindingCell.setValue(line.sub);
      submissions.getRange(destination, 1, 1, record.length).setValues([record.map(literal_)]);
      SpreadsheetApp.flush();
      committed = true;
      if (teacher.bindingCell) teacher.bindingCell.clearNote();
      return receipt_(record, subject);
    } catch (error) {
      if (committed || (storedFile && receiptCell.getValue() === storedFile.getId())) {
        return receipt_(submissions.getRange(destination, 1, 1, colCount).getValues()[0], subject);
      }
      if (storedFile) {
        try { storedFile.setTrashed(true); } catch (_) {}
      }
      if (teacher.bindingCell) teacher.bindingCell.clearContent();
      receiptCell.clearNote();
      SpreadsheetApp.flush();
      if (error instanceof PublicError) throw error;
      throw new PublicError('寫入科別資料夾或收件紀錄失敗，請聯絡召集人確認資料夾權限。');
    }
  });
}

function receipt_(row, subject) {
  return {
    subjectId: subject.subject_id,
    subjectName: subject.subject_name,
    savedFileName: String(row[5]),
    fileUrl: String(row[7]),
    folderName: String(row[9]),
    driveFolderId: String(row[10] || ''),
    sortStatus: String(row[8]),
    uploadedAt: Utilities.formatDate(new Date(row[0]), TZ, 'yyyy-MM-dd HH:mm:ss')
  };
}
