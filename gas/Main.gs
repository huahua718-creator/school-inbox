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
  return json_({ status: 'success', service: 'coordinator-file-helper-multi-subject' });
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

function teacherSubjects_(teacher, subjectsById) {
  return (teacher.subject_ids || [])
    .filter(sid => subjectsById.has(sid))
    .map(sid => ({
      subjectId: sid,
      subjectName: subjectsById.get(sid).subject_name
    }));
}

function tasksForTeacher_(teacher, allOpenTasks, subjectsById) {
  const subjects = teacherSubjects_(teacher, subjectsById);
  const eligible = allOpenTasks
    .filter(task => task.task_id !== OTHER_TASK_ID && isTeacherEligibleForTask_(teacher, task, subjectsById))
    .map(task => ({
      taskId: task.task_id,
      taskName: task.task_name,
      subjectId: task.subject_id,
      subjectName: subjectsById.get(task.subject_id).subject_name,
      deadline: date_(task.deadline)
    }));
  if (subjects.length > 0) {
    eligible.push({
      taskId: OTHER_TASK_ID,
      taskName: OTHER_TASK_NAME,
      subjectId: subjects.length === 1 ? subjects[0].subjectId : '',
      subjectName: subjects.length === 1 ? subjects[0].subjectName : '',
      deadline: ''
    });
  }
  return eligible;
}

function init_(line) {
  const db = db_();
  const subjectsById = subjectMap_(db);
  const teachers = activeTeachers_(db);
  const allOpenTasks = openTasks_(db);
  const bound = teachers.find(row => row.line_user_id === line.sub);

  if (bound) {
    const mySubjects = teacherSubjects_(bound, subjectsById);
    return {
      teacherId: bound.teacher_id,
      teacherName: bound.name,
      displayName: line.name || '',
      isBound: true,
      requiresBindCode: bool_(config_(db).REQUIRE_BIND_CODE),
      subjects: mySubjects,
      teacherList: [],
      openTasks: tasksForTeacher_(bound, allOpenTasks, subjectsById)
    };
  }

  // 尚未綁定：列出可綁定教師及其各別所屬科別與可繳項目，方便選擇後立即顯示對應項目
  const unboundList = teachers
    .filter(row => !row.line_user_id)
    .map(row => {
      const subs = teacherSubjects_(row, subjectsById);
      return {
        id: row.teacher_id,
        name: row.name,
        group: subs.map(s => s.subjectName).join('、') || String(row.group || ''),
        subjects: subs,
        openTasks: tasksForTeacher_(row, allOpenTasks, subjectsById)
      };
    });

  return {
    teacherId: '',
    teacherName: '',
    displayName: line.name || '',
    isBound: false,
    requiresBindCode: bool_(config_(db).REQUIRE_BIND_CODE),
    subjects: [],
    teacherList: unboundList,
    openTasks: []
  };
}

function teacherForUpload_(db, cfg, userId, body) {
  const roster = activeTeachers_(db);
  const bound = roster.find(row => row.line_user_id === userId);
  const requestedId = String(body.teacherId || '').trim();
  const matching = roster.filter(row => row.teacher_id === requestedId);
  const teacher = bound || (matching.length === 1 ? matching[0] : null);
  if (!teacher || !teacher.teacher_id || !teacher.name ||
      (teacher.line_user_id && teacher.line_user_id !== userId)) {
    throw new PublicError('目前無法使用此教師身分，請重新開啟收件頁或聯絡召集人。');
  }
  if (!bound) {
    const cell = sheet_(db, '教師名單').getRange(teacher.rowNumber, 3);
    if (bool_(cfg.REQUIRE_BIND_CODE)) {
      const code = String(body.bindCode || '').trim().toUpperCase();
      if (!/^[A-F0-9]{16}$/.test(code) || cell.getNote() !== hash_(code)) {
        throw new PublicError('首次綁定碼不符，請向召集人確認。');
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
  const requestKey = hash_(line.sub + ':' + body.uploadId);
  const fileData = fileData_(body);

  return withLock_(() => {
    const db = db_();
    const cfg = config_(db);
    const subjectsById = subjectMap_(db);
    const submissions = sheet_(db, '收件紀錄');
    const colCount = SCHEMA['收件紀錄'].length;
    const count = submissions.getLastRow() - 1;

    // 冪等重試：若先前同一筆 uploadId 已寫入收據，直接回傳原收據不重複建檔。
    if (count > 0) {
      const notes = submissions.getRange(2, 8, count, 1).getNotes();
      const previous = notes.findIndex(row => row[0] === requestKey);
      if (previous !== -1) {
        const record = submissions.getRange(previous + 2, 1, 1, colCount).getValues()[0];
        if (record[7]) return receipt_(record, subjectsById);
      }
    }

    const teacher = teacherForUpload_(db, cfg, line.sub, body);
    const mySubjects = teacherSubjects_(teacher, subjectsById);
    if (!mySubjects.length) {
      throw new PublicError('您尚未設定可繳交的科別，請聯絡召集人。');
    }

    const other = body.taskId === OTHER_TASK_ID;
    let subjectId = '';
    let task = null;
    let folderName = '';

    if (other) {
      const requestedSubject = String(body.subjectId || '').trim().toUpperCase();
      if (mySubjects.length === 1) {
        subjectId = mySubjects[0].subjectId;
      } else {
        if (!requestedSubject || !mySubjects.some(s => s.subjectId === requestedSubject)) {
          throw new PublicError('跨科教師上傳其他檔案時，請選擇您所屬的送件科別。');
        }
        subjectId = requestedSubject;
      }
      folderName = cfg.INBOX_FOLDER_NAME;
      if (!folderName) throw new PublicError('尚未設定待整理資料夾名稱，請聯絡召集人。');
    } else {
      task = openTasks_(db).find(row => row.task_id === String(body.taskId || '').trim());
      if (!task) throw new PublicError('此項目已關閉或不存在，請重新開啟收件頁。');
      if (!isTeacherEligibleForTask_(teacher, task, subjectsById)) {
        throw new PublicError('您不在此項目的應繳名單或所屬科別內，無法上傳。');
      }
      subjectId = task.subject_id;
      folderName = task.target_folder_name;
      if (!folderName || folderName === cfg.INBOX_FOLDER_NAME) {
        throw new PublicError('此項目的歸檔位置尚未設定，請聯絡召集人。');
      }
    }

    const subject = subjectsById.get(subjectId);
    if (!subject) throw new PublicError('找不到對應的啟用科別設定，請聯絡召集人。');

    const rootFolder = subjectRootFolder_(subject);
    let folder;
    try {
      folder = child_(rootFolder, folderName, true);
    } catch (e) {
      throw new PublicError('無法建立或存取本科目標資料夾，請聯絡召集人確認權限。');
    }

    const now = new Date();
    const prefix = (other ? [] : [fileStem_(task.task_name, 65)]).concat(fileStem_(teacher.name, 45), fileData.stem).join('_');
    const ext = '.' + fileData.ext;
    const repeated = rows_(db, '收件紀錄').some(row =>
      String(row.subject_id).toUpperCase() === subjectId &&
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
    const receiptCell = submissions.getRange(destination, 8);
    let storedFile;
    let committed = false;

    try {
      receiptCell.setNote(requestKey);
      storedFile = folder.createFile(Utilities.newBlob(fileData.bytes, fileData.mime, savedName));
      const record = [
        now,
        subjectId,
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
      return receipt_(record, subjectsById);
    } catch (error) {
      if (committed || (storedFile && receiptCell.getValue() === storedFile.getId())) {
        return receipt_(submissions.getRange(destination, 1, 1, colCount).getValues()[0], subjectsById);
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

function receipt_(row, subjectsById) {
  const sid = String(row[1] || '').toUpperCase();
  const sub = subjectsById && subjectsById.get(sid);
  return {
    subjectId: sid,
    subjectName: sub ? sub.subject_name : sid,
    savedFileName: String(row[6]),
    fileUrl: String(row[8]),
    folderName: String(row[10]),
    driveFolderId: String(row[11] || ''),
    sortStatus: String(row[9]),
    uploadedAt: Utilities.formatDate(new Date(row[0]), TZ, 'yyyy-MM-dd HH:mm:ss')
  };
}
