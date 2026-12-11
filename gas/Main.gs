// LIFF 使用 POST 傳送 ID token，避免憑證進入 URL、瀏覽器歷史與連線紀錄。
const MAX_FILE_BYTES = 15 * 1024 * 1024;
const OTHER_TASK = { taskId: 'OTHER', taskName: '其他／臨時檔案（由 AI 自動歸檔）', deadline: '' };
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
  return json_({ status: 'success', service: 'coordinator-file-helper' });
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

function init_(line) {
  const db = db_();
  const teachers = activeTeachers_(db);
  const bound = teachers.find(row => row.line_user_id === line.sub);
  return {
    teacherId: bound ? String(bound.teacher_id) : '',
    teacherName: bound ? String(bound.name) : '',
    displayName: line.name || '',
    isBound: Boolean(bound),
    requiresBindCode: bool_(config_(db).REQUIRE_BIND_CODE),
    teacherList: bound ? [] : teachers.filter(row => !row.line_user_id)
      .map(row => ({ id: String(row.teacher_id), name: String(row.name), group: String(row.group || '') })),
    openTasks: openTasks_(db).filter(row => row.task_id !== OTHER_TASK.taskId)
      .map(row => ({ taskId: String(row.task_id), taskName: String(row.task_name), deadline: date_(row.deadline) }))
      .concat(OTHER_TASK)
  };
}

function teacherForUpload_(db, cfg, userId, body) {
  const roster = rows_(db, '教師名單');
  const bound = roster.find(row => row.line_user_id === userId);
  const matching = roster.filter(row => String(row.teacher_id) === body.teacherId);
  const teacher = bound || (matching.length === 1 ? matching[0] : null);
  if (!teacher || !teacher.teacher_id || !teacher.name || !bool_(teacher.active) ||
      (teacher.line_user_id && teacher.line_user_id !== userId)) {
    throw new PublicError('目前無法使用此教師身分，請重新開啟收件頁或聯絡召集人。');
  }
  if (roster.filter(row => row.name === teacher.name && bool_(row.active)).length > 1) {
    throw new PublicError('名單中有同名教師，請聯絡召集人調整顯示姓名。');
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
    const submissions = sheet_(db, '收件紀錄');
    const count = submissions.getLastRow() - 1;
    // 重試同一筆請求時，若先前已寫入收據，直接回傳該收據。
    if (count > 0) {
      const notes = submissions.getRange(2, 6, count, 1).getNotes();
      const previous = notes.findIndex(row => row[0] === requestKey);
      if (previous !== -1) {
        const record = submissions.getRange(previous + 2, 1, 1, 9).getValues()[0];
        if (record[5]) return receipt_(record);
      }
    }
    const teacher = teacherForUpload_(db, cfg, line.sub, body);
    const other = body.taskId === OTHER_TASK.taskId;
    const task = other ? OTHER_TASK : openTasks_(db).find(row => String(row.task_id) === body.taskId);
    if (!task) throw new PublicError('此項目已關閉或不存在，請重新開啟收件頁。');
    const folderName = other ? cfg.INBOX_FOLDER_NAME : String(task.target_folder_name).trim();
    if (!folderName || (!other && folderName === cfg.INBOX_FOLDER_NAME)) {
      throw new PublicError('此項目的歸檔位置尚未設定，請聯絡召集人。');
    }
    const folder = child_(root_(cfg), folderName, true);
    const now = new Date();
    const prefix = (other ? [] : [fileStem_(task.task_name, 65)]).concat(fileStem_(teacher.name, 45), fileData.stem).join('_');
    const ext = '.' + fileData.ext;
    const repeated = rows_(db, '收件紀錄').some(row => row.teacher_name === teacher.name && row.task_id === body.taskId);
    const stamp = Utilities.formatDate(now, TZ, 'HHmm');
    let candidate = repeated || folder.getFilesByName(prefix + ext).hasNext() ? prefix + '_' + stamp : prefix;
    let suffix = 2;
    const base = candidate;
    while (folder.getFilesByName(candidate + ext).hasNext()) candidate = base + '_' + suffix++;
    const savedName = candidate + ext;
    const destination = submissions.getLastRow() + 1;
    ensureRows_(submissions, destination);
    const receiptCell = submissions.getRange(destination, 6);
    let storedFile;
    let committed = false;
    try {
      receiptCell.setNote(requestKey);
      storedFile = folder.createFile(Utilities.newBlob(fileData.bytes, fileData.mime, savedName));
      const record = [now, teacher.name, body.taskId, fileData.original, savedName, storedFile.getId(),
        storedFile.getUrl(), other ? 'PENDING_AI' : 'SORTED', folderName];
      if (teacher.bindingCell) teacher.bindingCell.setValue(line.sub);
      submissions.getRange(destination, 1, 1, record.length).setValues([record.map(literal_)]);
      SpreadsheetApp.flush();
      committed = true;
      if (teacher.bindingCell) teacher.bindingCell.clearNote();
      return receipt_(record);
    } catch (error) {
      // 邊界錯誤時先查實際提交狀態，避免將已成功登記的 Drive 檔移到垃圾桶。
      if (committed || (storedFile && receiptCell.getValue() === storedFile.getId())) {
        return receipt_(submissions.getRange(destination, 1, 1, 9).getValues()[0]);
      }
      if (storedFile) storedFile.setTrashed(true);
      if (teacher.bindingCell) teacher.bindingCell.clearContent();
      receiptCell.clearNote();
      SpreadsheetApp.flush();
      throw error;
    }
  });
}

function receipt_(row) {
  return {
    savedFileName: String(row[4]), fileUrl: String(row[6]), folderName: String(row[8]),
    sortStatus: String(row[7]), uploadedAt: Utilities.formatDate(new Date(row[0]), TZ, 'yyyy-MM-dd HH:mm:ss')
  };
}
