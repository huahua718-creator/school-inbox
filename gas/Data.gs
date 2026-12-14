// 欄位順序與「教師收件 LIFF 多科分流規格」一致。初次綁定碼、上傳識別碼與分科公告已讀狀態使用儲存格備註。
const TZ = 'Asia/Taipei';
const SCHEMA = {
  '科別與召集人': ['subject_id', 'subject_name', 'coordinator_name', 'drive_folder_id', 'report_line_user_id', 'report_email', 'report_channel', 'active'],
  '教師名單': ['teacher_id', 'name', 'line_user_id', 'group', 'active'],
  '收件項目': ['subject_id', 'task_id', 'task_name', 'target_folder_name', 'deadline', 'status', 'required_teachers'],
  '收件紀錄': ['timestamp', 'subject_id', 'teacher_id', 'teacher_name', 'task_id', 'original_filename', 'saved_filename', 'file_id', 'file_url', 'sort_status', 'folder_name', 'drive_folder_id'],
  '缺交統計': ['check_date', 'subject_id', 'task_id', 'task_name', 'deadline', 'submitted_count', 'missing_count', 'missing_names'],
  '學校公告': ['date', 'subject_id', 'source', 'content', 'is_reported'],
  '系統設定': ['Key', 'Value']
};
const DEFAULT_SUBJECTS = [
  ['CHI', '國文科', '', '', '', '', 'LINE', true],
  ['ENG', '英文科', '', '', '', '', 'LINE', true],
  ['MATH', '數學科', '', '', '', '', 'LINE', true],
  ['SOC', '社會科', '', '', '', '', 'LINE', true],
  ['SCI', '自然科', '', '', '', '', 'LINE', true],
  ['ART', '藝能科', '', '', '', '', 'LINE', true]
];
const DEFAULT_CONFIG = {
  INBOX_FOLDER_NAME: '_待整理_Inbox',
  REQUIRE_BIND_CODE: 'TRUE',
  AI_INCLUDE_FILE_CONTENT: 'FALSE'
};

function props_() {
  return PropertiesService.getScriptProperties();
}

function property_(key) {
  const value = props_().getProperty(key);
  if (!value) throw new Error('缺少指令碼屬性 ' + key);
  return value;
}

function db_() {
  return SpreadsheetApp.openById(property_('SPREADSHEET_ID'));
}

function sheet_(db, name) {
  const sheet = db.getSheetByName(name);
  if (!sheet) throw new Error('找不到工作表 ' + name + '，請執行 setupSheets。');
  return sheet;
}

function rows_(db, name) {
  const sheet = sheet_(db, name);
  const count = sheet.getLastRow() - 1;
  if (count < 1) return [];
  const headers = SCHEMA[name];
  return sheet.getRange(2, 1, count, headers.length).getValues().map((values, index) => {
    const row = { rowNumber: index + 2 };
    headers.forEach((key, column) => { row[key] = values[column]; });
    return row;
  });
}

function config_(db) {
  const cfg = Object.assign({}, DEFAULT_CONFIG);
  rows_(db, '系統設定').forEach(row => {
    const key = String(row.Key).trim();
    if (Object.prototype.hasOwnProperty.call(cfg, key)) cfg[key] = String(row.Value).trim();
  });
  return cfg;
}

function parseCodes_(value) {
  return Array.from(new Set(
    String(value || '').split(/[,，、;；/\s]+/).map(s => s.trim().toUpperCase()).filter(Boolean)
  ));
}

function parseTeacherIds_(value) {
  return Array.from(new Set(
    String(value || '').split(/[,，、;；\s]+/).map(s => s.trim()).filter(Boolean)
  ));
}

function activeSubjects_(db) {
  return rows_(db, '科別與召集人')
    .filter(row => row.subject_id && row.subject_name && bool_(row.active))
    .map(row => Object.assign({}, row, {
      subject_id: String(row.subject_id).trim().toUpperCase(),
      subject_name: String(row.subject_name).trim(),
      coordinator_name: String(row.coordinator_name || '').trim(),
      drive_folder_id: String(row.drive_folder_id || '').trim(),
      report_line_user_id: String(row.report_line_user_id || '').trim(),
      report_email: String(row.report_email || '').trim(),
      report_channel: String(row.report_channel || 'LINE').trim().toUpperCase()
    }));
}

function subjectMap_(db) {
  return new Map(activeSubjects_(db).map(s => [s.subject_id, s]));
}

function activeTeachers_(db) {
  return rows_(db, '教師名單')
    .filter(row => row.teacher_id && row.name && bool_(row.active))
    .map(row => Object.assign({}, row, {
      teacher_id: String(row.teacher_id).trim(),
      name: String(row.name).trim(),
      line_user_id: String(row.line_user_id || '').trim(),
      subject_ids: parseCodes_(row.group)
    }));
}

function openTasks_(db) {
  return rows_(db, '收件項目')
    .filter(row => row.subject_id && row.task_id && row.task_name && String(row.status).trim().toUpperCase() === 'OPEN')
    .map(row => Object.assign({}, row, {
      subject_id: String(row.subject_id).trim().toUpperCase(),
      task_id: String(row.task_id).trim(),
      task_name: String(row.task_name).trim(),
      target_folder_name: String(row.target_folder_name || '').trim(),
      required_teachers: String(row.required_teachers || '').trim()
    }));
}

function isTeacherEligibleForTask_(teacher, task, subjectsById) {
  if (!teacher || !task) return false;
  const sid = String(task.subject_id).trim().toUpperCase();
  if (!subjectsById.has(sid)) return false;
  if (!teacher.subject_ids.includes(sid)) return false;
  const req = String(task.required_teachers || '').trim();
  if (!req || req.toUpperCase() === 'ALL') return true;
  return parseTeacherIds_(req).includes(teacher.teacher_id);
}

function bool_(value) {
  return String(value).trim().toUpperCase() === 'TRUE';
}

function date_(value) {
  return value instanceof Date ? Utilities.formatDate(value, TZ, 'yyyy-MM-dd') : String(value || '').trim();
}

function subjectRootFolder_(subject) {
  if (!subject || !subject.drive_folder_id) {
    throw new PublicError('此科別尚未設定收件資料夾，請聯絡召集人。');
  }
  try {
    return DriveApp.getFolderById(subject.drive_folder_id);
  } catch (e) {
    throw new PublicError('無法存取本科收件資料夾（請確認已授權編輯權限），請聯絡召集人。');
  }
}

function child_(root, name, create) {
  const matches = root.getFoldersByName(name);
  const folder = matches.hasNext() ? matches.next() : null;
  if (matches.hasNext()) throw new Error('Drive 資料夾內有重複的子資料夾名稱：' + name);
  return folder || (create ? root.createFolder(name) : null);
}

// 工作表把等號開頭的文字當公式。預防使用者檔名等資料被執行。
function literal_(value) {
  return typeof value === 'string' && /^[\s]*[=+\-@']/.test(value) ? "'" + value : value;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) throw new PublicError('系統忙碌，請稍後重試。');
  try {
    const result = fn();
    SpreadsheetApp.flush();
    return result;
  } finally {
    lock.releaseLock();
  }
}

function ensureRows_(sheet, endRow) {
  const capacity = sheet.getMaxRows();
  if (endRow > capacity) sheet.insertRowsAfter(capacity, endRow - capacity);
}

function hash_(text) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text))
    .replace(/=+$/, '');
}
