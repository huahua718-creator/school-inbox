// 架構：1 張管理者「總控試算表」（SPREADSHEET_ID）＋ 各科召集人獨立維護的「科別收件試算表」。
// 初次綁定碼、上傳識別碼、AI 歸檔計畫與全校公告分科已讀狀態皆使用儲存格備註。
const TZ = 'Asia/Taipei';

const MASTER_SCHEMA = {
  '科別總控表': ['subject_id', 'subject_name', 'coordinator_name', 'spreadsheet_id', 'active'],
  '全校公告': ['date', 'subject_id', 'source', 'content', 'is_reported'],
  '系統設定': ['Key', 'Value']
};

const SUBJECT_SCHEMA = {
  '教師名單': ['teacher_id', 'name', 'line_user_id', 'group', 'active'],
  '收件項目': ['task_id', 'task_name', 'target_folder_name', 'deadline', 'status', 'required_teachers'],
  '收件紀錄': ['timestamp', 'teacher_id', 'teacher_name', 'task_id', 'original_filename', 'saved_filename', 'file_id', 'file_url', 'sort_status', 'folder_name', 'drive_folder_id'],
  '缺交統計': ['check_date', 'task_id', 'task_name', 'deadline', 'submitted_count', 'missing_count', 'missing_names'],
  '本科公告': ['date', 'source', 'content', 'is_reported'],
  '系統設定': ['Key', 'Value']
};

const DEFAULT_SUBJECTS = [
  ['CHI', '國文科', '', '', true],
  ['ENG', '英文科', '', '', true],
  ['MATH', '數學科', '', '', true],
  ['SOC', '社會科', '', '', true],
  ['SCI', '自然科', '', '', true],
  ['ART', '藝能科', '', '', true]
];

const DEFAULT_MASTER_CONFIG = {
  INBOX_FOLDER_NAME: '_待整理_Inbox',
  REQUIRE_BIND_CODE: 'TRUE',
  AI_INCLUDE_FILE_CONTENT: 'FALSE'
};

const DEFAULT_SUBJECT_CONFIG = {
  DRIVE_FOLDER_ID: '',
  REPORT_LINE_USER_ID: '',
  REPORT_EMAIL: '',
  REPORT_CHANNEL: 'LINE',
  INBOX_FOLDER_NAME: ''
};

function props_() {
  return PropertiesService.getScriptProperties();
}

function property_(key) {
  const value = props_().getProperty(key);
  if (!value) throw new Error('缺少指令碼屬性 ' + key);
  return value;
}

function masterDb_() {
  return SpreadsheetApp.openById(property_('SPREADSHEET_ID'));
}

function subjectDb_(subject) {
  if (!subject || !subject.spreadsheet_id) {
    throw new PublicError('此科別尚未設定獨立試算表，請聯絡管理者或召集人。');
  }
  try {
    return SpreadsheetApp.openById(subject.spreadsheet_id);
  } catch (e) {
    throw new PublicError('無法存取「' + (subject.subject_name || subject.subject_id) + '」試算表（請確認已授權編輯權限），請聯絡召集人。');
  }
}

function sheet_(db, name) {
  const sheet = db.getSheetByName(name);
  if (!sheet) throw new Error('找不到工作表 ' + name + '，請先執行初始化函式。');
  return sheet;
}

function rows_(db, name, schema) {
  const headers = (schema || SUBJECT_SCHEMA)[name] || MASTER_SCHEMA[name];
  const sheet = sheet_(db, name);
  const count = sheet.getLastRow() - 1;
  if (count < 1) return [];
  return sheet.getRange(2, 1, count, headers.length).getValues().map((values, index) => {
    const row = { rowNumber: index + 2 };
    headers.forEach((key, column) => { row[key] = values[column]; });
    return row;
  });
}

function masterConfig_(masterDb) {
  const cfg = Object.assign({}, DEFAULT_MASTER_CONFIG);
  rows_(masterDb, '系統設定', MASTER_SCHEMA).forEach(row => {
    const key = String(row.Key).trim();
    if (Object.prototype.hasOwnProperty.call(cfg, key)) cfg[key] = String(row.Value).trim();
  });
  return cfg;
}

function subjectConfig_(subDb, masterCfg) {
  const cfg = Object.assign({}, DEFAULT_SUBJECT_CONFIG);
  rows_(subDb, '系統設定', SUBJECT_SCHEMA).forEach(row => {
    const key = String(row.Key).trim();
    if (Object.prototype.hasOwnProperty.call(cfg, key)) cfg[key] = String(row.Value).trim();
  });
  if (!cfg.INBOX_FOLDER_NAME && masterCfg) {
    cfg.INBOX_FOLDER_NAME = masterCfg.INBOX_FOLDER_NAME || '_待整理_Inbox';
  }
  if (!cfg.REPORT_CHANNEL) cfg.REPORT_CHANNEL = 'LINE';
  cfg.REPORT_CHANNEL = cfg.REPORT_CHANNEL.toUpperCase();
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

function activeSubjects_(masterDb) {
  return rows_(masterDb, '科別總控表', MASTER_SCHEMA)
    .filter(row => row.subject_id && row.subject_name && bool_(row.active))
    .map(row => Object.assign({}, row, {
      subject_id: String(row.subject_id).trim().toUpperCase(),
      subject_name: String(row.subject_name).trim(),
      coordinator_name: String(row.coordinator_name || '').trim(),
      spreadsheet_id: String(row.spreadsheet_id || '').trim()
    }));
}

function subjectMap_(masterDb) {
  return new Map(activeSubjects_(masterDb).map(s => [s.subject_id, s]));
}

function activeTeachers_(subDb) {
  return rows_(subDb, '教師名單', SUBJECT_SCHEMA)
    .filter(row => row.teacher_id && row.name && bool_(row.active))
    .map(row => Object.assign({}, row, {
      teacher_id: String(row.teacher_id).trim(),
      name: String(row.name).trim(),
      line_user_id: String(row.line_user_id || '').trim(),
      group: String(row.group || '').trim()
    }));
}

function openTasks_(subDb) {
  return rows_(subDb, '收件項目', SUBJECT_SCHEMA)
    .filter(row => row.task_id && row.task_name && String(row.status).trim().toUpperCase() === 'OPEN')
    .map(row => Object.assign({}, row, {
      task_id: String(row.task_id).trim(),
      task_name: String(row.task_name).trim(),
      target_folder_name: String(row.target_folder_name || '').trim(),
      required_teachers: String(row.required_teachers || '').trim()
    }));
}

function isTeacherEligibleForTask_(teacher, task) {
  if (!teacher || !task) return false;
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

function subjectRootFolder_(subCfg, subjectName) {
  if (!subCfg || !subCfg.DRIVE_FOLDER_ID) {
    throw new PublicError('「' + (subjectName || '本科') + '」尚未設定收件資料夾 ID，請聯絡召集人。');
  }
  try {
    return DriveApp.getFolderById(subCfg.DRIVE_FOLDER_ID);
  } catch (e) {
    throw new PublicError('無法存取「' + (subjectName || '本科') + '」收件資料夾（請確認已授權編輯權限），請聯絡召集人。');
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
