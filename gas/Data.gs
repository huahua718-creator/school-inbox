// 欄位順序與規格書一致。初次綁定碼與上傳識別碼使用儲存格備註。
const TZ = 'Asia/Taipei';
const SCHEMA = {
  '教師名單': ['teacher_id', 'name', 'line_user_id', 'group', 'active'],
  '收件項目': ['task_id', 'task_name', 'target_folder_name', 'deadline', 'status', 'required_teachers'],
  '收件紀錄': ['timestamp', 'teacher_name', 'task_id', 'original_filename', 'saved_filename', 'file_id', 'file_url', 'sort_status', 'folder_name'],
  '缺交統計': ['check_date', 'task_id', 'task_name', 'deadline', 'submitted_count', 'missing_count', 'missing_names'],
  '學校公告': ['date', 'source', 'content', 'is_reported'],
  '系統設定': ['Key', 'Value']
};
const DEFAULT_CONFIG = {
  ROOT_FOLDER_ID: '',
  INBOX_FOLDER_NAME: '_待整理_Inbox',
  ADMIN_LINE_USER_ID: '',
  ADMIN_EMAIL: '',
  REPORT_CHANNEL: 'LINE',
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

function activeTeachers_(db) {
  return rows_(db, '教師名單').filter(row => row.teacher_id && row.name && bool_(row.active));
}

function openTasks_(db) {
  return rows_(db, '收件項目').filter(row => row.task_id && row.task_name && row.status === 'OPEN');
}

function bool_(value) {
  return String(value).trim().toUpperCase() === 'TRUE';
}

function date_(value) {
  return value instanceof Date ? Utilities.formatDate(value, TZ, 'yyyy-MM-dd') : String(value || '').trim();
}

function root_(cfg) {
  if (!cfg.ROOT_FOLDER_ID || !cfg.INBOX_FOLDER_NAME) throw new Error('請設定收件根目錄與 Inbox 名稱。');
  return DriveApp.getFolderById(cfg.ROOT_FOLDER_ID);
}

function child_(root, name, create) {
  const matches = root.getFoldersByName(name);
  const folder = matches.hasNext() ? matches.next() : null;
  if (matches.hasNext()) throw new Error('Drive 根目錄內有重複的子資料夾名稱。');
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
