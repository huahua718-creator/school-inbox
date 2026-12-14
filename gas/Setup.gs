// 在 Apps Script 編輯器手動執行。保留既有內容，遇到欄位不符會停下。
function setupSheets() {
  withLock_(() => {
    const db = db_();
    const tabs = db.getSheets();
    if (tabs.length === 1 && tabs[0].getLastRow() === 0 && !db.getSheetByName('科別與召集人') &&
        !Object.prototype.hasOwnProperty.call(SCHEMA, tabs[0].getName())) {
      tabs[0].setName('科別與召集人');
    }
    db.setSpreadsheetTimeZone(TZ);
    Object.keys(SCHEMA).forEach(name => {
      const sheet = db.getSheetByName(name) || db.insertSheet(name);
      const headers = SCHEMA[name];
      const range = sheet.getRange(1, 1, 1, headers.length);
      if (sheet.getLastRow() === 0) {
        range.setValues([headers]).setFontWeight('bold').setBackground('#d9eee5');
        sheet.setFrozenRows(1);
      } else if (JSON.stringify(range.getValues()[0]) !== JSON.stringify(headers)) {
        throw new Error(name + ' 的標題與規格不符，請先確認既有資料。');
      }
    });

    // 若「科別與召集人」尚無資料列，填入預設六科範本
    const subjectSheet = sheet_(db, '科別與召集人');
    if (subjectSheet.getLastRow() === 1) {
      subjectSheet.getRange(2, 1, DEFAULT_SUBJECTS.length, SCHEMA['科別與召集人'].length).setValues(DEFAULT_SUBJECTS);
    }

    const config = sheet_(db, '系統設定');
    const existing = new Set(rows_(db, '系統設定').map(row => row.Key));
    const defaults = Object.entries(DEFAULT_CONFIG).filter(([key]) => !existing.has(key));
    if (defaults.length) config.getRange(config.getLastRow() + 1, 1, defaults.length, 2).setValues(defaults);

    sheet_(db, '收件紀錄').getRange('A2:A').setNumberFormat('yyyy-mm-dd hh:mm:ss');
    sheet_(db, '收件項目').getRange('E2:E').setNumberFormat('yyyy-mm-dd');
    sheet_(db, '缺交統計').getRange('A2:A').setNumberFormat('yyyy-mm-dd');
    sheet_(db, '缺交統計').getRange('E2:E').setNumberFormat('yyyy-mm-dd');
    sheet_(db, '學校公告').getRange('A2:A').setNumberFormat('yyyy-mm-dd');
  });
}

// 僅為沒有現行綁定碼的教師生成代碼。請從執行記錄私下交給本人。
function generateTeacherBindingCodes() {
  withLock_(() => {
    const db = db_();
    const sheet = sheet_(db, '教師名單');
    let created = 0;
    activeTeachers_(db).filter(row => !row.line_user_id).forEach(row => {
      const cell = sheet.getRange(row.rowNumber, 3);
      if (cell.getNote()) return;
      const code = Utilities.getUuid().replace(/-/g, '').slice(0, 16).toUpperCase();
      cell.setNote(hash_(code));
      console.log('%s（%s｜%s） %s', row.name, row.teacher_id, row.group || '未設科別', code);
      created++;
    });
    console.log('生成 %s 組首次綁定碼。', created);
  });
}

function installTriggers() {
  const lock = LockService.getUserLock();
  lock.waitLock(15000);
  try {
    const existing = ScriptApp.getProjectTriggers().filter(trigger => trigger.getHandlerFunction() === 'runScheduledJobs');
    if (!existing.length) ScriptApp.newTrigger('runScheduledJobs').timeBased().everyMinutes(5).create();
    existing.slice(1).forEach(trigger => ScriptApp.deleteTrigger(trigger));
  } finally {
    lock.releaseLock();
  }
}

// 每五分鐘讀取台灣當地時間。確認 AI 批次結束後，才於 18:10 或稍後統計。
function runScheduledJobs() {
  const lock = LockService.getUserLock();
  if (!lock.tryLock(1000)) return;
  try {
    const now = new Date();
    const today = date_(now);
    const time = Utilities.formatDate(now, TZ, 'HHmm');
    const state = props_();
    if (time >= '0800' && time < '1200') runOnce_('REPORT_AM', today, sendDailyReport);
    if (time >= '1700' && time < '1800') runOnce_('REPORT_PM', today, sendDailyReport);
    if (time >= '1800') {
      runOnce_('ORGANIZER', today, organizeInbox);
      if (time >= '1810' && state.getProperty('RAN_ORGANIZER') === today) {
        runOnce_('MISSING', today, updateMissingReport);
      }
    }
  } finally {
    lock.releaseLock();
  }
}

function runOnce_(job, today, callback) {
  const key = 'RAN_' + job;
  if (props_().getProperty(key) === today) return;
  callback(today, job);
  props_().setProperty(key, today);
}
