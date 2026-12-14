function setupSheets() {
  setupMasterSheet();
  setupAllSubjectSheets();
}

function setupMasterSheet() {
  withLock_(() => {
    const db = masterDb_();
    db.setSpreadsheetTimeZone(TZ);
    ensureSchemaSheets_(db, MASTER_SCHEMA);

    const subSheet = sheet_(db, '科別總控表');
    if (subSheet.getLastRow() === 1) {
      subSheet.getRange(2, 1, DEFAULT_SUBJECTS.length, MASTER_SCHEMA['科別總控表'].length).setValues(DEFAULT_SUBJECTS);
    }

    const cfgSheet = sheet_(db, '系統設定');
    const existingKeys = new Set(rows_(db, '系統設定', MASTER_SCHEMA).map(row => String(row.Key).trim()));
    const missingCfg = Object.keys(DEFAULT_MASTER_CONFIG)
      .filter(key => !existingKeys.has(key))
      .map(key => [key, DEFAULT_MASTER_CONFIG[key]]);
    if (missingCfg.length) {
      cfgSheet.getRange(cfgSheet.getLastRow() + 1, 1, missingCfg.length, 2).setValues(missingCfg);
    }
    sheet_(db, '全校公告').getRange('A2:A').setNumberFormat('yyyy-mm-dd');
  });
}

function setupAllSubjectSheets() {
  withLock_(() => {
    const master = masterDb_();
    const subjects = activeSubjects_(master);
    subjects.forEach(subject => {
      if (!subject.spreadsheet_id) return;
      try {
        setupSubjectSheet_(subjectDb_(subject));
        console.log('已初始化科別試算表：%s (%s)', subject.subject_name, subject.subject_id);
      } catch (error) {
        console.warn('跳過科別試算表 %s：%s', subject.subject_id, error.message);
      }
    });
  });
}

function setupSubjectSheet_(subDb) {
  subDb.setSpreadsheetTimeZone(TZ);
  ensureSchemaSheets_(subDb, SUBJECT_SCHEMA);
  const cfgSheet = sheet_(subDb, '系統設定');
  const existingKeys = new Set(rows_(subDb, '系統設定', SUBJECT_SCHEMA).map(row => String(row.Key).trim()));
  const missingCfg = Object.keys(DEFAULT_SUBJECT_CONFIG)
    .filter(key => !existingKeys.has(key))
    .map(key => [key, DEFAULT_SUBJECT_CONFIG[key]]);
  if (missingCfg.length) {
    cfgSheet.getRange(cfgSheet.getLastRow() + 1, 1, missingCfg.length, 2).setValues(missingCfg);
  }
  sheet_(subDb, '收件項目').getRange('D2:D').setNumberFormat('yyyy-mm-dd');
  sheet_(subDb, '收件紀錄').getRange('A2:A').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  sheet_(subDb, '缺交統計').getRange('A2:A').setNumberFormat('yyyy-mm-dd');
  sheet_(subDb, '缺交統計').getRange('D2:D').setNumberFormat('yyyy-mm-dd');
  sheet_(subDb, '本科公告').getRange('A2:A').setNumberFormat('yyyy-mm-dd');
}

function ensureSchemaSheets_(db, schema) {
  const names = Object.keys(schema);
  const blanks = db.getSheets().filter(sheet => !names.includes(sheet.getName()) && sheet.getLastRow() === 0);
  names.forEach(name => {
    let sheet = db.getSheetByName(name);
    if (!sheet) sheet = blanks.length ? blanks.shift().setName(name) : db.insertSheet(name);
    const headers = schema[name];
    const range = sheet.getRange(1, 1, 1, headers.length);
    if (sheet.getLastRow() === 0) {
      range.setValues([headers]).setFontWeight('bold').setBackground('#d9eee5');
    } else {
      const current = range.getValues()[0];
      headers.forEach((h, idx) => {
        if (!current[idx]) sheet.getRange(1, idx + 1).setValue(h).setFontWeight('bold').setBackground('#d9eee5');
      });
    }
    sheet.setFrozenRows(1);
  });
}

function generateTeacherBindingCodes() {
  return withLock_(() => {
    const master = masterDb_();
    const subjects = activeSubjects_(master);
    const issued = [];
    subjects.forEach(subject => {
      if (!subject.spreadsheet_id) return;
      let subDb;
      try { subDb = subjectDb_(subject); } catch (e) { return; }
      const sheet = sheet_(subDb, '教師名單');
      activeTeachers_(subDb).forEach(row => {
        if (row.line_user_id) return;
        const cell = sheet.getRange(row.rowNumber, 3);
        if (cell.getNote()) return;
        const code = hash_(Utilities.getUuid() + ':' + subject.subject_id + ':' + row.teacher_id + ':' + Date.now())
          .replace(/[^A-Za-z0-9]/g, '').toUpperCase().slice(0, 16);
        const hexCode = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, code + ':' + Utilities.getUuid())
          .slice(0, 8).map(n => ('0' + (n & 255).toString(16)).slice(-2)).join('').toUpperCase();
        cell.setNote(hash_(hexCode));
        issued.push('[' + subject.subject_name + '] ' + row.teacher_id + ' ' + row.name + ' -> ' + hexCode);
      });
    });
    console.log(issued.length ? '新產生綁定碼（請個別交給教師）：\n' + issued.join('\n') : '目前無待發碼的在職教師。');
    return issued.length;
  });
}

function installTriggers() {
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === 'runScheduledJobs') ScriptApp.deleteTrigger(trigger);
  });
  ScriptApp.newTrigger('runScheduledJobs').timeBased().everyMinutes(5).create();
}

function runScheduledJobs() {
  const now = new Date();
  const today = date_(now);
  const minute = Number(Utilities.formatDate(now, TZ, 'H')) * 60 + Number(Utilities.formatDate(now, TZ, 'm'));
  if (minute >= 480 && minute < 540) runOnce_('MORNING', today, () => sendDailyReport(today, 'MORNING'));
  if (minute >= 1020 && minute < 1080) runOnce_('EVENING', today, () => sendDailyReport(today, 'EVENING'));
  if (minute >= 1080 && minute < 1140) runOnce_('ORGANIZE', today, organizeInbox);
  if (minute >= 1090 && minute < 1160 && props_().getProperty('JOB_ORGANIZE') === today) {
    runOnce_('MISSING', today, updateMissingReport);
  }
}

function runOnce_(name, today, fn) {
  const key = 'JOB_' + name;
  if (props_().getProperty(key) === today) return;
  fn();
  props_().setProperty(key, today);
}
