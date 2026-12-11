function updateMissingReport() {
  return withLock_(() => {
    const db = db_();
    const teachers = new Set(activeTeachers_(db).map(row => String(row.name)));
    const submitted = new Map();
    rows_(db, '收件紀錄').forEach(row => {
      if (!row.file_id) return;
      const key = String(row.task_id);
      if (!submitted.has(key)) submitted.set(key, new Set());
      submitted.get(key).add(String(row.teacher_name));
    });
    const today = date_(new Date());
    const report = openTasks_(db).map(task => {
      const required = String(task.required_teachers || '').trim();
      const names = required.toUpperCase() === 'ALL' ? Array.from(teachers) :
        Array.from(new Set(required.split(/[,，、]/).map(name => name.trim()).filter(name => teachers.has(name))));
      const received = submitted.get(String(task.task_id)) || new Set();
      const missing = names.filter(name => !received.has(name));
      return [today, task.task_id, task.task_name, date_(task.deadline),
        names.length - missing.length, missing.length, missing.join(', ')];
    });
    const sheet = sheet_(db, '缺交統計');
    const oldCount = sheet.getLastRow() - 1;
    if (report.length) {
      ensureRows_(sheet, report.length + 1);
      sheet.getRange(2, 1, report.length, 7).setValues(report.map(row => row.map(literal_)));
    }
    if (oldCount > report.length) {
      sheet.getRange(report.length + 2, 1, oldCount - report.length, 7).clearContent();
    }
    return report.length;
  });
}
