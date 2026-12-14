function updateMissingReport() {
  return withLock_(() => {
    const master = masterDb_();
    const subjects = activeSubjects_(master);
    let totalRows = 0;
    const today = date_(new Date());

    subjects.forEach(subject => {
      if (!subject.spreadsheet_id) return;
      let subDb;
      try {
        subDb = subjectDb_(subject);
      } catch (error) {
        console.warn('缺交統計略過科別 %s：%s', subject.subject_id, error.message);
        return;
      }

      const teachers = activeTeachers_(subDb);
      const teachersById = new Map(teachers.map(t => [t.teacher_id, t]));

      // 以 task_id -> Set(teacher_id) 統計已繳名單；「其他」不抵銷正式項目，重交多份仍算一人。
      const submitted = new Map();
      rows_(subDb, '收件紀錄', SUBJECT_SCHEMA).forEach(row => {
        if (!row.file_id) return;
        const tid = String(row.teacher_id || '').trim();
        const taskId = String(row.task_id || '').trim();
        if (!tid || !taskId || taskId.toUpperCase() === 'OTHER') return;
        if (!submitted.has(taskId)) submitted.set(taskId, new Set());
        submitted.get(taskId).add(tid);
      });

      const report = openTasks_(subDb).map(task => {
        const required = String(task.required_teachers || '').trim();
        const requiredList = !required || required.toUpperCase() === 'ALL'
          ? teachers
          : parseTeacherIds_(required).filter(id => teachersById.has(id)).map(id => teachersById.get(id));
        const received = submitted.get(task.task_id) || new Set();
        const missing = requiredList.filter(t => !received.has(t.teacher_id));
        return [
          today,
          task.task_id,
          task.task_name,
          date_(task.deadline),
          requiredList.length - missing.length,
          missing.length,
          missing.map(t => t.name).join(', ')
        ];
      });

      const sheet = sheet_(subDb, '缺交統計');
      const oldCount = sheet.getLastRow() - 1;
      if (report.length) {
        ensureRows_(sheet, report.length + 1);
        sheet.getRange(2, 1, report.length, 7).setValues(report.map(row => row.map(literal_)));
      }
      if (oldCount > report.length) {
        sheet.getRange(report.length + 2, 1, oldCount - report.length, 7).clearContent();
      }
      totalRows += report.length;
    });

    return totalRows;
  });
}
