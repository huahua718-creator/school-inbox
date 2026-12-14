function updateMissingReport() {
  return withLock_(() => {
    const db = db_();
    const subjectsById = subjectMap_(db);
    const teachers = activeTeachers_(db);
    const teachersById = new Map(teachers.map(t => [t.teacher_id, t]));
    const teachersBySubject = new Map();
    subjectsById.forEach((_, sid) => teachersBySubject.set(sid, []));
    teachers.forEach(teacher => {
      teacher.subject_ids.forEach(sid => {
        if (teachersBySubject.has(sid)) teachersBySubject.get(sid).push(teacher);
      });
    });

    // 以 (subject_id, task_id) -> Set(teacher_id) 統計已繳名單；「其他」不抵銷正式項目，重交多份仍算一人。
    const submitted = new Map();
    rows_(db, '收件紀錄').forEach(row => {
      if (!row.file_id) return;
      const sid = String(row.subject_id || '').trim().toUpperCase();
      const tid = String(row.teacher_id || '').trim();
      const taskId = String(row.task_id || '').trim();
      if (!sid || !tid || !taskId || taskId.toUpperCase() === 'OTHER') return;
      const key = sid + '::' + taskId;
      if (!submitted.has(key)) submitted.set(key, new Set());
      submitted.get(key).add(tid);
    });

    const today = date_(new Date());
    const report = [];
    openTasks_(db).forEach(task => {
      if (!subjectsById.has(task.subject_id)) return;
      const subjectTeachers = teachersBySubject.get(task.subject_id) || [];
      const subjectTeacherIds = new Set(subjectTeachers.map(t => t.teacher_id));
      const required = String(task.required_teachers || '').trim();
      const requiredList = !required || required.toUpperCase() === 'ALL'
        ? subjectTeachers
        : parseTeacherIds_(required)
            .filter(id => subjectTeacherIds.has(id))
            .map(id => teachersById.get(id));

      const received = submitted.get(task.subject_id + '::' + task.task_id) || new Set();
      const missing = requiredList.filter(t => !received.has(t.teacher_id));
      report.push([
        today,
        task.subject_id,
        task.task_id,
        task.task_name,
        date_(task.deadline),
        requiredList.length - missing.length,
        missing.length,
        missing.map(t => t.name).join(', ')
      ]);
    });

    const sheet = sheet_(db, '缺交統計');
    const oldCount = sheet.getLastRow() - 1;
    if (report.length) {
      ensureRows_(sheet, report.length + 1);
      sheet.getRange(2, 1, report.length, 8).setValues(report.map(row => row.map(literal_)));
    }
    if (oldCount > report.length) {
      sheet.getRange(report.length + 2, 1, oldCount - report.length, 8).clearContent();
    }
    return report.length;
  });
}
