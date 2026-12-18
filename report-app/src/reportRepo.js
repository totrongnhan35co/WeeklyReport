'use strict';

/**
 * Truy van / ghi du lieu bao cao tuan.
 */

const { query, withTransaction } = require('./db');

const PROCESS_DEFAULTS = [
  'Phiếu yêu cầu tính năng',
  'Viết test case',
  'Kiểm tra R&D: Phiếu yêu cầu kiểm tra nội bộ',
  'Gửi yêu cầu kiểm tra',
  'Theo dõi và fix bugs\nGhi chú một trong những tình trạng như sau:\nKhông có',
  'Bàn giao sản phẩm\nGhi chú một trong những tình trạng sau:\nKhông có',
  'Tài liệu ISO',
];

function toDisplayDate(iso) {
  if (!iso) return '';
  const [y, m, d] = String(iso).slice(0, 10).split('-');
  if (!y || !m || !d) return String(iso);
  return `${d}/${m}/${y}`;
}

/* --------------------------- READ --------------------------- */

async function listReports(user) {
  const isAdmin = user && user.role === 'admin';
  const where = isAdmin ? '' : 'WHERE r.user_id = ?';
  const params = isAdmin ? [] : [user.id];
  return query(
    `SELECT r.*, u.username AS owner_username, u.full_name AS owner_name,
            (SELECT COUNT(*) FROM projects p WHERE p.report_id = r.id) AS project_count
     FROM reports r
     LEFT JOIN users u ON u.id = r.user_id
     ${where}
     ORDER BY r.report_date DESC, r.id DESC`,
    params,
  );
}

async function getReport(id, user) {
  const rows = await query('SELECT * FROM reports WHERE id = ?', [id]);
  if (!rows.length) return null;
  const report = rows[0];
  if (user && user.role !== 'admin' && report.user_id !== user.id) {
    return null;
  }
  report.report_date_display = toDisplayDate(report.report_date);

  const projects = await query('SELECT * FROM projects WHERE report_id = ? ORDER BY sort_order, id', [id]);
  for (const p of projects) {
    const tasks = await query('SELECT * FROM tasks WHERE project_id = ? ORDER BY sort_order, id', [p.id]);
    tasks.forEach(t => {
      try { t.detail_images = t.detail_images ? JSON.parse(t.detail_images) : []; }
      catch (_) { t.detail_images = []; }
    });
    p.tasks = tasks;
    p.pending_tasks = await query('SELECT * FROM pending_tasks WHERE project_id = ? ORDER BY sort_order, id', [p.id]);
    p.next_actions = await query('SELECT * FROM next_actions WHERE project_id = ? ORDER BY sort_order, id', [p.id]);
    p.process_status = await query('SELECT * FROM process_status WHERE project_id = ? ORDER BY sort_order, id', [p.id]);
  }
  report.projects = projects;
  return report;
}

/* --------------------------- WRITE -------------------------- */

async function createReport(payload, user) {
  return withTransaction(async conn => {
    const [r] = await conn.query(
      `INSERT INTO reports (user_id, report_date, sender, recipient, cc, group_name, subject, signer)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?)`,
      [
        user ? user.id : null,
        payload.report_date || new Date().toISOString().slice(0, 10),
        payload.sender || '',
        payload.recipient || '',
        payload.cc || '',
        payload.group_name || '',
        payload.subject || 'Weekly Report',
        payload.signer || payload.sender || '',
      ],
    );
    const reportId = r.insertId;

    const projects = payload.projects || [];
    for (let i = 0; i < projects.length; i++) {
      await insertProject(conn, reportId, projects[i], i);
    }
    return reportId;
  });
}

async function updateReport(id, payload, user) {
  return withTransaction(async conn => {
    const [existing] = await conn.query('SELECT user_id FROM reports WHERE id = ?', [id]);
    if (!existing.length) return null;
    if (user && user.role !== 'admin' && existing[0].user_id !== user.id) {
      return null;
    }

    await conn.query(
      `UPDATE reports SET report_date=?, sender=?, recipient=?, cc=?, group_name=?, subject=?, signer=?
       WHERE id=?`,
      [
        payload.report_date,
        payload.sender || '',
        payload.recipient || '',
        payload.cc || '',
        payload.group_name || '',
        payload.subject || 'Weekly Report',
        payload.signer || '',
        id,
      ],
    );

    // Xoa het du an cu (cascade tasks/pending/next/process) roi tao lai
    await conn.query('DELETE FROM projects WHERE report_id = ?', [id]);
    const projects = payload.projects || [];
    for (let i = 0; i < projects.length; i++) {
      await insertProject(conn, id, projects[i], i);
    }
    return id;
  });
}

async function insertProject(conn, reportId, p, index) {
  const [pr] = await conn.query(
    `INSERT INTO projects (report_id, code, name, is_saas, is_desktop, is_mobile, is_rlink, other_text, version, sort_order)
     VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`,
    [
      reportId,
      p.code || '',
      p.name || '',
      p.is_saas ? 1 : 0,
      p.is_desktop ? 1 : 0,
      p.is_mobile ? 1 : 0,
      p.is_rlink ? 1 : 0,
      p.other_text || '',
      p.version || '',
      index,
    ],
  );
  const projectId = pr.insertId;

  const tasks = p.tasks || [];
  for (let j = 0; j < tasks.length; j++) {
    const t = tasks[j];
    const imgsJson = (Array.isArray(t.detail_images) && t.detail_images.length)
      ? JSON.stringify(t.detail_images)
      : null;
    await conn.query(
      `INSERT INTO tasks (project_id, ma_cv, title, detail_content, detail_docs, detail_images, time_period, progress, issues, sort_order)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`,
      [projectId, t.ma_cv || '', t.title || '', t.detail_content || '', t.detail_docs || '',
        imgsJson, t.time_period || '', t.progress || '', t.issues || '', j],
    );
  }

  const pending = p.pending_tasks || [];
  for (let j = 0; j < pending.length; j++) {
    const t = pending[j];
    await conn.query(
      `INSERT INTO pending_tasks (project_id, ma_cv, title, status_now, next_step, due_date, sort_order)
       VALUES (?, ?, ?, ?, ?, ?, ?)`,
      [projectId, t.ma_cv || '', t.title || '', t.status_now || '', t.next_step || '', t.due_date || '', j],
    );
  }

  const nextActions = p.next_actions || [];
  for (let j = 0; j < nextActions.length; j++) {
    const a = nextActions[j];
    if (!a.content || !String(a.content).trim()) continue;
    await conn.query(
      'INSERT INTO next_actions (project_id, content, sort_order) VALUES (?, ?, ?)',
      [projectId, a.content, j],
    );
  }

  const process = (p.process_status && p.process_status.length)
    ? p.process_status
    : PROCESS_DEFAULTS.map(name => ({ task_name: name, status: '' }));
  for (let j = 0; j < process.length; j++) {
    await conn.query(
      'INSERT INTO process_status (project_id, task_name, status, sort_order) VALUES (?, ?, ?, ?)',
      [projectId, process[j].task_name || '', process[j].status || '', j],
    );
  }

  return projectId;
}

async function deleteReport(id, user) {
  if (user && user.role !== 'admin') {
    const res = await query('DELETE FROM reports WHERE id = ? AND user_id = ?', [id, user.id]);
    return res.affectedRows > 0;
  }
  const res = await query('DELETE FROM reports WHERE id = ?', [id]);
  return res.affectedRows > 0;
}

async function duplicateReport(id, newDate, user) {
  const src = await getReport(id, user);
  if (!src) return null;
  const payload = {
    report_date: newDate || new Date().toISOString().slice(0, 10),
    sender: src.sender,
    recipient: src.recipient,
    cc: src.cc,
    group_name: src.group_name,
    subject: src.subject,
    signer: src.signer,
    projects: src.projects.map(p => ({
      code: p.code, name: p.name,
      is_saas: p.is_saas, is_desktop: p.is_desktop, is_mobile: p.is_mobile, is_rlink: p.is_rlink,
      other_text: p.other_text, version: p.version,
      tasks: p.tasks, pending_tasks: p.pending_tasks, next_actions: p.next_actions, process_status: p.process_status,
    })),
  };
  return createReport(payload, user);
}

module.exports = {
  PROCESS_DEFAULTS,
  listReports,
  getReport,
  createReport,
  updateReport,
  deleteReport,
  duplicateReport,
  toDisplayDate,
};
