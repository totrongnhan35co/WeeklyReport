'use strict';

const path = require('path');
const fs = require('fs');
const express = require('express');
require('dotenv').config({ path: path.join(__dirname, '..', '.env') });

const repo = require('./reportRepo');
const { buildReportDocx } = require('./docBuilder');
const { query, testConnection } = require('./db');
const {
  hashPassword, verifyPassword, getSessionUser,
  setSessionCookie, clearSessionCookie, requireAuth, requireAdmin,
} = require('./auth');

const app = express();
const PORT = Number(process.env.PORT || 3000);
const PUBLIC_DIR = path.join(__dirname, '..', 'public');
const OUTPUT_DIR = path.join(__dirname, '..', 'output');

if (!fs.existsSync(OUTPUT_DIR)) fs.mkdirSync(OUTPUT_DIR, { recursive: true });

app.use(express.json({ limit: '25mb' }));
app.use(express.static(PUBLIC_DIR));

const asyncH = fn => (req, res, next) => Promise.resolve(fn(req, res, next)).catch(next);

/* ----------------------------- AUTH ----------------------------- */

app.get('/api/auth/me', (req, res) => {
  res.json({ user: getSessionUser(req) });
});

app.post('/api/auth/login', asyncH(async (req, res) => {
  const username = String((req.body && req.body.username) || '').trim().toLowerCase();
  const password = String((req.body && req.body.password) || '');
  if (!username || !password) {
    return res.status(400).json({ error: 'Vui lòng nhập tên đăng nhập và mật khẩu' });
  }
  const rows = await query('SELECT id, username, full_name, password_hash, role FROM users WHERE username = ?', [username]);
  if (!rows.length || !verifyPassword(password, rows[0].password_hash)) {
    return res.status(401).json({ error: 'Sai tên đăng nhập hoặc mật khẩu' });
  }
  const user = { id: rows[0].id, username: rows[0].username, full_name: rows[0].full_name, role: rows[0].role };
  setSessionCookie(res, user);
  res.json({ user });
}));

app.post('/api/auth/register', asyncH(async (req, res) => {
  const username = String((req.body && req.body.username) || '').trim().toLowerCase();
  const fullName = String((req.body && req.body.full_name) || '').trim();
  const password = String((req.body && req.body.password) || '');

  if (!/^[a-z0-9._-]{3,32}$/.test(username)) {
    return res.status(400).json({ error: 'Tên đăng nhập 3-32 ký tự (chữ thường, số, ., _, -)' });
  }
  if (password.length < 4) {
    return res.status(400).json({ error: 'Mật khẩu tối thiểu 4 ký tự' });
  }
  const dup = await query('SELECT id FROM users WHERE username = ?', [username]);
  if (dup.length) {
    return res.status(409).json({ error: 'Tên đăng nhập đã tồn tại' });
  }
  const [cntRows] = await query('SELECT COUNT(*) AS c FROM users');
  const role = cntRows.c === 0 ? 'admin' : 'user';
  const displayName = fullName || username;
  const r = await query(
    'INSERT INTO users (username, full_name, password_hash, role) VALUES (?, ?, ?, ?)',
    [username, displayName, hashPassword(password), role],
  );
  const user = { id: r.insertId, username, full_name: displayName, role };
  setSessionCookie(res, user);
  res.status(201).json({ user });
}));

app.post('/api/auth/logout', (req, res) => {
  clearSessionCookie(res);
  res.json({ ok: true });
});

app.put('/api/auth/profile', requireAuth, asyncH(async (req, res) => {
  const fullName = String((req.body && req.body.full_name) || '').trim();
  if (!fullName) return res.status(400).json({ error: 'Họ và tên không được để trống' });
  await query('UPDATE users SET full_name = ? WHERE id = ?', [fullName, req.user.id]);
  const updated = { ...req.user, full_name: fullName };
  setSessionCookie(res, updated);
  res.json({ user: updated });
}));

app.put('/api/auth/password', requireAuth, asyncH(async (req, res) => {
  const currentPw = String((req.body && req.body.current_password) || '');
  const newPw = String((req.body && req.body.new_password) || '');
  if (newPw.length < 4) return res.status(400).json({ error: 'Mật khẩu mới tối thiểu 4 ký tự' });
  const rows = await query('SELECT password_hash FROM users WHERE id = ?', [req.user.id]);
  if (!rows.length || !verifyPassword(currentPw, rows[0].password_hash)) {
    return res.status(400).json({ error: 'Mật khẩu hiện tại không đúng' });
  }
  await query('UPDATE users SET password_hash = ? WHERE id = ?', [hashPassword(newPw), req.user.id]);
  res.json({ ok: true });
}));

/* ---------------------- ADMIN: USER MANAGEMENT -------------------- */

app.get('/api/users', requireAuth, requireAdmin, asyncH(async (req, res) => {
  const rows = await query(
    `SELECT u.id, u.username, u.full_name, u.role, u.created_at, COUNT(r.id) AS report_count
     FROM users u
     LEFT JOIN reports r ON r.user_id = u.id
     GROUP BY u.id
     ORDER BY u.id ASC`,
  );
  res.json(rows);
}));

app.post('/api/users', requireAuth, requireAdmin, asyncH(async (req, res) => {
  const username = String((req.body && req.body.username) || '').trim().toLowerCase();
  const fullName = String((req.body && req.body.full_name) || '').trim();
  const password = String((req.body && req.body.password) || '');
  const role = (req.body && req.body.role === 'admin') ? 'admin' : 'user';

  if (!/^[a-z0-9._-]{3,32}$/.test(username)) {
    return res.status(400).json({ error: 'Tên đăng nhập 3-32 ký tự (chữ thường, số, ., _, -)' });
  }
  if (password.length < 4) {
    return res.status(400).json({ error: 'Mật khẩu tối thiểu 4 ký tự' });
  }
  const dup = await query('SELECT id FROM users WHERE username = ?', [username]);
  if (dup.length) {
    return res.status(409).json({ error: 'Tên đăng nhập đã tồn tại' });
  }
  const displayName = fullName || username;
  const r = await query(
    'INSERT INTO users (username, full_name, password_hash, role) VALUES (?, ?, ?, ?)',
    [username, displayName, hashPassword(password), role],
  );
  res.status(201).json({ id: r.insertId, username, full_name: displayName, role, report_count: 0 });
}));

app.put('/api/users/:id', requireAuth, requireAdmin, asyncH(async (req, res) => {
  const targetId = Number(req.params.id);
  const fullName = String((req.body && req.body.full_name) || '').trim();
  const role = (req.body && req.body.role === 'admin') ? 'admin' : 'user';
  const password = req.body && req.body.password ? String(req.body.password) : '';

  if (targetId === req.user.id && role !== 'admin') {
    return res.status(400).json({ error: 'Không thể tự hạ quyền quản trị của chính mình' });
  }
  if (password && password.length < 4) {
    return res.status(400).json({ error: 'Mật khẩu mới tối thiểu 4 ký tự' });
  }

  if (password) {
    await query(
      'UPDATE users SET full_name = ?, role = ?, password_hash = ? WHERE id = ?',
      [fullName, role, hashPassword(password), targetId],
    );
  } else {
    await query('UPDATE users SET full_name = ?, role = ? WHERE id = ?', [fullName, role, targetId]);
  }
  res.json({ ok: true });
}));

app.delete('/api/users/:id', requireAuth, requireAdmin, asyncH(async (req, res) => {
  const targetId = Number(req.params.id);
  if (targetId === req.user.id) {
    return res.status(400).json({ error: 'Không thể xóa tài khoản đang đăng nhập' });
  }
  await query('DELETE FROM users WHERE id = ?', [targetId]);
  res.json({ ok: true });
}));

/* ----------------------------- API ----------------------------- */

app.get('/api/health', asyncH(async (req, res) => {
  const dbOk = await testConnection().catch(() => false);
  res.json({ ok: dbOk, db: dbOk });
}));

app.get('/api/defaults', (req, res) => {
  res.json({
    processDefaults: repo.PROCESS_DEFAULTS,
    today: new Date().toISOString().slice(0, 10),
  });
});

app.get('/api/reports', requireAuth, asyncH(async (req, res) => {
  const rows = await repo.listReports(req.user);
  res.json(rows.map(r => ({ ...r, report_date_display: repo.toDisplayDate(r.report_date) })));
}));

app.get('/api/reports/:id', requireAuth, asyncH(async (req, res) => {
  const report = await repo.getReport(req.params.id, req.user);
  if (!report) return res.status(404).json({ error: 'Không tìm thấy báo cáo' });
  res.json(report);
}));

app.post('/api/reports', requireAuth, asyncH(async (req, res) => {
  const id = await repo.createReport(req.body || {}, req.user);
  res.status(201).json({ id });
}));

app.put('/api/reports/:id', requireAuth, asyncH(async (req, res) => {
  const id = await repo.updateReport(req.params.id, req.body || {}, req.user);
  if (!id) return res.status(404).json({ error: 'Không tìm thấy báo cáo hoặc không có quyền sửa' });
  res.json({ id: Number(id) });
}));

app.delete('/api/reports/:id', requireAuth, asyncH(async (req, res) => {
  const ok = await repo.deleteReport(req.params.id, req.user);
  if (!ok) return res.status(404).json({ error: 'Không tìm thấy báo cáo hoặc không có quyền xóa' });
  res.json({ ok: true });
}));

app.post('/api/reports/:id/duplicate', requireAuth, asyncH(async (req, res) => {
  const id = await repo.duplicateReport(req.params.id, req.body && req.body.report_date, req.user);
  if (!id) return res.status(404).json({ error: 'Không tìm thấy báo cáo nguồn' });
  res.status(201).json({ id });
}));

/* ------------------------- Xuat file .docx ------------------------- */

function safeName(s) {
  return String(s || '').replace(/[\\/:*?"<>|]/g, '-').trim();
}

app.get('/api/reports/:id/docx', requireAuth, asyncH(async (req, res) => {
  const report = await repo.getReport(req.params.id, req.user);
  if (!report) return res.status(404).json({ error: 'Không tìm thấy báo cáo' });

  const buffer = await buildReportDocx(report);

  const d = report.report_date_display || '';
  const stamp = d
    ? d.split('/').reverse().join('').slice(2)
    : new Date().toISOString().slice(2, 10).replace(/-/g, '');
  const senderPart = safeName(report.sender || '');
  const baseName = senderPart ? `Weekly Report_${senderPart}_${stamp}` : `Weekly Report_${stamp}`;
  const fileName = `${baseName}.docx`;

  // luu lai 1 ban trong output/ de tien tra cuu
  try {
    fs.writeFileSync(path.join(OUTPUT_DIR, fileName), buffer);
  } catch (e) {
    console.warn('Không ghi được bản lưu:', e.message);
  }

  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
  res.setHeader('Content-Disposition', `attachment; filename="weekly-report.docx"; filename*=UTF-8''${encodeURIComponent(fileName)}`);
  res.send(buffer);
}));

/* ----------------------------- UI ----------------------------- */

app.get('/', (req, res) => {
  res.sendFile(path.join(PUBLIC_DIR, 'index.html'));
});

/* --------------------------- Errors --------------------------- */

app.use((err, req, res, next) => {
  console.error('[ERR]', err);
  res.status(500).json({ error: err.message || 'Lỗi máy chủ' });
});

app.listen(PORT, () => {
  console.log(`Weekly Report app: http://localhost:${PORT}`);
});
