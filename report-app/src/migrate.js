'use strict';

/**
 * Tao database + bang cho ung dung Weekly Report.
 * Chay: npm run migrate          (chi tao schema)
 *       npm run migrate -- --seed  (tao schema + du lieu mau tu template .doc)
 */

const mysql = require('mysql2/promise');
const path = require('path');
require('dotenv').config({ path: path.join(__dirname, '..', '.env') });
const { BASE, DB_NAME } = require('./db');

const DDL = `
CREATE TABLE IF NOT EXISTS users (
  id            INT AUTO_INCREMENT PRIMARY KEY,
  username      VARCHAR(100) NOT NULL UNIQUE,
  full_name     VARCHAR(200) NOT NULL DEFAULT '',
  password_hash VARCHAR(255) NOT NULL,
  role          ENUM('user', 'admin') NOT NULL DEFAULT 'user',
  created_at    TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE IF NOT EXISTS reports (
  id            INT AUTO_INCREMENT PRIMARY KEY,
  user_id       INT NULL,
  report_date   DATE NOT NULL,
  sender        VARCHAR(200) NOT NULL DEFAULT '',
  recipient     VARCHAR(200) NOT NULL DEFAULT '',
  cc            VARCHAR(200) NOT NULL DEFAULT '',
  group_name    VARCHAR(200) NOT NULL DEFAULT '',
  subject       VARCHAR(200) NOT NULL DEFAULT 'Weekly Report',
  signer        VARCHAR(200) NOT NULL DEFAULT '',
  created_at    TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
  updated_at    TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
  KEY idx_report_date (report_date)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE IF NOT EXISTS projects (
  id            INT AUTO_INCREMENT PRIMARY KEY,
  report_id     INT NOT NULL,
  code          VARCHAR(100) NOT NULL DEFAULT '',
  name          VARCHAR(500) NOT NULL DEFAULT '',
  is_saas       TINYINT(1) NOT NULL DEFAULT 0,
  is_desktop    TINYINT(1) NOT NULL DEFAULT 0,
  is_mobile     TINYINT(1) NOT NULL DEFAULT 0,
  is_rlink      TINYINT(1) NOT NULL DEFAULT 0,
  other_text    VARCHAR(200) NOT NULL DEFAULT '',
  version       VARCHAR(100) NOT NULL DEFAULT '',
  sort_order    INT NOT NULL DEFAULT 0,
  CONSTRAINT fk_project_report FOREIGN KEY (report_id) REFERENCES reports(id) ON DELETE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE IF NOT EXISTS tasks (
  id             INT AUTO_INCREMENT PRIMARY KEY,
  project_id     INT NOT NULL,
  ma_cv          VARCHAR(100) NOT NULL DEFAULT '',
  title          VARCHAR(1000) NOT NULL DEFAULT '',
  detail_content TEXT NULL,
  detail_docs    TEXT NULL,
  detail_images  LONGTEXT NULL,
  time_period    VARCHAR(200) NOT NULL DEFAULT '',
  progress       VARCHAR(50) NOT NULL DEFAULT '',
  issues         TEXT NULL,
  sort_order     INT NOT NULL DEFAULT 0,
  CONSTRAINT fk_task_project FOREIGN KEY (project_id) REFERENCES projects(id) ON DELETE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE IF NOT EXISTS pending_tasks (
  id            INT AUTO_INCREMENT PRIMARY KEY,
  project_id    INT NOT NULL,
  ma_cv         VARCHAR(100) NOT NULL DEFAULT '',
  title         VARCHAR(1000) NOT NULL DEFAULT '',
  status_now    TEXT NULL,
  next_step     TEXT NULL,
  due_date      VARCHAR(200) NOT NULL DEFAULT '',
  sort_order    INT NOT NULL DEFAULT 0,
  CONSTRAINT fk_pending_project FOREIGN KEY (project_id) REFERENCES projects(id) ON DELETE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE IF NOT EXISTS next_actions (
  id          INT AUTO_INCREMENT PRIMARY KEY,
  project_id  INT NOT NULL,
  content     TEXT NULL,
  sort_order  INT NOT NULL DEFAULT 0,
  CONSTRAINT fk_next_project FOREIGN KEY (project_id) REFERENCES projects(id) ON DELETE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE IF NOT EXISTS process_status (
  id          INT AUTO_INCREMENT PRIMARY KEY,
  project_id  INT NOT NULL,
  task_name   VARCHAR(500) NOT NULL DEFAULT '',
  status      VARCHAR(200) NOT NULL DEFAULT '',
  sort_order  INT NOT NULL DEFAULT 0,
  CONSTRAINT fk_process_project FOREIGN KEY (project_id) REFERENCES projects(id) ON DELETE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;
`;

const PROCESS_DEFAULTS = [
  'Phiếu yêu cầu tính năng',
  'Viết test case',
  'Kiểm tra R&D: Phiếu yêu cầu kiểm tra nội bộ',
  'Gửi yêu cầu kiểm tra',
  'Theo dõi và fix bugs\nGhi chú một trong những tình trạng như sau:\nKhông có',
  'Bàn giao sản phẩm\nGhi chú một trong những tình trạng sau:\nKhông có',
  'Tài liệu ISO',
];

async function seed(conn) {
  const [existing] = await conn.query('SELECT COUNT(*) AS c FROM reports');
  if (existing[0].c > 0) {
    console.log('  -> Da co du lieu, bo qua seed.');
    return;
  }

  const [r] = await conn.query(
    `INSERT INTO reports (report_date, sender, recipient, cc, group_name, subject, signer)
     VALUES (?, ?, ?, ?, ?, ?, ?)`,
    ['2026-12-17', 'Tô Trọng Nhân', 'DIPES TEAM', 'Lữ Thị Diễm Trang', 'Solutions Development', 'Weekly Report', 'Tô Trọng Nhân'],
  );
  const reportId = r.insertId;

  const projects = [
    {
      code: 'DA-GIAHUY-05-26',
      name: '(02 R60 APL ANTI GRAVITY TẠI INDIA)',
      is_rlink: 1,
      version: '1.0.2.3',
      tasks: [
        {
          title: 'Vẽ flow Function Development theo phiếu YCTN: NPF.DP26-00074',
          detail_content: 'Vẽ Flow tính năng\nCập nhật tài liệu SRS',
          detail_docs: '\\\\192.168.11.253\\mlg-office\\15. PROJECTS\\10_Solution Development\\03_Project\\23_DA-GIAHUY-05-25-India\\01_Project planning\\03_System Specification\\v1.0.2.3\\MDS.QP03-FM12 v1.5-SRS_R-Link_Centery_India_v11_261215.pdf',
          time_period: '14/12/2026',
          progress: '100%',
        },
        {
          title: 'Phát triển tính năng kiểm tra tính hợp lệ của Tên Message (Template) trước khi gửi dữ liệu in',
          detail_content: 'Ràng buộc điều kiện kiểm tra dữ liệu template trước khi gửi dữ liệu in\nXuất tín hiệu lỗi cho PLC thông qua Camera',
          detail_docs: '',
          time_period: '15/12/2026',
          progress: '100%',
        },
        {
          title: 'Tối ưu luồng đọc dữ liệu từ Database',
          detail_content: 'Thêm trạng thái loading khi xử lý dữ liệu lớn\nTối ưu luồng tạo job tránh đơ giao diện.',
          detail_docs: '',
          time_period: '16/12/2026',
          progress: '100%',
        },
        {
          title: 'Viết TestCase + gửi YCKT cho phần mềm R-Link Centery India v1.0.2.3',
          detail_content: 'Viết TestCase + gửi YCKT cho phần mềm R-Link Centery India v1.0.2.3',
          detail_docs: '',
          time_period: '17/12/2026',
          progress: '100%',
        },
      ],
    },
    {
      code: 'DA-GIAHUY-01-26',
      name: '',
      is_desktop: 1,
      version: '1.0.1.2',
      tasks: [
        {
          title: 'Thiết lập môi trường Trend Micro & kiểm thử đối chứng bản cũ vs bản mới',
          detail_content: 'Kiểm thử đối chứng thực tế trên Trend Micro\nCài đặt môi trường test Trend Micro Internet Security 17.9.1187 (cập nhật dữ liệu mới nhất, để trống hoàn toàn Exception Lists).\nTái hiện thành công lỗi trên bản cũ chưa ký .exe (Ransomware Program Blocked ngay khi đăng nhập).\nKiểm chứng bản mới đã ký đầy đủ chữ ký số',
          detail_docs: '',
          time_period: '11/12/2026',
          progress: '100%',
        },
      ],
    },
  ];

  for (let i = 0; i < projects.length; i++) {
    const p = projects[i];
    const [pr] = await conn.query(
      `INSERT INTO projects (report_id, code, name, is_saas, is_desktop, is_mobile, is_rlink, other_text, version, sort_order)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`,
      [reportId, p.code, p.name, p.is_saas || 0, p.is_desktop || 0, p.is_mobile || 0, p.is_rlink || 0, p.other_text || '', p.version, i],
    );
    const projectId = pr.insertId;

    for (let j = 0; j < p.tasks.length; j++) {
      const t = p.tasks[j];
      await conn.query(
        `INSERT INTO tasks (project_id, ma_cv, title, detail_content, detail_docs, time_period, progress, issues, sort_order)
         VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)`,
        [projectId, '', t.title, t.detail_content, t.detail_docs, t.time_period, t.progress, '', j],
      );
    }

    for (let k = 0; k < PROCESS_DEFAULTS.length; k++) {
      await conn.query(
        'INSERT INTO process_status (project_id, task_name, status, sort_order) VALUES (?, ?, ?, ?)',
        [projectId, PROCESS_DEFAULTS[k], '', k],
      );
    }
  }

  console.log(`  -> Da tao bao cao mau #${reportId} voi ${projects.length} du an.`);
}

(async () => {
  const conn = await mysql.createConnection(BASE);
  try {
    await conn.query(
      `CREATE DATABASE IF NOT EXISTS \`${DB_NAME}\` CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci`,
    );
    console.log(`Database "${DB_NAME}" san sang.`);
    await conn.query(`USE \`${DB_NAME}\``);
    for (const stmt of DDL.split(';').map(s => s.trim()).filter(Boolean)) {
      await conn.query(stmt);
    }
    // Bo sung cot user_id cho bang reports cu (neu chua co)
    const [cols] = await conn.query(
      `SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS
       WHERE TABLE_SCHEMA = ? AND TABLE_NAME = 'reports' AND COLUMN_NAME = 'user_id'`,
      [DB_NAME],
    );
    if (!cols.length) {
      await conn.query(
        `ALTER TABLE reports
         ADD COLUMN user_id INT NULL AFTER id,
         ADD KEY idx_reports_user (user_id),
         ADD CONSTRAINT fk_report_user FOREIGN KEY (user_id) REFERENCES users(id) ON DELETE SET NULL`,
      );
      console.log('Da bo sung cot user_id cho bang reports.');
    }

    const [imgCols] = await conn.query(
      `SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS
       WHERE TABLE_SCHEMA = ? AND TABLE_NAME = 'tasks' AND COLUMN_NAME = 'detail_images'`,
      [DB_NAME],
    );
    if (!imgCols.length) {
      await conn.query('ALTER TABLE tasks ADD COLUMN detail_images LONGTEXT NULL AFTER detail_docs');
      console.log('Da bo sung cot detail_images cho bang tasks.');
    }

    console.log('Da tao xong cac bang.');
    if (process.argv.includes('--seed')) {
      await seed(conn);
    }
  } catch (err) {
    console.error('Migrate that bai:', err.message);
    process.exitCode = 1;
  } finally {
    await conn.end();
  }
})();
