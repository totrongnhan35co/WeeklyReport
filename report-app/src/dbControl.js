'use strict';

/**
 * Quan ly instance MySQL rieng cua ung dung (port 3307, datadir trong project).
 * Dung: npm run db:start | npm run db:stop | npm run db:status
 *
 * Cac thong so duoc doc tu .env (DB_PORT/DB_USER/DB_PASSWORD) va tu .mysql/my.ini.
 * Neu ban muon dung MySQL co san (vd. service MySQL2610 o port 3306) thi khong can
 * chay script nay, chi can khai bao DB_PORT=3306 trong .env.
 */

const { spawn, spawnSync } = require('child_process');
const path = require('path');
const fs = require('fs');
const net = require('net');
const dotenv = require('dotenv');

const ROOT = path.join(__dirname, '..');
dotenv.config({ path: path.join(ROOT, '.env') });

const MYSQL_BIN_DIR =
  process.env.MYSQL_BIN_DIR || 'C:/Program Files/MySQL/MySQL Server 26.10/bin';
const MYSQLD = path.join(MYSQL_BIN_DIR, 'mysqld.exe');
const MYSQLADMIN = path.join(MYSQL_BIN_DIR, 'mysqladmin.exe');
const MY_INI = path.join(ROOT, '.mysql', 'my.ini');

const PORT = Number(process.env.DB_PORT || 3307);
const HOST = process.env.DB_HOST || '127.0.0.1';
const USER = process.env.DB_USER || 'root';
const PASSWORD = process.env.DB_PASSWORD || '';

function checkPort(port) {
  return new Promise((resolve) => {
    const socket = net.connect({ host: HOST, port });
    const done = (ok) => {
      socket.removeAllListeners();
      socket.destroy();
      resolve(ok);
    };
    socket.setTimeout(1200);
    socket.once('connect', () => done(true));
    socket.once('timeout', () => done(false));
    socket.once('error', () => done(false));
  });
}

async function start() {
  if (!fs.existsSync(MYSQLD)) {
    console.error(`Khong tim thay mysqld.exe tai: ${MYSQLD}`);
    console.error('Dat bien MYSQL_BIN_DIR trong .env tro toi thu muc bin cua MySQL.');
    process.exit(1);
  }
  if (!fs.existsSync(MY_INI)) {
    console.error(`Khong tim thay file cau hinh: ${MY_INI}`);
    process.exit(1);
  }

  if (await checkPort(PORT)) {
    console.log(`MySQL da chay san o ${HOST}:${PORT}.`);
    return;
  }

  console.log(`Dang khoi dong MySQL (${HOST}:${PORT}) ...`);
  const child = spawn(MYSQLD, [`--defaults-file=${MY_INI}`], {
    detached: true,
    stdio: 'ignore',
    windowsHide: true,
  });
  child.unref();

  for (let i = 0; i < 30; i += 1) {
    await new Promise((r) => setTimeout(r, 1000));
    if (await checkPort(PORT)) {
      console.log(`MySQL da san sang tai ${HOST}:${PORT}.`);
      return;
    }
  }
  console.error('Het thoi gian cho. Xem log loi: .mysql/error.log');
  process.exit(1);
}

async function stop() {
  if (!(await checkPort(PORT))) {
    console.log(`MySQL khong chay o ${HOST}:${PORT}.`);
    return;
  }
  if (!fs.existsSync(MYSQLADMIN)) {
    console.error(`Khong tim thay mysqladmin.exe tai: ${MYSQLADMIN}`);
    process.exit(1);
  }
  const args = [`--protocol=tcp`, `-h${HOST}`, `-P${PORT}`, `-u${USER}`];
  if (PASSWORD) args.push(`-p${PASSWORD}`);
  args.push('shutdown');

  const res = spawnSync(MYSQLADMIN, args, { encoding: 'utf8' });
  if (res.status === 0) {
    console.log('Da dung MySQL.');
  } else {
    console.error('Dung MySQL that bai:', (res.stderr || res.stdout || '').trim());
    process.exit(1);
  }
}

async function status() {
  const up = await checkPort(PORT);
  console.log(`MySQL ${HOST}:${PORT}: ${up ? 'DANG CHAY' : 'khong chay'}`);
}

const cmd = process.argv[2];
const actions = { start, stop, status };
const action = actions[cmd];
if (!action) {
  console.error('Cach dung: node src/dbControl.js <start|stop|status>');
  process.exit(1);
}
action().catch((err) => {
  console.error(err.message || err);
  process.exit(1);
});
