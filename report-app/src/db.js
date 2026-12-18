'use strict';

const mysql = require('mysql2/promise');
const path = require('path');
require('dotenv').config({ path: path.join(__dirname, '..', '.env') });

const useSsl = process.env.DB_SSL === 'true'
  || (process.env.DB_HOST || '').includes('tidbcloud.com');

const BASE = {
  host: process.env.DB_HOST || '127.0.0.1',
  port: Number(process.env.DB_PORT || 3306),
  user: process.env.DB_USER || 'root',
  password: process.env.DB_PASSWORD || '',
  charset: 'utf8mb4',
  dateStrings: true,
  waitForConnections: true,
  connectionLimit: 10,
  multipleStatements: false,
  // MySQL 8+/26 dung caching_sha2_password; cho phep lay public key tren ket noi
  // noi bo (khong TLS) de tranh loi PUBLIC_KEY_RETRIEVAL_NOT_ALLOWED.
  allowPublicKeyRetrieval: true,
  ...(useSsl ? { ssl: { minVersion: 'TLSv1.2', rejectUnauthorized: true } } : {}),
};

const DB_NAME = process.env.DB_NAME || 'weekly_report';

let pool = null;

function getPool() {
  if (!pool) {
    pool = mysql.createPool({ ...BASE, database: DB_NAME });
  }
  return pool;
}

async function query(sql, params) {
  const [rows] = await getPool().query(sql, params || []);
  return rows;
}

/**
 * Chay transaction. callback nhan vao 1 connection.
 */
async function withTransaction(fn) {
  const conn = await getPool().getConnection();
  try {
    await conn.beginTransaction();
    const result = await fn(conn);
    await conn.commit();
    return result;
  } catch (err) {
    try { await conn.rollback(); } catch (_) { /* ignore */ }
    throw err;
  } finally {
    conn.release();
  }
}

async function testConnection() {
  const rows = await query('SELECT 1 AS ok');
  return rows[0] && rows[0].ok === 1;
}

module.exports = { BASE, DB_NAME, getPool, query, withTransaction, testConnection };
