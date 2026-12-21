import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { fileURLToPath } from 'node:url';
import { DatabaseSync } from 'node:sqlite';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const DATA_DIR = path.resolve(__dirname, '..', 'data');
const DB_PATH = path.join(DATA_DIR, 'odop.db');

fs.mkdirSync(DATA_DIR, { recursive: true });

export const db = new DatabaseSync(DB_PATH);

db.exec(`
  CREATE TABLE IF NOT EXISTS users (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    username TEXT UNIQUE NOT NULL COLLATE NOCASE,
    password_hash TEXT NOT NULL,
    salt TEXT NOT NULL,
    role TEXT NOT NULL DEFAULT 'user',
    created_at TEXT NOT NULL DEFAULT (datetime('now'))
  );

  CREATE TABLE IF NOT EXISTS sessions (
    token TEXT PRIMARY KEY,
    user_id INTEGER NOT NULL,
    username TEXT NOT NULL,
    role TEXT NOT NULL,
    expires_at INTEGER NOT NULL,
    created_at TEXT NOT NULL DEFAULT (datetime('now')),
    FOREIGN KEY (user_id) REFERENCES users(id) ON DELETE CASCADE
  );
`);

function hashPassword(password, salt = crypto.randomBytes(16).toString('hex')) {
  const hash = crypto.scryptSync(password, salt, 64).toString('hex');
  return { hash, salt };
}

function verifyPassword(password, salt, storedHash) {
  const derived = crypto.scryptSync(password, salt, 64);
  const expected = Buffer.from(storedHash, 'hex');
  if (derived.length !== expected.length) return false;
  return crypto.timingSafeEqual(derived, expected);
}

export function createUser(username, password, role = 'user') {
  const cleanUser = String(username || '').trim();
  if (cleanUser.length < 3) throw new Error('Username must be at least 3 characters.');
  if (String(password || '').length < 6) throw new Error('Password must be at least 6 characters.');
  const { hash, salt } = hashPassword(password);
  const stmt = db.prepare('INSERT INTO users (username, password_hash, salt, role) VALUES (?, ?, ?, ?)');
  try {
    const info = stmt.run(cleanUser, hash, salt, role);
    return { id: Number(info.lastInsertRowid), username: cleanUser, role };
  } catch (err) {
    if (String(err.message).includes('UNIQUE')) {
      throw new Error('Username already exists.');
    }
    throw err;
  }
}

export function verifyUser(username, password) {
  const row = db.prepare('SELECT id, username, password_hash, salt, role FROM users WHERE username = ?').get(String(username || '').trim());
  if (!row) return null;
  if (!verifyPassword(String(password || ''), row.salt, row.password_hash)) return null;
  return { id: row.id, username: row.username, role: row.role };
}

const SESSION_TTL_MS = 24 * 60 * 60 * 1000; // 24 hours

export function createSession(user) {
  const token = crypto.randomBytes(32).toString('hex');
  const expiresAt = Date.now() + SESSION_TTL_MS;
  db.prepare('INSERT INTO sessions (token, user_id, username, role, expires_at) VALUES (?, ?, ?, ?, ?)')
    .run(token, user.id, user.username, user.role, expiresAt);
  return { token, expiresAt };
}

export function getSession(token) {
  if (!token) return null;
  const row = db.prepare('SELECT token, user_id, username, role, expires_at FROM sessions WHERE token = ?').get(token);
  if (!row) return null;
  if (row.expires_at <= Date.now()) {
    deleteSession(token);
    return null;
  }
  return { token: row.token, userId: row.user_id, username: row.username, role: row.role, expiresAt: row.expires_at };
}

export function deleteSession(token) {
  if (!token) return;
  db.prepare('DELETE FROM sessions WHERE token = ?').run(token);
}

export function cleanupExpiredSessions() {
  db.prepare('DELETE FROM sessions WHERE expires_at <= ?').run(Date.now());
}

// Seed default admin account if no users exist yet
const countRow = db.prepare('SELECT COUNT(*) AS count FROM users').get();
if (countRow.count === 0) {
  createUser('admin', 'admin123', 'admin');
  console.log('Seeded default account -> username: admin | password: admin123 (change after first login)');
}
