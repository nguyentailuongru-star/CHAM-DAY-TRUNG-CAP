// Mật khẩu + phiên đăng nhập (giáo viên & sinh viên). Phiên lưu SQLite.
const crypto = require('crypto');
const { db } = require('./db');

const SESSION_HOURS = { teacher: 12, student: 10 };
const COOKIE = { teacher: 'tsid', student: 'ssid' };

// Băm mật khẩu: "s1$N$salt$hash" (scrypt). Sinh viên dùng N nhỏ hơn để nhập hàng loạt nhanh.
function hashPassword(pw, N = 16384) {
  const salt = crypto.randomBytes(12).toString('hex');
  const h = crypto.scryptSync(String(pw), salt, 32, { N }).toString('hex');
  return `s1$${N}$${salt}$${h}`;
}

function verifyPassword(pw, stored) {
  const [v, n, salt, h] = String(stored || '').split('$');
  if (v !== 's1' || !h) return false;
  const a = crypto.scryptSync(String(pw || ''), salt, 32, { N: Number(n) });
  const b = Buffer.from(h, 'hex');
  return a.length === b.length && crypto.timingSafeEqual(a, b);
}

// Mật khẩu ngẫu nhiên dễ đọc (bỏ ký tự dễ nhầm 0/O, 1/l/I)
function randomPassword(len = 6) {
  const chars = 'abcdefghjkmnpqrstuvwxyz23456789';
  return Array.from(crypto.randomBytes(len), (b) => chars[b % chars.length]).join('');
}

function getCookie(req, name) {
  const m = (req.headers.cookie || '').split(';').map((c) => c.trim().split('='))
    .find(([k]) => k === name);
  return m ? decodeURIComponent(m.slice(1).join('=')) : null;
}

const qIns = db.prepare('INSERT INTO sessions (token, kind, user_id, expires_at) VALUES (?, ?, ?, ?)');
const qGet = db.prepare('SELECT * FROM sessions WHERE token = ? AND kind = ?');
const qDel = db.prepare('DELETE FROM sessions WHERE token = ?');
const qDelUser = db.prepare('DELETE FROM sessions WHERE kind = ? AND user_id = ?');
const qGc = db.prepare('DELETE FROM sessions WHERE expires_at < ?');

function startSession(res, kind, userId = null) {
  qGc.run(Date.now());
  const t = crypto.randomBytes(24).toString('hex');
  const hours = SESSION_HOURS[kind];
  qIns.run(t, kind, userId, Date.now() + hours * 3600e3);
  res.setHeader('Set-Cookie', `${COOKIE[kind]}=${t}; HttpOnly; SameSite=Lax; Path=/; Max-Age=${hours * 3600}`);
}

function session(req, kind) {
  const t = getCookie(req, COOKIE[kind]);
  if (!t) return null;
  const s = qGet.get(t, kind);
  if (!s) return null;
  if (s.expires_at < Date.now()) { qDel.run(t); return null; }
  return s;
}

function endSession(req, res, kind) {
  const t = getCookie(req, COOKIE[kind]);
  if (t) qDel.run(t);
  res.setHeader('Set-Cookie', `${COOKIE[kind]}=; HttpOnly; Path=/; Max-Age=0`);
}

const endUserSessions = (kind, userId) => qDelUser.run(kind, userId);

// Chống dò mật khẩu: trễ dần theo số lần sai từ cùng IP
const fails = new Map();
async function throttle(req) {
  const ip = req.socket.remoteAddress;
  const n = fails.get(ip) || 0;
  if (n > 4) await new Promise((r) => setTimeout(r, Math.min(5000, (n - 4) * 1000)));
}
const loginFailed = (req) => fails.set(req.socket.remoteAddress, (fails.get(req.socket.remoteAddress) || 0) + 1);
const loginOk = (req) => fails.delete(req.socket.remoteAddress);

module.exports = {
  hashPassword, verifyPassword, randomPassword, startSession, session, endSession, endUserSessions,
  throttle, loginFailed, loginOk,
};
