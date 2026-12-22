// Giáo viên quản lý tài khoản sinh viên: /api/teacher/students/*
const express = require('express');
const { db } = require('./db');
const auth = require('./auth');

const router = express.Router();
router.use(express.json({ limit: '2mb' }));

const PW_N = 4096;   // độ khó scrypt cho mật khẩu sinh viên (nhập hàng loạt vẫn nhanh)
const USER_RE = /^[A-Za-z0-9._-]{2,40}$/;

const qByName = db.prepare('SELECT * FROM students WHERE username = ?');
const qById = db.prepare('SELECT * FROM students WHERE id = ?');
const qIns = db.prepare(`INSERT INTO students (username, full_name, class_name, password_hash)
  VALUES (@username, @full_name, @class_name, @password_hash)`);
const qUpd = db.prepare('UPDATE students SET full_name = @full_name, class_name = @class_name WHERE id = @id');
const qPw = db.prepare('UPDATE students SET password_hash = ? WHERE id = ?');
const qActive = db.prepare('UPDATE students SET active = ? WHERE id = ?');
require('./assign');   // tạo bảng assignments (đề kiểm tra / thi đã phát) nếu chưa có
const qDelStudent = db.prepare('DELETE FROM students WHERE id = ?');
const qDelAssign = db.prepare('DELETE FROM assignments WHERE student_id = ?');
// xóa tài khoản kèm đề đã phát (bài nộp cũ vẫn giữ)
const qDel = { run: (id) => { qDelAssign.run(id); return qDelStudent.run(id); } };

const view = (s) => ({
  id: s.id, username: s.username, full_name: s.full_name, class_name: s.class_name,
  active: !!s.active, created_at: s.created_at, last_login: s.last_login,
  submissions: s.submissions ?? undefined, avg: s.avg ?? undefined,
});

router.get('/', (req, res) => {
  const where = [];
  const p = {};
  if (req.query.class) { where.push('s.class_name = @class'); p.class = String(req.query.class); }
  if (req.query.q) {
    where.push('(s.username LIKE @q OR s.full_name LIKE @q)');
    p.q = `%${String(req.query.q).trim()}%`;
  }
  const rows = db.prepare(`SELECT s.*, COUNT(b.id) submissions, AVG(CASE WHEN b.status='done' THEN b.score END) avg
    FROM students s LEFT JOIN submissions b ON b.student_id = s.id
    ${where.length ? 'WHERE ' + where.join(' AND ') : ''}
    GROUP BY s.id ORDER BY s.class_name, s.username`).all(p);
  res.json(rows.map(view));
});

router.get('/classes', (req, res) => {
  res.json(db.prepare(`SELECT class_name c, COUNT(*) n FROM students GROUP BY class_name ORDER BY class_name`).all());
});

function validate({ username, full_name: fullName }) {
  if (!USER_RE.test(username || '')) return 'Tên đăng nhập 2–40 ký tự: chữ không dấu, số, . _ -';
  if (!fullName) return 'Thiếu họ tên';
  return null;
}

router.post('/', (req, res) => {
  const b = req.body || {};
  const st = {
    username: String(b.username || '').trim(), full_name: String(b.full_name || '').trim().slice(0, 100),
    class_name: String(b.class_name || '').trim().slice(0, 40),
  };
  const err = validate(st);
  if (err) return res.status(400).json({ error: err });
  if (qByName.get(st.username)) return res.status(400).json({ error: `Đã có tài khoản ${st.username}` });
  const password = String(b.password || '').trim() || auth.randomPassword();
  const info = qIns.run({ ...st, password_hash: auth.hashPassword(password, PW_N) });
  res.json({ student: view(qById.get(info.lastInsertRowid)), password });
});

// Nhập hàng loạt: mỗi dòng "tên đăng nhập | họ tên | lớp | mật khẩu (tùy chọn)", phân cách bằng Tab, ; hoặc ,
// (dán thẳng từ Excel được). Dòng đã có tài khoản: cập nhật họ tên/lớp (không đổi mật khẩu trừ khi có cột mật khẩu).
router.post('/import', (req, res) => {
  const text = String((req.body || {}).text || '');
  const defClass = String((req.body || {}).class_name || '').trim();
  const created = [];
  const errors = [];
  let updated = 0;
  const tx = db.transaction(() => {
    text.split(/\r?\n/).forEach((line, i) => {
      if (!line.trim()) return;
      const cols = line.split(line.includes('\t') ? '\t' : /[;,]/).map((x) => x.trim());
      if (i === 0 && /^(tài khoản|tai khoan|tên đăng nhập|ten dang nhap|username|account|mã sv|mã sinh viên|ma sv|mssv|stt)$/i.test(cols[0])) return; // dòng tiêu đề
      const [username, fullName, cls, pw] = cols;
      const st = { username, full_name: (fullName || '').slice(0, 100), class_name: (cls || defClass).slice(0, 40) };
      const err = validate(st);
      if (err) { errors.push(`Dòng ${i + 1}: ${err}`); return; }
      const old = qByName.get(username);
      if (old) {
        qUpd.run({ id: old.id, full_name: st.full_name, class_name: st.class_name });
        if (pw) qPw.run(auth.hashPassword(pw, PW_N), old.id);
        updated++;
        return;
      }
      const password = pw || auth.randomPassword();
      qIns.run({ ...st, password_hash: auth.hashPassword(password, PW_N) });
      created.push({ ...st, password });
    });
  });
  tx();
  res.json({ created, updated, errors });
});

router.put('/:id', (req, res) => {
  const s = qById.get(Number(req.params.id));
  if (!s) return res.status(404).json({ error: 'Không có tài khoản' });
  const b = req.body || {};
  const fullName = typeof b.full_name === 'string' ? b.full_name.trim().slice(0, 100) : s.full_name;
  const cls = typeof b.class_name === 'string' ? b.class_name.trim().slice(0, 40) : s.class_name;
  if (!fullName) return res.status(400).json({ error: 'Thiếu họ tên' });
  qUpd.run({ id: s.id, full_name: fullName, class_name: cls });
  if (typeof b.active === 'boolean') {
    qActive.run(b.active ? 1 : 0, s.id);
    if (!b.active) auth.endUserSessions('student', s.id);
  }
  res.json(view(qById.get(s.id)));
});

function resetOne(s, pw) {
  const password = String(pw || '').trim() || auth.randomPassword();
  qPw.run(auth.hashPassword(password, PW_N), s.id);
  auth.endUserSessions('student', s.id);
  return password;
}

router.post('/:id/reset', (req, res) => {
  const s = qById.get(Number(req.params.id));
  if (!s) return res.status(404).json({ error: 'Không có tài khoản' });
  res.json({ username: s.username, password: resetOne(s, (req.body || {}).password) });
});

router.delete('/:id', (req, res) => {
  const s = qById.get(Number(req.params.id));
  if (!s) return res.status(404).json({ error: 'Không có tài khoản' });
  auth.endUserSessions('student', s.id);
  qDel.run(s.id);   // bài nộp cũ vẫn giữ (có họ tên/mã SV riêng)
  res.json({ ok: true });
});

// Thao tác nhiều tài khoản: khóa / mở / đặt lại mật khẩu / xóa
router.post('/bulk', (req, res) => {
  const { ids, action } = req.body || {};
  const list = (Array.isArray(ids) ? ids : []).map(Number).map((id) => qById.get(id)).filter(Boolean);
  const out = [];
  const tx = db.transaction(() => {
    for (const s of list) {
      if (action === 'lock' || action === 'unlock') {
        qActive.run(action === 'unlock' ? 1 : 0, s.id);
        if (action === 'lock') auth.endUserSessions('student', s.id);
      } else if (action === 'reset') {
        out.push({ username: s.username, full_name: s.full_name, class_name: s.class_name, password: resetOne(s) });
      } else if (action === 'delete') {
        auth.endUserSessions('student', s.id);
        qDel.run(s.id);
      }
    }
  });
  tx();
  res.json({ ok: true, count: list.length, passwords: out });
});

module.exports = router;
