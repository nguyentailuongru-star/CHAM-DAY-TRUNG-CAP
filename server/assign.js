// Phát đề cho bộ kiểm tra / thi KTHP: mỗi sinh viên nhận đúng 1 đề trong mỗi bộ (word-kt, word-thi, excel-kt, …).
//
// Cân bằng: mỗi lần phát, sinh viên nhận đề đang có ÍT người nhận nhất trong nhóm (lớp được chọn, hoặc mọi SV)
// -> phát hết lượt các đề rồi mới lặp lại; 60 đề cho 100 SV thì mỗi đề tối đa 2 người.
//   - ngẫu nhiên: chọn ngẫu nhiên trong các đề ít người nhận nhất
//   - tuần tự:   chọn đề có số thứ tự nhỏ nhất trong các đề ít người nhận nhất (SV xếp theo lớp, mã SV)
//                -> KTW01, KTW02, … KTW60, KTW01, …
// Bộ thực hành (th) không phát đề: sinh viên thấy mọi bài.
const crypto = require('crypto');
const cfg = require('./config');
const { db } = require('./db');
const meta = require('./meta');

db.exec(`
CREATE TABLE IF NOT EXISTS assignments (
  set_key     TEXT NOT NULL,                 -- vd 'word-kt'
  student_id  INTEGER NOT NULL,
  exercise    TEXT NOT NULL,                 -- vd 'KTW05'
  mode        TEXT NOT NULL DEFAULT 'random', -- random | sequential | manual
  assigned_at TEXT NOT NULL DEFAULT (datetime('now','localtime')),
  PRIMARY KEY (set_key, student_id)
);
CREATE INDEX IF NOT EXISTS idx_asg_student ON assignments(student_id);
`);

const MODES = ['random', 'sequential'];
const isExamSet = (key) => { const s = cfg.setByKey(key); return !!s && s.kind !== 'th'; };
const examSets = () => cfg.SETS.filter((s) => s.kind !== 'th');

// Các đề được phát: mọi bài của bộ, trừ bài giáo viên ẩn riêng (theo thứ tự số)
function pool(setKey) {
  const all = meta.load();
  return cfg.setExercises(setKey).filter((ex) => meta.get(ex, all).visible);
}

const qGet = db.prepare('SELECT exercise FROM assignments WHERE set_key = ? AND student_id = ?');
const qOfStudent = db.prepare('SELECT set_key, exercise FROM assignments WHERE student_id = ?');
const qPut = db.prepare(`INSERT INTO assignments (set_key, student_id, exercise, mode) VALUES (?, ?, ?, ?)
  ON CONFLICT(set_key, student_id) DO UPDATE SET exercise = excluded.exercise, mode = excluded.mode,
  assigned_at = datetime('now','localtime')`);
const qDel = db.prepare('DELETE FROM assignments WHERE set_key = ? AND student_id = ?');

// Đề được phát cho SV trong bộ (null nếu chưa phát)
function assignedFor(studentId, setKey) {
  const r = studentId ? qGet.get(setKey, studentId) : null;
  return r ? r.exercise : null;
}

// { 'word-kt': 'KTW05', ... } của 1 SV
function forStudent(studentId) {
  return Object.fromEntries(qOfStudent.all(studentId).map((r) => [r.set_key, r.exercise]));
}

// Sinh viên (đang hoạt động) trong phạm vi: 1 lớp hoặc tất cả
function scopeStudents(cls) {
  return db.prepare(`SELECT id, username, full_name, class_name FROM students WHERE active = 1
    ${cls ? 'AND class_name = ?' : ''} ORDER BY class_name, username COLLATE NOCASE`).all(...(cls ? [cls] : []));
}

function current(setKey, ids) {
  if (!ids.length) return new Map();
  const rows = db.prepare(`SELECT student_id, exercise FROM assignments WHERE set_key = ?
    AND student_id IN (${ids.map(() => '?').join(',')})`).all(setKey, ...ids);
  return new Map(rows.map((r) => [r.student_id, r.exercise]));
}

/**
 * Phát đề cho bộ setKey.
 *   mode: 'random' | 'sequential'; cls: lớp ('' = mọi SV); redo: true = phát lại toàn bộ (xóa đề cũ trong phạm vi)
 * Chỉ phát cho SV chưa có đề (hoặc mọi SV nếu redo). Trả về thống kê.
 */
function distribute(setKey, { mode = 'random', cls = '', redo = false } = {}) {
  if (!isExamSet(setKey)) throw new Error('Chỉ phát đề cho bộ kiểm tra / thi KTHP');
  if (!MODES.includes(mode)) mode = 'random';
  const exs = pool(setKey);
  if (!exs.length) throw new Error('Bộ này chưa có đề nào (hoặc đã ẩn hết)');
  const students = scopeStudents(cls);
  const run = db.transaction(() => {
    if (redo) students.forEach((s) => qDel.run(setKey, s.id));
    const have = current(setKey, students.map((s) => s.id));
    // số người đang nhận mỗi đề trong phạm vi (đề không còn trong danh sách -> coi như chưa có đề)
    const count = new Map(exs.map((e) => [e, 0]));
    for (const [, ex] of have) if (count.has(ex)) count.set(ex, count.get(ex) + 1);
    const targets = students.filter((s) => !count.has(have.get(s.id) || ''));
    for (const s of targets) {
      const min = Math.min(...count.values());
      const cands = exs.filter((e) => count.get(e) === min);
      const ex = mode === 'sequential' ? cands[0] : cands[crypto.randomInt(cands.length)];
      qPut.run(setKey, s.id, ex, mode);
      count.set(ex, count.get(ex) + 1);
    }
    return { assigned: targets.length, students: students.length, exercises: exs.length,
      max_per_exercise: Math.max(...count.values()) };
  });
  return run();
}

// Giáo viên đổi / bỏ đề của 1 SV
function setOne(setKey, studentId, ex) {
  if (!isExamSet(setKey)) throw new Error('Bộ không hợp lệ');
  if (!ex) { qDel.run(setKey, studentId); return null; }
  if (!pool(setKey).includes(ex)) throw new Error(`Đề ${ex} không thuộc bộ này`);
  qPut.run(setKey, studentId, ex, 'manual');
  return ex;
}

// Thu hồi đề của mọi SV trong phạm vi
function clear(setKey, cls = '') {
  const ids = scopeStudents(cls).map((s) => s.id);
  const del = db.transaction(() => ids.forEach((id) => qDel.run(setKey, id)));
  del();
  return ids.length;
}

// Danh sách SV trong phạm vi kèm đề được phát
function list(setKey, cls = '') {
  const students = scopeStudents(cls);
  const have = current(setKey, students.map((s) => s.id));
  const at = new Map(db.prepare('SELECT student_id, assigned_at, mode FROM assignments WHERE set_key = ?').all(setKey)
    .map((r) => [r.student_id, r]));
  return students.map((s) => ({ ...s, exercise: have.get(s.id) || null,
    assigned_at: (at.get(s.id) || {}).assigned_at || null, mode: (at.get(s.id) || {}).mode || null }));
}

// Thống kê các bộ kiểm tra / thi trong phạm vi
function summary(cls = '') {
  const students = scopeStudents(cls);
  return examSets().map((s) => {
    const exs = pool(s.key);
    const have = current(s.key, students.map((x) => x.id));
    const count = new Map();
    for (const [, ex] of have) if (exs.includes(ex)) count.set(ex, (count.get(ex) || 0) + 1);
    return { key: s.key, type: s.type, kind: s.kind, label: s.label, exercises: exs.length,
      students: students.length, assigned: [...count.values()].reduce((a, b) => a + b, 0),
      max_per_exercise: count.size ? Math.max(...count.values()) : 0 };
  });
}

module.exports = { MODES, isExamSet, pool, assignedFor, forStudent, distribute, setOne, clear, list, summary };
