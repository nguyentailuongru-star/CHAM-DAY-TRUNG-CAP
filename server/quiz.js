// Trắc nghiệm trên web: đề là file JSON trong QUIZ_DIR/{On_tap,Kiem_tra,Thi}/<MÃ>.json, chấm ngay trên Node.
//
// Cấu trúc file đề (xem data/TRAC_NGHIEM/README.md):
//   { "title": "...", "description": "...", "time_limit_min": 20, "max_score": 10,
//     "attempts": 0,                 // số lần làm tối đa (0 = không giới hạn) – bộ kiểm tra / thi luôn là 1
//     "show_answers": true,          // sau khi nộp được xem đáp án đúng (bộ kiểm tra / thi luôn tắt)
//     "shuffle_questions": true, "shuffle_options": true,
//     "draw": { "1": 10, "2": 10 },  // rút ngẫu nhiên theo chương mỗi lượt làm; hoặc số câu; bỏ trống = toàn bộ
//     "questions": [ { "id": "C1-01", "chapter": 1, "level": "NB", "q": "...", "options": ["..",".."], "answer": 0 } ] }
//
// Bảo mật: đáp án không bao giờ gửi về trình duyệt trước khi nộp; thứ tự câu / phương án do máy chủ xáo và lưu
// theo từng lượt làm; thời hạn tính ở máy chủ (quá giờ -> tự nộp phần đã lưu).
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const cfg = require('./config');
const { db, q } = require('./db');

const GRACE_MS = 60 * 1000;     // trễ mạng khi nộp lúc hết giờ

db.exec(`CREATE TABLE IF NOT EXISTS quiz_attempts (
  id            INTEGER PRIMARY KEY AUTOINCREMENT,
  token         TEXT UNIQUE NOT NULL,
  exercise      TEXT NOT NULL,
  student_id    INTEGER NOT NULL,
  items_json    TEXT NOT NULL,          -- [{ id, perm: [chỉ số phương án gốc theo thứ tự hiển thị] }]
  answers_json  TEXT NOT NULL DEFAULT '{}',
  started_ms    INTEGER NOT NULL,
  deadline_ms   INTEGER,                -- NULL = không giới hạn thời gian
  submission_id INTEGER,
  created_at    TEXT NOT NULL DEFAULT (datetime('now','localtime'))
);
CREATE INDEX IF NOT EXISTS idx_qa_stu ON quiz_attempts(student_id, exercise);`);

const qa = {
  open: db.prepare('SELECT * FROM quiz_attempts WHERE student_id=? AND exercise=? AND submission_id IS NULL ORDER BY id DESC LIMIT 1'),
  byToken: db.prepare('SELECT * FROM quiz_attempts WHERE token=?'),
  insert: db.prepare(`INSERT INTO quiz_attempts (token, exercise, student_id, items_json, started_ms, deadline_ms)
    VALUES (@token, @exercise, @student_id, @items_json, @started_ms, @deadline_ms)`),
  save: db.prepare('UPDATE quiz_attempts SET answers_json=? WHERE id=?'),
  close: db.prepare('UPDATE quiz_attempts SET submission_id=? WHERE id=?'),
  expired: db.prepare('SELECT * FROM quiz_attempts WHERE submission_id IS NULL AND deadline_ms IS NOT NULL AND deadline_ms < ?'),
  used: db.prepare(`SELECT COUNT(*) n FROM submissions WHERE student_id=? AND exercise=? AND status IN ('done','queued','grading')`),
};

// ---------------------------------------------------------------- đọc đề
const cache = new Map();   // ex -> { mtime, quiz }
function srcPath(ex) { return cfg.srcPath(ex); }

function validate(z) {
  if (!z || typeof z !== 'object' || !Array.isArray(z.questions) || !z.questions.length) throw new Error('File đề phải có mảng "questions"');
  const ids = new Set();
  z.questions.forEach((x, i) => {
    const where = `Câu ${i + 1}`;
    if (!x || typeof x.q !== 'string' || !x.q.trim()) throw new Error(`${where}: thiếu nội dung "q"`);
    if (!Array.isArray(x.options) || x.options.length < 2) throw new Error(`${where}: cần ít nhất 2 phương án`);
    if (!Number.isInteger(x.answer) || x.answer < 0 || x.answer >= x.options.length) throw new Error(`${where}: "answer" phải là chỉ số phương án đúng (0 = phương án đầu)`);
    x.id = String(x.id || `Q${i + 1}`);
    if (ids.has(x.id)) throw new Error(`${where}: trùng mã câu ${x.id}`);
    ids.add(x.id);
  });
  return z;
}

function load(ex) {
  const p = srcPath(ex);
  if (!p || !fs.existsSync(p)) return null;
  const mtime = fs.statSync(p).mtimeMs;
  const c = cache.get(ex);
  if (c && c.mtime === mtime) return c.quiz;
  const quiz = validate(JSON.parse(fs.readFileSync(p, 'utf8').replace(/^\uFEFF/, '')));
  cache.set(ex, { mtime, quiz });
  return quiz;
}

const isExam = (ex) => { const s = cfg.setOf(ex); return !!s && s.kind !== 'th'; };
// Quy tắc áp dụng thực tế (bộ kiểm tra / thi: 1 lần, không xem đáp án)
function rules(ex, z = load(ex)) {
  const exam = isExam(ex);
  const n = drawCount(z);
  return {
    title: z.title || ex, description: z.description || '', questions: n, total_bank: z.questions.length,
    time_limit_min: Number(z.time_limit_min) > 0 ? Number(z.time_limit_min) : 0,
    max_score: Number(z.max_score) > 0 ? Number(z.max_score) : 10,
    attempts: exam ? 1 : Math.max(0, parseInt(z.attempts, 10) || 0),
    show_answers: exam ? false : z.show_answers !== false,
  };
}

function drawCount(z) {
  if (typeof z.draw === 'number' && z.draw > 0) return Math.min(z.draw, z.questions.length);
  if (z.draw && typeof z.draw === 'object') {
    return Object.entries(z.draw).reduce((s, [ch, k]) => s + Math.min(Number(k) || 0,
      z.questions.filter((x) => String(x.chapter) === String(ch)).length), 0);
  }
  return z.questions.length;
}

// ---------------------------------------------------------------- xáo đề cho 1 lượt làm
function rnd(n) { return crypto.randomInt(n); }
function shuffle(a) { for (let i = a.length - 1; i > 0; i--) { const j = rnd(i + 1); [a[i], a[j]] = [a[j], a[i]]; } return a; }

function buildItems(z) {
  let qs = z.questions.slice();
  if (typeof z.draw === 'number' && z.draw > 0) qs = shuffle(qs).slice(0, z.draw);
  else if (z.draw && typeof z.draw === 'object') {
    qs = Object.entries(z.draw).flatMap(([ch, k]) => shuffle(qs.filter((x) => String(x.chapter) === String(ch))).slice(0, Number(k) || 0));
    if (z.shuffle_questions === false) qs.sort((a, b) => z.questions.indexOf(a) - z.questions.indexOf(b));
  }
  if (z.shuffle_questions !== false) shuffle(qs);
  return qs.map((x) => {
    const perm = x.options.map((_, i) => i);
    if (z.shuffle_options !== false && !x.fixed_options) shuffle(perm);
    return { id: x.id, perm };
  });
}

function view(ex, a) {
  const z = load(ex);
  const byId = new Map(z.questions.map((x) => [x.id, x]));
  const items = JSON.parse(a.items_json);
  const answers = JSON.parse(a.answers_json || '{}');
  return {
    token: a.token, exercise: ex, ...rules(ex, z), now: Date.now(), deadline: a.deadline_ms || null,
    items: items.map((it, i) => {
      const x = byId.get(it.id);
      return { n: i + 1, q: x ? x.q : '(câu hỏi đã bị xóa khỏi đề)', options: x ? it.perm.map((k) => x.options[k]) : [] };
    }),
    answers,
  };
}

// ---------------------------------------------------------------- chấm
const LETTER = 'ABCDEFGH';
// data: { exercise, items, answers } – dùng lại khi giáo viên "chấm lại" (đề sửa đáp án -> điểm cập nhật)
function grade(data) {
  const ex = data.exercise;
  const z = load(ex);
  if (!z) throw new Error(`Không còn file đề ${ex}.json`);
  const R = rules(ex, z);
  const byId = new Map(z.questions.map((x) => [x.id, x]));
  const items = data.items || [];
  const per = items.length ? R.max_score / items.length : 0;
  let correct = 0;
  let blank = 0;
  const criteria = items.map((it, i) => {
    const x = byId.get(it.id);
    const pick = data.answers ? data.answers[String(i + 1)] : undefined;
    const has = Number.isInteger(pick) && pick >= 0 && pick < it.perm.length;
    if (!has) blank++;
    const ok = !!x && has && it.perm[pick] === x.answer;
    if (ok) correct++;
    const shown = x ? it.perm.indexOf(x.answer) : -1;
    const errors = [];
    if (!ok && x) {
      errors.push(has ? `Đã chọn ${LETTER[pick]}. ${x.options[it.perm[pick]]}` : 'Chưa trả lời');
      errors.push(`Đáp án đúng: ${LETTER[shown]}. ${x.options[x.answer]}`);
    }
    return { description: `Câu ${i + 1}. ${x ? x.q : '(câu đã bị xóa)'}`, points: Math.round(per * 100) / 100,
      earned: ok ? Math.round(per * 100) / 100 : 0, passed: ok, errors, hard: false, qid: it.id };
  });
  const score = Math.round(correct * per * 100) / 100;
  return { score, max_score: R.max_score, criteria, errors: [],
    quiz: { correct, total: items.length, blank, show_answers: R.show_answers } };
}

function gradeFile(p) { return grade(JSON.parse(fs.readFileSync(p, 'utf8'))); }

// ---------------------------------------------------------------- lượt làm
class QuizError extends Error {}

function used(studentId, ex) { return qa.used.get(studentId, ex).n; }

function state(student, ex) {
  const z = load(ex);
  if (!z) return null;
  finalizeExpired();
  const R = rules(ex, z);
  const open = qa.open.get(student.id, ex);
  const n = used(student.id, ex);
  return { ...R, used: n, can_start: !!open || !R.attempts || n < R.attempts, in_progress: !!open,
    deadline: open ? open.deadline_ms : null };
}

function start(student, ex) {
  const z = load(ex);
  if (!z) throw new QuizError('Không có đề này');
  finalizeExpired();
  const open = qa.open.get(student.id, ex);
  if (open) return view(ex, open);              // đang làm dở -> làm tiếp (giữ nguyên giờ kết thúc)
  const R = rules(ex, z);
  if (R.attempts && used(student.id, ex) >= R.attempts) {
    throw new QuizError(R.attempts === 1 ? 'Bạn đã làm bài này (chỉ được làm 1 lần).' : `Bạn đã dùng hết ${R.attempts} lần làm bài.`);
  }
  const now = Date.now();
  const a = {
    token: crypto.randomBytes(12).toString('hex'), exercise: ex, student_id: student.id,
    items_json: JSON.stringify(buildItems(z)), started_ms: now,
    deadline_ms: R.time_limit_min ? now + R.time_limit_min * 60000 : null,
  };
  qa.insert.run(a);
  return view(ex, qa.byToken.get(a.token));
}

function cleanAnswers(a, answers) {
  const n = JSON.parse(a.items_json).length;
  const out = {};
  for (const [k, v] of Object.entries(answers || {})) {
    const i = parseInt(k, 10);
    if (i >= 1 && i <= n && Number.isInteger(v) && v >= 0 && v < 8) out[String(i)] = v;
  }
  return out;
}

function ownAttempt(student, token) {
  const a = qa.byToken.get(String(token || ''));
  if (!a || a.student_id !== student.id) throw new QuizError('Không tìm thấy lượt làm bài');
  if (a.submission_id) throw new QuizError('Bài đã nộp');
  return a;
}

function save(student, token, answers) {
  const a = ownAttempt(student, token);
  if (a.deadline_ms && Date.now() > a.deadline_ms + GRACE_MS) {
    const tok = finalize(a, null);
    throw Object.assign(new QuizError('Đã hết giờ – bài đã được tự động nộp.'), { submission: tok });
  }
  qa.save.run(JSON.stringify(cleanAnswers(a, answers)), a.id);
  return { ok: true };
}

// Nộp: quá hạn thì chỉ tính phần đã lưu trước giờ kết thúc
function submit(student, token, answers, ip) {
  const a = ownAttempt(student, token);
  const late = a.deadline_ms && Date.now() > a.deadline_ms + GRACE_MS;
  return finalize(a, late ? null : cleanAnswers(a, answers), ip);
}

const qStu = db.prepare('SELECT * FROM students WHERE id = ?');
function finalize(a, answers, ip) {
  const s = qStu.get(a.student_id) || { id: a.student_id, full_name: '', username: '', class_name: '' };
  const ans = answers || JSON.parse(a.answers_json || '{}');
  const data = { exercise: a.exercise, attempt: a.token, items: JSON.parse(a.items_json), answers: ans,
    started_ms: a.started_ms, deadline_ms: a.deadline_ms, submitted_ms: Date.now(), auto: !answers };
  fs.mkdirSync(cfg.SUBMISSION_DIR, { recursive: true });
  const stored = path.join(cfg.SUBMISSION_DIR, `${Date.now()}-${crypto.randomBytes(6).toString('hex')}.json`);
  fs.writeFileSync(stored, JSON.stringify(data), 'utf8');
  const token = crypto.randomBytes(12).toString('hex');
  const tx = db.transaction(() => {
    const id = Number(q.insert.run({
      token, exercise: a.exercise, student_id: s.id, student_name: s.full_name, student_code: s.username,
      class_name: s.class_name, original_name: answers ? 'Bài trắc nghiệm (nộp trên web)' : 'Bài trắc nghiệm (tự nộp khi hết giờ)',
      stored_path: stored, client_ip: ip || null,
    }).lastInsertRowid);
    qa.close.run(id, a.id);
    try {
      const r = grade(data);
      q.done.run({ id, score: r.score, max_score: r.max_score, result_json: JSON.stringify(r) });
    } catch (e) { q.fail.run({ id, error: e.message }); }
    return id;
  });
  tx();
  return token;
}

let lastSweep = 0;
function finalizeExpired() {
  const now = Date.now();
  if (now - lastSweep < 5000) return;
  lastSweep = now;
  for (const a of qa.expired.all(now - GRACE_MS)) {
    try { finalize(a, null); } catch (e) { console.log(`[quiz] tự nộp ${a.token}: ${e.message}`); }
  }
}
setInterval(finalizeExpired, 30000).unref();

// Học viên đang làm dở (cho trang giáo viên)
const qInProgress = db.prepare(`SELECT a.exercise, a.started_ms, a.deadline_ms, a.answers_json, a.items_json,
  s.username, s.full_name, s.class_name FROM quiz_attempts a JOIN students s ON s.id = a.student_id
  WHERE a.submission_id IS NULL ORDER BY a.id DESC`);
function inProgress() {
  finalizeExpired();
  return qInProgress.all().map((r) => ({ exercise: r.exercise, code: r.username, name: r.full_name, class: r.class_name,
    started: r.started_ms, deadline: r.deadline_ms, answered: Object.keys(JSON.parse(r.answers_json || '{}')).length,
    total: JSON.parse(r.items_json).length }));
}

// Cho trang giáo viên: thông tin + thống kê từng câu (tỷ lệ trả lời đúng)
function teacherInfo(ex) {
  const z = load(ex);
  const R = rules(ex, z);
  const stat = new Map();
  for (const r of db.prepare(`SELECT result_json FROM submissions WHERE exercise=? AND status='done'`).all(ex)) {
    try {
      for (const c of JSON.parse(r.result_json).criteria) {
        if (!c.qid) continue;
        const s = stat.get(c.qid) || { n: 0, ok: 0 };
        s.n++; if (c.passed) s.ok++;
        stat.set(c.qid, s);
      }
    } catch { /* bỏ qua */ }
  }
  return { id: ex, ...R, per_attempt: R.questions, draw: z.draw || null,
    questions: z.questions.map((x) => ({ id: x.id, chapter: x.chapter ?? null, level: x.level || '', q: x.q, options: x.options,
      answer: x.answer, stat: stat.get(x.id) || { n: 0, ok: 0 } })) };
}

function title(ex) { try { return (load(ex) || {}).title || ''; } catch { return ''; } }

module.exports = { load, validate, rules, state, start, save, submit, grade, gradeFile, teacherInfo, inProgress, title,
  srcPath, QuizError };
