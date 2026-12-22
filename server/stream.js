// API chiếu màn hình + giơ tay / đặt câu hỏi.
//   Sinh viên (và giáo viên xem thử): /api/stream/*
//   Giáo viên điều khiển:             /api/teacher/screen/*
const express = require('express');
const { db } = require('./db');
const auth = require('./auth');
const screen = require('./screen');

const MAX_QUESTION = 500;
const MAX_OPEN_QUESTIONS = 3;
const ASK_COOLDOWN_MS = 10000;

const qOpenHand = db.prepare(`SELECT id FROM stream_interactions WHERE student_id = ? AND kind = 'hand' AND status = 'open'`);
const qInsert = db.prepare(`INSERT INTO stream_interactions (student_id, kind, content, client_ip) VALUES (?, ?, ?, ?)`);
const qLower = db.prepare(`UPDATE stream_interactions SET status = 'cancelled', handled_at = datetime('now','localtime')
  WHERE student_id = ? AND kind = 'hand' AND status = 'open'`);
const qMyQuestions = db.prepare(`SELECT id, content, status, created_at FROM stream_interactions
  WHERE student_id = ? AND kind = 'question' AND created_at >= datetime('now','localtime','-12 hours')
  ORDER BY id DESC LIMIT 10`);
const qOpenQuestions = db.prepare(`SELECT COUNT(*) n FROM stream_interactions WHERE student_id = ? AND kind = 'question' AND status = 'open'`);
const qOpenAll = db.prepare(`SELECT i.id, i.kind, i.content, i.created_at, i.client_ip,
  s.username, s.full_name, s.class_name FROM stream_interactions i LEFT JOIN students s ON s.id = i.student_id
  WHERE i.status = 'open' ORDER BY i.id`);
const qMaxId = db.prepare(`SELECT MAX(id) m FROM stream_interactions`);
const qDone = db.prepare(`UPDATE stream_interactions SET status = 'done', handled_at = datetime('now','localtime')
  WHERE id = ? AND status = 'open'`);
const qDoneAll = db.prepare(`UPDATE stream_interactions SET status = 'done', handled_at = datetime('now','localtime')
  WHERE status = 'open'`);

const lastAsk = new Map(); // student_id -> thời điểm hỏi gần nhất (chống gửi dồn)

function studentState(id) {
  return { hand: !!qOpenHand.get(id), questions: qMyQuestions.all(id) };
}

// ---------------------------------------------------------------------------
//  Sinh viên
// ---------------------------------------------------------------------------
function studentRouter(currentStudent) {
  const r = express.Router();
  const form = express.urlencoded({ extended: false, limit: '8kb' });

  // Luồng hình: sinh viên đã đăng nhập hoặc giáo viên (xem thử)
  r.get('/live', (req, res) => {
    if (!currentStudent(req) && !auth.session(req, 'teacher')) return res.status(401).json({ error: 'Chưa đăng nhập' });
    screen.proxy(req, res);
  });

  // Trạng thái gọn cho nút "Màn hình GV" trên trang sinh viên
  r.get('/status', async (req, res) => {
    const st = screen.running() ? await screen.status() : null;
    res.json({ live: !!(st && st.live) });
  });

  const need = (req, res, next) => {
    const s = currentStudent(req);
    if (!s) return res.status(401).json({ ok: false, message: 'Bạn cần đăng nhập tài khoản sinh viên để giơ tay hoặc đặt câu hỏi.' });
    req.student = s;
    res.set('Cache-Control', 'no-store');
    next();
  };

  r.get('/me', need, (req, res) => res.json({ ok: true, ...studentState(req.student.id) }));

  r.post('/hand', need, form, (req, res) => {
    if (!qOpenHand.get(req.student.id)) qInsert.run(req.student.id, 'hand', null, req.socket.remoteAddress);
    res.json({ ok: true, ...studentState(req.student.id) });
  });

  r.post('/hand/lower', need, form, (req, res) => {
    qLower.run(req.student.id);
    res.json({ ok: true, ...studentState(req.student.id) });
  });

  r.post('/ask', need, form, (req, res) => {
    const id = req.student.id;
    const content = String((req.body || {}).content || '').replace(/\s+/g, ' ').trim();
    let message = null;
    if (!content) message = 'Hãy nhập nội dung câu hỏi.';
    else if (content.length > MAX_QUESTION) message = `Câu hỏi tối đa ${MAX_QUESTION} ký tự.`;
    else if (Date.now() - (lastAsk.get(id) || 0) < ASK_COOLDOWN_MS) message = 'Bạn vừa gửi câu hỏi, chờ vài giây rồi gửi tiếp.';
    else if (qOpenQuestions.get(id).n >= MAX_OPEN_QUESTIONS) message = `Bạn đang có ${MAX_OPEN_QUESTIONS} câu hỏi chờ trả lời.`;
    if (!message) {
      qInsert.run(id, 'question', content, req.socket.remoteAddress);
      lastAsk.set(id, Date.now());
    }
    res.json({ ok: !message, message, ...studentState(id) });
  });

  return r;
}

// ---------------------------------------------------------------------------
//  Giáo viên (router được gắn sau bước kiểm tra đăng nhập giáo viên)
// ---------------------------------------------------------------------------
const teacherRouter = express.Router();
teacherRouter.use(express.json());

teacherRouter.get('/', async (req, res) => {
  const [st, monitors] = await Promise.all([screen.status(), screen.monitors()]);
  res.json({ ...st, monitors });
});

const pickConfig = (b = {}) => Object.fromEntries(['monitor', 'fps', 'quality', 'max_width']
  .filter((k) => b[k] != null && b[k] !== '').map((k) => [k, b[k]]));

teacherRouter.post('/start', async (req, res) => res.json(await screen.start(pickConfig(req.body))));
teacherRouter.post('/stop', async (req, res) => res.json(await screen.stop()));
teacherRouter.post('/restart', async (req, res) => res.json(await screen.restart(pickConfig(req.body))));

teacherRouter.get('/interactions', (req, res) => {
  res.set('Cache-Control', 'no-store');
  res.json({ items: qOpenAll.all(), last_id: qMaxId.get().m || 0 });
});
teacherRouter.post('/interactions/done-all', (req, res) => res.json({ ok: true, changed: qDoneAll.run().changes }));
teacherRouter.post('/interactions/:id/done', (req, res) => res.json({ ok: true, changed: qDone.run(Number(req.params.id)).changes }));

module.exports = { studentRouter, teacherRouter };
