const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const express = require('express');
const multer = require('multer');
const cfg = require('./config');
const { db, q } = require('./db');
const queue = require('./queue');
const grader = require('./grader');
const render = require('./render');
const excel = require('./excel');
const ppt = require('./ppt');
const meta = require('./meta');
const auth = require('./auth');
const screen = require('./screen');
const access = require('./access');
const assign = require('./assign');
const quiz = require('./quiz');
const course = require('./course');
const plugin = require('./plugin');

fs.mkdirSync(cfg.SUBMISSION_DIR, { recursive: true });

const app = express();
app.set('trust proxy', false);
app.use(express.json({ limit: '2mb' }));
// loại bài đang dùng trên máy này (AutoCAD / Python chỉ hiện khi có thư mục bộ bài) – nạp trước app.js, teacher-app.js
app.get('/types.js', (req, res) => {
  res.type('application/javascript').set('Cache-Control', 'no-store');
  res.send(`window.CHAM_TYPES=${JSON.stringify(cfg.enabledTypes().map((t) => [t, cfg.TYPE_NAME[t]]))};`);
});
app.use(express.static(path.join(__dirname, 'public')));
app.use('/question', express.static(cfg.QUESTION_DIR, { maxAge: '1h' }));
// Ảnh dựng từ FILE ĐÁP ÁN (trang Word, slide PowerPoint): chỉ giáo viên, hoặc sinh viên đang được xem bài đó
// (bộ đang mở + đúng đề được phát). Không phục vụ manifest.json / dữ liệu khác trong thư mục cache.
const canSeeKeyImage = (req, ex) => !!auth.session(req, 'teacher')
  || (() => { const s = currentStudent(req); return !!s && visibleToStudents(ex, null, s.id); })();
app.get('/render/:ex/:file', (req, res) => {
  const ex = String(req.params.ex).toUpperCase();
  const { file } = req.params;
  if (!cfg.isWord(ex) || !/^[0-9a-f]{12}-\d+\.(png|webp)$/.test(file) || !canSeeKeyImage(req, ex)) return res.status(404).end();
  res.set('Cache-Control', 'private, max-age=604800');      // tên file chứa mã băm
  res.sendFile(path.join(render.RENDER_DIR, ex, file), (err) => { if (err && !res.headersSent) res.status(404).end(); });
});
app.get('/pptimg/:ex/:file', (req, res) => {
  const ex = String(req.params.ex).toUpperCase();
  const { file } = req.params;
  if (!cfg.isPpt(ex) || !/^[0-9a-f]{12}-\d+\.(png|webp)$/.test(file) || !canSeeKeyImage(req, ex)) return res.status(404).end();
  res.set('Cache-Control', 'private, max-age=604800');
  res.sendFile(path.join(ppt.OUT_DIR, ex, file), (err) => { if (err && !res.headersSent) res.status(404).end(); });
});

class UserError extends Error {}

// ---------------------------------------------------------------------------
//  Đăng nhập sinh viên
// ---------------------------------------------------------------------------
const qStuByName = db.prepare('SELECT * FROM students WHERE username = ?');
const qStuById = db.prepare('SELECT * FROM students WHERE id = ?');
const qStuLogin = db.prepare(`UPDATE students SET last_login = datetime('now','localtime') WHERE id = ?`);
const qStuPw = db.prepare('UPDATE students SET password_hash = ? WHERE id = ?');

const studentView = (s) => ({ id: s.id, username: s.username, full_name: s.full_name, class_name: s.class_name });

app.post('/api/login', async (req, res) => {
  await auth.throttle(req);
  const { username, password } = req.body || {};
  const s = qStuByName.get(String(username || '').trim());
  if (!s || !auth.verifyPassword(password, s.password_hash)) {
    auth.loginFailed(req);
    return res.status(401).json({ error: 'Sai tài khoản hoặc mật khẩu' });
  }
  if (!s.active) return res.status(403).json({ error: 'Tài khoản đã bị khóa' });
  auth.loginOk(req);
  qStuLogin.run(s.id);
  auth.startSession(res, 'student', s.id);
  res.json({ user: studentView(s) });
});

app.post('/api/logout', (req, res) => {
  auth.endSession(req, res, 'student');
  res.json({ ok: true });
});

function currentStudent(req) {
  const ss = auth.session(req, 'student');
  if (!ss) return null;
  const s = qStuById.get(ss.user_id);
  return s && s.active ? s : null;
}

app.get('/api/me', (req, res) => {
  const s = currentStudent(req);
  res.json({ user: s ? studentView(s) : null });
});

// Các API sinh viên dưới đây cần đăng nhập
function requireStudent(req, res, next) {
  const s = currentStudent(req);
  if (!s) return res.status(401).json({ error: 'Chưa đăng nhập' });
  req.student = s;
  next();
}

app.post('/api/me/password', requireStudent, (req, res) => {
  const { old_password: oldPw, new_password: newPw } = req.body || {};
  if (!auth.verifyPassword(oldPw, req.student.password_hash)) return res.status(400).json({ error: 'Mật khẩu cũ không đúng' });
  if (!newPw || String(newPw).length < 4) return res.status(400).json({ error: 'Mật khẩu mới tối thiểu 4 ký tự' });
  qStuPw.run(auth.hashPassword(newPw, 4096), req.student.id);
  res.json({ ok: true });
});

// ---------------------------------------------------------------------------
//  Danh sách bài
// ---------------------------------------------------------------------------
// Tệp kèm đề (vd. văn bản thô để định dạng): <thư mục bộ bài>/kem_theo/<MÃ>/*
function attachments(ex) {
  const s = cfg.setOf(ex);
  if (!s) return [];
  const d = path.join(s.dir, 'kem_theo', ex);
  try {
    return fs.readdirSync(d, { withFileTypes: true }).filter((e) => e.isFile() && !e.name.startsWith('.'))
      .map((e) => ({ name: e.name, size: fs.statSync(path.join(d, e.name)).size }));
  } catch { return []; }
}

function exerciseInfo(ex, allMeta) {
  const m = meta.get(ex, allMeta);
  const set = cfg.setOf(ex).key;
  if (cfg.isQuiz(ex)) {
    let r = null;
    try { r = quiz.rules(ex); } catch { /* đề lỗi -> chưa sẵn sàng */ }
    return { id: ex, type: 'quiz', set, title: m.title || (r && r.title) || '', has_key: !!r, ready: !!r, visible: m.visible,
      quiz: r && { questions: r.questions, time_limit_min: r.time_limit_min, attempts: r.attempts, max_score: r.max_score,
        show_answers: r.show_answers, description: r.description } };
  }
  const files = attachments(ex);
  if (plugin.has(ex)) {
    const p = plugin.info(ex);
    return { id: ex, type: cfg.typeOf(ex), set, ...p, title: m.title || p.title, has_key: true, visible: m.visible, files,
      sheet_url: p.sheet && course.has() ? `/bai-giang/${p.sheet.split('/').map(encodeURIComponent).join('/')}` : null };
  }
  if (cfg.isPpt(ex)) {
    const has = fs.existsSync(ppt.srcPath(ex));
    return { id: ex, type: 'ppt', set, title: m.title || ppt.title(ex), has_key: has, ready: has, visible: m.visible, files,
      ...ppt.requirements(ex) };
  }
  if (cfg.isExcel(ex)) {
    const has = fs.existsSync(excel.srcPath(ex));
    // Bài Excel chấm tự động theo sheet đáp án -> có file là sẵn sàng
    return { id: ex, type: 'excel', set, title: m.title || excel.title(ex), has_key: has, ready: has, visible: m.visible, files };
  }
  const img = ['jpg', 'jpeg', 'png', 'gif']
    .map((e) => `${ex}.${e}`).find((f) => fs.existsSync(path.join(cfg.QUESTION_DIR, f)));
  const critFile = path.join(cfg.CRITERIA_DIR, `${ex}.json`);
  const hasKey = fs.existsSync(cfg.srcPath(ex));
  let title = '';
  let ready = false;
  let requirements = [];
  let maxScore = null;
  if (fs.existsSync(critFile)) {
    try {
      const c = JSON.parse(fs.readFileSync(critFile, 'utf8'));
      title = c.title || '';
      ready = hasKey;
      // Danh sách yêu cầu chấm (mô tả + điểm quy đổi) hiển thị dưới đề cho sinh viên
      const total = c.criteria.reduce((s, k) => s + (Number(k.points ?? 1) || 0), 0);
      maxScore = access.wordGrading().max_score;   // thang điểm chung (Cài đặt)
      requirements = c.criteria.map((k) => ({
        description: k.description || '',
        points: total ? Math.round((Number(k.points ?? 1) * maxScore / total) * 100) / 100 : 0,
      }));
    } catch { /* tiêu chí lỗi JSON -> chưa sẵn sàng */ }
  }
  const v = img ? Math.floor(fs.statSync(path.join(cfg.QUESTION_DIR, img)).mtimeMs) : 0;
  return { id: ex, type: 'word', set, title: m.title || title, image: img ? `/question/${img}?v=${v}` : null,
    has_key: hasKey, ready, requirements, max_score: maxScore, visible: m.visible, files };
}

// Sinh viên chỉ thấy/làm được bài: thuộc bộ bài giáo viên đang mở, có file, không bị ẩn riêng;
// bộ kiểm tra / thi KTHP: chỉ đúng đề đã được phát cho sinh viên đó
function visibleToStudents(ex, allMeta, studentId) {
  const set = cfg.setOf(ex);
  if (!set || !access.openFor(ex) || !cfg.exists(ex) || !meta.get(ex, allMeta).visible) return false;
  return set.kind === 'th' || assign.assignedFor(studentId, set.key) === ex;
}

app.get('/api/exercises', requireStudent, (req, res) => {
  const hasCourse = course.has();
  // điểm cao nhất của sinh viên cho từng bài (hiện trên nút bài)
  const best = Object.fromEntries(db.prepare(`SELECT exercise, MAX(score) s, MAX(max_score) m FROM submissions
    WHERE student_id = ? AND status = 'done' GROUP BY exercise`).all(req.student.id).map((r) => [r.exercise, r]));
  const allMeta = meta.load();
  const open = access.sets().filter((s) => s.open);
  const mine = assign.forStudent(req.student.id);       // đề kiểm tra / thi đã được phát
  const exercises = open.flatMap((s) => (s.kind === 'th' ? cfg.setExercises(s.key) : [mine[s.key]].filter(Boolean)))
    .filter((ex) => cfg.exists(ex) && meta.get(ex, allMeta).visible)
    .map((ex) => {
      const i = exerciseInfo(ex, allMeta);
      if (best[ex]) i.best = { score: best[ex].s, max: best[ex].m };
      return i;
    });
  res.json({ sets: open.map(({ key, type, kind, label }) => ({ key, type, kind, label, assigned: mine[key] || null })), exercises,
    options: { ...access.options(), course: hasCourse } });
});

// Ảnh các trang đề bài dựng từ file đáp án
app.get('/api/exercises/:ex/pages', requireStudent, async (req, res) => {
  const ex = String(req.params.ex).toUpperCase();
  if (!cfg.isWord(ex) || !visibleToStudents(ex, null, req.student.id)) return res.status(404).json({ error: 'Không có bài này' });
  try {
    const pages = await render.pages(ex);
    if (!pages) return res.status(404).json({ error: 'Bài này chưa có file đáp án' });
    res.json({ pages });
  } catch (e) {
    const busy = e instanceof grader.GraderUnavailable;
    res.status(busy ? 503 : 500).json({ error: busy ? 'Hệ thống đang khởi động, thử lại sau ít giây' : e.message });
  }
});

// Đề Excel: yêu cầu + bảng tính cần làm (hiển thị trên web)
app.get('/api/exercises/:ex/excel', requireStudent, async (req, res) => {
  const ex = String(req.params.ex).toUpperCase();
  if (!cfg.isExcel(ex) || !visibleToStudents(ex, null, req.student.id)) return res.status(404).json({ error: 'Không có bài này' });
  try {
    const i = await excel.info(ex);
    if (!i) return res.status(404).json({ error: 'Không có bài này' });
    res.json({ sheet: i.sheet, requirements: i.requirements, table: i.table });
  } catch (e) {
    const busy = e instanceof grader.GraderUnavailable;
    res.status(busy ? 503 : 500).json({ error: busy ? 'Hệ thống đang khởi động, thử lại sau ít giây' : e.message });
  }
});

// Đề PowerPoint: ảnh các slide mẫu + yêu cầu chấm
app.get('/api/exercises/:ex/ppt', requireStudent, async (req, res) => {
  const ex = String(req.params.ex).toUpperCase();
  if (!cfg.isPpt(ex) || !visibleToStudents(ex, null, req.student.id)) return res.status(404).json({ error: 'Không có bài này' });
  try {
    const [i, self] = await Promise.all([ppt.info(ex), ppt.selfCheck(ex)]);
    res.json({
      slides: i.slides.map((s) => `/pptimg/${ex}/${s}`), media: !!i.media, media_count: i.media_count,
      requirements: self.criteria.map((c) => ({ description: c.description, points: c.points, hard: !!c.hard })),
      max_score: self.max_score,
    });
  } catch (e) {
    const busy = e instanceof grader.GraderUnavailable;
    res.status(busy ? 503 : 500).json({ error: busy ? 'Hệ thống đang khởi động, thử lại sau ít giây' : e.message });
  }
});

// Hình ảnh dùng trong bài PowerPoint mẫu (zip)
app.get('/api/exercises/:ex/media', async (req, res) => {
  const ex = String(req.params.ex).toUpperCase();
  const isTeacher = !!auth.session(req, 'teacher');
  const stu = isTeacher ? null : currentStudent(req);
  if (!isTeacher && !stu) return res.status(401).json({ error: 'Chưa đăng nhập' });
  if (!cfg.isPpt(ex) || (!isTeacher && !visibleToStudents(ex, null, stu.id))) return res.status(404).json({ error: 'Không có bài này' });
  try {
    const i = await ppt.info(ex);
    if (!i || !i.media) return res.status(404).json({ error: 'Bài này không có hình ảnh' });
    res.download(path.join(ppt.OUT_DIR, ex, i.media), `${ex}_hinh_anh.zip`);
  } catch (e) {
    res.status(503).json({ error: 'Chưa chuẩn bị xong, thử lại sau ít giây' });
  }
});

// Tải file đề Excel (đã xóa sheet đáp án) – sinh viên hoặc giáo viên
app.get('/api/exercises/:ex/download', async (req, res) => {
  const ex = String(req.params.ex).toUpperCase();
  const isTeacher = !!auth.session(req, 'teacher');
  const stu = isTeacher ? null : currentStudent(req);
  if (!isTeacher && !stu) return res.status(401).json({ error: 'Chưa đăng nhập' });
  if (!cfg.isExcel(ex) || (!isTeacher && !visibleToStudents(ex, null, stu.id))) return res.status(404).json({ error: 'Không có bài này' });
  if (!isTeacher && !access.options().excel_download) {
    return res.status(403).json({ error: 'Giáo viên không cho phép tải file đề Excel' });
  }
  try {
    const f = await excel.studentFile(ex);
    if (!f) return res.status(404).json({ error: 'Không có bài này' });
    res.download(f, `${ex}.xlsx`);
  } catch (e) {
    res.status(503).json({ error: 'Chưa tạo được file đề, thử lại sau ít giây' });
  }
});

// Tải tệp kèm đề – sinh viên (bài đang được làm) hoặc giáo viên
app.get('/api/exercises/:ex/files/:name', (req, res) => {
  const ex = String(req.params.ex).toUpperCase();
  const isTeacher = !!auth.session(req, 'teacher');
  const stu = isTeacher ? null : currentStudent(req);
  if (!isTeacher && !stu) return res.status(401).json({ error: 'Chưa đăng nhập' });
  if (!cfg.setOf(ex) || (!isTeacher && !visibleToStudents(ex, null, stu.id))) return res.status(404).json({ error: 'Không có bài này' });
  const f = attachments(ex).find((x) => x.name === String(req.params.name));
  if (!f) return res.status(404).json({ error: 'Không có tệp này' });
  res.download(path.join(cfg.setOf(ex).dir, 'kem_theo', ex, f.name), f.name);
});

// ---------------------------------------------------------------------------
//  Trắc nghiệm trên web (chấm ngay, không qua dịch vụ chấm Office)
// ---------------------------------------------------------------------------
function quizGuard(req, res) {
  const ex = String(req.params.ex).toUpperCase();
  if (!cfg.isQuiz(ex) || !visibleToStudents(ex, null, req.student.id)) {
    res.status(404).json({ error: 'Không có đề này hoặc giáo viên chưa mở' });
    return null;
  }
  return ex;
}
const quizErr = (res, e) => {
  if (e instanceof quiz.QuizError) return res.status(400).json({ error: e.message, submission: e.submission });
  throw e;
};
app.get('/api/quiz/:ex', requireStudent, (req, res) => {
  const ex = quizGuard(req, res);
  if (ex) res.json(quiz.state(req.student, ex));
});
app.post('/api/quiz/:ex/start', requireStudent, (req, res) => {
  const ex = quizGuard(req, res);
  if (!ex) return;
  try { res.json(quiz.start(req.student, ex)); } catch (e) { quizErr(res, e); }
});
// Lưu dần câu trả lời (mất mạng / đóng trình duyệt vẫn còn); bài thi vẫn kiểm tra đề còn mở
app.put('/api/quiz/:ex/attempt/:token', requireStudent, (req, res) => {
  const ex = quizGuard(req, res);
  if (!ex) return;
  try { res.json(quiz.save(req.student, req.params.token, (req.body || {}).answers)); } catch (e) { quizErr(res, e); }
});
app.post('/api/quiz/:ex/attempt/:token/submit', requireStudent, (req, res) => {
  const ex = quizGuard(req, res);
  if (!ex) return;
  try { res.json({ token: quiz.submit(req.student, req.params.token, (req.body || {}).answers, req.socket.remoteAddress) }); } catch (e) { quizErr(res, e); }
});

// ---------------------------------------------------------------------------
//  Lộ trình học (học liệu theo chương + bài chấm)
// ---------------------------------------------------------------------------
app.get('/api/course', requireStudent, (req, res) => {
  const allMeta = meta.load();
  const best = Object.fromEntries(db.prepare(`SELECT exercise, MAX(score) s, MAX(max_score) m FROM submissions
    WHERE student_id = ? AND status = 'done' GROUP BY exercise`).all(req.student.id).map((r) => [r.exercise, { score: r.s, max: r.m }]));
  res.json(course.studentView({
    visible: (ex) => visibleToStudents(ex, allMeta, req.student.id),
    title: (ex) => { try { return exerciseInfo(ex, allMeta).title; } catch { return ''; } },
    best,
  }));
});

// ---------------------------------------------------------------------------
//  Nộp bài
// ---------------------------------------------------------------------------
const upload = multer({
  storage: multer.diskStorage({
    destination: cfg.SUBMISSION_DIR,
    filename: (req, file, cb) => cb(null, `${Date.now()}-${crypto.randomBytes(6).toString('hex')}`
      + path.extname(file.originalname).toLowerCase()),
  }),
  limits: { fileSize: cfg.MAX_UPLOAD_MB * 1024 * 1024, files: 1 },
  fileFilter: (req, file, cb) => {
    if (!['.docx', '.xlsx', '.pptx', '.dxf', '.dwg', '.py'].includes(path.extname(file.originalname).toLowerCase())) {
      return cb(new UserError('Chỉ nhận file .docx, .xlsx, .pptx, .dxf, .dwg hoặc .py'));
    }
    cb(null, true);
  },
});

function isZip(p) {
  const fd = fs.openSync(p, 'r');
  const b = Buffer.alloc(4);
  fs.readSync(fd, b, 0, 4, 0);
  fs.closeSync(fd);
  return b[0] === 0x50 && b[1] === 0x4b && b[2] === 0x03 && b[3] === 0x04;
}

function fixName(name) {
  // multer giải mã tên file theo latin1 -> đổi về UTF-8 cho tên tiếng Việt
  try { return Buffer.from(name, 'latin1').toString('utf8'); } catch { return name; }
}

app.post('/api/submit', requireStudent, (req, res) => {
  upload.single('file')(req, res, (err) => {
    const cleanup = () => { if (req.file) fs.unlink(req.file.path, () => {}); };
    if (err) {
      cleanup();
      const msg = err.code === 'LIMIT_FILE_SIZE' ? `File quá lớn (tối đa ${cfg.MAX_UPLOAD_MB}MB)`
        : err instanceof UserError ? err.message : `Lỗi tải file: ${err.message}`;
      return res.status(400).json({ error: msg });
    }
    const exercise = String((req.body || {}).exercise || '').toUpperCase();
    const fail = (m) => { cleanup(); res.status(400).json({ error: m }); };
    if (cfg.setOf(exercise) && !access.openFor(exercise)) return fail('Giáo viên chưa mở phần bài này');
    if (!visibleToStudents(exercise, null, req.student.id)) {
      const st = cfg.setOf(exercise);
      return fail(st && st.kind !== 'th' ? 'Bài này không phải đề được phát cho bạn' : 'Chưa chọn bài');
    }
    if (cfg.isQuiz(exercise)) return fail('Bài trắc nghiệm làm trực tiếp trên trang, không nộp file');
    if (!exerciseInfo(exercise).ready) return fail(`Bài ${exercise} chưa mở chấm`);
    const okExt = plugin.has(exercise) ? plugin.accept(exercise) : [cfg.EXT[cfg.typeOf(exercise)]];
    const ext = okExt.join(' / ');
    if (!req.file) return fail(`Chọn file bài làm (${ext})`);
    const got = path.extname(req.file.originalname).toLowerCase();
    if (!okExt.includes(got)) return fail(`Bài ${exercise} cần file ${ext}`);
    const bad = plugin.has(exercise) ? plugin.checkFile(req.file.path, got) : (isZip(req.file.path) ? null : `File không phải ${ext} hợp lệ`);
    if (bad) return fail(bad);

    const s = req.student;
    const token = crypto.randomBytes(12).toString('hex');
    const info = q.insert.run({
      token, exercise, student_id: s.id, student_name: s.full_name, student_code: s.username,
      class_name: s.class_name, original_name: fixName(req.file.originalname), stored_path: req.file.path,
      client_ip: req.socket.remoteAddress,
    });
    queue.enqueue(Number(info.lastInsertRowid));
    res.json({ token });
  });
});

// ---------------------------------------------------------------------------
//  Kết quả
// ---------------------------------------------------------------------------
function publicView(s) {
  const out = {
    token: s.token, exercise: s.exercise, name: s.student_name, code: s.student_code,
    class: s.class_name, file: s.original_name, status: s.status, created_at: s.created_at,
    finished_at: s.finished_at,
  };
  if (s.status === 'queued') out.position = queue.position(s.id);
  if (s.status === 'done') {
    const r = JSON.parse(s.result_json);
    out.score = r.score;
    out.max_score = r.max_score;
    out.criteria = r.criteria.map((c) => ({
      description: c.description, points: c.points, earned: c.earned, passed: c.passed, errors: c.errors, hard: !!c.hard,
    }));
    out.errors = r.errors;
    if (r.note) out.note = r.note;
    // bài kiểm tra / thi chấm theo kịch bản: học viên chỉ xem điểm (chi tiết tiêu chí có giá trị đúng -> sửa theo rồi nộp lại)
    if (r.plugin && (cfg.setOf(s.exercise) || {}).kind !== 'th') out.criteria = [];
    if (r.quiz) {
      out.quiz = { correct: r.quiz.correct, total: r.quiz.total, blank: r.quiz.blank };
      // Bài kiểm tra / thi (hoặc đề tắt xem đáp án): chỉ báo điểm, không lộ câu đúng / sai
      let review = false;
      try { review = cfg.isQuiz(s.exercise) && quiz.rules(s.exercise).show_answers; } catch { /* đề đã xóa */ }
      out.criteria = review ? out.criteria : [];
    }
  }
  if (s.status === 'error') out.error = s.error;
  return out;
}

app.get('/api/submissions/:token', requireStudent, (req, res) => {
  const s = q.byToken.get(String(req.params.token));
  if (!s || s.student_id !== req.student.id) return res.status(404).json({ error: 'Không tìm thấy bài nộp' });
  res.json(publicView(s));
});

// Lịch sử nộp bài của sinh viên đang đăng nhập
app.get('/api/my/submissions', requireStudent, (req, res) => {
  const ex = String(req.query.exercise || '').toUpperCase();
  const rows = db.prepare(`SELECT id, token, exercise, original_name, status, score, max_score, created_at
    FROM submissions WHERE student_id = ? ${ex ? 'AND exercise = ?' : ''} ORDER BY id DESC LIMIT 100`)
    .all(...(ex ? [req.student.id, ex] : [req.student.id]));
  rows.forEach((r) => { if (r.status === 'queued') r.position = queue.position(r.id); delete r.id; });
  res.json(rows);
});

app.get('/api/status', async (req, res) => {
  res.json({ queue: queue.stats(), grader: await grader.health() });
});

// Bài giảng HTML: /bai-giang/ (sinh viên khi giáo viên mở; giáo viên luôn xem/sửa được)
app.use('/bai-giang', require('./lessons').staticRouter(currentStudent));

// Chiếu màn hình (xem + giơ tay / hỏi)
app.use('/api/stream', require('./stream').studentRouter(currentStudent));

// Trang giáo viên
app.use('/api/teacher', require('./teacher'));

// Tắt máy chủ (chỉ gọi được từ chính máy chấm – dùng bởi scripts/stop.bat)
app.post('/internal/shutdown', (req, res) => {
  const ip = req.socket.remoteAddress || '';
  if (!['127.0.0.1', '::1', '::ffff:127.0.0.1'].includes(ip)) return res.status(403).end();
  res.json({ ok: true });
  setTimeout(shutdown, 100);
});

app.use((err, req, res, next) => { // eslint-disable-line no-unused-vars
  console.error(err);
  res.status(500).json({ error: 'Lỗi máy chủ' });
});


// ---------------------------------------------------------------------------
grader.startGrader();
queue.restore();
render.prewarm().then(() => excel.prewarm()).then(() => ppt.prewarm());
const server = app.listen(cfg.PORT, cfg.HOST, () => {
  console.log(`Web chấm Word: http://${cfg.HOST === '0.0.0.0' ? 'localhost' : cfg.HOST}:${cfg.PORT}`);
  if (cfg.HOST === '0.0.0.0') {
    const lan = screen.lanAddresses().map((ip) => `http://${ip}:${cfg.PORT}`);
    if (lan.length) {
      console.log(`Sinh viên truy cập: ${lan.join('  ')}`);
    }
  }
});

let closing = false;
async function shutdown() {
  if (closing) return;
  closing = true;
  console.log('Đang tắt...');
  // chốt chặn cuối: dù có gì treo, tối đa 30 giây là thoát
  setTimeout(() => { console.log('Tắt quá lâu – thoát ngay'); process.exit(0); }, 30000).unref();
  server.close();
  server.closeAllConnections?.();   // không đợi kết nối keep-alive / luồng chiếu màn hình
  await Promise.all([grader.stopGrader(), screen.stop()]);
  console.log('Đã tắt.');
  process.exit(0);
}
process.on('SIGINT', shutdown);
process.on('SIGTERM', shutdown);
process.on('SIGBREAK', shutdown);
