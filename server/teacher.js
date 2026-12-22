// API trang giáo viên: /api/teacher/*
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const express = require('express');
const multer = require('multer');
const ExcelJS = require('exceljs');
const cfg = require('./config');
const { db, q } = require('./db');
const queue = require('./queue');
const grader = require('./grader');

const auth = require('./auth');
const meta = require('./meta');
const access = require('./access');
const plugin = require('./plugin');

const router = express.Router();
const SETTINGS_FILE = path.join(cfg.DATA_DIR, 'settings.json');

// ---------------------------------------------------------------------------
//  Mật khẩu giáo viên (data/settings.json) & phiên đăng nhập
// ---------------------------------------------------------------------------
function loadSettings() {
  try { return JSON.parse(fs.readFileSync(SETTINGS_FILE, 'utf8')); } catch { /* chưa có */ }
  const st = { password: auth.hashPassword(cfg.TEACHER_PASSWORD), mustChange: true };
  fs.writeFileSync(SETTINGS_FILE, JSON.stringify(st, null, 2));
  return st;
}
function saveSettings(st) { fs.writeFileSync(SETTINGS_FILE, JSON.stringify(st, null, 2)); }

function checkPw(pw) {
  const st = loadSettings();
  if (st.password) return auth.verifyPassword(pw, st.password);
  // định dạng cũ: { salt, passwordHash } (scrypt mặc định)
  const a = crypto.scryptSync(String(pw || ''), st.salt, 32);
  const b = Buffer.from(st.passwordHash || '', 'hex');
  return a.length === b.length && crypto.timingSafeEqual(a, b);
}

const authed = (req) => !!auth.session(req, 'teacher');

router.post('/login', express.json(), async (req, res) => {
  await auth.throttle(req);
  if (!checkPw(req.body && req.body.password)) {
    auth.loginFailed(req);
    return res.status(401).json({ error: 'Sai mật khẩu' });
  }
  auth.loginOk(req);
  auth.startSession(res, 'teacher');
  res.json({ ok: true, mustChange: !!loadSettings().mustChange });
});

router.post('/logout', (req, res) => {
  auth.endSession(req, res, 'teacher');
  res.json({ ok: true });
});

router.get('/me', (req, res) => {
  res.json({ authed: authed(req), mustChange: authed(req) ? !!loadSettings().mustChange : undefined });
});

// Các route dưới đây cần đăng nhập
router.use((req, res, next) => (authed(req) ? next() : res.status(401).json({ error: 'Chưa đăng nhập' })));

router.post('/password', express.json(), (req, res) => {
  const { old_password: oldPw, new_password: newPw } = req.body || {};
  if (!checkPw(oldPw)) return res.status(400).json({ error: 'Mật khẩu cũ không đúng' });
  if (!newPw || String(newPw).length < 6) return res.status(400).json({ error: 'Mật khẩu mới tối thiểu 6 ký tự' });
  saveSettings({ password: auth.hashPassword(String(newPw)), mustChange: false });
  res.json({ ok: true });
});

// Quản lý tài khoản sinh viên
router.use('/students', require('./students'));

// Chiếu màn hình + hỏi đáp
router.use('/screen', require('./stream').teacherRouter);

// Bảng điểm dạng ma trận (Word / Excel / PowerPoint)
router.use('/', require('./matrix'));

// ---------------------------------------------------------------------------
//  Bài tập: đáp án, ảnh đề, tiêu chí
// ---------------------------------------------------------------------------
const exists = (ex) => cfg.exists(ex);
const exOk = (ex) => cfg.isWord(ex) && exists(ex);          // bài Word đang có (mọi bộ)
const exAny = (ex) => exists(ex);                           // bài bất kỳ đang có
const keyPath = (ex) => cfg.srcPath(ex);
const backupDir = (ex) => path.join(cfg.setOf(ex).dir, 'backup');
// Bộ bài trong query/body (?set=word-kt); thiếu hoặc sai -> bộ thực hành của loại
const setParam = (v, type) => {
  const s = cfg.setByKey(String(v || ''));
  return s && s.type === type ? s : cfg.setByKey(`${type}-th`);
};
const submissionCounts = () => Object.fromEntries(db.prepare(
  'SELECT exercise, COUNT(*) n FROM submissions GROUP BY exercise').all().map((r) => [r.exercise, r.n]));
const critPath = (ex) => path.join(cfg.CRITERIA_DIR, `${ex}.json`);
const stamp = () => { // yyyyMMddHHmmss theo giờ máy
  const d = new Date();
  const p = (n) => String(n).padStart(2, '0');
  return `${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}`;
};

function backup(file, dir) {
  if (!fs.existsSync(file)) return;
  fs.mkdirSync(dir, { recursive: true });
  const ext = path.extname(file);
  fs.copyFileSync(file, path.join(dir, `${path.basename(file, ext)}-${stamp()}${ext}`));
}

function mtime(p) {
  try { return fs.statSync(p).mtime.toISOString(); } catch { return null; }
}

router.get('/exercises', (req, res) => {
  const counts = submissionCounts();
  const allMeta = meta.load();
  res.json(cfg.setExercises(setParam(req.query.set, 'word').key).map((ex) => {
    let title = '';
    let critError = null;
    const cp = critPath(ex);
    if (fs.existsSync(cp)) {
      try { title = JSON.parse(fs.readFileSync(cp, 'utf8')).title || ''; } catch (e) { critError = e.message; }
    }
    const img = ['jpg', 'jpeg', 'png', 'gif'].map((e) => `${ex}.${e}`)
      .find((f) => fs.existsSync(path.join(cfg.QUESTION_DIR, f)));
    const m = meta.get(ex, allMeta);
    return {
      id: ex, title: m.title || title, visible: m.visible,
      ready: !critError && !!mtime(cp),
      key_updated: mtime(keyPath(ex)),
      criteria_updated: mtime(cp),
      criteria_error: critError,
      draft_exists: fs.existsSync(path.join(cfg.CRITERIA_DIR, `${ex}.draft.json`)),
      image: img ? `/question/${img}?v=${Date.parse(mtime(path.join(cfg.QUESTION_DIR, img)))}` : null,
      submissions: counts[ex] || 0,
      ...(plugin.has(ex) ? { plugin: true, ready: plugin.info(ex).ready, error: plugin.info(ex).error } : {}),
    };
  }));
});

class UserError extends Error {}
const memUpload = (maxMb, exts) => multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: maxMb * 1024 * 1024, files: 1 },
  fileFilter: (req, file, cb) => (exts.includes(path.extname(file.originalname).toLowerCase())
    ? cb(null, true) : cb(new UserError(`Chỉ nhận file ${exts.join(', ')}`))),
}).single('file');

function withUpload(mw) {
  return (req, res, next) => mw(req, res, (err) => {
    if (!err) return next();
    const msg = err.code === 'LIMIT_FILE_SIZE' ? 'File quá lớn' : err.message;
    res.status(400).json({ error: msg });
  });
}

function nextId(set) {
  const n = cfg.setExercises(set.key).map((x) => Number(x.slice(set.prefix.length))).filter(Number.isFinite);
  return cfg.idFor(set, (n.length ? Math.max(...n) : 0) + 1);
}

// Ghi thông số chấm chung (Cài đặt) vào tiêu chí (khi chấm, grader cũng áp lại thông số này)
function withWordGrading(c) {
  const w = access.wordGrading();
  return { ...c, max_score: w.max_score, match_threshold: w.match_threshold,
    tolerance: { ...(c.tolerance || {}), size: w.size, length_cm: w.length_cm, tab_cm: w.tab_cm } };
}

// Sinh tiêu chí tự động từ đáp án rồi lưu làm tiêu chí chính thức
async function autoCriteria(ex, title) {
  const r = await grader.draft(ex);
  if (!r.ok) throw new UserError(r.error || 'Không sinh được tiêu chí');
  const c = withWordGrading(r.result);
  c.title = title || meta.get(ex).title || c.title || '';
  backup(critPath(ex), path.join(cfg.CRITERIA_DIR, 'backup'));
  fs.writeFileSync(critPath(ex), JSON.stringify(c, null, 2), 'utf8');
  return c;
}

// Thêm bài Word: tải đáp án .docx -> tự sinh tiêu chí -> mở chấm ngay
router.post('/exercises', withUpload(memUpload(10, ['.docx'])), async (req, res) => {
  const b = req.file && req.file.buffer;
  if (!b || b.readUInt32LE(0) !== 0x04034b50) return res.status(400).json({ error: 'File .docx không hợp lệ' });
  const set = setParam((req.body || {}).set, 'word');
  const ex = String((req.body || {}).id || '').trim().toUpperCase() || nextId(set);
  if (!set.re.test(ex)) {
    return res.status(400).json({ error: `Mã bài ${set.label} dạng ${cfg.idFor(set, 1)}, ${cfg.idFor(set, 2)}…` });
  }
  if (exOk(ex)) return res.status(400).json({ error: `Bài ${ex} đã có` });
  const title = String((req.body || {}).title || '').trim();
  fs.mkdirSync(set.dir, { recursive: true });
  fs.writeFileSync(keyPath(ex), b);
  meta.set(ex, { title, visible: true });
  try {
    const c = await autoCriteria(ex, title);
    require('./render').pages(ex).catch(() => {});
    res.json({ ok: true, id: ex, criteria: c.criteria.length });
  } catch (e) {
    res.status(e instanceof grader.GraderUnavailable ? 503 : 400)
      .json({ error: e instanceof grader.GraderUnavailable ? 'Dịch vụ chấm chưa sẵn sàng' : e.message, id: ex });
  }
});

router.post('/exercises/:ex/auto-criteria', async (req, res) => {
  const ex = req.params.ex.toUpperCase();
  if (!exOk(ex)) return res.status(404).json({ error: 'Không có bài này' });
  try {
    const c = await autoCriteria(ex);
    res.json({ ok: true, criteria: c.criteria.length });
  } catch (e) {
    res.status(e instanceof grader.GraderUnavailable ? 503 : 400)
      .json({ error: e instanceof grader.GraderUnavailable ? 'Dịch vụ chấm chưa sẵn sàng' : e.message });
  }
});

// Tên bài, ẩn/hiện với sinh viên (Word & Excel)
router.put('/exercises/:ex/meta', express.json(), (req, res) => {
  const ex = req.params.ex.toUpperCase();
  if (!exAny(ex)) return res.status(404).json({ error: 'Không có bài này' });
  const m = meta.set(ex, req.body || {});
  if (cfg.isWord(ex) && typeof (req.body || {}).title === 'string' && fs.existsSync(critPath(ex))) {
    try {   // đồng bộ tên vào tiêu chí Word
      const c = JSON.parse(fs.readFileSync(critPath(ex), 'utf8'));
      c.title = m.title;
      fs.writeFileSync(critPath(ex), JSON.stringify(c, null, 2), 'utf8');
    } catch { /* tiêu chí lỗi: bỏ qua */ }
  }
  res.json(m);
});

// Xóa bài: chuyển file vào thư mục backup (không xóa hẳn); bài nộp cũ vẫn giữ
router.delete('/exercises/:ex', (req, res) => {
  const ex = req.params.ex.toUpperCase();
  if (!exAny(ex)) return res.status(404).json({ error: 'Không có bài này' });
  const move = (file, dir) => {
    if (!fs.existsSync(file)) return;
    backup(file, dir);
    fs.unlinkSync(file);
  };
  move(keyPath(ex), backupDir(ex));
  move(cfg.pluginPath(ex), backupDir(ex));
  move(critPath(ex), path.join(cfg.CRITERIA_DIR, 'backup'));
  if (cfg.isWord(ex)) {
    for (const e of ['.jpg', '.jpeg', '.png', '.gif']) move(path.join(cfg.QUESTION_DIR, ex + e), path.join(cfg.QUESTION_DIR, 'backup'));
  }
  meta.remove(ex);
  res.json({ ok: true });
});

// Tổng quan
router.get('/overview', async (req, res) => {
  const one = (sql, ...a) => db.prepare(sql).get(...a);
  res.json({
    students: one('SELECT COUNT(*) n FROM students').n,
    active_today: one(`SELECT COUNT(DISTINCT student_id) n FROM submissions WHERE created_at >= date('now','localtime')`).n,
    word: cfg.wordExercises().length,
    excel: cfg.excelExercises().length,
    ppt: cfg.pptExercises().length,
    quiz: cfg.quizExercises().length,
    cad: cfg.typeExercises ? cfg.typeExercises('cad').length : 0,
    python: cfg.typeExercises ? cfg.typeExercises('python').length : 0,
    sets: access.sets().map((s) => ({ ...s, count: cfg.setExercises(s.key).length })),
    submissions: one('SELECT COUNT(*) n FROM submissions').n,
    today: one(`SELECT COUNT(*) n FROM submissions WHERE created_at >= date('now','localtime')`).n,
    avg: one(`SELECT AVG(score) a FROM submissions WHERE status='done'`).a,
    errors: one(`SELECT COUNT(*) n FROM submissions WHERE status='error'`).n,
    queue: queue.stats(),
    grader: await grader.health(),
    recent: db.prepare(`SELECT id, exercise, student_name, student_code, class_name, status, score, max_score, created_at
      FROM submissions ORDER BY id DESC LIMIT 8`).all(),
    by_exercise: db.prepare(`SELECT exercise, COUNT(*) n, AVG(score) avg FROM submissions WHERE status='done'
      GROUP BY exercise`).all(),
  });
});

router.post('/exercises/:ex/answer-key', withUpload(memUpload(10, ['.docx'])), (req, res) => {
  const ex = req.params.ex.toUpperCase();
  if (!exOk(ex)) return res.status(400).json({ error: 'Mã bài không hợp lệ' });
  const b = req.file && req.file.buffer;
  if (!b || b.readUInt32LE(0) !== 0x04034b50) return res.status(400).json({ error: 'File .docx không hợp lệ' });
  backup(keyPath(ex), backupDir(ex));
  fs.writeFileSync(keyPath(ex), b);
  res.json({ ok: true }); // cache đáp án tự làm mới (so sánh mã băm)
  require('./render').pages(ex).catch((e) => console.log(`[render] ${ex}: ${e.message}`)); // dựng lại ảnh đề
});

router.post('/exercises/:ex/image', withUpload(memUpload(5, ['.jpg', '.jpeg', '.png', '.gif'])), (req, res) => {
  const ex = req.params.ex.toUpperCase();
  if (!exOk(ex) || !req.file) return res.status(400).json({ error: 'Thiếu file hoặc mã bài sai' });
  const ext = path.extname(req.file.originalname).toLowerCase();
  for (const e of ['.jpg', '.jpeg', '.png', '.gif']) {
    const f = path.join(cfg.QUESTION_DIR, ex + e);
    if (fs.existsSync(f)) { backup(f, path.join(cfg.QUESTION_DIR, 'backup')); fs.unlinkSync(f); }
  }
  fs.writeFileSync(path.join(cfg.QUESTION_DIR, ex + ext), req.file.buffer);
  res.json({ ok: true });
});

router.get('/exercises/:ex/criteria', (req, res) => {
  const ex = req.params.ex.toUpperCase();
  if (!exOk(ex)) return res.status(400).json({ error: 'Mã bài không hợp lệ' });
  const p = critPath(ex);
  const d = path.join(cfg.CRITERIA_DIR, `${ex}.draft.json`);
  res.json({
    text: fs.existsSync(p) ? fs.readFileSync(p, 'utf8') : null,
    draft: fs.existsSync(d) ? fs.readFileSync(d, 'utf8') : null,
  });
});

function parseCriteria(text, ex) {
  let c;
  try { c = JSON.parse(text); } catch (e) { throw new UserError(`JSON không hợp lệ: ${e.message}`); }
  if (!c || !Array.isArray(c.criteria) || !c.criteria.length) throw new UserError('Thiếu danh sách "criteria"');
  c.criteria.forEach((k, i) => {
    const name = k.id || `#${i + 1}`;
    if (!Array.isArray(k.checks) || !k.checks.length) throw new UserError(`Tiêu chí ${name}: thiếu "checks"`);
    if (typeof (k.points ?? 1) !== 'number') throw new UserError(`Tiêu chí ${name}: "points" phải là số`);
    if (!k.scope || typeof k.scope !== 'object') throw new UserError(`Tiêu chí ${name}: thiếu "scope"`);
    k.checks.forEach((ch) => { if (!ch.property) throw new UserError(`Tiêu chí ${name}: kiểm tra thiếu "property"`); });
  });
  c.exercise = ex;
  return c;
}

async function runValidate(ex, c) {
  if (!fs.existsSync(keyPath(ex))) return { problems: ['Chưa có file đáp án'], self_check: null };
  const r = await grader.validate(ex, c);
  if (!r.ok) return { problems: [r.error], self_check: null };
  return r.result;
}

router.post('/exercises/:ex/criteria/validate', express.json({ limit: '2mb' }), async (req, res) => {
  const ex = req.params.ex.toUpperCase();
  try {
    const c = parseCriteria(String(req.body.text || ''), ex);
    res.json(await runValidate(ex, c));
  } catch (e) {
    if (e instanceof UserError) return res.status(400).json({ error: e.message });
    if (e instanceof grader.GraderUnavailable) return res.status(503).json({ error: 'Dịch vụ chấm chưa sẵn sàng' });
    throw e;
  }
});

router.put('/exercises/:ex/criteria', express.json({ limit: '2mb' }), async (req, res) => {
  const ex = req.params.ex.toUpperCase();
  if (!exOk(ex)) return res.status(400).json({ error: 'Mã bài không hợp lệ' });
  let c;
  try { c = parseCriteria(String(req.body.text || ''), ex); } catch (e) {
    return res.status(400).json({ error: e.message });
  }
  backup(critPath(ex), path.join(cfg.CRITERIA_DIR, 'backup'));
  fs.writeFileSync(critPath(ex), JSON.stringify(c, null, 2), 'utf8');
  let check = null;
  try { check = await runValidate(ex, c); } catch { /* dịch vụ chấm chưa chạy: vẫn lưu */ }
  res.json({ ok: true, check });
});

router.post('/exercises/:ex/criteria/draft', async (req, res) => {
  const ex = req.params.ex.toUpperCase();
  if (!exOk(ex)) return res.status(400).json({ error: 'Mã bài không hợp lệ' });
  if (!fs.existsSync(keyPath(ex))) return res.status(400).json({ error: 'Chưa có file đáp án' });
  try {
    const r = await grader.draft(ex);
    if (!r.ok) return res.status(500).json({ error: r.error });
    const text = JSON.stringify(withWordGrading(r.result), null, 2);
    fs.writeFileSync(path.join(cfg.CRITERIA_DIR, `${ex}.draft.json`), text, 'utf8');
    res.json({ text });
  } catch (e) {
    if (e instanceof grader.GraderUnavailable) return res.status(503).json({ error: 'Dịch vụ chấm chưa sẵn sàng' });
    throw e;
  }
});

// Danh sách dòng của file đáp án (cho hộp "Chọn dòng từ đáp án" trong trình sửa tiêu chí).
// Đọc từ cache do dịch vụ chấm tạo; cache cũ/thiếu -> nhờ dịch vụ chấm trích xuất lại.
const KEY_CACHE_DIR = path.join(cfg.DATA_DIR, 'cache', 'keys');
function readKeyCache(ex) {
  try {
    const data = JSON.parse(fs.readFileSync(path.join(KEY_CACHE_DIR, `${ex}.json`), 'utf8'));
    const fp = crypto.createHash('sha1').update(fs.readFileSync(keyPath(ex))).digest('hex');
    return data._fingerprint === fp ? data : null;
  } catch { return null; }
}
const dom = (v) => (v && typeof v === 'object' && 'dominant' in v ? v.dominant : v);

router.get('/exercises/:ex/key-lines', async (req, res) => {
  const ex = req.params.ex.toUpperCase();
  if (!exOk(ex)) return res.status(400).json({ error: 'Mã bài không hợp lệ' });
  if (!fs.existsSync(keyPath(ex))) return res.status(400).json({ error: 'Chưa có file đáp án' });
  let data = readKeyCache(ex);
  if (!data) {
    try {
      const r = await grader.draft(ex); // trích xuất đáp án -> ghi cache
      if (!r.ok) return res.status(500).json({ error: r.error });
    } catch (e) {
      if (e instanceof grader.GraderUnavailable) return res.status(503).json({ error: 'Dịch vụ chấm chưa sẵn sàng' });
      throw e;
    }
    data = readKeyCache(ex);
    if (!data) return res.status(500).json({ error: 'Không đọc được dữ liệu đáp án' });
  }
  res.json(data.paragraphs
    .filter((p) => p.text.replace(/[\s.…]/g, ''))
    .map((p) => ({
      index: p.index,
      text: p.text,
      font: dom(p.font), size: dom(p.size), bold: dom(p.bold), italic: dom(p.italic),
      underline: !!dom(p.underline), alignment: p.alignment,
      dot_tab: (p.tab_stops.find((t) => t.leader === 'dots') || {}).pos_cm,
      has_tab: p.has_tab,
      superscript: p.superscript.map((s) => s.text),
      in_table: p.in_table,
    })));
});

// ---------------------------------------------------------------------------
//  Bài Excel: file data/MS_excel/Exx.xlsx (sheet1 đáp án, sheet2 bảng thô, sheet3 câu hỏi)
// ---------------------------------------------------------------------------
const excel = require('./excel');
const exExcel = (ex) => cfg.isExcel(ex);
const excelOverridePath = (ex) => path.join(cfg.CRITERIA_DIR, `${ex}.json`);

router.get('/excel', (req, res) => {
  const counts = submissionCounts();
  const allMeta = meta.load();
  res.json(cfg.setExercises(setParam(req.query.set, 'excel').key).map((ex) => ({
    id: ex, title: meta.get(ex, allMeta).title || excel.title(ex), visible: meta.get(ex, allMeta).visible,
    updated: mtime(excel.srcPath(ex)),
    prepared: !!excel.cached(ex), has_overrides: fs.existsSync(excelOverridePath(ex)),
    submissions: counts[ex] || 0,
    ...(plugin.has(ex) ? { plugin: true, ready: plugin.info(ex).ready, error: plugin.info(ex).error } : {}),
  })));
});

// Tải lên / thay file Exx.xlsx (có thể là bài mới, vd E21)
router.post('/excel/:ex/file', withUpload(memUpload(10, ['.xlsx'])), (req, res) => {
  const ex = req.params.ex.toUpperCase();
  if (!exExcel(ex)) return res.status(400).json({ error: 'Mã bài Excel dạng E01 / KTE01 / KTHP01…' });
  const b = req.file && req.file.buffer;
  if (!b || b.readUInt32LE(0) !== 0x04034b50) return res.status(400).json({ error: 'File .xlsx không hợp lệ' });
  fs.mkdirSync(cfg.setOf(ex).dir, { recursive: true });
  backup(excel.srcPath(ex), backupDir(ex));
  fs.writeFileSync(excel.srcPath(ex), b);
  res.json({ ok: true });
  excel.info(ex).catch((e) => console.log(`[excel] ${ex}: ${e.message}`)); // chuẩn bị đề ngay
});

router.get('/excel/:ex/file', (req, res) => {
  const ex = req.params.ex.toUpperCase();
  if (!exExcel(ex) || !fs.existsSync(excel.srcPath(ex))) return res.status(404).json({ error: 'Không có file' });
  res.download(excel.srcPath(ex), `${ex}.xlsx`);
});

// Tự kiểm tra: chấm chính sheet đáp án -> phải đạt tối đa; trả về các nhóm ô được chấm
router.post('/excel/:ex/selfcheck', async (req, res) => {
  const ex = req.params.ex.toUpperCase();
  if (!exExcel(ex) || !fs.existsSync(excel.srcPath(ex))) return res.status(404).json({ error: 'Không có file' });
  try {
    const r = await grader.excelSelf(ex);
    if (!r.ok) return res.status(400).json({ error: r.error });
    let ov = {};
    try { ov = JSON.parse(fs.readFileSync(excelOverridePath(ex), 'utf8')); } catch { /* chưa có */ }
    res.json({ result: r.result, overrides: ov });
  } catch (e) {
    if (e instanceof grader.GraderUnavailable) return res.status(503).json({ error: 'Dịch vụ chấm chưa sẵn sàng' });
    throw e;
  }
});

// Tùy chỉnh chấm Excel: criteria/Exx.json  { max_score, groups: { "C2:C11": {points, description, functions, require_formula, skip} } }
router.put('/excel/:ex/overrides', express.json(), (req, res) => {
  const ex = req.params.ex.toUpperCase();
  if (!exExcel(ex)) return res.status(400).json({ error: 'Mã bài không hợp lệ' });
  const body = req.body || {};
  const groups = {};
  for (const [rng, o] of Object.entries(body.groups || {})) {
    if (!/^[A-Z]{1,3}\d+(:[A-Z]{1,3}\d+)?$/.test(rng)) continue;
    const g = {};
    if (typeof o.points === 'number' && o.points >= 0) g.points = o.points;
    if (typeof o.description === 'string' && o.description.trim()) g.description = o.description.trim().slice(0, 200);
    if (Array.isArray(o.functions)) {
      const f = o.functions.map((x) => String(x).trim().toUpperCase()).filter((x) => /^[A-Z][A-Z0-9.]*$/.test(x));
      if (f.length) g.functions = f;
    }
    if (typeof o.require_formula === 'boolean') g.require_formula = o.require_formula;
    if (o.skip === true) g.skip = true;
    if (Object.keys(g).length) groups[rng] = g;
  }
  const out = { exercise: ex, max_score: Number(body.max_score) > 0 ? Number(body.max_score) : 10, groups };
  backup(excelOverridePath(ex), path.join(cfg.CRITERIA_DIR, 'backup'));
  if (!Object.keys(groups).length && out.max_score === 10) {
    if (fs.existsSync(excelOverridePath(ex))) fs.unlinkSync(excelOverridePath(ex)); // về mặc định
  } else {
    fs.writeFileSync(excelOverridePath(ex), JSON.stringify(out, null, 2), 'utf8');
  }
  res.json({ ok: true });
});

// ---------------------------------------------------------------------------
//  Bài PowerPoint: data/MS_power_point/Thuc_hanh_PPTX/PPn.pptx (bản trình chiếu mẫu = đáp án)
// ---------------------------------------------------------------------------
const ppt = require('./ppt');

router.get('/ppt', (req, res) => {
  const counts = submissionCounts();
  const allMeta = meta.load();
  res.json(cfg.setExercises(setParam(req.query.set, 'ppt').key).map((ex) => ({
    id: ex, title: meta.get(ex, allMeta).title || ppt.title(ex), visible: meta.get(ex, allMeta).visible,
    updated: mtime(ppt.srcPath(ex)), prepared: !!ppt.cachedInfo(ex),
    has_overrides: fs.existsSync(critPath(ex)), submissions: counts[ex] || 0,
  })));
});

router.post('/ppt/:ex/file', withUpload(memUpload(30, ['.pptx'])), (req, res) => {
  const ex = req.params.ex.toUpperCase();
  if (!cfg.isPpt(ex)) return res.status(400).json({ error: 'Mã bài PowerPoint dạng PP7 / KTP01 / KTHPP01…' });
  const b = req.file && req.file.buffer;
  if (!b || b.readUInt32LE(0) !== 0x04034b50) return res.status(400).json({ error: 'File .pptx không hợp lệ' });
  fs.mkdirSync(cfg.setOf(ex).dir, { recursive: true });
  backup(ppt.srcPath(ex), backupDir(ex));
  fs.writeFileSync(ppt.srcPath(ex), b);
  res.json({ ok: true });
  ppt.info(ex).then(() => ppt.selfCheck(ex)).catch((e) => console.log(`[ppt] ${ex}: ${e.message}`));
});

router.get('/ppt/:ex/file', (req, res) => {
  const ex = req.params.ex.toUpperCase();
  if (!cfg.isPpt(ex) || !fs.existsSync(ppt.srcPath(ex))) return res.status(404).json({ error: 'Không có file' });
  res.download(ppt.srcPath(ex), `${ex}.pptx`);
});

router.post('/ppt/:ex/selfcheck', async (req, res) => {
  const ex = req.params.ex.toUpperCase();
  if (!cfg.isPpt(ex) || !fs.existsSync(ppt.srcPath(ex))) return res.status(404).json({ error: 'Không có file' });
  try {
    const result = await ppt.selfCheck(ex);
    let ov = {};
    try { ov = JSON.parse(fs.readFileSync(critPath(ex), 'utf8')); } catch { /* chưa có */ }
    res.json({ result, overrides: ov });
  } catch (e) {
    if (e instanceof grader.GraderUnavailable) return res.status(503).json({ error: 'Dịch vụ chấm chưa sẵn sàng' });
    res.status(400).json({ error: e.message });
  }
});

// Tùy chỉnh chấm PowerPoint: criteria/PPn.json { max_score, groups: { slides|design|slideN|transition|animation|notes: {...} } }
router.put('/ppt/:ex/overrides', express.json(), (req, res) => {
  const ex = req.params.ex.toUpperCase();
  if (!cfg.isPpt(ex)) return res.status(400).json({ error: 'Mã bài không hợp lệ' });
  const body = req.body || {};
  const groups = {};
  for (const [id, o] of Object.entries(body.groups || {})) {
    if (!/^(slides|design|transition|animation|notes|slide\d{1,3})$/.test(id)) continue;
    const g = {};
    if (typeof o.points === 'number' && o.points >= 0) g.points = o.points;
    if (typeof o.description === 'string' && o.description.trim()) g.description = o.description.trim().slice(0, 200);
    if (o.skip === true) g.skip = true;
    if (id === 'transition' && o.exact === true) g.exact = true;
    if (Object.keys(g).length) groups[id] = g;
  }
  const out = { exercise: ex, max_score: Number(body.max_score) > 0 ? Number(body.max_score) : 10, groups };
  backup(critPath(ex), path.join(cfg.CRITERIA_DIR, 'backup'));
  if (!Object.keys(groups).length && out.max_score === 10) {
    if (fs.existsSync(critPath(ex))) fs.unlinkSync(critPath(ex));
  } else {
    fs.writeFileSync(critPath(ex), JSON.stringify(out, null, 2), 'utf8');
  }
  res.json({ ok: true });
});

// ---------------------------------------------------------------------------
//  Quyền truy cập của sinh viên: bộ bài nào được hiện & làm
// ---------------------------------------------------------------------------
const setsWithCount = () => access.sets().map((s) => ({ ...s, count: cfg.setExercises(s.key).length }));

router.get('/access', (req, res) => res.json(setsWithCount()));

// Thông số chấm chung cho mọi bài Word: thang điểm, ngưỡng ghép dòng, dung sai
router.get('/word-grading', (req, res) => res.json({ ...access.wordGrading(), defaults: access.WORD_DEFAULTS }));
router.put('/word-grading', express.json(), (req, res) => {
  try { res.json(access.saveWordGrading(req.body || {})); } catch (e) { res.status(400).json({ error: e.message }); }
});

// ---------------------------------------------------------------------------
//  Trắc nghiệm: đề JSON trong QUIZ_DIR (xem server/quiz.js)
// ---------------------------------------------------------------------------
const quiz = require('./quiz');
router.get('/quiz', (req, res) => {
  const counts = submissionCounts();
  const allMeta = meta.load();
  res.json(cfg.setExercises(setParam(req.query.set, 'quiz').key).map((ex) => {
    let r = null;
    let err = '';
    try { r = quiz.rules(ex); } catch (e) { err = e.message; }
    return { id: ex, title: meta.get(ex, allMeta).title || (r && r.title) || '', visible: meta.get(ex, allMeta).visible,
      updated: mtime(quiz.srcPath(ex)), prepared: !!r, error: err, rules: r, submissions: counts[ex] || 0 };
  }));
});
router.get('/quiz/in-progress', (req, res) => res.json(quiz.inProgress()));
router.get('/quiz/:ex', (req, res) => {
  const ex = req.params.ex.toUpperCase();
  if (!cfg.isQuiz(ex) || !fs.existsSync(quiz.srcPath(ex))) return res.status(404).json({ error: 'Không có đề này' });
  try { res.json(quiz.teacherInfo(ex)); } catch (e) { res.status(400).json({ error: e.message }); }
});
router.get('/quiz/:ex/file', (req, res) => {
  const ex = req.params.ex.toUpperCase();
  if (!cfg.isQuiz(ex) || !fs.existsSync(quiz.srcPath(ex))) return res.status(404).json({ error: 'Không có file' });
  res.download(quiz.srcPath(ex), `${ex}.json`);
});
router.post('/quiz/:ex/file', withUpload(memUpload(5, ['.json'])), (req, res) => {
  const ex = req.params.ex.toUpperCase();
  if (!cfg.isQuiz(ex)) return res.status(400).json({ error: 'Mã đề trắc nghiệm dạng TN1 / KTTN01 / THITN01…' });
  let z;
  try { z = quiz.validate(JSON.parse(String(req.file && req.file.buffer || '').replace(/^\uFEFF/, ''))); } catch (e) {
    return res.status(400).json({ error: `File đề không hợp lệ: ${e.message}` });
  }
  fs.mkdirSync(cfg.setOf(ex).dir, { recursive: true });
  backup(quiz.srcPath(ex), backupDir(ex));
  fs.writeFileSync(quiz.srcPath(ex), JSON.stringify(z, null, 1), 'utf8');
  res.json({ ok: true, questions: z.questions.length });
});

// ---------------------------------------------------------------------------
//  Bài chấm theo kịch bản riêng (<MÃ>.cham.json): AutoCAD, Python, Word/Excel của môn – xem server/plugin.js
// ---------------------------------------------------------------------------
router.get('/plugin', (req, res) => {
  const s = cfg.setByKey(String(req.query.set || ''));
  if (!s) return res.status(400).json({ error: 'Thiếu bộ bài' });
  const allMeta = meta.load();
  res.json(plugin.list(s.key, submissionCounts(), (ex) => meta.get(ex, allMeta)));
});
router.get('/plugin/:ex', (req, res) => {
  const ex = req.params.ex.toUpperCase();
  if (!plugin.has(ex)) return res.status(404).json({ error: 'Bài này không chấm theo kịch bản' });
  const d = plugin.desc(ex);
  res.json({ ...plugin.info(ex), command: d.command || [], timeout_s: d.timeout_s || 90, oda: !!plugin.findOda(),
    file: path.relative(cfg.DATA_DIR, cfg.pluginPath(ex)) });
});
router.get('/plugin/:ex/file', (req, res) => {
  const ex = req.params.ex.toUpperCase();
  if (!plugin.has(ex)) return res.status(404).json({ error: 'Không có file' });
  res.download(cfg.pluginPath(ex), `${ex}${cfg.PLUGIN_EXT}`);
});
router.post('/plugin/:ex/file', withUpload(memUpload(1, ['.json'])), (req, res) => {
  const ex = req.params.ex.toUpperCase();
  if (!cfg.setOf(ex) || cfg.isQuiz(ex)) return res.status(400).json({ error: 'Mã bài không hợp lệ' });
  let d;
  try { d = JSON.parse(String(req.file && req.file.buffer || '').replace(/^\uFEFF/, '')); } catch (e) {
    return res.status(400).json({ error: `File không phải JSON: ${e.message}` });
  }
  if (!Array.isArray(d.command) || !d.command.length) return res.status(400).json({ error: 'Thiếu "command": ["script.py", "đối số"…]' });
  const script = path.resolve(cfg.PLUGIN_DIR, String(d.command[0]));
  if (!script.startsWith(path.resolve(cfg.PLUGIN_DIR) + path.sep) || !fs.existsSync(script)) {
    return res.status(400).json({ error: `Không có script ${d.command[0]} trong thư mục ${cfg.PLUGIN_DIR}` });
  }
  fs.mkdirSync(cfg.setOf(ex).dir, { recursive: true });
  backup(cfg.pluginPath(ex), backupDir(ex));
  fs.writeFileSync(cfg.pluginPath(ex), JSON.stringify(d, null, 1), 'utf8');
  res.json({ ok: true });
});

// ---------------------------------------------------------------------------
//  Lộ trình môn học (học liệu + bài chấm theo chương) – xem server/course.js
// ---------------------------------------------------------------------------
const course = require('./course');
router.get('/course', (req, res) => res.json(course.teacherView()));
router.put('/course/chapters', express.json(), (req, res) => res.json({ open: course.setOpen((req.body || {}).open) }));

// Bài giảng: danh sách + API cho trình sửa (/bai-giang/editor.html)
const lessonsMod = require('./lessons');
router.get('/lessons', (req, res) => res.json({ open: access.options().lessons_open, lessons: lessonsMod.lessons() }));
router.use('/lessons', lessonsMod.editorRouter);

// Tùy chọn khác cho sinh viên: { excel_download }
router.get('/options', (req, res) => res.json(access.options()));
router.put('/options', express.json(), (req, res) => res.json(access.saveOptions(req.body || {})));

// ---------------------------------------------------------------------------
//  Phát đề kiểm tra / thi KTHP (mỗi SV 1 đề / bộ; phát hết lượt đề rồi mới lặp lại)
// ---------------------------------------------------------------------------
const assign = require('./assign');
const examSet = (req, res) => {
  const k = String(req.params.set || '');
  if (!assign.isExamSet(k)) { res.status(400).json({ error: 'Chỉ phát đề cho bộ kiểm tra / thi KTHP' }); return null; }
  return k;
};
const clsOf = (v) => String(v || '').trim();

router.get('/assign', (req, res) => {
  const open = access.load();
  res.json({ mode: access.options().assign_mode,
    sets: assign.summary(clsOf(req.query.class)).map((s) => ({ ...s, open: open[s.key] })) });
});

// Phát đề: { class, redo, mode } – mặc định chỉ phát cho SV chưa có đề, theo cách phát trong Cài đặt
router.post('/assign/:set', express.json(), (req, res) => {
  const k = examSet(req, res);
  if (!k) return;
  const b = req.body || {};
  try {
    res.json(assign.distribute(k, { mode: assign.MODES.includes(b.mode) ? b.mode : access.options().assign_mode,
      cls: clsOf(b.class), redo: b.redo === true }));
  } catch (e) { res.status(400).json({ error: e.message }); }
});

router.get('/assign/:set', (req, res) => {
  const k = examSet(req, res);
  if (!k) return;
  const cls = clsOf(req.query.class);
  const rows = assign.list(k, cls);
  // số lần nộp đề được phát (để GV biết trước khi đổi đề)
  const subs = Object.fromEntries(db.prepare(`SELECT student_id || ':' || exercise k, COUNT(*) n FROM submissions
    WHERE student_id IS NOT NULL GROUP BY student_id, exercise`).all().map((r) => [r.k, r.n]));
  res.json({ pool: assign.pool(k), rows: rows.map((r) => ({ ...r, submissions: r.exercise ? subs[`${r.id}:${r.exercise}`] || 0 : 0 })) });
});

// Đổi / bỏ đề của 1 SV: { exercise } (rỗng = thu hồi)
router.put('/assign/:set/:sid', express.json(), (req, res) => {
  const k = examSet(req, res);
  if (!k) return;
  try {
    res.json({ exercise: assign.setOne(k, Number(req.params.sid), String((req.body || {}).exercise || '').toUpperCase()) });
  } catch (e) { res.status(400).json({ error: e.message }); }
});

// Thu hồi đề của mọi SV trong phạm vi (?class=)
router.delete('/assign/:set', (req, res) => {
  const k = examSet(req, res);
  if (!k) return;
  res.json({ cleared: assign.clear(k, clsOf(req.query.class)) });
});

router.put('/access', express.json(), (req, res) => {
  const before = access.load();
  const now = access.save(req.body || {});
  res.json(setsWithCount());
  // Bộ vừa mở: chuẩn bị sẵn đề (ảnh trang Word / bảng Excel / ảnh slide) ở chế độ nền
  const opened = cfg.SETS.filter((s) => now[s.key] && !before[s.key]);
  (async () => {
    for (const s of opened) {
      const list = cfg.setExercises(s.key).filter((ex) => !plugin.has(ex));   // bài chấm theo kịch bản: không cần chuẩn bị
      if (s.type === 'word') await require('./render').prewarm(list);
      else if (s.type === 'excel') await excel.prewarm(list);
      else if (s.type === 'ppt') await ppt.prewarm(list);     // trắc nghiệm: không cần chuẩn bị
    }
  })().catch((e) => console.log(`[access] ${e.message}`));
});

router.get('/criteria-help', (req, res) => {
  res.type('text/plain; charset=utf-8').send(fs.readFileSync(path.join(cfg.CRITERIA_DIR, 'README_TIEU_CHI.md'), 'utf8'));
});

// ---------------------------------------------------------------------------
//  Bảng điểm
// ---------------------------------------------------------------------------
function buildQuery(f) {
  const where = [];
  const params = {};
  if (f.exercise && cfg.setOf(f.exercise)) { where.push('s.exercise = @exercise'); params.exercise = f.exercise; }
  if (f.class) { where.push('s.class_name = @class'); params.class = f.class; }
  if (f.status) { where.push('s.status = @status'); params.status = f.status; }
  if (f.q) {
    where.push('(s.student_name LIKE @q OR s.student_code LIKE @q)');
    params.q = `%${f.q}%`;
  }
  if (f.from) { where.push('s.created_at >= @from'); params.from = f.from; }
  if (f.to) { where.push('s.created_at < date(@to, \'+1 day\')'); params.to = f.to; }
  if (f.mode === 'best' || f.mode === 'latest') {
    const order = f.mode === 'best' ? 's2.score DESC, s2.id DESC' : 's2.id DESC';
    where.push(`s.status = 'done' AND s.id = (SELECT s2.id FROM submissions s2
      WHERE s2.student_code = s.student_code AND s2.exercise = s.exercise AND s2.status = 'done'
      ORDER BY ${order} LIMIT 1)`);
  }
  return { sql: where.length ? `WHERE ${where.join(' AND ')}` : '', params };
}

const filtersOf = (qs) => ({
  exercise: String(qs.exercise || '').toUpperCase(), class: String(qs.class || ''),
  status: ['queued', 'grading', 'done', 'error'].includes(qs.status) ? qs.status : '',
  q: String(qs.q || '').trim(), mode: String(qs.mode || 'all'),
  from: /^\d{4}-\d{2}-\d{2}$/.test(qs.from || '') ? qs.from : '',
  to: /^\d{4}-\d{2}-\d{2}$/.test(qs.to || '') ? qs.to : '',
});

const LIST_COLS = `s.id, s.exercise, s.student_name, s.student_code, s.class_name, s.original_name,
  s.status, s.score, s.max_score, s.error, s.created_at, s.finished_at`;

router.get('/submissions', (req, res) => {
  const f = filtersOf(req.query);
  const { sql, params } = buildQuery(f);
  const limit = Math.min(Math.max(parseInt(req.query.limit, 10) || 100, 1), 500);
  const offset = Math.max(parseInt(req.query.offset, 10) || 0, 0);
  const total = db.prepare(`SELECT COUNT(*) n FROM submissions s ${sql}`).get(params).n;
  const rows = db.prepare(`SELECT ${LIST_COLS} FROM submissions s ${sql}
    ORDER BY s.id DESC LIMIT ${limit} OFFSET ${offset}`).all(params);
  const st = db.prepare(`SELECT COUNT(*) n, AVG(score) avg, MAX(score) max, MIN(score) min
    FROM submissions s ${sql ? sql + ' AND' : 'WHERE'} s.status='done'`).get(params);
  rows.forEach((r) => { r.position = r.status === 'queued' ? queue.position(r.id) : undefined; });
  res.json({ total, rows, stats: st });
});

router.get('/classes', (req, res) => {
  res.json(db.prepare(`SELECT DISTINCT class_name c FROM submissions WHERE class_name <> '' ORDER BY c`)
    .all().map((r) => r.c));
});

router.get('/submissions/:id', (req, res) => {
  const s = q.byId.get(Number(req.params.id));
  if (!s) return res.status(404).json({ error: 'Không tìm thấy' });
  const { stored_path: sp, result_json: rj, token, ...rest } = s; // eslint-disable-line no-unused-vars
  res.json({ ...rest, result: rj ? JSON.parse(rj) : null, file_exists: fs.existsSync(sp) });
});

router.get('/submissions/:id/file', (req, res) => {
  const s = q.byId.get(Number(req.params.id));
  if (!s || !fs.existsSync(s.stored_path)) return res.status(404).json({ error: 'Không còn file' });
  const safe = (x) => String(x || '').replace(/[\\/:*?"<>|]+/g, '_');
  res.download(s.stored_path, `${safe(s.student_code)}_${s.exercise}_${safe(s.original_name || 'bai.docx')}`);
});

function regrade(id) {
  q.requeue.run(id);
  queue.enqueue(id);
}

router.post('/submissions/:id/regrade', (req, res) => {
  const s = q.byId.get(Number(req.params.id));
  if (!s) return res.status(404).json({ error: 'Không tìm thấy' });
  if (s.status === 'queued' || s.status === 'grading') return res.json({ ok: true });
  if (!fs.existsSync(s.stored_path)) return res.status(400).json({ error: 'Không còn file bài làm' });
  regrade(s.id);
  res.json({ ok: true });
});

router.post('/exercises/:ex/regrade-all', (req, res) => {
  const ex = req.params.ex.toUpperCase();
  if (!cfg.setOf(ex)) return res.status(400).json({ error: 'Mã bài không hợp lệ' });
  const rows = db.prepare(`SELECT id, stored_path FROM submissions WHERE exercise=? AND status IN ('done','error')`).all(ex);
  let n = 0;
  for (const r of rows) if (fs.existsSync(r.stored_path)) { regrade(r.id); n++; }
  res.json({ ok: true, count: n });
});

router.delete('/submissions/:id', (req, res) => {
  const s = q.byId.get(Number(req.params.id));
  if (!s) return res.status(404).json({ error: 'Không tìm thấy' });
  if (s.status === 'grading') return res.status(400).json({ error: 'Bài đang được chấm, thử lại sau' });
  queue.remove(s.id);
  db.prepare('DELETE FROM submissions WHERE id=?').run(s.id);
  fs.unlink(s.stored_path, () => {});
  res.json({ ok: true });
});

// ---------------------------------------------------------------------------
//  Xuất Excel
// ---------------------------------------------------------------------------
router.get('/export.xlsx', async (req, res) => {
  const f = filtersOf(req.query);
  const { sql, params } = buildQuery(f);
  const rows = db.prepare(`SELECT s.*, NULL AS stored_path FROM submissions s ${sql}
    ORDER BY s.class_name, s.student_code, s.exercise, s.id`).all(params);

  const wb = new ExcelJS.Workbook();
  wb.creator = 'Chấm Word';
  wb.created = new Date();

  // Sheet 1: danh sách bài nộp
  const ws = wb.addWorksheet('Bảng điểm', { views: [{ state: 'frozen', ySplit: 1 }] });
  ws.columns = [
    { header: 'STT', key: 'stt', width: 6 },
    { header: 'Mã SV', key: 'code', width: 14 },
    { header: 'Họ và tên', key: 'name', width: 26 },
    { header: 'Lớp', key: 'cls', width: 12 },
    { header: 'Bài', key: 'ex', width: 6 },
    { header: 'Điểm', key: 'score', width: 8 },
    { header: 'Thang điểm', key: 'max', width: 10 },
    { header: 'Trạng thái', key: 'status', width: 12 },
    { header: 'Thời gian nộp', key: 'time', width: 19 },
    { header: 'Tên file', key: 'file', width: 24 },
    { header: 'Lỗi', key: 'errors', width: 80 },
  ];
  const ST = { queued: 'Đang chờ', grading: 'Đang chấm', done: 'Đã chấm', error: 'Lỗi' };
  rows.forEach((r, i) => {
    let errs = r.error || '';
    if (r.result_json) {
      try { errs = JSON.parse(r.result_json).errors.join('\n'); } catch { /* */ }
    }
    ws.addRow({
      stt: i + 1, code: r.student_code, name: r.student_name, cls: r.class_name, ex: r.exercise,
      score: r.score, max: r.max_score, status: ST[r.status] || r.status, time: r.created_at,
      file: r.original_name, errors: errs,
    });
  });
  styleSheet(ws);
  ws.getColumn('errors').alignment = { wrapText: true, vertical: 'top' };
  ws.getColumn('score').numFmt = '0.00';

  // Sheet 2: tổng hợp điểm cao nhất mỗi bài theo sinh viên
  const pf = { ...f, mode: 'best', exercise: '' };
  const pq = buildQuery(pf);
  const best = db.prepare(`SELECT s.student_code, s.student_name, s.class_name, s.exercise, s.score
    FROM submissions s ${pq.sql}`).all(pq.params);
  const students = new Map();
  for (const b of best) {
    const k = b.student_code;
    if (!students.has(k)) students.set(k, { code: k, name: b.student_name, cls: b.class_name });
    students.get(k)[b.exercise] = b.score;
  }
  const present = new Set(best.map((b) => b.exercise));
  const exCols = cfg.allExercises().filter((ex) => present.has(ex));
  const ws2 = wb.addWorksheet('Tổng hợp (điểm cao nhất)', { views: [{ state: 'frozen', ySplit: 1, xSplit: 3 }] });
  ws2.columns = [
    { header: 'Mã SV', key: 'code', width: 14 },
    { header: 'Họ và tên', key: 'name', width: 26 },
    { header: 'Lớp', key: 'cls', width: 12 },
    ...exCols.map((ex) => ({ header: ex, key: ex, width: 7 })),
    { header: 'Số bài', key: 'n', width: 8 },
    { header: 'Trung bình', key: 'avg', width: 11 },
  ];
  [...students.values()].sort((a, b) => (a.cls + a.code).localeCompare(b.cls + b.code, 'vi')).forEach((s) => {
    const vals = exCols.map((ex) => s[ex]).filter((v) => typeof v === 'number');
    ws2.addRow({ ...s, n: vals.length, avg: vals.length ? vals.reduce((a, b) => a + b, 0) / vals.length : null });
  });
  styleSheet(ws2);
  [...exCols, 'avg'].forEach((k) => { ws2.getColumn(k).numFmt = '0.00'; });

  const name = `bang-diem${f.exercise ? '-' + f.exercise : ''}${f.class ? '-' + f.class.replace(/[^\w-]/g, '') : ''}-${stamp().slice(0, 8)}.xlsx`;
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename="${name}"`);
  await wb.xlsx.write(res);
  res.end();
});

function styleSheet(ws) {
  const h = ws.getRow(1);
  h.font = { bold: true, color: { argb: 'FFFFFFFF' } };
  h.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F5FBF' } };
  h.alignment = { vertical: 'middle', horizontal: 'center' };
  ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: ws.columns.length } };
}

module.exports = router;
