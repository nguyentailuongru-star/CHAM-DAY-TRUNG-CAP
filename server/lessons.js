// Bài giảng HTML (thư mục Bai_giang_word_excel) – thay cho editor.php, không dùng PHP.
//   /bai-giang/…                       xem bài giảng: giáo viên luôn xem được; sinh viên khi giáo viên bật "Cho sinh viên xem bài học"
//   /bai-giang/editor.html             trình sửa trực quan (chỉ giáo viên)
//   /api/teacher/lessons/editor?action=list|load|save   API cho trình sửa (sao lưu bản cũ vào .editor-backups/)
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const express = require('express');
const cfg = require('./config');
const auth = require('./auth');
const access = require('./access');

const DIR = path.resolve(process.env.LESSON_DIR || path.join(cfg.ROOT, 'Bai_giang_word_excel'));
const BACKUP_DIR = path.join(DIR, '.editor-backups');
const sha256 = (s) => crypto.createHash('sha256').update(s).digest('hex');

// Trang bài giảng (đã qua kiểm tra quyền)
function staticRouter(currentStudent) {
  const router = express.Router();
  const serve = express.static(DIR, { index: 'index.html', dotfiles: 'deny', redirect: true });
  router.use((req, res, next) => {
    let rel;
    try { rel = decodeURIComponent(req.path); } catch { return res.status(400).end(); }
    // không phục vụ mã PHP cũ, file ẩn, bản sao lưu
    if (/\.php$/i.test(rel) || /(^|\/)\./.test(rel)) return res.status(404).end();
    const teacher = !!auth.session(req, 'teacher');
    if (/^\/editor\.html$/i.test(rel) && !teacher) return res.redirect('/teacher.html');
    if (teacher) return next();
    if (!currentStudent(req)) return res.redirect('/');
    // Có lộ trình môn học (khoa-hoc.json): chỉ mở học liệu của các chương giáo viên đã mở; đáp án / giáo án luôn chặn
    const course = require('./course');
    const ok = course.studentMayOpen(rel);
    if (ok === false) {
      return res.status(403).type('html').send(`<!doctype html><meta charset="utf-8"><title>Học liệu</title>
        <body style="font:16px system-ui;padding:40px;color:#334155"><h2>Học liệu chưa mở</h2>
        <p>Giáo viên chưa mở phần này cho học viên. <a href="/hoc-lieu.html">Quay lại lộ trình học</a>.</p></body>`);
    }
    if (ok === true) return next();
    if (!access.options().lessons_open) {
      return res.status(403).type('html').send(`<!doctype html><meta charset="utf-8"><title>Bài học</title>
        <body style="font:16px system-ui;padding:40px;color:#334155"><h2>Bài học đang đóng</h2>
        <p>Giáo viên chưa mở phần xem bài học. <a href="/">Quay lại trang làm bài</a>.</p></body>`);
    }
    next();
  });
  router.use(serve);
  return router;
}

// Đường dẫn file HTML hợp lệ trong thư mục bài giảng
function htmlPath(rel) {
  const p = path.resolve(DIR, String(rel || ''));
  if (!p.startsWith(DIR + path.sep) || !/\.html?$/i.test(p) || p.includes(`${path.sep}.`)
    || path.basename(p).toLowerCase() === 'editor.html' || !fs.existsSync(p) || !fs.statSync(p).isFile()) {
    throw new Error('File HTML không hợp lệ hoặc nằm ngoài thư mục bài giảng.');
  }
  return p;
}

function listHtml(dir = DIR, base = '') {
  const out = [];
  for (const e of fs.readdirSync(dir, { withFileTypes: true })) {
    if (e.name.startsWith('.') || e.name === 'node_modules') continue;
    const rel = base ? `${base}/${e.name}` : e.name;
    if (e.isDirectory()) out.push(...listHtml(path.join(dir, e.name), rel));
    else if (/\.html?$/i.test(e.name) && e.name.toLowerCase() !== 'editor.html') out.push(rel);
  }
  return out;
}

const stamp = () => {   // yyyyMMdd-HHmmss theo giờ máy
  const d = new Date();
  const p = (n) => String(n).padStart(2, '0');
  return `${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}-${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}`;
};

// API trình sửa (gắn trong router giáo viên -> đã kiểm tra đăng nhập giáo viên)
const editorRouter = express.Router();
editorRouter.all('/editor', express.json({ limit: '25mb' }), (req, res) => {
  const action = String(req.query.action || '');
  try {
    if (action === 'list') {
      const files = listHtml().sort((a, b) => a.localeCompare(b, 'vi', { numeric: true, sensitivity: 'base' }));
      return res.json({ files });
    }
    if (action === 'load') {
      const html = fs.readFileSync(htmlPath(req.query.file), 'utf8');
      return res.json({ html, version: sha256(html) });
    }
    if (action === 'save') {
      if (req.method !== 'POST') return res.status(405).json({ error: 'Cần dùng POST.' });
      const { file, html, version } = req.body || {};
      const p = htmlPath(file);
      if (typeof html !== 'string' || !html.trim()) return res.status(400).json({ error: 'Nội dung HTML không được để trống.' });
      const old = fs.readFileSync(p, 'utf8');
      if (sha256(old) !== String(version || '')) {
        return res.status(409).json({ error: 'File đã thay đổi bên ngoài. Hãy sao chép phần sửa rồi tải lại file.' });
      }
      fs.mkdirSync(BACKUP_DIR, { recursive: true });
      const backup = `${path.basename(p)}.${stamp()}.${crypto.randomBytes(4).toString('hex')}.bak`;
      fs.writeFileSync(path.join(BACKUP_DIR, backup), old, 'utf8');
      const tmp = `${p}.${crypto.randomBytes(4).toString('hex')}.tmp`;
      fs.writeFileSync(tmp, html, 'utf8');
      fs.renameSync(tmp, p);
      return res.json({ version: sha256(html), backup: `.editor-backups/${backup}` });
    }
    if (action === 'auth') return res.json({ authenticated: true, token: '' });
    return res.status(400).json({ error: 'Thao tác không hợp lệ.' });
  } catch (e) {
    return res.status(400).json({ error: e.message });
  }
});

// Danh sách bài giảng (cho Cài đặt): tên file + tiêu đề trang
function lessons() {
  return listHtml().filter((f) => f !== 'index.html').map((f) => {
    let title = '';
    try { title = (fs.readFileSync(path.join(DIR, f), 'utf8').match(/<title>([^<]*)<\/title>/i) || [])[1] || ''; } catch { /* */ }
    return { file: f, title: title.trim() };
  }).sort((a, b) => a.file.localeCompare(b.file, 'vi', { numeric: true }));
}

module.exports = { DIR, staticRouter, editorRouter, lessons };
