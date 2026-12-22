// Đề Excel: yêu cầu (sheet 3) + bảng tính (sheet 2) để hiển thị, và file đề cho sinh viên
// (đã xóa sheet đáp án). Dịch vụ chấm Python tạo ra ở data/cache/excel/<Exx>/, cache theo mã băm.
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const cfg = require('./config');
const grader = require('./grader');

const OUT_DIR = path.join(cfg.DATA_DIR, 'cache', 'excel');
const inflight = new Map();

const srcPath = (ex) => cfg.srcPath(ex) || path.join(cfg.EXCEL_DIR, `${ex}.xlsx`);

function cached(ex) {
  try {
    const info = JSON.parse(fs.readFileSync(path.join(OUT_DIR, ex, 'info.json'), 'utf8'));
    const fp = crypto.createHash('sha1').update(fs.readFileSync(srcPath(ex))).digest('hex');
    if (info.fingerprint !== fp || !fs.existsSync(path.join(OUT_DIR, ex, info.student_file))) return null;
    return info;
  } catch { return null; }
}

// Thông tin đề (dựng nếu cần). Trả null nếu không có file.
async function info(ex) {
  if (!fs.existsSync(srcPath(ex))) return null;
  const c = cached(ex);
  if (c) return c;
  if (!inflight.has(ex)) {
    inflight.set(ex, (async () => {
      const r = await grader.excelInfo(ex);
      if (!r.ok) throw new Error(r.error || 'Không đọc được file đề Excel');
      return r.result;
    })().finally(() => inflight.delete(ex)));
  }
  return inflight.get(ex);
}

async function studentFile(ex) {
  const i = await info(ex);
  return i ? path.join(OUT_DIR, ex, i.student_file) : null;
}

// Tiêu đề ngắn của bài: dòng đầu của sheet câu hỏi nếu là dòng tiêu đề (in đậm)
function title(ex) {
  const c = cached(ex);
  if (!c || !c.requirements.length) return '';
  const first = c.requirements[0];
  // bỏ qua dòng chung chung kiểu "Yêu cầu:", "YÊU CẦU TÍNH TOÁN", "1) …"
  if (!first.b || /^\s*\d/.test(first.text) || /^\s*y[eê]u\s*c[aầ]u/i.test(first.text)) return '';
  return first.text.replace(/^THỰC HÀNH\s*\d+\s*:\s*/i, '').trim();
}

async function prewarm(list) {
  for (let i = 0; i < 60; i++) {
    if (await grader.health()) break;
    await new Promise((r) => setTimeout(r, 2000));
  }
  for (const ex of list || cfg.excelExercises().filter(require('./access').openFor)) {
    if (grader.isStopping()) break;   // đang tắt máy chủ: thôi chuẩn bị đề
    try { await info(ex); } catch (e) { console.log(`[excel] ${ex}: ${e.message}`); }
  }
}

module.exports = { info, studentFile, cached, title, prewarm, srcPath };
