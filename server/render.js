// Ảnh đề bài dựng từ file đáp án (Word -> PDF -> PNG, do dịch vụ chấm Python thực hiện).
// Ảnh nằm ở data/cache/render/<Wx>/, tên file chứa mã băm đáp án nên cache trình duyệt an toàn.
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const cfg = require('./config');
const grader = require('./grader');

const RENDER_DIR = path.join(cfg.DATA_DIR, 'cache', 'render');
const inflight = new Map(); // ex -> Promise (tránh dựng trùng khi nhiều SV mở cùng lúc)

const keyPath = (ex) => cfg.srcPath(ex) || path.join(cfg.ANSWER_KEY_DIR, `${ex}.docx`);

function cached(ex) {
  try {
    const m = JSON.parse(fs.readFileSync(path.join(RENDER_DIR, ex, 'manifest.json'), 'utf8'));
    const fp = crypto.createHash('sha1').update(fs.readFileSync(keyPath(ex))).digest('hex');
    if (m.fingerprint !== fp) return null;
    if (!m.pages.every((p) => p.endsWith('.webp') && fs.existsSync(path.join(RENDER_DIR, ex, p)))) return null;
    return m.pages.map((p) => `/render/${ex}/${p}`);
  } catch { return null; }
}

// Trả về danh sách URL ảnh trang, dựng mới nếu cần. Ném lỗi nếu không dựng được.
async function pages(ex) {
  if (!fs.existsSync(keyPath(ex))) return null;
  const c = cached(ex);
  if (c) return c;
  if (!inflight.has(ex)) {
    inflight.set(ex, (async () => {
      const r = await grader.render(ex);
      if (!r.ok) throw new Error(r.error || 'Không dựng được ảnh đề');
      return r.result.pages.map((p) => `/render/${ex}/${p}`);
    })().finally(() => inflight.delete(ex)));
  }
  return inflight.get(ex);
}

// Dựng sẵn ảnh đề sau khi dịch vụ chấm sẵn sàng (để SV mở đề không phải chờ).
// list: danh sách bài (mặc định: bài Word thuộc các bộ đang mở cho sinh viên)
async function prewarm(list) {
  for (let i = 0; i < 60; i++) {
    if (await grader.health()) break;
    await new Promise((r) => setTimeout(r, 2000));
  }
  for (const ex of list || cfg.wordExercises().filter(require('./access').openFor)) {
    if (grader.isStopping()) break;   // đang tắt máy chủ: thôi chuẩn bị đề
    try { await pages(ex); } catch (e) { console.log(`[render] ${ex}: ${e.message}`); }
  }
}

module.exports = { pages, prewarm, RENDER_DIR };
