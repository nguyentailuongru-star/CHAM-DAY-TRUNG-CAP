// Đề PowerPoint: ảnh từng slide + media.zip (hình ảnh trong đáp án) + danh sách yêu cầu chấm.
// Dịch vụ chấm Python tạo ở data/cache/ppt/<PPn>/, cache theo mã băm đáp án (và thời điểm sửa tùy chỉnh).
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const cfg = require('./config');
const grader = require('./grader');

const OUT_DIR = path.join(cfg.DATA_DIR, 'cache', 'ppt');
const inflight = new Map();

const srcPath = (ex) => cfg.srcPath(ex) || path.join(cfg.PPT_DIR, `${ex}.pptx`);
const ovPath = (ex) => path.join(cfg.CRITERIA_DIR, `${ex}.json`);
const sha1 = (p) => crypto.createHash('sha1').update(fs.readFileSync(p)).digest('hex');
const readJson = (p) => { try { return JSON.parse(fs.readFileSync(p, 'utf8')); } catch { return null; } };
const ovStamp = (ex) => { try { return fs.statSync(ovPath(ex)).mtimeMs; } catch { return 0; } };

function once(key, fn) {
  if (!inflight.has(key)) inflight.set(key, fn().finally(() => inflight.delete(key)));
  return inflight.get(key);
}

function cachedInfo(ex) {
  const i = readJson(path.join(OUT_DIR, ex, 'info.json'));
  try {
    if (!i || i.fingerprint !== sha1(srcPath(ex))) return null;
    if (!i.slides.every((s) => s.endsWith('.webp') && fs.existsSync(path.join(OUT_DIR, ex, s)))) return null;
    return i;
  } catch { return null; }
}

// Ảnh slide + media (dựng nếu cần)
async function info(ex) {
  if (!fs.existsSync(srcPath(ex))) return null;
  return cachedInfo(ex) || once(`info:${ex}`, async () => {
    const r = await grader.pptInfo(ex);
    if (!r.ok) throw new Error(r.error || 'Không đọc được file PowerPoint');
    return r.result;
  });
}

// Tự chấm đáp án -> danh sách tiêu chí (dùng làm "Yêu cầu" cho sinh viên + hộp chỉnh điểm)
function cachedSelf(ex) {
  const s = readJson(path.join(OUT_DIR, ex, 'self.json'));
  try {
    if (!s || s.fingerprint !== sha1(srcPath(ex)) || s.ov !== ovStamp(ex)) return null;
    return s.result;
  } catch { return null; }
}

async function selfCheck(ex) {
  if (!fs.existsSync(srcPath(ex))) return null;
  return cachedSelf(ex) || once(`self:${ex}`, async () => {
    const r = await grader.pptSelf(ex);
    if (!r.ok) throw new Error(r.error || 'Không chấm được đáp án');
    fs.mkdirSync(path.join(OUT_DIR, ex), { recursive: true });
    fs.writeFileSync(path.join(OUT_DIR, ex, 'self.json'),
      JSON.stringify({ fingerprint: sha1(srcPath(ex)), ov: ovStamp(ex), result: r.result }));
    return r.result;
  });
}

function requirements(ex) {
  const s = cachedSelf(ex);
  if (!s) return { requirements: [], max_score: null };
  return { requirements: s.criteria.map((c) => ({ description: c.description, points: c.points, hard: !!c.hard })),
    max_score: s.max_score };
}

const title = (ex) => { const i = cachedInfo(ex); return i ? i.title : ''; };

async function prewarm(list) {
  for (let i = 0; i < 60; i++) {
    if (await grader.health()) break;
    await new Promise((r) => setTimeout(r, 2000));
  }
  for (const ex of list || cfg.pptExercises().filter(require('./access').openFor)) {
    if (grader.isStopping()) break;   // đang tắt máy chủ: thôi chuẩn bị đề
    try { await info(ex); await selfCheck(ex); } catch (e) { console.log(`[ppt] ${ex}: ${e.message}`); }
  }
}

module.exports = { OUT_DIR, srcPath, ovPath, info, cachedInfo, selfCheck, requirements, title, prewarm };
