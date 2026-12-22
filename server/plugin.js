// Bài chấm bằng KỊCH BẢN RIÊNG: mỗi bài có file <MÃ>.cham.json trong thư mục bộ bài, ví dụ
//   {
//     "title": "TH 5.4 · Layer và block",
//     "description": "Dòng 1\nDòng 2",            (đề tóm tắt, hiện cho học viên)
//     "sheet": "chuong-5/thuc-hanh/TH_5_4.html",  (phiếu trong LESSON_DIR – nút "Mở phiếu")
//     "accept": [".dxf", ".dwg"],                 (đuôi file được nộp; .dwg tự chuyển sang .dxf bằng ODA)
//     "command": ["cham.py", "cad", "TH5.4"],     (script trong PLUGIN_DIR + đối số; đường dẫn bài nộp thêm vào cuối)
//     "timeout_s": 60,
//     "requirements": [{ "description": "...", "points": 2 }],
//     "gv": [{ "description": "Giải thích cách làm", "points": 2 }]   (phần GV chấm tay, không tính vào điểm máy)
//   }
// Script in ra 1 dòng  @@KQ:<mã phiên>@@{"criteria":[{"description","points","earned","errors":[]}], "round":0.25}
// <mã phiên> đọc từ dòng đầu stdin: bài Python của học viên chạy chung tiến trình không đoán được để in kết quả giả.
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const { spawn } = require('child_process');
const cfg = require('./config');

const cache = new Map();   // ex -> { mtime, d }

class PluginError extends Error {}

function desc(ex) {
  const p = cfg.pluginPath(ex);
  let st;
  try { st = fs.statSync(p); } catch { return null; }
  const c = cache.get(ex);
  if (c && c.mtime === st.mtimeMs) return c.d;
  let d;
  try { d = JSON.parse(fs.readFileSync(p, 'utf8').replace(/^\uFEFF/, '')); } catch (e) {
    d = { error: `File ${ex}${cfg.PLUGIN_EXT} lỗi JSON: ${e.message}` };
  }
  if (!d.error && (!Array.isArray(d.command) || !d.command.length)) d.error = 'Thiếu "command" (script chấm)';
  if (!d.error) {
    const script = path.resolve(cfg.PLUGIN_DIR, String(d.command[0]));
    if (!script.startsWith(path.resolve(cfg.PLUGIN_DIR) + path.sep)) d.error = 'Script chấm phải nằm trong thư mục cham_rieng';
    else if (!fs.existsSync(script)) d.error = `Không có script chấm ${d.command[0]}`;
  }
  cache.set(ex, { mtime: st.mtimeMs, d });
  return d;
}

const has = (ex) => cfg.hasPlugin(ex);
const accept = (ex) => {
  const d = desc(ex);
  const a = d && Array.isArray(d.accept) && d.accept.length ? d.accept : cfg.ACCEPT[cfg.typeOf(ex)] || [];
  return a.map((x) => String(x).toLowerCase());
};
const sum = (a) => Math.round(a.reduce((s, x) => s + (Number(x.points) || 0), 0) * 100) / 100;

// Thông tin bài cho trang học viên (không lộ lệnh chấm)
function info(ex) {
  const d = desc(ex) || {};
  const req = Array.isArray(d.requirements) ? d.requirements : [];
  const gv = Array.isArray(d.gv) ? d.gv : [];
  return {
    plugin: true, title: d.title || '', ready: !d.error, error: d.error || null,
    description: d.description || '', sheet: d.sheet || null, accept: accept(ex),
    requirements: req.map((r) => ({ description: String(r.description || ''), points: Number(r.points) || 0 })),
    gv: gv.map((r) => ({ description: String(r.description || ''), points: Number(r.points) || 0 })),
    max_score: d.max_score != null ? Number(d.max_score) : req.length ? sum(req) : null, gv_points: sum(gv),
  };
}

// ---------------------------------------------------------------- kiểm tra file nộp
function head(p, n) {
  const fd = fs.openSync(p, 'r');
  const b = Buffer.alloc(n);
  const r = fs.readSync(fd, b, 0, n, 0);
  fs.closeSync(fd);
  return b.subarray(0, r);
}
// null = hợp lệ, chuỗi = lý do sai
function checkFile(p, ext) {
  const b = head(p, 4096);
  if (['.docx', '.xlsx', '.pptx'].includes(ext)) return b.length >= 4 && b[0] === 0x50 && b[1] === 0x4b ? null : `File không phải ${ext} hợp lệ`;
  if (ext === '.dwg') return /^AC10\d\d/.test(b.subarray(0, 6).toString('latin1')) ? null : 'File không phải bản vẽ .dwg';
  if (ext === '.dxf') {
    const t = b.toString('latin1');
    return t.startsWith('AutoCAD Binary DXF') || /^\s*0\s*\r?\n\s*(SECTION|\$?\w+)/.test(t) || /SECTION/.test(t) ? null : 'File không phải bản vẽ .dxf';
  }
  if (ext === '.py') {
    if (fs.statSync(p).size > 512 * 1024) return 'File .py quá lớn (tối đa 512 KB)';
    try { new TextDecoder('utf-8', { fatal: true }).decode(fs.readFileSync(p)); } catch { return 'File .py phải lưu dạng UTF-8'; }
    return null;
  }
  return null;
}

// ---------------------------------------------------------------- ODA: .dwg -> .dxf (theo CHAM-AUTOCAD/server/converter.js)
function findOda() {
  const roots = [process.env.ODA_PATH, 'C:\\Program Files\\ODA', 'C:\\Program Files (x86)\\ODA'].filter(Boolean);
  for (const r of roots) {
    if (r.toLowerCase().endsWith('.exe')) { if (fs.existsSync(r)) return r; continue; }
    let dirs = [];
    try { dirs = fs.readdirSync(r).filter((n) => /^ODAFileConverter/i.test(n)).sort().reverse(); } catch { /* không có */ }
    for (const d of dirs) {
      const exe = path.join(r, d, 'ODAFileConverter.exe');
      if (fs.existsSync(exe)) return exe;
    }
  }
  return null;
}
let odaBusy = Promise.resolve();
function dwgToDxf(dwg, work) {
  const job = odaBusy.then(() => new Promise((resolve, reject) => {
    const exe = findOda();
    if (!exe) return reject(new PluginError('Máy chấm chưa cài ODA File Converter nên chưa nhận được .dwg – hãy lưu thêm bản .dxf (Save As → AutoCAD 2013 DXF) và nộp file .dxf'));
    const inDir = path.join(work, 'oda_vao');
    const outDir = path.join(work, 'oda_ra');
    fs.mkdirSync(inDir, { recursive: true });
    fs.mkdirSync(outDir, { recursive: true });
    fs.copyFileSync(dwg, path.join(inDir, 'banve.dwg'));
    const child = spawn(exe, [inDir, outDir, 'ACAD2013', 'DXF', '0', '1', '*.DWG'], { windowsHide: true });
    const timer = setTimeout(() => { try { child.kill(); } catch { /* bỏ qua */ } }, 90000);
    child.on('error', (e) => { clearTimeout(timer); reject(e); });
    child.on('exit', () => {
      clearTimeout(timer);
      const out = path.join(outDir, 'banve.dxf');
      if (fs.existsSync(out) && fs.statSync(out).size > 0) return resolve(out);
      reject(new PluginError('Không đọc được file .dwg (ODA không chuyển được) – hãy nộp bản .dxf'));
    });
  }));
  odaBusy = job.catch(() => {});
  return job;
}

// ---------------------------------------------------------------- chấm
function run(d, file, nonce) {
  return new Promise((resolve, reject) => {
    const [script, ...args] = d.command;
    const child = spawn(cfg.PYTHON, ['-X', 'utf8', path.resolve(cfg.PLUGIN_DIR, String(script)), ...args.map(String), file], {
      cwd: path.dirname(file), windowsHide: true,
      env: { ...process.env, PYTHONIOENCODING: 'utf-8', PYTHONDONTWRITEBYTECODE: '1', CHAM_PLUGIN_DIR: cfg.PLUGIN_DIR },
    });
    let out = '';
    let err = '';
    child.stdout.on('data', (x) => { out += x; if (out.length > 4e6) out = out.slice(-1e6); });   // giữ phần cuối (dòng kết quả)
    child.stderr.on('data', (x) => { if (err.length < 2e5) err += x; });
    const ms = Math.min(Math.max(Number(d.timeout_s) || 90, 5), 600) * 1000;
    const timer = setTimeout(() => { try { child.kill(); } catch { /* bỏ qua */ } reject(new PluginError(`Quá ${ms / 1000} giây khi chấm (bài có vòng lặp vô hạn hoặc chờ input()?)`)); }, ms);
    child.on('error', (e) => { clearTimeout(timer); reject(new Error(`Không chạy được Python: ${e.message}`)); });
    child.on('close', () => {
      clearTimeout(timer);
      const tag = `@@KQ:${nonce}@@`;
      const line = out.split(/\r?\n/).reverse().find((l) => l.startsWith(tag));
      if (!line) {
        const last = err.trim().split(/\r?\n/).slice(-1)[0] || out.trim().split(/\r?\n/).slice(-1)[0] || '';
        return reject(new PluginError(`Bộ chấm dừng bất thường${last ? `: ${last.slice(0, 300)}` : ''}`));
      }
      try { resolve(JSON.parse(line.slice(tag.length))); } catch (e) { reject(new Error(`Kết quả chấm lỗi: ${e.message}`)); }
    });
    child.stdin.end(`${nonce}\n`);
  });
}

function toResult(ex, k, d) {
  const step = Number(k.round) || 0;
  const r2 = (x) => Math.round(x * 100) / 100;
  const criteria = (k.criteria || []).map((c) => {
    const points = r2(Number(c.points) || 0);
    const earned = r2(Math.max(0, Math.min(points, Number(c.earned) || 0)));
    const errors = (c.errors || []).map(String).filter(Boolean);
    return { description: String(c.description || ''), points, earned, passed: earned >= points - 1e-9, errors, hard: false };
  });
  let score = criteria.reduce((s, c) => s + c.earned, 0);
  if (step) score = Math.round(score / step) * step;
  const gv = Array.isArray(k.gv) ? k.gv : Array.isArray(d.gv) ? d.gv : [];
  const gvPts = sum(gv);
  return {
    score: r2(score), max_score: r2(criteria.reduce((s, c) => s + c.points, 0)), criteria, errors: (k.errors || []).map(String),
    plugin: true,
    note: gv.length ? `Phần giáo viên chấm thêm (tối đa ${String(gvPts).replace('.', ',')} điểm): ${gv.map((g) => g.description).join('; ')}` : '',
  };
}

// sub: bản ghi submissions. Trả { ok, result } hoặc { ok:false, error } như grader.grade
async function grade(sub) {
  const ex = sub.exercise;
  const d = desc(ex);
  if (!d) return { ok: false, error: `Không còn file ${ex}${cfg.PLUGIN_EXT}` };
  if (d.error) return { ok: false, error: d.error };
  const ext = (path.extname(sub.original_name || sub.stored_path) || path.extname(sub.stored_path)).toLowerCase();
  const work = path.join(cfg.DATA_DIR, 'work', 'plugin', `${sub.id}-${crypto.randomBytes(4).toString('hex')}`);
  fs.mkdirSync(work, { recursive: true });
  try {
    // tên file gọn (không dấu) + đúng đuôi: Python cần .py để nạp bài
    let file = path.join(work, `bai${ext}`);
    fs.copyFileSync(sub.stored_path, file);
    if (ext === '.dwg' && accept(ex).includes('.dxf')) file = await dwgToDxf(file, work);
    const k = await run(d, file, crypto.randomBytes(16).toString('hex'));
    if (k.fail) return { ok: false, error: String(k.fail) };
    return { ok: true, result: toResult(ex, k, d) };
  } catch (e) {
    if (e instanceof PluginError) return { ok: false, error: e.message };
    return { ok: false, error: `Lỗi chấm: ${e.message}` };
  } finally {
    fs.rm(work, { recursive: true, force: true }, () => {});
  }
}

// GV: danh sách bài của một bộ kèm trạng thái kịch bản
function list(setKey, counts, metaGet) {
  return cfg.setExercises(setKey).map((ex) => {
    const i = has(ex) ? info(ex) : null;
    const m = metaGet(ex);
    return { id: ex, title: m.title || (i && i.title) || '', visible: m.visible, plugin: !!i, ready: !!i && i.ready,
      error: i ? i.error : 'Thiếu file kịch bản chấm', accept: i ? i.accept : [], max_score: i ? i.max_score : null,
      gv_points: i ? i.gv_points : 0, submissions: counts[ex] || 0 };
  });
}

module.exports = { has, desc, info, accept, checkFile, grade, list, findOda, PluginError };
