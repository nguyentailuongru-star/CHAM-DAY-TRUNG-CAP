// Khởi chạy + gọi dịch vụ chấm Python (grader/worker_server.py)
const { spawn, execFile } = require('child_process');
const cfg = require('./config');

const BASE = `http://127.0.0.1:${cfg.GRADER_PORT}`;
let child = null;
let stopping = false;

function startGrader() {
  if (cfg.GRADER_EXTERNAL) return;
  const env = { ...process.env, GRADER_WORKERS: String(cfg.GRADER_WORKERS),
    GRADER_PORT: String(cfg.GRADER_PORT), PYTHONIOENCODING: 'utf-8', PYTHONUNBUFFERED: '1' };
  child = spawn(cfg.PYTHON, [cfg.GRADER_SCRIPT], { cwd: cfg.ROOT, env, windowsHide: true });
  const pipe = (s) => s.on('data', (d) => d.toString('utf8').split(/\r?\n/).filter(Boolean)
    .forEach((l) => console.log('[grader]', l)));
  pipe(child.stdout);
  pipe(child.stderr);
  child.on('exit', (code) => {
    console.log(`[grader] thoát (mã ${code})`);
    child = null;
    if (!stopping) setTimeout(startGrader, 3000);
  });
}

async function health() {
  try {
    const r = await fetch(`${BASE}/health`, { signal: AbortSignal.timeout(3000) });
    return await r.json();
  } catch {
    return null;
  }
}

class GraderUnavailable extends Error {}

async function call(endpoint, body) {
  if (stopping) throw new GraderUnavailable('Hệ thống đang tắt');   // bài đang chờ giữ nguyên, chấm khi chạy lại
  let r;
  try {
    r = await fetch(`${BASE}${endpoint}`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(body),
      signal: AbortSignal.timeout(cfg.GRADE_HTTP_TIMEOUT_MS),
    });
  } catch (e) {
    if (e.name === 'TimeoutError') return { ok: false, error: 'Quá thời gian xử lý.' };
    throw new GraderUnavailable(e.message); // dịch vụ chưa chạy
  }
  if (r.status === 503) throw new GraderUnavailable('Dịch vụ chấm đang tắt');
  return r.json();
}

const grade = (exercise, filePath) => call('/grade', { exercise, path: filePath });
const draft = (exercise) => call('/draft', { exercise });
const validate = (exercise, criteria) => call('/validate', { exercise, criteria });
const render = (exercise) => call('/render', { exercise });
const excelInfo = (exercise) => call('/excel_info', { exercise });
const excelSelf = (exercise) => call('/excel_self', { exercise });
const pptInfo = (exercise) => call('/ppt_info', { exercise });
const pptSelf = (exercise) => call('/ppt_self', { exercise });

// Kill cả cây tiến trình (dịch vụ chấm + các worker con); Word/Excel/PowerPoint mồ côi (nếu có)
// được dọn ở lần khởi động sau nhờ data/word_pids.json.
function killTree(pid) {
  return new Promise((res) => {
    if (process.platform !== 'win32') { try { process.kill(pid, 'SIGKILL'); } catch { /* */ } res(); return; }
    execFile('taskkill', ['/PID', String(pid), '/T', '/F'], { windowsHide: true }, () => res());
  });
}

async function stopGrader() {
  stopping = true;
  if (!child) return;
  const proc = child;
  const exited = new Promise((res) => proc.once('exit', res));
  try {
    await fetch(`${BASE}/shutdown`, { method: 'POST', body: '{}', signal: AbortSignal.timeout(3000) });
  } catch { /* dịch vụ không trả lời: kill luôn */ }
  // dịch vụ chấm tự đóng Word/Excel/PowerPoint rồi thoát (tối đa ~15 giây); quá hạn -> kill cả cây
  const ok = await Promise.race([exited.then(() => true), new Promise((r) => setTimeout(() => r(false), 20000))]);
  if (!ok && proc.exitCode === null) {
    console.log('[grader] không tự thoát – buộc dừng');
    await killTree(proc.pid);
  }
}

const isStopping = () => stopping;

module.exports = {
  isStopping, startGrader, stopGrader, grade, draft, validate, render, excelInfo, excelSelf, pptInfo, pptSelf, health, GraderUnavailable,
};
