// Quản lý chương trình chiếu màn hình (grader/screen_share.py) – thay cho stream_control.py bản PHP.
// Python chỉ nghe 127.0.0.1:STREAM_PORT; Node chuyển tiếp luồng cho sinh viên qua cổng web,
// nên không phải mở thêm cổng tường lửa và luồng được kiểm tra đăng nhập.
const fs = require('fs');
const os = require('os');
const path = require('path');
const http = require('http');
const { spawn, execFile } = require('child_process');
const cfg = require('./config');

const SCRIPT = path.join(cfg.ROOT, 'grader', 'screen_share.py');
const PORT = cfg.STREAM_PORT;
const CONFIG_FILE = path.join(cfg.DATA_DIR, 'stream.json');
const DEFAULTS = { monitor: 1, fps: 15, quality: 75, max_width: 1920 };
const LIMITS = { monitor: [1, 16], fps: [1, 30], quality: [30, 95], max_width: [640, 3840] };

let child = null;
let stopping = false;
let lastError = null;
let logTail = [];

function loadConfig() {
  let c = {};
  try { c = JSON.parse(fs.readFileSync(CONFIG_FILE, 'utf8')); } catch { /* chưa có */ }
  return normalize({ ...DEFAULTS, ...c });
}
function normalize(c) {
  const out = {};
  for (const [k, [lo, hi]] of Object.entries(LIMITS)) {
    const v = parseInt(c[k], 10);
    out[k] = Number.isFinite(v) ? Math.min(hi, Math.max(lo, v)) : DEFAULTS[k];
  }
  return out;
}
function saveConfig(c) {
  const n = normalize({ ...loadConfig(), ...c });
  fs.writeFileSync(CONFIG_FILE, JSON.stringify(n, null, 2));
  return n;
}

const running = () => !!child;

function fetchStatus(timeout = 1000) {
  return new Promise((resolve) => {
    const req = http.get({ host: '127.0.0.1', port: PORT, path: '/status', timeout }, (r) => {
      let body = '';
      r.setEncoding('utf8');
      r.on('data', (d) => { body += d; });
      r.on('end', () => { try { resolve(JSON.parse(body)); } catch { resolve(null); } });
    });
    req.on('timeout', () => req.destroy());
    req.on('error', () => resolve(null));
  });
}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

async function start(overrides) {
  const conf = overrides ? saveConfig(overrides) : loadConfig();
  if (child) return { ok: true, message: 'Đang chiếu màn hình.' };
  lastError = null;
  logTail = [];
  stopping = false;
  const args = [SCRIPT, '--watch-stdin', '--port', String(PORT), '--monitor', String(conf.monitor),
    '--fps', String(conf.fps), '--quality', String(conf.quality), '--max-width', String(conf.max_width)];
  const proc = spawn(cfg.PYTHON, args, {
    cwd: cfg.ROOT, windowsHide: true, stdio: ['pipe', 'pipe', 'pipe'],
    env: { ...process.env, PYTHONIOENCODING: 'utf-8', PYTHONUNBUFFERED: '1' },
  });
  child = proc;
  const pipe = (s) => s.on('data', (d) => d.toString('utf8').split(/\r?\n/).filter(Boolean).forEach((l) => {
    console.log('[screen]', l);
    logTail.push(l);
    if (logTail.length > 20) logTail.shift();
  }));
  pipe(proc.stdout);
  pipe(proc.stderr);
  proc.on('error', (e) => { lastError = `Không chạy được Python: ${e.message}`; });
  proc.on('exit', (code) => {
    console.log(`[screen] thoát (mã ${code})`);
    if (child === proc) child = null;
    if (!stopping && code) lastError = logTail[logTail.length - 1] || `Chương trình chiếu dừng (mã ${code})`;
  });

  // Chờ đúng tiến trình vừa chạy trả lời và chụp được khung đầu (hoặc báo lỗi).
  const deadline = Date.now() + 8000;
  while (Date.now() < deadline) {
    if (child !== proc) return { ok: false, message: `Không bật được chiếu màn hình: ${lastError || 'lỗi không rõ'}` };
    const st = await fetchStatus(500);
    if (st && st.pid === proc.pid && (st.live || st.error)) {
      return st.error ? { ok: false, message: st.error } : { ok: true, message: 'Đã bắt đầu chiếu màn hình.' };
    }
    await sleep(200);
  }
  return { ok: false, message: 'Chương trình chiếu không phản hồi sau 8 giây (xem data\\logs\\server.log).' };
}

async function stop() {
  const proc = child;
  if (!proc) return { ok: true, message: 'Chiếu màn hình đang tắt.' };
  stopping = true;
  await new Promise((res) => {
    const t = setTimeout(res, 3000);
    proc.once('exit', () => { clearTimeout(t); res(); });
    try { proc.kill(); } catch { /* đã thoát */ }
  });
  child = null;
  await sleep(300); // chờ Windows nhả cổng
  return { ok: true, message: 'Đã dừng chiếu màn hình.' };
}

async function restart(overrides) {
  await stop();
  return start(overrides);
}

// Danh sách màn hình (cache 30 giây: chạy Python mất ~0,3 giây)
let monCache = { at: 0, list: null };
function monitors() {
  if (monCache.list && Date.now() - monCache.at < 30000) return Promise.resolve(monCache.list);
  return new Promise((resolve) => {
    execFile(cfg.PYTHON, [SCRIPT, '--list-monitors'], { windowsHide: true, timeout: 15000, cwd: cfg.ROOT },
      (err, stdout) => {
        let list = [];
        try { list = JSON.parse(stdout); } catch { /* thiếu mss... */ }
        if (!err && list.length) monCache = { at: Date.now(), list };
        resolve(list);
      });
  });
}

// Địa chỉ IPv4 trong LAN (để giáo viên đọc link cho sinh viên)
function lanAddresses() {
  const ips = [];
  for (const list of Object.values(os.networkInterfaces())) {
    for (const a of list || []) {
      if ((a.family === 'IPv4' || a.family === 4) && !a.internal && !a.address.startsWith('169.254.')) ips.push(a.address);
    }
  }
  const priv = (ip) => /^(10\.|192\.168\.|172\.(1[6-9]|2\d|3[01])\.)/.test(ip);
  return ips.sort((a, b) => priv(b) - priv(a));
}

async function status() {
  const st = child ? await fetchStatus() : null;
  return {
    running: !!child,
    live: !!(st && st.live),
    error: (st && st.error) || (!child ? lastError : null),
    viewers: st ? st.viewers : 0,
    fps: st ? st.fps : 0,
    kbps: st ? st.kbps : 0,
    size: st ? st.size : null,
    monitor: st ? st.monitor : null,
    config: loadConfig(),
    urls: lanAddresses().map((ip) => `http://${ip}${cfg.PORT === 80 ? '' : `:${cfg.PORT}`}/stream.html`),
  };
}

// Chuyển tiếp luồng nhị phân tới trình duyệt. pipe() giữ áp lực ngược: trình duyệt chậm -> Python
// bị chặn ghi -> người xem đó tự gộp các ô thay đổi, không làm chậm cả lớp.
function proxy(req, res) {
  if (!child) return res.status(503).json({ error: 'Giáo viên chưa chiếu màn hình' });
  const up = http.get({ host: '127.0.0.1', port: PORT, path: '/stream' }, (r) => {
    if (r.statusCode !== 200) { r.resume(); if (!res.headersSent) res.status(503).end(); return; }
    req.socket.setNoDelay(true);
    res.writeHead(200, { 'Content-Type': 'application/octet-stream', 'Cache-Control': 'no-store',
      'X-Content-Type-Options': 'nosniff' });
    res.flushHeaders();
    r.pipe(res);
    r.on('error', () => res.destroy());
  });
  up.on('error', () => { if (!res.headersSent) res.status(503).json({ error: 'Giáo viên chưa chiếu màn hình' }); else res.destroy(); });
  res.on('close', () => up.destroy());
}

module.exports = { start, stop, restart, status, monitors, proxy, running, loadConfig, lanAddresses };
