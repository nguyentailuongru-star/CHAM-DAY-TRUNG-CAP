// Bộ bài nào sinh viên được thấy và làm + tùy chọn khác (giáo viên đặt ở Cài đặt). Lưu data/access.json
//   { "word-th": true, "word-kt": false, ..., "excel_download": true }
// Mặc định: các bộ thực hành mở, bộ kiểm tra / thi KTHP đóng; sinh viên được tải file đề Excel.
const fs = require('fs');
const path = require('path');
const cfg = require('./config');

const FILE = path.join(cfg.DATA_DIR, 'access.json');
const defaultOn = (s) => s.kind === 'th';
// excel_download: SV được tải file đề Excel; assign_mode: cách phát đề kiểm tra/thi – random | sequential
// lessons_open: sinh viên được xem bài giảng (menu "Xem bài học")
const OPTION_DEFAULTS = { excel_download: true, assign_mode: 'random', lessons_open: false };
const OPTION_OK = { assign_mode: (v) => ['random', 'sequential'].includes(v) };

function raw() {
  try { return JSON.parse(fs.readFileSync(FILE, 'utf8')) || {}; } catch { return {}; }
}
function write(patch) {
  fs.writeFileSync(FILE, JSON.stringify({ ...raw(), ...patch }, null, 2), 'utf8');
}

function load() {
  const saved = raw();
  return Object.fromEntries(cfg.SETS.map((s) => [s.key, typeof saved[s.key] === 'boolean' ? saved[s.key] : defaultOn(s)]));
}

function save(patch) {
  const cur = load();
  for (const [k, v] of Object.entries(patch || {})) {
    if (cfg.setByKey(k) && typeof v === 'boolean') cur[k] = v;
  }
  write(cur);
  return cur;
}

// Tùy chọn: { excel_download, assign_mode }
function options() {
  const saved = raw();
  return Object.fromEntries(Object.entries(OPTION_DEFAULTS)
    .map(([k, d]) => [k, typeof saved[k] === typeof d && (!OPTION_OK[k] || OPTION_OK[k](saved[k])) ? saved[k] : d]));
}

function saveOptions(patch) {
  const out = {};
  for (const [k, d] of Object.entries(OPTION_DEFAULTS)) {
    const v = (patch || {})[k];
    if (typeof v === typeof d && (!OPTION_OK[k] || OPTION_OK[k](v))) out[k] = v;
  }
  write(out);
  return options();
}

// Thông số chấm chung cho mọi bài Word (grader/grading.py đọc khóa "word_grading" để áp khi chấm)
const WORD_DEFAULTS = { max_score: 10, match_threshold: 60, size: 0.5, length_cm: 0.1, tab_cm: 0.1 };
const WORD_RANGE = { max_score: [1, 100], match_threshold: [30, 100], size: [0, 5], length_cm: [0, 2], tab_cm: [0, 2] };

function wordGrading() {
  const w = raw().word_grading || {};
  return Object.fromEntries(Object.entries(WORD_DEFAULTS).map(([k, d]) => {
    const v = Number(w[k]);
    return [k, Number.isFinite(v) && v >= WORD_RANGE[k][0] && v <= WORD_RANGE[k][1] ? v : d];
  }));
}

function saveWordGrading(patch) {
  const cur = wordGrading();
  for (const k of Object.keys(WORD_DEFAULTS)) {
    const v = Number((patch || {})[k]);
    if ((patch || {})[k] === undefined || (patch || {})[k] === '') continue;
    if (!Number.isFinite(v) || v < WORD_RANGE[k][0] || v > WORD_RANGE[k][1]) {
      throw new Error(`Giá trị "${k}" phải từ ${WORD_RANGE[k][0]} đến ${WORD_RANGE[k][1]}`);
    }
    cur[k] = Math.round(v * 1000) / 1000;
  }
  write({ word_grading: cur });
  return cur;
}

// Bài thuộc bộ đang mở cho sinh viên?
function openFor(ex) {
  const s = cfg.setOf(ex);
  return !!s && load()[s.key] === true;
}

// Danh sách bộ bài kèm trạng thái (cho trang giáo viên / thanh trên của sinh viên)
function sets() {
  const st = load();
  return cfg.SETS.map((s) => ({ key: s.key, type: s.type, kind: s.kind, label: s.label, open: st[s.key] }));
}

// Giá trị tự do khác lưu trong access.json (vd. chapters_open: các chương của lộ trình đang mở cho sinh viên)
const getKey = (k) => raw()[k];
const setKey = (k, v) => write({ [k]: v });

module.exports = { getKey, setKey, load, save, openFor, sets, options, saveOptions, wordGrading, saveWordGrading, WORD_DEFAULTS };
