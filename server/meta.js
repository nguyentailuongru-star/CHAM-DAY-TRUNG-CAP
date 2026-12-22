// Thông tin bài do giáo viên đặt: tên hiển thị, ẩn/hiện với sinh viên. Lưu data/exercises.json
const fs = require('fs');
const path = require('path');
const cfg = require('./config');

const FILE = path.join(cfg.DATA_DIR, 'exercises.json');

function load() {
  try { return JSON.parse(fs.readFileSync(FILE, 'utf8')); } catch { return {}; }
}

function get(ex, all) {
  const m = (all || load())[ex] || {};
  return { title: m.title || '', visible: m.visible !== false };
}

function set(ex, patch) {
  const all = load();
  const cur = all[ex] || {};
  if (typeof patch.title === 'string') cur.title = patch.title.trim().slice(0, 120);
  if (typeof patch.visible === 'boolean') cur.visible = patch.visible;
  all[ex] = cur;
  fs.writeFileSync(FILE, JSON.stringify(all, null, 2), 'utf8');
  return get(ex);
}

function remove(ex) {
  const all = load();
  delete all[ex];
  fs.writeFileSync(FILE, JSON.stringify(all, null, 2), 'utf8');
}

module.exports = { get, set, remove, load };
