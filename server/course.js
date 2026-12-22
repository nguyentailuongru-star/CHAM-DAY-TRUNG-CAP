// Lộ trình môn học: ghép học liệu (bài giảng, phiếu thực hành, tệp mẫu…) với các bài chấm tự động theo từng chương.
//
// Đọc LESSON_DIR/khoa-hoc.json (bộ học liệu tự sinh, vd. cong-cu/gen_cham_office.py của bộ giáo án trung cấp):
//   { "ma", "ten", "don_vi", "tong_gio", "quy_trinh": ["Bước 1…"],
//     "chuong": [ { "so": 1, "ten": "...", "gio": {"lt":1,"th":3,"btl":2,"kt":0},
//       "buoc": [ { "loai": "bai_giang|thuc_hanh|btl|on_tap|kiem_tra|thi", "ma", "ten", "file", "tep": [..],
//                   "cham": ["W1", "TN1"], "gv": { "giao_an": "...", "dap_an": [..], "de": [..], "ghi_chu": "..." } } ] } ] }
// Phần "gv" chỉ giáo viên thấy. Sinh viên chỉ xem được học liệu của các chương giáo viên đã mở.
const fs = require('fs');
const path = require('path');
const cfg = require('./config');
const access = require('./access');
const { db } = require('./db');

const DIR = path.resolve(process.env.LESSON_DIR || path.join(cfg.ROOT, 'Bai_giang_word_excel'));
const FILE = path.join(DIR, 'khoa-hoc.json');
// đường dẫn chỉ giáo viên được mở (đáp án, giáo án, đề kiểm tra, công cụ)
const TEACHER_ONLY = /(^|\/)(dap-an-GV|07_kiem-tra-thi|cong-cu)(\/|$)|(^|\/)Giao_an_[^/]*$|\.(php|py|md)$/i;

let cache = { mtime: 0, data: null };
function manifest() {
  try {
    const m = fs.statSync(FILE).mtimeMs;
    if (m !== cache.mtime) cache = { mtime: m, data: JSON.parse(fs.readFileSync(FILE, 'utf8').replace(/^\uFEFF/, '')) };
    return cache.data;
  } catch { return null; }
}
const has = () => !!manifest();

function openChapters() {
  const v = access.getKey('chapters_open');
  return Array.isArray(v) ? v.map(Number).filter(Number.isFinite) : [];
}
function setOpen(list) {
  const all = new Set(((manifest() || {}).chuong || []).map((c) => Number(c.so)));
  const v = [...new Set((Array.isArray(list) ? list : []).map(Number))].filter((n) => all.has(n)).sort((a, b) => a - b);
  access.setKey('chapters_open', v);
  return v;
}

// Sinh viên được mở file học liệu này không? (rel: đường dẫn trong LESSON_DIR, dạng a/b/c.html)
function studentMayOpen(rel) {
  const r = String(rel || '').replace(/^\/+/, '');
  if (TEACHER_ONLY.test(r)) return false;
  const m = manifest();
  if (!m) return null;                              // không có lộ trình -> theo tùy chọn "Cho sinh viên xem bài học"
  const open = new Set(openChapters());
  const mm = r.match(/^chuong-(\d+)\//i);
  if (mm) return open.has(Number(mm[1]));
  // file khác (dùng chung): chỉ khi nằm trong 1 bước của chương đang mở
  return (m.chuong || []).some((c) => open.has(Number(c.so)) && (c.buoc || []).some((b) =>
    b.file === r || (b.tep || []).includes(r)));
}

// Thống kê lớp cho 1 bài chấm: số SV đã có điểm, điểm TB (thang 10)
const qStat = db.prepare(`SELECT COUNT(DISTINCT student_id) n, COUNT(*) subs FROM submissions WHERE exercise=? AND status='done'`);
const qBest = db.prepare(`SELECT MAX(score * 10.0 / COALESCE(NULLIF(max_score,0),10)) v FROM submissions
  WHERE exercise=? AND status='done' GROUP BY student_id`);
function exStat(ex) {
  const s = qStat.get(ex);
  const best = qBest.all(ex).map((r) => r.v).filter((v) => v != null);
  return { students: s.n, submissions: s.subs, avg10: best.length ? Math.round(best.reduce((a, b) => a + b, 0) / best.length * 100) / 100 : null };
}

function exBasic(ex) {
  const s = cfg.setOf(ex);
  if (!s) return { id: ex, missing: true };
  return { id: ex, type: s.type, kind: s.kind, set: s.key, set_label: s.label, exists: cfg.exists(ex) };
}

function teacherView() {
  const m = manifest();
  if (!m) return { has: false, dir: DIR };
  const open = new Set(openChapters());
  const acc = access.load();
  const meta = require('./meta');
  const allMeta = meta.load();
  return {
    has: true, dir: DIR, ...m, open: [...open],
    chuong: (m.chuong || []).map((c) => ({
      ...c, open: open.has(Number(c.so)),
      buoc: (c.buoc || []).map((b) => ({
        ...b, cham: (b.cham || []).map((ex) => ({ ...exBasic(ex), title: meta.get(ex, allMeta).title, visible: meta.get(ex, allMeta).visible,
          set_open: !!acc[(cfg.setOf(ex) || {}).key], ...exStat(ex) })),
      })),
    })),
  };
}

// helpers: { visible(ex) -> bool, title(ex) -> str, best: { ex: {score,max} } }
function studentView(helpers) {
  const m = manifest();
  if (!m) return { has: false };
  const open = new Set(openChapters());
  const strip = ({ gv, ...b }) => b;   // eslint-disable-line no-unused-vars
  return {
    has: true, ma: m.ma, ten: m.ten, don_vi: m.don_vi, tong_gio: m.tong_gio,
    chuong: (m.chuong || []).map((c) => {
      const isOpen = open.has(Number(c.so));
      return {
        so: c.so, nhan: c.nhan, ten: c.ten, gio: c.gio, open: isOpen,
        buoc: isOpen ? (c.buoc || []).map((b) => ({
          ...strip(b),
          cham: (b.cham || []).map((ex) => {
            const x = exBasic(ex);
            return { id: ex, type: x.type, kind: x.kind, available: helpers.visible(ex), title: helpers.title(ex),
              best: helpers.best[ex] || null };
          }),
        })) : [],
      };
    }),
  };
}

module.exports = { DIR, manifest, has, openChapters, setOpen, studentMayOpen, teacherView, studentView, TEACHER_ONLY };
