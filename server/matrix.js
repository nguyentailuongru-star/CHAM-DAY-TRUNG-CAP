// Bảng điểm dạng ma trận (sinh viên × bài) cho từng bộ bài: word-th | word-kt | word-thi | excel-… | ppt-…
//   GET /api/teacher/matrix?set=word-kt&class=CNTT1    -> dữ liệu ma trận + thống kê
//   GET /api/teacher/matrix.xlsx?set=word-kt&class=... -> xuất Excel đúng bảng đang xem
//   GET /api/teacher/attempts?exercise=W2&student_id=5 -> các lần nộp của 1 SV cho 1 bài (hoặc mọi bài của bộ: set=)
// (tham số cũ type=word|excel|ppt vẫn dùng được = bộ thực hành)
const express = require('express');
const ExcelJS = require('exceljs');
const cfg = require('./config');
const { db } = require('./db');
const meta = require('./meta');

require('./assign');   // bảng assignments
const router = express.Router();
const setOfQuery = (qs) => cfg.setByKey(String(qs.set || '')) || cfg.setByKey(`${qs.type}-th`) || cfg.setByKey('word-th');

function buildMatrix(set, cls) {
  const exs = cfg.setExercises(set.key);
  // bộ kiểm tra / thi: đề đã phát cho từng SV
  const assigned = set.kind === 'th' ? new Map() : new Map(db.prepare('SELECT student_id, exercise FROM assignments WHERE set_key = ?')
    .all(set.key).map((r) => [r.student_id, r.exercise]));
  const students = db.prepare(`SELECT id, username, full_name, class_name, active FROM students
    ${cls ? 'WHERE class_name = ?' : ''} ORDER BY class_name, username`).all(...(cls ? [cls] : []));
  const byId = new Map(students.map((s) => [s.id, s]));
  const byCode = new Map(students.map((s) => [s.username.toLowerCase(), s]));
  const cells = new Map(students.map((s) => [s.id, {}]));
  // thang điểm mặc định: 10; bài chấm theo kịch bản biết sẵn thang (vd CAD 8 điểm máy) dù chưa ai nộp
  const plugin = require('./plugin');
  const maxOf = Object.fromEntries(exs.map((e) => [e, (plugin.has(e) && plugin.info(e).max_score) || 10]));
  let submissions = 0;
  let grading = 0;
  let errors = 0;
  if (exs.length && students.length) {
    const rows = db.prepare(`SELECT student_id, student_code, exercise, status, score, max_score, created_at
      FROM submissions WHERE exercise IN (${exs.map(() => '?').join(',')}) ORDER BY id`).all(...exs);
    for (const r of rows) {
      // bài nộp gắn tài khoản; bài nộp cũ (chưa có tài khoản) ghép theo mã SV
      const s = r.student_id != null ? byId.get(r.student_id) : byCode.get(String(r.student_code || '').toLowerCase());
      if (!s) continue;
      const c = cells.get(s.id)[r.exercise] ||= { best: null, max: 10, n: 0, errors: 0, grading: 0, last: null };
      c.n++;
      c.last = r.created_at;
      submissions++;
      if (r.status === 'done') {
        if (c.best === null || r.score > c.best) { c.best = r.score; c.max = r.max_score || 10; }
        maxOf[r.exercise] = r.max_score || maxOf[r.exercise];
      } else if (r.status === 'error') { c.errors++; errors++; } else { c.grading++; grading++; }
    }
  }
  const maxTotal = exs.reduce((a, e) => a + maxOf[e], 0);
  const out = students.map((s) => {
    const c = cells.get(s.id);
    const total = Object.values(c).reduce((a, x) => a + (x.best || 0), 0);
    return { id: s.id, username: s.username, full_name: s.full_name, class_name: s.class_name, active: !!s.active,
      assigned: assigned.get(s.id) || null,
      cells: c, total: Math.round(total * 100) / 100, done: Object.values(c).filter((x) => x.n).length,
      has_error: Object.values(c).some((x) => x.errors && x.best === null), grading: Object.values(c).some((x) => x.grading) };
  });
  const done = out.filter((s) => s.done);
  return {
    type: set.type, set: set.key, type_name: cfg.TYPE_NAME[set.type], set_label: set.label, class: cls || '',
    exercises: exs.map((e) => ({ id: e, title: meta.get(e).title, max: maxOf[e] })),
    students: out, max_total: maxTotal,
    stats: {
      students: out.length, students_done: done.length, submissions, errors, grading,
      avg_total: done.length ? Math.round((done.reduce((a, s) => a + s.total, 0) / done.length) * 100) / 100 : 0,
    },
  };
}

// Quy đổi điểm: thang 10 (làm tròn 1 chữ số) -> điểm chữ (giữ đồng bộ với public/grade.js)
function gradeOf(score, max) {
  const v10 = Math.round(Math.max(0, Math.min(10, (Number(score) || 0) * 10 / (Number(max) > 0 ? Number(max) : 10))) * 10) / 10;
  const letter = v10 >= 8.5 ? 'A' : v10 >= 7 ? 'B' : v10 >= 5.5 ? 'C' : v10 >= 4 ? 'D' : 'F';
  return { v10, letter };
}
const LETTERS = ['A', 'B', 'C', 'D', 'F'];

// Bộ kiểm tra / thi KTHP: mỗi SV chỉ làm đề được phát -> 1 dòng / SV (không chia cột theo từng đề)
function buildExam(set, cls) {
  const m = buildMatrix(set, cls);
  const rows = m.students.map((s) => {
    const done = Object.entries(s.cells).filter(([, c]) => c.n);
    // ưu tiên đề đang được phát; nếu đề đã đổi / thu hồi mà SV từng nộp đề khác thì lấy đề có điểm cao nhất
    let ex = s.assigned;
    let c = ex ? s.cells[ex] : null;
    let other = false;
    if ((!c || !c.n) && done.length) {
      [ex, c] = done.sort((a, b) => (b[1].best ?? -1) - (a[1].best ?? -1))[0];
      other = true;
    }
    const g = c && c.best !== null ? gradeOf(c.best, c.max) : null;
    const status = !s.assigned && !c ? 'unassigned' : !c || !c.n ? 'none' : c.best !== null ? 'done' : c.grading ? 'grading' : 'error';
    return { id: s.id, username: s.username, full_name: s.full_name, class_name: s.class_name, active: s.active,
      assigned: s.assigned, exercise: ex || null, other_exercise: other,
      best: c ? c.best : null, max: c ? c.max : null, v10: g ? g.v10 : null, letter: g ? g.letter : null,
      n: c ? c.n : 0, last: c ? c.last : null, status,
      has_error: !!c && c.errors > 0 && c.best === null, grading: !!c && c.grading > 0 };
  });
  const graded = rows.filter((r) => r.v10 !== null);
  return {
    mode: 'exam', type: m.type, set: m.set, type_name: m.type_name, set_label: m.set_label, class: m.class,
    exercises_count: m.exercises.length, students: rows,
    stats: {
      students: rows.length, assigned: rows.filter((r) => r.assigned).length,
      submitted: rows.filter((r) => r.n).length, graded: graded.length,
      avg10: graded.length ? Math.round(graded.reduce((a, r) => a + r.v10, 0) / graded.length * 100) / 100 : null,
      letters: Object.fromEntries(LETTERS.map((l) => [l, graded.filter((r) => r.letter === l).length])),
      errors: rows.filter((r) => r.has_error).length, grading: rows.filter((r) => r.grading).length,
    },
  };
}

const build = (set, cls) => (set.kind === 'th' ? buildMatrix(set, cls) : buildExam(set, cls));

router.get('/matrix', (req, res) => {
  res.json(build(setOfQuery(req.query), String(req.query.class || '')));
});

const STATUS_NOTE = { unassigned: 'Chưa phát đề', none: 'Chưa nộp', grading: 'Đang chấm', error: 'Bài lỗi', done: '' };

function headerStyle(ws) {
  const h = ws.getRow(1);
  h.font = { bold: true, color: { argb: 'FFFFFFFF' } };
  h.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A8A' } };
  h.alignment = { horizontal: 'center' };
  ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: ws.columns.length } };
}

async function sendXlsx(res, wb, name) {
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename="${name}"`);
  await wb.xlsx.write(res);
  res.end();
}

router.get('/matrix.xlsx', async (req, res) => {
  const set = setOfQuery(req.query);
  const fname = (cls) => `diem-${set.key}${cls ? '-' + cls.replace(/[^\w-]/g, '') : ''}.xlsx`;
  if (set.kind !== 'th') {   // kiểm tra / thi: 1 dòng / SV
    const m = buildExam(set, String(req.query.class || ''));
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet(`Điểm ${m.set_label}`.slice(0, 31), { views: [{ state: 'frozen', ySplit: 1, xSplit: 3 }] });
    ws.columns = [
      { header: 'STT', key: 'stt', width: 6 }, { header: 'Mã SV', key: 'code', width: 14 },
      { header: 'Họ và tên', key: 'name', width: 26 }, { header: 'Lớp', key: 'cls', width: 12 },
      { header: 'Đề', key: 'ex', width: 10 }, { header: 'Điểm (thang 10)', key: 'v10', width: 15 },
      { header: 'Điểm chữ', key: 'letter', width: 10 }, { header: 'Số lần nộp', key: 'n', width: 11 },
      { header: 'Nộp lần cuối', key: 'last', width: 19 }, { header: 'Ghi chú', key: 'note', width: 30 },
    ];
    m.students.forEach((s, i) => ws.addRow({
      stt: i + 1, code: s.username, name: s.full_name, cls: s.class_name, ex: s.exercise || '', v10: s.v10, letter: s.letter || '',
      n: s.n || null, last: s.last || '',
      note: [STATUS_NOTE[s.status], s.other_exercise ? `Đề đang phát: ${s.assigned || 'chưa có'}` : ''].filter(Boolean).join(' · '),
    }));
    headerStyle(ws);
    ws.getColumn('v10').numFmt = '0.0';
    ['ex', 'v10', 'letter', 'n'].forEach((k) => { ws.getColumn(k).alignment = { horizontal: 'center' }; });
    const ARGB = { A: 'FF2E9E4F', B: 'FF8BC34A', C: 'FFFFC107', D: 'FFFF8C00', F: 'FFD32F2F' };
    m.students.forEach((s, i) => {
      if (!s.letter) return;
      for (const k of ['v10', 'letter']) {
        const cell = ws.getRow(i + 2).getCell(k);
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ARGB[s.letter] } };
        cell.font = { bold: true, color: { argb: s.letter === 'C' ? 'FF3B2F00' : 'FFFFFFFF' } };
      }
    });
    return sendXlsx(res, wb, fname(m.class));
  }
  const m = buildMatrix(set, String(req.query.class || ''));
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet(`Điểm ${m.set_label}`.slice(0, 31), { views: [{ state: 'frozen', ySplit: 1, xSplit: 4 }] });
  ws.columns = [
    { header: 'STT', key: 'stt', width: 6 }, { header: 'Mã SV', key: 'code', width: 14 },
    { header: 'Họ và tên', key: 'name', width: 26 }, { header: 'Lớp', key: 'cls', width: 12 },
    ...m.exercises.map((e) => ({ header: e.id, key: e.id, width: 7 })),
    { header: 'Số bài đã làm', key: 'done', width: 12 }, { header: `Tổng /${m.max_total}`, key: 'total', width: 11 },
  ];
  m.students.forEach((s, i) => {
    const row = { stt: i + 1, code: s.username, name: s.full_name, cls: s.class_name, done: s.done, total: s.total };
    for (const e of m.exercises) { const c = s.cells[e.id]; if (c && c.best !== null) row[e.id] = c.best; }
    ws.addRow(row);
  });
  headerStyle(ws);
  [...m.exercises.map((e) => e.id), 'total'].forEach((k) => { ws.getColumn(k).numFmt = '0.00'; });
  return sendXlsx(res, wb, fname(m.class));
});

// Các lần nộp của 1 sinh viên: cho 1 bài (exercise) hoặc mọi bài của 1 loại (type)
router.get('/attempts', (req, res) => {
  const sid = Number(req.query.student_id);
  const s = db.prepare('SELECT * FROM students WHERE id = ?').get(sid);
  if (!s) return res.status(404).json({ error: 'Không có sinh viên' });
  const ex = String(req.query.exercise || '').toUpperCase();
  const exs = ex ? [ex] : cfg.setExercises(setOfQuery(req.query).key);
  if (!exs.length) return res.json({ student: s, attempts: [] });
  const rows = db.prepare(`SELECT id, exercise, status, score, max_score, error, original_name, created_at, finished_at
    FROM submissions WHERE exercise IN (${exs.map(() => '?').join(',')})
      AND (student_id = ? OR (student_id IS NULL AND student_code = ? COLLATE NOCASE))
    ORDER BY id DESC`).all(...exs, s.id, s.username);
  res.json({ student: { id: s.id, username: s.username, full_name: s.full_name, class_name: s.class_name }, attempts: rows });
});

module.exports = router;
