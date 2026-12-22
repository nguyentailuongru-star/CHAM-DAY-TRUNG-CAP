const fs = require('fs');
const path = require('path');

const ROOT = path.resolve(__dirname, '..');
const DATA_DIR = process.env.CHAM_DATA_DIR || path.join(ROOT, 'data');   // đổi được để chạy bản thử
const EXCEL_DIR = process.env.GRADER_EXCEL_DIR || path.join(DATA_DIR, 'MS_excel', 'Thuc_hanh_excel');
const WORD_DIR = process.env.GRADER_WORD_DIR || path.join(DATA_DIR, 'MS_word');
const PPT_DIR = process.env.GRADER_PPT_DIR || path.join(DATA_DIR, 'MS_power_point', 'Thuc_hanh_PPTX');
const ANSWER_KEY_DIR = path.join(WORD_DIR, 'Thuc_hanh_Word');

// Các bộ bài: mỗi loại (Word/Excel/PowerPoint) có 3 bộ – thực hành (th), kiểm tra (kt), thi KTHP (thi).
// Mã bài xác định bộ bài và thư mục chứa file đáp án (giữ đồng bộ với grader/config.py).
// Quét lại thư mục mỗi lần gọi -> giáo viên thêm file là có bài mới.
const KIND_NAME = { th: 'Thực hành', kt: 'Kiểm tra', thi: 'Thi KTHP' };
const TYPE_NAME = { word: 'Word', excel: 'Excel', ppt: 'PowerPoint', quiz: 'Trắc nghiệm', cad: 'AutoCAD', python: 'Python' };
// Trắc nghiệm: mỗi đề là 1 file JSON (câu hỏi + đáp án), chấm ngay trên Node – không qua dịch vụ chấm Python
const QUIZ_DIR = process.env.CHAM_QUIZ_DIR || path.join(DATA_DIR, 'TRAC_NGHIEM');
// Bài chấm bằng KỊCH BẢN RIÊNG (server/plugin.js): mỗi bài là file <MÃ>.cham.json trong thư mục bộ bài,
// chỉ tới 1 script Python trong PLUGIN_DIR. Dùng cho AutoCAD (.dxf/.dwg), Python (.py) và cả bài Word/Excel
// muốn chấm theo bộ chấm riêng của môn (đặt <MÃ>.cham.json cạnh <MÃ>.docx / .xlsx hoặc thay cho chúng).
const PLUGIN_DIR = process.env.CHAM_PLUGIN_DIR || path.join(DATA_DIR, 'cham_rieng');
const CAD_DIR = process.env.CHAM_CAD_DIR || path.join(DATA_DIR, 'AUTOCAD');
const PY_DIR = process.env.CHAM_PY_DIR || path.join(DATA_DIR, 'PYTHON');
const PLUGIN_EXT = '.cham.json';
const SET_DEFS = [
  ['word', 'th', ANSWER_KEY_DIR, 'W', 0, /^W\d{1,3}$/],
  ['word', 'kt', path.join(WORD_DIR, 'Kiem_tra_Word'), 'KTW', 2, /^KTW\d{2,3}$/],
  ['word', 'thi', path.join(WORD_DIR, 'THI_KTHP_WORD'), 'KTHPW', 2, /^KTHPW\d{2,3}$/],
  ['excel', 'th', EXCEL_DIR, 'E', 2, /^E\d{2,3}$/],
  ['excel', 'kt', path.join(DATA_DIR, 'MS_excel', 'Kiem_tra_excel'), 'KTE', 2, /^KTE\d{2,3}$/],
  ['excel', 'thi', path.join(DATA_DIR, 'MS_excel', 'THI_KTHP_EXCEL'), 'KTHP', 2, /^KTHP\d{2,3}$/],
  ['ppt', 'th', PPT_DIR, 'PP', 0, /^PP\d{1,3}$/],
  ['ppt', 'kt', path.join(DATA_DIR, 'MS_power_point', 'Kiem_tra_PPTX'), 'KTP', 2, /^KTP\d{2,3}$/],
  ['ppt', 'thi', path.join(DATA_DIR, 'MS_power_point', 'THI_KTHP_PPTX'), 'KTHPP', 2, /^KTHPP\d{2,3}$/],
  ['quiz', 'th', path.join(QUIZ_DIR, 'On_tap'), 'TN', 0, /^TN\d{1,3}$/],
  ['quiz', 'kt', path.join(QUIZ_DIR, 'Kiem_tra'), 'KTTN', 2, /^KTTN\d{2,3}$/],
  ['quiz', 'thi', path.join(QUIZ_DIR, 'Thi'), 'THITN', 2, /^THITN\d{2,3}$/],
  ['cad', 'th', path.join(CAD_DIR, 'Thuc_hanh'), 'CAD', 0, /^CAD\d{1,3}$/],
  ['cad', 'kt', path.join(CAD_DIR, 'Kiem_tra'), 'KTCAD', 2, /^KTCAD\d{2,3}$/],
  ['cad', 'thi', path.join(CAD_DIR, 'Thi'), 'THICAD', 2, /^THICAD\d{2,3}$/],
  ['python', 'th', path.join(PY_DIR, 'Thuc_hanh'), 'PY', 0, /^PY\d{1,3}$/],
  ['python', 'kt', path.join(PY_DIR, 'Kiem_tra'), 'KTPY', 2, /^KTPY\d{2,3}$/],
  ['python', 'thi', path.join(PY_DIR, 'Thi'), 'THIPY', 2, /^THIPY\d{2,3}$/],
];
const EXT = { word: '.docx', excel: '.xlsx', ppt: '.pptx', quiz: '.json', cad: PLUGIN_EXT, python: PLUGIN_EXT };
// đuôi file bài nộp mặc định (file .cham.json có thể ghi đè bằng "accept")
const ACCEPT = { word: ['.docx'], excel: ['.xlsx'], ppt: ['.pptx'], quiz: [], cad: ['.dxf', '.dwg'], python: ['.py'] };
const LABEL = { 'quiz-th': 'Ôn tập trắc nghiệm', 'quiz-kt': 'Kiểm tra trắc nghiệm', 'quiz-thi': 'Thi trắc nghiệm' };
const SETS = SET_DEFS.map(([type, kind, dir, prefix, pad, re]) => ({
  key: `${type}-${kind}`, type, kind, dir, prefix, pad, re, ext: EXT[type],
  label: LABEL[`${type}-${kind}`] || `${KIND_NAME[kind]} ${TYPE_NAME[type]}`,
}));
const SET_BY_KEY = Object.fromEntries(SETS.map((s) => [s.key, s]));
const setOf = (ex) => SETS.find((s) => s.re.test(String(ex || ''))) || null;
const setByKey = (k) => SET_BY_KEY[k] || null;
const srcPath = (ex) => { const s = setOf(ex); return s ? path.join(s.dir, `${ex}${s.ext}`) : null; };
const pluginPath = (ex) => { const s = setOf(ex); return s ? path.join(s.dir, `${ex}${PLUGIN_EXT}`) : null; };
const hasPlugin = (ex) => { const p = pluginPath(ex); return !!p && fs.existsSync(p); };
// bài "có mặt": có file gốc của loại bài, hoặc có file kịch bản chấm
const exists = (ex) => !!setOf(ex) && (fs.existsSync(srcPath(ex)) || hasPlugin(ex));
const idFor = (s, n) => `${s.prefix}${String(n).padStart(s.pad, '0')}`;

const byNum = (a, b) => Number(a.replace(/^\D+/, '')) - Number(b.replace(/^\D+/, ''));
function scanSet(s) {
  try {
    const ids = new Set();
    for (const f of fs.readdirSync(s.dir)) {
      const lf = f.toLowerCase();
      const id = (lf.endsWith(PLUGIN_EXT) ? f.slice(0, -PLUGIN_EXT.length)
        : path.extname(lf) === s.ext ? path.parse(f).name : '').toUpperCase();
      if (id && s.re.test(id)) ids.add(id);
    }
    return [...ids].sort(byNum);
  } catch { return []; }
}
const setExercises = (key) => { const s = setByKey(key); return s ? scanSet(s) : []; };
const typeExercises = (type) => SETS.filter((s) => s.type === type).flatMap(scanSet);
const wordExercises = () => typeExercises('word');
const excelExercises = () => typeExercises('excel');
const pptExercises = () => typeExercises('ppt');
const allExercises = () => SETS.flatMap(scanSet);
const typeOf = (ex) => { const s = setOf(ex); return s ? s.type : 'word'; };
const isWord = (ex) => !!setOf(ex) && typeOf(ex) === 'word';
const isExcel = (ex) => !!setOf(ex) && typeOf(ex) === 'excel';
const isPpt = (ex) => !!setOf(ex) && typeOf(ex) === 'ppt';
const isQuiz = (ex) => !!setOf(ex) && typeOf(ex) === 'quiz';
const quizExercises = () => typeExercises('quiz');
// loại bài có trên máy này: Word/Excel/PowerPoint/Trắc nghiệm luôn có; AutoCAD/Python khi có thư mục bộ bài
const enabledTypes = () => Object.keys(TYPE_NAME).filter((t) => !['cad', 'python'].includes(t)
  || SETS.some((s) => s.type === t && fs.existsSync(s.dir)));
const WORD_EXERCISES = wordExercises();

module.exports = {
  SETS,
  TYPE_NAME,
  setOf,
  setByKey,
  setExercises,
  srcPath,
  idFor,
  EXCEL_DIR,
  WORD_EXERCISES,
  wordExercises,
  excelExercises,
  pptExercises,
  PPT_DIR,
  isPpt,
  isQuiz,
  quizExercises,
  QUIZ_DIR,
  EXT,
  ACCEPT,
  PLUGIN_DIR,
  PLUGIN_EXT,
  pluginPath,
  hasPlugin,
  exists,
  enabledTypes,
  typeOf,
  allExercises,
  typeExercises,
  isExcel,
  isWord,
  ROOT,
  DATA_DIR,
  PORT: parseInt(process.env.PORT || '8080', 10),
  HOST: process.env.HOST || '0.0.0.0',
  DB_FILE: path.join(DATA_DIR, 'app.db'),
  SUBMISSION_DIR: path.join(DATA_DIR, 'submissions'),   // lưu lại bài nộp gốc
  WORD_DIR,
  ANSWER_KEY_DIR,                                       // đáp án Word Wx.docx
  CRITERIA_DIR: process.env.CHAM_CRITERIA_DIR || path.join(ROOT, 'criteria'),
  QUESTION_DIR: path.join(WORD_DIR, 'question'),      // ảnh đề Word Wx.jpg (có ghi chú)
  MAX_UPLOAD_MB: 10,

  // Dịch vụ chấm Python
  PYTHON: process.env.PYTHON || 'python',
  GRADER_SCRIPT: path.join(ROOT, 'grader', 'worker_server.py'),
  GRADER_PORT: parseInt(process.env.GRADER_PORT || '5050', 10),
  GRADER_WORKERS: parseInt(process.env.GRADER_WORKERS || '2', 10),
  GRADER_EXTERNAL: process.env.GRADER_EXTERNAL === '1', // =1 nếu tự chạy worker_server.py riêng
  GRADE_HTTP_TIMEOUT_MS: 180000,

  // Chiếu màn hình: grader/screen_share.py chỉ nghe 127.0.0.1 cổng này, Node chuyển tiếp cho sinh viên
  STREAM_PORT: parseInt(process.env.STREAM_PORT || '8890', 10),

  // Trang giáo viên (giai đoạn 4)
  TEACHER_PASSWORD: process.env.TEACHER_PASSWORD || 'giaovien',
};
