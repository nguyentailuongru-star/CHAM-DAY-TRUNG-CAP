const fs = require('fs');
const Database = require('better-sqlite3');
const cfg = require('./config');

fs.mkdirSync(cfg.DATA_DIR, { recursive: true });
const db = new Database(cfg.DB_FILE);
db.pragma('journal_mode = WAL');
db.pragma('busy_timeout = 5000');

db.exec(`
CREATE TABLE IF NOT EXISTS submissions (
  id            INTEGER PRIMARY KEY AUTOINCREMENT,
  token         TEXT NOT NULL UNIQUE,
  exercise      TEXT NOT NULL,
  student_name  TEXT NOT NULL,
  student_code  TEXT NOT NULL,
  class_name    TEXT NOT NULL DEFAULT '',
  original_name TEXT,
  stored_path   TEXT NOT NULL,
  status        TEXT NOT NULL DEFAULT 'queued',   -- queued | grading | done | error
  score         REAL,
  max_score     REAL,
  result_json   TEXT,
  error         TEXT,
  client_ip     TEXT,
  created_at    TEXT NOT NULL DEFAULT (datetime('now','localtime')),
  started_at    TEXT,
  finished_at   TEXT
);
CREATE INDEX IF NOT EXISTS idx_sub_ex    ON submissions(exercise);
CREATE INDEX IF NOT EXISTS idx_sub_class ON submissions(class_name);
CREATE INDEX IF NOT EXISTS idx_sub_code  ON submissions(student_code);
CREATE INDEX IF NOT EXISTS idx_sub_stat  ON submissions(status);

-- Tài khoản sinh viên (giáo viên quản lý)
CREATE TABLE IF NOT EXISTS students (
  id            INTEGER PRIMARY KEY AUTOINCREMENT,
  username      TEXT NOT NULL UNIQUE COLLATE NOCASE,   -- thường là mã sinh viên
  full_name     TEXT NOT NULL,
  class_name    TEXT NOT NULL DEFAULT '',
  password_hash TEXT NOT NULL,
  active        INTEGER NOT NULL DEFAULT 1,
  created_at    TEXT NOT NULL DEFAULT (datetime('now','localtime')),
  last_login    TEXT
);
CREATE INDEX IF NOT EXISTS idx_stu_class ON students(class_name);

-- Phiên đăng nhập (lưu DB để khởi động lại máy chủ không bị đăng xuất)
CREATE TABLE IF NOT EXISTS sessions (
  token      TEXT PRIMARY KEY,
  kind       TEXT NOT NULL,          -- 'teacher' | 'student'
  user_id    INTEGER,
  expires_at INTEGER NOT NULL
);

-- Giơ tay / đặt câu hỏi khi xem chiếu màn hình
CREATE TABLE IF NOT EXISTS stream_interactions (
  id         INTEGER PRIMARY KEY AUTOINCREMENT,
  student_id INTEGER NOT NULL,
  kind       TEXT NOT NULL,                  -- 'hand' | 'question'
  content    TEXT,
  status     TEXT NOT NULL DEFAULT 'open',   -- open | done | cancelled
  client_ip  TEXT,
  created_at TEXT NOT NULL DEFAULT (datetime('now','localtime')),
  handled_at TEXT
);
CREATE INDEX IF NOT EXISTS idx_si_status  ON stream_interactions(status);
CREATE INDEX IF NOT EXISTS idx_si_student ON stream_interactions(student_id);
`);

// Nâng cấp CSDL cũ: thêm cột student_id cho bài nộp
if (!db.prepare('PRAGMA table_info(submissions)').all().some((c) => c.name === 'student_id')) {
  db.exec('ALTER TABLE submissions ADD COLUMN student_id INTEGER');
  db.exec('CREATE INDEX IF NOT EXISTS idx_sub_student ON submissions(student_id)');
}

const q = {
  insert: db.prepare(`INSERT INTO submissions
    (token, exercise, student_id, student_name, student_code, class_name, original_name, stored_path, client_ip)
    VALUES (@token, @exercise, @student_id, @student_name, @student_code, @class_name, @original_name, @stored_path, @client_ip)`),
  byToken: db.prepare('SELECT * FROM submissions WHERE token = ?'),
  byId: db.prepare('SELECT * FROM submissions WHERE id = ?'),
  start: db.prepare(`UPDATE submissions SET status='grading', started_at=datetime('now','localtime') WHERE id=?`),
  requeue: db.prepare(`UPDATE submissions SET status='queued', started_at=NULL WHERE id=?`),
  done: db.prepare(`UPDATE submissions SET status='done', score=@score, max_score=@max_score,
    result_json=@result_json, error=NULL, finished_at=datetime('now','localtime') WHERE id=@id`),
  fail: db.prepare(`UPDATE submissions SET status='error', error=@error,
    finished_at=datetime('now','localtime') WHERE id=@id`),
  pending: db.prepare(`SELECT id FROM submissions WHERE status IN ('queued','grading') ORDER BY id`),
};

module.exports = { db, q };
