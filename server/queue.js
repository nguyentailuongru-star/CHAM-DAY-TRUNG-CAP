// Hàng đợi chấm: FIFO trong bộ nhớ, trạng thái lưu SQLite (khởi động lại vẫn chấm tiếp).
const cfg = require('./config');
const { q } = require('./db');
const grader = require('./grader');
const plugin = require('./plugin');

const pending = [];      // id bài nộp đang chờ
let running = 0;
let backoffUntil = 0;

// Bài trắc nghiệm: chấm ngay trên Node (không chiếm lượt của dịch vụ chấm Office)
function runQuiz(id) {
  const sub = q.byId.get(id);
  if (!sub) return;
  try {
    const r = require('./quiz').gradeFile(sub.stored_path);
    q.done.run({ id, score: r.score, max_score: r.max_score, result_json: JSON.stringify(r) });
  } catch (e) {
    q.fail.run({ id, error: `Không chấm được bài trắc nghiệm: ${e.message}` });
  }
}

function enqueue(id) {
  const sub = q.byId.get(id);
  if (sub && cfg.isQuiz(sub.exercise)) return runQuiz(id);
  if (!pending.includes(id)) pending.push(id);
  pump();
}

function remove(id) {
  const i = pending.indexOf(id);
  if (i >= 0) pending.splice(i, 1);
}

function position(id) {
  const i = pending.indexOf(id);
  return i < 0 ? 0 : i + 1;
}

function stats() {
  return { waiting: pending.length, grading: running, workers: cfg.GRADER_WORKERS };
}

function pump() {
  if (Date.now() < backoffUntil) return;
  while (running < cfg.GRADER_WORKERS && pending.length) {
    const id = pending.shift();
    running++;
    runOne(id).finally(() => { running--; pump(); });
  }
}

async function runOne(id) {
  const sub = q.byId.get(id);
  if (!sub) return; // đã bị xóa
  q.start.run(id);
  try {
    // bài có file kịch bản chấm riêng (<MÃ>.cham.json): chạy script Python của môn, không qua dịch vụ chấm Office
    const res = plugin.has(sub.exercise) ? await plugin.grade(sub) : await grader.grade(sub.exercise, sub.stored_path);
    if (res.ok) {
      const r = res.result;
      q.done.run({ id, score: r.score, max_score: r.max_score, result_json: JSON.stringify(r) });
    } else {
      q.fail.run({ id, error: res.error || 'Lỗi không xác định' });
    }
  } catch (e) {
    if (e instanceof grader.GraderUnavailable) {
      // Dịch vụ chấm chưa sẵn sàng: đưa lại lên đầu hàng, thử lại sau 3 giây
      q.requeue.run(id);
      pending.unshift(id);
      backoffUntil = Date.now() + 3000;
      setTimeout(pump, 3100);
    } else {
      q.fail.run({ id, error: `Lỗi hệ thống: ${e.message}` });
    }
  }
}

function restore() {
  for (const { id } of q.pending.all()) {
    q.requeue.run(id);
    pending.push(id);
  }
  if (pending.length) console.log(`Khôi phục ${pending.length} bài đang chờ chấm`);
  pump();
}

module.exports = { enqueue, remove, position, stats, restore };
