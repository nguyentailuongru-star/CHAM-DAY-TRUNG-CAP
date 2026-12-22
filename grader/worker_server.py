"""
Dịch vụ chấm (HTTP, chỉ nghe 127.0.0.1). Node.js gọi vào đây.

  python grader/worker_server.py            # cổng mặc định 5050, số worker = GRADER_WORKERS (2)

API:
  GET  /health                      -> {"ok": true, "workers": [...]}
  POST /grade  {"exercise":"W2","path":"E:/.../data/submissions/abc.docx"}
                                     -> {"ok": true, "result": {...}} | {"ok": false, "error": "..."}
  POST /shutdown                    -> tắt Word và thoát

Mỗi worker là 1 tiến trình Python riêng giữ 1 instance Word (DispatchEx).
- Timeout trong worker: 30s/file (kill WINWORD.EXE của worker đó).
- Timeout cứng ở bộ giám sát: nếu worker không trả lời -> kill Word + tiến trình worker, khởi động lại.
- PID Word được ghi vào data/word_pids.json; lần khởi động sau sẽ dọn các Word mồ côi.
"""
from __future__ import annotations

import json
import multiprocessing as mp
import os
import queue
import re
import subprocess
import sys
import threading
import time
import traceback
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import config  # noqa: E402

PORT = int(os.environ.get("GRADER_PORT", "5050"))
HARD_TIMEOUT = config.FILE_TIMEOUT * 2 + 20   # đáp án (nếu chưa cache) + bài làm + dự phòng
RECYCLE_AFTER = 200                            # khởi động lại Word sau N bài để tránh rò bộ nhớ
PID_FILE = config.DATA_DIR / "word_pids.json"
EX_RE = re.compile(r"^(W\d{1,3}|E\d{2,3}|PP\d{1,3}|KTW\d{2,3}|KTHPW\d{2,3}|KTE\d{2,3}|KTHP\d{2,3}|KTP\d{2,3}|KTHPP\d{2,3})$")
_pid_lock = threading.Lock()
PPT_LOCK = threading.Lock()
STOPPING = threading.Event()      # đang tắt: không nhận việc mới, không khởi động lại worker


def log(*a):
    print(time.strftime("%H:%M:%S"), *a, flush=True)


# ---------------------------------------------------------------------------
#  Tiến trình worker (chạy trong process con)
# ---------------------------------------------------------------------------

def worker_main(conn, wid: int):
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    from word_extract import WordInstance, WordError, kill_pid
    from excel_grade import ExcelInstance, grade_excel
    from excel_info import excel_info
    from service import grade_file, key_extract
    from grading import grade, resolve_scope
    from make_criteria import draft
    from render import render_key
    from ppt_grade import PptInstance, grade_ppt
    from ppt_info import ppt_info

    # mỗi worker: 1 Word + 1 Excel riêng (Excel khởi động khi cần); PowerPoint là 1 tiến trình dùng chung cả máy
    inst = {"word": None, "excel": None, "ppt": None}
    jobs = {"word": 0, "excel": 0, "ppt": 0}
    factory = {"word": WordInstance, "excel": ExcelInstance, "ppt": PptInstance}
    name = {"word": "Word", "excel": "Excel", "ppt": "PowerPoint"}

    def report():
        conn.send(("pids", {k: (v.pid if v is not None else None) for k, v in inst.items()}))

    def ok(k):
        v = inst[k]
        return v is not None and v.app is not None and v.alive()

    def ensure(k):
        v = inst[k]
        if v is not None and v.app is not None and (jobs[k] < RECYCLE_AFTER or k == "ppt") and v.alive():
            return v
        if v is not None:
            if v.app is not None and jobs[k] >= RECYCLE_AFTER:
                v.quit()
            else:
                kill_pid(v.pid)
        inst[k] = factory[k]().start()
        jobs[k] = 0
        report()
        return inst[k]

    def app_for(job):
        kind = job.get("type", "grade")
        ex = job["exercise"]
        if kind.startswith("ppt") or (kind == "grade" and config.kind_of(ex) == "ppt"):
            return "ppt"
        if kind.startswith("excel") or (kind == "grade" and config.kind_of(ex) == "excel"):
            return "excel"
        return "word"

    def do_job(job, k):
        kind = job.get("type", "grade")
        ex = job["exercise"]
        if k == "ppt":
            if kind == "grade":
                return grade_ppt(job["path"], ex, inst["ppt"])
            if kind == "ppt_info":
                return ppt_info(ex, inst["ppt"])
            if kind == "ppt_self":
                return grade_ppt(None, ex, inst["ppt"], self_check=True)
            raise ValueError(f"Loại việc không hợp lệ: {kind}")
        if k == "excel":
            if kind == "grade":
                return grade_excel(job["path"], ex, inst["excel"])
            if kind == "excel_info":
                return excel_info(ex, inst["excel"])
            if kind == "excel_self":
                return grade_excel(config.src_path(ex), ex, inst["excel"], self_check=True)
            raise ValueError(f"Loại việc không hợp lệ: {kind}")
        word = inst["word"]
        if kind == "grade":
            return grade_file(ex, job["path"], word=word)
        if kind == "render":
            return render_key(ex, word)
        key = key_extract(ex, word)
        if kind == "draft":
            return draft(ex, key)
        if kind == "validate":
            # Kiểm tra tiêu chí: mọi phạm vi phải tìm thấy trong đáp án, và đáp án phải đạt điểm tối đa
            crit = job["criteria"]
            problems = []
            for c in crit.get("criteria", []):
                if not c.get("scope", {}).get("document"):
                    try:
                        if not resolve_scope(c.get("scope", {}), key):
                            problems.append(f"Tiêu chí '{c.get('id')}': phạm vi không có đoạn nào")
                    except ValueError as e:
                        problems.append(f"Tiêu chí '{c.get('id')}': {e}")
            res = None
            if not problems:
                res = grade(key, key, crit)
            return {"problems": problems, "self_check": res}
        raise ValueError(f"Loại việc không hợp lệ: {kind}")

    try:
        ensure("word")
        conn.send(("ready", inst["word"].pid))
    except Exception as e:
        conn.send(("fatal", f"Không khởi động được Word: {e}"))
        return

    while True:
        try:
            job = conn.recv()
        except (EOFError, OSError):
            break
        if job is None:
            break
        k = app_for(job)
        for attempt in (1, 2):
            try:
                ensure(k)
                jobs[k] += 1
                res = do_job(job, k)
                conn.send(("result", {"ok": True, "result": res}))
                break
            except Exception as e:
                crashed = not ok(k)
                if crashed:
                    try:
                        ensure(k)            # khởi động lại Word/Excel ngay
                    except Exception:
                        pass
                if isinstance(e, (WordError, FileNotFoundError)):
                    # lỗi đã có thông báo tiếng Việt (quá thời gian, file hỏng, mật khẩu, thiếu tiêu chí)
                    conn.send(("result", {"ok": False, "error": str(e)}))
                    break
                traceback.print_exc()
                if crashed and attempt == 1:
                    log(f"worker {wid}: {name[k]} bị dừng khi chấm, chấm lại lần 2")
                    continue
                msg = (f"{name[k]} bị lỗi khi đọc file này (file có thể bị hỏng). Hãy mở bằng {name[k]}, "
                       "lưu lại rồi nộp lại.") if crashed else f"Lỗi khi chấm: {e}"
                conn.send(("result", {"ok": False, "error": msg}))
                break
    for v in inst.values():
        if v is not None:
            v.quit()


# ---------------------------------------------------------------------------
#  Bộ giám sát
# ---------------------------------------------------------------------------

def _is_office(pid: int) -> bool:
    """Chỉ kill nếu PID đúng là WINWORD.EXE / EXCEL.EXE (tránh PID đã bị tái sử dụng)."""
    out = subprocess.run(["tasklist", "/FI", f"PID eq {pid}", "/FO", "CSV", "/NH"],
                         capture_output=True, text=True,
                         creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)).stdout.upper()
    return "WINWORD.EXE" in out or "EXCEL.EXE" in out or "POWERPNT.EXE" in out


def _kill_word(pid):
    if pid and _is_office(pid):
        subprocess.run(["taskkill", "/F", "/PID", str(pid)], capture_output=True,
                       creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))


class Worker:
    def __init__(self, wid: int):
        self.wid = wid
        self.proc = None
        self.conn = None
        self.word_pid = None
        self.excel_pid = None
        self.ppt_pid = None
        self.busy = False
        self.kind = None
        self.done = 0
        self.restarts = 0
        self.start()

    def start(self):
        parent, child = mp.Pipe()
        self.proc = mp.Process(target=worker_main, args=(child, self.wid), daemon=True)
        self.proc.start()
        self.conn = parent
        self.excel_pid = None
        deadline = time.time() + 90
        while True:          # worker gửi "pids" (khi tạo Word) rồi mới gửi "ready"
            if not parent.poll(max(0.1, deadline - time.time())):
                raise RuntimeError(f"Worker {self.wid}: Word không khởi động trong 90 giây")
            kind, data = parent.recv()
            if kind == "fatal":
                raise RuntimeError(data)
            if kind == "pids":
                self.word_pid, self.excel_pid, self.ppt_pid = data.get("word"), data.get("excel"), data.get("ppt")
                continue
            if kind == "ready":
                break
        self._set_pid(data)
        log(f"worker {self.wid} sẵn sàng (Word PID {self.word_pid})")

    def _set_pid(self, pid):
        self.word_pid = pid
        save_pids()

    def restart(self, reason: str):
        if STOPPING.is_set():          # đang tắt: worker thoát là bình thường, không mở Word mới
            return
        log(f"worker {self.wid}: khởi động lại ({reason})")
        self.restarts += 1
        _kill_word(self.word_pid)
        _kill_word(self.excel_pid)
        if self.kind == "ppt":          # PowerPoint dùng chung: chỉ kill khi chính việc PowerPoint bị treo
            _kill_word(self.ppt_pid)
        try:
            self.proc.kill()
            self.proc.join(5)
        except Exception:
            pass
        self.start()

    def run(self, job: dict) -> dict:
        self.kind = "ppt" if config.kind_of(job["exercise"]) == "ppt" else None
        try:
            self.conn.send(job)
        except Exception:
            self.restart("mất kết nối")
            self.conn.send(job)
        deadline = time.time() + HARD_TIMEOUT
        while True:
            remaining = deadline - time.time()
            try:
                if remaining <= 0 or not self.conn.poll(remaining):
                    self.restart("quá thời gian")
                    return {"ok": False, "error": "Quá thời gian chấm, Word bị treo. Vui lòng nộp lại."}
                kind, data = self.conn.recv()
            except (EOFError, OSError):
                if STOPPING.is_set():
                    return {"ok": False, "error": "Hệ thống đang tắt."}
                self.restart("tiến trình worker thoát bất thường")
                return {"ok": False, "error": "Lỗi khi chấm (Word bị dừng). Vui lòng nộp lại."}
            if kind == "pids":
                self.word_pid, self.excel_pid, self.ppt_pid = data.get("word"), data.get("excel"), data.get("ppt")
                save_pids()
                continue
            if kind == "result":
                self.done += 1
                return data

    def stop(self, wait: float = 8):
        """Dừng worker: báo thoát, chờ tối đa `wait` giây (đang chấm dở thì thôi), rồi đóng hẳn Word/Excel/PowerPoint."""
        try:
            self.conn.send(None)
            self.proc.join(wait)
        except Exception:
            pass
        if self.proc.is_alive():
            self.proc.kill()
            self.proc.join(3)
        for pid in (self.word_pid, self.excel_pid, self.ppt_pid):
            _kill_word(pid)
        _kill_word(self.excel_pid)


WORKERS: list[Worker] = []
POOL: "queue.Queue[Worker]" = queue.Queue()


def save_pids():
    with _pid_lock:
        pids = sorted({p for w in WORKERS for p in (w.word_pid, w.excel_pid, w.ppt_pid) if p})
        PID_FILE.write_text(json.dumps(pids), encoding="utf-8")


def cleanup_orphans():
    """Kill các WINWORD.EXE do lần chạy trước để lại (chỉ PID có trong word_pids.json)
    và xóa file tạm còn sót trong thư mục làm việc."""
    if PID_FILE.exists():
        try:
            pids = json.loads(PID_FILE.read_text(encoding="utf-8"))
        except Exception:
            pids = []
        for pid in pids:
            if pid and _is_office(pid):
                log(f"dọn Word mồ côi PID {pid}")
                _kill_word(pid)
        PID_FILE.unlink(missing_ok=True)
    for f in [f for pat in ("*.docx", "*.xlsx", "*.pptx", "*.pdf") for f in config.WORK_DIR.glob(pat)]:
        try:
            f.unlink()
        except Exception:
            pass


def _allowed_path(p: str) -> bool:
    try:
        rp = Path(p).resolve()
        return rp.suffix.lower() in (".docx", ".xlsx", ".pptx") and rp.is_file() and \
            (config.DATA_DIR.resolve() in rp.parents or config.ANSWER_KEY_DIR.resolve() in rp.parents)
    except Exception:
        return False


class Handler(BaseHTTPRequestHandler):
    def _send(self, code, obj):
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def log_message(self, fmt, *args):
        pass

    def do_GET(self):
        if self.path == "/health":
            self._send(200, {"ok": True, "workers": [
                {"id": w.wid, "word_pid": w.word_pid, "excel_pid": w.excel_pid, "ppt_pid": w.ppt_pid, "busy": w.busy, "done": w.done,
                 "restarts": w.restarts} for w in WORKERS]})
        else:
            self._send(404, {"ok": False, "error": "not found"})

    def do_POST(self):
        n = int(self.headers.get("Content-Length") or 0)
        try:
            body = json.loads(self.rfile.read(n) or b"{}")
        except Exception:
            return self._send(400, {"ok": False, "error": "JSON không hợp lệ"})
        if self.path == "/shutdown":
            self._send(200, {"ok": True})
            threading.Thread(target=shutdown, daemon=True).start()
            return
        if STOPPING.is_set():
            return self._send(503, {"ok": False, "error": "Hệ thống đang tắt."})
        ex = str(body.get("exercise", "")).upper()
        if not EX_RE.match(ex):
            return self._send(400, {"ok": False, "error": "Mã bài không hợp lệ"})
        path = body.get("path", "")
        if self.path == "/grade":
            if not _allowed_path(path):
                return self._send(400, {"ok": False, "error": "Đường dẫn file không hợp lệ"})
            job = {"type": "grade", "exercise": ex, "path": path}
        elif self.path == "/draft":
            job = {"type": "draft", "exercise": ex}
        elif self.path == "/render":
            job = {"type": "render", "exercise": ex}
        elif self.path == "/excel_info":
            job = {"type": "excel_info", "exercise": ex}
        elif self.path == "/excel_self":
            job = {"type": "excel_self", "exercise": ex}
        elif self.path == "/ppt_info":
            job = {"type": "ppt_info", "exercise": ex}
        elif self.path == "/ppt_self":
            job = {"type": "ppt_self", "exercise": ex}
        elif self.path == "/validate":
            if not isinstance(body.get("criteria"), dict):
                return self._send(400, {"ok": False, "error": "Thiếu tiêu chí"})
            job = {"type": "validate", "exercise": ex, "criteria": body["criteria"]}
        else:
            return self._send(404, {"ok": False, "error": "not found"})
        is_ppt = config.kind_of(ex) == "ppt"
        if is_ppt:
            # PowerPoint chỉ 1 tiến trình trên máy -> chấm lần lượt (thôi chờ nếu hệ thống đang tắt)
            while not PPT_LOCK.acquire(timeout=1):
                if STOPPING.is_set():
                    return self._send(503, {"ok": False, "error": "Hệ thống đang tắt."})
        w = None
        while w is None:
            if STOPPING.is_set():
                if is_ppt:
                    PPT_LOCK.release()
                return self._send(503, {"ok": False, "error": "Hệ thống đang tắt."})
            try:
                w = POOL.get(timeout=1)
            except queue.Empty:
                pass
        w.busy = True
        t0 = time.time()
        try:
            res = w.run(job)
        except Exception as e:
            res = {"ok": False, "error": f"Lỗi worker: {e}"}
        finally:
            w.busy = False
            POOL.put(w)
            if is_ppt:
                PPT_LOCK.release()
        what = Path(path).name if job["type"] == "grade" else job["type"]
        outcome = (res.get("result", {}).get("score") if job["type"] in ("grade", "excel_self", "ppt_self") else "ok") \
            if res.get("ok") else res.get("error")
        log(f"worker {w.wid} {ex} {what}: {outcome} ({time.time() - t0:.1f}s)")
        self._send(200, res)


SERVER: ThreadingHTTPServer | None = None


def shutdown():
    if STOPPING.is_set():
        return
    STOPPING.set()
    log("đang tắt...")
    threads = [threading.Thread(target=w.stop, daemon=True) for w in WORKERS]   # dừng các worker cùng lúc
    for t in threads:
        t.start()
    for t in threads:
        t.join(15)
    PID_FILE.unlink(missing_ok=True)
    log("đã đóng Word/Excel/PowerPoint")
    if SERVER:
        SERVER.shutdown()


def main():
    global SERVER
    sys.stdout.reconfigure(encoding="utf-8")
    cleanup_orphans()
    for i in range(config.WORKER_COUNT):
        w = Worker(i + 1)
        WORKERS.append(w)
        POOL.put(w)
        save_pids()
    SERVER = ThreadingHTTPServer(("127.0.0.1", PORT), Handler)
    log(f"dịch vụ chấm chạy tại http://127.0.0.1:{PORT} với {len(WORKERS)} worker")
    try:
        SERVER.serve_forever()
    except KeyboardInterrupt:
        shutdown()
    log("dịch vụ chấm đã tắt")
    sys.stdout.flush()
    os._exit(0)


if __name__ == "__main__":
    mp.freeze_support()
    main()
