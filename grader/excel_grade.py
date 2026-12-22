"""
Chấm bài Excel qua COM (Excel 2013).

File đề/đáp án: EXCEL_DIR/Exx.xlsx gồm
    sheet 1 = ĐÁP ÁN (đã làm đủ), sheet 2 = BẢNG THÔ (sinh viên làm trên bảng này), sheet 3 = CÂU HỎI.

Nguyên tắc chấm (không cần viết tiêu chí trước):
1. Ô cần chấm = ô có nội dung ở sheet đáp án nhưng trống ở bảng thô. Gom theo cột thành nhóm
   (dòng tổng cộng... tách nhóm riêng theo công thức).
2. Kết quả đúng được tính bằng CÔNG THỨC CỦA ĐÁP ÁN áp lên CHÍNH DỮ LIỆU trong bài làm
   (dữ liệu sheet đáp án có thể khác bảng thô). Các cột khác giữ kết quả của sinh viên
   -> sai cột trước không kéo theo sai cột sau nếu cột sau viết đúng.
3. Sinh viên viết công thức nào cũng được, miễn kết quả đúng; kiểm tra thêm bằng cách ĐỔI DỮ LIỆU
   (xáo vòng các cột dữ liệu, tăng số trong bảng tra) rồi so lại -> phát hiện gõ tay / công thức chưa tổng quát.
4. Ô đáp án dùng công thức thì bài làm phải là công thức (trừ cột dạng dãy số đều như STT).
5. Ô đáp án là giá trị nhập (Fill Series...) -> so giá trị và cách hiển thị (định dạng số/ngày).

Vị trí bảng được căn tự động theo các ô tiêu đề (chịu được lệch vài dòng/cột).
"""
from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import threading
import time
import uuid
from pathlib import Path

import pythoncom
import pywintypes
import win32com.client
import win32process

import config
from word_extract import WordError, kill_pid

ERR_MIN, ERR_MAX = -2146826300, -2146826200   # mã lỗi Excel (#N/A = -2146826246, #DIV/0! = -2146826281...)
ERR_NAMES = {-2146826281: "#DIV/0!", -2146826246: "#N/A", -2146826259: "#NAME?", -2146826288: "#NULL!",
             -2146826252: "#NUM!", -2146826265: "#REF!", -2146826273: "#VALUE!"}
XL_CALC_MANUAL = -4135
REF_RE = re.compile(r"\$?[A-Z]{1,3}\$?\d+")
FUNC_RE = re.compile(r"([A-Z][A-Z0-9\.]*)\(")


def col_letter(c: int) -> str:
    s = ""
    while c:
        c, r = divmod(c - 1, 26)
        s = chr(65 + r) + s
    return s


def addr(r: int, c: int) -> str:
    return f"{col_letter(c)}{r}"


def is_err(v) -> bool:
    return isinstance(v, int) and not isinstance(v, bool) and ERR_MIN <= v <= ERR_MAX


def show(v) -> str:
    if v is None or v == "":
        return "(trống)"
    if is_err(v):
        return ERR_NAMES.get(v, "#LỖI")
    if isinstance(v, float):
        if v.is_integer():
            v = int(v)
        else:
            return f"{v:,.4f}".rstrip("0").rstrip(".").replace(",", "\x00").replace(".", ",").replace("\x00", ".")
    if isinstance(v, int):
        return f"{v:,}".replace(",", ".")
    return f"'{v}'"


def eq(a, b, tol_abs=0.005, tol_rel=1e-9) -> bool:
    if a in (None, "") and b in (None, ""):
        return True
    if is_err(a) or is_err(b):
        return a == b
    na, nb = _num(a), _num(b)
    if na is not None and nb is not None:
        return abs(na - nb) <= tol_abs + tol_rel * max(abs(na), abs(nb))
    if isinstance(a, str) and isinstance(b, str):
        return a.strip().casefold() == b.strip().casefold()
    return False


def _num(v):
    if isinstance(v, bool):
        return float(v)
    if isinstance(v, (int, float)) and not is_err(v):
        return float(v)
    return None


def norm_text(v) -> str:
    return re.sub(r"\s+", "", str(v)).casefold() if isinstance(v, str) else ""


def read2d(rng, prop="Value2"):
    """Value2/Formula của 1 vùng, luôn trả về list 2 chiều."""
    v = getattr(rng, prop)
    if isinstance(v, tuple):
        return [list(r) for r in v]
    return [[v]]


# ---------------------------------------------------------------------------
#  Instance Excel riêng
# ---------------------------------------------------------------------------

class ExcelInstance:
    def __init__(self):
        self.app = None
        self.pid = None

    def start(self):
        pythoncom.CoInitialize()
        app = win32com.client.DispatchEx("Excel.Application")
        app.Visible = False
        app.DisplayAlerts = False
        app.AutomationSecurity = 3          # tắt macro
        app.ScreenUpdating = False
        app.EnableEvents = False
        try:
            app.AskToUpdateLinks = False
        except Exception:
            pass
        self.app = app
        try:
            _, self.pid = win32process.GetWindowThreadProcessId(app.Hwnd)
        except Exception:
            self.pid = None
        return self

    def alive(self) -> bool:
        try:
            _ = self.app.Workbooks.Count
            return True
        except Exception:
            return False

    def close_all(self):
        try:
            while self.app.Workbooks.Count:
                self.app.Workbooks(1).Close(False)
        except Exception:
            pass
        try:
            while self.app.ProtectedViewWindows.Count:
                self.app.ProtectedViewWindows(1).Close()
        except Exception:
            pass

    def quit(self):
        try:
            self.close_all()
            self.app.Quit()
        except Exception:
            pass
        self.app = None
        time.sleep(0.3)
        if self.pid:
            out = subprocess.run(["tasklist", "/FI", f"PID eq {self.pid}", "/FO", "CSV", "/NH"],
                                 capture_output=True, text=True,
                                 creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)).stdout
            if "EXCEL.EXE" in out.upper():
                kill_pid(self.pid)

    def kill(self):
        kill_pid(self.pid)
        self.app = None

    def open(self, path):
        path = str(Path(path).resolve())
        pv_before = self._pv()
        wb, err = None, None
        try:
            # Open(FileName, UpdateLinks, ReadOnly, Format, Password, WriteResPassword,
            #      IgnoreReadOnlyRecommended, Origin, Delimiter, Editable, Notify, Converter, AddToMru)
            wb = self.app.Workbooks.Open(path, 0, True, None, "#nopass#", "#nopass#", True,
                                         None, None, False, False, None, False)
        except pywintypes.com_error as e:
            err = e
        if wb is None or self._pv() > pv_before:
            for i in range(1, self._pv() + 1):
                w = self.app.ProtectedViewWindows(i)
                try:
                    if os.path.normcase(w.Workbook.FullName) == os.path.normcase(path):
                        return w.Edit()
                except Exception:
                    continue
        if wb is None:
            msg = str(err)
            try:
                msg = err.excepinfo[2] or msg
            except Exception:
                pass
            if "password" in msg.lower() or "mật khẩu" in msg.lower():
                raise WordError("File có đặt mật khẩu, không thể chấm.")
            raise WordError(f"Excel không mở được file (có thể file hỏng hoặc không phải .xlsx): {msg}")
        return wb

    def _pv(self):
        try:
            return self.app.ProtectedViewWindows.Count
        except Exception:
            return 0


# ---------------------------------------------------------------------------
#  Căn vị trí 2 sheet theo các ô chữ (tiêu đề)
# ---------------------------------------------------------------------------

def _texts(ws, max_r, max_c):
    g = read2d(ws.Range(ws.Cells(1, 1), ws.Cells(max_r, max_c)), "Formula")
    out = {}
    for i, row in enumerate(g, 1):
        for j, v in enumerate(row, 1):
            if isinstance(v, str) and v and not v.startswith("=") and not re.fullmatch(r"[\d\s.,/:-]+", v):
                t = norm_text(v)
                if len(t) >= 2:
                    out[(i, j)] = t
    return out


def find_offset(ref_ws, target_ws, max_r, max_c, span_r=6, span_c=4):
    """(dr, dc) sao cho ô (r, c) của ref_ws tương ứng ô (r+dr, c+dc) của target_ws."""
    a = _texts(ref_ws, max_r, max_c)
    b = _texts(target_ws, max_r + span_r, max_c + span_c)
    best, best_score = (0, 0), -1
    for dr in range(-span_r, span_r + 1):
        for dc in range(-span_c, span_c + 1):
            s = sum(1 for (r, c), t in a.items() if b.get((r + dr, c + dc)) == t)
            if s > best_score or (s == best_score and abs(dr) + abs(dc) < abs(best[0]) + abs(best[1])):
                best, best_score = (dr, dc), s
    return best if best_score > 0 else (0, 0)


def shift_sheet(ws, dr, dc):
    """Chèn/xóa dòng-cột ở đầu sheet để dịch nội dung đi (dr, dc). Excel tự sửa công thức."""
    if dr > 0:
        ws.Rows(f"1:{dr}").Insert()
    elif dr < 0:
        ws.Rows(f"1:{-dr}").Delete()
    if dc > 0:
        ws.Range(ws.Columns(1), ws.Columns(dc)).Insert()
    elif dc < 0:
        ws.Range(ws.Columns(1), ws.Columns(-dc)).Delete()


# ---------------------------------------------------------------------------
#  Chấm
# ---------------------------------------------------------------------------

def _pick_student_sheet(wb, raw_name: str):
    names = [wb.Worksheets(i).Name for i in range(1, wb.Worksheets.Count + 1)]
    for n in names:
        if n.strip().casefold() == raw_name.strip().casefold():
            return wb.Worksheets(n)
    for n in names:   # tránh chọn nhầm sheet câu hỏi / đáp án
        if not re.search(r"câu hỏi|đề bài|đáp án|cau hoi|dap an", n, re.I):
            return wb.Worksheets(n)
    return wb.Worksheets(1)


def _header_of(raw, r, c, max_up=6):
    """Tiêu đề cột: ô chữ gần nhất phía trên trong bảng thô."""
    for rr in range(r - 1, max(0, r - 1 - max_up), -1):
        v = raw[rr - 1][c - 1] if rr - 1 < len(raw) and c - 1 < len(raw[0]) else None
        if isinstance(v, str) and v.strip() and not v.startswith("="):
            return re.sub(r"\s+", " ", v).strip()
    return None


def _row_label(raw, r, c):
    for cc in range(c - 1, 0, -1):
        v = raw[r - 1][cc - 1]
        if isinstance(v, str) and v.strip() and not v.startswith("="):
            return re.sub(r"\s+", " ", v).strip()
    return None


def _is_sequence(vals):
    nums = [_num(v) for v in vals]
    if len(nums) < 2 or any(n is None for n in nums):
        return False
    d = nums[1] - nums[0]
    return d != 0 and all(abs((nums[i + 1] - nums[i]) - d) < 1e-9 for i in range(len(nums) - 1))


def build_groups(key_f, key_r1c1, key_v, raw_f, max_r, max_c):
    """Nhóm các ô cần chấm theo cột; tách theo mẫu công thức (R1C1)."""
    answer = [[False] * (max_c + 1) for _ in range(max_r + 1)]
    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            k = key_f[r - 1][c - 1]
            w = raw_f[r - 1][c - 1]
            answer[r][c] = k not in (None, "") and w in (None, "")
    groups = []
    for c in range(1, max_c + 1):
        r = 1
        while r <= max_r:
            if not answer[r][c]:
                r += 1
                continue
            run = []
            while r <= max_r and answer[r][c]:
                run.append(r)
                r += 1
            # tách theo "loại": cùng công thức R1C1 / giá trị nhập
            kind = lambda rr: key_r1c1[rr - 1][c - 1] if str(key_f[rr - 1][c - 1]).startswith("=") else "#const"  # noqa: E731
            subs, cur = [], [run[0]]
            for rr in run[1:]:
                if kind(rr) == kind(cur[-1]):
                    cur.append(rr)
                else:
                    subs.append(cur)
                    cur = [rr]
            subs.append(cur)
            # gộp các nhóm 1 ô liền nhau (vd. bảng thống kê COUNTIF, mỗi ô 1 công thức khác)
            merged = []          # [(rows, gộp_từ_các_ô_đơn)]
            for s in subs:
                if len(s) == 1 and merged and merged[-1][1]:
                    merged[-1] = (merged[-1][0] + s, True)
                else:
                    merged.append((s, len(s) == 1))
            for s, _ in merged:
                groups.append({"col": c, "rows": s})
    for g in groups:
        c, rows = g["col"], g["rows"]
        fs = [key_f[r - 1][c - 1] for r in rows]
        g["formula"] = all(isinstance(f, str) and f.startswith("=") for f in fs)
        g["has_ref"] = any(isinstance(f, str) and REF_RE.search(f.upper()) for f in fs)
        g["sequence"] = _is_sequence([key_v[r - 1][c - 1] for r in rows])
        g["functions"] = sorted({fn for f in fs if isinstance(f, str) for fn in FUNC_RE.findall(f.upper())})
        g["range"] = addr(rows[0], c) + (f":{addr(rows[-1], c)}" if len(rows) > 1 else "")
    return groups


def grade_excel(student_path, exercise: str, xl: ExcelInstance, self_check: bool = False,
                timeout: int | None = None) -> dict:
    src = config.src_path(exercise)
    if not src.exists():
        raise FileNotFoundError(f"Chưa có file đề/đáp án {src.name}")
    timeout = timeout or config.FILE_TIMEOUT
    tag = uuid.uuid4().hex
    tmp_s = config.WORK_DIR / f"{tag}.xlsx"
    tmp_k = config.WORK_DIR / f"{tag}_k.xlsx"
    shutil.copyfile(student_path, tmp_s)
    shutil.copyfile(src, tmp_k)
    timed_out = threading.Event()

    def on_timeout():
        timed_out.set()
        xl.kill()

    timer = threading.Timer(timeout, on_timeout)
    timer.start()
    t0 = time.time()
    try:
        app = xl.app
        kwb = xl.open(tmp_k)
        swb = xl.open(tmp_s)
        if kwb.Worksheets.Count < 2:
            raise WordError(f"File {src.name} phải có ít nhất 2 sheet (đáp án, bảng thô)")
        key_ws0, raw_ws0 = kwb.Worksheets(1), kwb.Worksheets(2)
        S = swb.Worksheets(key_ws0.Name) if self_check else _pick_student_sheet(swb, raw_ws0.Name)
        app.Calculation = XL_CALC_MANUAL

        # Đưa sheet đáp án + bảng thô vào workbook bài làm để căn vị trí và tính toán cùng nơi
        # Copy(Before) – sheet mới nằm ở vị trí 1 (truyền tham số theo vị trí cho chắc chắn qua COM)
        key_ws0.Copy(swb.Worksheets(1))
        K = swb.Worksheets(1)
        raw_ws0.Copy(swb.Worksheets(1))
        R = swb.Worksheets(1)
        kwb.Close(False)

        ur = K.UsedRange
        max_r = ur.Row + ur.Rows.Count - 1 + 6
        max_c = ur.Column + ur.Columns.Count - 1 + 4
        off_k = find_offset(K, S, max_r, max_c)
        off_r = find_offset(R, S, max_r, max_c)
        shift_sheet(K, *off_k)
        shift_sheet(R, *off_r)
        ur = K.UsedRange
        max_r = ur.Row + ur.Rows.Count - 1
        max_c = ur.Column + ur.Columns.Count - 1
        area = lambda ws: ws.Range(ws.Cells(1, 1), ws.Cells(max_r, max_c))  # noqa: E731

        key_f = read2d(area(K), "Formula")
        key_r1c1 = read2d(area(K), "FormulaR1C1")
        key_v = read2d(area(K))
        raw_f = read2d(area(R), "Formula")
        groups = build_groups(key_f, key_r1c1, key_v, raw_f, max_r, max_c)
        for g in groups:      # địa chỉ theo sheet đáp án (dùng cho tùy chỉnh điểm) – bài làm có thể lệch dòng/cột
            r0, r1, c0 = g["rows"][0] - off_k[0], g["rows"][-1] - off_k[0], g["col"] - off_k[1]
            g["key_range"] = addr(r0, c0) + (f":{addr(r1, c0)}" if r1 != r0 else "")
        if not groups:
            raise WordError(f"Không xác định được ô cần làm trong {src.name} (sheet 1 phải là đáp án, sheet 2 là bảng thô)")

        # Sheet tính "kết quả đúng": bản sao bài làm, lần lượt thay từng nhóm bằng công thức đáp án
        S.Copy(swb.Worksheets(1))
        E = swb.Worksheets(1)
        stu_f = read2d(area(S), "Formula")
        eval_f = read2d(area(E), "Formula")

        # Ô dữ liệu đầu vào để đổi khi kiểm tra: ô có giá trị (không công thức) trong bảng thô
        answer_rows = sorted({r for g in groups for r in g["rows"]})
        cols_in = {}
        table_nums = []
        for r in range(1, max_r + 1):
            for c in range(1, max_c + 1):
                w = raw_f[r - 1][c - 1]
                if w in (None, "") or (isinstance(w, str) and w.startswith("=")):
                    continue
                if any(g["col"] == c and r in g["rows"] for g in groups):
                    continue
                if r in answer_rows:
                    cols_in.setdefault(c, []).append(r)
                elif isinstance(w, (int, float)) and not isinstance(w, bool):
                    table_nums.append((r, c))
        # chỉ xáo các cột có >= 2 giá trị khác nhau
        stu_v0 = read2d(area(S))
        shuffle_cols = {c: rows for c, rows in cols_in.items()
                        if len(rows) >= 2 and len({str(stu_v0[r - 1][c - 1]) for r in rows}) >= 2}

        def set_inputs(round_no):
            """Ghi dữ liệu đã đổi vào cả bài làm (S) và sheet tính (E)."""
            for c, rows in shuffle_cols.items():
                base = [stu_v0[r - 1][c - 1] for r in rows]
                k = round_no % len(rows) or 1
                vals = base[-k:] + base[:-k] if round_no else base
                for ws in (S, E):
                    for r, v in zip(rows, vals):
                        ws.Cells(r, c).Value2 = v
            for r, c in table_nums:
                v = stu_v0[r - 1][c - 1]
                if _num(v) is None:
                    continue
                nv = v + max(1, round(abs(v) * 0.1)) if round_no >= 2 else v
                for ws in (S, E):
                    ws.Cells(r, c).Value2 = nv

        rounds = [0, 1, 2] if shuffle_cols or table_nums else [0]
        # kết quả theo ô: {(r,c): {"got": [..theo vòng], "exp": [..]}}
        res = {(r, g["col"]): {"got": [], "exp": []} for g in groups for r in g["rows"]}
        for rd in rounds:
            if rd:
                set_inputs(rd)
            app.CalculateFull()
            sv = read2d(area(S))
            for g in groups:
                c, rows = g["col"], g["rows"]
                if g["formula"]:
                    rng = E.Range(E.Cells(rows[0], c), E.Cells(rows[-1], c))
                    rng.Formula = tuple((key_f[r - 1][c - 1],) for r in rows)
                    app.CalculateFull()
                    ev = read2d(rng)
                    rng.Formula = tuple((eval_f[r - 1][c - 1] if eval_f[r - 1][c - 1] is not None else "",)
                                        for r in rows)
                    for i, r in enumerate(rows):
                        res[(r, c)]["exp"].append(ev[i][0])
                        res[(r, c)]["got"].append(sv[r - 1][c - 1])
                elif rd == 0:
                    for r in rows:
                        res[(r, c)]["exp"].append(key_v[r - 1][c - 1])
                        res[(r, c)]["got"].append(sv[r - 1][c - 1])

        # Hiển thị (định dạng) cho ô đáp án là giá trị nhập có định dạng riêng
        display = {}
        const_fmt = [(r, g["col"]) for g in groups if not g["formula"] for r in g["rows"]
                     if str(K.Cells(r, g["col"]).NumberFormat) not in ("General", "@")
                     and _num(key_v[r - 1][g["col"] - 1]) is not None]
        if const_fmt:
            for c in {c for _, c in const_fmt}:
                for ws in (K, S):
                    ws.Columns(c).ColumnWidth = 40
            for r, c in const_fmt:
                display[(r, c)] = (str(K.Cells(r, c).Text).strip(), str(S.Cells(r, c).Text).strip())

        result = _score(exercise, groups, res, display, stu_f, raw_f, max_r, max_c)
        result["offset"] = {"key": off_k, "raw": off_r}
        result["elapsed_s"] = round(time.time() - t0, 2)
        result["student_sheet"] = S.Name
        return result
    except Exception:
        if timed_out.is_set():
            raise WordError(f"Quá thời gian {timeout} giây, đã dừng Excel.") from None
        raise
    finally:
        timer.cancel()
        if not timed_out.is_set():
            try:
                app = xl.app
                app.Calculation = -4105   # tự động (trước khi đóng)
            except Exception:
                pass
            xl.close_all()
        for f in (tmp_s, tmp_k):
            try:
                f.unlink(missing_ok=True)
            except Exception:
                pass


# ---------------------------------------------------------------------------
#  Tính điểm + thông báo lỗi
# ---------------------------------------------------------------------------

def load_overrides(exercise: str) -> dict:
    p = config.CRITERIA_DIR / f"{exercise}.json"
    if p.exists():
        try:
            return json.loads(p.read_text(encoding="utf-8"))
        except Exception:
            return {}
    return {}


def _cells_list(cells, n=4):
    s = ", ".join(cells[:n])
    return s + (f" … (+{len(cells) - n} ô)" if len(cells) > n else "")


def _score(exercise, groups, res, display, stu_f, raw_f, max_r, max_c):
    ov = load_overrides(exercise)
    gov = ov.get("groups", {})
    items, skipped = [], []
    for g in groups:
        c, rows = g["col"], g["rows"]
        o = gov.get(g["key_range"], {})
        if o.get("skip"):
            skipped.append({"id": g["key_range"], "range": g["range"], "description": o.get("description", g["range"])})
            continue
        header = _header_of(raw_f, rows[0], c)
        if len(rows) == 1 and (not header or g["formula"] and "SUM" in g["functions"]):
            lab = _row_label(raw_f, rows[0], c)
            header = f"{header} – {lab}" if header and lab else (lab or header)
        name = f"{header} ({g['range']})" if header else g["range"]
        require_formula = o.get("require_formula", g["formula"] and g["has_ref"] and not g["sequence"])
        funcs_req = [f.upper() for f in o.get("functions", [])]
        weight = o.get("points", 1.0 if len(rows) > 1 else 0.5)

        wrong, empty, typed, unstable, fmt_bad, func_bad = [], [], [], [], [], []
        ok = 0
        for r in rows:
            a = addr(r, c)
            d = res[(r, c)]
            sf = stu_f[r - 1][c - 1] if r - 1 < len(stu_f) and c - 1 < len(stu_f[0]) else None
            got0, exp0 = d["got"][0], d["exp"][0]
            cell_ok = True
            if got0 in (None, ""):
                empty.append(a)
                continue
            if not eq(got0, exp0):
                wrong.append(f"{a}: {show(got0)} (đúng: {show(exp0)})")
                cell_ok = False
            has_formula = isinstance(sf, str) and sf.startswith("=")
            if require_formula and not has_formula:
                typed.append(a)              # gõ tay: chỉ báo 1 lỗi, không báo thêm "sai khi đổi dữ liệu"
                cell_ok = False
            elif cell_ok and any(not eq(x, y) for x, y in zip(d["got"][1:], d["exp"][1:])):
                unstable.append(a)
                cell_ok = False
            if funcs_req and has_formula and not any(f in sf.upper() for f in funcs_req):
                func_bad.append(a)
                cell_ok = False
            if (r, c) in display and cell_ok:
                kt, st = display[(r, c)]
                if kt != st:
                    fmt_bad.append(f"{a}: hiển thị '{st}', yêu cầu '{kt}'")
                    cell_ok = False
            ok += cell_ok
        errs = []
        if empty:
            errs.append(f"{name}: bỏ trống {_cells_list(empty)}")
        if wrong:
            errs.append(f"{name}: sai kết quả – " + "; ".join(wrong[:3]) + (f" … (+{len(wrong) - 3} ô)" if len(wrong) > 3 else ""))
        if typed:
            errs.append(f"{name}: gõ giá trị trực tiếp, yêu cầu dùng công thức – {_cells_list(typed)}")
        if unstable:
            errs.append(f"{name}: đúng với dữ liệu đề nhưng sai khi thay đổi dữ liệu "
                        f"(công thức chưa tổng quát hoặc gõ tay) – {_cells_list(unstable)}")
        if func_bad:
            errs.append(f"{name}: chưa dùng hàm yêu cầu ({' / '.join(funcs_req)}) – {_cells_list(func_bad)}")
        if fmt_bad:
            errs.append(f"{name}: sai định dạng hiển thị – " + "; ".join(fmt_bad[:3]))
        items.append({"id": g["key_range"], "range": g["range"], "description": o.get("description", f"Cột {name}" if header else name),
                      "weight": float(weight), "checked": len(rows), "ok": ok, "errors": errs,
                      "require_formula": require_formula, "key_functions": g["functions"],
                      "functions": funcs_req})

    max_score = float(ov.get("max_score", 10))
    total_w = sum(i["weight"] for i in items) or 1
    criteria, all_errors, score = [], [], 0.0
    for i in items:
        pts = i["weight"] * max_score / total_w
        earned = pts * i["ok"] / i["checked"] if i["checked"] else 0
        score += earned          # cộng số chưa làm tròn để tổng không lệch 0,01
        criteria.append({"id": i["id"], "range": i["range"], "description": i["description"], "points": round(pts, 2),
                         "earned": round(earned, 2),
                         "passed": i["ok"] == i["checked"], "checked": i["checked"], "ok": i["ok"],
                         "errors": i["errors"], "require_formula": i["require_formula"],
                         "key_functions": i["key_functions"], "weight": i["weight"],
                         "functions": i["functions"], "skip": False})
        all_errors += i["errors"]
    return {"exercise": exercise, "type": "excel", "score": round(min(score, max_score), 2), "max_score": max_score,
            "criteria": criteria, "errors": all_errors, "skipped": skipped}
