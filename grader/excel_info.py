"""
Chuẩn bị đề Excel từ file Exx.xlsx (sheet1 đáp án, sheet2 bảng thô, sheet3 câu hỏi):
  - info.json : yêu cầu (sheet 3) + mô hình bảng tính (sheet 2) để hiển thị trên web
  - de.xlsx   : file đề cho sinh viên tải về – ĐÃ XÓA sheet đáp án (chỉ còn bảng thô + câu hỏi)
Lưu ở data/cache/excel/<Exx>/, chỉ làm lại khi file Exx.xlsx thay đổi (so mã băm).
"""
from __future__ import annotations

import hashlib
import json
import shutil
import threading
import uuid

import config
from excel_grade import ExcelInstance
from word_extract import WordError

OUT_DIR = config.DATA_DIR / "cache" / "excel"
MAX_ROWS, MAX_COLS = 80, 30
XL_NONE = -4142
H_ALIGN = {-4108: "center", -4152: "right", -4131: "left", -4130: "justify", 7: "center"}
BORDER_IDX = {"left": 7, "top": 8, "bottom": 9, "right": 10}
BORDER_W = {1: "1px", 2: "1px", -4138: "2px", 4: "3px"}


def _hex(bgr) -> str:
    bgr = int(bgr)
    return f"#{bgr & 0xFF:02x}{(bgr >> 8) & 0xFF:02x}{(bgr >> 16) & 0xFF:02x}"


def _fingerprint(p) -> str:
    return hashlib.sha1(p.read_bytes()).hexdigest()


def _cell_model(cell, numeric: bool) -> dict:
    d = {"t": str(cell.Text)}
    if d["t"].startswith("#") and set(d["t"]) == {"#"}:     # cột hẹp -> "####": dùng giá trị
        d["t"] = str(cell.Value2)
    f = cell.Font
    if f.Bold:
        d["b"] = 1
    if f.Italic:
        d["i"] = 1
    if f.Underline not in (XL_NONE, 0, None):
        d["u"] = 1
    try:
        col = int(f.Color)
        if col != 0:
            d["c"] = _hex(col)
    except Exception:
        pass
    try:
        if abs(float(f.Size) - 11) > 0.1:
            d["fs"] = round(float(f.Size), 1)
    except Exception:
        pass
    ha = H_ALIGN.get(cell.HorizontalAlignment)
    d["a"] = ha or ("right" if numeric else "left")
    if cell.WrapText is True:
        d["w"] = 1
    if cell.Interior.ColorIndex != XL_NONE:
        d["bg"] = _hex(cell.Interior.Color)
    bd = {}
    for side, idx in BORDER_IDX.items():
        b = cell.Borders(idx)
        if b.LineStyle not in (XL_NONE, None):
            bd[side] = BORDER_W.get(b.Weight, "1px")
    if bd:
        d["bd"] = bd
    return d


def _table_model(ws) -> dict:
    ur = ws.UsedRange
    last_r = min(ur.Row + ur.Rows.Count - 1, MAX_ROWS)
    last_c = min(ur.Column + ur.Columns.Count - 1, MAX_COLS)
    cols = []
    for c in range(1, last_c + 1):
        col = ws.Columns(c)
        cols.append(0 if col.Hidden else round(float(col.Width) * 96 / 72))
    rows = []
    covered = set()
    vals = ws.Range(ws.Cells(1, 1), ws.Cells(last_r, last_c)).Value2
    if not isinstance(vals, tuple):
        vals = ((vals,),)
    for r in range(1, last_r + 1):
        row = ws.Rows(r)
        h = 0 if row.Hidden else round(float(row.Height) * 96 / 72)
        cells = []
        for c in range(1, last_c + 1):
            if (r, c) in covered:
                cells.append(None)
                continue
            cell = ws.Cells(r, c)
            v = vals[r - 1][c - 1]
            m = _cell_model(cell, isinstance(v, (int, float)) and not isinstance(v, bool))
            if cell.MergeCells:
                ma = cell.MergeArea
                rs, cs = ma.Rows.Count, ma.Columns.Count
                if ma.Row == r and ma.Column == c:
                    if rs > 1:
                        m["rs"] = rs
                    if cs > 1:
                        m["cs"] = cs
                    for rr in range(r, r + rs):
                        for cc in range(c, c + cs):
                            if (rr, cc) != (r, c):
                                covered.add((rr, cc))
                    # viền phải/dưới của ô gộp nằm ở ô cuối
                    br = ma.Cells(rs, cs)
                    for side in ("right", "bottom"):
                        b = br.Borders(BORDER_IDX[side])
                        if b.LineStyle not in (XL_NONE, None):
                            m.setdefault("bd", {})[side] = BORDER_W.get(b.Weight, "1px")
            cells.append(m)
        rows.append({"h": h, "cells": cells})
    return {"cols": cols, "rows": rows}


def _requirements(ws) -> list[dict]:
    ur = ws.UsedRange
    out = []
    for r in range(ur.Row, min(ur.Row + ur.Rows.Count, ur.Row + 200)):
        parts, bold = [], False
        for c in range(ur.Column, ur.Column + min(ur.Columns.Count, 30)):
            cell = ws.Cells(r, c)
            t = str(cell.Text).strip()
            if t:
                parts.append(t)
                bold = bold or bool(cell.Font.Bold)
        if parts:
            out.append({"text": "  ".join(parts), "b": 1 if bold else 0})
    return out


def excel_info(exercise: str, xl: ExcelInstance, timeout: int | None = None) -> dict:
    src = config.src_path(exercise)
    if not src.exists():
        raise FileNotFoundError(f"Chưa có file {src.name}")
    fp = _fingerprint(src)
    out = OUT_DIR / exercise
    manifest = out / "info.json"
    if manifest.exists():
        try:
            m = json.loads(manifest.read_text(encoding="utf-8"))
            if m.get("fingerprint") == fp and (out / m["student_file"]).exists():
                return m
        except Exception:
            pass

    timeout = timeout or config.FILE_TIMEOUT * 2
    tmp = config.WORK_DIR / f"{uuid.uuid4().hex}.xlsx"
    shutil.copyfile(src, tmp)
    timed_out = threading.Event()

    def on_timeout():
        timed_out.set()
        xl.kill()

    timer = threading.Timer(timeout, on_timeout)
    timer.start()
    try:
        wb = xl.open(tmp)
        n = wb.Worksheets.Count
        if n < 2:
            raise WordError(f"{src.name} phải có ít nhất 2 sheet: đáp án, bảng thô (và sheet câu hỏi)")
        raw = wb.Worksheets(2)
        q = wb.Worksheets(3) if n >= 3 else None
        info = {
            "fingerprint": fp,
            "exercise": exercise,
            "sheet": raw.Name,
            "requirements": _requirements(q) if q is not None else [],
            "table": _table_model(raw),
        }
        # File đề cho sinh viên: xóa sheet đáp án và mọi sheet thừa, chỉ giữ bảng thô (+ câu hỏi)
        keep = {raw.Name} | ({q.Name} if q is not None else set())
        for i in range(wb.Sheets.Count, 0, -1):
            sh = wb.Sheets(i)
            if sh.Name not in keep:
                sh.Visible = -1
                sh.Delete()
        for i in range(wb.Names.Count, 0, -1):          # tên vùng trỏ tới sheet đã xóa
            try:
                if "#REF!" in str(wb.Names(i).RefersTo):
                    wb.Names(i).Delete()
            except Exception:
                pass
        raw.Activate()
        out.mkdir(parents=True, exist_ok=True)
        for old in out.glob("*.xlsx"):
            old.unlink()
        name = f"{fp[:12]}.xlsx"
        wb.SaveAs(str((out / name).resolve()), 51)       # 51 = xlOpenXMLWorkbook (.xlsx)
        wb.Close(False)
        info["student_file"] = name
        info["sheets_in_student_file"] = sorted(keep)
        manifest.write_text(json.dumps(info, ensure_ascii=False), encoding="utf-8")
        return info
    except Exception:
        if timed_out.is_set():
            raise WordError("Quá thời gian khi chuẩn bị đề Excel, đã dừng Excel.") from None
        raise
    finally:
        timer.cancel()
        if not timed_out.is_set():
            xl.close_all()
        tmp.unlink(missing_ok=True)
