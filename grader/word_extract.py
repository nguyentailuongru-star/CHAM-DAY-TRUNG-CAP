"""
Lõi trích xuất định dạng tài liệu Word qua COM (Word 2013).

- WordInstance: quản lý 1 tiến trình WINWORD.EXE riêng (DispatchEx), biết PID để kill khi treo.
- extract_document(): mở file, trích xuất toàn bộ thông tin định dạng ra dict (JSON được).

Mọi kích thước được đổi sang cm (trừ cỡ chữ: pt).
"""
from __future__ import annotations

import os
import re
import subprocess
import time
import uuid
from pathlib import Path

import pythoncom
import pywintypes
import win32com.client
import win32gui
import win32process

PT_PER_CM = 28.346456692913385
UNDEF = 9999999  # wdUndefined: giá trị trộn

ALIGN = {0: "left", 1: "center", 2: "right", 3: "justify", 4: "distribute",
         5: "justify_med", 7: "justify_hi", 8: "justify_low", 9: "thai_justify"}
TAB_ALIGN = {0: "left", 1: "center", 2: "right", 3: "decimal", 4: "bar", 6: "list"}
TAB_LEADER = {0: "none", 1: "dots", 2: "dashes", 3: "lines", 4: "heavy", 5: "middle_dot"}
LINE_RULE = {0: "single", 1: "1.5", 2: "double", 3: "at_least", 4: "exactly", 5: "multiple"}
ORIENT = {0: "portrait", 1: "landscape"}
# wdBorderTop=-1, Left=-2, Bottom=-3, Right=-4, Horizontal=-5, Vertical=-6
PARA_BORDERS = {"top": -1, "left": -2, "bottom": -3, "right": -4}
TABLE_BORDERS = {"top": -1, "left": -2, "bottom": -3, "right": -4, "inside_h": -5, "inside_v": -6}
HF_KIND = {1: "primary", 2: "first_page", 3: "even_pages"}

PAPER_SIZES_CM = {  # (rộng, cao) ở hướng dọc
    "A4": (21.0, 29.7), "A3": (29.7, 42.0), "A5": (14.8, 21.0),
    "Letter": (21.59, 27.94), "Legal": (21.59, 35.56), "B5": (18.2, 25.7),
}

# Chuỗi dấu chấm gõ tay: >= 4 dấu '.' liên tiếp hoặc >= 2 ký tự '…'
HAND_DOTS_RE = re.compile(r"(?:\.\s?){4,}|…{2,}|(?:…\.|\.…)[.…]*")


class WordError(Exception):
    pass


def cm(pt) -> float | None:
    if pt is None or pt == UNDEF:
        return None
    return round(float(pt) / PT_PER_CM, 2)


def tri(v):
    """Chuyển giá trị bool kiểu Word (-1/0/1/9999999) sang True/False/'mixed'."""
    if v == UNDEF:
        return "mixed"
    return bool(v)


def clean_text(t: str) -> str:
    if not t:
        return ""
    # \r: hết đoạn, \x07: hết ô bảng, \x0b: ngắt dòng (Shift+Enter), \x0c: ngắt trang
    return (t.replace("\r\x07", "").replace("\x07", "").replace("\r", "")
             .replace("\x0b", "\n").replace("\x0c", ""))


# ---------------------------------------------------------------------------
#  Quản lý tiến trình Word
# ---------------------------------------------------------------------------

def _winword_pids() -> set[int]:
    try:
        out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE", "/FO", "CSV", "/NH"],
                             capture_output=True, text=True, timeout=10,
                             creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)).stdout
    except Exception:
        return set()
    pids = set()
    for line in out.splitlines():
        parts = [p.strip('"') for p in line.split('","')]
        if len(parts) >= 2 and parts[1].isdigit():
            pids.add(int(parts[1]))
    return pids


def kill_pid(pid: int | None):
    if not pid:
        return
    subprocess.run(["taskkill", "/F", "/T", "/PID", str(pid)], capture_output=True,
                   creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))


class WordInstance:
    """Một instance Word riêng (DispatchEx) – không dùng chung với Word người dùng đang mở."""

    def __init__(self):
        self.app = None
        self.pid: int | None = None

    def start(self):
        pythoncom.CoInitialize()
        before = _winword_pids()
        app = win32com.client.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0                  # wdAlertsNone
        app.AutomationSecurity = 3             # msoAutomationSecurityForceDisable (tắt macro)
        try:
            app.Options.SaveNormalPrompt = False
            app.Options.ConfirmConversions = False
            app.Options.UpdateLinksAtOpen = False
            app.Options.CheckGrammarAsYouType = False
            app.Options.CheckSpellingAsYouType = False
            app.Options.Pagination = True
        except Exception:
            pass
        self.app = app
        self.pid = self._find_pid(before)
        return self

    def _find_pid(self, before: set[int]) -> int | None:
        # Cách 1: đặt Caption duy nhất rồi tìm cửa sổ OpusApp tương ứng
        tag = "GRADER-" + uuid.uuid4().hex[:12]
        try:
            self.app.Caption = tag
            hwnd = win32gui.FindWindow("OpusApp", tag)
            if hwnd:
                _, pid = win32process.GetWindowThreadProcessId(hwnd)
                if pid:
                    return pid
        except Exception:
            pass
        # Cách 2: so sánh danh sách WINWORD.EXE trước/sau khi tạo
        for _ in range(10):
            new = _winword_pids() - before
            if len(new) == 1:
                return new.pop()
            time.sleep(0.2)
        return None

    def alive(self) -> bool:
        try:
            _ = self.app.Documents.Count
            return True
        except Exception:
            return False

    def close_all_docs(self):
        try:
            while self.app.Documents.Count > 0:
                self.app.Documents(1).Close(0)
        except Exception:
            pass
        try:
            while self.app.ProtectedViewWindows.Count > 0:
                self.app.ProtectedViewWindows(1).Close()
        except Exception:
            pass

    def quit(self):
        try:
            self.close_all_docs()
            try:
                self.app.NormalTemplate.Saved = True
            except Exception:
                pass
            self.app.Quit(0)
        except Exception:
            pass
        self.app = None
        # Đảm bảo tiến trình đã thoát
        time.sleep(0.5)
        if self.pid and self.pid in _winword_pids():
            kill_pid(self.pid)

    def kill(self):
        kill_pid(self.pid)
        self.app = None

    # -----------------------------------------------------------------------
    def open(self, path: str | os.PathLike):
        """Mở file chỉ đọc. Trả về (document, protected_view_flag)."""
        path = str(Path(path).resolve())
        if not os.path.isfile(path):
            raise WordError(f"Không tìm thấy file: {path}")
        pv_before = self._pv_count()
        doc = None
        err = None
        try:
            # Documents.Open(FileName, ConfirmConversions, ReadOnly, AddToRecentFiles,
            #   PasswordDocument, PasswordTemplate, Revert, WritePasswordDocument,
            #   WritePasswordTemplate, Format, Encoding, Visible, OpenAndRepair,
            #   DocumentDirection, NoEncodingDialog)
            # Truyền mật khẩu giả để file có mật khẩu báo lỗi ngay, không hiện hộp thoại.
            doc = self.app.Documents.Open(path, False, True, False, "#nopass#", "#nopass#",
                                          False, "#nopass#", "#nopass#", 0, None, False,
                                          False, None, True)
        except pywintypes.com_error as e:
            err = e
        # Kiểm tra Protected View
        pv = self._find_pv(path) if self._pv_count() > pv_before or doc is None else None
        if pv is not None:
            try:
                doc = pv.Edit()   # thoát Protected View (file nằm trong thư mục tạm của hệ thống)
            except Exception:
                doc = pv.Document  # vẫn đọc được định dạng ở chế độ chỉ đọc
            return doc, True
        if doc is None:
            msg = _com_msg(err)
            if "password" in msg.lower() or "mật khẩu" in msg.lower():
                raise WordError("File có đặt mật khẩu, không thể chấm.")
            raise WordError(f"Word không mở được file (có thể file hỏng hoặc không phải .docx): {msg}")
        return doc, False

    def _pv_count(self) -> int:
        try:
            return self.app.ProtectedViewWindows.Count
        except Exception:
            return 0

    def _find_pv(self, path: str):
        try:
            for i in range(1, self.app.ProtectedViewWindows.Count + 1):
                w = self.app.ProtectedViewWindows(i)
                try:
                    full = os.path.join(w.Document.Path, w.Document.Name)
                except Exception:
                    full = ""
                if os.path.normcase(full) == os.path.normcase(path):
                    return w
        except Exception:
            pass
        return None


def _com_msg(e) -> str:
    if e is None:
        return ""
    try:
        exc = e.excepinfo
        if exc and exc[2]:
            return str(exc[2])
    except Exception:
        pass
    return str(e)


# ---------------------------------------------------------------------------
#  Trích xuất
# ---------------------------------------------------------------------------

def _font_attrs(rng) -> dict:
    f = rng.Font
    name = f.Name
    size = f.Size
    return {
        "font": name if name else "mixed",
        "size": "mixed" if size == UNDEF else round(float(size), 1),
        "bold": tri(f.Bold),
        "italic": tri(f.Italic),
        "underline": "mixed" if f.Underline == UNDEF else int(f.Underline),
        "superscript": tri(f.Superscript),
        "subscript": tri(f.Subscript),
    }


RUN_KEYS = ("font", "size", "bold", "italic", "underline", "superscript", "subscript")


def _is_mixed(attrs: dict) -> bool:
    return any(attrs[k] == "mixed" for k in RUN_KEYS)


def _iter_runs(rng):
    """Chia range thành các run có định dạng đồng nhất (theo từ, xuống ký tự khi cần)."""
    runs: list[dict] = []

    def push(text, attrs, start):
        if not text:
            return
        if runs and all(runs[-1][k] == attrs[k] for k in RUN_KEYS):
            runs[-1]["text"] += text
        else:
            r = {"text": text, "start": start}
            r.update({k: attrs[k] for k in RUN_KEYS})
            runs.append(r)

    for w in rng.Words:
        wt = w.Text
        a = _font_attrs(w)
        if not _is_mixed(a):
            push(wt, a, w.Start)
        else:
            for ch in w.Characters:
                push(ch.Text, _font_attrs(ch), ch.Start)
    return runs


def _dominant(runs: list[dict], key: str):
    """Giá trị chiếm nhiều ký tự (không tính khoảng trắng/ký tự điều khiển) nhất."""
    cnt: dict = {}
    for r in runs:
        n = len(re.sub(r"[\s\x00-\x1f]", "", r["text"]))
        if n:
            cnt[r[key]] = cnt.get(r[key], 0) + n
    if not cnt:
        return runs[0][key] if runs else None
    return max(cnt.items(), key=lambda kv: kv[1])[0]


def _tab_stops(pf) -> list[dict]:
    out = []
    try:
        ts = pf.TabStops
        for i in range(1, ts.Count + 1):
            t = ts(i)
            # Bỏ tab mặc định (mỗi 1,27cm) – chỉ giữ tab do người dùng đặt
            if not _safe(lambda: t.CustomTab, True):
                continue
            out.append({"pos_cm": cm(t.Position),
                        "align": TAB_ALIGN.get(t.Alignment, t.Alignment),
                        "leader": TAB_LEADER.get(t.Leader, t.Leader)})
    except Exception:
        pass
    return out


def _para_borders(pf) -> dict:
    out = {}
    try:
        b = pf.Borders
        for name, idx in PARA_BORDERS.items():
            ls = b(idx).LineStyle
            if ls not in (0, UNDEF):
                out[name] = int(ls)
    except Exception:
        pass
    return out


def _line_spacing(pf) -> dict:
    rule = pf.LineSpacingRule
    val = pf.LineSpacing
    d = {"rule": LINE_RULE.get(rule, rule)}
    if rule in (3, 4):          # at least / exactly -> pt
        d["value_pt"] = round(float(val), 1)
    elif rule == 5:             # multiple -> số dòng (12pt = 1 dòng)
        d["lines"] = round(float(val) / 12.0, 2)
    else:
        d["lines"] = {0: 1.0, 1: 1.5, 2: 2.0}.get(rule)
    return d


def extract_paragraph(p, index: int, region: str, table_map=None, with_page=True) -> dict | None:
    rng = p.Range
    raw = rng.Text
    text = clean_text(raw)
    pf = p.Format

    whole = _font_attrs(rng)
    if _is_mixed(whole):
        runs = _iter_runs(rng)
    else:
        r = {"text": raw, "start": rng.Start}
        r.update(whole)
        runs = [r]
    for r in runs:
        r["text"] = clean_text(r["text"])
    runs = [r for r in runs if r["text"]]

    footnote_mark = "\x02"
    sup_segments = [{"text": r["text"].replace(footnote_mark, "[fn]").strip(), "offset": r["start"] - rng.Start,
                     "footnote": footnote_mark in r["text"]}
                    for r in runs if r["superscript"] is True and r["text"].strip()]
    sub_segments = [{"text": r["text"].strip(), "offset": r["start"] - rng.Start}
                    for r in runs if r["subscript"] is True and r["text"].strip()]

    def summary(key):
        v = whole[key]
        return v if v != "mixed" else {"mixed": True, "dominant": _dominant(runs, key)}

    first = pf.FirstLineIndent
    hand = HAND_DOTS_RE.findall(text)
    d = {
        "index": index,
        "region": region,
        "text": text.replace(footnote_mark, ""),
        "style": _safe(lambda: p.Style.NameLocal),
        "font": summary("font"),
        "size": summary("size"),
        "bold": summary("bold"),
        "italic": summary("italic"),
        "underline": summary("underline"),
        "superscript": sup_segments,
        "subscript": sub_segments,
        "alignment": ALIGN.get(pf.Alignment, pf.Alignment),
        "left_indent_cm": cm(pf.LeftIndent),
        "right_indent_cm": cm(pf.RightIndent),
        "first_line_cm": cm(first) if first and first > 0 else 0.0,
        "hanging_cm": cm(-first) if first and first < 0 else 0.0,
        "space_before_pt": round(float(pf.SpaceBefore), 1),
        "space_after_pt": round(float(pf.SpaceAfter), 1),
        "line_spacing": _line_spacing(pf),
        "tab_stops": _tab_stops(pf),
        "has_tab": "\t" in text,
        "tab_count": text.count("\t"),
        "hand_dots": bool(hand),
        "hand_dots_max": max((len(h) for h in hand), default=0),
        "borders": _para_borders(pf),
        "list": _safe(lambda: rng.ListFormat.ListString) or None,
        "footnote_refs": raw.count(footnote_mark),
        "in_table": False,
        "runs": runs,
    }
    if with_page:
        d["page"] = _safe(lambda: rng.Information(3))           # wdActiveEndPageNumber
    if table_map is not None and _safe(lambda: rng.Information(12)):  # wdWithInTable
        d["in_table"] = True
        try:
            c = rng.Cells(1)
            d["table"] = {"index": table_map(rng.Start), "row": c.RowIndex, "col": c.ColumnIndex}
        except Exception:
            return None   # dấu kết thúc hàng của bảng, không phải đoạn văn thật
    return d


def _safe(fn, default=None):
    try:
        return fn()
    except Exception:
        return default


def extract_page_setup(doc) -> list[dict]:
    out = []
    for i in range(1, doc.Sections.Count + 1):
        ps = doc.Sections(i).PageSetup
        w, h = cm(ps.PageWidth), cm(ps.PageHeight)
        paper = "custom"
        a, b = sorted((w, h))
        for name, (pw, ph) in PAPER_SIZES_CM.items():
            if abs(a - pw) <= 0.1 and abs(b - ph) <= 0.1:
                paper = name
                break
        out.append({
            "section": i,
            "paper": paper,
            "width_cm": w, "height_cm": h,
            "orientation": ORIENT.get(ps.Orientation, ps.Orientation),
            "margin_top_cm": cm(ps.TopMargin), "margin_bottom_cm": cm(ps.BottomMargin),
            "margin_left_cm": cm(ps.LeftMargin), "margin_right_cm": cm(ps.RightMargin),
            "gutter_cm": cm(ps.Gutter),
            "header_distance_cm": cm(ps.HeaderDistance), "footer_distance_cm": cm(ps.FooterDistance),
            "columns": _safe(lambda: ps.TextColumns.Count, 1),
        })
    return out


def _table_borders(obj) -> dict:
    out = {}
    try:
        b = obj.Borders
        for name, idx in TABLE_BORDERS.items():
            out[name] = int(_safe(lambda: b(idx).LineStyle, 0))
    except Exception:
        pass
    return out


def extract_tables(doc) -> list[dict]:
    out = []
    for i in range(1, doc.Tables.Count + 1):
        t = doc.Tables(i)
        cells = []
        for c in t.Range.Cells:
            cells.append({
                "row": c.RowIndex, "col": c.ColumnIndex,
                "width_cm": cm(_safe(lambda: c.Width)),
                "text": clean_text(c.Range.Text).strip(),
            })
        rows = t.Rows.Count
        cols = t.Columns.Count
        uniform = bool(_safe(lambda: t.Uniform, True))
        # Ô bị gộp: số ô thực tế < số hàng*số cột, hoặc hàng có ít ô hơn số cột
        per_row: dict[int, int] = {}
        for c in cells:
            per_row[c["row"]] = per_row.get(c["row"], 0) + 1
        merged_rows = sorted(r for r, n in per_row.items() if n < cols)
        bset = _table_borders(t)
        out.append({
            "index": i,
            "start": t.Range.Start, "end": t.Range.End,
            "rows": rows, "cols": cols,
            "uniform": uniform,
            "has_merge": (not uniform) or bool(merged_rows) or len(cells) != rows * cols,
            "merged_rows": merged_rows,
            "cell_count": len(cells),
            "borders": bset,
            "borders_visible": any(v not in (0,) for v in bset.values()),
            "nesting_level": _safe(lambda: t.NestingLevel, 1),
            "nested_tables": _safe(lambda: t.Tables.Count, 0),
            "cells": cells,
        })
    return out


def extract_headers_footers(doc) -> list[dict]:
    out = []
    for i in range(1, doc.Sections.Count + 1):
        s = doc.Sections(i)
        for kind_name, coll in (("header", s.Headers), ("footer", s.Footers)):
            for k, kname in HF_KIND.items():
                hf = coll(k)
                if not _safe(lambda: hf.Exists, False):
                    continue
                txt = clean_text(hf.Range.Text).strip()
                paras = []
                for j, p in enumerate(hf.Range.Paragraphs, 1):
                    pd = extract_paragraph(p, j, f"{kind_name}:{kname}", with_page=False)
                    if pd and pd["text"].strip():
                        paras.append(pd)
                has_page_field = False
                try:
                    for f in hf.Range.Fields:
                        if f.Type == 33:   # wdFieldPage
                            has_page_field = True
                except Exception:
                    pass
                if txt or has_page_field or _safe(lambda: hf.PageNumbers.Count, 0):
                    out.append({"section": i, "type": kind_name, "kind": kname,
                                "text": txt, "has_page_number": has_page_field or bool(
                                    _safe(lambda: hf.PageNumbers.Count, 0)),
                                "linked_to_previous": _safe(lambda: bool(hf.LinkToPrevious)),
                                "paragraphs": paras})
    return out


def extract_footnotes(doc) -> list[dict]:
    out = []
    for coll_name in ("Footnotes", "Endnotes"):
        coll = getattr(doc, coll_name)
        for i in range(1, coll.Count + 1):
            fn = coll(i)
            ref = fn.Reference
            out.append({"kind": coll_name[:-1].lower(), "index": i,
                        "mark": _safe(lambda: ref.Text),
                        "ref_start": ref.Start,
                        "text": clean_text(fn.Range.Text).strip()})
    return out


def extract_shapes(doc, docx_path=None) -> tuple[list[dict], int]:
    """Chỉ đọc Name/kích thước qua COM. KHÔNG đọc Shape.Type / TextFrame: với một số
    shape (vd. đường kẻ Line) Word 2013 bị crash khi truy cập. Chữ trong textbox
    được đọc từ XML của file .docx."""
    out = []
    try:
        for i in range(1, doc.Shapes.Count + 1):
            sh = doc.Shapes(i)
            out.append({"index": i, "name": _safe(lambda: sh.Name),
                        "width_cm": cm(_safe(lambda: sh.Width)),
                        "height_cm": cm(_safe(lambda: sh.Height))})
    except Exception:
        pass
    if docx_path:
        texts = _textbox_texts_from_xml(docx_path)
        if texts:
            out.append({"textboxes": texts})
    out_inline = _safe(lambda: doc.InlineShapes.Count, 0)
    return out, out_inline


def _textbox_texts_from_xml(docx_path) -> list[str]:
    import zipfile
    import xml.etree.ElementTree as ET
    W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    texts = []
    try:
        with zipfile.ZipFile(docx_path) as z:
            root = ET.fromstring(z.read("word/document.xml"))
        seen = set()
        for tb in root.iter(W + "txbxContent"):
            t = "\n".join("".join(x.text or "" for x in p.iter(W + "t")) for p in tb.iter(W + "p")).strip()
            if t and t not in seen:          # mc:AlternateContent lặp lại 2 bản (DML + VML)
                seen.add(t)
                texts.append(t)
    except Exception:
        pass
    return texts


def extract_document(doc, include_runs=True, docx_path=None) -> dict:
    t0 = time.time()
    try:
        doc.Repaginate()
    except Exception:
        pass

    tables = extract_tables(doc)
    spans = [(t["start"], t["end"], t["index"]) for t in tables]

    def table_of(pos):
        for s, e, idx in spans:
            if s <= pos < e:
                return idx
        return None

    paragraphs = []
    idx = 0
    for p in doc.Paragraphs:
        idx += 1
        pd = extract_paragraph(p, idx, "body", table_map=table_of)
        if pd is None:
            continue
        if not include_runs:
            pd.pop("runs", None)
        paragraphs.append(pd)

    shapes, inline_count = extract_shapes(doc, docx_path)
    result = {
        "file": doc.Name,
        "pages": _safe(lambda: doc.ComputeStatistics(2)),   # wdStatisticPages
        "page_setup": extract_page_setup(doc),
        "paragraphs": paragraphs,
        "tables": tables,
        "headers_footers": extract_headers_footers(doc),
        "footnotes": extract_footnotes(doc),
        "shapes": shapes,
        "inline_shapes": inline_count,
        "elapsed_s": None,
    }
    result["elapsed_s"] = round(time.time() - t0, 2)
    return result
