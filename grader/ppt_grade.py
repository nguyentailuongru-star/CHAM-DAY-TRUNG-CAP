"""
Chấm bài PowerPoint qua COM (PowerPoint 2013).

File đáp án: PPT_DIR/PPn.pptx = bản trình chiếu mẫu. Sinh viên làm lại theo ảnh các slide.
Tự sinh tiêu chí từ đáp án (giáo viên chỉnh trọng số / bỏ qua nhóm trong criteria/PPn.json):
  - Số slide; mẫu thiết kế (theme)
  - Từng slide: các khối chữ (nội dung, phông, cỡ, đậm), số hình ảnh, hình vẽ/đường kẻ
  - Hiệu ứng chuyển slide; hiệu ứng động (ở các slide đáp án có dùng)
Slide được ghép theo NỘI DUNG (không theo thứ tự) như cách ghép dòng của Word.

Lưu ý: PowerPoint chỉ có 1 tiến trình trên máy -> dịch vụ chấm chạy bài PowerPoint lần lượt.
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
from rapidfuzz import fuzz

import config
from word_extract import WordError, kill_pid

MSO_PICTURE, MSO_PLACEHOLDER, MSO_GROUP, MSO_LINE, MSO_AUTOSHAPE, MSO_TEXTBOX = 13, 14, 6, 9, 1, 17
MSO_TABLE, MSO_CHART, MSO_SMARTART, MSO_LINKED_PIC = 19, 3, 24, 11
MIXED = -2
SIZE_TOL = 1.0          # dung sai cỡ chữ (pt)
TEXT_SIM = 90           # độ giống nội dung tối thiểu (%) để coi là đúng nội dung
MATCH_SIM = 55          # độ giống tối thiểu để ghép 1 khối chữ bài làm với đáp án


def norm(t: str) -> str:
    return re.sub(r"\s+", " ", (t or "").replace("\r", " ").replace("\x0b", " ")).strip().casefold()


def short(t: str, n=32) -> str:
    t = re.sub(r"\s+", " ", (t or "").replace("\r", " ").replace("\x0b", " ")).strip()
    return t if len(t) <= n else t[: n - 1] + "…"


# ---------------------------------------------------------------------------
#  PowerPoint (một tiến trình dùng chung trên máy)
# ---------------------------------------------------------------------------

class PptInstance:
    def __init__(self):
        self.app = None
        self.pid = None
        self.opened = []      # bản trình chiếu do mình mở (chỉ đóng những bản này)

    def start(self):
        pythoncom.CoInitialize()
        app = win32com.client.DispatchEx("PowerPoint.Application")
        try:
            app.DisplayAlerts = 1          # ppAlertsNone
        except Exception:
            pass
        try:
            app.AutomationSecurity = 3     # tắt macro
        except Exception:
            pass
        self.app = app
        try:
            _, self.pid = win32process.GetWindowThreadProcessId(app.HWND)
        except Exception:
            self.pid = _find_pid("POWERPNT.EXE")
        return self

    def alive(self) -> bool:
        try:
            _ = self.app.Presentations.Count
            return True
        except Exception:
            return False

    def open(self, path):
        path = str(Path(path).resolve())
        try:
            # Open(FileName, ReadOnly, Untitled, WithWindow)
            p = self.app.Presentations.Open(path, -1, 0, 0)
        except pywintypes.com_error as e:
            msg = str(e)
            try:
                msg = e.excepinfo[2] or msg
            except Exception:
                pass
            if "password" in msg.lower():
                raise WordError("File có đặt mật khẩu, không thể chấm.")
            raise WordError(f"PowerPoint không mở được file (có thể hỏng hoặc không phải .pptx): {msg}")
        self.opened.append(p)
        return p

    def close_all(self):
        for p in self.opened:
            try:
                p.Close()
            except Exception:
                pass
        self.opened = []

    def quit(self):
        self.close_all()
        try:
            if self.app is not None and self.app.Presentations.Count == 0:
                self.app.Quit()      # chỉ thoát khi không còn bản trình chiếu nào khác đang mở
        except Exception:
            pass
        self.app = None

    def kill(self):
        kill_pid(self.pid)
        self.app = None
        self.opened = []


def _find_pid(image):
    out = subprocess.run(["tasklist", "/FI", f"IMAGENAME eq {image}", "/FO", "CSV", "/NH"],
                         capture_output=True, text=True,
                         creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)).stdout
    for line in out.splitlines():
        parts = [x.strip('"') for x in line.split('","')]
        if len(parts) >= 2 and parts[1].isdigit():
            return int(parts[1])
    return None


# ---------------------------------------------------------------------------
#  Trích xuất
# ---------------------------------------------------------------------------

def _safe(fn, default=None):
    try:
        return fn()
    except Exception:
        return default


def _text_info(sh) -> dict | None:
    if not _safe(lambda: sh.HasTextFrame) or not _safe(lambda: sh.TextFrame.HasText):
        return None
    tr = sh.TextFrame.TextRange
    text = tr.Text
    if not norm(text):
        return None
    # phông/cỡ/đậm chiếm nhiều ký tự nhất (bỏ qua khoảng trắng)
    stats: dict = {}
    try:
        n = tr.Runs().Count
        for i in range(1, min(n, 60) + 1):
            r = tr.Runs(i)
            w = len(re.sub(r"\s", "", r.Text))
            if not w:
                continue
            f = r.Font
            key = (f.Name, round(float(f.Size), 1), f.Bold == -1, f.Italic == -1)
            stats[key] = stats.get(key, 0) + w
    except Exception:
        pass
    if stats:
        name, size, bold, italic = max(stats.items(), key=lambda kv: kv[1])[0]
    else:
        f = tr.Font
        name, size, bold, italic = f.Name, round(float(f.Size), 1), f.Bold == -1, f.Italic == -1
    return {"text": text, "font": name, "size": size, "bold": bool(bold), "italic": bool(italic),
            "name": sh.Name, "left": round(sh.Left), "top": round(sh.Top)}


def _walk(shapes, out):
    for sh in shapes:
        t = _safe(lambda: sh.Type)
        if t == MSO_GROUP:
            _walk(sh.GroupItems, out)
            continue
        ti = _text_info(sh)
        if ti:
            out["texts"].append(ti)
        if t in (MSO_PICTURE, MSO_LINKED_PIC) or (t == MSO_PLACEHOLDER and _safe(lambda: sh.PlaceholderFormat.ContainedType) == MSO_PICTURE):
            out["pictures"] += 1
        elif t == MSO_TABLE or (t == MSO_PLACEHOLDER and _safe(lambda: sh.HasTable)):
            out["tables"] += 1
        elif t == MSO_CHART or _safe(lambda: sh.HasChart) == -1:
            out["charts"] += 1
        elif t == MSO_SMARTART or _safe(lambda: sh.HasSmartArt) == -1:
            out["smartart"] += 1
        elif t in (MSO_AUTOSHAPE, MSO_LINE) and not ti:
            out["drawings"] += 1


def _objects(slide) -> list[dict]:
    """Các đối tượng cấp trên cùng của slide (bỏ placeholder trống) – dùng cho tiêu chí hiệu ứng bắt buộc."""
    out = []
    for sh in slide.Shapes:
        t = _safe(lambda: sh.Type)
        has_txt = bool(_safe(lambda: sh.HasTextFrame and sh.TextFrame.HasText))
        # placeholder trống thì bỏ; placeholder chứa bảng / SmartArt / biểu đồ / ảnh vẫn là đối tượng
        if t == MSO_PLACEHOLDER and not has_txt and not _safe(lambda: sh.HasTable) \
                and _safe(lambda: sh.HasSmartArt) != -1 and _safe(lambda: sh.HasChart) != -1 \
                and _safe(lambda: sh.PlaceholderFormat.ContainedType) != MSO_PICTURE:
            continue
        if has_txt:
            label = f"'{short(sh.TextFrame.TextRange.Text, 28)}'"
        elif t == MSO_TABLE or _safe(lambda: sh.HasTable):
            label = "bảng"
        elif _safe(lambda: sh.HasSmartArt) == -1:
            label = "SmartArt"
        elif _safe(lambda: sh.HasChart) == -1:
            label = "biểu đồ"
        elif t in (MSO_PICTURE, MSO_LINKED_PIC):
            label = "hình ảnh"
        elif t == MSO_LINE:
            label = "đường kẻ"
        else:
            label = "hình vẽ"
        out.append({"id": int(sh.Id), "label": f"{label} ({sh.Name})" if not has_txt else label})
    return out


def _effects(slide) -> list[dict]:
    out = []
    seq = _safe(lambda: slide.TimeLine.MainSequence)
    for i in range(1, (_safe(lambda: seq.Count, 0) or 0) + 1):
        e = seq(i)
        sid = _safe(lambda: int(e.Shape.Id))
        if sid is not None:
            out.append({"shape": sid, "type": int(_safe(lambda: e.EffectType, 0) or 0),
                        "exit": _safe(lambda: e.Exit, 0) == -1})
    return out


def extract_ppt(p) -> dict:
    slides = []
    for s in p.Slides:
        tr = s.SlideShowTransition
        d = {"index": s.SlideIndex, "layout": _safe(lambda: s.CustomLayout.Name, ""),
             "transition": int(_safe(lambda: tr.EntryEffect, 0) or 0),
             "animations": int(_safe(lambda: s.TimeLine.MainSequence.Count, 0) or 0),
             "advance_on_time": _safe(lambda: tr.AdvanceOnTime, 0) == -1,
             "advance_time": float(_safe(lambda: tr.AdvanceTime, 0) or 0),
             "objects": _objects(s), "effects": _effects(s),
             "texts": [], "pictures": 0, "tables": 0, "charts": 0, "smartart": 0, "drawings": 0}
        _walk(s.Shapes, d)
        d["notes"] = ""
        try:
            ph = s.NotesPage.Shapes.Placeholders
            for i in range(1, ph.Count + 1):
                if ph(i).PlaceholderFormat.Type == 2:     # ppPlaceholderBody
                    d["notes"] = ph(i).TextFrame.TextRange.Text
        except Exception:
            pass
        d["all_text"] = " ".join(t["text"] for t in d["texts"])
        slides.append(d)
    return {"slide_count": p.Slides.Count, "design": _safe(lambda: p.SlideMaster.Design.Name, ""),
            "width": round(p.PageSetup.SlideWidth), "height": round(p.PageSetup.SlideHeight), "slides": slides}


# ---------------------------------------------------------------------------
#  Ghép slide / khối chữ theo nội dung
# ---------------------------------------------------------------------------

def _greedy(n_a, n_b, score, threshold):
    pairs = sorted(((score(i, j), i, j) for i in range(n_a) for j in range(n_b)), reverse=True)
    used_a, used_b, out = set(), set(), {}
    for sc, i, j in pairs:
        if sc < threshold or i in used_a or j in used_b:
            continue
        used_a.add(i)
        used_b.add(j)
        out[i] = j
    return out


def match_slides(key, stu):
    ka, sa = key["slides"], stu["slides"]
    n = max(len(ka), len(sa), 1)

    def score(i, j):
        a, b = norm(ka[i]["all_text"]), norm(sa[j]["all_text"])
        pos = 30 * (1 - abs(i - j) / n)
        if a and b:
            return 0.7 * fuzz.token_set_ratio(a, b) + pos
        if not a and not b:          # slide chỉ có hình: ghép theo vị trí
            return 50 + pos
        return pos * 0.5
    return _greedy(len(ka), len(sa), score, 45)


def match_texts(kt, st):
    return _greedy(len(kt), len(st), lambda i, j: fuzz.token_set_ratio(norm(kt[i]["text"]), norm(st[j]["text"])), MATCH_SIM)


# ---------------------------------------------------------------------------
#  Chấm
# ---------------------------------------------------------------------------

def load_overrides(exercise: str) -> dict:
    p = config.CRITERIA_DIR / f"{exercise}.json"
    try:
        return json.loads(p.read_text(encoding="utf-8")) if p.exists() else {}
    except Exception:
        return {}


def _fmt(v):
    return (f"{v:g}" if isinstance(v, float) else str(v)).replace(".", ",")


# ---------------------------------------------------------------------------
#  Tiêu chí bắt buộc cho MỌI bài PowerPoint (không phụ thuộc bản mẫu, giáo viên không bỏ qua được)
# ---------------------------------------------------------------------------
ADVANCE_SECONDS = 5
FLOAT_EFFECTS = {39, 42}       # Float In / Float Out (bay lên / bay xuống) – presetID 42, 47
HARD_ANIM_SLIDES = (1, 2)      # chỉ số (từ 0) của slide 2 và slide 3
HARD_WEIGHT = 2                # trọng số mỗi tiêu chí bắt buộc (ngang 1 nhóm slide)


def _hard_criteria(key, stu, smap, group, unit):
    def stu_slide(i):
        """Slide bài làm ứng với slide i của mẫu (ghép theo nội dung; không ghép được thì theo thứ tự)."""
        j = smap.get(i)
        if j is None and i < len(stu["slides"]):
            j = i
        return (j, stu["slides"][j]) if j is not None else (None, None)

    # 1. Tự động chuyển slide sau 5 giây – mọi slide của bài làm
    g = group("auto_advance", f"Mọi slide tự động chuyển sau {ADVANCE_SECONDS} giây (Transitions › After)", HARD_WEIGHT, hard=True)
    for j, ss in enumerate(stu["slides"]):
        on, sec = ss.get("advance_on_time"), ss.get("advance_time", 0)
        unit(g, bool(on) and abs(sec - ADVANCE_SECONDS) < 0.05,
             f"Slide {j + 1}: " + ("chưa đặt tự động chuyển slide (After)" if not on
                                   else f"tự động chuyển sau {_fmt(round(sec, 2))} giây, yêu cầu {ADVANCE_SECONDS} giây"))
    if not stu["slides"]:
        unit(g, False, "Bài làm không có slide")

    def objects_of(i, label):
        j, ss = stu_slide(i)
        if ss is None:
            return None, None, f"{label}: bài làm không có slide này"
        where = label + (f" (bài làm slide {j + 1})" if j != i else "")
        if not ss.get("objects"):
            return None, None, f"{where}: không có đối tượng nào"
        return ss["objects"], ss.get("effects", []), where

    # 2. Slide 2: mọi đối tượng có hiệu ứng xuất hiện (loại tùy chọn)
    if len(key["slides"]) >= 2:
        g = group("anim_slide2", "Slide 2: mọi đối tượng có hiệu ứng xuất hiện (Entrance, loại tùy chọn)", HARD_WEIGHT, hard=True)
        objs, effs, where = objects_of(1, "Slide 2")
        if objs is None:
            unit(g, False, where)
        else:
            entr = {e["shape"] for e in effs if not e["exit"]}
            for o in objs:
                unit(g, o["id"] in entr, f"{where} – {o['label']}: chưa có hiệu ứng xuất hiện")

    # 3. Slide 3: mọi đối tượng có hiệu ứng xuất hiện Float In và biến mất Float Out
    if len(key["slides"]) >= 3:
        g = group("anim_slide3", "Slide 3: mọi đối tượng có hiệu ứng xuất hiện Float In và biến mất Float Out", HARD_WEIGHT,
                  hard=True)
        objs, effs, where = objects_of(2, "Slide 3")
        if objs is None:
            unit(g, False, where)
        else:
            fin = {e["shape"] for e in effs if not e["exit"] and e["type"] in FLOAT_EFFECTS}
            fout = {e["shape"] for e in effs if e["exit"] and e["type"] in FLOAT_EFFECTS}
            for o in objs:
                unit(g, o["id"] in fin, f"{where} – {o['label']}: chưa có hiệu ứng xuất hiện Float In")
                unit(g, o["id"] in fout, f"{where} – {o['label']}: chưa có hiệu ứng biến mất Float Out")


def grade_extract(key: dict, stu: dict, exercise: str) -> dict:
    ov = load_overrides(exercise)
    gov = ov.get("groups", {})
    groups = []   # {id, description, weight, units, ok, errors}

    def group(gid, desc, weight, hard=False):
        g = {"id": gid, "description": desc, "weight": weight, "units": 0, "ok": 0, "errors": [], "hard": hard}
        groups.append(g)
        return g

    def unit(g, passed, err=None):
        g["units"] += 1
        g["ok"] += bool(passed)
        if not passed and err:
            g["errors"].append(err)

    # 1. Số slide
    g = group("slides", f"Đủ {key['slide_count']} slide", 1)
    unit(g, stu["slide_count"] == key["slide_count"],
         f"Bài làm có {stu['slide_count']} slide, yêu cầu {key['slide_count']}")
    # 2. Mẫu thiết kế
    if key["design"]:
        g = group("design", f"Mẫu thiết kế (theme) {key['design']}", 1)
        unit(g, norm(stu["design"]) == norm(key["design"]),
             f"Mẫu thiết kế '{stu['design']}', yêu cầu '{key['design']}'")

    smap = match_slides(key, stu)
    _hard_criteria(key, stu, smap, group, unit)
    # 3. Từng slide
    for i, ks in enumerate(key["slides"]):
        k = i + 1
        parts = []
        if ks["texts"]:
            parts.append("chữ")
        if ks["pictures"]:
            parts.append(f"{ks['pictures']} hình ảnh")
        if ks["drawings"]:
            parts.append("hình vẽ")
        for kk, label in (("tables", "bảng"), ("charts", "biểu đồ"), ("smartart", "SmartArt")):
            if ks[kk]:
                parts.append(label)
        g = group(f"slide{k}", f"Slide {k}: " + (", ".join(parts) or "nội dung"), 2)
        j = smap.get(i)
        if j is None:
            n_units = max(1, len(ks["texts"]) * 4 + (1 if ks["pictures"] else 0) + (1 if ks["drawings"] else 0))
            g["units"] += n_units
            g["errors"].append(f"Slide {k}: không tìm thấy slide tương ứng trong bài làm")
            continue
        ss = stu["slides"][j]
        where = f"Slide {k}" + (f" (bài làm slide {j + 1})" if j != i else "")
        tmap = match_texts(ks["texts"], ss["texts"])
        for ti, kt in enumerate(ks["texts"]):
            lab = f"{where} – '{short(kt['text'])}'"
            sj = tmap.get(ti)
            if sj is None:
                g["units"] += 4
                g["errors"].append(f"{lab}: thiếu khối chữ này")
                continue
            st = ss["texts"][sj]
            sim = fuzz.ratio(norm(kt["text"]), norm(st["text"]))
            unit(g, sim >= TEXT_SIM, f"{lab}: nội dung chưa đúng (giống {sim:.0f}%)")
            unit(g, (st["font"] or "").casefold() == (kt["font"] or "").casefold(),
                 f"{lab}: phông '{st['font']}', yêu cầu '{kt['font']}'")
            unit(g, abs(st["size"] - kt["size"]) <= SIZE_TOL,
                 f"{lab}: cỡ chữ {_fmt(st['size'])}, yêu cầu {_fmt(kt['size'])}")
            unit(g, st["bold"] == kt["bold"], f"{lab}: {'chưa in đậm' if kt['bold'] else 'không được in đậm'}")
        if ks["pictures"]:
            unit(g, ss["pictures"] >= ks["pictures"], f"{where}: có {ss['pictures']} hình ảnh, yêu cầu {ks['pictures']}")
        if ks["drawings"]:
            unit(g, ss["drawings"] >= ks["drawings"],
                 f"{where}: thiếu hình vẽ/đường kẻ ({ss['drawings']}/{ks['drawings']})")
        for kk, label in (("tables", "bảng"), ("charts", "biểu đồ"), ("smartart", "SmartArt")):
            if ks[kk]:
                unit(g, ss[kk] >= ks[kk], f"{where}: thiếu {label}")

    # 4. Hiệu ứng chuyển slide / hiệu ứng động
    tr = [i for i, s in enumerate(key["slides"]) if s["transition"]]
    if tr:
        g = group("transition", "Hiệu ứng chuyển slide: slide " + ", ".join(str(i + 1) for i in tr), 1)
        exact = gov.get("transition", {}).get("exact", False)
        for i in tr:
            j = smap.get(i)
            got = stu["slides"][j]["transition"] if j is not None else 0
            okk = (got == key["slides"][i]["transition"]) if exact else bool(got)
            unit(g, okk, f"Slide {i + 1}: " + ("chưa có hiệu ứng chuyển slide" if not got else "hiệu ứng chuyển slide khác mẫu"))
    # slide 2, 3 đã có tiêu chí hiệu ứng bắt buộc (chấm từng đối tượng) -> không đếm lại ở đây
    an = [i for i, s in enumerate(key["slides"]) if s["animations"] and i not in HARD_ANIM_SLIDES]
    if an:
        g = group("animation", "Hiệu ứng động: slide " + ", ".join(str(i + 1) for i in an), 1)
        for i in an:
            j = smap.get(i)
            got = stu["slides"][j]["animations"] if j is not None else 0
            need = key["slides"][i]["animations"]
            unit(g, got >= need, f"Slide {i + 1}: có {got} hiệu ứng động, yêu cầu {need}")
    nt = [i for i, s in enumerate(key["slides"]) if norm(s["notes"])]
    if nt:
        g = group("notes", "Ghi chú (notes): slide " + ", ".join(str(i + 1) for i in nt), 1)
        for i in nt:
            j = smap.get(i)
            got = stu["slides"][j]["notes"] if j is not None else ""
            unit(g, fuzz.ratio(norm(got), norm(key["slides"][i]["notes"])) >= 80, f"Slide {i + 1}: ghi chú chưa đúng")

    # Áp tùy chỉnh + tính điểm
    max_score = float(ov.get("max_score", 10))
    items, skipped = [], []
    for g in groups:
        o = gov.get(g["id"], {})
        if o.get("description"):
            g["description"] = o["description"]
        if o.get("skip") and not g["hard"]:            # tiêu chí bắt buộc không bỏ qua được
            skipped.append({"id": g["id"], "description": g["description"]})
            continue
        g["weight"] = float(o.get("points", g["weight"]))
        g["default_weight"] = g["weight"] if "points" not in o else None
        items.append(g)
    total_w = sum(g["weight"] for g in items) or 1
    criteria, errors, score = [], [], 0.0
    for g in items:
        pts = g["weight"] * max_score / total_w
        earned = pts * g["ok"] / g["units"] if g["units"] else pts
        score += earned
        criteria.append({"id": g["id"], "description": g["description"], "points": round(pts, 2), "hard": g["hard"],
                         "earned": round(earned, 2), "passed": g["ok"] == g["units"], "checked": g["units"],
                         "ok": g["ok"], "errors": g["errors"], "weight": g["weight"]})
        errors += g["errors"]
    return {"exercise": exercise, "type": "ppt", "score": round(min(score, max_score), 2), "max_score": max_score,
            "criteria": criteria, "errors": errors, "skipped": skipped,
            "matched_slides": {str(i + 1): j + 1 for i, j in smap.items()}}


def _with_timeout(inst: PptInstance, fn, timeout):
    timed_out = threading.Event()

    def on_timeout():
        timed_out.set()
        inst.kill()

    timer = threading.Timer(timeout, on_timeout)
    timer.start()
    try:
        return fn()
    except Exception:
        if timed_out.is_set():
            raise WordError(f"Quá thời gian {timeout} giây, đã dừng PowerPoint.") from None
        raise
    finally:
        timer.cancel()
        if not timed_out.is_set():
            inst.close_all()


def key_extract(exercise: str, inst: PptInstance) -> dict:
    """Trích xuất đáp án (cache theo mã băm file)."""
    import hashlib
    src = config.src_path(exercise)
    if not src.exists():
        raise FileNotFoundError(f"Chưa có file đáp án {src.name}")
    fp = hashlib.sha1(src.read_bytes()).hexdigest()
    cache = config.DATA_DIR / "cache" / "ppt" / exercise / "key.json"
    if cache.exists():
        try:
            d = json.loads(cache.read_text(encoding="utf-8"))
            # cache cũ (chưa có dữ liệu hiệu ứng/tự chuyển slide) -> trích lại
            if d.get("_fingerprint") == fp and all("objects" in s for s in d["slides"]):
                return d
        except Exception:
            pass
    tmp = config.WORK_DIR / f"{uuid.uuid4().hex}.pptx"
    shutil.copyfile(src, tmp)
    try:
        d = _with_timeout(inst, lambda: extract_ppt(inst.open(tmp)), config.FILE_TIMEOUT)
    finally:
        tmp.unlink(missing_ok=True)
    d["_fingerprint"] = fp
    cache.parent.mkdir(parents=True, exist_ok=True)
    cache.write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
    return d


def grade_ppt(student_path, exercise: str, inst: PptInstance, self_check: bool = False) -> dict:
    t0 = time.time()
    key = key_extract(exercise, inst)
    if self_check:
        stu = key
    else:
        tmp = config.WORK_DIR / f"{uuid.uuid4().hex}.pptx"
        shutil.copyfile(student_path, tmp)
        try:
            stu = _with_timeout(inst, lambda: extract_ppt(inst.open(tmp)), config.FILE_TIMEOUT)
        finally:
            tmp.unlink(missing_ok=True)
    r = grade_extract(key, stu, exercise)
    r["elapsed_s"] = round(time.time() - t0, 2)
    return r
