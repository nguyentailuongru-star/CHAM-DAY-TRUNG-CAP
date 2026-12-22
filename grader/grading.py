"""
Chấm điểm: so khớp đoạn bài làm với đáp án theo nội dung, rồi kiểm tra từng tiêu chí
trong criteria/<Wx>.json.

Định dạng file tiêu chí: xem criteria/README_TIEU_CHI.md
"""
from __future__ import annotations

import json
import re
from pathlib import Path

from rapidfuzz import fuzz

import config

# ---------------------------------------------------------------------------
#  Chuẩn hóa + ghép đoạn
# ---------------------------------------------------------------------------

_DOTS_RE = re.compile(r"[.…]{2,}")
_WS_RE = re.compile(r"\s+")


def norm(text: str) -> str:
    t = text.replace("\x02", "").replace("\t", " ")
    t = _DOTS_RE.sub(" ", t)
    t = _WS_RE.sub(" ", t).strip()
    return t.casefold()


def _content_paras(extract: dict) -> list[dict]:
    return [p for p in extract["paragraphs"] if norm(p["text"])]


def match_paragraphs(student: dict, key: dict, threshold: float = 60) -> dict[int, dict]:
    """Trả về {index đoạn đáp án: đoạn bài làm}. Ghép toàn cục kiểu tham lam theo điểm
    tương đồng; vị trí tương đối chỉ dùng để phân xử khi nội dung giống nhau (vd 'Họ và tên')."""
    kp = _content_paras(key)
    sp = _content_paras(student)
    if not kp or not sp:
        return {}
    kn = [norm(p["text"]) for p in kp]
    sn = [norm(p["text"]) for p in sp]
    pairs = []
    for i, a in enumerate(kn):
        ri = i / max(len(kp) - 1, 1)
        for j, b in enumerate(sn):
            sim = max(fuzz.ratio(a, b), fuzz.token_sort_ratio(a, b))
            if sim < threshold:
                continue
            rj = j / max(len(sp) - 1, 1)
            bonus = 5 * (1 - abs(ri - rj))
            # cùng cột bảng (vd. THƯ KÝ | CHỦ TỌA) -> ưu tiên
            if kp[i].get("table") and sp[j].get("table") and \
                    kp[i]["table"].get("col") == sp[j]["table"].get("col"):
                bonus += 2
            pairs.append((sim + bonus, i, j))
    pairs.sort(reverse=True)
    used_k, used_s, out = set(), set(), {}
    for _, i, j in pairs:
        if i in used_k or j in used_s:
            continue
        used_k.add(i)
        used_s.add(j)
        out[kp[i]["index"]] = sp[j]
    return out


# ---------------------------------------------------------------------------
#  Phạm vi áp dụng
# ---------------------------------------------------------------------------

def label_of(text: str, n: int = 40) -> str:
    t = text.replace("\t", " ").replace("\n", " ").replace("\x02", "")
    t = _DOTS_RE.sub("", t).strip()
    if ":" in t[:n]:                      # "Địa điểm: ..." -> "Địa điểm"
        t = t.split(":", 1)[0].strip() or t
    t = t.rstrip(":").strip()
    return t if len(t) <= n else t[: n - 1] + "…"


def resolve_scope(scope: dict, key: dict) -> list[dict]:
    """Trả về danh sách đoạn ĐÁP ÁN thuộc phạm vi."""
    paras = _content_paras(key)
    out: list[dict] = []
    if "texts" in scope:
        mode = scope.get("match", "startswith")
        take_all = scope.get("all", False)
        for t in scope["texts"]:
            nt = norm(t) if not scope.get("case_sensitive", True) else None
            found = []
            for p in paras:
                txt = p["text"].replace("\x02", "").strip()
                if nt is not None:
                    hay, needle = norm(txt), nt
                else:
                    hay, needle = txt, t
                ok = hay.startswith(needle) if mode == "startswith" else (
                    needle in hay if mode == "contains" else hay == needle)
                if ok:
                    found.append(p)
                    if not take_all:
                        break
            if not found:
                raise ValueError(f"Tiêu chí tham chiếu đoạn '{t}' không có trong file đáp án")
            for p in found:
                q = dict(p)
                q["_label"] = label_of(t) if not take_all else label_of(p["text"])
                out.append(q)
    elif "region" in scope:
        r = scope["region"]
        start = 0
        if r.get("from"):
            start = next((i for i, p in enumerate(paras) if p["text"].strip().startswith(r["from"])), None)
            if start is None:
                raise ValueError(f"Vùng bắt đầu '{r['from']}' không có trong file đáp án")
        end = len(paras)
        if r.get("to"):
            end = next((i for i, p in enumerate(paras)
                        if i >= start and p["text"].strip().startswith(r["to"])), None)
            if end is None:
                raise ValueError(f"Vùng kết thúc '{r['to']}' không có trong file đáp án")
            end += 1
        for p in paras[start:end]:
            q = dict(p)
            q["_label"] = label_of(p["text"])
            out.append(q)
    return out


# ---------------------------------------------------------------------------
#  Kiểm tra thuộc tính
# ---------------------------------------------------------------------------

ALIGN_VI = {"left": "căn trái", "center": "căn giữa", "right": "căn phải", "justify": "căn đều hai bên",
            "distribute": "căn phân bố"}
CHAR_PROPS = {"bold": "in đậm", "italic": "in nghiêng", "underline": "gạch chân"}
PARA_LEN_PROPS = {
    "left_indent_cm": ("thụt lề trái", "cm"), "right_indent_cm": ("thụt lề phải", "cm"),
    "first_line_cm": ("thụt dòng đầu", "cm"), "hanging_cm": ("thụt treo", "cm"),
    "space_before_pt": ("khoảng cách trước đoạn", "pt"), "space_after_pt": ("khoảng cách sau đoạn", "pt"),
}
PT_PER_CM = 28.346456692913385


def fmt(v) -> str:
    if isinstance(v, float):
        s = f"{v:.2f}".rstrip("0").rstrip(".")
        return s.replace(".", ",")
    return str(v)


def _char_values(p: dict, prop: str, part: str | None = None) -> list:
    """Các giá trị (theo ký tự không trắng) của thuộc tính ký tự trong đoạn.
    Bỏ qua ký tự chỉ số trên/dưới khi xét cỡ chữ/phông (Word có thể đổi cỡ)."""
    runs = p.get("runs") or []
    text = p["text"]
    rng = None
    if part:
        m = re.search(part, text)
        if not m:
            return []
        rng = (m.start(), m.end())
    vals = []
    pos = 0
    for r in runs:
        t = r["text"].replace("\x02", "")
        for ch in t:
            if rng is None or rng[0] <= pos < rng[1]:
                if not ch.isspace():
                    vals.append(r[prop])
            pos += 1
    return vals


def _key_value(prop: str, kp: dict):
    if prop in ("bold", "italic", "underline", "font", "size"):
        v = kp[prop]
        return v["dominant"] if isinstance(v, dict) else v
    if prop in ("superscript", "subscript"):
        return [s["text"] for s in kp[prop]]
    if prop == "dot_leader_tab":
        dots = [t["pos_cm"] for t in kp["tab_stops"] if t["leader"] == "dots"]
        return dots[0] if dots else None
    return kp.get(prop)


def check_prop(check: dict, sp: dict, kp: dict, label: str, tol_default: dict) -> list[str]:
    """Trả về danh sách lỗi (rỗng nếu đạt)."""
    prop = check["property"]
    expected = check.get("value", "$key")
    if expected == "$key":
        expected = _key_value(prop, kp)
    part = check.get("part")
    who = f"Dòng '{label}'"
    if part:
        who += f" (phần khớp '{check.get('part_label', part)}')"
    errs: list[str] = []

    if prop in CHAR_PROPS:
        vals = _char_values(sp, prop, part)
        if not vals:
            return [f"{who}: không tìm thấy nội dung để kiểm tra {CHAR_PROPS[prop]}"]
        if prop == "underline":
            vals = [bool(v) for v in vals]
            expected = bool(expected)
        bad = [v for v in vals if v != expected]
        if bad:
            name = CHAR_PROPS[prop]
            if expected:
                errs.append(f"{who}: chưa {name}" + (" toàn bộ" if len(bad) < len(vals) else ""))
            else:
                errs.append(f"{who}: không được {name}")
        return errs

    if prop == "size":
        tol = check.get("tolerance", tol_default["size"])
        vals = [v for v in _char_values(_strip_scripts(sp), "size", part) if isinstance(v, (int, float))]
        bad = [v for v in vals if abs(v - expected) > tol]
        if bad:
            got = max(set(bad), key=bad.count)
            errs.append(f"{who}: cỡ chữ {fmt(float(got))}pt, yêu cầu {fmt(float(expected))}pt")
        return errs

    if prop == "font":
        vals = _char_values(_strip_scripts(sp), "font", part)
        bad = [v for v in vals if str(v).casefold() != str(expected).casefold()]
        if bad:
            got = max(set(bad), key=bad.count)
            errs.append(f"{who}: phông chữ '{got}', yêu cầu '{expected}'")
        return errs

    if prop == "alignment":
        if sp["alignment"] != expected:
            errs.append(f"{who}: đang {ALIGN_VI.get(sp['alignment'], sp['alignment'])}, "
                        f"yêu cầu {ALIGN_VI.get(expected, expected)}")
        return errs

    if prop in PARA_LEN_PROPS:
        name, unit = PARA_LEN_PROPS[prop]
        tol = check.get("tolerance", tol_default["length_cm"] * (PT_PER_CM if unit == "pt" else 1))
        got = sp.get(prop) or 0.0
        if abs(got - (expected or 0.0)) > tol + 1e-9:
            errs.append(f"{who}: {name} {fmt(float(got))}{unit}, yêu cầu {fmt(float(expected or 0))}{unit}")
        return errs

    if prop == "line_spacing":
        got = sp["line_spacing"]
        exp = expected or {}
        if got.get("rule") != exp.get("rule") and not (
                got.get("lines") is not None and exp.get("lines") is not None
                and abs(got["lines"] - exp["lines"]) < 0.01):
            errs.append(f"{who}: giãn dòng {_ls_vi(got)}, yêu cầu {_ls_vi(exp)}")
        elif "value_pt" in exp and abs(got.get("value_pt", 0) - exp["value_pt"]) > 0.5:
            errs.append(f"{who}: giãn dòng {_ls_vi(got)}, yêu cầu {_ls_vi(exp)}")
        return errs

    if prop in ("superscript", "subscript"):
        name = "chỉ số trên" if prop == "superscript" else "chỉ số dưới"
        have = [s["text"] for s in sp[prop]]
        have_joined = "".join(have)
        for e in expected or []:
            if e == "[fn]":
                continue
            if e not in have and e not in have_joined:
                errs.append(f"{who}: '{e}' chưa là {name}")
        return errs

    if prop == "dot_leader_tab":
        return check_dot_leader(sp, expected, check.get("tolerance", tol_default["tab_cm"]), who,
                                check.get("align"))

    if prop == "tab_stop":
        tol = check.get("tolerance", tol_default["tab_cm"])
        exp = expected
        ok = [t for t in sp["tab_stops"] if abs(t["pos_cm"] - exp["pos_cm"]) <= tol]
        if not ok:
            errs.append(f"{who}: thiếu tab tại {fmt(float(exp['pos_cm']))}cm")
        else:
            t = ok[0]
            if exp.get("align") and t["align"] != exp["align"]:
                errs.append(f"{who}: tab tại {fmt(float(exp['pos_cm']))}cm sai kiểu căn")
            if exp.get("leader") and t["leader"] != exp["leader"]:
                errs.append(f"{who}: tab tại {fmt(float(exp['pos_cm']))}cm sai ký tự dẫn")
        return errs

    if prop == "no_hand_dots":
        if sp["hand_dots"]:
            errs.append(f"{who}: có chuỗi dấu chấm gõ tay")
        return errs

    raise ValueError(f"Thuộc tính không hỗ trợ: {prop}")


def _strip_scripts(p: dict) -> dict:
    """Bản sao đoạn với run chỉ số trên/dưới bị thay bằng khoảng trắng (không xét cỡ/phông)."""
    q = dict(p)
    q["runs"] = [r if not (r["superscript"] is True or r["subscript"] is True)
                 else dict(r, text=" " * len(r["text"].replace("\x02", "")))
                 for r in p.get("runs") or []]
    return q


def _ls_vi(ls: dict) -> str:
    r = ls.get("rule")
    if r in ("single", "1.5", "double", "multiple"):
        return f"{fmt(float(ls.get('lines') or 1))} dòng"
    if r == "exactly":
        return f"chính xác {fmt(float(ls.get('value_pt', 0)))}pt"
    if r == "at_least":
        return f"tối thiểu {fmt(float(ls.get('value_pt', 0)))}pt"
    return str(r)


def check_dot_leader(sp: dict, pos: float, tol: float, who: str, align: str | None = None) -> list[str]:
    """Quy tắc đặc biệt: đúng khi có tab stop đúng vị trí với leader dấu chấm,
    có ký tự tab và KHÔNG có dấu chấm gõ tay."""
    errs = []
    p = fmt(float(pos))
    at_pos = [t for t in sp["tab_stops"] if abs(t["pos_cm"] - pos) <= tol]
    dotted = [t for t in sp["tab_stops"] if t["leader"] == "dots"]
    if at_pos:
        t = at_pos[0]
        if t["leader"] != "dots":
            errs.append(f"{who}: tab tại {p}cm chưa chọn dấu chấm dẫn (Leader)")
        if align and t["align"] != align:
            errs.append(f"{who}: tab tại {p}cm sai kiểu căn")
    elif dotted:
        errs.append(f"{who}: tab dấu chấm đặt tại {fmt(float(dotted[0]['pos_cm']))}cm, yêu cầu {p}cm")
    else:
        errs.append(f"{who}: thiếu tab dấu chấm tại {p}cm")
    if not sp["has_tab"]:
        errs.append(f"{who}: chưa gõ phím Tab để tạo dấu chấm dẫn")
    if sp["hand_dots"]:
        errs.append(f"{who}: dùng dấu chấm gõ tay thay cho tab dấu chấm")
    return errs


# ---------------------------------------------------------------------------
#  Kiểm tra cấp tài liệu
# ---------------------------------------------------------------------------

PAGE_VI = {"paper": "khổ giấy", "orientation": "hướng giấy", "margin_top_cm": "lề trên",
           "margin_bottom_cm": "lề dưới", "margin_left_cm": "lề trái", "margin_right_cm": "lề phải",
           "columns": "số cột"}
ORIENT_VI = {"portrait": "dọc", "landscape": "ngang"}


def check_document(check: dict, student: dict, key: dict, tol_default: dict) -> list[str]:
    prop = check["property"]
    if prop.startswith("page."):
        f = prop[5:]
        sec = check.get("section", 1) - 1
        got = student["page_setup"][sec][f] if sec < len(student["page_setup"]) else None
        exp = check.get("value", "$key")
        if exp == "$key":
            exp = key["page_setup"][sec][f]
        name = PAGE_VI.get(f, f)
        if isinstance(exp, (int, float)) and isinstance(got, (int, float)) and f.endswith("_cm"):
            if abs(got - exp) > check.get("tolerance", tol_default["length_cm"]):
                return [f"Trang: {name} {fmt(float(got))}cm, yêu cầu {fmt(float(exp))}cm"]
        elif got != exp:
            return [f"Trang: {name} {ORIENT_VI.get(got, got)}, yêu cầu {ORIENT_VI.get(exp, exp)}"]
        return []
    if prop == "table.count":
        exp = check.get("value", "$key")
        exp = len(key["tables"]) if exp == "$key" else exp
        if len(student["tables"]) < exp:
            return [f"Bài làm có {len(student['tables'])} bảng, yêu cầu {exp} bảng"]
        return []
    raise ValueError(f"Thuộc tính tài liệu không hỗ trợ: {prop}")


# ---------------------------------------------------------------------------
#  Chấm
# ---------------------------------------------------------------------------

def word_settings() -> dict | None:
    """Thông số chấm chung cho mọi bài Word, giáo viên đặt ở Cài đặt (data/access.json -> "word_grading"):
    {max_score, match_threshold, size, length_cm, tab_cm}. None nếu chưa đặt (dùng giá trị trong file tiêu chí)."""
    try:
        w = json.loads((config.DATA_DIR / "access.json").read_text(encoding="utf-8")).get("word_grading")
        return w if isinstance(w, dict) else None
    except Exception:
        return None


def apply_word_settings(criteria: dict) -> dict:
    """Áp thông số chung (thang điểm, ngưỡng ghép dòng, dung sai) lên tiêu chí của 1 bài."""
    w = word_settings()
    if not w:
        return criteria
    c = dict(criteria)
    num = lambda k: isinstance(w.get(k), (int, float)) and not isinstance(w.get(k), bool)  # noqa: E731
    if num("max_score") and w["max_score"] > 0:
        c["max_score"] = w["max_score"]
    if num("match_threshold"):
        c["match_threshold"] = w["match_threshold"]
    tol = dict(c.get("tolerance") or {})
    for k in ("size", "length_cm", "tab_cm"):
        if num(k) and w[k] >= 0:
            tol[k] = w[k]
    c["tolerance"] = tol
    return c


def grade(student: dict, key: dict, criteria: dict) -> dict:
    criteria = apply_word_settings(criteria)
    tol = {"size": config.TOL_FONT_SIZE_PT, "length_cm": config.TOL_LENGTH_CM, "tab_cm": config.TOL_TAB_CM}
    tol.update(criteria.get("tolerance", {}))
    mapping = match_paragraphs(student, key, criteria.get("match_threshold", 60))

    results, all_errors = [], []
    total = earned_total = 0.0
    for c in criteria["criteria"]:
        pts = float(c.get("points", 1))
        total += pts
        scope = c.get("scope", {})
        errors: list[str] = []
        units = passed = 0
        if scope.get("document"):
            for ch in c["checks"]:
                units += 1
                e = check_document(ch, student, key, tol)
                passed += not e
                errors += e
        else:
            for kp in resolve_scope(scope, key):
                label = kp["_label"]
                checks = [ch for ch in c["checks"] if "only" not in ch or label in ch["only"]]
                if not checks:
                    continue
                sp = mapping.get(kp["index"])
                if sp is None:
                    units += len(checks)
                    errors.append(f"Không tìm thấy dòng '{label}' trong bài làm")
                    continue
                for ch in checks:
                    units += 1
                    e = check_prop(ch, sp, kp, label, tol)
                    passed += not e
                    errors += e
        if c.get("scoring", "proportional") == "all_or_nothing":
            got = pts if units and passed == units else 0.0
        else:
            got = pts * passed / units if units else 0.0
        got = round(got, 2)
        earned_total += got
        results.append({"id": c.get("id"), "description": c.get("description", ""), "points": pts,
                        "earned": got, "passed": passed == units, "checked": units, "ok": passed,
                        "errors": errors})
        all_errors += errors

    max_score = float(criteria.get("max_score", total))
    score = earned_total * max_score / total if total else 0.0
    return {
        "exercise": criteria.get("exercise"),
        "score": round(score, 2),
        "max_score": max_score,
        "criteria": results,
        "errors": all_errors,
        "matched_paragraphs": len(mapping),
        "key_paragraphs": len(_content_paras(key)),
    }


def load_criteria(exercise: str) -> dict:
    p = config.CRITERIA_DIR / f"{exercise}.json"
    if not p.exists():
        raise FileNotFoundError(f"Chưa có file tiêu chí {p.name}")
    return json.loads(p.read_text(encoding="utf-8"))
