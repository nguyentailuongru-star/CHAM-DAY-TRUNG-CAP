"""
Sinh file tiêu chí NHÁP từ file đáp án, để giáo viên chỉnh lại trọng số / bỏ bớt.

  python grader/make_criteria.py W3            -> criteria/W3.draft.json
  python grader/make_criteria.py W3 --final    -> criteria/W3.json (không ghi đè nếu đã có, trừ khi --force)

Cách sinh:
- 1 tiêu chí "Trang": khổ giấy, hướng, 4 lề.
- Với mỗi đoạn có nội dung trong đáp án: kiểm phông, cỡ chữ, đậm, nghiêng, căn lề
  (giá trị "$key" = lấy theo đáp án), thêm thụt lề/khoảng cách nếu khác 0,
  tab dấu chấm nếu có, chỉ số trên/dưới nếu có.
- Điểm chia đều để tổng = 10.
"""
import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import config  # noqa: E402
from grading import label_of, norm  # noqa: E402
from service import key_extract  # noqa: E402
from word_extract import WordInstance  # noqa: E402


def draft(exercise: str, key: dict) -> dict:
    criteria = [{
        "id": "page_setup",
        "description": "Định dạng trang (khổ giấy, hướng, lề)",
        "points": 1,
        "scope": {"document": True},
        "checks": [{"property": f"page.{f}", "value": "$key"} for f in
                   ("paper", "orientation", "margin_top_cm", "margin_bottom_cm",
                    "margin_left_cm", "margin_right_cm")],
    }]
    content = [p for p in key["paragraphs"] if norm(p["text"])]
    clean = lambda p: p["text"].replace("\x02", "").strip()  # noqa: E731
    texts = [clean(p) for p in content]

    def scope_for(t: str) -> dict:
        """Tiền tố ngắn nhất (≥40 ký tự hoặc tới dấu Tab) chỉ khớp các đoạn giống hệt t."""
        head = t.split("\t")[0].rstrip(". …") or t
        for c in [head[:n] for n in range(40, len(head) + 20, 20)] + [t]:
            if all(u == t or not u.startswith(c) for u in texts):
                return {"texts": [c]}
        return {"texts": [t], "match": "exact"}

    groups: dict[str, list[dict]] = {}       # gộp các đoạn có nội dung giống hệt nhau
    for p in content:
        groups.setdefault(clean(p), []).append(p)

    for text, plist in groups.items():
        p = plist[0]
        checks = [{"property": k, "value": "$key"} for k in ("font", "size", "bold", "italic")]
        checks.append({"property": "alignment", "value": "$key"})
        for k in ("left_indent_cm", "first_line_cm", "hanging_cm", "space_before_pt", "space_after_pt"):
            if p.get(k):
                checks.append({"property": k, "value": "$key"})
        dots = [t for t in p["tab_stops"] if t["leader"] == "dots"]
        if dots and p["has_tab"] and not p["hand_dots"]:
            checks.append({"property": "dot_leader_tab", "value": dots[0]["pos_cm"]})
        elif p["tab_stops"] and p["has_tab"]:
            checks.append({"property": "tab_stop", "value": p["tab_stops"][0]})
        if p["superscript"]:
            checks.append({"property": "superscript", "value": "$key"})
        if p["subscript"]:
            checks.append({"property": "subscript", "value": "$key"})
        scope = scope_for(text)
        if len(plist) > 1:   # văn bản trùng (vd. 'Họ và tên' 2 lần) -> áp cho tất cả
            scope["all"] = True
        criteria.append({"id": f"p{p['index']}", "description": f"Định dạng dòng '{label_of(p['text'])}'",
                         "points": 1, "scope": scope, "checks": checks})
    each = round(10 / len(criteria), 2)
    for c in criteria:
        c["points"] = each
    return {"exercise": exercise, "title": "", "max_score": 10, "match_threshold": 60,
            "tolerance": {"size": config.TOL_FONT_SIZE_PT, "length_cm": config.TOL_LENGTH_CM,
                          "tab_cm": config.TOL_TAB_CM},
            "criteria": criteria}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("exercise")
    ap.add_argument("--final", action="store_true")
    ap.add_argument("--force", action="store_true")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    ex = a.exercise.upper()
    w = WordInstance().start()
    try:
        key = key_extract(ex, w)
    finally:
        w.quit()
    d = draft(ex, key)
    out = config.CRITERIA_DIR / (f"{ex}.json" if a.final else f"{ex}.draft.json")
    if out.exists() and a.final and not a.force:
        print(f"{out.name} đã tồn tại – dùng --force để ghi đè.")
        sys.exit(1)
    out.write_text(json.dumps(d, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Đã ghi {out} ({len(d['criteria'])} tiêu chí)")


if __name__ == "__main__":
    main()
