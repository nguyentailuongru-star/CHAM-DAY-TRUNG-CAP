"""
Trích xuất định dạng 1 file .docx và in JSON.

  python grader/extract_cli.py data/MS_word/Thuc_hanh_Word/W2.docx               # in JSON đầy đủ
  python grader/extract_cli.py data/MS_word/Thuc_hanh_Word/W2.docx -o out.json   # ghi ra file
  python grader/extract_cli.py data/MS_word/Thuc_hanh_Word/W2.docx --summary     # bảng tóm tắt dễ đọc
"""
from __future__ import annotations

import argparse
import json
import shutil
import sys
import threading
import uuid
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import config  # noqa: E402
from word_extract import WordInstance, WordError, extract_document  # noqa: E402


def extract_file(src: str | Path, word: WordInstance | None = None, timeout: int | None = None,
                 include_runs=True) -> dict:
    """Sao chép file vào WORK_DIR, mở bằng Word, trích xuất, đóng, xóa file tạm.
    Nếu quá timeout -> kill WINWORD.EXE của instance này và báo lỗi."""
    timeout = timeout or config.FILE_TIMEOUT
    own = word is None
    word = word or WordInstance().start()
    tmp = config.WORK_DIR / f"{uuid.uuid4().hex}.docx"
    shutil.copyfile(src, tmp)
    timed_out = threading.Event()

    def on_timeout():
        timed_out.set()
        word.kill()

    timer = threading.Timer(timeout, on_timeout)
    timer.start()
    doc = None
    try:
        doc, pv = word.open(tmp)
        data = extract_document(doc, include_runs=include_runs, docx_path=tmp)
        data["file"] = Path(src).name
        data["protected_view"] = pv
        return data
    except Exception as e:
        if timed_out.is_set():
            raise WordError(f"Quá thời gian {timeout} giây, đã dừng Word.") from None
        raise
    finally:
        timer.cancel()
        if doc is not None and not timed_out.is_set():
            try:
                doc.Close(0)
            except Exception:
                pass
        if own and not timed_out.is_set():
            word.quit()
        try:
            tmp.unlink(missing_ok=True)
        except Exception:
            pass


def print_summary(d: dict):
    def b(v):
        if isinstance(v, dict):
            return "~" + str(v.get("dominant"))[:1]
        return {True: "B", False: "-"}.get(v, str(v))

    print(f"File: {d['file']}  | Trang: {d['pages']}  | Protected View: {d.get('protected_view')}"
          f"  | {d['elapsed_s']}s")
    for ps in d["page_setup"]:
        print(f"Section {ps['section']}: {ps['paper']} {ps['orientation']} "
              f"lề T{ps['margin_top_cm']} D{ps['margin_bottom_cm']} "
              f"Tr{ps['margin_left_cm']} P{ps['margin_right_cm']} cm, cột={ps['columns']}")
    for t in d["tables"]:
        print(f"Bảng {t['index']}: {t['rows']}x{t['cols']} merge={t['has_merge']} "
              f"viền={'có' if t['borders_visible'] else 'ẩn'} {t['borders']}")
    print("-" * 120)
    for p in d["paragraphs"]:
        if not p["text"].strip() and not p["tab_stops"]:
            continue
        size = p["size"] if not isinstance(p["size"], dict) else f"~{p['size']['dominant']}"
        font = p["font"] if not isinstance(p["font"], dict) else f"~{p['font']['dominant']}"
        flags = (("B" if p["bold"] is True else "b" if isinstance(p["bold"], dict) else "-")
                 + ("I" if p["italic"] is True else "i" if isinstance(p["italic"], dict) else "-")
                 + ("U" if p["underline"] not in (0, None) and not isinstance(p["underline"], dict)
                    else "u" if isinstance(p["underline"], dict) else "-"))
        tabs = ",".join(f"{t['pos_cm']}{t['align'][0]}{'.' if t['leader'] == 'dots' else ''}"
                        for t in p["tab_stops"])
        sup = ",".join(s["text"] for s in p["superscript"])
        loc = f"T{p['table']['index']}r{p['table'].get('row')}c{p['table'].get('col')}" if p["in_table"] else ""
        txt = p["text"].replace("\t", "→")[:48]
        print(f"{p['index']:>3} p{p['page']} {loc:<8} {font[:16]:<16} {str(size):<5} {flags} "
              f"{p['alignment'][:6]:<6} L{p['left_indent_cm']} 1st{p['first_line_cm']} "
              f"sb{p['space_before_pt']} sa{p['space_after_pt']} "
              f"tab[{tabs}]{' TAB' if p['has_tab'] else ''}{' DOTS' if p['hand_dots'] else ''}"
              f"{' sup[' + sup + ']' if sup else ''} | {txt}")
    if d["headers_footers"]:
        print("-" * 120)
        for h in d["headers_footers"]:
            print(f"{h['type']}/{h['kind']} (sec {h['section']}): {h['text'][:80]!r} "
                  f"số trang={h['has_page_number']}")
    if d["footnotes"]:
        print("Footnotes:", [(f["mark"], f["text"][:40]) for f in d["footnotes"]])
    if d["shapes"]:
        print("Shapes:", d["shapes"])


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("file")
    ap.add_argument("-o", "--output")
    ap.add_argument("--summary", action="store_true")
    ap.add_argument("--no-runs", action="store_true")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    try:
        data = extract_file(a.file, include_runs=not a.no_runs)
    except WordError as e:
        print(json.dumps({"error": str(e)}, ensure_ascii=False))
        sys.exit(2)
    js = json.dumps(data, ensure_ascii=False, indent=2)
    if a.output:
        Path(a.output).write_text(js, encoding="utf-8")
        print(f"Đã ghi {a.output}")
    if a.summary:
        print_summary(data)
    elif not a.output:
        print(js)


if __name__ == "__main__":
    main()
