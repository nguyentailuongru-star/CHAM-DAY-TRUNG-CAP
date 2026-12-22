"""
Chấm thử 1 file từ dòng lệnh.

  python grader/grade_cli.py W2 duong_dan/bai_lam.docx          # in kết quả dễ đọc
  python grader/grade_cli.py W2 duong_dan/bai_lam.docx --json   # in JSON
"""
import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from service import grade_file  # noqa: E402
from word_extract import WordInstance  # noqa: E402


def print_result(r: dict):
    print(f"Bài {r['exercise']}: {r['score']}/{r['max_score']} điểm "
          f"(ghép được {r['matched_paragraphs']}/{r['key_paragraphs']} đoạn)")
    for c in r["criteria"]:
        mark = "✔" if c["passed"] else "✘"
        print(f"  {mark} {c['earned']:>5}/{c['points']:<4} {c['description']} ({c['ok']}/{c['checked']})")
        for e in c["errors"]:
            print(f"        - {e}")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("exercise")
    ap.add_argument("file")
    ap.add_argument("--json", action="store_true")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    word = WordInstance().start()
    try:
        r = grade_file(a.exercise.upper(), a.file, word=word)
    finally:
        word.quit()
    if a.json:
        print(json.dumps(r, ensure_ascii=False, indent=2))
    else:
        print_result(r)


if __name__ == "__main__":
    main()
