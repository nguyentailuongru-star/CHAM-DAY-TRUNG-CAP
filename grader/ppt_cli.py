"""
Chấm thử bài PowerPoint từ dòng lệnh.

  python grader/ppt_cli.py PP1 bai_lam.pptx      # chấm 1 file
  python grader/ppt_cli.py PP1 --self            # chấm chính đáp án (phải đạt tối đa)
  python grader/ppt_cli.py ALL --self            # tự kiểm tra mọi bài PPn
"""
import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import config  # noqa: E402
from ppt_grade import PptInstance, grade_ppt  # noqa: E402


def show(r):
    print(f"Bài {r['exercise']}: {r['score']}/{r['max_score']} điểm  (ghép slide {r['matched_slides']}, {r['elapsed_s']}s)")
    for c in r["criteria"]:
        print(f"  {'✔' if c['passed'] else '✘'} {c['earned']:>5}/{c['points']:<5} {c['description']}  [{c['ok']}/{c['checked']}]")
        for e in c["errors"]:
            print(f"        - {e}")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("exercise")
    ap.add_argument("file", nargs="?")
    ap.add_argument("--self", action="store_true")
    ap.add_argument("--json", action="store_true")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    exs = sorted((p.stem.upper() for p in config.PPT_DIR.glob("PP*.pptx")), key=lambda x: int(x[2:])) \
        if a.exercise.upper() == "ALL" else [a.exercise.upper()]
    inst = PptInstance().start()
    try:
        for ex in exs:
            r = grade_ppt(a.file, ex, inst, self_check=a.self)
            if a.json:
                print(json.dumps(r, ensure_ascii=False, indent=2))
            elif len(exs) > 1:
                print(f"{ex}: {r['score']}/{r['max_score']}  {len(r['criteria'])} nhóm  {r['elapsed_s']}s")
            else:
                show(r)
    finally:
        inst.quit()


if __name__ == "__main__":
    main()
