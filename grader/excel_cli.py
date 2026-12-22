"""
Chấm thử bài Excel từ dòng lệnh.

  python grader/excel_cli.py E03 bai_lam.xlsx          # chấm 1 file
  python grader/excel_cli.py E03 --self                # chấm chính sheet đáp án (phải đạt tối đa)
  python grader/excel_cli.py ALL --self                # tự kiểm tra cả E01..E10
"""
import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import config  # noqa: E402
from excel_grade import ExcelInstance, grade_excel  # noqa: E402


def show(r):
    print(f"Bài {r['exercise']}: {r['score']}/{r['max_score']} điểm  (sheet '{r['student_sheet']}', "
          f"lệch vị trí {r['offset']}, {r['elapsed_s']}s)")
    for c in r["criteria"]:
        mark = "✔" if c["passed"] else "✘"
        fx = "công thức" if c["require_formula"] else "giá trị"
        print(f"  {mark} {c['earned']:>5}/{c['points']:<5} {c['description']}  [{c['ok']}/{c['checked']} ô, "
              f"{fx}{', hàm đáp án: ' + ','.join(c['key_functions']) if c['key_functions'] else ''}]")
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
    exs = sorted(p.stem for p in config.EXCEL_DIR.glob("E*.xlsx")) if a.exercise.upper() == "ALL" else [a.exercise.upper()]
    xl = ExcelInstance().start()
    try:
        for ex in exs:
            path = config.src_path(ex) if a.self else a.file      # bộ kiểm tra / thi nằm ở thư mục riêng
            try:
                r = grade_excel(path, ex, xl, self_check=a.self)
            except Exception as e:
                print(f"{ex}: LỖI {e}")
                if not xl.alive():
                    xl = ExcelInstance().start()
                continue
            if a.json:
                print(json.dumps(r, ensure_ascii=False, indent=2))
            elif len(exs) > 1:
                bad = [c for c in r["criteria"] if not c["passed"]]
                print(f"{ex}: {r['score']}/{r['max_score']}  {len(r['criteria'])} nhóm  lệch={r['offset']}  "
                      f"{r['elapsed_s']}s" + (f"  LỖI: {bad[0]['errors'][:2]}" if bad else ""))
            else:
                show(r)
    finally:
        xl.quit()


if __name__ == "__main__":
    main()
