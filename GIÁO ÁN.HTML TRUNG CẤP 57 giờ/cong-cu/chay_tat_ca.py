# -*- coding: utf-8 -*-
"""Sinh lại toàn bộ bộ giáo án trung cấp: 5 chương, đề kiểm tra/thi, index.html.
Cách chạy (từ thư mục cong-cu):   python chay_tat_ca.py            -> chỉ sinh tệp
                                  python chay_tat_ca.py --kiem-tra -> sinh tệp rồi kiểm tra slide (1366×768, 1920×1080) và phiếu (≤ 2 trang A4)
                                  python chay_tat_ca.py --cham-office [--kiem-tra] -> xuất thêm gói cho nền tảng chấm CHAM-OFFICE
                                      (gen_cham_office.py; cần Office 2013; với --kiem-tra tự chấm mọi đáp án phải đạt tối đa)
Lưu ý: sinh lại sẽ GHI ĐÈ các tệp đã sửa tay (kể cả sửa bằng editor.php). Sửa nội dung lâu dài thì sửa trong gen_chX.py."""
import os
import subprocess
import tempfile
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
env = dict(os.environ, PYTHONIOENCODING="utf-8")
BUOC = ["gen_ch1.py", "gen_ch2.py", "gen_ch3.py", "gen_ch4.py", "gen_ch5.py", "gen_kiem_tra.py", "gen_index.py"]

loi = 0
for s in BUOC:
    r = subprocess.run([sys.executable, str(HERE / s)], cwd=HERE, env=env, capture_output=True, text=True, encoding="utf-8")
    print(f"[{'OK ' if r.returncode == 0 else 'LỖI'}] {s}: {(r.stdout.strip().splitlines() or [''])[-1]}")
    if r.returncode:
        print(r.stderr[-2000:])
        loi += 1

if "--kiem-tra" in sys.argv and not loi:
    out = Path(tempfile.gettempdir()) / "kiem_tra_giao_an_TC"
    decks = [str(p) for p in sorted(ROOT.glob("chuong-*/bai-giang/Chuong_*.html"))]
    phieus = [str(p) for p in sorted(ROOT.glob("chuong-*/thuc-hanh/*.html"))]
    for mode, files in (("deck", decks), ("phieu", phieus)):
        r = subprocess.run([sys.executable, str(HERE / "kiem_tra_html.py"), mode, str(out / mode), *files, "--no-shots"],
                           cwd=ROOT, env=env, capture_output=True, text=True, encoding="utf-8")
        print("\n".join(x for x in r.stdout.splitlines() if x.strip()))
    print(f"(Ảnh kiểm tra phiếu lưu ở {out}.)")

if "--cham-office" in sys.argv and not loi:
    r = subprocess.run([sys.executable, str(HERE / "gen_cham_office.py")] + (["--kiem-tra"] if "--kiem-tra" in sys.argv else []),
                       cwd=HERE, env=env, capture_output=True, text=True, encoding="utf-8")
    print("\n".join(x for x in r.stdout.splitlines() if x.strip()))
    if r.returncode:
        print(r.stderr[-2000:])
        loi += 1
sys.exit(1 if loi else 0)
