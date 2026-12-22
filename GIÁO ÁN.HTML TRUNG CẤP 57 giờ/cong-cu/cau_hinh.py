# -*- coding: utf-8 -*-
"""Cấu hình chung của bộ giáo án môn Tin học – trình độ trung cấp (57 giờ, 2 tín chỉ).

Nguồn: Trung cấp-CTMH Tin học 2026 (Dự thảo).docx (mã môn TC.K2.01TH) và GIÁO TRÌNH TRUNG CẤP.docx.
Mọi script trong cong-cu/ đọc số giờ và quy đổi phút ở đây; sửa một chỗ là đồng bộ toàn bộ.
"""
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]

# Quy đổi giờ học ra phút. [CẦN GV XÁC NHẬN]
# Đề xuất theo cách tính tín chỉ của chương trình trung cấp: 1 giờ lý thuyết = 45 phút;
# 1 giờ thực hành / bài tập lớn / kiểm tra = 60 phút. Nếu Học viện quy định khác, sửa hai số dưới đây
# rồi chạy lại cong-cu/chay_tat_ca.py (thời gian trong phiếu và giáo án tự co giãn theo).
PHUT_LT = 45
PHUT_TH = 60

MON = "Tin học"
MA_MON = "TC.K2.01TH"
TRINH_DO = "trình độ trung cấp, ngành PCCC và CNCH"
DON_VI = "Khoa 2"
NHAN_BIA = "TIN HỌC · TRUNG CẤP PCCC &amp; CNCH"

# Phân bổ thời gian đúng theo mục III.1 của chương trình môn học
#        LT  TH  BTL KT
PHAN_BO = {
    1: (1, 3, 2, 0),
    2: (2, 4, 2, 0),
    3: (2, 4, 5, 2),
    4: (2, 4, 2, 0),
    5: (2, 11, 7, 2),
}
TONG = tuple(sum(v[i] for v in PHAN_BO.values()) for i in range(4))
assert TONG == (9, 26, 18, 4), TONG
assert sum(sum(v) for v in PHAN_BO.values()) == 57

TEN_CHUONG = {
    1: "Nhận thức chung về năng lực số và chuyển đổi số",
    2: "Khai thác dữ liệu, thông tin và giao tiếp, hợp tác trong môi trường số",
    3: "Sáng tạo nội dung số và giải quyết vấn đề trong môi trường số",
    4: "Ứng dụng trí tuệ nhân tạo và bảo đảm an toàn thông tin",
    5: "Tin học văn phòng cơ bản",
}

XN = '<span class="gd">[CẦN GV XÁC NHẬN]</span>'


def gio_txt(gio, loai="TH"):
    """'2 giờ (120 phút)'"""
    ph = gio * (PHUT_LT if loai == "LT" else PHUT_TH)
    return f"{gio:g} giờ ({ph:g} phút)"


def phan_bo_txt(n):
    lt, th, btl, kt = PHAN_BO[n]
    parts = [f"LT {lt}", f"TH {th}", f"BTL {btl}"] + ([f"KT {kt}"] if kt else [])
    return " · ".join(parts) + f" · tổng {lt + th + btl + kt} giờ"


def chia_phut(tong, weights):
    """Chia tổng số phút theo trọng số, làm tròn bội số 5, tổng đúng bằng `tong`."""
    s = sum(weights)
    raw = [tong * w / s for w in weights]
    out = [max(5, int(round(x / 5.0)) * 5) for x in raw]
    out[-1] += tong - sum(out)
    return out


def tg(gio, parts):
    """Chuỗi phân bổ thời gian cho phiếu: parts = [(nhãn, trọng số)]."""
    ph = chia_phut(gio * PHUT_TH, [w for _, w in parts])
    return " · ".join(f"{n} {m} phút" for (n, _), m in zip(parts, ph)) + "."


def moc(gio, rows, loai="TH"):
    """Dòng tiến trình cho giáo án: rows = [(trọng số, GV, HV, sản phẩm)] -> [["0–10'", GV, HV, SP], ...]"""
    tong = gio * (PHUT_LT if loai == "LT" else PHUT_TH)
    ph = chia_phut(tong, [r[0] for r in rows])
    out, t = [], 0
    for (w, gv, hv, sp), m in zip(rows, ph):
        out.append([f"{t}–{t + m}'", gv, hv, sp])
        t += m
    return out
