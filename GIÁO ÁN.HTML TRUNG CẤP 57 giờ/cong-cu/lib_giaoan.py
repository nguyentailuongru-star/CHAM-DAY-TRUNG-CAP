# -*- coding: utf-8 -*-
"""Sinh giáo án .docx cho môn Tin học trung cấp.
Ghi chú người dạy (lời dẫn, câu hỏi, thời lượng) nằm ở đây, KHÔNG nằm trong HTML; số slide khớp với HTML."""
from cau_hinh import PHAN_BO, PHUT_LT, PHUT_TH, MA_MON
from lib_docx import new_doc, title, h, p, bullets, table, save


def lt_rows(slides, groups):
    """Tiến trình một giờ lý thuyết lấy thời gian từ phút của từng slide.
    groups = [(slide_từ, slide_đến, hoạt động GV, hoạt động HV, sản phẩm)], số slide đếm từ 1 như trên thanh điều hướng.
    Thời gian tính lại từ 0 ở slide đầu của nhóm đầu tiên."""
    t0 = None
    out = []
    for a, b, gv, hv, sp in groups:
        m = sum(slides[k - 1].minutes or 0 for k in range(a, b + 1))
        start = sum(slides[k - 1].minutes or 0 for k in range(groups[0][0], a))
        out.append([f"{start}–{start + m}'", f"{gv} (slide {a}–{b})" if a != b else f"{gv} (slide {a})", hv, sp])
    return out


def phut_lt(slides, a, b):
    return sum(slides[k - 1].minutes or 0 for k in range(a, b + 1))


def giao_an(path, so, ten, muc_tieu, chuan_bi, buoi, slides, tu_hoc, ghi_chu=None, file_html="", danh_gia=None):
    """muc_tieu: dict {"Kiến thức": [...], "Kỹ năng": [...], "Năng lực tự chủ và trách nhiệm": [...]};
    buoi: list of (tên buổi, [[thời gian, GV, HV, sản phẩm]]); slides: list Slide (lấy minutes/say/ask)."""
    lt, th, btl, kt = PHAN_BO[so]
    d = new_doc(landscape=True)
    title(d, f"GIÁO ÁN CHƯƠNG {so}. {ten.upper()}",
          f"Môn Tin học ({MA_MON}) – trình độ trung cấp – 57 giờ · Khoa 2 · 1 giờ LT = {PHUT_LT} phút, 1 giờ TH/BTL/KT = {PHUT_TH} phút")
    h(d, "1. Thông tin chung")
    table(d, ["Lý thuyết", "Thực hành", "Bài tập lớn", "Kiểm tra", "Tổng"], [[lt, th, btl, kt, lt + th + btl + kt]])
    p(d, "Đối tượng: học viên trung cấp ngành PCCC và CNCH. Địa điểm: phòng máy tính (máy chiếu, mạng LAN, Internet). "
         "Giáo trình: Cục Đào tạo (2026), Giáo trình Tin học dùng cho đào tạo trình độ trung cấp trong CAND.")
    if file_html:
        p(d, f"Bài giảng trình chiếu: **{file_html}** (mở bằng trình duyệt; phím → / ← chuyển slide, phím F toàn màn hình). "
             "Số slide trong giáo án khớp số trên thanh điều hướng.")
    h(d, "2. Mục tiêu")
    for k, v in muc_tieu.items():
        p(d, f"**{k}**")
        bullets(d, v)
    h(d, "3. Chuẩn bị")
    bullets(d, chuan_bi)
    h(d, "4. Tiến trình dạy học")
    p(d, "Mỗi buổi gồm: ổn định lớp, kiểm tra bài cũ (nếu có) → nội dung mới → củng cố → giao nhiệm vụ. "
         "Thời gian ghi trong bảng là gợi ý, giáo viên điều chỉnh theo lớp.")
    for ten_buoi, rows in buoi:
        h(d, ten_buoi, 2)
        table(d, ["Thời gian", "Hoạt động của giáo viên", "Hoạt động của học viên", "Sản phẩm"], rows, widths=[2.4, 10.7, 8, 4.6], size=10.5)
    sec = 5
    if slides:
        h(d, f"{sec}. Ghi chú người dạy theo từng slide")
        p(d, f"Lời dẫn là gợi ý. Mỗi giờ lý thuyết {PHUT_LT} phút.")
        rows, tong = [], 0
        for k, s in enumerate(slides, 1):
            tong += s.minutes or 0
            rows.append([str(k), s.title.replace("**", ""), f"{s.minutes}'" if s.minutes else "–", s.say or "", s.ask or ""])
        table(d, ["Slide", "Tiêu đề", "Phút", "Lời dẫn", "Câu hỏi cho học viên"], rows, widths=[1.3, 5.2, 1.3, 11.5, 6.4], size=10)
        p(d, f"Tổng thời lượng theo slide: **{tong} phút** ({lt} giờ lý thuyết × {PHUT_LT} phút = {lt * PHUT_LT} phút).")
        sec += 1
    if danh_gia:
        h(d, f"{sec}. Kiểm tra, đánh giá")
        bullets(d, danh_gia)
        sec += 1
    h(d, f"{sec}. Hướng dẫn tự học, chuẩn bị bài sau")
    bullets(d, tu_hoc)
    sec += 1
    if ghi_chu:
        h(d, f"{sec}. Lưu ý")
        bullets(d, ghi_chu)
        sec += 1
    h(d, f"{sec}. Rút kinh nghiệm sau giờ dạy")
    for _ in range(4):
        p(d, "……………………………………………………………………………………………………………………………………………………………………")
    p(d, "\n**Ngày …… tháng …… năm 20……**                                                            **GIÁO VIÊN SOẠN**")
    save(d, path)
    return sum(s.minutes or 0 for s in slides)
