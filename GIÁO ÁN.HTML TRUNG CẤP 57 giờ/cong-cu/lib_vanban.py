# -*- coding: utf-8 -*-
"""Văn bản hành chính mẫu trình bày theo thể thức Nghị định 30/2020/NĐ-CP (dữ liệu GIẢ ĐỊNH).
Dùng chung: gen_ch5.py (TH 5.2), gen_kiem_tra.py (tệp thô KTĐK2, đề thi), gen_cham_office.py (đáp án chấm tự động)."""
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from lib_docx import _field

# TH 5.1 – văn bản thô (giả định) cần định dạng
VB_THO_51 = [
    "MỘT SỐ BIỆN PHÁP PHÒNG CHÁY TRONG GIA ĐÌNH",
    "(Tài liệu tuyên truyền – nội dung giả định dùng để luyện tập soạn thảo)",
    "Cháy nổ trong khu dân cư thường bắt nguồn từ những thói quen nhỏ hằng ngày như để bếp đun không người trông coi, sạc thiết bị điện qua đêm hay sử dụng ổ cắm quá tải. Mỗi gia đình cần chủ động thực hiện các biện pháp phòng ngừa đơn giản nhưng hiệu quả.",
    "Thứ nhất, sử dụng điện an toàn. Không cắm nhiều thiết bị công suất lớn vào cùng một ổ cắm; thay thế dây dẫn, ổ cắm đã cũ, nứt vỡ; ngắt điện các thiết bị không sử dụng khi ra khỏi nhà.",
    "Thứ hai, sạc xe điện và thiết bị đúng cách. Dùng bộ sạc đúng loại; không sạc qua đêm khi không có người trông; bố trí nơi sạc thông thoáng, xa vật dễ cháy.",
    "Thứ ba, sắp xếp đồ đạc gọn gàng. Không để vật dễ cháy gần bếp, nguồn nhiệt; giữ lối đi, cầu thang thông thoáng để thoát nạn khi cần.",
    "Thứ tư, trang bị phương tiện và kỹ năng. Mỗi gia đình nên có bình chữa cháy xách tay đặt ở nơi dễ lấy; các thành viên biết cách sử dụng và biết gọi số 114 khi có sự cố.",
    "Bảng dưới đây (dữ liệu giả định) tổng hợp kết quả tự kiểm tra của 5 hộ gia đình trong tổ dân phố. Hãy chuyển đoạn dữ liệu (các cột cách nhau bằng phím Tab) thành bảng và định dạng theo yêu cầu của phiếu.",
    "STT\tHộ gia đình\tCó bình chữa cháy\tỔ cắm an toàn\tLối thoát thông thoáng\tGhi chú",
    "1\tHộ số 01\tCó\tCó\tCó\tĐạt",
    "2\tHộ số 02\tKhông\tCó\tCó\tCần trang bị bình",
    "3\tHộ số 03\tCó\tKhông\tCó\tThay ổ cắm cũ",
    "4\tHộ số 04\tCó\tCó\tKhông\tDọn lối đi cầu thang",
    "5\tHộ số 05\tKhông\tKhông\tCó\tNhắc nhở, kiểm tra lại",
    "Phòng cháy là việc của mỗi người, mỗi nhà. Hãy kiểm tra ngôi nhà của mình ngay hôm nay.",
]

KH_TH52 = {
    "cq_chu_quan": "UBND THÀNH PHỐ X", "cq": "ỦY BAN NHÂN DÂN PHƯỜNG Y", "so": "Số: 15/KH-UBND", "dia_danh": "Phường Y, ngày 05 tháng 3 năm 2026",
    "loai": "KẾ HOẠCH", "trich_yeu": "Tuyên truyền, hướng dẫn kỹ năng phòng cháy, chữa cháy tại khu dân cư năm 2026",
    "noi_dung": [("I. MỤC ĐÍCH, YÊU CẦU", True), ("1. Mục đích", True),
                 ("Nâng cao nhận thức, trách nhiệm của người dân trong công tác phòng cháy, chữa cháy; hướng dẫn kỹ năng xử lý ban đầu khi xảy ra cháy tại hộ gia đình.", False),
                 ("2. Yêu cầu", True), ("Tổ chức tuyên truyền thiết thực, đúng đối tượng; bảo đảm an toàn, tiết kiệm; kết hợp tuyên truyền trực tiếp và trên môi trường số.", False),
                 ("II. NỘI DUNG", True), ("1. Tuyên truyền trực tiếp tại 04 tổ dân phố về sử dụng điện, sạc xe điện an toàn và kỹ năng thoát nạn.", False),
                 ("2. Phát hành tài liệu, infographic, video ngắn trên kênh thông tin của phường.", False),
                 ("3. Hướng dẫn hộ gia đình tự kiểm tra an toàn phòng cháy theo phiếu tự kiểm tra.", False),
                 ("III. TỔ CHỨC THỰC HIỆN", True), ("1. Công chức phụ trách chủ trì, phối hợp với các tổ dân phố xây dựng lịch tuyên truyền, báo cáo kết quả trước ngày 30/6/2026.", False),
                 ("2. Các tổ dân phố thông báo, vận động người dân tham gia đầy đủ.", False),
                 ("Trong quá trình thực hiện, nếu có vướng mắc, báo cáo về Ủy ban nhân dân phường để xem xét, giải quyết./.", False)],
    "noi_nhan": ["- UBND thành phố X (để b/c);", "- Các tổ dân phố;", "- Lưu: VT."], "quyen_han": "TM. ỦY BAN NHÂN DÂN", "chuc_vu": "KT. CHỦ TỊCH\nPHÓ CHỦ TỊCH",
    "ky_ten": "Nguyễn Văn A",
}


def _no_border(tbl_):
    tblPr = tbl_._tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for e in ("top", "left", "bottom", "right", "insideH", "insideV"):
        x = OxmlElement(f"w:{e}")
        x.set(qn("w:val"), "nil")
        b.append(x)
    tblPr.append(b)


def _rong(tbl_, cms):
    tbl_.autofit = False
    lay = OxmlElement("w:tblLayout")
    lay.set(qn("w:type"), "fixed")
    tbl_._tbl.tblPr.append(lay)
    for col, w_ in zip(tbl_.columns, cms):
        col.width = Cm(w_)
    for row in tbl_.rows:
        for c_, w_ in zip(row.cells, cms):
            c_.width = Cm(w_)


def _run(par, text, size, bold=False, italic=False):
    r = par.add_run(text)
    r.font.name = "Times New Roman"
    r._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    r.font.size = Pt(size)
    r.bold, r.italic = bold, italic
    return r


def _par(cell_or_doc, text, size, bold=False, italic=False, align=WD_ALIGN_PARAGRAPH.CENTER, after=0, first=False):
    par = cell_or_doc.paragraphs[0] if first else cell_or_doc.add_paragraph()
    par.alignment = align
    par.paragraph_format.space_after = Pt(after)
    par.paragraph_format.space_before = Pt(0)
    _run(par, text, size, bold, italic)
    return par


def van_ban_mau(path, KH, duong_ke=True):
    """Bản trình bày đúng thể thức NĐ 30/2020/NĐ-CP (đáp án TH 5.2, KTĐK2, đề thi). KH: dict như KH_TH52;
    loai = None -> công văn (trích yếu "V/v" dưới số, ký hiệu; có dòng Kính gửi).
    duong_ke=False: bỏ các dòng ký tự kẻ ngang (bản chấm tự động – học viên kẻ bằng Shapes, GV kiểm tra bằng mắt)."""
    d = Document()
    s = d.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.top_margin, s.bottom_margin, s.left_margin, s.right_margin = Cm(2), Cm(2), Cm(3), Cm(1.5)
    s.different_first_page_header_footer = True
    hp = s.header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _field(hp, "PAGE")
    st = d.styles["Normal"]
    st.font.name, st.font.size = "Times New Roman", Pt(14)
    t = d.add_table(rows=2, cols=2)
    _no_border(t)
    _rong(t, [7.0, 9.5])
    c0, c1 = t.rows[0].cells
    _par(c0, KH["cq_chu_quan"], 12, first=True)
    _par(c0, KH["cq"], 12, bold=True)
    if duong_ke:
        _par(c0, "─────", 13)
    qh = _par(c1, "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", 12, bold=True, first=True)
    sp = OxmlElement("w:spacing")  # Condensed 0,3 pt – đúng kỹ thuật Ctrl + D đã dạy
    sp.set(qn("w:val"), "-6")
    qh.runs[0]._element.get_or_add_rPr().append(sp)
    _par(c1, "Độc lập - Tự do - Hạnh phúc", 13, bold=True)
    if duong_ke:
        _par(c1, "───────────────", 13)
    _par(t.rows[1].cells[0], KH["so"], 13, first=True)
    if not KH.get("loai"):   # công văn: trích yếu "V/v …" cỡ 12–13, đứng, dưới số và ký hiệu
        _par(t.rows[1].cells[0], KH["trich_yeu"], 12)
    _par(t.rows[1].cells[1], KH["dia_danh"], 13, italic=True, first=True)
    _par(d, "", 6)
    if KH.get("loai"):
        _par(d, KH["loai"], 14, bold=True)
        _par(d, KH["trich_yeu"], 14, bold=True)
        if duong_ke:
            _par(d, "──────────", 14, after=6)
    if KH.get("kinh_gui"):
        _par(d, KH["kinh_gui"], 14, after=6)
    for txt, bold in KH["noi_dung"]:
        par = _par(d, txt, 14, bold=bold, align=WD_ALIGN_PARAGRAPH.JUSTIFY, after=6)
        par.paragraph_format.first_line_indent = Cm(1)
        par.paragraph_format.line_spacing = 1.0
    t2 = d.add_table(rows=1, cols=2)
    _no_border(t2)
    _rong(t2, [7.0, 9.5])
    a, b = t2.rows[0].cells
    _par(a, "Nơi nhận:", 12, bold=True, italic=True, align=WD_ALIGN_PARAGRAPH.LEFT, first=True)
    for x in KH["noi_nhan"]:
        _par(a, x, 11, align=WD_ALIGN_PARAGRAPH.LEFT)
    _par(b, KH["quyen_han"], 14, bold=True, first=True)
    for x in KH["chuc_vu"].split("\n"):
        _par(b, x, 14, bold=True)
    _par(b, "(Chữ ký, dấu)", 12, italic=True)
    _par(b, "", 14)
    _par(b, KH["ky_ten"], 14, bold=True)
    d.core_properties.author = "Khoa 2 - Học viện PCCC và CNCH"
    d.save(str(path))


def kh_tu_vb(vb):
    """Chuyển dữ liệu đề KTĐK2 / đề thi (gen_kiem_tra.VB: loại, trích yếu, số, địa danh, nội dung) sang dạng KH."""
    import re
    loai, ty, so, dd, nd = vb
    cv = loai == "CÔNG VĂN"
    kg = [x for x in nd if x.startswith("Kính gửi:")]
    return {"cq_chu_quan": "UBND THÀNH PHỐ X", "cq": "ỦY BAN NHÂN DÂN PHƯỜNG Y", "so": so, "dia_danh": dd,
            "loai": None if cv else loai, "trich_yeu": ty, "kinh_gui": kg[0] if kg else None,
            "noi_dung": [(x, bool(re.match(r"^[IVX]+\. ", x))) for x in nd if not x.startswith("Kính gửi:")],
            "noi_nhan": ["- Như trên (hoặc: Các tổ dân phố);", "- Lưu: VT."], "quyen_han": "TM. ỦY BAN NHÂN DÂN",
            "chuc_vu": "CHỦ TỊCH", "ky_ten": "Trần Văn B"}


# Văn bản của đề KTĐK2 và đề thi mẫu: (loại, trích yếu, số ký hiệu, địa danh ngày tháng, nội dung) – GIẢ ĐỊNH
VB = {
    "KTDK2_01": ("THÔNG BÁO", "Lịch tuyên truyền phòng cháy, chữa cháy tại các tổ dân phố tháng 5/2026", "Số: 21/TB-UBND", "Phường Y, ngày 20 tháng 4 năm 2026",
                 ["Thực hiện Kế hoạch số 15/KH-UBND ngày 05/3/2026, Ủy ban nhân dân phường Y thông báo lịch tuyên truyền như sau:",
                  "1. Tổ dân phố số 1, số 2: 19 giờ 30 ngày 05/5/2026 tại Nhà văn hóa tổ dân phố số 1.",
                  "2. Tổ dân phố số 3, số 4: 19 giờ 30 ngày 12/5/2026 tại Nhà văn hóa tổ dân phố số 3.",
                  "Đề nghị các tổ dân phố thông báo, vận động mỗi hộ gia đình cử ít nhất 01 người tham dự./."]),
    "KTDK2_02": ("CÔNG VĂN", "V/v đề nghị phối hợp kiểm tra an toàn phòng cháy tại các nhà trọ", "Số: 37/UBND-VP", "Phường Y, ngày 22 tháng 4 năm 2026",
                 ["Kính gửi: Các tổ dân phố trên địa bàn phường.",
                  "Để bảo đảm an toàn phòng cháy, chữa cháy tại các nhà trọ, nhà cho thuê, Ủy ban nhân dân phường Y đề nghị các tổ dân phố:",
                  "1. Rà soát, lập danh sách nhà trọ trên địa bàn, gửi về Ủy ban nhân dân phường trước ngày 30/4/2026.",
                  "2. Phối hợp với tổ công tác kiểm tra, hướng dẫn chủ nhà trọ khắc phục tồn tại.",
                  "Ủy ban nhân dân phường đề nghị các tổ dân phố quan tâm, phối hợp thực hiện./."]),
    "THI_01": ("BÁO CÁO", "Kết quả kiểm tra an toàn phòng cháy tại các cơ sở kinh doanh quý I năm 2026", "Số: 48/BC-UBND", "Phường Y, ngày 05 tháng 4 năm 2026",
               ["Thực hiện kế hoạch kiểm tra quý I năm 2026, Ủy ban nhân dân phường Y báo cáo kết quả như sau:", "I. KẾT QUẢ KIỂM TRA",
                "Tổ công tác đã kiểm tra các cơ sở trên địa bàn 04 phường (số liệu chi tiết tại bảng tính kèm theo).", "II. KIẾN NGHỊ",
                "Tiếp tục hướng dẫn các cơ sở khắc phục tồn tại; tái kiểm tra các cơ sở không đạt trong tháng 4/2026./."]),
    "THI_02": ("KẾ HOẠCH", "Tái kiểm tra an toàn phòng cháy tại các cơ sở chưa đạt yêu cầu", "Số: 52/KH-UBND", "Phường Y, ngày 10 tháng 4 năm 2026",
               ["I. MỤC ĐÍCH, YÊU CẦU", "Kiểm tra việc khắc phục tồn tại của các cơ sở chưa đạt yêu cầu trong đợt kiểm tra quý I năm 2026.", "II. NỘI DUNG",
                "Tổ công tác tái kiểm tra theo danh sách cơ sở cần kiểm tra lại (bảng tính kèm theo).", "III. TỔ CHỨC THỰC HIỆN",
                "Công chức phụ trách chủ trì, báo cáo kết quả trước ngày 15/5/2026./."]),
}
