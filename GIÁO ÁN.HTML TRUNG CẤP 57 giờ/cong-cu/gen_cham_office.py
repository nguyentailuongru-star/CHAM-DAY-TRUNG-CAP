# -*- coding: utf-8 -*-
"""Xuất GÓI DỮ LIỆU cho nền tảng chấm tự động CHAM-OFFICE (E:\\GITHUB-PROGRAM\\CHAM-OFFICE, nhánh trung-cap-trac-nghiem).

Gói (mặc định E:\\GITHUB-PROGRAM\\CHAM-DAY-TRUNG-CAP, KHÔNG để trên Google Drive vì chứa CSDL đang chạy):
  data/       CHAM_DATA_DIR – đáp án Word/Excel/PowerPoint, đề trắc nghiệm JSON, tệp kèm đề; app.db do máy chủ tự tạo
  criteria/   CHAM_CRITERIA_DIR – tiêu chí Word sinh tự động (make_criteria.py), README_TIEU_CHI.md
  hoc-lieu/   LESSON_DIR – bài giảng, phiếu, tệp mẫu (học viên) + giáo án, đáp án, đề (chỉ giáo viên) + khoa-hoc.json (lộ trình)
  chay_cham_office.bat – khởi động máy chủ cho bộ trung cấp (cổng 8081, không đụng bản đại học cổng 8080)

Bài chấm tự động:
  Word   W1 (TH 5.1) · W2 (TH 5.2) · KTW01–02 (KTĐK2) · KTHPW01–02 (đề thi mẫu)
  Excel  E01 (TH 5.4) · KTE01–02 (KTĐK2) · KTHP01–02 (đề thi mẫu)   – bố cục 1 sheet (bộ chấm chấm trên 1 sheet)
  PPT    PP1 (TH 5.6) · KTP01–02 (KTĐK2)                             – có 3 yêu cầu bắt buộc của nền tảng
  Trắc nghiệm  TN1–TN5 ôn tập từng chương, TN6 tổng hợp · KTTN01 (KTTX) · KTTN02 (KTĐK1 phần I) · THITN01 (thi phần I)

Chạy:  PYTHONIOENCODING=utf-8 python gen_cham_office.py [--dich DIR] [--cham-office DIR] [--kiem-tra]
  --kiem-tra: sinh tiêu chí Word và tự chấm mọi bài bằng chính đáp án (Word/Excel/PowerPoint 2013 qua COM) – phải đạt tối đa.
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from openpyxl.styles import Alignment, Font

from cau_hinh import ROOT, TEN_CHUONG, PHAN_BO, MA_MON, MON, DON_VI
from lib_du_lieu import (LOAI, DINH_MUC, PHUONG, DL, HEAD_GOC, HEAD_TINH, DE_DU_LIEU, DE_CUONG_TH56, tao_du_lieu, tinh,
                         cong_thuc, tk_cong_thuc, gia_tri_tk, r1)
from lib_ngan_hang import NH
from lib_vanban import KH_TH52, VB, VB_THO_51, kh_tu_vb, van_ban_mau
from lib_xlsx import new, sheet

ap = argparse.ArgumentParser()
ap.add_argument("--dich", default=r"E:\GITHUB-PROGRAM\CHAM-DAY-TRUNG-CAP")
ap.add_argument("--cham-office", default=r"E:\GITHUB-PROGRAM\CHAM-OFFICE")
ap.add_argument("--kiem-tra", action="store_true", help="sinh tiêu chí Word + tự chấm đáp án (cần Office 2013)")
ap.add_argument("--khong-pptx", action="store_true", help="bỏ qua bước dựng .pptx bằng PowerPoint")
A = ap.parse_args()
OUT = Path(A.dich)
REPO = Path(A.cham_office)
DATA, CRIT, HL = OUT / "data", OUT / "criteria", OUT / "hoc-lieu"
KT = ROOT / "07_kiem-tra-thi"
TM5 = ROOT / "chuong-5" / "tep-mau"
assert "ADMIN-GDRIVE" not in str(OUT).upper(), "Không đặt gói chạy trên Google Drive (CSDL SQLite dễ hỏng khi đồng bộ)"

DIRS = {"W": DATA / "MS_word" / "Thuc_hanh_Word", "KTW": DATA / "MS_word" / "Kiem_tra_Word", "KTHPW": DATA / "MS_word" / "THI_KTHP_WORD",
        "E": DATA / "MS_excel" / "Thuc_hanh_excel", "KTE": DATA / "MS_excel" / "Kiem_tra_excel", "KTHP": DATA / "MS_excel" / "THI_KTHP_EXCEL",
        "PP": DATA / "MS_power_point" / "Thuc_hanh_PPTX", "KTP": DATA / "MS_power_point" / "Kiem_tra_PPTX",
        "TN": DATA / "TRAC_NGHIEM" / "On_tap", "KTTN": DATA / "TRAC_NGHIEM" / "Kiem_tra", "THITN": DATA / "TRAC_NGHIEM" / "Thi"}
EXT = {"W": ".docx", "KTW": ".docx", "KTHPW": ".docx", "E": ".xlsx", "KTE": ".xlsx", "KTHP": ".xlsx", "PP": ".pptx", "KTP": ".pptx",
       "TN": ".json", "KTTN": ".json", "THITN": ".json"}
for d_ in DIRS.values():
    d_.mkdir(parents=True, exist_ok=True)


def pre(ex):
    return re.match(r"^[A-Z]+", ex).group(0)


def dich(ex):
    return DIRS[pre(ex)] / f"{ex}{EXT[pre(ex)]}"


TITLES = {}       # mã bài -> tên hiển thị (data/exercises.json)
DANG_KY = []      # mã bài đã xuất


def kem_theo(ex, *files):
    """Tệp kèm đề cho học viên tải trên trang làm bài: <thư mục bộ>/kem_theo/<MÃ>/"""
    d_ = DIRS[pre(ex)] / "kem_theo" / ex
    if d_.exists():
        shutil.rmtree(d_)
    d_.mkdir(parents=True)
    for f in files:
        shutil.copy2(f, d_ / Path(f).name)


def dk(ex, title):
    TITLES[ex] = title
    DANG_KY.append(ex)


# =============================================================== WORD
def _shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear"); sh.set(qn("w:color"), "auto"); sh.set(qn("w:fill"), fill)
    tcPr.append(sh)


def _borders(tbl, outer=12, inner=4):
    b = OxmlElement("w:tblBorders")
    for e, sz in (("top", outer), ("left", outer), ("bottom", outer), ("right", outer), ("insideH", inner), ("insideV", inner)):
        x = OxmlElement(f"w:{e}")
        x.set(qn("w:val"), "single"); x.set(qn("w:sz"), str(sz)); x.set(qn("w:space"), "0"); x.set(qn("w:color"), "000000")
        b.append(x)
    tbl._tbl.tblPr.append(b)


def _font(run, size=None, bold=None, italic=None):
    run.font.name = "Times New Roman"
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "Times New Roman")
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic


def dap_an_th51(path):
    """Đáp án TH 5.1 (định dạng + bảng) đúng các bước của phiếu."""
    d = Document()
    s = d.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.top_margin, s.bottom_margin, s.left_margin, s.right_margin = Cm(2), Cm(2), Cm(3), Cm(1.5)
    st = d.styles["Normal"]
    st.font.name, st.font.size = "Times New Roman", Pt(14)
    st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "Times New Roman")
    st.paragraph_format.space_after, st.paragraph_format.space_before = Pt(6), Pt(0)
    st.paragraph_format.line_spacing = 1.15
    tieu_de, phu_de, *than = VB_THO_51
    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; _font(p.add_run(tieu_de), 14, bold=True)
    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; _font(p.add_run(phu_de), 13, italic=True)
    bang = [x for x in than if "\t" in x]
    for x in than:
        if "\t" in x:
            if x is bang[0]:
                _bang_th51(d, [r.split("\t") for r in bang])
            continue
        if x.startswith("Thứ "):
            p = d.add_paragraph(style="List Number")
            dau, _, sau = x.partition(". ")
            _font(p.add_run(dau + ". "), bold=True)
            _font(p.add_run(sau))
        else:
            p = d.add_paragraph()
            p.paragraph_format.first_line_indent = Cm(1)
            _font(p.add_run(x))
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    d.core_properties.author = "Khoa 2 - Học viện PCCC và CNCH"
    d.save(str(path))


def _bang_th51(d, rows):
    head, data = rows[0] + ["Điểm"], [r + [""] for r in rows[1:]]
    t = d.add_table(rows=2 + len(data), cols=len(head))
    _borders(t)
    tw = t._tbl.tblPr.find(qn("w:tblW"))
    if tw is None:
        tw = OxmlElement("w:tblW"); t._tbl.tblPr.append(tw)
    tw.set(qn("w:type"), "pct"); tw.set(qn("w:w"), "5000")          # AutoFit Window
    top = t.rows[0].cells[0].merge(t.rows[0].cells[-1])
    top.text = ""
    p = top.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _font(p.add_run("KẾT QUẢ TỰ KIỂM TRA (GIẢ ĐỊNH)"), bold=True)
    for r_i, vals in enumerate([head] + data, 1):
        for c_i, v in enumerate(vals):
            cell = t.rows[r_i].cells[c_i]
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.first_line_indent = Cm(0)
            if r_i == 1 or c_i in (0, 2, 3, 4, 6):
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            _font(p.add_run(v), 13, bold=(r_i == 1))
            if r_i == 1:
                _shade(cell, "D9E2F3")
    stt = t.rows[1].cells[0]._tc.get_or_add_tcPr()                     # Text Direction cột STT (dòng tiêu đề)
    td = OxmlElement("w:textDirection"); td.set(qn("w:val"), "btLr"); stt.append(td)
    _shade(t.rows[0].cells[0], "D9E2F3")
    for r_ in (t.rows[0], t.rows[1]):                                    # Repeat Header Rows
        h_ = OxmlElement("w:tblHeader"); h_.set(qn("w:val"), "true"); r_._tr.get_or_add_trPr().append(h_)


def xuat_word():
    dap_an_th51(dich("W1")); kem_theo("W1", TM5 / "TH5.1_Van_ban_tho.docx"); dk("W1", "TH 5.1 · Định dạng văn bản và bảng biểu")
    van_ban_mau(dich("W2"), KH_TH52, duong_ke=False)
    kem_theo("W2", TM5 / "TH5.2_Noi_dung_ke_hoach_tho_GIA_DINH.docx"); dk("W2", "TH 5.2 · Kế hoạch theo thể thức NĐ 30/2020")
    for ex, ma, ten in [("KTW01", "KTDK2_01", "KTĐK2 đề 01 · Word"), ("KTW02", "KTDK2_02", "KTĐK2 đề 02 · Word"),
                        ("KTHPW01", "THI_01", "Thi mẫu đề 01 · Word"), ("KTHPW02", "THI_02", "Thi mẫu đề 02 · Word")]:
        van_ban_mau(dich(ex), kh_tu_vb(VB[ma]), duong_ke=False)
        kem_theo(ex, KT / f"{ma}_Van_ban_tho.docx")
        dk(ex, f"{ten} ({VB[ma][0].lower()})")


# =============================================================== EXCEL (1 sheet: dữ liệu – thống kê – bảng tra cứu)
def bo_cuc(n):
    r0 = 3
    r1_ = r0 + n - 1
    rs = r1_ + 2               # tiêu đề THỐNG KÊ
    rp = rs + 10               # bảng theo phường
    rb = rp + 6                # Bảng 1
    rh = rb + 8                # Bảng 2
    return dict(r0=r0, r1=r1_, rs=rs, rp=rp, rb=rb, rh=rh)


def ct_cham(r, L):
    """Công thức đáp án H..S, cùng logic lib_du_lieu.cong_thuc, chỉ đổi vùng tra cứu sang cùng sheet."""
    f = cong_thuc(r, L["r0"], L["r1"])
    f[1] = f[1].replace("BangThamChieu!$A$3:$B$7", f"$B${L['rb'] + 2}:$C${L['rb'] + 6}")
    f[4] = f[4].replace("BangThamChieu!$B$10:$F$11", f"$C${L['rh'] + 1}:$G${L['rh'] + 2}")
    return f


def yeu_cau_cham(n, L, ngan):
    r0, r1_ = L["r0"], L["r1"]
    yc = [f"Dữ liệu: dòng {r0}–{r1_} sheet DuLieu. Bảng 1 (mã loại hình) ở B{L['rb'] + 2}:C{L['rb'] + 6}; Bảng 2 (định mức) ở C{L['rh'] + 1}:G{L['rh'] + 2}. "
          "Mọi ô kết quả phải là CÔNG THỨC (hệ thống đổi dữ liệu để kiểm tra, gõ tay kết quả sẽ không đạt).",
          "Cột H: mã loại = 2 ký tự đầu của Mã cơ sở (LEFT). Cột J: mã phường = ký tự 4–6 (MID). Cột K: số thứ tự = 3 ký tự cuối (RIGHT).",
          "Cột I: tên loại hình tra theo mã loại trong Bảng 1 (VLOOKUP, dò chính xác). Cột L: định mức tra trong Bảng 2 (HLOOKUP, hàng 2).",
          "Cột M: số bình cần = Diện tích / Định mức, làm tròn đến hàng đơn vị (ROUND).",
          "Cột N: “Đủ” nếu số bình hiện có ≥ số bình cần, ngược lại “Thiếu”.",
          "Cột O: “Đạt” nếu 0 lỗi và đủ bình; nếu số lỗi ≥ 3 thì “Không đạt”; còn lại “Khắc phục” (IF lồng + AND).",
          "Cột P: “Có” nếu số lỗi ≥ 3 hoặc thiếu bình (IF + OR), ngược lại “Không”.",
          "Cột Q: điểm tự kiểm tra làm tròn 1 chữ số."]
    if not ngan:
        yc.append("Cột R: xếp loại ≥ 9 Xuất sắc; ≥ 8 Tốt; ≥ 6,5 Khá; ≥ 5 Trung bình; còn lại Yếu (IF lồng – máy Office 2013 không có IFS).")
    yc.append(f"Cột S: xếp hạng theo cột Q, giảm dần, vùng tuyệt đối $Q${r0}:$Q${r1_} (RANK).")
    if ngan:
        yc.append(f"Bảng THỐNG KÊ (cột D, dòng {L['rs'] + 6}–{L['rs'] + 8}): số cơ sở Đạt, Khắc phục, Không đạt (COUNTIF).")
    else:
        yc.append(f"Bảng THỐNG KÊ (cột D, dòng {L['rs'] + 1}–{L['rs'] + 8}): SUM, COUNT, AVERAGE làm tròn 2 chữ số, MAX, MIN, 3 COUNTIF; "
                  f"cột E dòng Đạt/Khắc phục/Không đạt: tỷ lệ % = số lượng / ô số cơ sở (cố định $) × 100, làm tròn 1 chữ số.")
    yc.append(f"Bảng THEO PHƯỜNG (dòng {L['rp'] + 1}–{L['rp'] + 4}): cột D số cơ sở (COUNTIF theo cột J), cột E tổng số lỗi (SUMIF).")
    return yc


def _ghi_sheet(ws, dl, L, dap_an, ngan):
    tk, tk_ph = tk_cong_thuc(L["r0"], L["r1"])
    tk = [(a, f.replace("DuLieu!", "")) for a, f in tk]
    tk_ph = [(ph, f1.replace("DuLieu!", ""), f2.replace("DuLieu!", "")) for ph, f1, f2 in tk_ph]
    if dap_an:
        for i in range(len(dl)):
            for j, f in enumerate(ct_cham(L["r0"] + i, L), 8):
                if ngan and j == 18:
                    continue
                ws.cell(L["r0"] + i, j, f)
    b = Font(bold=True)
    ws.cell(L["rs"], 3, "THỐNG KÊ – điền công thức vào cột D (và cột E dòng tỷ lệ)").font = b
    ws.cell(L["rs"], 5, "Tỷ lệ %").font = b
    for k, (a, f) in enumerate(tk):
        r = L["rs"] + 1 + k
        ws.cell(r, 3, a)
        if dap_an and (not ngan or k >= 5):
            ws.cell(r, 4, f)
            if not ngan and k >= 5:
                ws.cell(r, 5, f"=ROUND(D{r}/$D${L['rs'] + 2}*100,1)")
    ws.cell(L["rp"], 3, "Theo phường").font = b
    ws.cell(L["rp"], 4, "Số cơ sở (COUNTIF)").font = b
    ws.cell(L["rp"], 5, "Tổng số lỗi (SUMIF)").font = b
    for k, (ph, f1, f2) in enumerate(tk_ph):
        r = L["rp"] + 1 + k
        ws.cell(r, 3, ph)
        if dap_an:
            ws.cell(r, 4, f1)
            ws.cell(r, 5, f2)
    ws.cell(L["rb"], 2, "BẢNG 1 – MÃ LOẠI HÌNH (dùng VLOOKUP)").font = b
    ws.cell(L["rb"] + 1, 2, "Mã loại").font = b
    ws.cell(L["rb"] + 1, 3, "Loại hình").font = b
    for k, (ma, ten, _) in enumerate(LOAI):
        ws.cell(L["rb"] + 2 + k, 2, ma)
        ws.cell(L["rb"] + 2 + k, 3, ten)
    ws.cell(L["rh"], 2, "BẢNG 2 – ĐỊNH MỨC (dùng HLOOKUP) – SỐ GIẢ ĐỊNH để luyện tập, KHÔNG phải quy chuẩn PCCC").font = b
    ws.cell(L["rh"] + 1, 2, "Mã loại").font = b
    ws.cell(L["rh"] + 2, 2, "Diện tích tối đa cho 1 bình (m²)").font = b
    for k, (ma, _, _) in enumerate(LOAI):
        ws.cell(L["rh"] + 1, 3 + k, ma)
        ws.cell(L["rh"] + 2, 3 + k, DINH_MUC[ma])


def excel_cham(path, dl, tieu_de, ngan=False):
    """sheet 1 = Đáp án (công thức) · sheet 2 = DuLieu (bảng thô học viên làm) · sheet 3 = Câu hỏi."""
    L = bo_cuc(len(dl))
    head = HEAD_GOC + HEAD_TINH
    if ngan:
        head = head[:17] + ["Xếp loại (không yêu cầu)"] + head[18:]
    wb = new()
    widths = [5, 14, 30, 10, 10, 10, 10, 9, 22, 9, 9, 12, 10, 10, 12, 12, 10, 14, 8]
    for k, (name, da) in enumerate([("Đáp án", True), ("DuLieu", False)]):
        ws = sheet(wb, name, tieu_de, head, [r + [None] * 12 for r in dl], widths=widths, first=(k == 0))
        _ghi_sheet(ws, dl, L, da, ngan)
    q = wb.create_sheet("Câu hỏi")
    q.column_dimensions["A"].width = 120
    q.cell(1, 1, "YÊU CẦU – làm trên sheet DuLieu, nộp tệp .xlsx lên hệ thống chấm").font = Font(bold=True, size=12)
    for i, x in enumerate(yeu_cau_cham(len(dl), L, ngan), 2):
        c = q.cell(i, 1, f"{i - 1}) {x}")
        c.alignment = Alignment(wrap_text=True, vertical="top")
    wb.save(path)
    return L


def xuat_excel():
    excel_cham(dich("E01"), DL, "DANH SÁCH CƠ SỞ ĐƯỢC KIỂM TRA AN TOÀN PCCC – DỮ LIỆU GIẢ ĐỊNH (TH 5.4 – bản chấm tự động)")
    dk("E01", "TH 5.4 · Công thức và hàm (chấm tự động)")
    for ex, ma, ngan in [("KTE01", "KTDK2_01", False), ("KTE02", "KTDK2_02", False), ("KTHP01", "THI_01", True), ("KTHP02", "THI_02", True)]:
        n, seed = DE_DU_LIEU[ma]
        excel_cham(dich(ex), tao_du_lieu(n, seed), f"DỮ LIỆU GIẢ ĐỊNH – {ma} – danh sách cơ sở được kiểm tra an toàn PCCC", ngan=ngan)
        dk(ex, f"{'KTĐK2' if ma.startswith('KT') else 'Thi mẫu'} đề {ma[-2:]} · Excel")


# =============================================================== POWERPOINT (dựng bằng PowerPoint 2013 qua COM)
FADE, FLOAT, AFTER_PREV = 10, 39, 3           # msoAnimEffectFade, msoAnimEffectAscend (Float In/Out), msoAnimTriggerAfterPrevious


def _theme():
    for base in (r"C:\Program Files\Microsoft Office\root\Document Themes 15", r"C:\Program Files (x86)\Microsoft Office\Document Themes 15",
                 r"C:\Program Files\Microsoft Office\Document Themes 15", r"C:\Program Files (x86)\Microsoft Office\root\Document Themes 15"):
        p = Path(base) / "Retrospect.thmx"
        if p.exists():
            return str(p)
    return None


def pptx_all(jobs):
    """Dựng nhiều bài trong 1 phiên PowerPoint (mở/đóng PowerPoint liên tục qua COM dễ treo)."""
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    app = win32com.client.DispatchEx("PowerPoint.Application")
    try:
        for path, slides in jobs:
            if Path(path).exists():
                Path(path).unlink()
            pptx(app, path, slides)
    finally:
        app.Quit()


def pptx(app, path, slides):
    """slides: [{"title", "lines"} | {"title", "table": [[..]]} | {"title", "boxes": [(nhãn, số)]} | {"title", "sub"}]."""
    pres = app.Presentations.Add(0)
    try:
        th = _theme()
        if th:
            pres.ApplyTheme(th)
        W, H = pres.PageSetup.SlideWidth, pres.PageSetup.SlideHeight
        for i, sd in enumerate(slides, 1):
            if "sub" in sd:
                s = pres.Slides.Add(i, 1)                               # ppLayoutTitle
                s.Shapes(1).TextFrame.TextRange.Text = sd["title"]
                s.Shapes(2).TextFrame.TextRange.Text = sd["sub"]
            elif "lines" in sd:
                s = pres.Slides.Add(i, 2)                               # ppLayoutText
                s.Shapes(1).TextFrame.TextRange.Text = sd["title"]
                s.Shapes(2).TextFrame.TextRange.Text = "\r".join(sd["lines"])
            else:
                s = pres.Slides.Add(i, 11)                              # ppLayoutTitleOnly
                s.Shapes(1).TextFrame.TextRange.Text = sd["title"]
                if "table" in sd:
                    rows = sd["table"]
                    t = s.Shapes.AddTable(len(rows), len(rows[0]), 60, 150, W - 120, 40 * len(rows)).Table
                    for r_, row in enumerate(rows, 1):
                        for c_, v in enumerate(row, 1):
                            tr = t.Cell(r_, c_).Shape.TextFrame.TextRange
                            tr.Text = str(v)
                            tr.Font.Size = 20
                else:
                    bx = sd["boxes"]
                    w = (W - 120 - 30 * (len(bx) - 1)) / len(bx)
                    for k, (nh, so) in enumerate(bx):
                        sh = s.Shapes.AddShape(5, 60 + k * (w + 30), 170, w, 180)   # msoShapeRoundedRectangle
                        tr = sh.TextFrame.TextRange
                        tr.Text = f"{so}\r{nh}"
                        tr.Paragraphs(1).Font.Size = 54
                        tr.Paragraphs(1).Font.Bold = True
                        tr.Paragraphs(2).Font.Size = 22
            tr_ = s.SlideShowTransition
            tr_.EntryEffect = 3849                                      # ppEffectFadeSmoothly
            tr_.AdvanceOnTime = -1
            tr_.AdvanceTime = 5                                         # yêu cầu bắt buộc 1: tự chuyển sau 5 giây
            seq = s.TimeLine.MainSequence
            if i == 2:                                                  # yêu cầu bắt buộc 2: mọi đối tượng slide 2 có Entrance
                for k in range(1, s.Shapes.Count + 1):
                    seq.AddEffect(s.Shapes(k), FADE, 0, AFTER_PREV)
            elif i == 3:                                                # yêu cầu bắt buộc 3: Float In + Float Out
                for k in range(1, s.Shapes.Count + 1):
                    seq.AddEffect(s.Shapes(k), FLOAT, 0, AFTER_PREV)
                for k in range(1, s.Shapes.Count + 1):
                    e = seq.AddEffect(s.Shapes(k), FLOAT, 0, AFTER_PREV)
                    e.Exit = -1
            elif sd.get("boxes"):
                for k in range(2, s.Shapes.Count + 1):
                    seq.AddEffect(s.Shapes(k), 53, 0, AFTER_PREV)        # msoAnimEffectZoom (tùy chọn)
        pres.SaveAs(str(path), 24)                                      # ppSaveAsOpenXMLPresentation
    finally:
        pres.Close()


def slides_th56():
    o = dict(DE_CUONG_TH56)
    k = [x for x, _ in DE_CUONG_TH56]
    from lib_du_lieu import TKV, TKP
    return [
        {"title": "Kết quả đợt kiểm tra an toàn PCCC tại khu dân cư", "sub": "(Số liệu giả định) · Người trình bày: Họ tên – Lớp"},
        {"title": "Nội dung", "lines": ["Mục đích đợt kiểm tra", "Kết quả chung", "Kết quả theo phường", "Lỗi thường gặp", "Kiến nghị"]},
        {"title": "Mục đích", "lines": ["Rà soát an toàn PCCC tại 4 phường (giả định)", "Cửa hàng, nhà trọ, xưởng nhỏ, văn phòng",
                                         "Hướng dẫn cơ sở khắc phục tồn tại"]},
        {"title": f"Kết quả chung: {TKV[1]} cơ sở", "boxes": [("Đạt", TKV[5]), ("Khắc phục", TKV[6]), ("Không đạt", TKV[7])]},
        {"title": "Kết quả theo phường", "table": [["Phường", "Số cơ sở", "Số lỗi"]] + [[ph, n, l] for ph, n, l in TKP]},
        {"title": "Lỗi thường gặp", "lines": ["Thiếu bình chữa cháy", "Ổ cắm, dây điện cũ", "Lối thoát nạn bị che chắn", "Sạc xe điện sát vật dễ cháy"]},
        {"title": "Kiến nghị", "lines": ["Tái kiểm tra cơ sở Không đạt sau 15 ngày", "Phát tài liệu tuyên truyền", "Hướng dẫn tự kiểm tra định kỳ"]},
        {"title": "An toàn PCCC – bắt đầu từ mỗi nhà", "sub": "Gọi 114 khi có cháy · Cảm ơn, mời câu hỏi"},
    ]


def slides_ktdk2(ma):
    n, seed = DE_DU_LIEU[ma]
    dl = tao_du_lieu(n, seed)
    v, vp = gia_tri_tk(dl, [tinh(r) for r in dl])
    return [
        {"title": "Kết quả kiểm tra an toàn PCCC (giả định)", "sub": f"Đề {ma[-2:]} · {v[1]} cơ sở · Người trình bày: Họ tên – Lớp"},
        {"title": "Nội dung", "lines": ["Kết quả chung", "Kết quả theo phường", "Kiến nghị"]},
        {"title": "Kết quả chung", "boxes": [("Đạt", v[5]), ("Khắc phục", v[6]), ("Không đạt", v[7])]},
        {"title": "Kết quả theo phường", "table": [["Phường", "Số cơ sở", "Số lỗi"]] + [[ph, a, b] for ph, a, b in vp]},
        {"title": "Kiến nghị", "sub": "Tái kiểm tra cơ sở Không đạt · Gọi 114 khi có cháy"},
    ]


def xuat_ppt():
    if A.khong_pptx:
        print("  (bỏ qua dựng .pptx)")
    else:
        pptx_all([(dich("PP1"), slides_th56()), (dich("KTP01"), slides_ktdk2("KTDK2_01")), (dich("KTP02"), slides_ktdk2("KTDK2_02"))])
    kem_theo("PP1", TM5 / "TH5.6_Noi_dung_trinh_chieu_GIA_DINH.docx")
    dk("PP1", "TH 5.6 · Bài trình chiếu kết quả kiểm tra")
    dk("KTP01", "KTĐK2 đề 01 · PowerPoint")
    dk("KTP02", "KTĐK2 đề 02 · PowerPoint")


# =============================================================== TRẮC NGHIỆM (đề JSON)
def cau_hoi(chuongs=(1, 2, 3, 4, 5)):
    dem, out = {}, []
    for c, m, q, opts in NH:
        dem[c] = dem.get(c, 0) + 1
        if c in chuongs:
            out.append({"id": f"C{c}-{dem[c]:02d}", "chapter": c, "level": m, "q": q, "options": list(opts), "answer": 0})
    return out


def de_tn(ex, title, chuongs, draw, phut, diem, mo_ta, show=True, attempts=0):
    z = {"title": title, "description": mo_ta, "time_limit_min": phut, "max_score": diem, "attempts": attempts, "show_answers": show,
         "shuffle_questions": True, "shuffle_options": True, "draw": draw, "questions": cau_hoi(chuongs),
         "_nguon": "Sinh từ cong-cu/lib_ngan_hang.py (bộ giáo án trung cấp) – sửa câu hỏi ở đó rồi chạy lại gen_cham_office.py"}
    dich(ex).write_text(json.dumps(z, ensure_ascii=False, indent=1), encoding="utf-8")
    dk(ex, title)


def xuat_trac_nghiem():
    for c in range(1, 6):
        de_tn(f"TN{c}", f"Ôn tập Chương {c}", [c], 20, 20, 10,
              f"{TEN_CHUONG[c]} · mỗi lượt rút ngẫu nhiên 20/40 câu; làm nhiều lần, xem đáp án sau khi nộp.")
    de_tn("TN6", "Ôn tập tổng hợp toàn môn", [1, 2, 3, 4, 5], {str(c): 8 for c in range(1, 6)}, 40, 10,
          "40 câu (8 câu/chương), cấu trúc như phần trắc nghiệm đề thi đề xuất.")
    de_tn("KTTN01", "Kiểm tra thường xuyên – trắc nghiệm (Chương 1–2)", [1, 2], {"1": 10, "2": 10}, 20, 10,
          "20 câu, 20 phút, không sử dụng tài liệu. Mỗi học viên một đề rút ngẫu nhiên; chỉ làm 1 lần.", show=False, attempts=1)
    de_tn("KTTN02", "Kiểm tra định kỳ 1 – Phần I trắc nghiệm (Chương 1–3, 3 điểm)", [1, 2, 3], {"1": 10, "2": 10, "3": 10}, 30, 3,
          "30 câu, 30 phút, thang 3 điểm (Phần II thực hành giáo viên chấm theo hướng dẫn chấm).", show=False, attempts=1)
    de_tn("THITN01", "Thi kết thúc môn – Phần I trắc nghiệm (đề xuất, 4 điểm)", [1, 2, 3, 4, 5], {str(c): 8 for c in range(1, 6)}, 40, 4,
          "40 câu (8 câu/chương), 40 phút, thang 4 điểm. Hình thức thi chính thức theo quyết định của Học viện.", show=False, attempts=1)
    (DATA / "TRAC_NGHIEM" / "README.md").write_text(README_TN, encoding="utf-8")


README_TN = """# Đề trắc nghiệm (CHAM-OFFICE)

Mỗi đề là 1 tệp JSON: `On_tap/TNn.json` (ôn tập – làm nhiều lần), `Kiem_tra/KTTNnn.json`, `Thi/THITNnn.json` (1 lần, chỉ báo điểm).

```json
{ "title": "Ôn tập Chương 1", "description": "…", "time_limit_min": 20, "max_score": 10,
  "attempts": 0, "show_answers": true, "shuffle_questions": true, "shuffle_options": true,
  "draw": 20,                       // hoặc {"1": 10, "2": 10} rút theo chương; bỏ trống = làm toàn bộ
  "questions": [ { "id": "C1-01", "chapter": 1, "level": "NB", "q": "Câu hỏi…",
                   "options": ["Đúng", "Sai 1", "Sai 2", "Sai 3"], "answer": 0 } ] }
```

- `answer` là chỉ số phương án đúng (0 = phương án đầu). Phương án được xáo cho từng học viên.
- Bộ kiểm tra / thi luôn: 1 lần làm, không xem đáp án, giờ tính ở máy chủ, hết giờ tự nộp phần đã lưu.
- Bộ giáo án trung cấp sinh các tệp này từ `cong-cu/lib_ngan_hang.py`; sửa câu hỏi ở đó rồi chạy `gen_cham_office.py`.
"""


# =============================================================== HỌC LIỆU + LỘ TRÌNH
def _title(p):
    m = re.search(r"<title>([^<]*)</title>", p.read_text(encoding="utf-8", errors="ignore"))
    return (m.group(1) if m else p.stem).replace("&amp;", "&").strip()


def _nat(p):
    return [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", p.name)]


def chep_hoc_lieu():
    """Đồng bộ học liệu sang LESSON_DIR: chép đè, xóa tệp thừa (không xóa cả cây – thư mục có thể đang được mở)."""
    HL.mkdir(parents=True, exist_ok=True)
    bo = re.compile(r"^(\.htaccess|.*\.php|~\$.*|.*\.tmp)$", re.I)
    can = set()
    for src, dst in [(ROOT / f"chuong-{c}", HL / f"chuong-{c}") for c in range(1, 6)] + [(KT, HL / "07_kiem-tra-thi")]:
        for f in src.rglob("*"):
            if f.is_file() and not bo.match(f.name):
                t = dst / f.relative_to(src)
                t.parent.mkdir(parents=True, exist_ok=True)
                if not t.exists() or t.stat().st_mtime < f.stat().st_mtime or t.stat().st_size != f.stat().st_size:
                    shutil.copy2(f, t)
                can.add(t.resolve())
    can |= {(HL / x).resolve() for x in ("index.html", "khoa-hoc.json")}
    for f in list(HL.rglob("*")):
        if f.is_file() and f.resolve() not in can and ".editor-backups" not in f.parts:
            f.unlink()
    html = (ROOT / "index.html").read_text(encoding="utf-8")
    html = re.sub(r'<a[^>]*href="editor\.php"[^>]*>.*?</a>', "", html, flags=re.S)   # không có PHP trên Node
    (HL / "index.html").write_text(html, encoding="utf-8")


CHAM_PHIEU = {"TH 5.1": ["W1"], "TH 5.2": ["W2"], "TH 5.4": ["E01"], "TH 5.6": ["PP1"]}


def khoa_hoc():
    chuong = []
    for c in range(1, 6):
        C = HL / f"chuong-{c}"
        lt, th, btl, kt = PHAN_BO[c]
        buoc = []
        dap_an_chung = [f"chuong-{c}/dap-an-GV/{f.name}" for f in sorted((C / "dap-an-GV").glob("Dap_an_Chuong_*"))]
        for f in sorted((C / "bai-giang").glob("*.html")):
            ga = sorted((C / "bai-giang").glob("Giao_an_*.docx"))
            buoc.append({"loai": "bai_giang", "ten": _title(f), "file": f"chuong-{c}/bai-giang/{f.name}", "thoi_luong": f"{lt} giờ LT",
                         "mo_ta": "Trình chiếu trên lớp (phím → / Space: tiếp · F: toàn màn hình). Học viên xem lại khi chương được mở.",
                         "gv": {"giao_an": f"chuong-{c}/bai-giang/{ga[0].name}" if ga else None, "dap_an": dap_an_chung}})
        for f in sorted((C / "thuc-hanh").glob("*.html"), key=lambda p: (p.name.startswith("BTL"), _nat(p))):   # TH trước, BTL sau
            t = _title(f)
            ma, _, ten = t.partition(" · ")
            src = f.read_text(encoding="utf-8")
            tep = sorted({f"chuong-{c}/" + m for m in re.findall(r'href="\.\./(tep-mau/[^"]+)"', src)})
            key = ma.replace(" ", "")
            da = [f"chuong-{c}/dap-an-GV/{g.name}" for g in sorted((C / "dap-an-GV").glob("*")) if key in g.name.replace(" ", "")]
            cham = CHAM_PHIEU.get(ma, [])
            mo_ta = ("Nộp tệp lên hệ thống: bài " + ", ".join(cham) + " (chấm tự động, nộp nhiều lần, tính điểm cao nhất).") if cham else \
                "Nộp sản phẩm theo phiếu; giáo viên chấm theo tiêu chí trên phiếu."
            tl = re.search(r"(\d+(?:[.,]\d+)?)\s*giờ\s*\((\d+)\s*phút\)", re.sub(r"<[^>]+>", " ", src))   # thời lượng ghi trên phiếu
            buoc.append({"loai": "btl" if ma.startswith("BTL") else "thuc_hanh", "ma": ma, "ten": ten or t,
                         "file": f"chuong-{c}/thuc-hanh/{f.name}", "thoi_luong": tl.group(0) if tl else "",
                         "tep": tep, "cham": cham, "mo_ta": mo_ta, "gv": {"dap_an": da}})
        buoc.append({"loai": "on_tap", "ten": f"Ôn tập trắc nghiệm Chương {c}", "cham": [f"TN{c}"],
                     "mo_ta": "Mỗi lượt 20 câu rút ngẫu nhiên từ 40 câu của chương; làm nhiều lần, xem đáp án sau khi nộp."})
        de = lambda *n: [f"07_kiem-tra-thi/{x}" for x in n]                      # noqa: E731
        da_kt = de("dap-an-GV/Dap_an_cac_de_kiem_tra_va_thi.docx")
        if c == 2:
            buoc.append({"loai": "kiem_tra", "ma": "KTTX", "ten": "Kiểm tra thường xuyên (hệ số 1)", "thoi_luong": "20 phút", "cham": ["KTTN01"],
                         "mo_ta": "20 câu trắc nghiệm Chương 1–2 làm trên web; mỗi học viên một đề rút ngẫu nhiên, 1 lần làm.",
                         "gv": {"de": de("KTTX_De_01.docx", "KTTX_De_02.docx"), "dap_an": da_kt,
                                "ghi_chu": "Cài đặt → Phát đề: phát KTTN01 rồi mở bộ “Kiểm tra trắc nghiệm”. Đề in dùng khi phòng máy gặp sự cố."}})
        if c == 3:
            buoc.append({"loai": "kiem_tra", "ma": "KTĐK1", "ten": "Kiểm tra định kỳ 1 (hệ số 2)", "thoi_luong": "120 phút", "cham": ["KTTN02"],
                         "mo_ta": "Phần I: 30 câu trắc nghiệm trên web (30 phút, 3 điểm). Phần II: thực hành 90 phút (7 điểm) theo đề, nộp sản phẩm cho giáo viên.",
                         "gv": {"de": de("KTDK1_De_01.docx", "KTDK1_De_02.docx"), "dap_an": da_kt,
                                "ghi_chu": "Ẩn KTTN01 (Quản lý đề trắc nghiệm) trước khi phát KTTN02 để hệ thống không chia lẫn 2 đề."}})
        if c == 5:
            buoc.append({"loai": "kiem_tra", "ma": "KTĐK2", "ten": "Kiểm tra định kỳ 2 (hệ số 2): Word 4 · Excel 4 · PowerPoint 2", "thoi_luong": "120 phút",
                         "cham": ["KTW01", "KTW02", "KTE01", "KTE02", "KTP01", "KTP02"],
                         "mo_ta": "Mỗi học viên nhận 1 đề (01 hoặc 02) cho cả 3 phần; tải tệp kèm đề trên trang làm bài, nộp từng phần lên hệ thống.",
                         "gv": {"de": de("KTDK2_De_01.docx", "KTDK2_De_02.docx"), "dap_an": da_kt + de("dap-an-GV/KTDK2_01_Du_lieu_DAP_AN.xlsx", "dap-an-GV/KTDK2_02_Du_lieu_DAP_AN.xlsx"),
                                "ghi_chu": "Phát đề theo kiểu “lần lượt” cho cả 3 bộ để mỗi học viên cùng số đề. Điểm KTĐK2 = Word×0,4 + Excel (đã chấm thang 4) + PowerPoint×0,2 (Word, PowerPoint thang 10). "
                                           "Đường kẻ, PDF, tên tệp, lọc dữ liệu: giáo viên kiểm tra thêm."}})
        chuong.append({"so": c, "ten": TEN_CHUONG[c], "gio": {"lt": lt, "th": th, "btl": btl, "kt": kt}, "buoc": buoc})
    chuong.append({"so": 6, "nhan": "Kết thúc môn ·", "ten": "Ôn tập và thi", "gio": {}, "buoc": [
        {"loai": "on_tap", "ten": "Ôn tập tổng hợp toàn môn", "cham": ["TN6"], "mo_ta": "40 câu (8 câu/chương), 40 phút, làm nhiều lần."},
        {"loai": "thi", "ten": "Thi kết thúc môn (đề xuất): Phần I trắc nghiệm 4 điểm · Phần II Word 3 · Excel 3", "thoi_luong": "90 phút",
         "cham": ["THITN01", "KTHPW01", "KTHPW02", "KTHP01", "KTHP02"],
         "mo_ta": "Hình thức, thời gian thi chính thức theo quyết định của Học viện.",
         "gv": {"de": [f"07_kiem-tra-thi/THI_De_mau_0{i}.docx" for i in (1, 2)],
                "dap_an": ["07_kiem-tra-thi/dap-an-GV/Dap_an_cac_de_kiem_tra_va_thi.docx", "07_kiem-tra-thi/dap-an-GV/Ngan_hang_cau_hoi_co_dap_an.xlsx"],
                "ghi_chu": "[CẦN GV XÁC NHẬN] hình thức thi. Điểm thi = trắc nghiệm (thang 4) + Word×0,3 (thang 10) + Excel (thang 3)."}}]})
    m = {"ma": MA_MON, "ten": f"{MON} (trình độ trung cấp)", "don_vi": DON_VI, "tong_gio": sum(sum(v) for v in PHAN_BO.values()),
         "quy_trinh": ["Trình chiếu bài giảng (LT)", "Mở chương cho học viên: phiếu + tệp mẫu", "Học viên thực hành, nộp bài chấm tự động",
                       "Ôn tập trắc nghiệm cuối chương", "Kiểm tra: phát đề → mở bộ kiểm tra", "Xem bảng điểm, xuất Excel"],
         "chuong": chuong}
    for ch in chuong:                                            # bài chấm nêu trong lộ trình phải có trong gói
        for b in ch["buoc"]:
            for ex in b.get("cham", []):
                assert ex in DANG_KY, f"Lộ trình nêu {ex} nhưng chưa xuất"
            for f in [b.get("file")] + b.get("tep", []) + [((b.get("gv") or {}).get("giao_an"))] + (b.get("gv") or {}).get("dap_an", []) + (b.get("gv") or {}).get("de", []):
                assert not f or (HL / f).exists(), f"Thiếu tệp học liệu {f}"
    (HL / "khoa-hoc.json").write_text(json.dumps(m, ensure_ascii=False, indent=1), encoding="utf-8")
    return m


# =============================================================== CẤU HÌNH CHẠY
def cau_hinh_chay():
    ex_file = DATA / "exercises.json"
    meta = json.loads(ex_file.read_text(encoding="utf-8")) if ex_file.exists() else {}
    for ex, t in TITLES.items():
        meta.setdefault(ex, {})["title"] = t
    ex_file.write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
    acc = DATA / "access.json"
    if not acc.exists():                                         # lần đầu: chưa mở chương nào, chưa mở bộ kiểm tra/thi
        acc.write_text(json.dumps({"chapters_open": [], "lessons_open": False}, indent=2), encoding="utf-8")
    CRIT.mkdir(parents=True, exist_ok=True)
    for f in ("README_TIEU_CHI.md",):
        if (REPO / "criteria" / f).exists():
            shutil.copy2(REPO / "criteria" / f, CRIT / f)
    for ex, mx in (("KTE01", 4), ("KTE02", 4), ("KTHP01", 3), ("KTHP02", 3)):    # Excel: thang điểm theo đề in
        p = CRIT / f"{ex}.json"
        if not p.exists():
            p.write_text(json.dumps({"exercise": ex, "max_score": mx, "groups": {}}, indent=2), encoding="utf-8")
    chep_nen_tang()
    (OUT / "chay_cham_office.bat").write_text(BAT, encoding="utf-8")
    (OUT / "dung_cham_office.bat").write_text(BAT_STOP, encoding="utf-8")
    (OUT / "README.md").write_text(README_GOI.format(out=OUT, repo=REPO), encoding="utf-8")


def chep_nen_tang():
    """Chép mã nền tảng (server/, grader/) vào gói để gói chạy độc lập: ROOT của nền tảng = thư mục gói,
    nên data/ và criteria/ của gói là mặc định. node_modules chỉ chép khi gói chưa có (60 MB, có module biên dịch)."""
    for d in ("server", "grader"):
        src, dst = REPO / d, OUT / d
        for f in src.rglob("*"):
            rel = f.relative_to(src)
            if any(p in ("node_modules", "__pycache__") for p in rel.parts) or f.suffix == ".pyc":
                continue
            t = dst / rel
            if f.is_dir():
                t.mkdir(parents=True, exist_ok=True)
            elif not t.exists() or t.stat().st_mtime < f.stat().st_mtime or t.stat().st_size != f.stat().st_size:
                t.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(f, t)
        for t in sorted(dst.rglob("*"), reverse=True):             # xóa tệp đã bỏ ở nguồn
            rel = t.relative_to(dst)
            if any(p in ("node_modules", "__pycache__") for p in rel.parts):
                continue
            if not (src / rel).exists():
                t.unlink() if t.is_file() else t.rmdir()
    nm = OUT / "server" / "node_modules"
    if not nm.exists() and (REPO / "server" / "node_modules").exists():
        shutil.copytree(REPO / "server" / "node_modules", nm)


BAT = r"""@echo off
rem ==== He thong cham bai – bo giao an Tin hoc trung cap (tu sinh boi cong-cu/gen_cham_office.py) ====
chcp 65001 >nul
set "GOI=%~dp0"
set "CHAM_DATA_DIR=%GOI%data"
set "CHAM_CRITERIA_DIR=%GOI%criteria"
set "LESSON_DIR=%GOI%hoc-lieu"
set PORT=8081
set GRADER_PORT=5051
set STREAM_PORT=8891
set GRADER_WORKERS=2
set GRADER_TIMEOUT=30
title Cham bai Tin hoc trung cap - cong %PORT%
if not exist "%CHAM_DATA_DIR%\logs" mkdir "%CHAM_DATA_DIR%\logs"
cd /d "%GOI%server"
echo Trang hoc vien: http://localhost:%PORT%   ·   Giao vien: http://localhost:%PORT%/teacher.html
echo Nhat ky: %CHAM_DATA_DIR%\logs\server.log  ·  Dong cua so nay de tat.
node index.js >> "%CHAM_DATA_DIR%\logs\server.log" 2>&1
"""

BAT_STOP = r"""@echo off
rem Tat may chu bo trung cap (cong 8081) – chi goi duoc tu chinh may cham
curl -s -X POST http://127.0.0.1:8081/internal/shutdown
"""

README_GOI = """# Gói chấm tự động – Tin học trình độ trung cấp

Sinh tự động bởi `cong-cu/gen_cham_office.py` của bộ giáo án (đừng sửa tay: lần sinh sau ghi đè, trừ `data/app.db`,
`data/access.json`, bài nộp và cài đặt của giáo viên).

- Chạy: `chay_cham_office.bat` → học viên http://<máy GV>:8081, giáo viên http://localhost:8081/teacher.html
  (mật khẩu mặc định `giaovien` – đổi ngay ở Cài đặt).
- Gói chạy độc lập: `server/` (Node, có sẵn `node_modules`) và `grader/` (Python) được chép từ `{repo}`
  (nhánh `trung-cap-trac-nghiem`) mỗi lần sinh gói. Sửa nền tảng thì sửa ở `{repo}` rồi sinh lại gói.
- Máy chạy cần: Node.js, Python 3 + `pip install -r grader\\requirements.txt`, Office 2013 trở lên.
- Tài khoản: giáo viên chỉ có **mật khẩu** (không có tên đăng nhập), học viên do giáo viên tạo ở menu **Sinh viên**.
- Thêm thư mục `{out}\\data\\work` vào **Trusted Locations** của Word, Excel, PowerPoint (File → Options → Trust Center)
  để Office không mở bài nộp ở Protected View.
- Quy trình trên lớp: Giáo viên → **Lộ trình môn học** (mở chương, trình chiếu, phiếu, đáp án) → học viên vào **Lộ trình học**
  (phiếu, tệp mẫu) → làm bài chấm tự động → ôn tập trắc nghiệm → kiểm tra (Cài đặt → Phát đề, mở bộ Kiểm tra).
"""


# =============================================================== KIỂM TRA BẰNG BỘ CHẤM (Office 2013 qua COM)
def sua_tieu_chi(ex):
    """Bộ chấm Word kiểm "in đậm" theo cả đoạn: đoạn chỉ đậm cụm từ đầu (TH 5.1 "Thứ nhất…") bỏ kiểm đậm (GV xem bằng mắt)."""
    p = CRIT / f"{ex}.json"
    c = json.loads(p.read_text(encoding="utf-8"))
    n = 0
    for k in c["criteria"]:
        if any(t.startswith("Thứ ") for t in (k.get("scope") or {}).get("texts", [])):
            before = len(k["checks"])
            k["checks"] = [x for x in k["checks"] if x.get("property") != "bold"]
            n += before - len(k["checks"])
    if n:
        p.write_text(json.dumps(c, ensure_ascii=False, indent=2), encoding="utf-8")


def kiem_tra():
    env = dict(os.environ, CHAM_DATA_DIR=str(DATA), CHAM_CRITERIA_DIR=str(CRIT), PYTHONIOENCODING="utf-8")
    g = OUT / "grader"                                           # bản đã chép vào gói
    ok = True

    def run(*args):
        r = subprocess.run([sys.executable, *map(str, args)], cwd=str(OUT), env=env, capture_output=True, text=True, encoding="utf-8")
        return r.returncode, (r.stdout or "") + (r.stderr or "")

    for ex in [e for e in DANG_KY if pre(e) in ("W", "KTW", "KTHPW")]:
        code, out = run(g / "make_criteria.py", ex, "--final", "--force")
        print(f"  tiêu chí {ex}: {'OK' if code == 0 else 'LỖI'}  {out.strip().splitlines()[-1] if out.strip() else ''}")
        ok &= code == 0
        if code == 0:
            sua_tieu_chi(ex)
        code, out = run(g / "grade_cli.py", ex, dich(ex))
        line = (out.strip().splitlines() or [""])[0]
        m = re.search(r"([\d.]+)/([\d.]+) điểm", line)
        full = bool(m) and abs(float(m.group(1)) - float(m.group(2))) < 1e-6
        print(f"  tự chấm {ex}: {line}  {'ĐẠT' if full else 'CHƯA ĐẠT TỐI ĐA'}")
        ok &= full
    for ex in [e for e in DANG_KY if pre(e) in ("E", "KTE", "KTHP")]:
        code, out = run(g / "excel_cli.py", ex, "--self")
        line = (out.strip().splitlines() or [""])[0]
        m = re.search(r"([\d.]+)/([\d.]+) điểm", line)
        full = bool(m) and abs(float(m.group(1)) - float(m.group(2))) < 1e-6
        print(f"  tự chấm {ex}: {line}  {'ĐẠT' if full else 'CHƯA ĐẠT TỐI ĐA'}")
        if not full:
            print(out)
        ok &= full
    if not A.khong_pptx:
        for ex in [e for e in DANG_KY if pre(e) in ("PP", "KTP")]:
            code, out = run(g / "ppt_cli.py", ex, "--self")
            line = (out.strip().splitlines() or [""])[0]
            m = re.search(r"([\d.]+)/([\d.]+) điểm", line)
            full = bool(m) and abs(float(m.group(1)) - float(m.group(2))) < 1e-6
            print(f"  tự chấm {ex}: {line}  {'ĐẠT' if full else 'CHƯA ĐẠT TỐI ĐA'}")
            if not full:
                print(out)
            ok &= full
    ok &= kiem_tra_excel_com()
    return ok


def kiem_tra_excel_com():
    """Mở đáp án bằng Excel, tính lại, so cột H..S với lib_du_lieu.tinh (giống quy trình kiểm tra đáp án TH 5.4)."""
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    sai = 0
    try:
        for ex, dl, ngan in [("E01", DL, False)] + [(e, tao_du_lieu(*DE_DU_LIEU[m]), e.startswith("KTHP"))
                                                    for e, m in (("KTE01", "KTDK2_01"), ("KTE02", "KTDK2_02"), ("KTHP01", "THI_01"), ("KTHP02", "THI_02"))]:
            wb = xl.Workbooks.Open(str(dich(ex)))
            xl.CalculateFull()
            ws = wb.Worksheets("Đáp án")
            kq = [tinh(r) for r in dl]
            qs = [k[9] for k in kq]
            for i, (r, k) in enumerate(zip(dl, kq)):
                row = 3 + i
                mong = [k[0], k[1], k[2], k[3], k[4], k[5], k[6], k[7], k[8], k[9], k[10], 1 + sum(1 for x in qs if x > k[9])]
                for j, v in enumerate(mong, 8):
                    if ngan and j == 18:
                        continue
                    got = ws.Cells(row, j).Value
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        bad = got is None or abs(float(got) - float(v)) > 1e-9
                    else:
                        bad = str(got) != str(v)
                    if bad:
                        sai += 1
                        print(f"    {ex} {ws.Cells(row, j).Address}: Excel={got!r} Python={v!r}")
            L = bo_cuc(len(dl))
            v, vp = gia_tri_tk(dl, kq)
            for kk, val in enumerate(v):
                if ngan and kk < 5:
                    continue
                got = ws.Cells(L["rs"] + 1 + kk, 4).Value
                if got is None or abs(float(got) - float(val)) > 1e-9:
                    sai += 1
                    print(f"    {ex} thống kê dòng {L['rs'] + 1 + kk}: Excel={got!r} Python={val!r}")
            for kk, (ph, n_, l_) in enumerate(vp):
                for col, val in ((4, n_), (5, l_)):
                    got = ws.Cells(L["rp"] + 1 + kk, col).Value
                    if got is None or abs(float(got) - float(val)) > 1e-9:
                        sai += 1
                        print(f"    {ex} phường {ph}: Excel={got!r} Python={val!r}")
            wb.Close(False)
    finally:
        xl.Quit()
    print(f"  Excel tính lại đáp án: {'0 sai khác' if not sai else f'{sai} sai khác'}")
    return sai == 0


# ===============================================================
print(f"Gói CHAM-OFFICE → {OUT}")
xuat_word()
print("  Word: W1, W2, KTW01–02, KTHPW01–02")
xuat_excel()
print("  Excel: E01, KTE01–02, KTHP01–02")
xuat_ppt()
print("  PowerPoint: PP1, KTP01–02")
xuat_trac_nghiem()
print(f"  Trắc nghiệm: TN1–TN6, KTTN01–02, THITN01 ({len(NH)} câu)")
chep_hoc_lieu()
m = khoa_hoc()
print(f"  Học liệu + lộ trình: {sum(len(c['buoc']) for c in m['chuong'])} bước / {len(m['chuong'])} mục")
cau_hinh_chay()
if A.kiem_tra:
    print("Kiểm tra bằng bộ chấm CHAM-OFFICE:")
    if not kiem_tra():
        sys.exit("KIỂM TRA CHƯA ĐẠT")
print(f"Xong: {len(DANG_KY)} bài chấm.")
