# -*- coding: utf-8 -*-
"""Dữ liệu GIẢ ĐỊNH "danh sách cơ sở được kiểm tra an toàn PCCC" dùng chung cho Chương 5 (TH 5.4–5.6, BTL 5B)
và đề kiểm tra định kỳ 2. Định mức m²/bình là SỐ GIẢ ĐỊNH để luyện hàm, không phải quy chuẩn."""
import random
from decimal import Decimal, ROUND_HALF_UP

from openpyxl.styles import Font

from lib_xlsx import new, sheet
LOAI = [("KD", "Cửa hàng kinh doanh", "Cửa hàng"), ("NH", "Nhà hàng, quán ăn", "Nhà hàng"), ("NT", "Nhà trọ, nhà cho thuê", "Nhà trọ"),
        ("XU", "Xưởng sản xuất nhỏ", "Xưởng"), ("VP", "Văn phòng", "Văn phòng")]
DINH_MUC = {"KD": 50, "NH": 40, "NT": 50, "XU": 30, "VP": 75}   # m² tối đa cho 1 bình – SỐ GIẢ ĐỊNH để luyện tập
PHUONG = ["P01", "P02", "P03", "P04"]


def r1(x, nd=0):
    """ROUND kiểu Excel (làm tròn nửa lên, xa số 0)."""
    q = Decimal(1).scaleb(-nd)
    return float(Decimal(str(x)).quantize(q, rounding=ROUND_HALF_UP))


def tao_du_lieu(n, seed):
    rd = random.Random(seed)
    rows, dem = [], {}
    for i in range(n):
        lo = rd.choice(LOAI)
        ph = rd.choice(PHUONG)
        dem[lo[0]] = dem.get(lo[0], 0) + 1
        so = rd.randint(1, 250)
        ma = f"{lo[0]}-{ph}-{so:03d}"
        dt = rd.choice(range(40, 601, 5))
        can = r1(dt / DINH_MUC[lo[0]])
        binh = max(0, int(can + rd.choice([-2, -1, 0, 0, 0, 1, 1, 2])))
        loi = rd.choice([0, 0, 0, 1, 1, 2, 2, 3, 4, 5])
        diem = round(rd.uniform(4.0, 9.9), 3)
        rows.append([i + 1, ma, f"{lo[2]} số {i + 1:02d} (giả định)", dt, binh, loi, diem])
    return rows


def tinh(row):
    """Kết quả mong đợi cho các cột H..S (trừ hạng)."""
    _, ma, _, dt, binh, loi, diem = row
    lo, ph, so = ma[:2], ma[3:6], ma[-3:]
    ten = dict((a, b) for a, b, _ in LOAI)[lo]
    dm = DINH_MUC[lo]
    can = r1(dt / dm)
    du = "Đủ" if binh >= can else "Thiếu"
    kq = "Đạt" if (loi == 0 and binh >= can) else ("Không đạt" if loi >= 3 else "Khắc phục")
    lai = "Có" if (loi >= 3 or binh < can) else "Không"
    q = r1(diem, 1)
    xl = "Xuất sắc" if q >= 9 else "Tốt" if q >= 8 else "Khá" if q >= 6.5 else "Trung bình" if q >= 5 else "Yếu"
    return [lo, ten, ph, so, dm, can, du, kq, lai, q, xl]


DL = tao_du_lieu(20, 2026)
KQ = [tinh(r) for r in DL]
QS = [k[9] for k in KQ]
HANG = [1 + sum(1 for x in QS if x > q) for q in QS]

HEAD_GOC = ["STT", "Mã cơ sở", "Tên cơ sở (giả định)", "Diện tích (m²)", "Số bình hiện có", "Số lỗi phát hiện", "Điểm tự kiểm tra"]
HEAD_TINH = ["Mã loại (LEFT)", "Loại hình (VLOOKUP)", "Phường (MID)", "Số thứ tự (RIGHT)", "Định mức m²/bình (HLOOKUP)", "Số bình cần (ROUND)",
             "Đủ bình? (IF)", "Kết quả (IF + AND)", "Cần kiểm tra lại? (IF + OR)", "Điểm làm tròn (ROUND)", "Xếp loại (IFS hoặc IF lồng)", "Hạng (RANK)"]
R0, N = 3, len(DL)
R1 = R0 + N - 1


def cong_thuc(r, r0=None, r1_=None):
    r0, r1_ = r0 or R0, r1_ or R1
    return [f"=LEFT(B{r},2)", f"=VLOOKUP(H{r},BangThamChieu!$A$3:$B$7,2,0)", f"=MID(B{r},4,3)", f"=RIGHT(B{r},3)",
            f"=HLOOKUP(H{r},BangThamChieu!$B$10:$F$11,2,0)", f"=ROUND(D{r}/L{r},0)", f'=IF(E{r}>=M{r},"Đủ","Thiếu")',
            f'=IF(AND(F{r}=0,E{r}>=M{r}),"Đạt",IF(F{r}>=3,"Không đạt","Khắc phục"))', f'=IF(OR(F{r}>=3,E{r}<M{r}),"Có","Không")',
            f"=ROUND(G{r},1)", f'=IF(Q{r}>=9,"Xuất sắc",IF(Q{r}>=8,"Tốt",IF(Q{r}>=6.5,"Khá",IF(Q{r}>=5,"Trung bình","Yếu"))))',
            f"=RANK(Q{r},$Q${r0}:$Q${r1_},0)"]


def tk_cong_thuc(R0, R1):
    tk = [("Tổng diện tích (m²)", f"=SUM(DuLieu!D{R0}:D{R1})"), ("Số cơ sở (đếm theo cột Diện tích)", f"=COUNT(DuLieu!D{R0}:D{R1})"),
      ("Điểm trung bình (làm tròn 2 chữ số)", f"=ROUND(AVERAGE(DuLieu!Q{R0}:Q{R1}),2)"), ("Điểm cao nhất", f"=MAX(DuLieu!Q{R0}:Q{R1})"),
      ("Điểm thấp nhất", f"=MIN(DuLieu!Q{R0}:Q{R1})"), ("Số cơ sở Đạt", f'=COUNTIF(DuLieu!O{R0}:O{R1},"Đạt")'),
      ("Số cơ sở Khắc phục", f'=COUNTIF(DuLieu!O{R0}:O{R1},"Khắc phục")'), ("Số cơ sở Không đạt", f'=COUNTIF(DuLieu!O{R0}:O{R1},"Không đạt")')]
    tk_ph = [(ph, f'=COUNTIF(DuLieu!J{R0}:J{R1},"{ph}")', f'=SUMIF(DuLieu!J{R0}:J{R1},"{ph}",DuLieu!F{R0}:F{R1})') for ph in PHUONG]
    return tk, tk_ph


TK, TK_PH = tk_cong_thuc(R0, R1)


def gia_tri_tk(dl, kq):
    qs = [k[9] for k in kq]
    v = [sum(r[3] for r in dl), len(dl), r1(sum(qs) / len(qs), 2), max(qs), min(qs)] + [sum(1 for k in kq if k[7] == x) for x in ("Đạt", "Khắc phục", "Không đạt")]
    vp = [(ph, sum(1 for k in kq if k[2] == ph), sum(r[5] for r, k in zip(dl, kq) if k[2] == ph)) for ph in PHUONG]
    return v, vp


TKV, TKP = gia_tri_tk(DL, KQ)


def bang_tham_chieu(wb):
    ws = sheet(wb, "BangThamChieu", "BẢNG 1 – MÃ LOẠI HÌNH (dùng VLOOKUP)", ["Mã loại", "Loại hình"], [[a, b] for a, b, _ in LOAI], widths=[34, 28, 10, 10, 10, 10], freeze=False)
    ws.cell(9, 1, "BẢNG 2 – ĐỊNH MỨC (dùng HLOOKUP) – SỐ GIẢ ĐỊNH để luyện tập, KHÔNG phải quy chuẩn PCCC").font = Font(bold=True, size=12)
    ws.cell(10, 1, "Mã loại")
    ws.cell(11, 1, "Diện tích tối đa cho 1 bình (m²)")
    for j, (a, _, _) in enumerate(LOAI, 2):
        ws.cell(10, j, a)
        ws.cell(11, j, DINH_MUC[a])
    return ws


def file_excel(path, dl, dap_an=False, tieu_de=None):
    r1_ = R0 + len(dl) - 1
    tk, tk_ph = tk_cong_thuc(R0, r1_)
    wb = new()
    ws = sheet(wb, "DuLieu", tieu_de or "DANH SÁCH CƠ SỞ ĐƯỢC KIỂM TRA AN TOÀN PCCC – DỮ LIỆU GIẢ ĐỊNH để luyện tập Excel",
               HEAD_GOC + HEAD_TINH, [r + [None] * 12 for r in dl],
               widths=[5, 14, 26, 10, 10, 10, 10, 9, 22, 9, 9, 12, 10, 10, 12, 12, 10, 14, 8], first=True)
    if dap_an:
        for i in range(len(dl)):
            for j, f in enumerate(cong_thuc(R0 + i, R0, r1_), 8):
                ws.cell(R0 + i, j, f)
    bang_tham_chieu(wb)
    t = sheet(wb, "ThongKe", "THỐNG KÊ – nhập công thức vào cột B (và C ở bảng theo phường)", ["Chỉ tiêu", "Giá trị", "Tỷ lệ % trên tổng số cơ sở"],
              [[a, f if dap_an else None, None] for a, f in tk], widths=[40, 14, 22], freeze=False)
    if dap_an:
        for k in (8, 9, 10):  # dòng Đạt / Khắc phục / Không đạt
            t.cell(k, 3, f"=ROUND(B{k}/$B$4*100,1)")
    t.cell(12, 1, "Theo phường")
    t.cell(12, 2, "Số cơ sở (COUNTIF)")
    t.cell(12, 3, "Tổng số lỗi (SUMIF)")
    for i, (ph, f1, f2) in enumerate(tk_ph, 13):
        t.cell(i, 1, ph)
        if dap_an:
            t.cell(i, 2, f1)
            t.cell(i, 3, f2)
    wb.save(path)




def hang(kq):
    qs = [k[9] for k in kq]
    return [1 + sum(1 for x in qs if x > q) for q in qs]


# Dữ liệu Excel của đề KTĐK2 và đề thi mẫu: mã đề -> (số cơ sở, seed)
DE_DU_LIEU = {"KTDK2_01": (15, 3001), "KTDK2_02": (15, 3002), "THI_01": (12, 4001), "THI_02": (12, 4002)}

# TH 5.6 – đề cương 8 slide dùng số liệu thống kê giả định của TH 5.4
DE_CUONG_TH56 = [("1. Slide tựa đề", "Kết quả đợt kiểm tra an toàn PCCC tại khu dân cư – Người trình bày: Họ tên, Lớp."),
       ("2. Slide nội dung", "Mục đích đợt kiểm tra · Kết quả chung · Kết quả theo phường · Lỗi thường gặp · Kiến nghị."),
       ("3. Mục đích", "Rà soát an toàn PCCC tại các cơ sở kinh doanh, nhà trọ, xưởng nhỏ, văn phòng trên địa bàn 4 phường (giả định); hướng dẫn khắc phục."),
       ("4. Kết quả chung", f"Kiểm tra {TKV[1]} cơ sở, tổng diện tích {TKV[0]} m². Đạt: {TKV[5]} · Khắc phục: {TKV[6]} · Không đạt: {TKV[7]}. Điểm tự kiểm tra trung bình {TKV[2]}."),
       ("5. Theo phường (SmartArt hoặc bảng)", " · ".join(f"{ph}: {n} cơ sở, {l} lỗi" for ph, n, l in TKP)),
       ("6. Lỗi thường gặp", "Thiếu bình chữa cháy so với diện tích · Ổ cắm, dây điện cũ · Lối thoát nạn bị che chắn · Sạc xe điện sát vật dễ cháy."),
       ("7. Kiến nghị", "Tái kiểm tra các cơ sở Không đạt sau 15 ngày · Phát tài liệu tuyên truyền · Hướng dẫn tự kiểm tra định kỳ."),
       ("8. Slide kết thúc", "Thông điệp: “An toàn PCCC – bắt đầu từ mỗi nhà” · Gọi 114 khi có cháy · Cảm ơn, mời câu hỏi.")]
