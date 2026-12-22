# -*- coding: utf-8 -*-
"""Ngân hàng câu hỏi trắc nghiệm, đề kiểm tra thường xuyên, định kỳ 1, định kỳ 2, đề thi mẫu và đáp án.
Đề đặt trong 07_kiem-tra-thi (thư mục bị chặn truy cập web bằng .htaccess); đáp án trong 07_kiem-tra-thi/dap-an-GV."""
import random

from docx import Document

from cau_hinh import ROOT, MA_MON
from lib_docx import new_doc, title, h, p as dp, bullets, table, save
from lib_du_lieu import tao_du_lieu, tinh, hang, file_excel, gia_tri_tk, cong_thuc, R0, DE_DU_LIEU
from lib_xlsx import new, sheet

KT = ROOT / "07_kiem-tra-thi"
DA = KT / "dap-an-GV"
ABCD = "ABCD"

from lib_vanban import VB
from lib_ngan_hang import NH  # 200 câu, (chương, mức, câu, [ĐÚNG, sai, sai, sai])


def tron(qs, seed):
    """Trả về [(chương, mức, câu, 4 phương án đã trộn, chữ đáp án)], trộn thứ tự câu và phương án."""
    rd = random.Random(seed)
    out = []
    for c, m, q, opts in qs:
        idx = [0, 1, 2, 3]
        rd.shuffle(idx)
        out.append((c, m, q, [opts[i] for i in idx], ABCD[idx.index(0)]))
    return out


def chon(chuongs, so_moi_chuong, seed):
    rd = random.Random(seed)
    ds = []
    for c in chuongs:
        ds += rd.sample([q for q in NH if q[0] == c], so_moi_chuong)
    rd.shuffle(ds)
    return tron(ds, seed + 7)


def dau_de(d, ten, de_so, thoi_gian, hinh_thuc, ghi_chu=None):
    title(d, f"{ten} – ĐỀ SỐ {de_so:02d}", f"Môn: Tin học (mã {MA_MON}) · Trình độ trung cấp · Thời gian: {thoi_gian} · Hình thức: {hinh_thuc}")
    dp(d, "Họ và tên: ………………………………………… Lớp: ……………… Mã học viên: ……………")
    if ghi_chu:
        dp(d, f"__{ghi_chu}__")


def phan_trac_nghiem(d, qs, diem_moi_cau):
    for i, (_, _, q, opts, _) in enumerate(qs, 1):
        dp(d, f"**Câu {i}.** {q}")
        for k, o in zip(ABCD, opts):
            dp(d, f"    {k}. {o}")
    dp(d, f"__Mỗi câu đúng {diem_moi_cau:g} điểm. Chọn 1 phương án đúng nhất.__")


def bang_dap_an(d, qs):
    rows, row = [], []
    for i, x in enumerate(qs, 1):
        row += [str(i), x[4]]
        if len(row) == 10:
            rows.append(row)
            row = []
    if row:
        rows.append(row + [""] * (10 - len(row)))
    table(d, ["Câu", "ĐA"] * 5, rows, widths=[1.2, 1.2] * 5, size=10)


DA_ALL = new_doc()
title(DA_ALL, "ĐÁP ÁN, HƯỚNG DẪN CHẤM CÁC ĐỀ KIỂM TRA VÀ ĐỀ THI MẪU", "CHỈ DÀNH CHO GIÁO VIÊN – lưu trong thư mục bảo mật")

# ---------------------------------------------------------------- KIỂM TRA THƯỜNG XUYÊN
h(DA_ALL, "1. Kiểm tra thường xuyên (hệ số 1) – 20 câu, 20 phút, Chương 1–2")
for de in (1, 2):
    qs = chon([1, 2], 10, 100 + de)
    d = new_doc(header_text="KIỂM TRA THƯỜNG XUYÊN – MÔN TIN HỌC (TRÌNH ĐỘ TRUNG CẤP)")
    dau_de(d, "ĐỀ KIỂM TRA THƯỜNG XUYÊN", de, "20 phút", "Trắc nghiệm 20 câu", "Nội dung: Chương 1, Chương 2. Học viên không sử dụng tài liệu. Có thể làm trên hệ thống chấm (bài KTTN01, mỗi học viên một đề rút ngẫu nhiên); đề in dùng dự phòng.")
    phan_trac_nghiem(d, qs, 0.5)
    save(d, KT / f"KTTX_De_{de:02d}.docx")
    h(DA_ALL, f"KTTX – Đề số {de:02d}", 2)
    bang_dap_an(DA_ALL, qs)
dp(DA_ALL, "Thang điểm 10: mỗi câu 0,5 điểm.")

# ---------------------------------------------------------------- KIỂM TRA ĐỊNH KỲ 1
CHU_DE_1 = {1: "An toàn khi sạc xe điện tại nhà ở", 2: "Phòng cháy do sự cố điện trong gia đình"}
TH_SC = {1: [("Máy tính phòng học bật nguồn nhưng màn hình đen, đèn màn hình màu cam.", "Phần cứng"),
             ("Nhận email “Phòng Đào tạo” yêu cầu xác minh tài khoản trong 2 giờ, kèm tệp ThongBao.pdf.exe.", "An toàn thông tin")],
         2: [("Wi-Fi ký túc xá hiện “Đã kết nối, không có Internet” trên cả điện thoại và máy tính.", "Đường truyền"),
             ("Máy tính văn phòng hiện thông báo đòi tiền chuộc, các tệp Word bị đổi đuôi lạ.", "An toàn thông tin")]}
h(DA_ALL, "2. Kiểm tra định kỳ 1 (hệ số 2) – 120 phút: Phần I trắc nghiệm 30 câu (30 phút, 3 điểm) + Phần II thực hành (90 phút, 7 điểm)")
for de in (1, 2):
    qs = chon([1, 2, 3], 10, 200 + de)
    d = new_doc(header_text="KIỂM TRA ĐỊNH KỲ 1 – MÔN TIN HỌC (TRÌNH ĐỘ TRUNG CẤP)")
    dau_de(d, "ĐỀ KIỂM TRA ĐỊNH KỲ 1", de, "120 phút", "Kết hợp trắc nghiệm và thực hành", "Nội dung: Chương 1–3. Phần I có thể làm trên hệ thống chấm (bài KTTN02).")
    h(d, "PHẦN I. TRẮC NGHIỆM (30 phút – 3 điểm)")
    phan_trac_nghiem(d, qs, 0.1)
    h(d, "PHẦN II. THỰC HÀNH (90 phút – 7 điểm)")
    dp(d, f"Chủ đề: **{CHU_DE_1[de]}**. Tạo thư mục `MaHV_KTDK1` và lưu mọi tệp bài làm vào đó.")
    dp(d, "**Câu 1 (2 điểm).** Tìm 3 nguồn thông tin về chủ đề, trong đó ít nhất 1 nguồn của cơ quan nhà nước. Lập bảng (Word hoặc Excel) gồm: tên nguồn, cơ quan/tác giả, ngày đăng, đường dẫn, câu lệnh tìm kiếm đã dùng (ít nhất 2 kỹ thuật khác nhau), điểm CRAAP từng tiêu chí (0–2), kết luận dùng/loại và lý do.")
    dp(d, "**Câu 2 (3 điểm).** Thiết kế 1 infographic khổ dọc (Canva hoặc PowerPoint) cho người dân về chủ đề: tối thiểu 4 khối nội dung, có lời kêu gọi hành động, số điện thoại 114, dòng nguồn khuyến cáo, watermark mã học viên. Lập bảng tài nguyên đã dùng (loại, nguồn, giấy phép, hợp lệ hay không). Xuất tệp PNG.")
    dp(d, "**Câu 3 (2 điểm).** Với mỗi tình huống sau, nêu: nhóm sự cố, ít nhất 2 nguyên nhân có thể, các bước xử lý theo thứ tự, khi nào phải báo kỹ thuật/báo cáo, biện pháp phòng ngừa.")
    for i, (t, _) in enumerate(TH_SC[de], 1):
        dp(d, f"    Tình huống {i}: {t}")
    dp(d, "__Nộp: thư mục MaHV_KTDK1 gồm bảng nguồn, infographic PNG, bảng tài nguyên, tệp trả lời Câu 3.__")
    save(d, KT / f"KTDK1_De_{de:02d}.docx")
    h(DA_ALL, f"KTĐK1 – Đề số {de:02d}: Phần I", 2)
    bang_dap_an(DA_ALL, qs)
    h(DA_ALL, f"KTĐK1 – Đề số {de:02d}: Phần II – hướng dẫn chấm", 2)
    table(DA_ALL, ["Câu", "Yêu cầu đạt", "Điểm"], [
        ["1", "Đủ 3 nguồn, ≥ 1 nguồn cơ quan nhà nước (0,5) · ≥ 2 kỹ thuật tìm kiếm đúng cú pháp (0,5) · chấm CRAAP hợp lý, có lý do (1,0)", "2,0"],
        ["2", "Khổ dọc, ≥ 4 khối, kêu gọi hành động, 114 (1,0) · nội dung chính xác, có nguồn (1,0) · bảng tài nguyên hợp lệ, watermark (0,5) · thẩm mỹ, 3S (0,5)", "3,0"],
        ["3", "Mỗi tình huống 1,0: đúng nhóm (0,2) · nguyên nhân (0,2) · bước xử lý đúng thứ tự, an toàn (0,4) · báo cáo, phòng ngừa (0,2)", "2,0"]], widths=[1.5, 13, 2])
    dp(DA_ALL, "Gợi ý Câu 3: " + " | ".join(f"{t[:45]}… → {n}" for t, n in TH_SC[de]) + ". Đáp án chi tiết từng tình huống: xem Dap_an_Chuong_3.docx (thẻ 2, 8 – đề 1; thẻ 6, 10 – đề 2).")
    dp(DA_ALL, "Điều kiện 0 điểm Câu 2: nội dung khuyến cáo sai về an toàn cháy nổ.")

# ---------------------------------------------------------------- KIỂM TRA ĐỊNH KỲ 2 (thực hành) và THI KẾT THÚC (phần thực hành)


def tep_van_ban_tho(ma):
    loai, ty, so, dd, nd = VB[ma]
    d = Document()
    for x in ["UBND THÀNH PHỐ X", "ỦY BAN NHÂN DÂN PHƯỜNG Y", so, "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", "Độc lập - Tự do - Hạnh phúc", dd]:
        d.add_paragraph(x)
    if loai != "CÔNG VĂN":
        d.add_paragraph(loai)
    d.add_paragraph(ty)
    for x in nd:
        d.add_paragraph(x)
    for x in ["Nơi nhận:", "- Như trên (hoặc: Các tổ dân phố);", "- Lưu: VT.", "TM. ỦY BAN NHÂN DÂN", "CHỦ TỊCH", "(Chữ ký, dấu)", "Trần Văn B",
              "--- Cơ quan, số, người ký đều là GIẢ ĐỊNH. ---"]:
        d.add_paragraph(x)
    d.save(str(KT / f"{ma}_Van_ban_tho.docx"))


def du_lieu_de(ma, n, seed):
    dl = tao_du_lieu(n, seed)
    kq = [tinh(r) for r in dl]
    ttl = f"DỮ LIỆU GIẢ ĐỊNH – {ma} – danh sách cơ sở được kiểm tra an toàn PCCC"
    file_excel(KT / f"{ma}_Du_lieu.xlsx", dl, tieu_de=ttl)
    file_excel(DA / f"{ma}_Du_lieu_DAP_AN.xlsx", dl, dap_an=True, tieu_de=ttl)
    return dl, kq


def yeu_cau_excel(d, n, diem, ngan=False):
    r1_ = R0 + n - 1
    dp(d, f"Mở tệp dữ liệu kèm đề (sheet DuLieu dòng {R0}–{r1_}, sheet BangThamChieu). Lập công thức (không gõ tay kết quả):")
    yc = ["Cột H, J: tách mã loại (2 ký tự đầu), mã phường (ký tự 4–6) từ Mã cơ sở.", "Cột I: tên loại hình tra từ Bảng 1 (VLOOKUP). Cột L: định mức tra từ Bảng 2 (HLOOKUP).",
          "Cột M: số bình cần = Diện tích / Định mức, làm tròn đến hàng đơn vị. Cột N: “Đủ” nếu số bình hiện có ≥ số bình cần, ngược lại “Thiếu”.",
          "Cột O: “Đạt” nếu 0 lỗi và đủ bình; nếu số lỗi ≥ 3 thì “Không đạt”; còn lại “Khắc phục”.",
          "Cột Q: điểm làm tròn 1 chữ số; cột S: xếp hạng theo cột Q (giảm dần)."]
    if not ngan:
        yc += ["Cột R: xếp loại (≥ 9 Xuất sắc; ≥ 8 Tốt; ≥ 6,5 Khá; ≥ 5 Trung bình; còn lại Yếu).",
               "Sheet ThongKe: điền cột B (SUM, COUNT, AVERAGE làm tròn 2 chữ số, MAX, MIN, 3 COUNTIF) và bảng theo phường (COUNTIF, SUMIF)."]
    else:
        yc += ["Sheet ThongKe: số cơ sở Đạt, Khắc phục, Không đạt (COUNTIF) và bảng theo phường (COUNTIF, SUMIF)."]
    yc += ["Lọc các cơ sở “Không đạt”, chép sang sheet mới tên **TaiKiemTra**, sắp xếp theo số lỗi giảm dần.", "Thiết lập trang ngang, vừa 1 trang, xuất PDF sheet DuLieu."]
    for i, x in enumerate(yc, 1):
        dp(d, f"    {i}) {x}")
    dp(d, f"__Phần Excel: {diem:g} điểm.__")


def dap_an_excel(ma, dl, kq):
    hg = hang(kq)
    v, vp = gia_tri_tk(dl, kq)
    h(DA_ALL, f"{ma} – Excel: số liệu đối chiếu (tệp công thức: dap-an-GV/{ma}_Du_lieu_DAP_AN.xlsx)", 2)
    table(DA_ALL, ["STT", "Mã", "Loại hình", "Bình cần/có", "Lỗi", "Kết quả", "Điểm", "Xếp loại", "Hạng"],
          [[r[0], r[1], k[1], f"{int(k[5])}/{r[4]}", r[5], k[7], k[9], k[10], x] for r, k, x in zip(dl, kq, hg)],
          widths=[1.1, 2.6, 4.2, 2, 1.1, 2.3, 1.3, 2.2, 1.2], size=9)
    dp(DA_ALL, f"Thống kê: tổng diện tích {v[0]} m² · {v[1]} cơ sở · điểm TB {v[2]} · cao nhất {v[3]} · thấp nhất {v[4]} · Đạt {v[5]} · Khắc phục {v[6]} · Không đạt {v[7]}. "
               + "Theo phường: " + "; ".join(f"{ph}: {n} cơ sở, {l} lỗi" for ph, n, l in vp) + ".")


h(DA_ALL, "3. Kiểm tra định kỳ 2 (hệ số 2) – 120 phút thực hành: Word 4 điểm · Excel 4 điểm · PowerPoint 2 điểm")
for de in (1, 2):
    ma = f"KTDK2_{de:02d}"
    tep_van_ban_tho(ma)
    dl, kq = du_lieu_de(ma, *DE_DU_LIEU[ma])
    loai, ty, so, dd, _ = VB[ma]
    d = new_doc(header_text="KIỂM TRA ĐỊNH KỲ 2 – MÔN TIN HỌC (TRÌNH ĐỘ TRUNG CẤP)")
    dau_de(d, "ĐỀ KIỂM TRA ĐỊNH KỲ 2", de, "120 phút", "Thực hành trên máy tính",
           f"Nội dung: Chương 5. Tệp kèm đề: {ma}_Van_ban_tho.docx, {ma}_Du_lieu.xlsx. Lưu bài vào thư mục MaHV_KTDK2. Dữ liệu, cơ quan trong đề là giả định. "
           f"Trên hệ thống chấm: bài KTW{de:02d}, KTE{de:02d}, KTP{de:02d} – tải tệp kèm đề tại trang bài (tệp Excel của hệ thống đặt bảng tra cứu, thống kê cùng sheet DuLieu).")
    h(d, "Câu 1. Microsoft Word (4 điểm)")
    dp(d, f"Từ tệp văn bản thô, trình bày **{loai.lower()}** “{ty}” đúng thể thức và kỹ thuật trình bày theo Nghị định 30/2020/NĐ-CP:")
    for i, x in enumerate(["Khổ A4, lề trên/dưới 2 cm, trái 3 cm, phải 1,5 cm; Times New Roman; nội dung cỡ 14, cách đoạn 6pt, dòng đơn đến 1,5.",
                           "Phần đầu dùng bảng ẩn viền: tên cơ quan, Quốc hiệu, Tiêu ngữ, số ký hiệu, địa danh ngày tháng đúng vị trí, mẫu chữ; có đường kẻ dưới tên cơ quan và tiêu ngữ.",
                           ("Tên loại văn bản và trích yếu đúng mẫu chữ." if loai != "CÔNG VĂN" else "Trích yếu “V/v …” đặt dưới số, ký hiệu (cỡ 12–13, đứng); “Kính gửi:” đúng vị trí."),
                           "Nơi nhận, quyền hạn, chức vụ, họ tên người ký bằng bảng ẩn viền, đúng mẫu chữ.",
                           f"Lưu .docx và PDF; tên tệp theo quy tắc [Loại]_[Cơ quan]_[Số]_[Ngày]_[Mô tả]."], 1):
        dp(d, f"    {i}) {x}")
    h(d, "Câu 2. Microsoft Excel (4 điểm)")
    yeu_cau_excel(d, 15, 4)
    h(d, "Câu 3. Microsoft PowerPoint (2 điểm)")
    dp(d, "Tạo bài trình chiếu 5 slide “Kết quả kiểm tra an toàn PCCC (giả định)” dùng số liệu Câu 2: tựa đề – nội dung – 2 slide triển khai (có SmartArt hoặc bảng) – kết thúc. "
          "Áp dụng 1 Theme, ≤ 3 phông, quy tắc 6 × 6; Transitions thống nhất, **mọi slide tự chuyển sau 5 giây (After 00:05)**; "
          "**slide 2: mọi đối tượng có hiệu ứng Entrance; slide 3: mọi đối tượng có Float In (Entrance) và Float Out (Exit)**; xuất PDF.")
    save(d, KT / f"KTDK2_De_{de:02d}.docx")
    h(DA_ALL, f"KTĐK2 – Đề số {de:02d}: hướng dẫn chấm", 2)
    table(DA_ALL, ["Phần", "Tiêu chí", "Điểm"], [
        ["Word", "Thiết lập trang, phông, khoảng cách (0,5) · phần đầu đúng vị trí, mẫu chữ, đường kẻ (1,5) · tên loại/trích yếu (0,5) · nơi nhận, chữ ký (1,0) · PDF, tên tệp (0,5)", "4,0"],
        ["Excel", "Cột H, J, I, L (1,0) · M, N, O (1,0) · Q, R, S (0,5) · ThongKe (1,0) · lọc, sắp xếp, PDF (0,5)", "4,0"],
        ["PowerPoint", "Đủ cấu trúc 5 slide, số liệu đúng (1,0) · thiết kế đúng nguyên tắc (0,5) · hiệu ứng, xuất PDF (0,5)", "2,0"]], widths=[2.5, 12, 2])
    dp(DA_ALL, f"Chấm trên hệ thống: KTW{de:02d}, KTE{de:02d} (thang 4), KTP{de:02d} chấm tự động so với đáp án; điểm KTĐK2 = Word × 0,4 + Excel (thang 4) + PowerPoint × 0,2 "
               "(Word, PowerPoint thang 10). Giáo viên kiểm tra thêm phần máy không chấm: đường kẻ, PDF, tên tệp, lọc – sắp xếp.")
    dp(DA_ALL, f"Văn bản mẫu đúng thể thức: tham khảo chuong-5/dap-an-GV/Dap_an_TH5.2_… (cùng cấu trúc). Đề {de:02d} là {loai.lower()}.")
    dap_an_excel(ma, dl, kq)

# ---------------------------------------------------------------- THI KẾT THÚC MÔN (đề xuất)
h(DA_ALL, "4. Thi kết thúc môn – ĐỀ XUẤT hình thức kết hợp: Phần I trắc nghiệm 40 câu (40 phút, 4 điểm) + Phần II thực hành Word, Excel (50 phút, 6 điểm) [CẦN GV XÁC NHẬN]")
for de in (1, 2):
    ma = f"THI_{de:02d}"
    qs = chon([1, 2, 3, 4, 5], 8, 400 + de)
    tep_van_ban_tho(ma)
    dl, kq = du_lieu_de(ma, *DE_DU_LIEU[ma])
    loai, ty, so, dd, _ = VB[ma]
    d = new_doc(header_text="ĐỀ THI KẾT THÚC MÔN (MẪU) – MÔN TIN HỌC (TRÌNH ĐỘ TRUNG CẤP)")
    dau_de(d, "ĐỀ THI KẾT THÚC MÔN (ĐỀ MẪU)", de, "90 phút", "Kết hợp trắc nghiệm và thực hành",
           f"Đề mẫu do Khoa 2 đề xuất; hình thức, thời gian thi chính thức theo quyết định của Học viện. Tệp kèm đề: {ma}_Van_ban_tho.docx, {ma}_Du_lieu.xlsx. "
           f"Trên hệ thống chấm: Phần I bài THITN01; Phần II bài KTHPW{de:02d}, KTHP{de:02d}.")
    h(d, "PHẦN I. TRẮC NGHIỆM (40 phút – 4 điểm)")
    phan_trac_nghiem(d, qs, 0.1)
    h(d, "PHẦN II. THỰC HÀNH (50 phút – 6 điểm)")
    h(d, "Câu 1. Microsoft Word (3 điểm)", 2)
    dp(d, f"Từ tệp văn bản thô, trình bày **{loai.lower()}** “{ty}” đúng thể thức theo Nghị định 30/2020/NĐ-CP (khổ giấy, lề, phông, mẫu chữ, vị trí các thành phần, "
          "bảng ẩn viền phần đầu và phần chữ ký, số trang không hiện ở trang đầu). Lưu .docx và PDF đặt tên theo quy tắc.")
    h(d, "Câu 2. Microsoft Excel (3 điểm)", 2)
    yeu_cau_excel(d, 12, 3, ngan=True)
    save(d, KT / f"THI_De_mau_{de:02d}.docx")
    h(DA_ALL, f"Đề thi mẫu số {de:02d}: Phần I", 2)
    bang_dap_an(DA_ALL, qs)
    h(DA_ALL, f"Đề thi mẫu số {de:02d}: Phần II – hướng dẫn chấm", 2)
    table(DA_ALL, ["Phần", "Tiêu chí", "Điểm"], [
        ["Word", "Thiết lập trang (0,5) · phần đầu (1,0) · tên loại, trích yếu, nội dung (0,5) · chữ ký, nơi nhận (0,5) · số trang, PDF, tên tệp (0,5)", "3,0"],
        ["Excel", "Cột H, J, I, L (0,75) · M, N, O (0,75) · Q, S (0,5) · ThongKe (0,5) · lọc, sắp xếp, PDF (0,5)", "3,0"]], widths=[2.5, 12, 2])
    dap_an_excel(ma, dl, kq)
save(DA_ALL, DA / "Dap_an_cac_de_kiem_tra_va_thi.docx")

# ---------------------------------------------------------------- NGÂN HÀNG CÂU HỎI CÓ ĐÁP ÁN (docx + xlsx để nhập hệ thống thi)
NHT = tron(NH, 999)
d = new_doc(landscape=True, header_text="NGÂN HÀNG CÂU HỎI TRẮC NGHIỆM – MÔN TIN HỌC (TRÌNH ĐỘ TRUNG CẤP) – CÓ ĐÁP ÁN")
title(d, "NGÂN HÀNG CÂU HỎI TRẮC NGHIỆM (200 câu, 40 câu/chương)", "Mức độ: NB nhận biết · TH thông hiểu · VD vận dụng. CHỈ DÀNH CHO GIÁO VIÊN. Khoa bổ sung câu hỏi để đủ số lượng tổ chức thi.")
for c in range(1, 6):
    h(d, f"Chương {c}")
    table(d, ["Mã", "Mức", "Câu hỏi", "A", "B", "C", "D", "ĐA"],
          [[f"C{c}.{i:02d}", m, q, *o, a] for i, (_, m, q, o, a) in enumerate([x for x in NHT if x[0] == c], 1)],
          widths=[1.4, 1, 7, 3.6, 3.6, 3.6, 3.6, 1], size=9)
save(d, DA / "Ngan_hang_cau_hoi_co_dap_an.docx")
wb = new()
sheet(wb, "NganHang", "NGÂN HÀNG CÂU HỎI TRẮC NGHIỆM – MÔN TIN HỌC TRUNG CẤP – CÓ ĐÁP ÁN (bảo mật)",
      ["Mã", "Chương", "Mức độ", "Câu hỏi", "A", "B", "C", "D", "Đáp án"],
      [[f"C{c}.{sum(1 for y in NHT[:k + 1] if y[0] == c):02d}", c, m, q, *o, a] for k, (c, m, q, o, a) in enumerate(NHT)],
      widths=[8, 8, 8, 60, 30, 30, 30, 30, 8], first=True)
wb.save(DA / "Ngan_hang_cau_hoi_co_dap_an.xlsx")

# ---------------------------------------------------------------- KẾ HOẠCH, MA TRẬN ĐÁNH GIÁ
d = new_doc(landscape=True)
title(d, "KẾ HOẠCH KIỂM TRA, ĐÁNH GIÁ MÔN TIN HỌC (TRÌNH ĐỘ TRUNG CẤP)", f"Mã môn {MA_MON} · 2 tín chỉ · 57 giờ · Đề xuất của Khoa 2, căn cứ mục V chương trình môn học")
table(d, ["Loại", "Hệ số", "Thời điểm", "Hình thức", "Thời gian", "Nội dung", "Tệp đề / đáp án"], [
    ["Kiểm tra thường xuyên", "1", "Cuối buổi TH 2.2 (Chương 2)", "Trắc nghiệm 20 câu", "20 phút", "Chương 1–2", "KTTX_De_01, 02 / Dap_an_cac_de…"],
    ["Kiểm tra định kỳ 1", "2", "2 giờ KT cuối Chương 3", "Trắc nghiệm 30 câu + thực hành", "120 phút", "Chương 1–3", "KTDK1_De_01, 02"],
    ["Kiểm tra định kỳ 2", "2", "2 giờ KT cuối Chương 5", "Thực hành Word, Excel, PowerPoint", "120 phút", "Chương 5", "KTDK2_De_01, 02 + tệp dữ liệu"],
    ["Thi kết thúc môn", "—", "Theo lịch thi của Học viện", "Đề xuất: kết hợp trắc nghiệm 40 câu + thực hành [CẦN GV XÁC NHẬN]", "90 phút (đề xuất)", "Toàn môn",
     "THI_De_mau_01, 02 + ngân hàng câu hỏi"]], widths=[3.4, 1.2, 3.6, 4.4, 2.2, 2.4, 6.6])
dp(d, "Điểm học phần = Điểm trung bình các bài kiểm tra (trọng số 40%) + Điểm thi kết thúc (trọng số 60%), theo chương trình môn học.")
dp(d, "Điều kiện dự thi, cách tính điểm trung bình kiểm tra theo quy chế đào tạo trung cấp hiện hành của Học viện [CẦN GV XÁC NHẬN].")
h(d, "Ma trận câu hỏi trắc nghiệm theo chương")
rows = []
for c in range(1, 6):
    q = [x for x in NH if x[0] == c]
    rows.append([f"Chương {c}"] + [str(sum(1 for x in q if x[1] == m)) for m in ("NB", "TH", "VD")] + [str(len(q)),
                ("10" if c <= 2 else "—"), ("10" if c <= 3 else "—"), "8"])
table(d, ["Chương", "NB", "TH", "VD", "Ngân hàng", "Số câu KTTX", "Số câu KTĐK1", "Số câu thi (đề xuất)"], rows, widths=[3, 2, 2, 2, 2.6, 3, 3, 3.4])
dp(d, "Lưu ý: ngân hàng hiện có 200 câu (40 câu/chương); trước khi thi chính thức Khoa cần thẩm định, bổ sung và rút đề ngẫu nhiên. Các đề trong thư mục này là ĐỀ MẪU.")
save(d, KT / "Ke_hoach_va_ma_tran_danh_gia.docx")
print("Xong kiểm tra, thi")
