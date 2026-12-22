# -*- coding: utf-8 -*-
"""Chương 5. Tin học văn phòng cơ bản (LT 2 · TH 11 · BTL 7 · KT 2 = 22 giờ)."""
import random
from decimal import Decimal, ROUND_HALF_UP

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from cau_hinh import ROOT, XN, gio_txt, tg, moc, TEN_CHUONG
from lib_docx import new_doc, title, h, p as dp, bullets, table, save, _field
from lib_giaoan import giao_an, lt_rows
from lib_vanban import KH_TH52, VB_THO_51, van_ban_mau
from lib_du_lieu import DE_CUONG_TH56
from lib_html import *
from lib_xlsx import new, sheet
from openpyxl.styles import Font

C = ROOT / "chuong-5"
ACC = "#0f766e"
FILE_HTML = "Chuong_5_Tin_hoc_van_phong_co_ban.html"
TM = C / "tep-mau"
DA = C / "dap-an-GV"

from lib_du_lieu import *  # LOAI, DINH_MUC, PHUONG, r1, tao_du_lieu, tinh, DL, KQ, HANG, cong_thuc, TK, TKV, TKP, file_excel, bang_tham_chieu…

# =============================================================== SLIDE
SVG_VB = """<svg viewBox="0 0 620 800" role="img" style="max-height:54vh;width:auto;display:block;margin:auto"><g font-size="17" text-anchor="middle">
<rect x="10" y="10" width="600" height="780" fill="#fff" stroke="#94a3b8" stroke-width="2"/>
<rect x="75" y="35" width="520" height="725" fill="none" stroke="#cbd5e1" stroke-dasharray="6 5"/>
<text x="42" y="400" font-size="13" fill="#64748b" transform="rotate(-90 42 400)">lề trái 3–3,5 cm</text>
<text x="335" y="28" font-size="13" fill="#64748b">lề trên 2–2,5 cm</text>
<text x="335" y="782" font-size="13" fill="#64748b">lề dưới 2–2,5 cm</text>
<text x="603" y="400" font-size="13" fill="#64748b" transform="rotate(90 603 400)">lề phải 1,5–2 cm</text>
<rect x="85" y="50" width="215" height="62" rx="6" fill="#ccfbf1"/><text x="192" y="78" font-weight="700">2 · Tên cơ quan</text><text x="192" y="100" font-size="14">IN HOA, đậm</text>
<rect x="315" y="50" width="270" height="62" rx="6" fill="#ccfbf1"/><text x="450" y="78" font-weight="700">1 · Quốc hiệu, Tiêu ngữ</text><text x="450" y="100" font-size="14">12–13 in hoa đậm · 13–14 đậm</text>
<rect x="85" y="120" width="215" height="34" rx="6" fill="#e2e8f0"/><text x="192" y="143">3 · Số, ký hiệu</text>
<rect x="315" y="120" width="270" height="34" rx="6" fill="#e2e8f0"/><text x="450" y="143"><tspan font-style="italic">4 · Địa danh, ngày tháng</tspan></text>
<rect x="150" y="170" width="380" height="58" rx="6" fill="#fef3c7"/><text x="340" y="195" font-weight="700">5 · TÊN LOẠI VĂN BẢN</text><text x="340" y="217" font-size="14">trích yếu nội dung (đậm)</text>
<rect x="85" y="245" width="500" height="330" rx="6" fill="#f1f5f9"/><text x="335" y="400" font-weight="700">6 · Nội dung văn bản</text>
<text x="335" y="425" font-size="14">Times New Roman 13–14 · cách đoạn ≥ 6pt · dòng đơn – 1,5</text>
<rect x="85" y="595" width="220" height="110" rx="6" fill="#e0e7ff"/><text x="195" y="640" font-weight="700">9 · Nơi nhận</text><text x="195" y="662" font-size="14">“Nơi nhận:” 12 · danh sách 11</text>
<rect x="335" y="595" width="250" height="110" rx="6" fill="#e0e7ff"/><text x="460" y="632" font-weight="700">7 · Quyền hạn, chức vụ,</text><text x="460" y="654" font-weight="700">họ tên, chữ ký</text><text x="460" y="680" font-size="14">8 · Dấu, chữ ký số</text>
<text x="335" y="740" font-size="13" fill="#64748b">Số trang: giữa lề trên, không đánh ở trang đầu</text></g></svg>"""

S = []
S.append(cover(5, ACC, "Tin học văn phòng cơ bản", "Word · Excel · PowerPoint",
               ["Thể thức NĐ 30/2020", "Bảng, mục lục, trích dẫn", "Mật khẩu, PDF", "Địa chỉ ô, hàm", "Lọc, sắp xếp", "Thiết kế trình chiếu", "Hiệu ứng, xuất video"]))
S[-1].minutes, S[-1].say = 1, "Chương 5: 22 giờ gồm 2 LT, 11 TH, 7 BTL và 2 giờ kiểm tra định kỳ 2. Phần lớn thời lượng ở phòng máy."
S.append(Slide("Chương này học gì?",
    goals(["**Word**: định dạng theo NĐ 30/2020/NĐ-CP, bảng biểu, văn bản hành chính, trích dẫn, mục lục, bìa, mật khẩu, PDF.",
           "**Excel**: địa chỉ ô, công thức, hàm thống kê – logic – tìm kiếm – chuỗi; lọc, sắp xếp; bảo vệ; PDF.",
           "**PowerPoint**: cấu trúc, thiết kế, chèn đối tượng, hiệu ứng, trình chiếu, xuất PDF và video."])
    + stats([("2", "giờ", "lý thuyết"), ("11", "giờ", "6 bài thực hành"), ("7", "giờ", "3 bài tập lớn"), ("2", "giờ", "kiểm tra định kỳ 2")]),
    s="0", minutes=2, say="Kiểm tra phiên bản Office trên máy phòng học; một số hàm (IFS) cần Office 2019 trở lên.", ask=""))

# ---------------- LT 1: Word
S.append(Slide("Microsoft Word: màn hình làm việc",
    tiles([("🏷️", "Thanh tiêu đề", "Tên tệp, nút thu nhỏ, phóng to, đóng."), ("⚡", "Thanh truy cập nhanh", "Lưu, Undo, Redo…"),
           ("🎀", "Ribbon", "Các tab File, Home, Insert, Design, Layout, References, Review, View."), ("📏", "Thước kẻ", "Căn lề, đặt tab nhanh (View → Ruler)."),
           ("📝", "Vùng soạn thảo", "Nhập nội dung."), ("📊", "Thanh trạng thái", "Trang hiện tại / tổng số trang, số từ.")]),
    sec="5.1.1", minutes=2, say="Học viên đã dùng Word ở phổ thông: lướt nhanh, tập trung vào chuẩn văn bản.", ask=""))
S.append(Slide("Thiết lập ban đầu theo Nghị định 30/2020/NĐ-CP",
    tbl(["Thiết lập", "Quy định", "Thao tác"], [
        ["Đơn vị đo", "Centimeters", "File → Options → Advanced → Display → Show measurements in units of"],
        ["Khổ giấy", "**A4** (210 × 297 mm)", "Layout → Size (hoặc Page Setup → Paper)"],
        ["Lề", "Trên, dưới **2–2,5 cm** · trái **3–3,5 cm** · phải **1,5–2 cm**", "Layout → Margins → Custom Margins"],
        ["Phông chữ", "**Times New Roman**, màu đen, cỡ 11–14 tùy vị trí (nội dung 13–14)", "Home → Font"],
        ["Khoảng cách", "Giữa các đoạn **≥ 6pt** · giữa các dòng từ **dòng đơn đến 1,5 lines**", "Home → Paragraph → Line Spacing Options"]])
    + tip("Đặt xong bấm **Set As Default** để lần sau mở Word đã đúng chuẩn."),
    sec="5.1.1", minutes=6, say="Làm mẫu trực tiếp từng bước trên Word; học viên làm theo ở TH 5.1.", ask="Lề trái rộng hơn lề phải để làm gì?"))
S.append(Slide("Tạo và định dạng bảng biểu",
    side(card("Tạo, sửa bảng", ul(["Insert → Table (kéo chọn hoặc **Insert Table** gõ số cột, hàng); **Draw Table** để vẽ.",
                                   "Chuột phải → **Insert** / **Delete Rows, Columns**.", "Chuột phải → **Merge Cells** (gộp) / **Split Cells** (tách)."])),
         card("Định dạng", ul(["Layout → **Alignment**: căn nội dung trong ô; **Text Direction**: hướng chữ.", "**Borders and Shading**: đường viền, màu nền.",
                               "Layout → **AutoFit**: Contents / Window / Fixed Column Width.", "Bảng dài nhiều trang: Layout → **Repeat Header Rows**."]))),
    sec="5.1.2", minutes=5, say="Repeat Header Rows rất hay quên khi in danh sách dài.", ask="Bảng 3 trang, trang 2–3 không còn dòng tiêu đề: sửa thế nào?"))
S.append(Slide("Thể thức văn bản hành chính",
    side(ill(SVG_VB, "Sơ đồ bố trí thành phần thể thức (rút gọn theo Phụ lục giáo trình)"),
         tbl(["Ô", "Thành phần"], [["1", "Quốc hiệu và Tiêu ngữ"], ["2", "Tên cơ quan ban hành"], ["3", "Số, ký hiệu"], ["4", "Địa danh, thời gian"],
                                  ["5", "Tên loại, trích yếu"], ["6", "Nội dung"], ["7", "Chức vụ, họ tên, chữ ký"], ["8", "Dấu, chữ ký số"], ["9", "Nơi nhận"]])),
    sec="5.1.3", minutes=5, say="Đầy đủ 14 thành phần ở Phụ lục 1 giáo trình; ở đây chỉ nêu các thành phần học viên tự trình bày.", ask=""))
S.append(Slide("Mẫu chữ của một số thành phần (NĐ 30/2020/NĐ-CP)",
    tbl(["Thành phần", "Loại chữ", "Cỡ", "Kiểu", "Ví dụ"], [
        ["Quốc hiệu", "In hoa", "12–13", "Đứng, đậm", "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM"], ["Tiêu ngữ", "In thường", "13–14", "Đứng, đậm", "Độc lập - Tự do - Hạnh phúc"],
        ["Tên cơ quan ban hành", "In hoa", "12–13", "Đứng, đậm", "(tên cơ quan chủ quản: đứng, không đậm)"], ["Số, ký hiệu", "In thường", "13", "Đứng", "Số: 15/KH-UBND"],
        ["Địa danh, ngày tháng", "In thường", "13–14", "**Nghiêng**", "Hà Nội, ngày 05 tháng 3 năm 2026"], ["Tên loại văn bản", "In hoa", "13–14", "Đứng, đậm", "KẾ HOẠCH"],
        ["Nội dung", "In thường", "13–14", "Đứng", "…"], ["“Nơi nhận:”", "In thường", "12", "Nghiêng, đậm", "Nơi nhận:"], ["Danh sách nơi nhận", "In thường", "11", "Đứng", "- Lưu: VT."]]),
    sec="5.1.3", minutes=4, say="Cỡ chữ các thành phần phải tăng giảm thống nhất (ví dụ Quốc hiệu 13 thì Tiêu ngữ 14).", ask=""))
S.append(Slide("Kỹ thuật căn chỉnh văn bản hành chính",
    ol(["Bật thước kẻ; đặt khổ giấy, lề theo quy định.", "Tạo **bảng 2 cột, 1 dòng** cho tên cơ quan – Quốc hiệu, tiêu ngữ – số, ký hiệu – địa danh, ngày.",
        "Chữ bị rơi xuống dòng: bôi đen → **Ctrl + D** → Advanced → Spacing **Condensed**.", "Kẻ đường dưới tên cơ quan, tiêu ngữ: Insert → **Shapes** → Line (giữ Shift).",
        "Bỏ viền bảng: Home → Borders → **No Border**.", "Soạn nội dung; bảng 2 cột cho **nơi nhận – chữ ký**.",
        "Số trang: Insert → Page Number → Top of Page → **Top Number 3**; tích **Different First Page**.",
        "Lưu PDF, đặt tên: `[Loại]_[Cơ quan]_[Số]_[Ngày]_[Mô tả]`."]),
    sec="5.1.3", minutes=4, say="Ví dụ tên tệp trong giáo trình: TT_BCA_86_01092021_Dambao_ATTTso_trongCAND.", ask=""))
S.append(Slide("Trích dẫn, ghi chú, danh mục tài liệu tham khảo",
    tiles([("¹", "Footnote", "References → **Insert Footnote**: ghi chú ở chân trang."), ("ⁱ", "Endnote", "References → **Insert Endnote**: ghi chú cuối văn bản."),
           ("❝", "Citation", "References → **Insert Citation → Add New Source**: nhập tác giả, tên, năm…"),
           ("📚", "Danh mục tài liệu", "References → **Bibliography**: tự tạo danh mục từ các nguồn đã nhập.")]),
    sec="5.1.4", minutes=3, say="Liên hệ Chương 2–3: ghi nguồn là trách nhiệm và là kỹ năng.", ask=""))
S.append(Slide("Mục lục tự động",
    flow([("🔠", "Gán Heading", "Home → Styles → Heading 1, 2, 3 cho từng tiêu đề"), ("📑", "Chèn mục lục", "References → Table of Contents → Automatic Table"),
          ("⚙️", "Tùy chỉnh", "Custom Table of Contents: dấu dẫn, số cấp hiển thị"), ("🔄", "Cập nhật", "chuột phải → Update Field → page numbers only / entire table")])
    + warn("Tiêu đề chỉ **bôi đậm, tăng cỡ** mà không gán Heading → **không** vào mục lục."),
    sec="5.1.5", minutes=4, say="Làm mẫu: thêm 1 tiêu đề mới rồi Update entire table.", ask="Sửa nội dung làm số trang thay đổi: chọn kiểu cập nhật nào?"))
S.append(Slide("Trang bìa tài liệu",
    grid2(card("Dùng mẫu có sẵn", p("Insert → **Cover Page** → chọn mẫu, sửa nội dung.")),
          card("Tự thiết kế", ul(["Design → **Page Borders** → chọn kiểu viền, màu, độ dày.", "Apply to: **This section – First page only**.",
                                  "Options → Measure from: **Text**."]))),
    sec="5.1.6", minutes=2, say="", ask=""))
S.append(Slide("Bảo vệ tài liệu và lưu PDF",
    tbl(["Mục đích", "Thao tác (Word; Excel, PowerPoint tương tự)"], [
        ["**Không cho mở** khi không có mật khẩu", "File → Info → Protect Document → **Encrypt with Password**"],
        ["**Chỉ xem, không sửa** (hoặc chỉ nhận xét)", "Review → Protect → **Restrict Editing** → Yes, Start Enforcing Protection"],
        ["Bố cục cố định khi gửi, in", "File → Save As → Save as type: **PDF**"]])
    + warn("Quên mật khẩu Encrypt là **không mở lại được**. Mật khẩu ≥ 12 ký tự (Chương 4); không gửi mật khẩu cùng kênh với tệp."),
    sec="5.1.7", minutes=4, say="Mật khẩu dùng trong giờ thực hành do GV quy định, không dùng mật khẩu cá nhân.", ask=""))
S.append(Slide("Kiểm tra nhanh giữa giờ",
    quiz([("Lề trái văn bản hành chính theo NĐ 30/2020?", ["1,5–2 cm", "2–2,5 cm", "3–3,5 cm"], 2, "Lề trái 3–3,5 cm."),
          ("Địa danh, ngày tháng năm trình bày kiểu chữ?", ["Đứng, đậm", "Nghiêng", "In hoa"], 1, "In thường, nghiêng, cỡ 13–14."),
          ("Tiêu đề không hiện trong mục lục vì?", ["Chưa gán Heading", "Cỡ chữ nhỏ", "Chưa lưu tệp"], 0, "Mục lục lấy từ Heading.")]),
    s="0", minutes=3, say="Kết thúc giờ LT 1.", ask=""))

# ---------------- LT 2: Excel + PowerPoint
S.append(Slide("Microsoft Excel: khái niệm cơ bản",
    tiles([("🔲", "Ô, địa chỉ ô", "Cột (chữ) + hàng (số): **B5**; vùng **B5:G24**."), ("🔤", "Kiểu dữ liệu", "Số (căn phải) · Chuỗi (căn trái; số dạng chuỗi gõ **'** đầu) · Ngày."),
           ("🧮", "Công thức", "Bắt đầu bằng **=**, tự tính lại khi dữ liệu thay đổi."), ("📑", "Trang tính", "Một tệp (workbook) gồm nhiều sheet.")])
    + p("Dữ liệu minh họa từ đây: **danh sách cơ sở được kiểm tra an toàn PCCC – giả định** (dùng tiếp ở TH 5.4, 5.5)."),
    sec="5.2.1", minutes=3, say="Định dạng ngày mặc định mm/dd/yyyy; đổi trong Format Cells nếu cần.", ask=""))
S.append(Slide("Địa chỉ tương đối, tuyệt đối, hỗn hợp",
    tbl(["Loại", "Dạng", "Khi sao chép công thức"], [["**Tương đối**", "`A3`", "Thay đổi theo vị trí mới"], ["**Tuyệt đối**", "`$A$3`", "Giữ nguyên"],
                                                     ["**Hỗn hợp**", "`$A3` hoặc `A$3`", "Giữ cột hoặc giữ hàng"]])
    + p("Ví dụ: tỷ lệ cơ sở Đạt = `=B8/$B$4*100` – kéo xuống, ô tổng số `$B$4` phải **cố định**.")
    + tip("Đang gõ địa chỉ, nhấn **F4** nhiều lần để chuyển qua các loại địa chỉ."),
    sec="5.2.1", minutes=4, say="Lỗi hay gặp nhất của học viên: quên $ ở bảng tham chiếu của VLOOKUP.", ask=""))
S.append(Slide("Hàm toán học, thống kê",
    tbl(["Hàm", "Cú pháp", "Ví dụ trên dữ liệu giả định"], [
        ["SUM", "`=SUM(vùng)`", "`=SUM(D3:D22)` tổng diện tích"], ["AVERAGE", "`=AVERAGE(vùng)`", "điểm trung bình"],
        ["COUNT", "`=COUNT(vùng)`", "đếm ô **chứa số**"], ["MAX / MIN", "`=MAX(vùng)`", "điểm cao nhất / thấp nhất"],
        ["SUMIF", "`=SUMIF(vùng_xét, điều_kiện, vùng_tính)`", "`=SUMIF(J3:J22,\"P01\",F3:F22)` tổng lỗi phường P01"],
        ["COUNTIF", "`=COUNTIF(vùng, điều_kiện)`", "`=COUNTIF(O3:O22,\"Đạt\")`"],
        ["ROUND", "`=ROUND(số, số_chữ_số)`", "`=ROUND(G3,1)` · `=ROUND(12345,-3)` → 12000"],
        ["RANK", "`=RANK(số, $vùng$, 0)`", "0: lớn → bé · 1: bé → lớn"]]),
    sec="5.2.2", minutes=5, say="Làm mẫu SUMIF và RANK trên tệp TH 5.4.", ask="COUNT trên cột tên cơ sở trả về bao nhiêu? Vì sao?"))
S.append(Slide("Hàm logic",
    tbl(["Hàm", "Cú pháp", "Ví dụ"], [
        ["IF", "`=IF(điều_kiện, giá_trị_đúng, giá_trị_sai)`", "`=IF(E3>=M3,\"Đủ\",\"Thiếu\")`"],
        ["AND", "`=AND(đk1, đk2, …)` – TRUE khi **tất cả** đúng", "`=IF(AND(F3=0,E3>=M3),\"Đạt\",…)`"],
        ["OR", "`=OR(đk1, đk2, …)` – TRUE khi **một** đúng", "`=IF(OR(F3>=3,E3<M3),\"Có\",\"Không\")`"],
        ["IFS", "`=IFS(đk1, gt1, đk2, gt2, …)`", "`=IFS(Q3>=9,\"Xuất sắc\",Q3>=8,\"Tốt\",…)`"]])
    + warn("**IFS** chỉ có từ Excel 2019 / Microsoft 365. Máy Office 2013–2016 dùng **IF lồng nhau**: `=IF(Q3>=9,\"Xuất sắc\",IF(Q3>=8,\"Tốt\",…))`."),
    sec="5.2.2", minutes=4, say="Kiểm tra trước phiên bản Office phòng máy để chọn cách dạy IFS.", ask=""))
S.append(Slide("Hàm tìm kiếm VLOOKUP, HLOOKUP",
    side(card("Cú pháp", p("`=VLOOKUP(giá_trị_tìm, $bảng$, cột_thứ, 0)` – dò theo **cột đầu**, trả về cột thứ n.")
              + p("`=HLOOKUP(giá_trị_tìm, $bảng$, hàng_thứ, 0)` – dò theo **hàng đầu**, trả về hàng thứ n.")
              + p("Ví dụ: `=VLOOKUP(H3,BangThamChieu!$A$3:$B$7,2,0)` → “Nhà hàng, quán ăn”.")),
         card("Lỗi hay gặp", ul(["**#N/A**: giá trị tìm không có trong cột/hàng đầu (thừa dấu cách, sai mã).", "Kết quả lệch khi kéo: quên **$** ở bảng tham chiếu.",
                                 "Quên tham số **0** (dò chính xác).", "Cột thứ đếm **từ cột đầu của bảng**, không phải từ cột A."]))),
    sec="5.2.2", minutes=4, say="", ask="Bảng tham chiếu xếp ngang (mã ở hàng 1) dùng hàm nào?"))
S.append(Slide("Hàm chuỗi LEFT, RIGHT, MID",
    p("Mã cơ sở (giả định) có cấu trúc: `NH-P03-017` = **loại hình** – **phường** – **số thứ tự**.")
    + tbl(["Hàm", "Công thức", "Kết quả"], [["LEFT", "`=LEFT(B3,2)`", "NH"], ["MID", "`=MID(B3,4,3)`", "P03"], ["RIGHT", "`=RIGHT(B3,3)`", "017"]])
    + tip("Kết hợp: `=VLOOKUP(LEFT(B3,2),$bảng$,2,0)` – tách mã rồi tra cứu ngay."),
    sec="5.2.2", minutes=3, say="", ask="Kết quả RIGHT là số hay chuỗi?"))
S.append(Slide("Sắp xếp và lọc dữ liệu",
    side(card("Data → Sort & Filter → Filter", ul(["**Sort A→Z / Z→A**, Sort by Color.", "**Text Filters**: Equals, Begins with, Contains…",
                                                    "**Number Filters**: Greater Than, Between, **Top 10**, Above Average…", "Custom Filter: kết hợp And / Or."])),
         warn("Lọc chỉ **ẩn** dòng không thỏa mãn, **không xóa**. Sắp xếp phải chọn **toàn bộ bảng**, nếu không dữ liệu các cột bị lệch.")),
    sec="5.2.3", minutes=3, say="", ask="Lọc các cơ sở có diện tích từ 200 đến 400 m² dùng lệnh nào?"))
S.append(Slide("Bảo vệ bảng tính và xuất PDF",
    ul(["Mật khẩu mở tệp: File → Info → Protect Workbook → **Encrypt with Password**.", "Khóa trang tính: Review → **Protect Sheet** (hoặc File → Info → Protect Current Sheet).",
        "Trước khi xuất PDF: Page Layout → **Page Setup**: hướng giấy, khổ A4, căn giữa (Horizontally), lặp tiêu đề; Save As → **PDF**."]),
    sec="5.2.4", minutes=2, say="", ask=""))
S.append(Slide("PowerPoint: cấu trúc và thiết kế",
    side(card("Cấu trúc bài trình chiếu", ol(["**Slide tựa đề**: chủ đề, người trình bày.", "**Slide nội dung**: tóm tắt các phần.",
                                              "**Slide triển khai**: từng nội dung, có văn bản, hình, âm thanh.", "**Slide kết thúc**: thông điệp, cảm ơn, câu hỏi."])),
         card("Thiết kế", ul(["Design → **Themes**; đổi màu ở **Variants**.", "Ảnh nền: Format Background → Picture fill.", "Tạo mới: **Ctrl + N**; trình chiếu từ đầu: **F5**."]))),
    sec="5.3.1", minutes=3, say="", ask=""))
S.append(Slide("Nguyên tắc trình bày và chèn đối tượng",
    side(card("Nguyên tắc (theo giáo trình)", ul(["Tối đa **3 phông chữ**, **2 màu** đại diện.", "Cỡ chữ tối thiểu khoảng **28**.",
                                                  "Quy tắc **6 × 6**: ≤ 6 dòng, mỗi dòng ≈ 6 chữ.", "Để **khoảng trắng**, không nhồi chữ."])),
         card("Insert", ul(["Text Box, WordArt", "Pictures, Shapes, **SmartArt**", "Video, Audio", "**Hyperlink**: tới tệp, trang web, slide khác"]))),
    sec="5.3.3", minutes=4, say="Cho lớp chỉ ra slide vi phạm 6×6 trong bài giảng mẫu.", ask=""))
S.append(Slide("Hiệu ứng, trình chiếu, xuất PDF và video",
    tiles([("✨", "Animations", "**Entrance** xuất hiện · **Emphasis** nổi bật · **Exit** thoát · **Motion Paths** chuyển động."),
           ("⏱️", "Timing", "Start, Duration, Delay; SmartArt: Effect Options → One by One."),
           ("🔀", "Transitions", "Hiệu ứng chuyển slide; **After** tự chuyển sau mm:ss; **Apply To All**."),
           ("💾", "Xuất tệp", "Save As → PDF · Export → **Create a Video** (MP4).")])
    + tip("Hiệu ứng phục vụ nội dung: mỗi slide **≤ 1–2** hiệu ứng, cùng kiểu."),
    sec="5.3.4", minutes=4, say="", ask="Muốn bài trình chiếu tự chạy ở sảnh trong buổi tuyên truyền thì thiết lập gì?"))
S.append(Slide("Câu hỏi nhanh",
    quiz([("Kéo công thức `=B8/B4` xuống thì sai. Sửa thành?", ["`=B8/$B$4`", "`=$B8/B4`", "`=B$8/B4`"], 0, "Cố định ô tổng số."),
          ("`=MID(\"KD-P02-115\",4,3)` trả về?", ["KD-", "P02", "115"], 1, "Từ ký tự thứ 4, lấy 3 ký tự."),
          ("VLOOKUP trả về #N/A thường do?", ["Mã tìm không có trong cột đầu bảng", "Bảng quá dài", "Chưa lưu tệp"], 0, "Kiểm tra dấu cách, sai mã.")]),
    s="0", minutes=3, say="", ask=""))
S.append(Slide("Ghi nhớ",
    summ([("Word", "A4 · lề 2–2,5 / 3–3,5 / 1,5–2 cm · Times New Roman 13–14 · đoạn ≥ 6pt · Heading → mục lục · Footnote, Citation · Encrypt, Restrict · PDF."),
          ("Excel", "$ và F4 · SUM … RANK · IF, AND, OR, (IFS) · VLOOKUP/HLOOKUP dò chính xác 0 · LEFT/MID/RIGHT · Filter chỉ ẩn dòng."),
          ("PowerPoint", "Tựa đề – nội dung – triển khai – kết thúc · 3 phông, 2 màu, 6×6 · Animations 4 nhóm · Transitions, Timing · PDF, MP4.")])
    + note("Tiếp theo", "TH 5.1 → 5.6 · BTL 5A (Word), 5B (Excel), 5C (PowerPoint) · **Kiểm tra định kỳ 2** (thực hành)."),
    s="0", badge="Tóm tắt", minutes=3, say="", ask=""))

N_LT1 = 13
assert sum(s.minutes for s in S[:N_LT1]) == 45, sum(s.minutes for s in S[:N_LT1])
assert sum(s.minutes for s in S[N_LT1:]) == 45, sum(s.minutes for s in S[N_LT1:])
deck(C / "bai-giang" / FILE_HTML, "Chương 5: Tin học văn phòng cơ bản", S)

# =============================================================== TỆP MẪU WORD
d = Document()
for x in VB_THO_51:
    d.add_paragraph(x)
d.core_properties.author = "Khoa 2 - Học viện PCCC và CNCH"
d.save(str(TM / "TH5.1_Van_ban_tho.docx"))

KH = KH_TH52

d = Document()
for x in [KH["cq_chu_quan"], KH["cq"], KH["so"], "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", "Độc lập - Tự do - Hạnh phúc", KH["dia_danh"], KH["loai"], KH["trich_yeu"]]:
    d.add_paragraph(x)
for x, _ in KH["noi_dung"]:
    d.add_paragraph(x)
d.add_paragraph("Nơi nhận:")
for x in KH["noi_nhan"]:
    d.add_paragraph(x)
for x in [KH["quyen_han"], *KH["chuc_vu"].split("\n"), "(Chữ ký, dấu)", KH["ky_ten"]]:
    d.add_paragraph(x)
d.add_paragraph("--- Ghi chú: tên cơ quan, số, người ký đều là GIẢ ĐỊNH để luyện tập. ---")
d.save(str(TM / "TH5.2_Noi_dung_ke_hoach_tho_GIA_DINH.docx"))


van_ban_mau(DA / "Dap_an_TH5.2_KH_UBND_15_05032026_TuyenTruyen_PCCC.docx", KH)

BC = [("BÁO CÁO THU HOẠCH", None), ("Ứng dụng công nghệ số trong tuyên truyền phòng cháy, chữa cháy tại khu dân cư (nội dung giả định để luyện tập)", None),
      ("MỞ ĐẦU", 1), ("Chuyển đổi số mở ra nhiều cách tiếp cận mới trong tuyên truyền phòng cháy, chữa cháy. Báo cáo này tổng hợp những gì học viên đã thực hiện trong môn Tin học.", None),
      ("CHƯƠNG 1. CƠ SỞ LÝ LUẬN", 1), ("1.1. Năng lực số của người học", 2),
      ("Khung năng lực số dành cho người học được ban hành kèm theo Thông tư số 02/2025/TT-BGDĐT, gồm 6 miền năng lực và 24 năng lực thành phần.", None),
      ("1.2. Yêu cầu về thể thức văn bản", 2), ("Văn bản hành chính được trình bày theo Nghị định số 30/2020/NĐ-CP ngày 05/3/2020 của Chính phủ về công tác văn thư.", None),
      ("CHƯƠNG 2. KẾT QUẢ THỰC HIỆN", 1), ("2.1. Kho tài liệu tham khảo", 2), ("Nhóm đã tìm, đánh giá 8 nguồn theo mô hình CRAAP và giữ lại 5 nguồn đạt yêu cầu.", None),
      ("2.2. Sản phẩm truyền thông", 2), ("Nhóm đã thiết kế 1 infographic và 1 video ngắn dưới 60 giây về an toàn khi sạc xe điện.", None),
      ("2.2.1. Infographic", 3), ("Khổ dọc, 5 khối nội dung, có ghi nguồn tài nguyên và giấy phép.", None),
      ("2.2.2. Video ngắn", 3), ("Dài 45 giây, có phụ đề, khung cuối ghi nguồn khuyến cáo.", None),
      ("2.3. Thống kê kết quả kiểm tra (giả định)", 2), ("Số liệu giả định được xử lý bằng Excel: SUMIF, COUNTIF, VLOOKUP, RANK.", None),
      ("KẾT LUẬN", 1), ("Công nghệ số giúp tuyên truyền nhanh hơn, rộng hơn nhưng đòi hỏi kiểm chứng thông tin và tôn trọng bản quyền.", None),
      ("TÀI LIỆU THAM KHẢO", 1)]
NGUON_BC = [("Bộ Giáo dục và Đào tạo", "2025", "Thông tư số 02/2025/TT-BGDĐT quy định Khung năng lực số cho người học"),
            ("Chính phủ", "2020", "Nghị định số 30/2020/NĐ-CP về công tác văn thư"),
            ("Học viện PCCC và CNCH", "2026", "Giáo trình Tin học (trình độ trung cấp)")]
d = Document()
for x, _ in BC:
    d.add_paragraph(x)
d.add_paragraph("--- Ba nguồn cần nhập bằng Insert Citation → Add New Source: ---")
for a, y, t_ in NGUON_BC:
    d.add_paragraph(f"Tác giả: {a} · Năm: {y} · Tên: {t_}")
d.save(str(TM / "TH5.3_Bao_cao_tho.docx"))

# =============================================================== TỆP MẪU EXCEL
file_excel(TM / "TH5.4_Danh_sach_co_so_GIA_DINH.xlsx", DL)
file_excel(DA / "Dap_an_TH5.4_Danh_sach_co_so.xlsx", DL, dap_an=True)
DL_B = tao_du_lieu(30, 2027)
KQ_B = [tinh(r) for r in DL_B]
wb = new()
sheet(wb, "DuLieuTho", "DỮ LIỆU THÔ – 30 cơ sở được kiểm tra (GIẢ ĐỊNH). Tự thiết kế các cột tính toán, bảng thống kê theo phiếu BTL 5B",
      HEAD_GOC, DL_B, widths=[5, 14, 26, 10, 10, 10, 10], first=True)
bang_tham_chieu(wb)
wb.save(TM / "BTL5B_Du_lieu_tho_GIA_DINH.xlsx")
TKV_B, TKP_B = gia_tri_tk(DL_B, KQ_B)

# Nội dung trình chiếu TH 5.6 dùng số liệu thống kê giả định
d = new_doc(header_text="TH 5.6 – NỘI DUNG CHO BÀI TRÌNH CHIẾU (GIẢ ĐỊNH)")
title(d, "KẾT QUẢ ĐỢT KIỂM TRA AN TOÀN PCCC TẠI KHU DÂN CƯ (GIẢ ĐỊNH)", "Đề cương 8 slide – học viên tự rút gọn chữ theo quy tắc 6 × 6")
OUT = DE_CUONG_TH56
table(d, ["Slide", "Nội dung gợi ý"], [[a, b] for a, b in OUT], widths=[5, 12])
dp(d, "Số liệu lấy từ tệp TH 5.4 (giả định). Hình minh họa: biểu tượng có sẵn trong Office hoặc tài nguyên mở có ghi giấy phép.")
save(d, TM / "TH5.6_Noi_dung_trinh_chieu_GIA_DINH.docx")

# =============================================================== PHIẾU
TH = C / "thuc-hanh"


def cham(ma_bai, ghi):
    """Ô ghi chú: bài tương ứng trên hệ thống chấm tự động CHAM-OFFICE (gói sinh bởi gen_cham_office.py)."""
    return (f'<div style="margin:6px 0 0;padding:4px 10px;border:1px dashed var(--a);border-radius:6px;font-size:12.5px;line-height:1.4">'
            f'🖥 <b>Chấm tự động:</b> bài <b>{ma_bai}</b> trên hệ thống chấm của lớp – {ghi}</div>')


GO = ("Office 2013 trở lên. Hàm IFS chỉ có từ Excel 2019 / Microsoft 365 – máy cũ hơn dùng IF lồng nhau.")
phieu(TH / "TH_5_1_Word_dinh_dang_va_bang_bieu.html", "TH 5.1", "Word: thiết lập chuẩn, định dạng văn bản và bảng biểu", "Chương 5", gio_txt(2), "Cá nhân",
      ["Thiết lập đơn vị đo, khổ giấy, lề, phông chữ, khoảng cách theo NĐ 30/2020/NĐ-CP.", "Định dạng đoạn văn, danh sách; chuyển dữ liệu thành bảng và định dạng bảng."],
      tg(2, [("Thiết lập chuẩn", 3), ("Định dạng văn bản", 5), ("Bảng biểu", 8), ("Kiểm tra, nộp", 2)]),
      ["`tep-mau/TH5.1_Van_ban_tho.docx` – văn bản chưa định dạng (giả định)."],
      [("Thiết lập chuẩn", ["File → Options → Advanced: đơn vị **Centimeters**.", "A4, lề trên 2 · dưới 2 · trái 3 · phải 1,5 cm; Times New Roman 14; cách đoạn 6pt, dòng 1,15–1,3. Bấm Set As Default (nếu máy cho phép)."]),
       ("Định dạng văn bản", ["Tiêu đề in hoa, đậm, căn giữa; dòng thứ hai nghiêng, cỡ 13.", "Các đoạn căn đều hai bên, thụt đầu dòng 1 cm.",
                              "Bốn đoạn “Thứ nhất … Thứ tư” chuyển thành danh sách đánh số; tô đậm cụm từ đầu mỗi ý."]),
       ("Bảng biểu", ["Bôi đen 6 dòng dữ liệu có Tab → Insert → Table → **Convert Text to Table** (hoặc tạo bảng 6 × 6 rồi nhập lại).",
                      "Chèn 1 dòng đầu, **Merge Cells**, gõ “KẾT QUẢ TỰ KIỂM TRA (GIẢ ĐỊNH)”. Thêm cột “Điểm” bên phải cột Ghi chú.",
                      "Căn giữa các cột Có/Không; cột STT đổi **Text Direction** ở dòng tiêu đề; tô nền dòng tiêu đề; viền ngoài đậm 1,5pt.",
                      "AutoFit Window; bật **Repeat Header Rows**; xóa 1 dòng rồi Undo để thử. [ẢNH: bảng hoàn chỉnh]"]),
       ("Kiểm tra", ["Bật Show/Hide ¶ để kiểm tra dấu cách thừa, dòng trống thừa; lưu đúng tên."])],
      ["Dùng Draw Table vẽ một bảng 3 × 3 có ô gộp chéo; thêm chú thích nguồn dưới bảng."],
      ["`MaHV_C5_TH5.1.docx`."],
      ["Lề, khổ giấy, phông đúng chuẩn (xem Layout → Margins)?", "Danh sách đánh số tự động, không gõ tay “1.”?", "Bảng có dòng tiêu đề gộp, Repeat Header Rows?",
       "Không còn dòng trống, dấu cách thừa?"],
      [("Thiết lập chuẩn đúng, đủ", 3), ("Định dạng văn bản đúng yêu cầu", 2), ("Bảng đủ các thao tác", 3), ("Thẩm mỹ, thao tác nhanh, trả lời câu hỏi", 2)], accent=ACC,
      extra_top=cham("W1", "tải tệp thô ngay trên trang bài, định dạng rồi nộp .docx (nộp nhiều lần, tính lần cao nhất); không thêm, bớt chữ so với tệp thô."))

phieu(TH / "TH_5_2_Word_van_ban_hanh_chinh.html", "TH 5.2", "Word: trình bày văn bản hành chính theo thể thức", "Chương 5", gio_txt(2), "Cá nhân",
      ["Trình bày một kế hoạch (giả định) đúng thể thức, mẫu chữ theo NĐ 30/2020/NĐ-CP.", "Dùng bảng ẩn viền, đường kẻ, Condensed, số trang Different First Page.",
       "Lưu PDF và đặt tên tệp theo quy tắc."],
      tg(2, [("Thiết lập, phần đầu", 6), ("Nội dung", 4), ("Nơi nhận, chữ ký", 4), ("Số trang, PDF", 3), ("Đối chiếu, nộp", 1)]),
      ["`tep-mau/TH5.2_Noi_dung_ke_hoach_tho_GIA_DINH.docx` – chữ thô, chưa định dạng."],
      [("Phần đầu văn bản", ["Thiết lập A4, lề, Times New Roman. Tạo bảng 2 cột × 2 dòng (cột trái ≈ 6,5 cm).",
                             "Ô trái: tên cơ quan chủ quản (in hoa, đứng, 12–13, được viết tắt “UBND”), tên cơ quan ban hành (in hoa, đứng, **đậm**, 12–13); ô phải: Quốc hiệu (in hoa, đậm, 12–13), Tiêu ngữ (đậm, 13–14).",
                             "Dòng 2: “Số: 15/KH-UBND” (13) · địa danh, ngày tháng (**nghiêng**, 13–14).",
                             "Kẻ đường thẳng dưới tên cơ quan, dưới tiêu ngữ (Shapes → Line, giữ Shift); chữ bị rơi dòng: Ctrl + D → Condensed. Bỏ viền bảng."]),
       ("Tên loại, trích yếu, nội dung", ["“KẾ HOẠCH” in hoa đậm 14, căn giữa; trích yếu in thường đậm 14; đường kẻ ngắn bên dưới.",
                                          "Nội dung 14, căn đều, thụt đầu dòng 1 cm, cách đoạn 6pt; mục I, II, III in hoa đậm; 1., 2. đậm khi có tiêu đề."]),
       ("Nơi nhận, chữ ký", ["Bảng 2 cột ẩn viền: trái “Nơi nhận:” (nghiêng, đậm, 12), danh sách (11); phải: TM., KT., chức vụ (in hoa, đậm, 14), họ tên (đậm, 14)."]),
       ("Số trang, lưu", ["Thêm vài dòng để văn bản sang trang 2; Insert → Page Number → Top Number 3; tích Different First Page.",
                          "Lưu `.docx` và PDF theo tên: `KH_UBND_15_05032026_TuyenTruyen_PCCC`. [ẢNH: phần đầu văn bản]"])],
      ["Soạn thêm 1 công văn ngắn (trích yếu “V/v …” cỡ 12–13 dưới số, ký hiệu) gửi các tổ dân phố về lịch tuyên truyền."],
      ["`MaHV_C5_TH5.2.docx` và `KH_UBND_15_05032026_TuyenTruyen_PCCC.pdf`."],
      ["Đúng vị trí 9 thành phần thể thức?", "Đúng cỡ, kiểu chữ từng thành phần (đối chiếu bảng mẫu chữ)?", "Trang 1 không có số trang, trang 2 có số ở giữa lề trên?",
       "Bảng không còn viền khi in (xem Print Preview)?", "Tên tệp PDF đúng quy tắc?"],
      [("Đúng vị trí thành phần thể thức", 3), ("Đúng mẫu chữ, lề, khoảng cách", 3), ("Số trang, PDF, tên tệp đúng", 2), ("Thao tác thành thạo, trả lời câu hỏi", 2)], accent=ACC,
      extra_top=cham("W2", "nộp .docx; xóa dòng ghi chú “GIẢ ĐỊNH” cuối tệp thô. Đường kẻ, số trang, PDF, tên tệp giáo viên kiểm tra thêm."))

phieu(TH / "TH_5_3_Word_trich_dan_muc_luc_bia_bao_mat.html", "TH 5.3", "Word: trích dẫn, mục lục, trang bìa, bảo mật, PDF", "Chương 5", gio_txt(2), "Cá nhân",
      ["Gán Heading, chèn và cập nhật mục lục tự động.", "Tạo Footnote, Citation, Bibliography.", "Tạo trang bìa; đặt mật khẩu, hạn chế chỉnh sửa; lưu PDF."],
      tg(2, [("Heading, mục lục", 6), ("Trích dẫn, chú thích", 4), ("Trang bìa, số trang", 4), ("Bảo mật, PDF", 3), ("Nộp", 1)]),
      ["`tep-mau/TH5.3_Bao_cao_tho.docx` – báo cáo thu hoạch chưa định dạng (giả định)."],
      [("Heading và mục lục", ["Gán **Heading 1**: MỞ ĐẦU, CHƯƠNG 1, CHƯƠNG 2, KẾT LUẬN, TÀI LIỆU THAM KHẢO · **Heading 2**: 1.1, 1.2, 2.1… · **Heading 3**: 2.2.1, 2.2.2.",
                                   "Sửa style Heading 1 (Modify): Times New Roman 14, đậm, in hoa, màu đen – áp dụng cho cả tài liệu.",
                                   "Sau trang bìa, chèn trang mới, References → Table of Contents → Automatic Table 1; Custom: dấu dẫn chấm, 3 cấp."]),
       ("Trích dẫn, chú thích", ["Insert Citation → Add New Source cho 3 nguồn ở cuối tệp (Type: Document hoặc Book); chèn trích dẫn vào câu tương ứng.",
                                 "Dưới Heading “TÀI LIỆU THAM KHẢO”: References → **Bibliography**.", "Thêm 1 **Footnote** giải thích “CRAAP” ở mục 2.1."]),
       ("Trang bìa, số trang", ["Insert → Cover Page (hoặc tự thiết kế: Page Borders – This section – First page only); điền tên báo cáo, họ tên, lớp, năm.",
                                "Số trang ở chân trang, không hiện ở trang bìa (Different First Page)."]),
       ("Cập nhật, bảo mật, PDF", ["Thêm 1 mục “2.4. Bài học kinh nghiệm” (Heading 2) → Update Field → Update entire table.",
                                   "Restrict Editing chỉ cho **Comments**, mật khẩu do giáo viên quy định; lưu bản PDF. [ẢNH: mục lục đã cập nhật]"])],
      ["Tạo bản thứ hai có Encrypt with Password; gửi mật khẩu cho giáo viên qua kênh khác với kênh gửi tệp."],
      ["`MaHV_C5_TH5.3.docx` (đã Restrict Editing) và `MaHV_C5_TH5.3.pdf`."],
      ["Mục lục có đủ 3 cấp, có mục 2.4 mới?", "3 trích dẫn và Bibliography tự tạo?", "Trang bìa không có số trang?", "Mở tệp .docx thấy không sửa được nội dung?"],
      [("Heading, mục lục đúng, đã cập nhật", 3), ("Trích dẫn, Bibliography, Footnote", 3), ("Bìa, số trang, bảo mật, PDF", 2), ("Thao tác, trả lời câu hỏi", 2)], accent=ACC)

phieu(TH / "TH_5_4_Excel_cong_thuc_va_ham.html", "TH 5.4", "Excel: địa chỉ ô, công thức và các nhóm hàm cơ bản", "Chương 5", gio_txt(2), "Cá nhân",
      ["Dùng đúng địa chỉ tương đối, tuyệt đối.", "Dùng hàm chuỗi, tìm kiếm, logic, toán học – thống kê trên dữ liệu giả định.", "Lập bảng thống kê tổng hợp."],
      tg(2, [("Hàm chuỗi, tìm kiếm", 4), ("Hàm logic", 5), ("ROUND, xếp loại, RANK", 3), ("Bảng thống kê", 5), ("Nộp", 1)]),
      ["`tep-mau/TH5.4_Danh_sach_co_so_GIA_DINH.xlsx` – sheet DuLieu (20 cơ sở), BangThamChieu, ThongKe.", GO],
      [("Hàm chuỗi, tìm kiếm (dòng 3, rồi kéo xuống)", ["H: `=LEFT(B3,2)` · J: `=MID(B3,4,3)` · K: `=RIGHT(B3,3)`.",
                                                       "I: VLOOKUP mã loại trong `BangThamChieu!$A$3:$B$7`, cột 2, dò chính xác.",
                                                       "L: HLOOKUP mã loại trong `BangThamChieu!$B$10:$F$11`, hàng 2. M: `=ROUND(D3/L3,0)`."]),
       ("Hàm logic", ["N: “Đủ” nếu số bình hiện có ≥ số bình cần, ngược lại “Thiếu”.",
                      "O: “Đạt” nếu **0 lỗi và đủ bình**; còn lại: **≥ 3 lỗi** → “Không đạt”, khác → “Khắc phục” (IF lồng + AND).",
                      "P: “Có” nếu ≥ 3 lỗi **hoặc** thiếu bình (IF + OR), ngược lại “Không”."]),
       ("Làm tròn, xếp loại, xếp hạng", ["Q: điểm làm tròn 1 chữ số. R: ≥ 9 Xuất sắc · ≥ 8 Tốt · ≥ 6,5 Khá · ≥ 5 Trung bình · còn lại Yếu (IFS hoặc IF lồng).",
                                          "S: RANK theo cột Q, giảm dần, vùng **tuyệt đối**."]),
       ("Sheet ThongKe", ["Cột B: SUM, COUNT, AVERAGE (làm tròn 2 chữ số), MAX, MIN, 3 COUNTIF theo kết quả.",
                          "Cột C dòng Đạt, Khắc phục, Không đạt: tỷ lệ % = số lượng / ô tổng số cơ sở **cố định $** × 100, làm tròn 1 chữ số.",
                          "Bảng theo phường: COUNTIF số cơ sở, SUMIF tổng số lỗi. [ẢNH: sheet ThongKe]"])],
      ["Tô màu tự động (Conditional Formatting) cột O: Không đạt màu đỏ, Đạt màu xanh."],
      ["`MaHV_C5_TH5.4.xlsx`."],
      ["Không có ô #N/A, #VALUE!, #DIV/0!?", "Kéo công thức xuống dòng cuối vẫn đúng (kiểm tra dòng 22)?", "Số cơ sở Đạt + Khắc phục + Không đạt = 20?",
       "Tổng tỷ lệ ≈ 100%?"],
      [("Hàm chuỗi, tìm kiếm đúng", 3), ("Hàm logic, làm tròn, xếp loại, xếp hạng đúng", 3), ("Bảng thống kê đúng, địa chỉ $ đúng", 2), ("Giải thích công thức bất kỳ", 2)],
      accent=ACC, extra_top=cham("E01", "cùng dữ liệu nhưng bảng tra cứu và thống kê nằm ngay trên sheet DuLieu (vùng tra cứu ghi ở sheet Câu hỏi); "
                                        "mọi ô kết quả phải là công thức – hệ thống đổi dữ liệu để kiểm tra."))

phieu(TH / "TH_5_5_Excel_loc_sap_xep_bao_mat_PDF.html", "TH 5.5", "Excel: sắp xếp, lọc dữ liệu, bảo vệ và xuất PDF", "Chương 5", gio_txt(1), "Cá nhân",
      ["Sắp xếp nhiều cấp, lọc theo chuỗi và số.", "Bảo vệ trang tính, đặt mật khẩu tệp.", "Thiết lập trang in và xuất PDF."],
      tg(1, [("Sắp xếp, lọc", 5), ("Bảo vệ", 2), ("Page Setup, PDF", 4), ("Nộp", 1)]),
      ["Tệp TH 5.4 đã hoàn thành của bản thân (lưu thành bản mới `MaHV_C5_TH5.5.xlsx`)."],
      [("Sắp xếp", ["Sao chép sheet DuLieu thành sheet **SapXep**; sắp xếp theo Phường (A→Z), rồi Điểm làm tròn (lớn → nhỏ) bằng Data → Sort (Add Level).",
                    "Lưu ý: chọn **toàn bộ bảng** trước khi sắp xếp."]),
       ("Lọc (trên sheet DuLieu, chụp ảnh từng kết quả)", ["Text Filter: Mã cơ sở **Begins with** “NH”.", "Number Filter: Diện tích **Between** 200 và 400.",
                                                           "Kết quả = “Không đạt” **và** Phường = P02.", "**Top 10** → Top 5 theo điểm. Sau mỗi lần: Clear Filter. [ẢNH: kết quả lọc]"]),
       ("Bảo vệ", ["Review → Protect Sheet cho sheet ThongKe (mật khẩu do giáo viên quy định); thử sửa một ô để thấy thông báo."]),
       ("Trang in, PDF", ["Sheet DuLieu: Page Layout → Landscape, A4, Fit All Columns on One Page, căn giữa ngang, Print Titles lặp dòng 2.",
                          "Save As → PDF: `MaHV_C5_TH5.5.pdf`."])],
      ["Dùng Custom Filter: Tên cơ sở **Contains** “Xưởng” **Or** “Nhà trọ”."],
      ["`MaHV_C5_TH5.5.xlsx`, `MaHV_C5_TH5.5.pdf`, ảnh 4 kết quả lọc."],
      ["Sheet SapXep đúng thứ tự 2 cấp, dữ liệu không lệch dòng?", "PDF vừa 1 trang ngang, có dòng tiêu đề?", "Sheet ThongKe đã khóa?"],
      [("Sắp xếp, lọc đúng", 4), ("Bảo vệ đúng", 2), ("PDF đúng thiết lập", 2), ("Thao tác, trả lời câu hỏi", 2)], accent=ACC)

phieu(TH / "TH_5_6_PowerPoint_thiet_ke_va_hieu_ung.html", "TH 5.6", "PowerPoint: thiết kế bài trình chiếu, hiệu ứng, xuất PDF và video", "Chương 5", gio_txt(2), "Cá nhân",
      ["Tạo bài trình chiếu 8 slide đúng cấu trúc, áp dụng nguyên tắc 3 phông – 2 màu – 6 × 6.", "Chèn hình, SmartArt, liên kết; tạo hiệu ứng, chuyển slide có thời gian.",
       "Trình chiếu, xuất PDF và MP4."],
      tg(2, [("Thiết kế, nội dung", 7), ("Chèn đối tượng", 4), ("Hiệu ứng, Timing", 4), ("Trình chiếu, xuất", 2), ("Nộp", 1)]),
      ["`tep-mau/TH5.6_Noi_dung_trinh_chieu_GIA_DINH.docx` – đề cương 8 slide, số liệu giả định từ TH 5.4."],
      [("Thiết kế và nội dung", ["Ctrl + N; Design → Themes, Variants (≤ 2 màu chủ đạo); 8 slide theo đề cương: tựa đề – nội dung – triển khai – kết thúc.",
                                 "Rút gọn chữ theo **6 × 6**, cỡ chữ nội dung ≥ 24–28, tối đa 3 phông."]),
       ("Chèn đối tượng", ["Slide 5: **SmartArt** (hoặc bảng) số cơ sở theo phường; slide 4: Shapes làm 3 ô số liệu Đạt/Khắc phục/Không đạt.",
                           "Biểu tượng: Insert → Icons (nếu có) hoặc ảnh từ kho mở có ghi giấy phép.", "Slide 2: mỗi mục là **Hyperlink** tới slide tương ứng (Place in This Document)."]),
       ("Hiệu ứng", ["Entrance cho các ô số liệu (Start: After Previous); SmartArt: Effect Options → One by One.",
                     "Transitions cùng 1 kiểu, Duration 0,5–1 giây; **After 00:05** cho mọi slide → Apply To All.",
                     "Slide 2: **mọi đối tượng** có hiệu ứng Entrance · Slide 3: mọi đối tượng có **Float In** (Entrance) và **Float Out** (Exit)."]),
       ("Trình chiếu, xuất", ["F5 xem thử, sửa chữ tràn. Save As → PDF; File → Export → Create a Video (720p) → MP4. [ẢNH: slide 4 khi trình chiếu]"])],
      ["Chèn 1 video ngắn (sản phẩm BTL 3) vào slide 6, thiết lập phát tự động."],
      ["`MaHV_C5_TH5.6.pptx`, `.pdf`, `.mp4`."],
      ["Đủ 8 slide, đúng cấu trúc?", "Không slide nào quá 6 dòng, chữ không tràn?", "Liên kết ở slide 2 hoạt động?", "Video tự chạy hết các slide?"],
      [("Đủ cấu trúc, nội dung đúng số liệu", 3), ("Thiết kế theo nguyên tắc", 3), ("Hiệu ứng, liên kết, xuất tệp", 2), ("Trình chiếu thử 1 phút, trả lời câu hỏi", 2)], accent=ACC,
      extra_top=cham("PP1", "nộp .pptx; 3 yêu cầu bắt buộc: mọi slide After 00:05, slide 2 có Entrance, slide 3 có Float In + Float Out."))

phieu(TH / "BTL_5A_Word_Bao_cao_hoan_chinh.html", "BTL 5A", "Word: hồ sơ báo cáo kết quả đợt tuyên truyền PCCC (giả định)", "Chương 5", gio_txt(3), "Cá nhân",
      ["Tổng hợp các kỹ năng Word thành một hồ sơ hoàn chỉnh 6–10 trang.", "Kết hợp văn bản hành chính, báo cáo có mục lục, trích dẫn, bảng biểu.",
       "Bảo mật, xuất PDF, đặt tên tệp đúng quy tắc."],
      tg(3, [("Lập dàn ý, thu thập nội dung", 3), ("Công văn gửi kèm", 5), ("Báo cáo chính", 8), ("Bìa, mục lục, trích dẫn", 4), ("Rà soát, bảo mật, PDF", 4)]),
      ["Sản phẩm BTL 2, BTL 3, BTL 4 của nhóm (dùng nội dung); kết quả TH 5.2, TH 5.3."],
      [("Công văn gửi kèm (1 trang)", ["Đơn vị giả định gửi báo cáo lên cấp trên; đúng thể thức công văn: số, ký hiệu, trích yếu “V/v …” dưới số, “Kính gửi:”, nơi nhận, chữ ký."]),
       ("Báo cáo chính", ["Trang bìa · mục lục tự động · MỞ ĐẦU · I. Kết quả tuyên truyền (dùng BTL 3) · II. Phòng chống lừa đảo trực tuyến (dùng BTL 4) · III. Kiến nghị · TÀI LIỆU THAM KHẢO.",
                          "Ít nhất 1 bảng (có Repeat Header Rows), 1 hình có chú thích, 2 Footnote, 3 Citation + Bibliography.",
                          "Chuẩn NĐ 30/2020: A4, lề, Times New Roman 13–14, cách đoạn ≥ 6pt; số trang không hiện ở bìa."]),
       ("Rà soát, bảo mật", ["Cập nhật mục lục; kiểm tra chính tả (Review → Spelling); Restrict Editing chỉ cho Comments.",
                             "Xuất PDF; đặt tên theo quy tắc, ví dụ `BC_LopXX_01_15052026_KetQua_TuyenTruyen_PCCC`."])],
      ["Dùng Mail Merge tạo 5 giấy mời dự buổi tuyên truyền từ danh sách (giả định) trong Excel."],
      ["`<TenTheoQuyTac>.docx` (đã Restrict Editing) và `.pdf`."],
      ["Công văn đúng thể thức?", "Mục lục đúng, đã cập nhật?", "Đủ bảng, hình, Footnote, Citation, Bibliography?", "Không lỗi chính tả, không thông tin cá nhân thật?", "Tên tệp đúng quy tắc?"],
      [("Đủ thành phần hồ sơ", 2), ("Đúng thể thức, định dạng chuẩn", 3), ("Mục lục, trích dẫn, bảng, hình, bảo mật", 3), ("Nội dung mạch lạc, trình bày đẹp", 2)],
      accent=ACC, loai="Phiếu bài tập lớn")

phieu(TH / "BTL_5B_Excel_Bang_theo_doi_ket_qua.html", "BTL 5B", "Excel: bảng theo dõi kết quả kiểm tra 30 cơ sở (giả định)", "Chương 5", gio_txt(2), "Cá nhân",
      ["Tự thiết kế bảng tính hoàn chỉnh từ dữ liệu thô: cột tính toán, thống kê, lọc, bảo vệ, in.", "Vận dụng tổng hợp các nhóm hàm đã học.", "Rút ra 3 nhận xét từ số liệu."],
      tg(2, [("Thiết kế cột tính", 6), ("Thống kê", 3), ("Lọc, sắp xếp", 1), ("Bảo vệ, in PDF", 1), ("Nhận xét, nộp", 1)]),
      ["`tep-mau/BTL5B_Du_lieu_tho_GIA_DINH.xlsx` – 30 cơ sở, chỉ có 7 cột gốc và bảng tham chiếu.", GO],
      [("Cột tính toán (tự đặt tiêu đề, định dạng)", ["Tối thiểu: loại hình (LEFT + VLOOKUP), phường (MID), định mức (HLOOKUP), số bình cần (ROUND), kết quả (IF + AND), cần tái kiểm tra (IF + OR), xếp loại (IFS/IF), hạng (RANK).",
                                                    "Định dạng: tiêu đề in đậm, tô nền, Wrap Text, đường viền; số có định dạng thống nhất."]),
       ("Bảng thống kê", ["Sheet mới **TongHop**: theo phường (COUNTIF số cơ sở, SUMIF số lỗi, tỷ lệ Đạt %) và theo loại hình.",
                          "Dòng tổng cộng; tỷ lệ dùng địa chỉ tuyệt đối."]),
       ("Lọc, sắp xếp", ["Sheet **CanTaiKiemTra**: chép các cơ sở có “Cần kiểm tra lại = Có” (dùng Filter rồi copy), sắp xếp theo số lỗi giảm dần."]),
       ("Bảo vệ, in", ["Protect Sheet TongHop; Page Setup ngang, vừa 1 trang, lặp tiêu đề; xuất PDF sheet DuLieu và TongHop."]),
       ("Nhận xét", ["Ô ghi chú cuối TongHop: 3 nhận xét có số liệu (ví dụ phường nhiều lỗi nhất, loại hình hay thiếu bình)."])],
      ["Vẽ biểu đồ cột số cơ sở theo phường (Insert → Chart) và đặt tiêu đề, nhãn dữ liệu."],
      ["`MaHV_C5_BTL5B.xlsx` và `MaHV_C5_BTL5B.pdf`."],
      ["Mọi công thức kéo đến dòng 32 vẫn đúng, không lỗi #?", "Tổng số cơ sở trong TongHop = 30?", "Sheet CanTaiKiemTra đúng danh sách?", "3 nhận xét có số liệu cụ thể?"],
      [("Cột tính toán đúng, đủ", 4), ("Bảng thống kê đúng", 2), ("Lọc, bảo vệ, in PDF đúng", 2), ("Định dạng, nhận xét, giải thích", 2)], accent=ACC, loai="Phiếu bài tập lớn")

phieu(TH / "BTL_5C_PowerPoint_Trinh_bay_ket_qua.html", "BTL 5C", "PowerPoint: trình bày kết quả và thông điệp tuyên truyền", "Chương 5", gio_txt(2), "Nhóm 4–5 học viên",
      ["Thiết kế bài trình chiếu 10–12 slide từ kết quả BTL 5B và sản phẩm BTL 3, BTL 4.", "Thuyết trình 5 phút, trả lời câu hỏi.", "Xuất PDF, MP4."],
      tg(2, [("Thống nhất nội dung, phân công", 2), ("Thiết kế slide", 5), ("Hiệu ứng, tập thuyết trình", 2), ("Thuyết trình, đánh giá", 3)]),
      ["Tệp BTL 5B của các thành viên; sản phẩm BTL 3, BTL 4; phiếu đánh giá chéo BTL 3 (dùng lại tiêu chí)."],
      [("Nội dung", ["Tựa đề · nội dung · kết quả kiểm tra (số liệu BTL 5B, chọn 1 bài của thành viên) · lỗi thường gặp · thông điệp tuyên truyền (BTL 3) · phòng chống lừa đảo (BTL 4) · kiến nghị · kết thúc.",
                     "Mỗi thành viên phụ trách 2–3 slide và trình bày phần mình."]),
       ("Thiết kế", ["Một Theme cho cả nhóm, ≤ 3 phông, 2 màu chính, quy tắc 6 × 6; ít nhất 1 SmartArt, 1 bảng hoặc biểu đồ, 1 video hoặc ảnh có ghi nguồn.",
                     "Slide nội dung có Hyperlink tới các phần."]),
       ("Hiệu ứng, xuất", ["Animations có chủ đích; Transitions thống nhất; xuất PDF và MP4 (After 00:10 mỗi slide)."]),
       ("Thuyết trình", ["5 phút/nhóm + 2 phút hỏi đáp; nhóm khác chấm theo tiêu chí phiếu."])],
      ["Ghi âm lời thuyết minh (Slide Show → Record) để video tự chạy có tiếng."],
      ["`NhomXX_C5_BTL5C.pptx`, `.pdf`, `.mp4`."],
      ["Số liệu khớp BTL 5B?", "Không slide nào vi phạm 6 × 6?", "Mọi hình ảnh có nguồn, đúng giấy phép?", "Mỗi thành viên đều trình bày?"],
      [("Nội dung đủ, chính xác", 3), ("Thiết kế đúng nguyên tắc, thẩm mỹ", 3), ("Hiệu ứng, liên kết, xuất tệp", 1), ("Thuyết trình, trả lời câu hỏi", 3)], accent=ACC, loai="Phiếu bài tập lớn")

# =============================================================== GIÁO ÁN
ga = giao_an(C / "bai-giang" / "Giao_an_Chuong_5.docx", 5, TEN_CHUONG[5],
    {"Kiến thức": ["Trình bày được chức năng, cách sử dụng cơ bản của Word, Excel, PowerPoint; quy định về thể thức văn bản hành chính."],
     "Kỹ năng": ["Soạn thảo, định dạng văn bản hành chính và tài liệu nhiều trang có mục lục, trích dẫn; bảo mật, xuất PDF.",
                 "Dùng công thức, hàm cơ bản, lọc, sắp xếp, bảo vệ bảng tính; thiết kế, trình chiếu, xuất bài trình chiếu."],
     "Năng lực tự chủ và trách nhiệm": ["Làm việc cẩn thận, chính xác; tuân thủ quy định về văn bản, bảo mật tài liệu."]},
    ["Máy chiếu, " + FILE_HTML + "; phòng máy cài Microsoft Office (ghi rõ phiên bản – quyết định cách dạy IFS).",
     "Tệp mẫu trong chuong-5/tep-mau; đáp án Excel có công thức và văn bản mẫu đúng thể thức trong dap-an-GV.",
     "Quy định trước mật khẩu dùng cho bài tập (không dùng mật khẩu cá nhân của học viên).", "Đề kiểm tra định kỳ 2 (07_kiem-tra-thi)."],
    [("Giờ LT 1 (45 phút) – Microsoft Word", lt_rows(S, [
        (1, 3, "Ổn định lớp, kiểm tra bài cũ (MFA, mật khẩu mạnh), giới thiệu chương, màn hình Word", "Trả lời", "–"),
        (4, 5, "Thiết lập chuẩn NĐ 30/2020, bảng biểu (làm mẫu)", "Quan sát, ghi các thông số", "–"),
        (6, 8, "Thể thức, mẫu chữ, kỹ thuật căn chỉnh văn bản hành chính", "Chỉ lỗi thể thức trên văn bản mẫu", "–"),
        (9, 12, "Trích dẫn, mục lục, bìa, bảo mật, PDF", "Quan sát", "–"), (13, 13, "Kiểm tra nhanh", "Trả lời", "–")])),
     ("Giờ LT 2 (45 phút) – Microsoft Excel và PowerPoint", lt_rows(S, [
        (14, 15, "Khái niệm, địa chỉ ô (làm mẫu F4)", "Dự đoán kết quả khi kéo công thức", "–"),
        (16, 19, "Các nhóm hàm trên dữ liệu giả định", "Viết công thức theo yêu cầu", "–"),
        (20, 21, "Lọc, sắp xếp, bảo vệ, PDF", "–", "–"), (22, 24, "PowerPoint: cấu trúc, nguyên tắc, hiệu ứng, xuất tệp", "Chỉ lỗi thiết kế", "–"),
        (25, 26, "Câu hỏi nhanh, ghi nhớ, giao nhiệm vụ", "Trả lời", "–")])),
     ("TH 5.1 (120 phút) – Word: thiết lập, định dạng, bảng", moc(2, [
        (3, "Làm mẫu Options, Page Setup.", "Thiết lập chuẩn.", "Tệp đã thiết lập"), (5, "Kiểm tra danh sách tự động.", "Định dạng văn bản.", "–"),
        (8, "Hỗ trợ Convert Text to Table, Merge, Repeat Header.", "Làm bảng.", "Bảng"), (2, "Chấm nhanh theo tiêu chí.", "Nộp.", "Tệp nộp")])),
     ("TH 5.2 (120 phút) – Word: văn bản hành chính", moc(2, [
        (6, "Chiếu văn bản mẫu đúng thể thức; hỗ trợ bảng phần đầu.", "Trình bày phần đầu.", "–"), (4, "Kiểm tra mẫu chữ.", "Nội dung.", "–"),
        (4, "–", "Nơi nhận, chữ ký.", "–"), (3, "Kiểm tra Different First Page.", "Số trang, PDF.", "PDF"), (1, "Đối chiếu với đáp án.", "Nộp.", "Tệp nộp")])),
     ("TH 5.3 (120 phút) – Word: trích dẫn, mục lục, bìa, bảo mật", moc(2, [
        (6, "Làm mẫu Modify style Heading.", "Heading, mục lục.", "Mục lục"), (4, "Hướng dẫn Add New Source.", "Trích dẫn, Bibliography.", "–"),
        (4, "–", "Bìa, số trang.", "–"), (3, "Thông báo mật khẩu bài tập.", "Cập nhật, bảo mật, PDF.", "PDF"), (1, "–", "Nộp.", "–")])),
     ("TH 5.4 (120 phút) – Excel: công thức, hàm", moc(2, [
        (4, "Làm mẫu dòng 3, kéo xuống; nhắc $.", "Hàm chuỗi, tìm kiếm.", "Cột H–M"), (5, "Hỗ trợ IF lồng + AND/OR.", "Hàm logic.", "Cột N–P"),
        (3, "Nhắc phiên bản Office cho IFS.", "ROUND, xếp loại, RANK.", "Cột Q–S"), (5, "Đối chiếu số liệu đáp án.", "Bảng thống kê.", "Sheet ThongKe"),
        (1, "–", "Nộp.", "–")])),
     ("TH 5.5 (60 phút) – Excel: lọc, bảo vệ, PDF", moc(1, [
        (5, "Làm mẫu Sort nhiều cấp.", "Sắp xếp, lọc.", "Ảnh kết quả lọc"), (2, "–", "Protect Sheet.", "–"), (4, "Hỗ trợ Page Setup.", "In PDF.", "PDF"), (1, "–", "Nộp.", "–")])),
     ("TH 5.6 (120 phút) – PowerPoint", moc(2, [
        (7, "Duyệt nhanh thiết kế, nhắc 6 × 6.", "Thiết kế, nhập nội dung.", "8 slide"), (4, "Hỗ trợ SmartArt, Hyperlink.", "Chèn đối tượng.", "–"),
        (4, "–", "Hiệu ứng, Timing.", "–"), (2, "–", "Trình chiếu, xuất PDF, MP4.", "PDF, MP4"), (1, "–", "Nộp.", "–")])),
     ("BTL 5A (180 phút) – Word: hồ sơ hoàn chỉnh", moc(3, [
        (3, "Duyệt dàn ý.", "Lập dàn ý.", "Dàn ý"), (5, "Kiểm tra thể thức công văn.", "Soạn công văn.", "Công văn"), (8, "Hỗ trợ cá nhân.", "Soạn báo cáo.", "Báo cáo"),
        (4, "–", "Bìa, mục lục, trích dẫn.", "–"), (4, "Chấm theo tiêu chí.", "Rà soát, bảo mật, PDF.", "PDF")])),
     ("BTL 5B (120 phút) – Excel: bảng theo dõi", moc(2, [
        (6, "Hỗ trợ, không làm thay.", "Thiết kế cột tính.", "Sheet dữ liệu"), (3, "–", "Bảng thống kê.", "TongHop"), (1, "–", "Lọc, sắp xếp.", "CanTaiKiemTra"),
        (1, "–", "Bảo vệ, PDF.", "PDF"), (1, "Đối chiếu số liệu đáp án.", "Nhận xét, nộp.", "Tệp nộp")])),
     ("BTL 5C (120 phút) – PowerPoint: trình bày kết quả", moc(2, [
        (2, "Duyệt nội dung.", "Phân công.", "–"), (5, "Hỗ trợ thiết kế.", "Thiết kế slide.", "PPTX"), (2, "–", "Hiệu ứng, tập dượt.", "–"),
        (3, "Điều hành thuyết trình, chấm.", "Thuyết trình, chấm chéo.", "Phiếu chấm")])),
     ("Kiểm tra định kỳ 2 (120 phút)", moc(2, [
        (1, "Phổ biến quy chế, phát đề, tệp dữ liệu.", "Nhận đề.", "–"), (16, "Coi kiểm tra.", "Làm bài thực hành Word, Excel, PowerPoint.", "Tệp bài làm"),
        (1, "Thu bài, kiểm tra tên tệp.", "Nộp bài.", "–")]))],
    S,
    ["Đọc Chương 5 giáo trình (tr. 112–177), làm câu hỏi ôn tập chương 5.", "Tự luyện thêm trên máy cá nhân với tệp dữ liệu giả định.",
     "Ôn tập toàn môn chuẩn bị thi kết thúc (ngân hàng câu hỏi trong 07_kiem-tra-thi do giáo viên phổ biến phạm vi)."],
    ["Hàm IFS chỉ có từ Excel 2019 / Microsoft 365; tệp mẫu và đáp án dùng IF lồng để tương thích Office 2013 " + "[CẦN GV XÁC NHẬN phiên bản Office phòng máy].",
     "Định mức m²/bình trong dữ liệu là số giả định để luyện hàm HLOOKUP, không phải quy chuẩn PCCC.",
     "Văn bản mẫu TH 5.2 dùng cơ quan, số, người ký giả định."],
    file_html=FILE_HTML,
    danh_gia=["**Kiểm tra định kỳ 2 (hệ số 2)**: 120 phút thực hành Word + Excel + PowerPoint cuối chương. Đề, đáp án: 07_kiem-tra-thi.",
              "Đánh giá 6 bài TH, 3 BTL theo tiêu chí trong phiếu."])
print("Ch5 – phút LT:", ga)

# =============================================================== ĐÁP ÁN GV
d = new_doc(landscape=True)
title(d, "ĐÁP ÁN VÀ HƯỚNG DẪN CHẤM – CHƯƠNG 5", "CHỈ DÀNH CHO GIÁO VIÊN – không phát cho học viên")
h(d, "TH 5.2 – Văn bản đúng thể thức")
dp(d, "Xem tệp `Dap_an_TH5.2_KH_UBND_15_05032026_TuyenTruyen_PCCC.docx` cùng thư mục (A4, lề 2/2/3/1,5 cm, mẫu chữ theo NĐ 30/2020/NĐ-CP, số trang không hiện ở trang 1).")
h(d, "TH 5.4 – Công thức dòng 3 (kéo xuống đến dòng 22)")
table(d, ["Cột", "Công thức đáp án (tương thích Office 2013)"], [[c_, f] for c_, f in zip("HIJKLMNOPQRS", cong_thuc(3))], widths=[2, 22], size=10)
dp(d, "Chấp nhận cách viết tương đương: IFS ở cột R (Excel 2019+); VLOOKUP(LEFT(B3,2),…) thay vì tham chiếu cột H; FALSE thay cho 0.")
h(d, "TH 5.4 – Kết quả mong đợi từng cơ sở")
table(d, ["STT", "Mã", "Loại hình", "Định mức", "Bình cần / có", "Số lỗi", "Kết quả", "Tái KT", "Điểm", "Xếp loại", "Hạng"],
      [[r[0], r[1], k[1], k[4], f"{int(k[5])} / {r[4]}", r[5], k[7], k[8], k[9], k[10], hg] for r, k, hg in zip(DL, KQ, HANG)],
      widths=[1.1, 2.6, 4.2, 1.6, 2.2, 1.3, 2.3, 1.5, 1.4, 2.2, 1.3], size=9)
h(d, "TH 5.4 – Sheet ThongKe")
table(d, ["Chỉ tiêu", "Giá trị"], [[a, str(v)] for (a, _), v in zip(TK, TKV)]
      + [[f"Tỷ lệ {x}", f"{r1(TKV[5 + i] / TKV[1] * 100, 1)} %"] for i, x in enumerate(("Đạt", "Khắc phục", "Không đạt"))]
      + [[f"Phường {ph}", f"{n} cơ sở · {l} lỗi"] for ph, n, l in TKP], widths=[10, 6])
h(d, "TH 5.5 – Kết quả lọc")
bullets(d, [f"Mã bắt đầu “NH”: {sum(1 for r in DL if r[1].startswith('NH'))} cơ sở.",
            f"Diện tích 200–400 m²: {sum(1 for r in DL if 200 <= r[3] <= 400)} cơ sở.",
            f"Không đạt và phường P02: {sum(1 for k in KQ if k[7] == 'Không đạt' and k[2] == 'P02')} cơ sở.",
            "Top 5 theo điểm: lưu ý Top 10 của Excel có thể hiện nhiều hơn 5 dòng khi có điểm bằng nhau."])
h(d, "BTL 5B – Số liệu đối chiếu (30 cơ sở, dữ liệu giả định)")
table(d, ["Chỉ tiêu", "Giá trị"], [[a, str(v)] for (a, _), v in zip(TK, TKV_B)] + [[f"Phường {ph}", f"{n} cơ sở · {l} lỗi"] for ph, n, l in TKP_B]
      + [["Số cơ sở cần kiểm tra lại", str(sum(1 for k in KQ_B if k[8] == "Có"))]], widths=[10, 6])
h(d, "Lỗi hay gặp, cách chấm")
table(d, ["Lỗi", "Xử lý"], [
    ["Thiếu $ ở bảng tham chiếu → #N/A ở các dòng dưới", "Trừ tiêu chí công thức; yêu cầu sửa bằng F4."],
    ["Gõ tay kết quả thay vì công thức", "Không tính điểm phần đó."], ["Sắp xếp chỉ một cột làm lệch dữ liệu", "Trừ tiêu chí sắp xếp; hướng dẫn Undo."],
    ["Văn bản: tiêu đề chỉ tô đậm, không gán Heading", "Mục lục thiếu → trừ tiêu chí mục lục."],
    ["Văn bản hành chính: địa danh không nghiêng, Quốc hiệu sai cỡ", "Trừ tiêu chí mẫu chữ."]], widths=[12, 12])
h(d, "Câu hỏi nhanh")
bullets(d, ["Slide 13: C (3–3,5 cm) · B (Nghiêng) · A (Chưa gán Heading).", "Slide 25: A (`=B8/$B$4`) · B (P02) · A."])
save(d, DA / "Dap_an_Chuong_5.docx")
print("Xong chương 5")
