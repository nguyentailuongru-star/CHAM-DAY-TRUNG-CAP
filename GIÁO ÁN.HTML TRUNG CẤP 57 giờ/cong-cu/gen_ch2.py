# -*- coding: utf-8 -*-
"""Chương 2. Khai thác dữ liệu, thông tin và giao tiếp, hợp tác trong môi trường số (LT 2 · TH 4 · BTL 2 = 8 giờ)."""
import shutil
import zipfile

from docx import Document

from cau_hinh import ROOT, XN, gio_txt, tg, moc, TEN_CHUONG
from lib_docx import new_doc, title, h, p as dp, bullets, table, save
from lib_giaoan import giao_an, lt_rows
from lib_html import *
from lib_xlsx import new, sheet

N = 2
C = ROOT / "chuong-2"
ACC = "#0284c7"
FILE_HTML = "Chuong_2_Khai_thac_du_lieu_thong_tin_va_giao_tiep_hop_tac.html"

SVG_321 = """<svg viewBox="0 0 900 260" role="img">
<g font-size="22" text-anchor="middle">
<rect x="30" y="40" width="230" height="150" rx="16" fill="#e0f2fe" stroke="#0284c7" stroke-width="3"/>
<text x="145" y="95" font-size="44">💻</text><text x="145" y="140" font-weight="700">Bản 1 – máy tính</text><text x="145" y="168" font-size="18">bản đang làm việc</text>
<rect x="335" y="40" width="230" height="150" rx="16" fill="#e0f2fe" stroke="#0284c7" stroke-width="3"/>
<text x="450" y="95" font-size="44">💾</text><text x="450" y="140" font-weight="700">Bản 2 – ổ cứng ngoài</text><text x="450" y="168" font-size="18">loại phương tiện thứ 2</text>
<rect x="640" y="40" width="230" height="150" rx="16" fill="#dcfce7" stroke="#16a34a" stroke-width="3"/>
<text x="755" y="95" font-size="44">☁️</text><text x="755" y="140" font-weight="700">Bản 3 – đám mây</text><text x="755" y="168" font-size="18">ở nơi khác</text>
<text x="300" y="235" fill="#0284c7" font-weight="800" font-size="26">3 bản sao · 2 loại phương tiện</text>
<text x="755" y="235" fill="#16a34a" font-weight="800" font-size="26">1 bản ở nơi khác</text></g></svg>"""

S = []
S.append(cover(2, ACC, "Khai thác dữ liệu, thông tin", "và giao tiếp, hợp tác trên môi trường số",
               ["Tìm kiếm, lọc", "Đánh giá CRAAP", "Lưu trữ, sao lưu 3-2-1", "Chọn kênh giao tiếp", "Chia sẻ đúng quyền", "Quy tắc ứng xử", "Danh tính số"]))
S[-1].minutes, S[-1].say = 1, "Chương 2: 8 giờ gồm 2 LT, 4 TH, 2 BTL. Kiểm tra thường xuyên (trắc nghiệm Chương 1–2) cuối buổi TH 2.2."
S.append(Slide("Chương này học gì?",
    goals(["**Tìm, lọc** thông tin có chiến lược; **đánh giá** nguồn bằng mô hình **CRAAP**; nhận diện tin giả.",
           "**Tổ chức, lưu trữ, sao lưu** dữ liệu trên máy và trên đám mây.",
           "**Chọn kênh giao tiếp** phù hợp; **chia sẻ đúng người, đúng quyền**; hợp tác, họp trực tuyến.",
           "Thực hiện **quy tắc ứng xử trên mạng**; **quản lý danh tính số**, phòng chống mạo danh."])
    + stats([("2", "giờ", "lý thuyết"), ("4", "giờ", "TH 2.1, TH 2.2"), ("2", "giờ", "BTL 2: kho tài liệu nhóm")]),
    s="0", minutes=2, say="Chương này tương ứng hai miền năng lực số đầu tiên: Khai thác dữ liệu và thông tin; Giao tiếp và hợp tác.",
    ask="Mỗi ngày đồng chí đọc tin tức từ đâu nhiều nhất?"))

# ---------------- LT 1: 2.1
S.append(Slide("Duyệt dữ liệu, thông tin và nội dung số",
    tiles([("🔓", "Khả năng truy cập", "Hạ tầng, quyền truy cập được cấp, thiết kế hệ thống dễ dùng."),
           ("🧭", "Phương thức duyệt", "Theo thư mục, danh mục; theo liên kết; theo đề xuất của thuật toán."),
           ("🎚️", "Tiêu chí duyệt", "Định dạng, ngôn ngữ, thời gian cập nhật, độ tin cậy, mức liên quan."),
           ("🧰", "Kỹ năng cần có", "Quản lý tab, đọc cấu trúc trang, **nhận ra trang giả mạo, liên kết độc hại**.")]),
    sec="2.1.1", minutes=3, say="Nhấn mạnh 'đề xuất của thuật toán': mạng xã hội cho ta xem cái ta thích, không phải cái đúng.",
    ask="Lần cuối đồng chí đọc một tin chỉ vì nó hiện lên đầu trang là khi nào?"))
S.append(Slide("Ba nhóm công cụ tìm kiếm",
    tiles([("🌐", "Tìm kiếm tổng hợp", "Google, Bing: lập chỉ mục, xếp hạng theo mức liên quan."),
           ("🎓", "Tìm kiếm chuyên ngành", "Google Scholar, Scopus: bài báo, sách, luận văn có độ tin cậy cao."),
           ("🤖", "Tìm kiếm thế hệ mới (AI)", "ChatGPT, Copilot: hỏi bằng câu tự nhiên, trả lời đã tổng hợp – **phải kiểm chứng**.")])
    + tip("Tìm **văn bản pháp luật** → dùng Cơ sở dữ liệu quốc gia về văn bản pháp luật, không dừng ở trang tổng hợp."),
    sec="2.1.1", minutes=3, say="Chương 4 sẽ học kỹ về AI. Ở đây chỉ cần biết: AI trả lời trôi chảy nhưng có thể sai.",
    ask="Muốn tìm một nghiên cứu khoa học về thoát nạn, dùng nhóm công cụ nào?"))
S.append(Slide("Kỹ thuật tìm kiếm",
    tbl(["Kỹ thuật", "Tác dụng", "Ví dụ"], [
        ["`AND`", "Có đồng thời các từ", "`bình chữa cháy AND CO2`"],
        ["`OR`", "Có một trong các từ", "`thoát nạn OR sơ tán`"],
        ["`NOT` hoặc `-từ`", "Loại bỏ từ", "`chữa cháy -game`"],
        ['`"cụm từ"`', "Tìm đúng cụm từ", '`"thoát nạn khi cháy"`'],
        ["`site:`", "Chỉ tìm trong một trang, tên miền", "`phòng cháy site:gov.vn`"],
        ["`filetype:`", "Chỉ tìm một loại tệp", "`hướng dẫn thoát nạn filetype:pdf`"]])
    + tip("Dùng **từ khóa ngữ nghĩa**: đúng thuật ngữ chuyên ngành (“đường thoát nạn”, “lối ra thoát nạn”) thay vì từ chung chung (“cửa chạy”)."),
    sec="2.1.1", minutes=6, say="Làm mẫu trực tiếp 2 câu lệnh trên máy chiếu nếu có Internet; so sánh số kết quả trước và sau khi thêm site:.",
    ask="Muốn tìm tài liệu PDF về an toàn sạc xe điện trên trang của cơ quan nhà nước, gõ thế nào?"))
S.append(Slide("Lọc dữ liệu, thông tin",
    side(card("Tiêu chí lọc", ul(["**Thời gian**: ví dụ 5 năm gần đây.", "**Định dạng**: DOCX, PDF, XLSX, hình ảnh, video.",
                                  "**Khu vực, ngôn ngữ, giấy phép**: ví dụ Creative Commons.", "**Độ tin cậy**: cơ quan nhà nước, viện, trường, tạp chí."])),
         card("Công cụ hỗ trợ lọc", ul(["**Bộ lọc tích hợp** trên công cụ tìm kiếm (Công cụ → Thời gian).", "**Công cụ xử lý dữ liệu**: Filter của Excel (Chương 5).",
                                        "**Lọc tự động**: bộ lọc thư rác, tường lửa."]))),
    sec="2.1.1", minutes=3, say="Mở bộ lọc thời gian của Google cho học viên thấy.", ask="Vì sao tài liệu PCCC cũ hơn 5 năm cần kiểm tra kỹ?"))
S.append(Slide("Đánh giá nguồn tin: mô hình CRAAP",
    ladder([("C", "**Tính cập nhật** (Currency) – công bố, cập nhật khi nào? Pháp luật, công nghệ thay đổi nhanh."),
            ("R", "**Tính phù hợp** (Relevance) – có đúng chủ đề, đúng đối tượng, đủ chi tiết?"),
            ("A", "**Thẩm quyền** (Authority) – ai đăng? Cơ quan, chuyên gia có uy tín?"),
            ("A", "**Tính chính xác** (Accuracy) – có dẫn chứng, số liệu, nguồn độc lập xác nhận?"),
            ("P", "**Mục đích** (Purpose) – cung cấp kiến thức hay quảng cáo, định hướng dư luận?")])
    + ok("Thang dùng ở TH 2.1: mỗi tiêu chí **0–2 điểm**. Tổng **≥ 7: Dùng** · **5–6: Dùng khi có nguồn khác xác nhận** · **< 5: Loại**."),
    sec="2.1.2", minutes=5, say="Cho học viên chép 5 chữ C-R-A-A-P và câu hỏi tương ứng vào vở. Thang điểm là quy ước của môn học để luyện tập.",
    ask="Tiêu chí nào hay bị bỏ qua nhất khi đọc tin trên mạng xã hội?"))
S.append(Slide("Áp dụng: chấm một nguồn (giả định)",
    side(card("Nguồn mẫu (giả định)", p("Bài đăng trên một trang mạng xã hội không rõ chủ, không ghi ngày: <i>“Chảo dầu bốc cháy? Dội ngay một ca nước là tắt! Chia sẻ để cứu người!”</i>"))
         + warn("Thông tin **sai nguy hiểm**: dội nước vào dầu đang cháy làm dầu bắn ra, cháy lan."),
         tbl(["Tiêu chí", "Điểm"], [["Cập nhật", "0 – không có ngày"], ["Phù hợp", "1 – đúng chủ đề"], ["Thẩm quyền", "0 – không rõ chủ"],
                                   ["Chính xác", "0 – trái khuyến cáo chính thức"], ["Mục đích", "0 – kêu gọi chia sẻ, câu tương tác"], ["**Tổng**", "**1/10 → LOẠI**"]])),
    sec="2.1.2", minutes=4, say="Hỏi lớp trước khi hiện bảng điểm. Nhấn mạnh: sai về an toàn cháy nổ là loại ngay.",
    ask="Nếu bài này được 10 nghìn lượt chia sẻ thì điểm 'Chính xác' có tăng không?"))
S.append(Slide("Nhận diện tin giả, nội dung độc hại",
    tiles([("🔗", "Dấu hiệu kỹ thuật", "Tên miền lạ, gần giống trang chính thức; ảnh, video chỉnh sửa, **deepfake**; tệp không rõ nguồn."),
           ("📣", "Dấu hiệu nội dung", "Tiêu đề gây sốc, kích động, đánh vào sợ hãi; không dẫn nguồn."),
           ("✅", "Cách kiểm chứng", "Đối chiếu nhiều nguồn chính thống; trang kiểm chứng tin; **tìm kiếm ngược hình ảnh**.")])
    + warn("Mỗi người có **trách nhiệm kiểm chứng** trước khi chia sẻ. Phát tán tin sai có thể **vi phạm pháp luật** về an ninh mạng."),
    sec="2.1.2", minutes=4, say="Làm mẫu tìm kiếm ngược hình ảnh (Google Lens) nếu có mạng.", ask="Gặp ảnh 'vụ cháy lớn' chưa rõ nơi chụp, kiểm tra bằng cách nào?"))
S.append(Slide("Tổ chức và lưu trữ dữ liệu khoa học",
    side(card("Đặt tên tệp thống nhất", p("`YYYY-MM-DD_NoiDung_NguoiLam_vSo`") + p("Ví dụ: `2026-03-05_KeHoach_TuyenTruyen_To2_v02.docx`")
              + p("Văn bản pháp luật (theo giáo trình): `[Loại]_[Cơ quan]_[Số]_[Ngày]_[Mô tả]` → `TT_BCA_86_01092021_Dambao_ATTTso_trongCAND`")),
         card("Ba loại dữ liệu", ul(["**Có cấu trúc**: bảng tính, cơ sở dữ liệu.", "**Bán cấu trúc**: XML, JSON.", "**Phi cấu trúc**: văn bản, ảnh, âm thanh, video."])
              + tip("Thư mục theo việc: `01_KeHoach`, `02_BaoCao`, `03_DuLieu`, `04_HinhAnh`, `99_LuuTru`."))),
    sec="2.1.3", minutes=4, say="Tên tệp không dấu, không khoảng trắng, ngày viết năm-tháng-ngày để tự sắp xếp đúng. TH 2.1 có thư mục lộn xộn để sắp xếp lại.",
    ask="Tên tệp 'baocao_final_final_moi.docx' có vấn đề gì?"))
S.append(Slide("Quản lý thông tin trên điện toán đám mây",
    tbl(["Mô hình", "Phù hợp khi"], [["**Đám mây công cộng**", "Lưu trữ, chia sẻ thông tin thông thường"], ["**Đám mây dùng riêng**", "Tổ chức cần bảo mật cao"],
                                    ["**Đám mây lai**", "Kết hợp linh hoạt và bảo mật"]])
    + ul(["**Quản lý quyền truy cập**: mật khẩu mạnh, xác thực đa yếu tố, rà soát quyền định kỳ.", "**Đồng bộ** giữa máy tính, điện thoại: làm việc mọi lúc, giảm mất dữ liệu."])
    + warn("Tài liệu công tác, tài liệu mật **không** đưa lên dịch vụ đám mây công cộng."),
    sec="2.1.3", minutes=3, say="Liên hệ quy định bảo vệ bí mật nhà nước; học viên chỉ dùng đám mây cho tài liệu học tập công khai.",
    ask="Google Drive cá nhân thuộc mô hình nào?"))
S.append(Slide("Sao lưu và phục hồi: quy tắc 3-2-1",
    ill(SVG_321, "Quy tắc 3-2-1: 3 bản sao, 2 loại phương tiện, 1 bản ở nơi khác")
    + tbl(["Hình thức", "Sao lưu những gì"], [["**Toàn bộ** (Full)", "Tất cả dữ liệu"], ["**Gia tăng** (Incremental)", "Phần thay đổi từ lần sao lưu **gần nhất**"],
                                            ["**Khác biệt** (Differential)", "Phần thay đổi từ lần sao lưu **toàn bộ** gần nhất"]])
    + tip("Có kế hoạch **phục hồi**: thỉnh thoảng thử khôi phục một tệp từ bản sao lưu."),
    sec="2.1.3", minutes=5, say="Hỏi lớp: ai đang có đủ 3 bản sao của tài liệu học tập?", ask="Chỉ lưu trên Google Drive có đủ quy tắc 3-2-1 không?"))
S.append(Slide("Kiểm tra nhanh giữa giờ",
    quiz([("Câu lệnh nào tìm đúng cụm từ “thoát nạn khi cháy”?", ["thoát nạn khi cháy", '"thoát nạn khi cháy"', "thoát nạn OR cháy"], 1, "Dấu ngoặc kép tìm đúng cụm từ."),
          ("Chữ P trong CRAAP là gì?", ["Phù hợp", "Mục đích", "Phổ biến"], 1, "Purpose – mục đích của thông tin."),
          ("Tên tệp nào đúng quy tắc?", ["`Bao cao moi.docx`", "`2026-03-05_BaoCao_To2_v01.docx`", "`báo_cáo.docx`"], 1, "Có ngày, không dấu, không khoảng trắng, có phiên bản."),
          ("Sao lưu chỉ phần thay đổi từ lần sao lưu gần nhất là?", ["Toàn bộ", "Gia tăng", "Khác biệt"], 1, "Incremental – gia tăng.")]),
    s="0", minutes=2, say="Kết thúc giờ LT 1.", ask=""))

# ---------------- LT 2: 2.2
S.append(Slide("Các kênh giao tiếp số",
    tiles([("📧", "Thư điện tử", "Chính thức, đính kèm, lưu vết: Gmail, Outlook."), ("💬", "Nhắn tin", "Nhanh, theo thời gian thực: Zalo, Messenger, Telegram."),
           ("🎥", "Hội nghị trực tuyến", "Họp, học từ xa: Teams, Zoom, Google Meet."), ("📱", "Mạng xã hội", "Kết nối, tuyên truyền: Facebook, TikTok, YouTube."),
           ("🗣️", "Diễn đàn, cộng đồng", "Hỏi đáp, chia sẻ chuyên môn."), ("🧑‍🤝‍🧑", "Nền tảng cộng tác", "Cùng làm tài liệu: Google Workspace, Microsoft 365.")]),
    sec="2.2.1", minutes=3, say="Tên phần mềm chỉ là ví dụ; nguyên tắc chọn kênh mới là trọng tâm.", ask="Đồng chí dùng kênh nào để báo cáo với giáo viên chủ nhiệm?"))
S.append(Slide("Chọn kênh phù hợp với tình huống",
    tbl(["Tình huống", "Kênh phù hợp", "Vì sao"], [
        ["Gửi báo cáo thu hoạch cho giáo viên", "**Email** (hoặc hệ thống học tập)", "Chính thức, lưu vết, đính kèm"],
        ["Hẹn giờ họp nhóm chiều nay", "**Nhắn tin** nhóm", "Cần phản hồi nhanh"],
        ["Nhóm 5 người thảo luận đề cương", "**Họp trực tuyến** + tài liệu cộng tác", "Trao đổi nhiều chiều"],
        ["Gửi tài liệu có thông tin cá nhân", "Kênh **có bảo mật**, phân quyền", "Tránh lộ lọt dữ liệu"]])
    + tip("Căn cứ chọn kênh: **mục đích · đối tượng · tính bảo mật · mức khẩn cấp · nhu cầu lưu trữ · quy tắc ứng xử**."),
    sec="2.2.1", minutes=4, say="Cho học viên đề xuất trước khi hiện cột 2, 3.", ask="Báo cáo sự cố cháy nhỏ ở ký túc xá ngay lúc này: dùng kênh nào?"))
S.append(Slide("Chia sẻ thông tin và nội dung",
    side(card("Hình thức chia sẻ", ul(["Email (tệp đính kèm hoặc liên kết)", "Lưu trữ đám mây (liên kết, phân quyền)", "Nhắn tin, mạng xã hội",
                                       "Nền tảng cộng tác", "Cổng thông tin, hệ thống quản lý tài liệu"])),
         card("Tôn trọng sở hữu trí tuệ", ul(["Ghi rõ **nguồn, tác giả**; không tự ý sao chép, sửa, phát hành.", "Dùng **đúng giấy phép** (Creative Commons…).",
                                              "Không chia sẻ tài liệu có bản quyền, **bí mật nhà nước**, dữ liệu cá nhân.", "Người chia sẻ **chịu trách nhiệm** nội dung mình đăng."]))),
    sec="2.2.2", minutes=3, say="Chương 3 học kỹ về bản quyền và giấy phép.", ask="Chuyển tiếp một bài viết sai sự thật thì người chuyển tiếp có trách nhiệm không?"))
S.append(Slide("Kiểm soát phạm vi chia sẻ",
    tbl(["Quyền", "Được làm gì", "Ví dụ cấp cho"], [["**Xem** (View)", "Chỉ đọc", "Nhóm bạn tham khảo"], ["**Nhận xét** (Comment)", "Đọc, góp ý", "Giáo viên"],
                                                ["**Chỉnh sửa** (Edit)", "Sửa nội dung", "Thành viên nhóm"], ["**Chia sẻ tiếp** (Share)", "Cấp quyền cho người khác", "Chỉ nhóm trưởng"]])
    + ul(["Phạm vi: **riêng người cụ thể** → nhóm → ai có liên kết → công khai. Chọn **mức tối thiểu đủ dùng**.", "Đặt **thời hạn** truy cập; thu hồi quyền khi không còn cần."])
    + warn("Bật “Bất kỳ ai có đường liên kết” cho tài liệu có thông tin cá nhân là **lộ dữ liệu**."),
    sec="2.2.2", minutes=4, say="Mở hộp thoại Chia sẻ của Google Drive làm mẫu nếu có mạng.", ask="Giáo viên chỉ cần góp ý bài nhóm: cấp quyền gì?"))
S.append(Slide("Dùng công nghệ số thực hiện trách nhiệm công dân",
    tiles([("🏛️", "Dịch vụ công trực tuyến", "VNeID, nộp hồ sơ, thanh toán, theo dõi kết quả (Chương 1)."),
           ("📝", "Góp ý, phản ánh", "Góp ý dự thảo văn bản, phản ánh bất cập, kiến nghị."),
           ("📚", "Tuyên truyền pháp luật", "Dùng nguồn chính thống, kiểm tra hiệu lực, không cắt ghép, diễn giải sai."),
           ("🚩", "Báo cáo vi phạm", "Báo tài khoản, nội dung vi phạm cho cơ quan có thẩm quyền hoặc nền tảng.")])
    + note("Liên hệ PCCC", "Hưởng ứng chiến dịch truyền thông phòng cháy, chữa cháy trên mạng bằng nội dung **chính xác, có nguồn**."),
    sec="2.2.3", minutes=4, say="Nhấn mạnh nghĩa vụ: thông tin trung thực khi giao dịch điện tử, bảo vệ tài khoản định danh, chữ ký số.",
    ask="Nguồn nào là nguồn chính thống để chia sẻ một quy định mới về PCCC?"))
S.append(Slide("Hợp tác qua công nghệ số",
    side(card("Công cụ làm việc nhóm", ul(["Trao đổi: nhắn tin, gọi, họp.", "Cộng tác tài liệu: cùng soạn, nhận xét, **lịch sử phiên bản**.",
                                           "Kho lưu trữ chung: phân quyền, đồng bộ."])
              + tip("Thống nhất trước: **quy ước tên tệp, phiên bản, phân quyền**; dùng tài khoản chính thức, bật xác thực đa yếu tố.")),
         tbl(["Việc", "Người làm", "Hạn", "Sản phẩm"], [["Tìm 8 nguồn", "An", "T3", "Bảng CRAAP"], ["Viết phần 1", "Bình", "T4", "Bản nháp"],
                                                      ["Rà soát", "Chi", "T5", "Nhận xét"], ["Tổng hợp, nộp", "Dũng (NT)", "T6", "Tệp PDF"]])),
    sec="2.2.4", minutes=4, say="Bảng phân công (tên giả định) là khung dùng cho BTL 2: việc – người – hạn – sản phẩm – phối hợp.",
    ask="Thiếu cột nào trong bảng thì nhóm hay bị 'trễ hạn mà không ai biết'?"))
S.append(Slide("Tổ chức và tham gia họp trực tuyến",
    flow([("📋", "Chuẩn bị", "mục tiêu, chương trình, gửi giấy mời, thử micro, camera"), ("🎙️", "Điều hành", "đúng chương trình, kiểm soát thời gian, chia sẻ màn hình"),
          ("✋", "Tham gia", "đúng giờ, tên rõ ràng, tắt micro khi không nói, giơ tay"), ("🗂️", "Sau họp", "lưu biên bản, cập nhật việc được giao")])
    + warn("Không ghi âm, ghi hình, chia sẻ nội dung cuộc họp **khi chưa được phép**."),
    sec="2.2.4", minutes=3, say="TH 2.2 sẽ họp thử 10 phút; thư ký ghi biên bản theo mẫu.", ask="Đồng chí đã gặp lỗi gì khi họp trực tuyến?"))
S.append(Slide("Bộ Quy tắc ứng xử văn hóa trên môi trường số",
    p("**Quyết định 423/QĐ-BVHTTDL** ngày 05/3/2026 của Bộ Văn hóa, Thể thao và Du lịch.")
    + grid2(card("Nguyên tắc chung", ul(["Tuân thủ Hiến pháp, pháp luật.", "Tôn trọng quyền, lợi ích hợp pháp của người khác.", "Văn minh, lịch sự, có trách nhiệm.",
                                          "Chịu trách nhiệm nội dung mình đăng, chia sẻ, bình luận."])),
            card("Đối với cá nhân", ul(["Thông tin cá nhân trung thực.", "**Kiểm chứng trước khi chia sẻ**.", "Không đăng tin giả, xúc phạm, kích động.",
                                         "Chủ động báo cáo nội dung vi phạm."]))),
    sec="2.2.5", minutes=4, say="Bộ quy tắc còn có phần cho cơ quan nhà nước và doanh nghiệp nền tảng – học viên đọc trong giáo trình.",
    ask="Bình luận chê bai một vụ cháy trên trang của người bị nạn có vi phạm quy tắc nào?"))
S.append(Slide("Quy định pháp luật và của Ngành",
    tbl(["Văn bản", "Nội dung liên quan"], [
        ["Luật An ninh mạng 2025", "Phòng ngừa, xử lý hành vi xâm phạm an ninh quốc gia, trật tự xã hội trên không gian mạng"],
        ["Luật Bảo vệ dữ liệu cá nhân 2025; NĐ 356/2025/NĐ-CP", "Quyền, nghĩa vụ khi thu thập, xử lý dữ liệu cá nhân"],
        ["NĐ 147/2024/NĐ-CP; NĐ 174/2026/NĐ-CP", "Quản lý Internet, mạng xã hội; xử phạt vi phạm hành chính"],
        ["TT 12/2023/TT-BCA (Điều 11)", "Văn hóa ứng xử trong CAND, kể cả trên mạng"],
        ["TT 86/2021/TT-BCA (Điều 4); TT 45/2023/TT-BCA", "Hành vi bị nghiêm cấm về an toàn thông tin số; cung cấp thông tin của lực lượng CAND trên mạng"]])
    + p(f"Số hiệu theo giáo trình; GV cập nhật tình trạng hiệu lực {XN}."),
    sec="2.2.5", minutes=3, say="Học viên CAND chịu thêm quy định của Ngành: không đăng tải hình ảnh, thông tin công tác khi chưa được phép.",
    ask="Đăng ảnh mặc trang phục Công an kèm bình luận thiếu chuẩn mực vi phạm văn bản nào?"))
S.append(Slide("Danh tính số và dấu chân số",
    side(card("Danh tính số", p("Tập hợp thông tin giúp **nhận diện** một người trên môi trường số:") +
              ul(["Họ tên, ngày sinh, số định danh cá nhân", "Tài khoản VNeID, email, số điện thoại", "Tài khoản mạng xã hội, chữ ký số", "Sinh trắc học: vân tay, khuôn mặt, giọng nói"])),
         card("Dấu chân số", ul(["**Chủ động**: bài đăng, bình luận, ảnh chia sẻ, email, hồ sơ cá nhân.",
                                 "**Bị động**: địa chỉ IP, vị trí, lịch sử tìm kiếm, cookie – hệ thống tự thu thập."])
              + warn("Dấu chân số **lưu rất lâu**; ảnh hưởng tới danh tiếng và an toàn của bản thân, đơn vị."))),
    sec="2.2.6", minutes=4, say="Gợi ý học viên về nhà tự tìm tên mình trên Google để xem dấu chân số.", ask="Ảnh check-in kèm vị trí thời gian thực tiết lộ gì?"))
S.append(Slide("Bảo vệ danh tính số, phòng chống mạo danh",
    grid2(card("Phòng ngừa", ul(["Hạn chế công khai số định danh, địa chỉ, số tài khoản.", "Mật khẩu mạnh, **xác thực đa yếu tố**.", "Kiểm soát quyền riêng tư, ứng dụng bên thứ ba.",
                                  "Không đưa **OTP**; kiểm tra tên miền, người gửi; chỉ tải ứng dụng từ kho chính thức."])),
          card("Khi tài khoản bị chiếm", ol(["Đổi mật khẩu, **đăng xuất mọi thiết bị**.", "Bật lại xác thực đa yếu tố.", "Liên hệ nhà cung cấp để khóa, khôi phục.",
                                              "Báo người thân, bạn bè đề phòng tin nhắn lừa đảo.", "Lưu chứng cứ, **trình báo Công an** nếu bị chiếm đoạt tài sản."]))),
    sec="2.2.6", minutes=4, say="Các thủ đoạn: giả cơ quan nhà nước, ngân hàng; giả người thân vay tiền; trang giả mạo; email phishing.",
    ask="Bạn thân nhắn Zalo mượn 5 triệu, giọng văn lạ: kiểm tra thế nào?"))
S.append(Slide("Câu hỏi nhanh",
    quiz([("Giáo viên chỉ cần góp ý tài liệu nhóm. Cấp quyền?", ["Xem", "Nhận xét", "Chỉnh sửa"], 1, "Quyền tối thiểu đủ để góp ý."),
          ("Kênh phù hợp gửi báo cáo chính thức cần lưu vết?", ["Nhắn tin", "Email", "Mạng xã hội"], 1, "Email chính thức, lưu trữ, tra cứu được."),
          ("Lịch sử tìm kiếm, địa chỉ IP thuộc loại dấu chân số nào?", ["Chủ động", "Bị động"], 1, "Do hệ thống tự thu thập."),
          ("Bộ Quy tắc ứng xử văn hóa trên môi trường số ban hành bằng?", ["QĐ 423/QĐ-BVHTTDL", "TT 12/2023/TT-BCA", "NĐ 147/2024/NĐ-CP"], 0, "Ngày 05/3/2026.")]),
    s="0", minutes=3, say="Cho học viên trả lời trước khi bấm.", ask=""))
S.append(Slide("Ghi nhớ",
    summ([("Tìm – lọc – đánh giá", "Toán tử AND/OR/NOT, \"…\", site:, filetype: · Lọc thời gian, định dạng · CRAAP."),
          ("Lưu trữ", "Tên tệp YYYY-MM-DD_NoiDung_Nguoi_vSo · Thư mục theo việc · Sao lưu 3-2-1."),
          ("Giao tiếp – hợp tác", "Chọn kênh theo mục đích, bảo mật, khẩn cấp · Quyền tối thiểu · Phân công rõ."),
          ("Ứng xử – danh tính", "QĐ 423/QĐ-BVHTTDL · Kiểm chứng trước khi chia sẻ · Giữ OTP, bật xác thực đa yếu tố.")])
    + note("Thực hành tiếp theo", "**TH 2.1** Tìm, đánh giá, sắp xếp dữ liệu · **TH 2.2** Giao tiếp, cộng tác (+ kiểm tra thường xuyên) · **BTL 2** Kho tài liệu nhóm."),
    s="0", badge="Tóm tắt", minutes=2, say="Nhắc học viên chuẩn bị tài khoản Google (hoặc Microsoft) cho TH 2.2 và BTL 2.", ask=""))

N_LT1 = 13
assert sum(s.minutes for s in S[:N_LT1]) == 45, sum(s.minutes for s in S[:N_LT1])
assert sum(s.minutes for s in S[N_LT1:]) == 45, sum(s.minutes for s in S[N_LT1:])
deck(C / "bai-giang" / FILE_HTML, "Chương 2: Khai thác dữ liệu, thông tin và giao tiếp, hợp tác trong môi trường số", S)

# ======================================================== TỆP MẪU
TM = C / "tep-mau"
wb = new()
ws = sheet(wb, "CRAAP", "BẢNG ĐÁNH GIÁ NGUỒN THEO CRAAP – mỗi tiêu chí 0, 1 hoặc 2 điểm; cột Tổng tự tính",
           ["STT", "Tên nguồn / tiêu đề", "Tác giả / cơ quan", "Ngày đăng", "Loại nguồn", "Đường dẫn", "Câu lệnh tìm kiếm đã dùng",
            "C – Cập nhật", "R – Phù hợp", "A – Thẩm quyền", "A – Chính xác", "P – Mục đích", "Tổng", "Kết luận", "Lý do (cụ thể)"],
           [[i, "", "", "", "", "", "", None, None, None, None, None, None, "", ""] for i in range(1, 9)],
           widths=[5, 34, 20, 12, 16, 30, 30, 9, 9, 9, 9, 9, 8, 22, 36],
           lists={"E": ["Văn bản pháp luật", "Cơ quan chuyên môn", "Báo chí", "Mạng xã hội", "Diễn đàn", "Học thuật", "Khác"],
                  "H": ["0", "1", "2"], "I": ["0", "1", "2"], "J": ["0", "1", "2"], "K": ["0", "1", "2"], "L": ["0", "1", "2"],
                  "N": ["Dùng", "Dùng khi có nguồn khác xác nhận", "Loại"]}, first=True)
for r in range(3, 11):
    ws.cell(r, 13, f'=IF(COUNT(H{r}:L{r})=5,SUM(H{r}:L{r}),"")')
wb.save(TM / "TH2.1_Bang_danh_gia_nguon_CRAAP.xlsx")

NGUON = [
    ("N1", "Hướng dẫn kỹ năng thoát nạn khi xảy ra cháy tại nhà ở (giả định)", "Cổng thông tin của một cơ quan Cảnh sát PCCC và CNCH tỉnh (giả định)", "15/02/2026",
     "Hướng dẫn 6 bước thoát nạn, dẫn văn bản hướng dẫn chính thức, có số điện thoại 114."),
    ("N2", "MẸO HAY: cháy nhà cứ chạy lên sân thượng chờ trực thăng!!!", "Trang mạng xã hội không rõ chủ", "không ghi",
     "Kêu gọi chia sẻ; khuyên đi thang máy cho nhanh; không dẫn nguồn."),
    ("N3", "Nghiên cứu thời gian thoát nạn trong nhà ống đô thị (giả định)", "Tạp chí khoa học chuyên ngành (giả định)", "2019",
     "Có phương pháp, số liệu, tài liệu tham khảo; một số căn cứ đã có văn bản mới thay thế."),
    ("N4", "Bình chữa cháy mini giá sốc – dập được MỌI đám cháy", "Trang bán hàng trực tuyến", "03/2026",
     "Mục đích bán hàng; khẳng định tuyệt đối; không có kiểm định."),
    ("N5", "Cháy nhà dân ở phường X, không có thiệt hại về người (giả định)", "Báo điện tử được cấp phép", "10/01/2026",
     "Tin sự kiện, có nguồn từ cơ quan chức năng; không phải hướng dẫn kỹ thuật."),
    ("N6", "Video: ‘Cán bộ PCCC’ hướng dẫn tự lắp bình gas mini trong phòng ngủ", "Kênh video cá nhân, dấu hiệu cắt ghép", "không rõ",
     "Người trong video không xác minh được danh tính; nội dung trái khuyến cáo an toàn."),
    ("N7", "Câu hỏi thường gặp về an toàn khi sạc xe điện (giả định)", "Trang của một cơ quan quản lý nhà nước (giả định)", "11/2025",
     "Khuyến cáo rõ ràng, có liên hệ; chưa cập nhật mẫu xe mới."),
    ("N8", "Hỏi đáp: có nên để xe máy điện sạc qua đêm trong nhà? (giả định)", "Diễn đàn ẩn danh", "08/2025",
     "Nhiều ý kiến trái chiều; một trả lời dẫn đường liên kết tới khuyến cáo chính thức."),
]
d = new_doc(header_text="TH 2.1 – BỘ NGUỒN LƯU SẴN (GIẢ ĐỊNH) – CHỈ DÙNG KHI MẤT MẠNG")
title(d, "BỘ NGUỒN LƯU SẴN – GIẢ ĐỊNH", "Tất cả nguồn dưới đây là giả định để luyện tập đánh giá theo CRAAP, không phải nguồn thật.")
for ma, ten, tg_, ngay, mo in NGUON:
    h(d, f"{ma}. {ten}", 2)
    dp(d, f"**Đăng bởi:** {tg_} · **Ngày:** {ngay}")
    dp(d, f"**Mô tả nội dung:** {mo}")
save(d, TM / "TH2.1_Bo_nguon_luu_san_GIA_DINH.docx")

# Thư mục lộn xộn để sắp xếp lại (nén zip để tải về)
LX = [("bao cao moi.docx", "Báo cáo kết quả tuyên truyền PCCC tại khu dân cư số 3 – Tổ 2 – ngày 12/3/2026 – bản 1 (giả định)."),
      ("Báo cáo cuối (1).docx", "Báo cáo kết quả tuyên truyền PCCC tại khu dân cư số 3 – Tổ 2 – ngày 14/3/2026 – bản 2, đã sửa theo góp ý (giả định)."),
      ("kehoach.docx", "Kế hoạch tuyên truyền PCCC tháng 3/2026 của Tổ 2 – lập ngày 01/3/2026 – bản 1 (giả định)."),
      ("ke hoach SUA.docx", "Kế hoạch tuyên truyền PCCC tháng 3/2026 của Tổ 2 – sửa ngày 05/3/2026 – bản 2 (giả định)."),
      ("so lieu.xlsx", None), ("New Microsoft Excel Worksheet.xlsx", None),
      ("ghi chu hop.txt", "Biên bản họp Tổ 2 ngày 02/3/2026: phân công tuyên truyền khu dân cư số 3 (giả định)."),
      ("Copy of ghi chu hop.txt", "Biên bản họp Tổ 2 ngày 02/3/2026 – bản sao trùng, không cần giữ (giả định)."),
      ("danh sach.txt", "Danh sách hộ đã tuyên truyền khu dân cư số 3 – cập nhật 12/3/2026 – chỉ ghi số hộ, không ghi họ tên (giả định)."),
      ("anh.txt", "[Mô tả ảnh] Ảnh buổi tuyên truyền ngày 12/3/2026 tại nhà văn hóa khu dân cư số 3 (giả định).")]
LXD = TM / "_tmp_lon_xon"
if LXD.exists():
    shutil.rmtree(LXD)
LXD.mkdir()
for ten, nd in LX:
    f = LXD / ten
    if ten.endswith(".docx"):
        dd = Document(); dd.add_paragraph(nd); dd.save(str(f))
    elif ten.endswith(".xlsx"):
        w = new(); ws = w.active; ws.title = "SoLieu"
        ws.append(["Khu dân cư", "Số hộ được tuyên truyền", "Ngày cập nhật"])
        for r in ([["KDC số 3", 128, "12/03/2026"], ["KDC số 4", 96, "12/03/2026"]] if ten == "so lieu.xlsx" else [["KDC số 3", 131, "14/03/2026"], ["KDC số 4", 102, "14/03/2026"]]):
            ws.append(r)
        ws.cell(5, 1, "Số liệu giả định")
        w.save(str(f))
    else:
        f.write_text(nd, encoding="utf-8")
with zipfile.ZipFile(TM / "TH2.1_Thu_muc_lon_xon.zip", "w", zipfile.ZIP_DEFLATED) as z:
    for f in sorted(LXD.iterdir()):
        z.write(f, "Thu_muc_lon_xon/" + f.name)
shutil.rmtree(LXD)

wb = new()
sheet(wb, "DanhTinhSo", "PHIẾU RÀ SOÁT DANH TÍNH SỐ CÁ NHÂN – chỉ ghi Có/Không và việc đã làm, KHÔNG ghi mật khẩu hay thông tin cá nhân",
      ["STT", "Nội dung kiểm tra", "Kết quả (Có/Không)", "Việc đã làm để khắc phục"],
      [[1, "Ngày sinh, số điện thoại trên mạng xã hội chỉ hiển thị cho bạn bè hoặc chỉ mình tôi", "", ""],
       [2, "Không công khai số định danh, ảnh giấy tờ tùy thân, số tài khoản ngân hàng", "", ""],
       [3, "Tắt chia sẻ vị trí thời gian thực trên các ứng dụng không cần thiết", "", ""],
       [4, "Đã xem danh sách thiết bị đang đăng nhập tài khoản Google/Microsoft và đăng xuất thiết bị lạ", "", ""],
       [5, "Đã bật xác thực hai bước cho email chính", "", ""],
       [6, "Đã thu hồi quyền của ứng dụng bên thứ ba không dùng nữa", "", ""],
       [7, "Tìm tên mình trên công cụ tìm kiếm: không thấy thông tin nhạy cảm", "", ""],
       [8, "Ảnh đại diện, tên hiển thị phù hợp chuẩn mực ứng xử của học viên CAND", "", ""]],
      widths=[5, 70, 16, 50], lists={"C": ["Có", "Không"]}, first=True)
wb.save(TM / "TH2.2_Phieu_ra_soat_danh_tinh_so.xlsx")

d = new_doc(header_text="MẪU BIÊN BẢN HỌP TRỰC TUYẾN")
title(d, "BIÊN BẢN HỌP NHÓM TRỰC TUYẾN", "Nhóm: …… · Lớp: ……")
table(d, ["Mục", "Nội dung"], [["Thời gian", "… giờ … phút, ngày …/…/……"], ["Nền tảng", "Google Meet / Microsoft Teams / Zoom (ghi rõ)"],
                               ["Chủ trì", ""], ["Thư ký", ""], ["Thành viên tham dự / vắng", ""], ["Mục tiêu cuộc họp", ""]], widths=[5, 12])
h(d, "Diễn biến và ý kiến")
dp(d, "1. ……………………………………………………………………")
dp(d, "2. ……………………………………………………………………")
h(d, "Kết luận và phân công")
table(d, ["Việc", "Người làm", "Hạn", "Sản phẩm"], [["", "", "", ""] for _ in range(4)], widths=[6, 4, 3, 4])
dp(d, "Cuộc họp kết thúc lúc … giờ … phút. Biên bản được lưu tại thư mục 00_QuanLy của nhóm.")
save(d, TM / "TH2.2_Mau_bien_ban_hop.docx")

d = new_doc(header_text="BÀI TẬP LỚN 2 – KHUNG BẢN TỔNG HỢP TÀI LIỆU NHÓM")
title(d, "BẢN TỔNG HỢP TÀI LIỆU THAM KHẢO", "Chủ đề: ………………………… · Nhóm: …… · Lớp: ……")
for hd, gy in [("1. Vì sao chọn chủ đề này?", "2–3 câu."), ("2. Những điều cần biết (tóm tắt từ các nguồn đạt yêu cầu)", "5–7 ý, mỗi ý ghi [Nx] là mã nguồn trong bảng CRAAP."),
               ("3. Thông tin sai thường gặp trên mạng và thông tin đúng", "Ít nhất 2 cặp sai – đúng, có nguồn."),
               ("4. Danh sách nguồn đã dùng", "Tác giả/cơ quan, năm, tên, đường dẫn, ngày truy cập."),
               ("5. Quy tắc ứng xử của nhóm trên môi trường số", "5 điều, viết theo tinh thần Bộ Quy tắc ứng xử văn hóa trên môi trường số."),
               ("6. Phân công và biên bản họp", "Đính kèm bảng phân công và biên bản họp trực tuyến.")]:
    h(d, hd)
    dp(d, f"__{gy}__")
save(d, TM / "BTL2_Khung_ban_tong_hop.docx")

# ======================================================== PHIẾU
TH = C / "thuc-hanh"
phieu(TH / "TH_2_1_Tim_kiem_danh_gia_va_quan_ly_du_lieu.html", "TH 2.1", "Tìm kiếm, đánh giá và quản lý dữ liệu, thông tin", "Chương 2", gio_txt(2), "Cá nhân",
      ["Tìm được 8 nguồn về một chủ đề PCCC bằng ít nhất 3 kỹ thuật tìm kiếm.", "Đánh giá từng nguồn theo CRAAP, loại ít nhất 1 nguồn và nêu lý do cụ thể.",
       "Sắp xếp một thư mục lộn xộn theo quy tắc đặt tên và sao lưu theo quy tắc 3-2-1."],
      tg(2, [("Hướng dẫn", 1), ("Tìm kiếm", 6), ("Đánh giá CRAAP", 6), ("Sắp xếp thư mục", 4), ("Sao lưu, nộp", 2)]),
      ["`tep-mau/TH2.1_Bang_danh_gia_nguon_CRAAP.xlsx` – bảng chấm (cột Tổng tự tính).", "`tep-mau/TH2.1_Thu_muc_lon_xon.zip` – 10 tệp đặt tên lộn xộn (giả định).",
       "`tep-mau/TH2.1_Bo_nguon_luu_san_GIA_DINH.docx` – **chỉ dùng khi mất mạng**."],
      [("Chọn chủ đề", ["(a) Thoát nạn khi cháy nhà ở · (b) An toàn khi sạc xe điện · (c) Phòng cháy do sự cố điện trong gia đình · (d) Sử dụng bình chữa cháy xách tay."]),
       ("Tìm 8 nguồn", ["Dùng ít nhất 3 kỹ thuật: `\"cụm từ\"`, `site:gov.vn`, `filetype:pdf`, `OR`, `-từ`, bộ lọc thời gian. Ghi câu lệnh vào cột G.",
                        "Đủ loại: ≥ 1 cơ quan nhà nước/chuyên môn, ≥ 1 báo chí, ≥ 1 mạng xã hội hoặc diễn đàn.", "[ẢNH: trang kết quả có dùng site: hoặc filetype:]"]),
       ("Đánh giá CRAAP (cột H–L)", ["Mỗi tiêu chí 0–2. Tổng ≥ 7: Dùng · 5–6: Dùng khi có nguồn khác xác nhận · < 5: Loại.", "Nội dung sai về an toàn cháy nổ: **Loại** dù tổng điểm cao.",
                                     "Cột O ghi lý do cụ thể (ví dụ: “không có ngày, trái khuyến cáo của N1”)."]),
       ("Sắp xếp thư mục lộn xộn", ["Giải nén, tạo các thư mục `01_KeHoach`, `02_BaoCao`, `03_DuLieu`, `04_HinhAnh`, `99_LuuTru`.",
                                     "Mở từng tệp đọc nội dung, đổi tên theo mẫu `YYYY-MM-DD_NoiDung_To2_vSo`; bản cũ đưa vào `99_LuuTru`; bản trùng xóa.",
                                     "Tệp `New Microsoft Excel Worksheet.xlsx`: mở xem ngày cập nhật để đặt tên đúng."]),
       ("Sao lưu 3-2-1", ["Nén thư mục đã sắp xếp; lưu 1 bản trên máy, 1 bản USB (hoặc ổ mạng), 1 bản trên Drive/OneDrive."])],
      ["Dùng Google Scholar tìm 1 bài báo khoa học về chủ đề, ghi số lần được trích dẫn.", "Dùng tìm kiếm ngược hình ảnh kiểm tra 1 ảnh minh họa trong nguồn mạng xã hội."],
      ["`MaHV_C2_TH2.1.xlsx` (bảng CRAAP).", "`MaHV_C2_TH2.1_ThuMuc.zip` (thư mục đã sắp xếp)."],
      ["Đủ 8 nguồn, đủ 3 loại, đủ câu lệnh tìm kiếm?", "Không ô H–L trống; cột Tổng tự tính?", "Có ít nhất 1 nguồn bị Loại với lý do cụ thể?",
       "Mọi tệp đã đổi tên đúng mẫu, đúng thư mục, không còn bản trùng?"],
      [("Đủ nguồn, đủ cột, thư mục đủ 5 nhánh", 4), ("Đánh giá CRAAP hợp lý; đặt tên, phân loại tệp đúng", 3), ("Câu lệnh tìm kiếm đa dạng, lý do rõ", 1),
       ("Giải thích được cách chấm 1 nguồn bất kỳ", 2)], accent=ACC)

phieu(TH / "TH_2_2_Giao_tiep_va_hop_tac_tren_moi_truong_so.html", "TH 2.2", "Giao tiếp và hợp tác trên môi trường số", "Chương 2", gio_txt(2), "Nhóm 4–5 học viên (từng phần cá nhân)",
      ["Soạn và gửi thư điện tử đúng chuẩn mực; chia sẻ tệp qua đám mây đúng quyền.", "Cùng soạn tài liệu, nhận xét, xem lịch sử phiên bản; tổ chức họp trực tuyến có biên bản.",
       "Rà soát danh tính số của bản thân."],
      tg(2, [("Thư điện tử", 2), ("Chia sẻ đám mây", 2), ("Soạn chung tài liệu", 3), ("Họp trực tuyến", 2), ("Rà soát danh tính số", 2), ("Kiểm tra thường xuyên (trắc nghiệm)", 3)]),
      ["`tep-mau/TH2.2_Mau_bien_ban_hop.docx`.", "`tep-mau/TH2.2_Phieu_ra_soat_danh_tinh_so.xlsx`.", "Tệp TH 2.1 của bản thân; tài khoản Google hoặc Microsoft."],
      [("Thư điện tử chuẩn mực (cá nhân)", ["Gửi tới địa chỉ giáo viên cung cấp; CC nhóm trưởng.", "Tiêu đề: `[TinHoc][C2] TH2.1 – Họ tên – Lớp`. Có lời chào, nội dung ngắn gọn, ký tên.",
                                           "Đính kèm `MaHV_C2_TH2.1.xlsx`; kiểm tra người nhận, tệp đính kèm trước khi bấm Gửi."]),
       ("Chia sẻ qua đám mây (cá nhân)", ["Tải tệp TH 2.1 lên Drive/OneDrive. Chia sẻ: giáo viên **Người nhận xét**, 1 bạn **Người xem**.",
                                           "Chế độ chung: **Bị hạn chế**. Đặt ngày hết hạn quyền nếu tài khoản hỗ trợ. [ẢNH: hộp thoại Chia sẻ]"]),
       ("Soạn chung tài liệu (nhóm)", ["Nhóm trưởng tạo Google Docs/Word Online “Quy ước làm việc nhóm”, cấp quyền Người chỉnh sửa cho thành viên.",
                                        "Mỗi người viết 1 quy ước, chèn ít nhất 1 **nhận xét** có gắn @tên; thử chế độ **Đề xuất**.", "Mở **Lịch sử phiên bản**, khôi phục 1 phiên bản cũ rồi hoàn lại."]),
       ("Họp trực tuyến 10 phút (nhóm)", ["Nhóm trưởng tạo cuộc họp, gửi đường liên kết; thành viên vào bằng tên thật, tắt micro khi không nói, dùng nút giơ tay.",
                                           "Chia sẻ màn hình tài liệu quy ước; thư ký ghi biên bản theo mẫu."]),
       ("Rà soát danh tính số (cá nhân)", ["Điền 8 dòng của phiếu rà soát. **Không ghi mật khẩu, số định danh hay thông tin cá nhân** vào tệp."]),
       ("Kiểm tra thường xuyên", ["Làm bài trắc nghiệm theo đề giáo viên phát (Chương 1–2)."])],
      ["Tạo biểu mẫu khảo sát trực tuyến (Google Forms/Microsoft Forms) 5 câu để nhóm tự đánh giá buổi họp."],
      ["Thư điện tử đã gửi (giáo viên kiểm tra trong hộp thư).", "Đường liên kết tài liệu nhóm (giáo viên quyền Người nhận xét) và `NhomXX_C2_BienBan.docx`.",
       "`MaHV_C2_TH2.2_DanhTinhSo.xlsx`."],
      ["Tiêu đề thư đúng mẫu, có lời chào, ký tên, đúng tệp đính kèm?", "Không có tệp nào chia sẻ ở chế độ “Bất kỳ ai có đường liên kết”?",
       "Tài liệu nhóm có nhận xét, @tên, lịch sử phiên bản?", "Biên bản có kết luận và phân công?", "Phiếu danh tính số không chứa thông tin cá nhân?"],
      [("Hoàn thành đủ 5 phần", 4), ("Quyền chia sẻ đúng đối tượng; thư đúng chuẩn mực", 3), ("Biên bản, tài liệu nhóm trình bày rõ", 1), ("Giải thích được lựa chọn kênh và quyền", 2)],
      accent=ACC)

phieu(TH / "BTL_2_Kho_tai_lieu_nhom.html", "BTL 2", "Kho tài liệu tham khảo của nhóm về một chủ đề PCCC", "Chương 2", gio_txt(2), "Nhóm 4–5 học viên",
      ["Vận dụng tìm kiếm, CRAAP, quản lý dữ liệu, chia sẻ đúng quyền, hợp tác trực tuyến để xây dựng kho tài liệu nhóm.",
       "Soạn chung bản tổng hợp 1–2 trang có ghi nguồn và bộ quy tắc ứng xử của nhóm.", "Sản phẩm dùng tiếp cho BTL 3 (sản phẩm truyền thông) và BTL 5 (hồ sơ số)."],
      tg(2, [("Thống nhất chủ đề, phân công", 1), ("Tổ chức kho, tìm và đánh giá nguồn", 4), ("Soạn chung bản tổng hợp", 4), ("Họp trực tuyến, quy tắc ứng xử", 2), ("Rà soát, nộp", 1)]),
      ["`tep-mau/BTL2_Khung_ban_tong_hop.docx`.", "Bảng CRAAP (TH 2.1) và quy ước nhóm (TH 2.2) của các thành viên."],
      [("Thống nhất và phân công", ["Chọn 1 chủ đề trong TH 2.1 (mỗi nhóm khác nhau). Lập bảng phân công: việc – người – hạn – sản phẩm."]),
       ("Tổ chức kho trên đám mây", ["Thư mục `TinHoc_NhomXX` gồm `00_QuanLy`, `01_NguonTaiLieu`, `02_BanTongHop`, `99_LuuTru`.",
                                    "Quyền: thành viên **Người chỉnh sửa**; giáo viên **Người nhận xét**; chế độ chung **Bị hạn chế**."]),
       ("Bảng nguồn chung", ["Gộp bảng CRAAP của thành viên, giữ **8 nguồn tốt nhất**, bỏ trùng; ghi rõ nguồn bị loại và lý do."]),
       ("Soạn chung bản tổng hợp", ["Theo khung 6 mục; mỗi ý có mã nguồn [Nx]; ít nhất 2 cặp “thông tin sai – thông tin đúng”.",
                                     "Mỗi thành viên viết phần mình bằng tài khoản của mình (lịch sử phiên bản là minh chứng đóng góp)."]),
       ("Họp trực tuyến và quy tắc ứng xử", ["Họp 10 phút thống nhất 5 quy tắc ứng xử của nhóm; thư ký lưu biên bản vào `00_QuanLy`."]),
       ("Rà soát và nộp", ["Kiểm tra quyền chia sẻ, tên tệp; xuất bản tổng hợp sang PDF."])],
      ["Tạo một trang tóm tắt dạng sơ đồ tư duy (mind map) cho chủ đề."],
      ["Đường liên kết thư mục nhóm (giáo viên quyền Người nhận xét).", "`NhomXX_C2_BTL2.docx` và `.pdf`; bảng nguồn `NhomXX_C2_Nguon.xlsx`."],
      ["Đủ 8 nguồn đã đánh giá, có nguồn bị loại?", "Mỗi ý trong bản tổng hợp có mã nguồn?", "Quyền chia sẻ đúng, chế độ chung Bị hạn chế?",
       "Lịch sử phiên bản thể hiện đóng góp của mọi thành viên?", "Có biên bản họp và 5 quy tắc ứng xử?"],
      [("Đủ kho, đủ nguồn, đủ 6 mục", 3), ("Nội dung chính xác, đánh giá nguồn hợp lý, có cặp sai – đúng", 3), ("Tổ chức kho, phân quyền, tên tệp đúng quy tắc", 2),
       ("Trình bày, trả lời câu hỏi; mọi thành viên đều đóng góp", 2)], accent=ACC, loai="Phiếu bài tập lớn")

# ======================================================== GIÁO ÁN
ga = giao_an(C / "bai-giang" / "Giao_an_Chuong_2.docx", 2, TEN_CHUONG[2],
    {"Kiến thức": ["Mô tả được nhu cầu thông tin; cách tổ chức tìm kiếm, truy cập, điều hướng dữ liệu, thông tin và nội dung số.",
                   "Biết các công nghệ số phù hợp cho tương tác; cách chia sẻ, trích dẫn, ghi nguồn đúng quy định."],
     "Kỹ năng": ["Tổ chức, lưu trữ, truy xuất dữ liệu trong môi trường có cấu trúc; phân tích, so sánh, đánh giá nguồn.",
                 "Chọn dịch vụ, công nghệ số phù hợp; điều chỉnh cách giao tiếp theo đối tượng, bối cảnh; quản lý danh tính số."],
     "Năng lực tự chủ và trách nhiệm": ["Tự giác chấp hành quy định của pháp luật và ngành Công an về ứng dụng CNTT, bảo đảm an toàn thông tin."]},
    ["Máy chiếu, trình duyệt mở " + FILE_HTML + "; Internet; tài khoản Google/Microsoft dùng làm mẫu.",
     "Thông báo trước 1 tuần: học viên chuẩn bị tài khoản Google hoặc Microsoft cá nhân (không dùng hộp thư công vụ).",
     "Đề kiểm tra thường xuyên in sẵn hoặc trên hệ thống trắc nghiệm (07_kiem-tra-thi/KTTX).",
     "Phương án mất mạng: bộ nguồn lưu sẵn (giả định); soạn chung bằng Word trên ổ mạng nội bộ; họp thử chuyển thành họp trực tiếp có biên bản."],
    [("Giờ LT 1 (45 phút) – Mục 2.1", lt_rows(S, [
        (1, 2, "Ổn định lớp, kiểm tra bài cũ (2 câu Chương 1), giới thiệu chương", "Trả lời", "–"),
        (3, 6, "Duyệt, công cụ, kỹ thuật tìm kiếm, lọc", "Đề xuất câu lệnh tìm kiếm", "Câu lệnh mẫu"),
        (7, 9, "Đánh giá CRAAP, chấm nguồn mẫu, nhận diện tin giả", "Chấm nguồn cùng GV", "Bảng điểm nguồn mẫu"),
        (10, 12, "Tổ chức lưu trữ, đám mây, sao lưu 3-2-1", "Sửa tên tệp sai quy tắc", "–"),
        (13, 13, "Kiểm tra nhanh giữa giờ", "Trả lời", "–")])),
     ("Giờ LT 2 (45 phút) – Mục 2.2", lt_rows(S, [
        (14, 15, "Kênh giao tiếp, chọn kênh theo tình huống", "Chọn kênh cho tình huống", "–"),
        (16, 18, "Chia sẻ, kiểm soát quyền, trách nhiệm công dân", "Chọn mức quyền", "–"),
        (19, 20, "Hợp tác, phân công, họp trực tuyến", "Bổ sung cột bảng phân công", "–"),
        (21, 22, "Quy tắc ứng xử, quy định pháp luật và Ngành", "Phân tích tình huống bình luận", "–"),
        (23, 24, "Danh tính số, dấu chân số, phòng mạo danh", "Xử lý tình huống mượn tiền", "–"),
        (25, 26, "Câu hỏi nhanh, ghi nhớ, giao nhiệm vụ", "Trả lời", "–")])),
     ("TH 2.1 (120 phút) – Tìm kiếm, đánh giá, quản lý dữ liệu", moc(2, [
        (1, "Phát phiếu, làm mẫu 1 câu lệnh và chấm 1 nguồn.", "Chọn chủ đề.", "–"), (6, "Hỗ trợ kỹ thuật tìm kiếm.", "Tìm 8 nguồn.", "Danh sách nguồn"),
        (6, "Kiểm tra ngẫu nhiên cách chấm, nhắc quy tắc loại nguồn sai an toàn.", "Chấm CRAAP.", "Bảng CRAAP"),
        (4, "Hỗ trợ sắp xếp, đặt tên.", "Sắp xếp thư mục lộn xộn.", "Thư mục sạch"), (2, "Nhận xét lỗi hay gặp.", "Sao lưu, nộp.", "Tệp nộp")])),
     ("TH 2.2 (120 phút) – Giao tiếp, hợp tác + kiểm tra thường xuyên", moc(2, [
        (2, "Hướng dẫn chuẩn mực thư; kiểm tra hộp thư nhận.", "Gửi thư.", "Thư đã gửi"), (2, "Làm mẫu hộp thoại Chia sẻ.", "Chia sẻ đúng quyền.", "Ảnh minh chứng"),
        (3, "Hỗ trợ nhóm soạn chung.", "Soạn quy ước, nhận xét, lịch sử phiên bản.", "Tài liệu nhóm"), (2, "Quan sát cuộc họp.", "Họp 10 phút.", "Biên bản"),
        (2, "Nhắc không ghi thông tin cá nhân.", "Rà soát danh tính số.", "Phiếu rà soát"), (3, "Phát đề, coi kiểm tra.", "Làm bài trắc nghiệm.", "Bài KTTX")])),
     ("BTL 2 (120 phút) – Kho tài liệu nhóm", moc(2, [
        (1, "Chia nhóm, duyệt chủ đề.", "Phân công.", "Bảng phân công"), (4, "Kiểm tra quyền thư mục nhóm.", "Tổ chức kho, gộp nguồn.", "Kho, bảng nguồn"),
        (4, "Hỗ trợ nội dung, kiểm tra mã nguồn.", "Soạn chung bản tổng hợp.", "Bản tổng hợp"), (2, "Tham dự họp của 1–2 nhóm.", "Họp, quy tắc ứng xử.", "Biên bản"),
        (1, "Nhận xét, chấm theo tiêu chí.", "Rà soát, nộp.", "PDF + liên kết")]))],
    S,
    ["Đọc Chương 2 giáo trình (tr. 26–48), trả lời câu hỏi ôn tập 3, 5, 6.", "Tự tìm tên mình trên công cụ tìm kiếm, ghi lại dấu chân số cần xử lý.",
     "Chuẩn bị Chương 3: cài (hoặc đăng ký) Canva và CapCut bản miễn phí nếu được phép; xem lại bản tổng hợp BTL 2."],
    ["Slide 22 có văn bản gắn [CẦN GV XÁC NHẬN] tình trạng hiệu lực.",
     "Học viên không dùng hộp thư công vụ để đăng ký dịch vụ ngoài Internet (theo giáo trình Chương 4).",
     "Thang điểm CRAAP 0–2 là quy ước luyện tập của môn học, không phải chuẩn bắt buộc."],
    file_html=FILE_HTML,
    danh_gia=["**Kiểm tra thường xuyên (01 lần, hệ số 1)**: trắc nghiệm 20 câu/20 phút về Chương 1–2, cuối buổi TH 2.2. Đề và đáp án: thư mục 07_kiem-tra-thi.",
              "Đánh giá sản phẩm TH 2.1, TH 2.2, BTL 2 theo tiêu chí trong phiếu."])
print("Ch2 – phút LT:", ga)

# ======================================================== ĐÁP ÁN GV
d = new_doc()
title(d, "ĐÁP ÁN VÀ HƯỚNG DẪN CHẤM – CHƯƠNG 2", "CHỈ DÀNH CHO GIÁO VIÊN – không phát cho học viên")
h(d, "TH 2.1. a) Đáp án chấm bộ nguồn lưu sẵn (giả định)")
table(d, ["Nguồn", "C", "R", "A", "A", "P", "Tổng", "Kết luận", "Lý do chính"], [
    ["N1", 2, 2, 2, 2, 2, 10, "Dùng", "Cơ quan chuyên môn, mới, có dẫn nguồn"],
    ["N2", 0, 1, 0, 0, 0, 1, "Loại", "Sai nguy hiểm (thang máy, lên sân thượng chờ)"],
    ["N3", 1, 2, 2, 1, 2, 8, "Dùng (lưu ý)", "Học thuật nhưng có căn cứ đã thay thế: đối chiếu văn bản mới"],
    ["N4", 2, 1, 0, 0, 0, 3, "Loại", "Mục đích bán hàng, khẳng định tuyệt đối sai"],
    ["N5", 2, 1, 2, 2, 2, 9, "Dùng (sự kiện)", "Chỉ dùng thông tin sự kiện, không dùng làm hướng dẫn kỹ thuật"],
    ["N6", 0, 1, 0, 0, 0, 1, "Loại", "Mạo danh, dấu hiệu cắt ghép, trái khuyến cáo"],
    ["N7", 1, 2, 2, 2, 2, 9, "Dùng", "Cơ quan nhà nước; lưu ý cập nhật"],
    ["N8", 1, 2, 0, 1, 1, 5, "Dùng khi có nguồn khác xác nhận", "Chỉ dùng phần dẫn khuyến cáo chính thức sau khi mở nguồn gốc"]],
    widths=[1.3, 0.9, 0.9, 0.9, 0.9, 0.9, 1.2, 3.4, 7], size=10)
dp(d, "Chấp nhận lệch ±1 điểm mỗi tiêu chí nếu giải thích hợp lý. Bắt buộc: N2, N4, N6 bị loại.")
h(d, "TH 2.1. b) Thư mục lộn xộn – kết quả đúng")
table(d, ["Tệp gốc", "Tên mới", "Thư mục"], [
    ["kehoach.docx", "2026-03-01_KeHoach_TuyenTruyen_To2_v01.docx", "99_LuuTru (bản cũ)"],
    ["ke hoach SUA.docx", "2026-03-05_KeHoach_TuyenTruyen_To2_v02.docx", "01_KeHoach"],
    ["bao cao moi.docx", "2026-03-12_BaoCao_TuyenTruyen_KDC3_To2_v01.docx", "99_LuuTru (bản cũ)"],
    ["Báo cáo cuối (1).docx", "2026-03-14_BaoCao_TuyenTruyen_KDC3_To2_v02.docx", "02_BaoCao"],
    ["so lieu.xlsx", "2026-03-12_SoLieu_HoTuyenTruyen_To2_v01.xlsx", "99_LuuTru (bản cũ)"],
    ["New Microsoft Excel Worksheet.xlsx", "2026-03-14_SoLieu_HoTuyenTruyen_To2_v02.xlsx", "03_DuLieu"],
    ["ghi chu hop.txt", "2026-03-02_BienBanHop_To2.txt", "01_KeHoach (hoặc 00_QuanLy)"],
    ["Copy of ghi chu hop.txt", "Xóa (bản trùng)", "–"],
    ["danh sach.txt", "2026-03-12_DanhSach_HoDaTuyenTruyen_KDC3.txt", "03_DuLieu"],
    ["anh.txt", "2026-03-12_Anh_TuyenTruyen_KDC3.txt", "04_HinhAnh"]], widths=[5, 8.5, 4], size=10)
dp(d, "Chấp nhận khác biệt nhỏ về chữ trong phần NoiDung nếu đúng cấu trúc ngày_nội dung_người/tổ_phiên bản và đúng thư mục.")
h(d, "TH 2.2 và BTL 2 – lỗi hay gặp")
table(d, ["Lỗi", "Cách xử lý / trừ điểm"], [
    ["Bật “Bất kỳ ai có đường liên kết”", "Trừ tiêu chí 2; cho mở liên kết bằng cửa sổ ẩn danh để thấy hậu quả."],
    ["Cấp giáo viên quyền Chỉnh sửa", "Hỏi: giáo viên có cần sửa không? → nguyên tắc quyền tối thiểu."],
    ["Thư không tiêu đề, không lời chào, sai tệp", "Trừ tiêu chí 2."],
    ["Bản tổng hợp chỉ một người viết (lịch sử phiên bản)", "Trừ tiêu chí 4 cho thành viên không đóng góp."],
    ["Ý trong bản tổng hợp không có mã nguồn", "Trừ tiêu chí 2."]], widths=[7, 10])
h(d, "Câu hỏi nhanh")
bullets(d, ["Slide 13: B · B · B · B.", "Slide 25: B (Nhận xét) · B (Email) · B (Bị động) · A (QĐ 423/QĐ-BVHTTDL)."])
save(d, C / "dap-an-GV" / "Dap_an_Chuong_2.docx")
print("Xong chương 2")
