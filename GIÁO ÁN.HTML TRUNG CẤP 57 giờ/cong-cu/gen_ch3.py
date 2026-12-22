# -*- coding: utf-8 -*-
"""Chương 3. Sáng tạo nội dung số và giải quyết vấn đề trong môi trường số (LT 2 · TH 4 · BTL 5 · KT 2 = 13 giờ)."""
from cau_hinh import ROOT, XN, gio_txt, tg, moc, TEN_CHUONG
from lib_docx import new_doc, title, h, p as dp, bullets, table, save
from lib_giaoan import giao_an, lt_rows
from lib_html import *
from lib_xlsx import new, sheet

C = ROOT / "chuong-3"
ACC = "#7c3aed"
FILE_HTML = "Chuong_3_Sang_tao_noi_dung_so_va_giai_quyet_van_de.html"

SVG_QT = """<svg viewBox="0 0 900 200" role="img"><g font-size="21" text-anchor="middle">
<rect x="10" y="40" width="200" height="110" rx="14" fill="#ede9fe" stroke="#7c3aed" stroke-width="3"/>
<text x="110" y="85" font-size="36">📝</text><text x="110" y="122" font-weight="700">TIỀN KỲ</text><text x="110" y="143" font-size="14">mục tiêu · kịch bản · nguồn</text>
<path d="M215 95 h60" stroke="#7c3aed" stroke-width="4" marker-end="url(#a)"/>
<rect x="290" y="40" width="200" height="110" rx="14" fill="#ede9fe" stroke="#7c3aed" stroke-width="3"/>
<text x="390" y="85" font-size="36">🎬</text><text x="390" y="122" font-weight="700">SẢN XUẤT</text><text x="390" y="143" font-size="14">quay · chụp · thiết kế · viết</text>
<path d="M495 95 h60" stroke="#7c3aed" stroke-width="4" marker-end="url(#a)"/>
<rect x="570" y="40" width="200" height="110" rx="14" fill="#ede9fe" stroke="#7c3aed" stroke-width="3"/>
<text x="670" y="85" font-size="36">✂️</text><text x="670" y="122" font-weight="700">HẬU KỲ</text><text x="670" y="143" font-size="14">dựng · chỉnh màu · phụ đề</text>
<path d="M775 95 h50" stroke="#16a34a" stroke-width="4" marker-end="url(#b)"/>
<text x="860" y="105" font-size="40">🚀</text>
<defs><marker id="a" markerWidth="10" markerHeight="10" refX="8" refY="5" orient="auto"><path d="M0 0 L10 5 L0 10z" fill="#7c3aed"/></marker>
<marker id="b" markerWidth="10" markerHeight="10" refX="8" refY="5" orient="auto"><path d="M0 0 L10 5 L0 10z" fill="#16a34a"/></marker></defs></g></svg>"""

S = []
S.append(cover(3, ACC, "Sáng tạo nội dung số", "và giải quyết vấn đề trong môi trường số",
               ["Ý tưởng – kịch bản", "Nguyên tắc 3S", "Tiền kỳ – sản xuất – hậu kỳ", "Bản quyền, giấy phép mở", "Xử lý sự cố", "Chọn công cụ", "Tự đánh giá"]))
S[-1].minutes, S[-1].say = 1, "Chương 3: 13 giờ gồm 2 LT, 4 TH, 5 BTL và 2 giờ kiểm tra định kỳ 1 ở cuối chương."
S.append(Slide("Chương này học gì?",
    goals(["Lên **ý tưởng, kịch bản** và tạo **sản phẩm nội dung số** (infographic, video ngắn) theo quy trình.",
           "**Tích hợp, tái tạo** nội dung; dùng tài nguyên **đúng bản quyền, đúng giấy phép**.",
           "**Xử lý** sự cố phần cứng, phần mềm, đường truyền, an toàn thông tin thường gặp.",
           "**Chọn công cụ** phù hợp nhu cầu; **tự đánh giá** và lập kế hoạch cải thiện năng lực số."])
    + stats([("2", "giờ", "lý thuyết"), ("4", "giờ", "TH 3.1, TH 3.2"), ("5", "giờ", "BTL 3: sản phẩm truyền thông"), ("2", "giờ", "kiểm tra định kỳ 1")]),
    s="0", minutes=2, say="Sản phẩm BTL 3 dựa trên kho tài liệu nhóm đã làm ở BTL 2.", ask="Đồng chí đã từng tự làm một video hay ảnh để đăng lên mạng chưa?"))

# ---------------- LT 1: 3.1
S.append(Slide("Nội dung số và các định dạng",
    p("**Nội dung số**: nội dung tồn tại dưới dạng **dữ liệu số**, có thể tạo, xem, phân phối, sửa đổi và lưu trữ bằng thiết bị số.")
    + tiles([("📄", "Văn bản", "Bài viết trên website, bài phân tích, bản tin điện tử."), ("🖼️", "Hình ảnh", "Infographic, sơ đồ quy trình, bộ ảnh kể chuyện."),
             ("🎧", "Âm thanh", "Podcast, sách nói, bản tin radio số."), ("🎞️", "Video", "**Ngắn** dưới 60 giây (1 thông điệp) · **dài** 5–30 phút (hướng dẫn chi tiết).")]),
    sec="3.1.1", minutes=4, say="Mỗi định dạng hợp với một nhóm đối tượng và kênh khác nhau.", ask="Tuyên truyền thoát nạn cho học sinh thì chọn định dạng nào?"))
S.append(Slide("Xây dựng ý tưởng: mục tiêu và đối tượng",
    side(ladder([("1", "**Nhận thức** – giúp người xem nhận ra rủi ro, thách thức. <i>Ví dụ: cảnh báo cháy do sạc xe điện qua đêm.</i>"),
                 ("2", "**Giáo dục, giá trị** – trang bị kỹ năng, quy trình cụ thể. <i>Ví dụ: 5 bước sạc xe an toàn.</i>"),
                 ("3", "**Hành động** – thúc đẩy áp dụng vào thực tế. <i>Ví dụ: tự kiểm tra ổ cắm, chia sẻ cho gia đình.</i>")]),
         card("Đối tượng hướng tới", ul(["**Thế hệ trẻ**, học sinh, sinh viên: dành nhiều thời gian trên mạng xã hội, dễ bị tin giả tác động.",
                                         "**Người đi làm**, chủ cơ sở kinh doanh nhỏ: cần nội dung ngắn, thiết thực.",
                                         "Mỗi sản phẩm **chỉ nhắm 1 nhóm chính**."]))),
    sec="3.1.1", minutes=4, say="Mục tiêu là 'kim chỉ nam' và là thước đo hiệu quả.", ask="Infographic '5 bước sạc xe an toàn' nhắm cấp độ mục tiêu nào?"))
S.append(Slide("Định hướng chủ đề và phát triển kịch bản",
    tiles([("🛡️", "Chủ đề 1 · An toàn số, tư duy phản biện", "Vai trò “lá chắn” – gắn mục tiêu Nhận thức."),
           ("⚙️", "Chủ đề 2 · Công nghệ số, hiệu suất", "Vai trò “đòn bẩy” – gắn mục tiêu Giáo dục, giá trị."),
           ("🌱", "Chủ đề 3 · Nội dung tử tế, giá trị bền vững", "Vai trò “đích đến” – gắn mục tiêu Hành động.")])
    + tbl(["Thành phần kịch bản", "Ví dụ: video 45 giây “Sạc xe điện an toàn”"], [["Mở đầu (3–5 giây)", "Câu hỏi gây chú ý: “Sạc xe qua đêm trong nhà – có an toàn?”"],
                                                                               ["Thân", "3 lỗi thường gặp → 3 cách làm đúng"], ["Kết", "Lời kêu gọi + nguồn khuyến cáo chính thức"]]),
    sec="3.1.1", minutes=3, say="Nội dung minh họa PCCC ở đây là giả định để luyện tập.", ask="Câu mở đầu nào giữ chân người xem tốt hơn?"))
S.append(Slide("Bốn nguyên tắc sáng tạo",
    tiles([("✨", "3S", "**Simple** đơn giản (3–5 giây đầu) · **Storytelling** kể chuyện · **Shareable** đáng chia sẻ."),
           ("🎨", "Nhất quán", "Màu chủ đạo, phông chữ, phong cách hình ảnh; giọng văn phù hợp đối tượng."),
           ("📱", "Trải nghiệm người dùng", "Ưu tiên **màn hình dọc** điện thoại; tiêu đề lớn, khoảng trắng, chữ đậm để “quét”."),
           ("🤝", "Tử tế, hướng giải pháp", "Nói **không** với giật gân, câu view (clickbait); mang lại giá trị thật.")]),
    sec="3.1.1", minutes=4, say="Cho lớp chỉ ra nguyên tắc bị vi phạm trong một bài đăng giật tít.", ask="Tiêu đề 'SỐC: cả khu phố cháy rụi vì...' vi phạm nguyên tắc nào?"))
S.append(Slide("Công cụ hỗ trợ sáng tạo",
    tbl(["Nhóm", "Công cụ (ví dụ)", "Dùng để"], [["Ý tưởng, ngôn từ", "ChatGPT, Claude, Gemini", "Lên dàn ý, gợi ý tiêu đề – **phải kiểm chứng**"],
                                                 ["Thiết kế đồ họa", "Canva, Photoshop, Figma", "Infographic, ảnh mạng xã hội (Canva hợp người mới)"],
                                                 ["Video", "CapCut, Premiere Pro", "Dựng video ngắn, phụ đề, chuyển cảnh"],
                                                 ["Quản lý, lưu trữ", "Notion, Google Drive, Trello", "Kho ý tưởng, tiến độ, tệp gốc"]])
    + tip("Không có mạng: **PowerPoint** vẫn làm được infographic (xuất ảnh PNG) và video ngắn (xuất MP4) – Chương 5."),
    sec="3.1.1", minutes=3, say="Tên phần mềm là ví dụ trong giáo trình; dùng phần mềm được phép cài trên máy phòng học.", ask="Công cụ nào làm được cả infographic và video ngắn?"))
S.append(Slide("Sản xuất và chỉnh sửa nội dung số",
    ill(SVG_QT, "Quy trình sản xuất ba giai đoạn")
    + grid2(card("Kỹ năng cần có", ul(["Viết, đặt tiêu đề", "Thẩm mỹ, bố cục (quy tắc một phần ba), phối màu", "Làm chủ công cụ", "Đọc số liệu tương tác cơ bản"])),
            card("Hậu kỳ thường làm", ul(["Cắt ghép, sắp xếp", "Chỉnh màu, âm thanh", "Thêm phụ đề, đồ họa chữ", "Xuất đúng tỉ lệ khung hình (9:16, 16:9, 1:1)"]))),
    sec="3.1.1", minutes=5, say="BTL 3 bám đúng ba giai đoạn này; bản kế hoạch nội dung chính là sản phẩm tiền kỳ.", ask="Nguồn tài liệu được kiểm tra ở giai đoạn nào?"))
S.append(Slide("Tiêu chuẩn chất lượng và phân phối",
    side(card("3 tiêu chuẩn chất lượng", ol(["**Kỹ thuật**: hình rõ nét, âm thanh trong, chữ đọc được trên điện thoại.",
                                              "**Chính xác, tin cậy**: thông tin đã kiểm chứng, ghi nguồn.", "**Nhịp điệu, xúc tích**: đi thẳng vào thông điệp."])),
         card("Kênh phân phối", ul(["**Mạng xã hội**: lan truyền nhanh, rộng.", "**Kênh chuyên nghiệp**: nội dung chuyên sâu.",
                                    "**Kênh sở hữu**: website, bản tin email – bền vững nhất."])
              + p("Sau khi đăng: **phản hồi bình luận văn minh**, lắng nghe góp ý để cải thiện lần sau."))),
    sec="3.1.1", minutes=3, say="Với học viên: sản phẩm môn học chỉ nộp cho giáo viên, không tự ý đăng lên kênh của đơn vị.", ask="Nội dung sai một con số về an toàn: vi phạm tiêu chuẩn nào?"))
S.append(Slide("Tích hợp và tái tạo nội dung số",
    cmp("Tích hợp", "Tái tạo", [
        ["Thu thập, chọn lọc, **kết hợp** nhiều nguồn, nhiều phương tiện thành một sản phẩm", "Bản chất", "**Chỉnh sửa, chuyển đổi, phát triển lại** nội dung đã có cho mục tiêu mới"],
        ["Chèn biểu đồ, sơ đồ vào bài viết", "Kỹ thuật 1", "**Chuyển định dạng**: bài viết dài → infographic → video ngắn"],
        ["Nhúng video, âm thanh vào trang web", "Kỹ thuật 2", "**Cập nhật, làm mới**: giữ khung, thay số liệu, quy định mới"],
        ["Đồng bộ giọng đọc với hình ảnh, chữ", "Lưu ý", "Phải tôn trọng **bản quyền** của nội dung gốc"]]),
    sec="3.1.2", minutes=4, say="Ví dụ: bản tổng hợp BTL 2 (văn bản) → infographic BTL 3 là tái tạo.", ask="Đổi tờ rơi PCCC năm 2020 thành video có số liệu 2026 là gì?"))
S.append(Slide("Bản quyền và giấy phép mở",
    p("Quyền sở hữu trí tuệ được bảo hộ **cả trên không gian mạng**. Tìm thấy trên mạng **không có nghĩa là được dùng tự do**.")
    + tbl(["Giấy phép Creative Commons", "Được làm", "Điều kiện"], [
        ["**CC0** (tặng công cộng)", "Dùng, sửa, thương mại", "Không bắt buộc ghi nguồn (nên ghi)"],
        ["**CC BY**", "Dùng, sửa, thương mại", "**Ghi tên tác giả**"],
        ["**CC BY-SA**", "Dùng, sửa, thương mại", "Ghi tên + sản phẩm mới **cùng giấy phép**"],
        ["**CC BY-NC**", "Dùng, sửa", "Ghi tên + **không thương mại**"],
        ["**CC BY-ND**", "Dùng nguyên vẹn", "Ghi tên + **không sửa đổi**"]])
    + tip("Ghi nguồn mẫu: <i>“Ảnh: Tên tác giả / Tên kho, giấy phép CC BY 4.0”</i>. Kho mở: Openverse, Wikimedia Commons, Pixabay, Unsplash (đọc điều khoản riêng)."),
    sec="3.1.3", minutes=6, say="Kho mở và giấy phép CC là ví dụ phổ biến; điều khoản từng kho có thể thay đổi, phải đọc lại khi dùng.",
    ask="Ảnh CC BY-ND có được cắt ghép vào infographic không?"))
S.append(Slide("Bảo hộ nội dung tự sáng tạo",
    grid2(card("Về pháp lý", ul(["Xác lập quyền tác giả theo quy định.", "Chọn giấy phép phù hợp khi chia sẻ.", "Lưu **tệp gốc, bản nháp** làm bằng chứng."])),
          card("Về kỹ thuật", ul(["Gắn **watermark** (hình mờ) lên ảnh, video.", "Xuất bản xem trước độ phân giải thấp.", "Theo dõi việc sử dụng, xử lý vi phạm qua kênh báo cáo của nền tảng."])))
    + warn("Sản phẩm có **hình ảnh lực lượng CAND, phương tiện, trụ sở** cần được phép của đơn vị trước khi đăng công khai."),
    sec="3.1.3", minutes=3, say="Liên hệ TT 45/2023/TT-BCA về cung cấp thông tin trên mạng (Chương 2).", ask="Đặt watermark ở góc nào để khó cắt bỏ mà không che nội dung?"))
S.append(Slide("Kiểm tra nhanh giữa giờ",
    quiz([("Chữ S nào **không** thuộc nguyên tắc 3S?", ["Simple", "Storytelling", "Speed"], 2, "3S = Simple, Storytelling, Shareable."),
          ("Chuyển bài viết dài thành video ngắn là?", ["Tích hợp", "Tái tạo", "Sao chép"], 1, "Chuyển đổi định dạng – tái tạo."),
          ("Ảnh CC BY-NC được dùng khi nào?", ["Quảng cáo bán hàng", "Bài tuyên truyền phi lợi nhuận, có ghi tên tác giả", "Mọi trường hợp"], 1, "NC = không thương mại, BY = ghi tên."),
          ("Kiểm tra nguồn tài liệu thuộc giai đoạn?", ["Tiền kỳ", "Sản xuất", "Hậu kỳ"], 0, "Tiền kỳ: mục tiêu, kịch bản, nguồn.")]),
    s="0", minutes=3, say="Kết thúc giờ LT 1.", ask=""))

# ---------------- LT 2: 3.2
S.append(Slide("Cách tiếp cận khi gặp sự cố",
    flow([("👀", "Quan sát", "hiện tượng, thông báo lỗi, xảy ra khi nào"), ("🔍", "Khoanh vùng", "phần cứng · phần mềm · đường truyền · bảo mật"),
          ("🪜", "Thử từ đơn giản", "kiểm tra dây, khởi động lại, rồi mới đến bước sâu hơn"), ("📝", "Ghi lại", "đã thử gì, kết quả"),
          ("🧑‍🔧", "Báo kỹ thuật", "khi vượt khả năng hoặc liên quan an toàn thông tin")])
    + warn("Không tự tháo máy, cài phần mềm lạ trên **máy của cơ quan, phòng học**; sự cố an toàn thông tin phải **báo cáo ngay**."),
    sec="3.2.1", minutes=3, say="Trình tự 5 bước là gợi ý sư phạm tổng hợp từ giáo trình để học viên dễ nhớ.", ask="Máy không lên màn hình: việc đầu tiên kiểm tra là gì?"))
S.append(Slide("Sự cố phần cứng",
    tbl(["Sự cố", "Nguyên nhân thường gặp", "Xử lý ban đầu"], [
        ["Máy không khởi động", "Mất nguồn, dây/sạc lỏng, RAM tiếp xúc kém", "Kiểm tra ổ cắm, dây nguồn; rút thiết bị ngoại vi; nghe **mã tiếng bíp**"],
        ["Màn hình không hiển thị", "Cáp HDMI/VGA lỏng, chọn sai **Input Source**, driver", "Kiểm tra nguồn màn hình, cáp, nguồn tín hiệu; thử màn hình khác"],
        ["Thiết bị ngoại vi không nhận", "Cổng lỏng, thiếu nguồn, thiếu **driver**", "Đổi cổng USB; xem **Device Manager** (dấu chấm than vàng) → Update/Uninstall driver"],
        ["Ổ cứng lỗi, không nhận", "Cáp, ổ cứng hỏng, cấu hình BIOS/UEFI", "Kiểm tra bằng **CHKDSK**, CrystalDiskInfo; **sao lưu ngay** nếu có dấu hiệu"]])
    + tip("Phòng ngừa: nguồn điện ổn định, **UPS**; vệ sinh định kỳ; chống tĩnh điện khi thao tác linh kiện."),
    sec="3.2.1", minutes=5, say="Thao tác bên trong thùng máy chỉ thực hiện khi có kỹ thuật viên hướng dẫn.", ask="Thấy dấu chấm than vàng ở máy in trong Device Manager nghĩa là gì?"))
S.append(Slide("Sự cố phần mềm",
    tbl(["Sự cố", "Xử lý"], [
        ["Hệ điều hành **treo, chạy chậm**", "**Ctrl + Shift + Esc** mở Task Manager, đóng chương trình chiếm tài nguyên · **Win + R → %temp%** xóa tệp tạm · tắt bớt **Startup Apps**"],
        ["Ứng dụng **không mở được**", "Chuột phải → **Run as Administrator** · cập nhật hoặc cài lại từ nguồn chính thức · kiểm tra yêu cầu cấu hình"],
        ["**Xung đột** phần mềm", "Gỡ phần mềm vừa cài · khởi động **Safe Mode** · **System Restore** về thời điểm trước sự cố · sửa tệp hệ thống bằng **SFC**, **DISM**"]])
    + p("Lệnh tham khảo (cần quyền quản trị): `sfc /scannow`"),
    sec="3.2.1", minutes=5, say="Làm mẫu Task Manager và %temp% trên máy GV; SFC/DISM chỉ giới thiệu, máy phòng học thường không cấp quyền quản trị.",
    ask="Máy chậm hẳn sau khi cài một phần mềm 'tăng tốc' miễn phí: xử lý thế nào?"))
S.append(Slide("Sự cố đường truyền",
    tbl(["Sự cố", "Xử lý"], [
        ["Mất kết nối Internet", "Kiểm tra cáp, đèn modem/router; **khởi động lại** router; quên mạng Wi-Fi rồi kết nối lại"],
        ["Mạng chậm, chập chờn", "Giảm thiết bị dùng chung; khởi động lại router; kiểm tra tốc độ"],
        ["Không vào được một website", "Thử trình duyệt khác; xóa cache, cookie; đổi DNS (**8.8.8.8**, **1.1.1.1**); có thể máy chủ đang bảo trì"],
        ["Wi-Fi yếu", "Lại gần router, bớt vật cản; chuyển băng tần **5 GHz** nếu thiết bị hỗ trợ"]])
    + p("Lệnh kiểm tra nhanh: `ipconfig` · `ping 8.8.8.8` · `ipconfig /flushdns`"),
    sec="3.2.1", minutes=4, say="Ping được 8.8.8.8 mà không vào được web → nghi lỗi DNS. Đổi DNS ở máy cơ quan phải được bộ phận kỹ thuật cho phép.",
    ask="Ping 8.8.8.8 thành công nhưng không mở được trang web: nghi nguyên nhân gì?"))
S.append(Slide("Sự cố an toàn và bảo mật thông tin",
    tiles([("🔑", "Mất mật khẩu", "Khôi phục qua email/số điện thoại đã đăng ký; đổi mật khẩu, bật xác thực đa yếu tố."),
           ("🪪", "Lộ thông tin cá nhân", "Gỡ bài, báo nền tảng; cảnh giác cuộc gọi, tin nhắn lừa đảo dựa trên thông tin bị lộ."),
           ("🦠", "Nhiễm mã độc", "**Ngắt mạng**, quét bằng Windows Security (Safe Mode nếu cần), báo kỹ thuật."),
           ("🎣", "Email giả mạo", "Không bấm liên kết, không mở tệp; báo cáo, xóa; đổi mật khẩu nếu đã nhập."),
           ("📤", "Rò rỉ dữ liệu", "Xác định phạm vi, thu hồi quyền, **báo cáo** cấp có thẩm quyền."),
           ("⚔️", "Tấn công mạng", "Cô lập thiết bị, **giữ nhật ký (log), bằng chứng**, kích hoạt phương án ứng cứu.")]),
    sec="3.2.1", minutes=4, say="Nhóm sự cố này nguy hiểm nhất; Chương 4 học quy trình xử lý sự cố trong Ngành.", ask="Vì sao không nên tắt máy, xóa sạch ngay khi nghi bị tấn công?"))
S.append(Slide("Nhận diện email giả mạo (giả định)",
    side(card("Thư mẫu – GIẢ ĐỊNH", p("**Từ:** Phong Dao Tao &lt;thongbao@hocvien-pccc.edu-vn.example&gt;")
              + p("**Tiêu đề:** KHẨN!!! Tài khoản học tập của bạn sẽ bị KHÓA sau 2 giờ")
              + p("Vui lòng xác minh ngay tại <u>http://xac-minh-hoc-vien.example/login</u> và nhập mật khẩu, mã OTP. Đính kèm: <i>DanhSach.pdf.exe</i>")),
         card("6 dấu hiệu", ol(["Tên miền người gửi **lạ, gần giống** tên thật.", "Giọng **khẩn cấp**, đe dọa.", "Yêu cầu **mật khẩu, OTP**.",
                                "Liên kết trỏ tới trang lạ (rê chuột để xem).", "Tệp đính kèm **đuôi kép** `.pdf.exe`.", "Lỗi chính tả, xưng hô chung chung."]))),
    sec="3.2.1", minutes=4, say="Thư hoàn toàn giả định, tên miền .example không tồn tại. Cho lớp tìm dấu hiệu trước khi hiện cột phải.",
    ask="Lỡ bấm vào liên kết và nhập mật khẩu rồi: làm gì ngay?"))
S.append(Slide("Xác định nhu cầu và lựa chọn công cụ",
    side(card("Phân tích nhu cầu", ol(["**Mục tiêu, vấn đề trọng tâm** cần giải quyết.", "**Nguồn lực**: chi phí tối đa (bản quyền, vận hành).",
                                       "**Năng lực** người dùng: công cụ có quá khó không?"])),
         card("Tiêu chí lựa chọn", ul(["**Tính năng**: đáp ứng tối thiểu **80%** nhu cầu thực tế.", "**Trải nghiệm**: trực quan, dễ dùng cho cả nhóm.",
                                       "**Chi phí**: linh hoạt (thuê bao SaaS, bản miễn phí).", "**Mở rộng, tích hợp**: kết nối hệ sinh thái sẵn có (API).",
                                       "**Bảo mật**: chứng nhận ISO 27001, cam kết pháp lý rõ, **mã hóa đầu cuối**."]))),
    sec="3.2.2", minutes=5, say="Bảo mật là tiêu chí loại trừ: không đạt thì không chọn, dù điểm khác cao.", ask="Vì sao không chọn công cụ 'nhiều tính năng nhất'?"))
S.append(Slide("Ví dụ: ma trận chọn công cụ (giả định)",
    p("Nhu cầu: nhóm 5 học viên làm **infographic** tuyên truyền PCCC, máy phòng học, không có kinh phí.")
    + tbl(["Tiêu chí (trọng số)", "Canva bản miễn phí", "PowerPoint", "Photoshop"], [
        ["Tính năng (3)", "5", "4", "5"], ["Dễ dùng cho nhóm (3)", "5", "4", "2"], ["Chi phí (2)", "5", "4 (có sẵn bản quyền)", "1"],
        ["Làm được khi mất mạng (2)", "1", "5", "5"], ["**Tổng có trọng số**", "**40**", "**42**", "**33**"]])
    + p("Điểm 1–5 là **giả định minh họa**; kết quả phụ thuộc nhu cầu từng nhóm. Tệp TH 3.2 tự tính bằng `SUMPRODUCT`."),
    sec="3.2.2", minutes=3, say="Hỏi: nếu phòng học có mạng ổn định thì kết quả có đổi không? Ma trận giúp quyết định có lý do.",
    ask="Thêm tiêu chí 'cộng tác nhiều người cùng lúc' thì công cụ nào lợi thế?"))
S.append(Slide("Sử dụng sáng tạo công nghệ số",
    grid2(card("Tư duy đổi mới trong công tác", ul(["Sẵn sàng **bỏ thói quen thủ công**, học cái mới.", "**Quản lý bằng dữ liệu** thay vì cảm tính.",
                                                     "Xem công nghệ là **trợ lý** giải phóng việc lặp lại."])),
          card("Tự động hóa quy trình cơ bản (ví dụ)", ul(["Biểu mẫu trực tuyến → tự ghi vào bảng tính → tự tổng hợp.", "Trộn thư (Mail Merge) in hàng loạt giấy mời.",
                                                         "Quy tắc tự phân loại email; nhắc lịch tự động.", "Hàm Excel thay cho tính tay (Chương 5)."]))),
    sec="3.2.3", minutes=4, say="Ví dụ gần: thống kê kết quả kiểm tra an toàn PCCC các cơ sở bằng Excel thay vì cộng tay.", ask="Việc nào ở lớp đồng chí đang làm tay mà có thể tự động hóa?"))
S.append(Slide("Tự đánh giá và cải thiện năng lực số",
    side(card("Tự đánh giá", ul(["Theo hai trục: **sáng tạo nội dung số** và **giải quyết vấn đề**, mỗi trục 3 cấp độ.",
                                 "Công cụ trực tuyến: **Europass Digital Skills Test**, **Pix**, LinkedIn Assessment.", "Đối chiếu kết quả TH 1.1 (Chương 1)."])),
         card("Kế hoạch học tập suốt đời", ul(["Mục tiêu **SMART**: Cụ thể · Đo được · Khả thi · Liên quan · Có thời hạn.",
                                               "Học liệu mở, khóa học trực tuyến mở (MOOCs).", "Quản lý tri thức cá nhân; thói quen học đều đặn."])
              + ok("Ví dụ SMART: “Trong 4 tuần, làm được bảng tính dùng VLOOKUP, COUNTIF cho số liệu của lớp, kiểm tra bằng TH 5.4.”"))),
    sec="3.2.4", minutes=4, say="TH 3.2 có phần viết 1 mục tiêu SMART.", ask="Mục tiêu 'Giỏi tin học hơn' thiếu những chữ nào của SMART?"))
S.append(Slide("Câu hỏi nhanh",
    quiz([("Phím tắt mở Task Manager?", ["Ctrl + Alt + T", "Ctrl + Shift + Esc", "Win + E"], 1, "Ctrl + Shift + Esc."),
          ("Tệp đính kèm `ThongBao.pdf.exe` là dấu hiệu gì?", ["Tệp nén", "Đuôi kép – nghi mã độc", "Tệp PDF bình thường"], 1, "Tệp thực thi giả dạng PDF."),
          ("Công cụ cần đáp ứng tối thiểu bao nhiêu % nhu cầu (theo giáo trình)?", ["50%", "80%", "100%"], 1, "Tránh chạy theo tính năng thừa.")]),
    s="0", minutes=2, say="", ask=""))
S.append(Slide("Ghi nhớ",
    summ([("Sáng tạo", "Mục tiêu 3 cấp độ · 1 đối tượng chính · 3S · Tiền kỳ – sản xuất – hậu kỳ · Ghi nguồn, đúng giấy phép."),
          ("Sự cố", "Quan sát → khoanh vùng → thử từ đơn giản → ghi lại → báo kỹ thuật. Sự cố an toàn thông tin: báo cáo ngay."),
          ("Chọn công cụ", "Nhu cầu, nguồn lực, năng lực · ≥ 80% tính năng · bảo mật là điều kiện bắt buộc."),
          ("Phát triển", "Tự đánh giá định kỳ · Mục tiêu SMART · Học suốt đời.")])
    + note("Tiếp theo", "**TH 3.1** Thiết kế nội dung số · **TH 3.2** Xử lý sự cố, chọn công cụ · **BTL 3** Sản phẩm truyền thông PCCC · **Kiểm tra định kỳ 1**."),
    s="0", badge="Tóm tắt", minutes=2, say="Thông báo nội dung, hình thức kiểm tra định kỳ 1 (Chương 1–3).", ask=""))

N_LT1 = 13
assert sum(s.minutes for s in S[:N_LT1]) == 45, sum(s.minutes for s in S[:N_LT1])
assert sum(s.minutes for s in S[N_LT1:]) == 45, sum(s.minutes for s in S[N_LT1:])
deck(C / "bai-giang" / FILE_HTML, "Chương 3: Sáng tạo nội dung số và giải quyết vấn đề trong môi trường số", S)

# ======================================================== TỆP MẪU
TM = C / "tep-mau"
d = new_doc(header_text="TH 3.1 / BTL 3 – KẾ HOẠCH NỘI DUNG SỐ")
title(d, "KẾ HOẠCH NỘI DUNG SỐ", "Họ tên / Nhóm: …………… · Lớp: …… · Sản phẩm: infographic / video ngắn")
table(d, ["Mục", "Nội dung (điền)"], [
    ["1. Thông điệp chính (1 câu)", ""], ["2. Mục tiêu – cấp độ (Nhận thức / Giáo dục, giá trị / Hành động)", ""],
    ["3. Đối tượng chính (1 nhóm)", ""], ["4. Chủ đề (1 / 2 / 3)", ""], ["5. Định dạng, tỉ lệ khung hình (9:16, 1:1, 16:9)", ""],
    ["6. Kênh dự kiến phân phối (giả định)", ""], ["7. Bảng màu (2–3 màu), phông chữ (≤ 2)", ""], ["8. Công cụ sử dụng", ""]], widths=[7, 10])
h(d, "Kịch bản / bố cục")
table(d, ["Phần", "Nội dung chữ", "Hình ảnh, âm thanh", "Nguồn [Nx] / tài nguyên [Tx]"],
      [["Mở đầu (gây chú ý)", "", "", ""], ["Thân 1", "", "", ""], ["Thân 2", "", "", ""], ["Thân 3", "", "", ""], ["Kết (kêu gọi hành động)", "", "", ""]], widths=[3.5, 6, 4, 3.5])
h(d, "Tự kiểm trước khi nộp")
bullets(d, ["Đọc được trên màn hình điện thoại?", "Mỗi số liệu, khuyến cáo đều có nguồn?", "Mọi ảnh, biểu tượng, nhạc đều có trong bảng tài nguyên và đúng giấy phép?",
            "Không có hình ảnh, thông tin công tác, thông tin cá nhân chưa được phép?", "Có watermark tên nhóm?"])
save(d, TM / "TH3.1_Ke_hoach_noi_dung.docx")

wb = new()
sheet(wb, "TaiNguyen", "BẢNG TÀI NGUYÊN VÀ GIẤY PHÉP – mỗi ảnh, biểu tượng, phông chữ, đoạn nhạc dùng trong sản phẩm là 1 dòng",
      ["Mã", "Loại", "Mô tả ngắn", "Tác giả", "Kho / nguồn", "Đường dẫn", "Giấy phép", "Có sửa đổi?", "Dùng thương mại?", "Hợp lệ cho sản phẩm?", "Dòng ghi nguồn sẽ in trong sản phẩm"],
      [[f"T{i}", "", "", "", "", "", "", "", "Không", "", ""] for i in range(1, 11)],
      widths=[6, 12, 28, 18, 18, 30, 16, 12, 14, 14, 44],
      lists={"B": ["Ảnh", "Biểu tượng", "Hình minh họa", "Phông chữ", "Nhạc", "Video", "Tự chụp/tự vẽ"],
             "G": ["CC0", "CC BY", "CC BY-SA", "CC BY-NC", "CC BY-ND", "CC BY-NC-SA", "CC BY-NC-ND", "Điều khoản riêng của kho", "Tự sáng tạo", "Không rõ"],
             "H": ["Có", "Không"], "I": ["Có", "Không"], "J": ["Hợp lệ", "Không hợp lệ"]}, first=True)
sheet(wb, "GiaiThich", "Cách xác định cột J", ["Trường hợp", "Kết luận"],
      [["Giấy phép 'Không rõ'", "Không hợp lệ – không dùng"], ["CC BY-ND hoặc BY-NC-ND mà cột H = Có (đã sửa)", "Không hợp lệ"],
       ["Thiếu tác giả với giấy phép có BY", "Chưa hợp lệ – bổ sung tác giả"], ["Còn lại, đúng điều kiện", "Hợp lệ"]], widths=[50, 40])
wb.save(TM / "TH3.1_Bang_tai_nguyen_giay_phep.xlsx")

SC = [("1", "Phòng máy", "Bấm nút nguồn, máy để bàn không có đèn, không quạt, không tiếng bíp.", "Phần cứng"),
      ("2", "Phòng máy", "Máy chạy (quạt quay, đèn sáng) nhưng màn hình đen, đèn màn hình màu cam.", "Phần cứng"),
      ("3", "Văn phòng", "Chuột USB không hoạt động sau khi cắm vào cổng phía trước thùng máy.", "Phần cứng"),
      ("4", "Học tập", "Mở 30 tab trình duyệt và phần mềm dựng video, máy đơ, chuột di chuyển giật.", "Phần mềm"),
      ("5", "Học tập", "Phần mềm học tiếng Anh báo lỗi “không có quyền ghi vào thư mục” khi lưu bài.", "Phần mềm"),
      ("6", "Ký túc xá", "Wi-Fi hiện “Đã kết nối, không có Internet” trên cả điện thoại và máy tính.", "Đường truyền"),
      ("7", "Ký túc xá", "Vào được mạng xã hội nhưng không vào được 1 trang tra cứu văn bản; trình duyệt khác cũng không được.", "Đường truyền"),
      ("8", "Cá nhân", "Nhận email “Phòng Đào tạo” yêu cầu xác minh tài khoản trong 2 giờ, kèm tệp DanhSach.pdf.exe.", "An toàn thông tin"),
      ("9", "Cá nhân", "Bạn cùng lớp báo nhận được tin nhắn từ tài khoản mạng xã hội của mình hỏi vay tiền.", "An toàn thông tin"),
      ("10", "Văn phòng", "Máy hiện thông báo đòi tiền chuộc, các tệp Word đổi đuôi lạ, không mở được.", "An toàn thông tin")]
d = new_doc(header_text="TH 3.2 – THẺ TÌNH HUỐNG SỰ CỐ (GIẢ ĐỊNH)")
title(d, "10 THẺ TÌNH HUỐNG SỰ CỐ", "Tình huống giả định để luyện tập. Mỗi nhóm bốc 4 thẻ (ít nhất 1 thẻ An toàn thông tin).")
table(d, ["Thẻ", "Bối cảnh", "Mô tả hiện tượng"], [[a, b, c_] for a, b, c_, _ in SC], widths=[1.3, 2.7, 13])
h(d, "Mẫu trả lời cho mỗi thẻ")
table(d, ["Câu hỏi", "Trả lời"], [["Thuộc nhóm sự cố nào? Vì sao?", ""], ["Nguyên nhân có thể (≥ 2)", ""],
                                  ["Các bước xử lý theo thứ tự (từ đơn giản)", ""], ["Khi nào phải báo kỹ thuật / báo cáo cấp trên?", ""],
                                  ["Biện pháp phòng ngừa", ""]], widths=[7, 10])
save(d, TM / "TH3.2_The_tinh_huong_su_co.docx")

wb = new()
ws = sheet(wb, "MaTran", "MA TRẬN CHỌN CÔNG CỤ – điểm 1 (kém) đến 5 (tốt); dòng Tổng tự tính bằng SUMPRODUCT",
           ["Tiêu chí", "Trọng số", "Công cụ A: ……", "Công cụ B: ……", "Công cụ C: ……", "Ghi chú, căn cứ chấm"],
           [["Tính năng đáp ứng nhu cầu", 3, None, None, None, ""], ["Dễ dùng cho cả nhóm", 3, None, None, None, ""],
            ["Chi phí", 2, None, None, None, ""], ["Dùng được khi mất mạng", 2, None, None, None, ""],
            ["Cộng tác nhiều người", 1, None, None, None, ""], ["Bảo mật, điều khoản dữ liệu (đạt/không đạt ghi ở cột F)", 2, None, None, None, ""]],
           widths=[46, 10, 16, 16, 16, 40], lists={"C": ["1", "2", "3", "4", "5"], "D": ["1", "2", "3", "4", "5"], "E": ["1", "2", "3", "4", "5"]}, first=True)
ws.cell(9, 1, "TỔNG CÓ TRỌNG SỐ")
for col in "CDE":
    ws[f"{col}9"] = f"=SUMPRODUCT($B$3:$B$8,{col}3:{col}8)"
ws.cell(10, 1, "Kết luận chọn công cụ (ghi lý do):")
sheet(wb, "SMART", "MỤC TIÊU CẢI THIỆN NĂNG LỰC SỐ THEO SMART", ["Thành phần", "Nội dung của tôi"],
      [["S – Cụ thể: muốn làm được việc gì?", ""], ["M – Đo được: dấu hiệu nào cho biết đã đạt?", ""], ["A – Khả thi: dùng nguồn lực nào?", ""],
       ["R – Liên quan: phục vụ học tập, công tác thế nào?", ""], ["T – Thời hạn: đến ngày nào?", ""], ["Mục tiêu viết gọn 1 câu", ""]], widths=[50, 70])
wb.save(TM / "TH3.2_Ma_tran_chon_cong_cu_va_SMART.xlsx")

wb = new()
sheet(wb, "DanhGiaCheo", "PHIẾU ĐÁNH GIÁ CHÉO SẢN PHẨM BTL 3 – mỗi nhóm chấm 2 nhóm khác; điểm 0–2 mỗi tiêu chí",
      ["Nhóm chấm", "Nhóm được chấm", "Thông điệp rõ (3S)", "Chính xác, có nguồn", "Đúng bản quyền, giấy phép", "Thẩm mỹ, đọc tốt trên điện thoại", "Phù hợp đối tượng",
       "Tổng (/10)", "1 điểm mạnh", "1 góp ý cụ thể"],
      [["", "", None, None, None, None, None, None, "", ""] for _ in range(6)],
      widths=[12, 14, 12, 12, 14, 16, 12, 10, 36, 36], lists={c_: ["0", "1", "2"] for c_ in "CDEFG"}, first=True)
ws = wb.active
for r in range(3, 9):
    ws.cell(r, 8, f'=IF(COUNT(C{r}:G{r})=5,SUM(C{r}:G{r}),"")')
wb.save(TM / "BTL3_Phieu_danh_gia_cheo.xlsx")

# ======================================================== PHIẾU
TH = C / "thuc-hanh"
phieu(TH / "TH_3_1_Thiet_ke_noi_dung_so.html", "TH 3.1", "Thiết kế một infographic tuyên truyền an toàn PCCC", "Chương 3", gio_txt(2), "Cá nhân",
      ["Lập kế hoạch nội dung: thông điệp, mục tiêu, đối tượng, kịch bản.", "Thiết kế infographic dọc áp dụng 3S, nhất quán, ưu tiên điện thoại.",
       "Dùng tài nguyên mở đúng giấy phép, ghi nguồn; gắn watermark; tái tạo thành 1 phiên bản khác."],
      tg(2, [("Hướng dẫn", 1), ("Kế hoạch nội dung", 3), ("Tìm tài nguyên mở", 3), ("Thiết kế", 9), ("Tái tạo, xuất tệp", 3), ("Nộp", 1)]),
      ["`tep-mau/TH3.1_Ke_hoach_noi_dung.docx`.", "`tep-mau/TH3.1_Bang_tai_nguyen_giay_phep.xlsx`.", "Bản tổng hợp BTL 2 của nhóm (nguồn nội dung).",
       "Canva (trực tuyến) hoặc PowerPoint (khi mất mạng)."],
      [("Kế hoạch nội dung", ["Chọn 1 chủ đề: thoát nạn khi cháy nhà ở · sạc xe điện an toàn · phòng cháy do điện · dùng bình chữa cháy xách tay.",
                              "Điền mục 1–8 và bảng kịch bản; **mỗi khuyến cáo phải có nguồn [Nx]** từ BTL 2 (hoặc nguồn giáo viên cung cấp)."]),
       ("Tìm tài nguyên mở", ["Tìm ≥ 4 tài nguyên (ảnh, biểu tượng) trên kho mở; điền bảng tài nguyên, chọn giấy phép, kết luận hợp lệ.",
                               "Ưu tiên biểu tượng, hình vẽ đơn giản; **không dùng ảnh** nạn nhân, hiện trường, hình ảnh lực lượng chưa được phép."]),
       ("Thiết kế infographic", ["Khổ dọc 1080 × 1920 (Canva: Instagram Story) hoặc PowerPoint: Design → Slide Size → Custom 10,8 × 19,2 cm.",
                                  "Bố cục: tiêu đề lớn → 3–5 khối nội dung (biểu tượng + câu ngắn) → kêu gọi hành động → dòng nguồn, số **114**.",
                                  "≤ 2 phông chữ, 2–3 màu, cỡ chữ đọc được trên điện thoại.", "[ẢNH: infographic hoàn chỉnh]"]),
       ("Watermark và ghi nguồn", ["Thêm watermark mờ `MaHV – Lớp` ở góc; dòng cuối ghi nguồn tài nguyên theo cột K."]),
       ("Tái tạo nội dung", ["Chuyển infographic thành **bộ 3 ảnh vuông 1:1** (carousel) hoặc **kịch bản video 30 giây** 5 dòng."]),
       ("Xuất tệp", ["Xuất PNG (hoặc PDF); PowerPoint: File → Export → Change File Type → PNG."])],
      ["Làm thêm phiên bản tiếng Anh ngắn cho người nước ngoài tạm trú tại khu dân cư (giả định).", "Dùng công cụ AI gợi ý 5 tiêu đề, chọn 1 và giải thích lý do (ghi rõ đã dùng AI)."],
      ["`MaHV_C3_TH3.1_KeHoach.docx`, `MaHV_C3_TH3.1_TaiNguyen.xlsx`.", "`MaHV_C3_TH3.1_Infographic.png` và tệp tái tạo."],
      ["Thông điệp chính đọc trong 5 giây là hiểu?", "Mọi khuyến cáo có nguồn; mọi tài nguyên có trong bảng và hợp lệ?",
       "Đọc rõ khi thu nhỏ bằng màn hình điện thoại?", "Có watermark, có dòng nguồn?", "Phiên bản tái tạo giữ đúng thông điệp?"],
      [("Đủ kế hoạch, bảng tài nguyên, infographic, bản tái tạo", 3), ("Nội dung chính xác, có nguồn; tài nguyên đúng giấy phép", 3),
       ("Thẩm mỹ: bố cục, màu, chữ, 3S", 2), ("Giải thích được lựa chọn thiết kế", 2)], accent=ACC)

phieu(TH / "TH_3_2_Xu_ly_su_co_va_chon_cong_cu.html", "TH 3.2", "Xử lý sự cố và lựa chọn giải pháp công nghệ số", "Chương 3", gio_txt(2), "Nhóm 3–4 học viên (phần D cá nhân)",
      ["Thao tác xử lý sự cố phần mềm, đường truyền cơ bản trên Windows.", "Phân tích tình huống sự cố, nhận diện email giả mạo, đề xuất xử lý theo thứ tự.",
       "Chọn công cụ bằng ma trận có trọng số; viết mục tiêu SMART cải thiện năng lực số."],
      tg(2, [("Thao tác trên máy", 5), ("Thẻ tình huống", 6), ("Ma trận chọn công cụ", 4), ("Mục tiêu SMART", 3), ("Báo cáo", 2)]),
      ["`tep-mau/TH3.2_The_tinh_huong_su_co.docx`.", "`tep-mau/TH3.2_Ma_tran_chon_cong_cu_va_SMART.xlsx` (dòng Tổng tự tính)."],
      [("A. Thao tác trên máy (cá nhân)", ["**Ctrl + Shift + Esc** → tab Processes: sắp xếp theo Memory, ghi 3 chương trình dùng nhiều RAM nhất. Tab Startup: ghi các mục đang Enabled (không tắt trên máy phòng học).",
                                         "**Win + R → %temp%**: ghi dung lượng thư mục (chọn tất cả → Properties); chỉ xóa nếu giáo viên cho phép.",
                                         "**Device Manager**: chụp danh sách, tìm thiết bị có dấu chấm than (nếu có).",
                                         "Mở Command Prompt: `ipconfig` (ghi IPv4, Default Gateway, DNS), `ping 8.8.8.8`, `ipconfig /flushdns`. [ẢNH: kết quả ping]"]),
       ("B. Thẻ tình huống (nhóm)", ["Bốc 4 thẻ (≥ 1 thẻ An toàn thông tin); trả lời đủ 5 câu theo mẫu.",
                                     "Thẻ 8: chỉ ra ≥ 4 dấu hiệu giả mạo. Thẻ 10: nêu việc **không được làm** (tắt máy, xóa tệp, trả tiền chuộc)."]),
       ("C. Ma trận chọn công cụ (nhóm)", ["Nhu cầu: làm sản phẩm BTL 3 của nhóm. Chọn 3 công cụ (ví dụ Canva, PowerPoint, CapCut…).",
                                           "Có thể sửa trọng số cho đúng hoàn cảnh nhóm; ghi căn cứ chấm ở cột F; kết luận ở dòng 10."]),
       ("D. Mục tiêu SMART (cá nhân)", ["Dựa trên kết quả TH 1.1, viết 1 mục tiêu SMART trong 4–8 tuần ở sheet SMART."])],
      ["Tìm hiểu cách xem lịch sử cập nhật Windows (Settings → Windows Update → Update history) và ghi bản cập nhật gần nhất."],
      ["`NhomXX_C3_TH3.2.docx` (thẻ tình huống, ảnh thao tác).", "`NhomXX_C3_TH3.2_MaTran.xlsx` (mỗi thành viên có sheet SMART riêng hoặc tệp riêng)."],
      ["Ghi đủ thông số Task Manager, %temp%, ipconfig, ping?", "Mỗi thẻ có các bước xử lý theo thứ tự từ đơn giản?", "Thẻ an toàn thông tin có bước báo cáo?",
       "Ma trận có căn cứ chấm, kết luận có lý do?", "Mục tiêu SMART có đủ 5 thành phần?"],
      [("Hoàn thành đủ 4 phần", 3), ("Xử lý tình huống đúng thứ tự, an toàn; nhận diện đúng giả mạo", 4), ("Ma trận và SMART hợp lý", 1), ("Trả lời câu hỏi giáo viên", 2)],
      accent=ACC)

phieu(TH / "BTL_3_San_pham_truyen_thong_PCCC.html", "BTL 3", "Sản phẩm truyền thông số về an toàn PCCC cho khu dân cư (giả định)", "Chương 3", gio_txt(5),
      "Nhóm 4–5 học viên (tiếp tục nhóm BTL 2)",
      ["Vận dụng quy trình tiền kỳ – sản xuất – hậu kỳ để làm **1 infographic + 1 video ngắn ≤ 60 giây** cùng thông điệp.",
       "Sử dụng nguồn đã đánh giá (BTL 2), tài nguyên đúng giấy phép; chọn công cụ có căn cứ.", "Trình bày, nhận và đưa ra đánh giá chéo."],
      tg(5, [("Tiền kỳ: kế hoạch, kịch bản", 5), ("Sản xuất infographic", 6), ("Sản xuất video", 9), ("Hậu kỳ, rà soát bản quyền", 4), ("Trình bày, đánh giá chéo", 6)]),
      ["`tep-mau/TH3.1_Ke_hoach_noi_dung.docx`, `tep-mau/TH3.1_Bang_tai_nguyen_giay_phep.xlsx`.", "`tep-mau/BTL3_Phieu_danh_gia_cheo.xlsx`.",
       "Kho tài liệu nhóm (BTL 2); ma trận chọn công cụ (TH 3.2)."],
      [("Tiền kỳ", ["Bối cảnh giả định: đợt tuyên truyền an toàn PCCC tại một khu dân cư; nhóm phụ trách 1 chủ đề (giữ chủ đề BTL 2).",
                    "Hoàn thành 1 kế hoạch nội dung chung; kịch bản video theo bảng (mở – thân – kết), mỗi cảnh ≤ 10 giây.", "Phân công: biên kịch, thiết kế, dựng video, kiểm tra nguồn và bản quyền."]),
       ("Sản xuất infographic", ["Khổ dọc, theo nguyên tắc 3S, nhất quán màu và phông với video."]),
       ("Sản xuất video ≤ 60 giây", ["Tự quay/chụp minh họa (đồ vật, mô hình, sơ đồ) hoặc dùng tài nguyên mở; có phụ đề.",
                                     "**Không** quay người ngoài khi chưa đồng ý, không quay trụ sở, phương tiện, hồ sơ công tác; không dàn dựng đốt lửa thật.",
                                     "Công cụ: CapCut, Clipchamp hoặc PowerPoint (Export → Create a Video)."]),
       ("Hậu kỳ, rà soát", ["Rà bảng tài nguyên: 100% hợp lệ; khung cuối video ghi nguồn khuyến cáo và tài nguyên; watermark tên nhóm.",
                            "Xuất MP4 (720p trở lên, 9:16) và PNG."]),
       ("Trình bày và đánh giá chéo", ["Mỗi nhóm 5 phút: chiếu sản phẩm, nêu mục tiêu, đối tượng, lý do chọn công cụ.", "Chấm 2 nhóm khác bằng phiếu đánh giá chéo."])],
      ["Làm thêm phiên bản tái tạo cho người cao tuổi (chữ lớn, giọng đọc chậm) hoặc bản in A4."],
      ["Thư mục `NhomXX_C3_BTL3` gồm: kế hoạch nội dung, bảng tài nguyên, infographic PNG, video MP4, phiếu đánh giá chéo đã chấm.",
       "Liên kết thư mục trên đám mây (giáo viên quyền Người nhận xét)."],
      ["Infographic và video cùng thông điệp, cùng nhận diện?", "Mỗi khuyến cáo có nguồn đã đánh giá ở BTL 2?", "Bảng tài nguyên 100% hợp lệ?",
       "Video ≤ 60 giây, có phụ đề, chữ đọc được trên điện thoại?", "Không vi phạm quy định về hình ảnh, thông tin công tác?"],
      [("Đủ sản phẩm, đúng yêu cầu kỹ thuật", 2), ("Nội dung chính xác, có nguồn, đúng bản quyền", 3), ("Sáng tạo, thẩm mỹ, đúng 3S và đối tượng", 2),
       ("Trình bày, đánh giá chéo có căn cứ; phân công rõ", 3)], accent=ACC, loai="Phiếu bài tập lớn")

# ======================================================== GIÁO ÁN
ga = giao_an(C / "bai-giang" / "Giao_an_Chuong_3.docx", 3, TEN_CHUONG[3],
    {"Kiến thức": ["Mô tả được cách tạo, chỉnh sửa, tích hợp nội dung số; quy định về bản quyền, giấy phép.",
                   "Nhận biết các vấn đề kỹ thuật thường gặp; nhu cầu và giải pháp công nghệ số; cách tự đánh giá năng lực số."],
     "Kỹ năng": ["Tạo, chỉnh sửa nội dung số ở định dạng khác nhau; tích hợp, tái tạo; ghi nguồn, dùng giấy phép đúng.",
                 "Xử lý sự cố kỹ thuật cơ bản; lựa chọn công cụ phù hợp nhu cầu."],
     "Năng lực tự chủ và trách nhiệm": ["Tôn trọng bản quyền; có ý thức đổi mới, sáng tạo và tự học suốt đời; chấp hành quy định về hình ảnh, thông tin của Ngành."]},
    ["Máy chiếu, " + FILE_HTML + "; máy GV có quyền mở Task Manager, Command Prompt để làm mẫu.",
     "Thông báo trước: tài khoản Canva miễn phí (nếu được phép) hoặc dùng PowerPoint; tai nghe, điện thoại quay video cho BTL 3.",
     "In 10 thẻ tình huống (TH 3.2) cho mỗi nhóm; đề kiểm tra định kỳ 1 (07_kiem-tra-thi).",
     "Phương án mất mạng: PowerPoint thay Canva; thư viện biểu tượng sẵn của Office (Insert → Icons, nếu phiên bản hỗ trợ) thay kho mở."],
    [("Giờ LT 1 (45 phút) – Mục 3.1", lt_rows(S, [
        (1, 2, "Ổn định lớp, kiểm tra bài cũ (quyền chia sẻ, CRAAP), giới thiệu chương", "Trả lời", "–"),
        (3, 6, "Nội dung số, ý tưởng, mục tiêu, đối tượng, chủ đề, kịch bản, nguyên tắc", "Chỉ ra nguyên tắc bị vi phạm", "–"),
        (7, 10, "Công cụ, quy trình sản xuất, tiêu chuẩn, phân phối, tích hợp – tái tạo", "Phân loại ví dụ", "–"),
        (11, 12, "Bản quyền, giấy phép CC, bảo hộ nội dung tự sáng tạo", "Xác định giấy phép phù hợp", "–"),
        (13, 13, "Kiểm tra nhanh", "Trả lời", "–")])),
     ("Giờ LT 2 (45 phút) – Mục 3.2", lt_rows(S, [
        (14, 17, "Cách tiếp cận sự cố; sự cố phần cứng, phần mềm, đường truyền (làm mẫu Task Manager, ping)", "Quan sát, trả lời tình huống", "–"),
        (18, 19, "Sự cố an toàn thông tin; nhận diện email giả mạo", "Tìm dấu hiệu giả mạo", "–"),
        (20, 21, "Nhu cầu, tiêu chí, ma trận chọn công cụ", "Đề xuất trọng số", "–"),
        (22, 23, "Sử dụng sáng tạo công nghệ số; tự đánh giá, SMART", "Sửa mục tiêu chưa SMART", "–"),
        (24, 25, "Câu hỏi nhanh, ghi nhớ, giao nhiệm vụ, thông báo KTĐK 1", "Trả lời", "–")])),
     ("TH 3.1 (120 phút) – Thiết kế infographic", moc(2, [
        (1, "Phát phiếu, chiếu 1 infographic tốt và 1 chưa tốt.", "Nhận xét.", "–"), (3, "Duyệt nhanh thông điệp từng HV.", "Lập kế hoạch nội dung.", "Kế hoạch"),
        (3, "Hướng dẫn đọc giấy phép.", "Tìm tài nguyên, điền bảng.", "Bảng tài nguyên"), (9, "Hỗ trợ thiết kế; nhắc chữ đọc được trên điện thoại.", "Thiết kế.", "Infographic"),
        (3, "Kiểm tra watermark, nguồn.", "Tái tạo, xuất tệp.", "PNG"), (1, "Nhận xét chung.", "Nộp.", "Tệp nộp")])),
     ("TH 3.2 (120 phút) – Xử lý sự cố, chọn công cụ", moc(2, [
        (5, "Làm mẫu, đi kiểm tra thao tác; không cho tắt dịch vụ hệ thống.", "Thao tác Task Manager, %temp%, Device Manager, ipconfig, ping.", "Ảnh, số liệu"),
        (6, "Phát thẻ; gợi mở thứ tự xử lý.", "Xử lý 4 thẻ.", "Bảng trả lời"), (4, "Hỏi căn cứ chấm.", "Lập ma trận.", "Ma trận"),
        (3, "Đọc mẫu, sửa 1–2 mục tiêu.", "Viết SMART.", "Mục tiêu"), (2, "Gọi 2 nhóm báo cáo thẻ an toàn thông tin.", "Báo cáo.", "–")])),
     ("BTL 3 (300 phút, có thể chia 2–3 buổi) – Sản phẩm truyền thông PCCC", moc(5, [
        (5, "Duyệt kế hoạch, kịch bản; nhắc quy định quay phim.", "Tiền kỳ, phân công.", "Kế hoạch, kịch bản"),
        (6, "Hỗ trợ thiết kế.", "Làm infographic.", "Infographic"), (9, "Hỗ trợ dựng video, phụ đề.", "Quay, dựng video.", "Video nháp"),
        (4, "Rà bản quyền từng nhóm.", "Hậu kỳ, xuất tệp.", "PNG, MP4"), (6, "Điều hành trình bày, chấm.", "Trình bày, đánh giá chéo.", "Phiếu chấm")])),
     ("Kiểm tra định kỳ 1 (120 phút)", moc(2, [
        (1, "Ổn định, phổ biến quy chế, phát đề.", "Nhận đề.", "–"), (5, "Coi kiểm tra phần trắc nghiệm (30 câu, Chương 1–3).", "Làm bài trắc nghiệm.", "Bài trắc nghiệm"),
        (11, "Coi kiểm tra phần thực hành.", "Làm bài thực hành.", "Tệp bài làm"), (1, "Thu bài, kiểm tra tên tệp.", "Nộp bài.", "–")]))],
    S,
    ["Đọc Chương 3 giáo trình (tr. 49–88), trả lời câu hỏi ôn tập 3, 4, 6, 7.", "Ôn Chương 1–3 chuẩn bị kiểm tra định kỳ 1.",
     "Chuẩn bị Chương 4: đọc trước nội dung về trí tuệ nhân tạo (tr. 89–100)."],
    ["Slide 21 dùng điểm giả định để minh họa ma trận.", "Thư mẫu ở slide 19 dùng tên miền .example (không tồn tại), không phải thư thật.",
     "BTL 3 có 5 giờ: đề xuất chia 2 buổi (3 giờ sản xuất + 2 giờ hậu kỳ, trình bày) " + "[CẦN GV XÁC NHẬN]."],
    file_html=FILE_HTML,
    danh_gia=["**Kiểm tra định kỳ 1 (hệ số 2)**: 120 phút cuối chương – 30 câu trắc nghiệm Chương 1–3 (30 phút) + bài thực hành (90 phút). Đề, đáp án: 07_kiem-tra-thi.",
              "Đánh giá TH 3.1, TH 3.2, BTL 3 theo tiêu chí trong phiếu; BTL 3 có đánh giá chéo giữa các nhóm."])
print("Ch3 – phút LT:", ga)

# ======================================================== ĐÁP ÁN GV
d = new_doc()
title(d, "ĐÁP ÁN VÀ HƯỚNG DẪN CHẤM – CHƯƠNG 3", "CHỈ DÀNH CHO GIÁO VIÊN – không phát cho học viên")
h(d, "TH 3.1 – lỗi hay gặp")
table(d, ["Lỗi", "Xử lý / trừ điểm"], [
    ["Quá nhiều chữ, chữ nhỏ không đọc được trên điện thoại", "Trừ tiêu chí 3; yêu cầu tối đa 5 khối, mỗi khối ≤ 15 từ."],
    ["Ảnh lấy từ công cụ tìm kiếm, giấy phép “Không rõ”", "Trừ tiêu chí 2; bắt thay bằng tài nguyên hợp lệ."],
    ["Sửa ảnh CC BY-ND", "Không hợp lệ – trừ tiêu chí 2."],
    ["Khuyến cáo sai (dội nước vào dầu cháy, đi thang máy khi cháy…)", "Tiêu chí 2 = 0 điểm; bắt sửa trước khi chấm tiếp."],
    ["Dùng ảnh hiện trường, nạn nhân, hình ảnh lực lượng", "Trừ tiêu chí 2; nhắc quy định."]], widths=[8, 9])
h(d, "TH 3.2 – đáp án thẻ tình huống")
DA_SC = {
    "1": ("Kiểm tra ổ cắm, công tắc bộ nguồn, dây nguồn; thử ổ cắm khác; báo kỹ thuật nếu vẫn không lên (nghi bộ nguồn).", "Ổn áp/UPS, không rút nguồn khi máy chạy."),
    "2": ("Đèn cam = màn hình không nhận tín hiệu: kiểm tra cáp, Input Source, cắm đúng cổng card đồ họa; thử màn hình khác.", "Cố định cáp, không kéo căng."),
    "3": ("Đổi sang cổng USB phía sau; thử chuột trên máy khác; Device Manager → Uninstall device → khởi động lại.", "Hạn chế cắm rút cổng trước."),
    "4": ("Ctrl + Shift + Esc, đóng tab/ứng dụng chiếm RAM; lưu bài, khởi động lại; xóa %temp%.", "Không mở quá nhiều chương trình nặng cùng lúc."),
    "5": ("Lưu vào thư mục có quyền ghi (Documents); Run as Administrator nếu được phép; báo kỹ thuật.", "Cài đặt đúng thư mục."),
    "6": ("Lỗi phía router/nhà mạng (cả 2 thiết bị): khởi động lại router; kiểm tra cáp WAN; báo quản lý ký túc xá/nhà mạng.", "Không tự cấu hình router chung."),
    "7": ("Website lỗi hoặc DNS: thử ping tên miền; xóa cache; flushdns; thử mạng 4G; có thể máy chủ bảo trì.", "–"),
    "8": ("Email giả mạo: tên miền lạ, khẩn cấp, đòi OTP, đuôi .pdf.exe. Không mở, không bấm; báo Phòng Đào tạo qua kênh chính thức; xóa.", "Bật lọc thư rác, kiểm tra người gửi."),
    "9": ("Tài khoản bị chiếm: đổi mật khẩu, đăng xuất mọi thiết bị, bật xác thực đa yếu tố, báo nền tảng; đăng thông báo cho bạn bè; trình báo nếu bị chiếm đoạt tài sản.", "Mật khẩu riêng cho từng tài khoản, MFA."),
    "10": ("Mã độc tống tiền: **ngắt mạng ngay**, không tắt/xóa/không trả tiền; báo bộ phận kỹ thuật, cấp trên; giữ nguyên hiện trường, nhật ký.", "Sao lưu 3-2-1, cập nhật, không mở tệp lạ."),
}
table(d, ["Thẻ", "Nhóm", "Xử lý đúng (theo thứ tự)", "Phòng ngừa"], [[a, nhom, DA_SC[a][0], DA_SC[a][1]] for a, _, _, nhom in SC], widths=[1.2, 2.8, 9, 4], size=10)
dp(d, "Ma trận chọn công cụ và SMART: không có đáp án duy nhất; chấm theo căn cứ chấm ở cột F và đủ 5 thành phần SMART.")
h(d, "BTL 3 – điều kiện loại")
bullets(d, ["Khuyến cáo sai về an toàn cháy nổ hoặc dàn dựng đốt lửa thật → không đạt, làm lại.", "Dùng hình ảnh, thông tin công tác hoặc quay người khác khi chưa đồng ý → không đạt phần đó.",
            "Video > 60 giây: trừ tiêu chí 1."])
h(d, "Câu hỏi nhanh")
bullets(d, ["Slide 13: C (Speed) · B · B · A.", "Slide 24: B · B · B (80%)."])
save(d, C / "dap-an-GV" / "Dap_an_Chuong_3.docx")
print("Xong chương 3")
