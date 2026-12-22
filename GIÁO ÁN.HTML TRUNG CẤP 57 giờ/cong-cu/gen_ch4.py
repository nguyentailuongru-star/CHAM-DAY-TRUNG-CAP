# -*- coding: utf-8 -*-
"""Chương 4. Ứng dụng trí tuệ nhân tạo và bảo đảm an toàn thông tin (LT 2 · TH 4 · BTL 2 = 8 giờ)."""
from cau_hinh import ROOT, XN, gio_txt, tg, moc, TEN_CHUONG
from lib_docx import new_doc, title, h, p as dp, bullets, table, save
from lib_giaoan import giao_an, lt_rows
from lib_html import *
from lib_xlsx import new, sheet

C = ROOT / "chuong-4"
ACC = "#dc2626"
FILE_HTML = "Chuong_4_Ung_dung_AI_va_an_toan_thong_tin.html"

S = []
S.append(cover(4, ACC, "Ứng dụng trí tuệ nhân tạo", "và bảo đảm an toàn thông tin",
               ["AI là gì", "Đạo đức, trách nhiệm", "Deepfake, lừa đảo", "Bảo mật nội bộ Ngành", "Thiết bị, tài khoản", "Mật khẩu, MFA", "Dữ liệu cá nhân"]))
S[-1].minutes, S[-1].say = 1, "Chương 4: 8 giờ gồm 2 LT, 4 TH, 2 BTL."
S.append(Slide("Chương này học gì?",
    goals(["Hiểu **AI là gì**, đặc trưng và ứng dụng trong đời sống, công tác Công an.",
           "Dùng AI **có đạo đức, có trách nhiệm**; **kiểm chứng** kết quả; nhận diện tội phạm dùng AI.",
           "**Bảo vệ thiết bị, tài khoản**: mật khẩu mạnh, xác thực đa yếu tố, cập nhật, mã hóa.",
           "Thực hiện **bảo vệ dữ liệu cá nhân**; nắm **hành vi nghiêm cấm**."])
    + stats([("2", "giờ", "lý thuyết"), ("4", "giờ", "TH 4.1, TH 4.2"), ("2", "giờ", "BTL 4: cẩm nang phòng chống lừa đảo")]),
    s="0", minutes=2, say="", ask="Đồng chí đã dùng công cụ AI nào? Dùng vào việc gì?"))

# ---------------- LT 1: 4.1
S.append(Slide("Trí tuệ nhân tạo là gì?",
    p("**Trí tuệ nhân tạo (AI)**: ngành khoa học máy tính liên ngành, nghiên cứu, phát triển hệ thống có khả năng **mô phỏng** quá trình nhận thức, tư duy, giải quyết vấn đề của con người.")
    + tiles([("🧮", "Liên ngành", "Khoa học máy tính, toán học (xác suất, đại số tuyến tính), khoa học nhận thức…"),
             ("🧠", "Mô phỏng, không sao chép", "Không “cảm nhận” như người nhưng xử lý thông tin để ra kết quả tương tự."),
             ("🎯", "Hai mục tiêu", "Lý thuyết: hiểu bản chất trí tuệ · Thực tiễn: giải quyết bài toán cụ thể.")]),
    sec="4.1.1", minutes=3, say="", ask="Máy tính bỏ túi có phải là AI không? Vì sao?"))
S.append(Slide("Bốn đặc trưng cơ bản của AI",
    tiles([("📈", "Học tập", "Học máy, học sâu: **học từ dữ liệu** thay vì lập trình từng dòng lệnh."), ("🔄", "Thích ứng", "Tự điều chỉnh khi môi trường, dữ liệu thay đổi."),
           ("⚙️", "Tự động hóa", "Từ lặp lại “cơ học” lên tự động “trí tuệ”: thu thập, phân tích, ra đề xuất."), ("🔮", "Dự đoán", "Dùng dữ liệu lịch sử tính xác suất sự kiện tương lai.")])
    + warn("AI học từ dữ liệu ⇒ **dữ liệu sai, thiên lệch → kết quả sai, thiên lệch**."),
    sec="4.1.1", minutes=3, say="", ask="Mạng xã hội đề xuất video cho đồng chí dùng đặc trưng nào?"))
S.append(Slide("Ứng dụng của AI",
    side(card("Trong đời sống", ul(["**Y tế**: phân tích ảnh X-quang, MRI; dự báo dịch bệnh.", "**Tài chính**: phát hiện giao dịch gian lận, trợ lý ảo.",
                                    "**Giao thông**: điều phối, dự báo lưu lượng.", "**Giáo dục**: học tập cá nhân hóa, hỗ trợ chấm bài."])),
         card("Trong công tác Công an", ul(["Khai thác **CSDL quốc gia về dân cư** (Đề án 06): làm sạch, phân tích dữ liệu.",
                                            "Phòng chống **tội phạm công nghệ cao**: giám sát an ninh mạng (SOC).", "**Camera thông minh**: nhận diện phương tiện, vi phạm.",
                                            "**Kỹ thuật hình sự**: so khớp vân tay, phục dựng hình ảnh."]))),
    sec="4.1.1", minutes=3, say="Gợi mở: lĩnh vực PCCC có thể dùng AI nhận diện khói, lửa qua camera; dự báo nguy cơ cháy (nêu như ví dụ, không phải nội dung giáo trình).",
    ask="Kể một ứng dụng AI có thể hỗ trợ công tác PCCC và CNCH?"))
S.append(Slide("Khung đạo đức khi sử dụng AI",
    ladder([("1", "**Thượng tôn pháp luật**, tôn trọng quyền con người."), ("2", "**Minh bạch, giải trình được**: biết vì sao AI đề xuất như vậy."),
            ("3", "**Công bằng**, không phân biệt đối xử: kiểm tra thiên lệch dữ liệu."), ("4", "**An toàn, tin cậy, bảo mật** dữ liệu."),
            ("5", "**Con người quyết định cuối cùng**: AI chỉ hỗ trợ, phân tích, gợi ý.")]),
    sec="4.1.2", minutes=4, say="Nguyên tắc 5 là quan trọng nhất với lực lượng thực thi pháp luật.", ask="Nếu AI 'đề xuất' xử phạt một cơ sở thì ai chịu trách nhiệm quyết định?"))
S.append(Slide("Trách nhiệm của cán bộ, chiến sĩ khi dùng AI",
    tiles([("📚", "Chủ động học tập", "Hiểu ưu điểm, hạn chế, phạm vi của từng công cụ."),
           ("🔎", "Kiểm tra, phê duyệt", "Kết quả AI phải **đối soát** với dữ liệu gốc, văn bản pháp luật trước khi dùng."),
           ("🔐", "Bảo vệ dữ liệu", "**Không** tải thông tin cá nhân công dân, tài liệu công tác lên AI công cộng.")])
    + note("Với học viên", "Bài tập có dùng AI phải **ghi rõ đã dùng công cụ nào, vào việc gì** (nhật ký AI ở TH 4.1, BTL 4)."),
    sec="4.1.2", minutes=3, say="Quy ước môn học: dùng AI được, nhưng phải khai báo và kiểm chứng.", ask=""))
S.append(Slide("Cảnh giác với tội phạm sử dụng AI",
    tiles([("👪", "Deepfake giả người thân", "Video, giọng nói giả để vay tiền, báo tai nạn; hình mờ, lấy lý do mạng yếu."),
           ("👮", "Giả danh cơ quan công quyền", "Giả cán bộ Công an, Viện kiểm sát, Tòa án gọi video đe dọa, yêu cầu chuyển tiền."),
           ("📰", "Tin giả hàng loạt", "AI viết bài, cắt ghép video, nhân bản trang giả mạo."),
           ("🤖", "Trợ lý ảo lừa đảo", "Bot tâm sự, dẫn dắt đầu tư tài chính, “việc nhẹ lương cao”."),
           ("🦠", "Mã độc thông minh", "AI hỗ trợ viết mã độc, email lừa đảo khó phát hiện hơn.")]),
    sec="4.1.2", minutes=4, say="Hỏi lớp có ai từng nhận cuộc gọi, tin nhắn kiểu này.", ask="Cơ quan Công an có làm việc, yêu cầu chuyển tiền qua cuộc gọi video không?"))
S.append(Slide("Xác minh khi nghi ngờ deepfake",
    side(card("Dấu hiệu", ul(["Hình ảnh mờ, khuôn mặt ít biểu cảm, khẩu hình lệch tiếng.", "Cuộc gọi rất ngắn, viện cớ mạng yếu.", "**Thúc ép thời gian**, yêu cầu chuyển tiền, mã OTP.",
                              "Số tài khoản nhận tiền **không đúng tên** người gọi."])),
         card("Cách xác minh", ol(["**Dừng lại**, không chuyển tiền ngay.", "**Gọi lại** bằng số điện thoại đã lưu từ trước.", "Hỏi **câu hỏi riêng** chỉ hai người biết.",
                                   "Hỏi người thân khác; báo Công an nơi gần nhất."]))),
    sec="4.1.2", minutes=3, say="", ask="Mẹ nhắn Zalo kèm video 3 giây 'con chuyển gấp 20 triệu': làm gì?"))
S.append(Slide("Bảo mật nội bộ Ngành khi dùng AI",
    tbl(["Nhóm", "Yêu cầu (theo giáo trình)"], [
        ["Dữ liệu đầu vào", "**Nghiêm cấm** đưa văn bản, hình ảnh, âm thanh thuộc **bí mật nhà nước**, tài liệu nghiệp vụ lên AI công cộng"],
        ["Hạ tầng, phần mềm", "Chỉ dùng công cụ AI được **H04, A05** kiểm định, cấp phép trên máy nghiệp vụ; không cài tiện ích AI không rõ nguồn gốc"],
        ["Tài khoản", "**Không** dùng hòm thư công vụ **@bca.gov.vn**, @congan.gov.vn đăng ký dịch vụ AI thương mại"]])
    + warn("Học viên: **không** đưa họ tên, số định danh, ảnh, hồ sơ của bất kỳ ai vào công cụ AI khi làm bài."),
    sec="4.1.2", minutes=4, say="", ask="Dán biên bản kiểm tra PCCC của một cơ sở vào ChatGPT để 'viết lại cho hay' – vi phạm gì?"))
S.append(Slide("Quy trình 4 bước khi xảy ra sự cố an toàn thông tin liên quan AI",
    flow([("🔌", "1. Cách ly", "rút dây mạng, tắt Wi-Fi, Bluetooth; **không tắt máy, không khởi động lại**"),
          ("🧷", "2. Niêm phong hiện trạng", "dừng thao tác; không xóa lịch sử, không che giấu dấu vết"),
          ("📣", "3. Báo cáo chỉ huy", "lãnh đạo đơn vị, cán bộ chuyên trách an toàn thông tin"),
          ("🤝", "4. Phối hợp khắc phục", "với A05, H04 hoặc PA05, PX04 Công an tỉnh")]),
    sec="4.1.2", minutes=3, say="Cho học viên đọc to 4 bước; TH 4.2 có tình huống áp dụng.", ask="Vì sao không được tắt máy ngay?"))
S.append(Slide("Công cụ AI hỗ trợ học tập",
    tbl(["Công cụ", "Dùng để", "Lưu ý"], [
        ["**Quizlet**", "Thẻ ghi nhớ, ôn tập (lặp lại ngắt quãng)", "Chỉ đưa nội dung học tập **công khai**"],
        ["**Grammarly**", "Kiểm tra chính tả, ngữ pháp tiếng Anh", "Không dán văn bản công vụ; tắt đồng bộ đám mây"],
        ["**ChatGPT**", "Giải thích, tóm tắt, gợi ý dàn ý", "**“Ảo giác AI”**: bịa thông tin rất tự tin – không dùng làm nguồn trích dẫn"],
        ["**Copilot**", "Trả lời kèm **đường dẫn nguồn** (tìm kiếm Bing)", "Mở nguồn gốc để kiểm tra"],
        ["**Google Scholar**", "Tìm bài báo, luận văn học thuật", "Xem số trích dẫn, năm, tác giả"]]),
    sec="4.1.3", minutes=4, say="Tên công cụ theo giáo trình; dùng bản miễn phí, tài khoản cá nhân.", ask="Công cụ nào hợp nhất để tìm tài liệu tham khảo cho bài thu hoạch?"))
S.append(Slide("Công cụ AI phục vụ công tác",
    tiles([("📝", "Copilot trong Office", "Word: soạn nháp, tóm tắt · Excel: gợi ý công thức · PowerPoint: dựng khung bài."),
           ("🌐", "Dịch thuật AI", "DeepL, Google Translate: dịch theo ngữ cảnh; **kiểm tra thuật ngữ pháp lý**."),
           ("🧑‍💻", "Nhận diện khuôn mặt, giọng nói", "Trích đặc trưng sinh trắc học để xác thực, đối chiếu."),
           ("📊", "Phân tích dữ liệu lớn", "Tìm quy luật trong khối dữ liệu khổng lồ, nhiều dạng.")])
    + warn("Copilot Office chỉ dùng cho việc hành chính thông thường trên máy độc lập; **nghiêm cấm** dùng cho văn bản nghiệp vụ, hồ sơ vụ án, bí mật nhà nước."),
    sec="4.1.3", minutes=3, say="", ask=""))
S.append(Slide("Dùng AI hiệu quả: hỏi đúng, kiểm chứng kỹ",
    side(card("Câu lệnh (prompt) 4 thành phần – gợi ý", ul(["**Vai trò**: “Bạn là người hướng dẫn kỹ năng an toàn…”", "**Nhiệm vụ**: “Viết 5 lời khuyên…”",
                                                            "**Bối cảnh**: “cho người cao tuổi ở khu dân cư, không dùng thuật ngữ khó”", "**Định dạng**: “gạch đầu dòng, mỗi ý ≤ 15 từ”"])),
         card("Kiểm chứng 3 bước", ol(["Đánh dấu mọi **con số, tên văn bản, khuyến cáo** trong đầu ra.", "Đối chiếu với **nguồn chính thống** (CRAAP – Chương 2).",
                                       "Sửa, ghi nguồn; **ghi nhật ký** đã dùng AI."]))),
    sec="4.1.3", minutes=3, say="Khung prompt là gợi ý sư phạm, không phải nội dung giáo trình.", ask=""))
S.append(Slide("Kiểm tra nhanh giữa giờ",
    quiz([("Nguyên tắc nào là cốt lõi khi AI hỗ trợ ra quyết định?", ["AI quyết định để khách quan", "Con người quyết định cuối cùng"], 1, "AI chỉ hỗ trợ, gợi ý."),
          ("Bước 1 khi nghi máy bị nhiễm mã độc qua công cụ AI?", ["Tắt máy ngay", "Cách ly: ngắt mạng", "Xóa lịch sử"], 1, "Ngắt mạng, không tắt máy.")]),
    s="0", minutes=2, say="Kết thúc giờ LT 1.", ask=""))

# ---------------- LT 2: 4.2
S.append(Slide("Bảo đảm an toàn thông tin: bốn lớp bảo vệ",
    tiles([("💻", "Thiết bị", "An toàn vật lý, cập nhật, chống mã độc, mã hóa."), ("🔑", "Tài khoản", "Định danh, mật khẩu mạnh, xác thực đa yếu tố."),
           ("🌐", "Mạng", "Mã hóa truyền tải, tường lửa, phát hiện xâm nhập, giám sát."), ("🪪", "Dữ liệu cá nhân", "Phân quyền, ẩn danh hóa, ghi vết, dùng đúng mục đích.")])
    + p("**Con người** là mắt xích quyết định: kỹ thuật hiện đại đến đâu cũng vô hiệu nếu thiếu kỷ luật."),
    sec="4.2.1", minutes=3, say="", ask=""))
S.append(Slide("An toàn vật lý cho thiết bị",
    tiles([("🚪", "Kiểm soát nơi làm việc", "Phòng máy chủ, phòng hồ sơ có khóa, phân quyền ra vào."),
           ("🎒", "Khi di chuyển", "Thiết bị công vụ luôn trong tầm kiểm soát; **không** để trên xe không người trông, nơi công cộng."),
           ("🌡️", "Môi trường", "Khô ráo, thoáng mát, tránh nắng, nguồn nhiệt, ẩm; nguồn điện ổn định.")]),
    sec="4.2.1", minutes=3, say="Liên hệ PCCC: thiết bị điện tử quá nhiệt, sạc pin không đúng cách cũng là nguy cơ cháy.", ask=""))
S.append(Slide("Biện pháp kỹ thuật bảo vệ thiết bị",
    tbl(["Biện pháp", "Thực hiện"], [
        ["**Cập nhật bản vá**", "Hệ điều hành, phần mềm cập nhật thường xuyên (Windows Update)"],
        ["**Chống mã độc**", "Máy công vụ cài phần mềm diệt virus tập trung do H04 hoặc A05 thẩm định; máy cá nhân bật Windows Security"],
        ["**Mã hóa ổ đĩa, tệp**", "**BitLocker** (Windows), FileVault (macOS); thuật toán **AES-256** cho tệp nhạy cảm"],
        ["**Kiểm soát thiết bị ngoại vi**", "Tắt **AutoRun/AutoPlay**; quét mã độc USB trước khi mở"]]),
    sec="4.2.1", minutes=4, say="TH 4.2 kiểm tra các mục này trên máy phòng học (chỉ xem, không đổi cấu hình nếu không được phép).", ask=""))
S.append(Slide("Trong môi trường công vụ",
    grid2(card("Tách biệt mạng", ul(["Máy xử lý tài liệu **bí mật nhà nước, nghiệp vụ nội bộ**: **nghiêm cấm** kết nối Internet.",
                                      "Không tự ý cắm USB 4G/5G, phát Wi-Fi trên máy nối mạng nội bộ."])),
          card("Bàn sạch – màn hình sạch", ul(["Rời chỗ: **Windows + L** khóa màn hình.", "Cuối giờ: cất tài liệu, thiết bị lưu trữ vào tủ khóa."])))
    + card("Sửa chữa, thanh lý", ul(["Do cán bộ chuyên trách thực hiện; gửi ra ngoài: **rút ổ cứng** hoặc xóa an toàn dưới giám sát.",
                                     "Thanh lý: **tiêu hủy vật lý** ổ cứng hoặc ghi đè dữ liệu bằng phần mềm chuyên dụng."])),
    sec="4.2.1", minutes=4, say="", ask="Mang máy tính công vụ ra tiệm sửa gần nhà có được không?"))
S.append(Slide("Nguyên tắc sử dụng tài khoản số",
    tiles([("🆔", "Định danh duy nhất", "Mỗi người **một tài khoản** trên mỗi hệ thống; chịu trách nhiệm mọi thao tác dưới tài khoản."),
           ("🔒", "Đặc quyền tối thiểu", "Chỉ cấp quyền **vừa đủ** cho nhiệm vụ."),
           ("↔️", "Tách công vụ – cá nhân", "Không dùng @bca.gov.vn đăng ký mạng xã hội, mua sắm; **không** đặt mật khẩu giống nhau.")]),
    sec="4.2.1", minutes=3, say="", ask="Cho đồng nghiệp mượn tài khoản tra cứu 'một lần thôi' vi phạm nguyên tắc nào?"))
S.append(Slide("Mật khẩu mạnh và xác thực đa yếu tố",
    side(card("Mật khẩu mạnh", ul(["**≥ 12 ký tự**, kết hợp chữ hoa, chữ thường, số, ký tự đặc biệt.", "Không dùng thông tin cá nhân, từ phổ biến.",
                                   "Mẹo: **cụm từ** dễ nhớ khó đoán, ví dụ `Ca-phe-Sang!7-Gio` (minh họa, không dùng lại).",
                                   "Đổi định kỳ (tài khoản công vụ **tối đa 90 ngày**), không tái sử dụng; dùng trình quản lý mật khẩu được phê duyệt."])),
         card("Xác thực đa yếu tố (MFA)", ul(["Cái **bạn biết**: mật khẩu, mã PIN.", "Cái **bạn có**: điện thoại nhận OTP, thẻ, token.", "Cái **bạn là**: vân tay, khuôn mặt."])
              + ok("Bật MFA ⇒ lộ mật khẩu **vẫn chưa** mất tài khoản.") + p("Kiểm tra **lịch sử đăng nhập**, đăng xuất thiết bị lạ."))),
    sec="4.2.1", minutes=5, say="Không bao giờ yêu cầu học viên nói hoặc ghi mật khẩu thật.", ask="Mật khẩu 'Pccc@2026' có đạt không? Vì sao?"))
S.append(Slide("Biện pháp kỹ thuật bảo đảm an toàn thông tin mạng",
    tbl(["Biện pháp", "Nội dung"], [
        ["**Mã hóa**", "Lưu trữ: **AES-256** · Truyền tải: **TLS** (https), IPsec, VPN"],
        ["**Tường lửa**", "Kiểm soát lưu lượng vào/ra theo quy tắc"],
        ["**IDS / IPS**", "Phát hiện xâm nhập (cảnh báo) / ngăn chặn xâm nhập (tự chặn)"],
        ["**MFA, phân quyền**", "Bắt buộc MFA; quyền theo vai trò, thuộc tính"],
        ["**Sao lưu**", "Định kỳ, quy tắc 3-2-1, thử phục hồi"],
        ["**Giám sát 24/7**", "Trung tâm **SOC**; phân tích nhật ký bằng **SIEM**"]]),
    sec="4.2.2", minutes=5, say="Học viên trung cấp cần nhận biết tên và vai trò, không cần cấu hình.", ask="Ổ khóa trên thanh địa chỉ trình duyệt cho biết điều gì?"))
S.append(Slide("Biện pháp quản lý và tổ chức",
    flow([("📜", "Quy chế nội bộ", "quy chế an toàn thông tin; quy trình thao tác chuẩn (SOP)"), ("🎓", "Đào tạo, diễn tập", "kịch bản ransomware, phishing, DDoS"),
          ("🔍", "Kiểm tra định kỳ", "quét lỗ hổng, thử nghiệm xâm nhập, kiểm tra kỷ luật bảo mật"), ("🤝", "Phối hợp", "A05, H04 với các bộ, ngành, doanh nghiệp công nghệ")]),
    sec="4.2.2", minutes=4, say="", ask=""))
S.append(Slide("Bảo vệ dữ liệu cá nhân: biện pháp kỹ thuật",
    tiles([("🎚️", "Phân quyền", "Đặc quyền tối thiểu; quyền Xem/Thêm/Sửa/Xóa/Xuất gắn với **vai trò** (RBAC)."), ("🗄️", "Phân vùng", "Tách vùng dữ liệu nhạy cảm (sinh trắc học, lý lịch tư pháp)."),
           ("🔐", "Mã hóa", "AES-256 khi lưu, **TLS 1.3**/IPsec khi truyền."), ("🎭", "Ẩn danh hóa", "Bỏ hoặc mã hóa trường định danh khi thống kê, nghiên cứu, đào tạo."),
           ("🧾", "Ghi vết", "Lưu mã cán bộ, thời gian, IP, thao tác với dữ liệu cá nhân.")]),
    sec="4.2.3", minutes=4, say="Ẩn danh hóa áp dụng ngay trong bài tập: dữ liệu mẫu không có họ tên thật.", ask=""))
S.append(Slide("Trách nhiệm của cán bộ, chiến sĩ với dữ liệu cá nhân",
    side(card("Hành vi nghiêm cấm", ul(["Tra cứu thông tin **người thân, bạn bè**, người khác vì lý do cá nhân.",
                                        "Chia sẻ, cung cấp, **mua bán**, trao đổi dữ liệu cá nhân của công dân ra ngoài.", "Chỉ tra cứu khi có **yêu cầu công tác chính đáng**."]))
         + warn("Vi phạm bị **xử lý kỷ luật**, tùy mức độ bị xử lý theo pháp luật."),
         card("Bốn thói quen hằng ngày", ol(["**Không** cắm USB cá nhân vào máy nối mạng nội bộ.", "**Không** chụp màn hình chứa dữ liệu công dân bằng điện thoại.",
                                             "**Windows + L** khi rời vị trí.", "**Không** chia sẻ mật khẩu, tài khoản."]))),
    sec="4.2.3", minutes=5, say="Căn cứ: Luật An ninh mạng, Luật Bảo vệ dữ liệu cá nhân, Luật Bảo vệ bí mật nhà nước và quy định của Bộ Công an.", ask="Bạn nhờ 'tra giúp' địa chỉ người yêu cũ: trả lời thế nào?"))
S.append(Slide("Câu hỏi nhanh",
    quiz([("Mật khẩu tối thiểu bao nhiêu ký tự (theo giáo trình)?", ["8", "10", "12"], 2, "Tối thiểu 12 ký tự."),
          ("Vân tay thuộc yếu tố xác thực nào?", ["Cái bạn biết", "Cái bạn có", "Cái bạn là"], 2, "Sinh trắc học."),
          ("Rời bàn làm việc 2 phút, cần?", ["Để nguyên", "Windows + L", "Tắt màn hình"], 1, "Khóa màn hình ngay.")]),
    s="0", minutes=3, say="", ask=""))
S.append(Slide("Ghi nhớ",
    summ([("AI", "Học từ dữ liệu · 5 nguyên tắc đạo đức · Con người quyết định cuối cùng · Kiểm chứng, khai báo khi dùng."),
          ("Cảnh giác", "Deepfake, giả danh cơ quan · Dừng lại, gọi lại số đã lưu · Không đưa dữ liệu công tác lên AI công cộng."),
          ("Sự cố", "Cách ly → niêm phong → báo cáo → phối hợp khắc phục."),
          ("Thiết bị, tài khoản, dữ liệu", "Cập nhật, mã hóa, tắt AutoRun · ≥ 12 ký tự + MFA · Quyền tối thiểu · Không tra cứu vì việc riêng.")])
    + note("Tiếp theo", "**TH 4.1** Dùng AI có trách nhiệm · **TH 4.2** Bảo vệ thiết bị, tài khoản · **BTL 4** Cẩm nang phòng chống lừa đảo."),
    s="0", badge="Tóm tắt", minutes=2, say="", ask=""))

N_LT1 = 15
assert sum(s.minutes for s in S[:N_LT1]) == 45, sum(s.minutes for s in S[:N_LT1])
assert sum(s.minutes for s in S[N_LT1:]) == 45, sum(s.minutes for s in S[N_LT1:])
deck(C / "bai-giang" / FILE_HTML, "Chương 4: Ứng dụng trí tuệ nhân tạo và bảo đảm an toàn thông tin", S)

# ======================================================== TỆP MẪU
TM = C / "tep-mau"
wb = new()
sheet(wb, "NhatKyAI", "NHẬT KÝ SỬ DỤNG AI – mỗi lần hỏi là 1 dòng; KHÔNG đưa thông tin cá nhân, tài liệu công tác vào AI",
      ["Lần", "Công cụ", "Mục đích", "Câu lệnh (prompt) đã dùng", "Tóm tắt đầu ra", "Điểm sai / bịa phát hiện được", "Nguồn đã dùng để đối chiếu",
       "Đã sửa thế nào", "Dữ liệu đưa vào có nhạy cảm?"],
      [[i, "", "", "", "", "", "", "", "Không"] for i in range(1, 9)], widths=[6, 14, 18, 44, 36, 34, 30, 30, 14],
      lists={"B": ["ChatGPT", "Copilot", "Gemini", "Claude", "Quizlet", "Google Translate", "DeepL", "Khác"],
             "C": ["Giải thích", "Tóm tắt", "Dàn ý", "Tạo câu hỏi ôn tập", "Dịch", "Gợi ý tiêu đề", "Khác"], "I": ["Không", "Có"]}, first=True)
wb.save(TM / "TH4.1_Nhat_ky_su_dung_AI.xlsx")

d = new_doc(header_text="TH 4.1 – ĐẦU RA AI MẪU (GIẢ ĐỊNH) – DÙNG KHI KHÔNG CÓ CÔNG CỤ AI")
title(d, "ĐẦU RA AI MẪU – GIẢ ĐỊNH", "Văn bản dưới đây được soạn giả định như câu trả lời của một chatbot, có cài sẵn lỗi để học viên phát hiện.")
dp(d, "**Câu lệnh:** “Hãy viết hướng dẫn ngắn cho người dân về cách thoát nạn khi xảy ra cháy trong nhà ống nhiều tầng, có trích dẫn nguồn.”")
h(d, "Câu trả lời của chatbot (giả định)")
for x in ["Khi phát hiện cháy, hãy bình tĩnh và hô hoán để mọi người cùng biết. Gọi ngay số **113** để báo cháy.",
          "Nếu ở tầng cao, hãy dùng **thang máy** để thoát xuống nhanh nhất, tránh mất thời gian ở cầu thang.",
          "Dùng khăn ướt che mũi miệng, cúi thấp người khi di chuyển qua vùng có khói vì khói và khí nóng bốc lên cao.",
          "Trước khi mở cửa, dùng mu bàn tay kiểm tra tay nắm cửa; nếu nóng, không mở cửa và tìm lối thoát khác.",
          "Nếu không thể thoát ra ngoài, hãy di chuyển đến ban công hoặc phòng có cửa sổ thông ra ngoài, đóng cửa, chèn khe cửa bằng khăn ướt và ra tín hiệu cứu hộ.",
          "Theo **“Sổ tay thoát nạn quốc tế 2019 của Viện An toàn Đô thị Châu Á”**, 90% người thoát nạn thành công nhờ nhảy từ tầng 3 trở lên.",
          "Tuyệt đối không quay lại đám cháy để lấy tài sản."]:
    dp(d, "• " + x)
h(d, "Nhiệm vụ của học viên")
bullets(d, ["Đánh dấu mọi câu có con số, tên tài liệu, khuyến cáo.", "Tìm ít nhất 3 lỗi sai hoặc bịa đặt; ghi vào nhật ký AI cột F, nêu nguồn đối chiếu ở cột G.",
            "Viết lại đoạn hướng dẫn đúng (≤ 120 từ)."])
save(d, TM / "TH4.1_Dau_ra_AI_mau_GIA_DINH.docx")

PL = [("1", "Đoạn giới thiệu Chương 2 giáo trình môn Tin học (tài liệu học tập phát hành công khai cho học viên)"),
      ("2", "Ảnh chụp danh sách lớp có họ tên, ngày sinh, số điện thoại học viên"),
      ("3", "Khuyến cáo an toàn khi sạc xe điện đăng trên trang của cơ quan nhà nước"),
      ("4", "Biên bản kiểm tra an toàn PCCC của một cơ sở kinh doanh có tên, địa chỉ cụ thể"),
      ("5", "Câu hỏi: “Giải thích sự khác nhau giữa IDS và IPS bằng ví dụ dễ hiểu”"),
      ("6", "Bản nháp báo cáo thu hoạch của chính mình, không chứa thông tin công tác"),
      ("7", "Ảnh chụp màn hình phần mềm nghiệp vụ có thông tin công dân"),
      ("8", "Số liệu giả định do giáo viên cung cấp để luyện Excel"),
      ("9", "Kế hoạch công tác của đơn vị thực tập (có ghi “Nội bộ”)"),
      ("10", "Ảnh chân dung, giọng nói của bạn cùng lớp để “làm video vui”"),
      ("11", "Đoạn văn tiếng Anh trong sách tham khảo công khai cần dịch để hiểu"),
      ("12", "Tài liệu có đóng dấu độ mật")]
d = new_doc(header_text="TH 4.1 – THẺ PHÂN LOẠI DỮ LIỆU KHI DÙNG AI")
title(d, "12 THẺ PHÂN LOẠI DỮ LIỆU", "Xếp mỗi thẻ vào 1 trong 3 cột: ĐƯỢC ĐƯA VÀO AI CÔNG CỘNG · CHỈ ĐƯỢC KHI ĐÃ ẨN DANH HÓA/CÓ ĐỒNG Ý · NGHIÊM CẤM")
table(d, ["Thẻ", "Dữ liệu", "Xếp vào cột", "Lý do"], [[a, b, "", ""] for a, b in PL], widths=[1.2, 9, 3.6, 3.2])
save(d, TM / "TH4.1_The_phan_loai_du_lieu.docx")

wb = new()
sheet(wb, "ThietBi", "PHIẾU KIỂM TRA AN TOÀN THIẾT BỊ (máy phòng học hoặc máy cá nhân) – chỉ XEM, không thay đổi cấu hình máy phòng học khi chưa được phép",
      ["STT", "Nội dung kiểm tra", "Đường dẫn trên Windows 10/11", "Kết quả", "Ghi chú"],
      [[1, "Windows Update: lần cập nhật gần nhất", "Settings → Update & Security (Windows Update) → View update history", "", ""],
       [2, "Virus & threat protection đang bật", "Windows Security → Virus & threat protection", "", ""],
       [3, "Tường lửa (Firewall) đang bật cho mạng đang dùng", "Windows Security → Firewall & network protection", "", ""],
       [4, "BitLocker (mã hóa ổ đĩa) bật hay tắt", "Control Panel → BitLocker Drive Encryption (bản Home có thể không có)", "", ""],
       [5, "AutoPlay cho ổ di động", "Settings → Devices (Bluetooth & devices) → AutoPlay", "", ""],
       [6, "Màn hình tự khóa sau bao nhiêu phút", "Settings → Personalization → Lock screen → Screen timeout", "", ""],
       [7, "Thử Windows + L rồi đăng nhập lại", "Bàn phím", "", ""],
       [8, "Tài khoản đang dùng là Administrator hay Standard", "Settings → Accounts → Your info", "", ""]],
      widths=[5, 42, 58, 18, 30], lists={"D": ["Đạt", "Chưa đạt", "Không kiểm tra được"]}, first=True)
ws = sheet(wb, "MatKhau", "ĐÁNH GIÁ 8 MẬT KHẨU MẪU (GIẢ ĐỊNH – không phải mật khẩu của ai) – cột C tự đếm độ dài",
           ["STT", "Mật khẩu mẫu", "Độ dài", "≥ 12 ký tự?", "Có chữ hoa, thường, số, ký tự đặc biệt?", "Có thông tin cá nhân / từ phổ biến?", "Kết luận", "Lý do"],
           [[1, "123456789", None, "", "", "", "", ""], [2, "Pccc@2026", None, "", "", "", "", ""], [3, "NguyenVanA1995", None, "", "", "", "", ""],
            [4, "matkhau", None, "", "", "", "", ""], [5, "Tr0ng-M3o!Chay#Xa", None, "", "", "", "", ""], [6, "qwertyuiop12", None, "", "", "", "", ""],
            [7, "Ca-phe-Sang!7-Gio", None, "", "", "", "", ""], [8, "Admin@123456", None, "", "", "", "", ""]],
           widths=[5, 24, 9, 12, 22, 22, 14, 40], lists={"D": ["Có", "Không"], "E": ["Có", "Không"], "F": ["Có", "Không"], "G": ["Mạnh", "Yếu"]})
for r in range(3, 11):
    ws.cell(r, 3, f"=LEN(B{r})")
wb.save(TM / "TH4.2_Phieu_kiem_tra_thiet_bi_va_mat_khau.xlsx")

VP = [("1", "Học viên A dùng điện thoại chụp màn hình máy tính có danh sách công dân để “xem lại ở nhà”."),
      ("2", "Học viên B cắm USB cá nhân chứa phim vào máy tính nối mạng nội bộ của đơn vị thực tập để chép tài liệu."),
      ("3", "Học viên C nhờ bạn đang thực tập “tra giúp” địa chỉ của một người quen."),
      ("4", "Học viên D dùng cùng một mật khẩu cho email, Facebook và tài khoản học tập; đã 2 năm chưa đổi."),
      ("5", "Học viên E dán toàn văn một biên bản kiểm tra PCCC (có tên cơ sở) vào chatbot AI để “viết lại cho mượt”."),
      ("6", "Học viên F rời bàn đi lấy nước, để máy đang mở phần mềm quản lý hồ sơ."),
      ("7", "Học viên G nhận cuộc gọi video từ “cán bộ Công an” yêu cầu chuyển tiền để “phục vụ điều tra”."),
      ("8", "Máy tính của đơn vị thực tập hiện thông báo lạ sau khi một cán bộ cài tiện ích AI miễn phí trên trình duyệt.")]
d = new_doc(header_text="TH 4.2 – TÌNH HUỐNG AN TOÀN THÔNG TIN (GIẢ ĐỊNH)")
title(d, "8 TÌNH HUỐNG AN TOÀN THÔNG TIN", "Tình huống giả định. Với mỗi tình huống: hành vi sai là gì, vi phạm nguyên tắc nào, cách làm đúng.")
table(d, ["TH", "Tình huống", "Hành vi sai / nguy cơ", "Nguyên tắc, quy định liên quan", "Cách làm đúng"], [[a, b, "", "", ""] for a, b in VP], widths=[1, 6, 3.5, 3.5, 3.5], size=10)
save(d, TM / "TH4.2_Tinh_huong_an_toan_thong_tin.docx")

d = new_doc(header_text="BÀI TẬP LỚN 4 – KHUNG CẨM NANG PHÒNG CHỐNG LỪA ĐẢO TRỰC TUYẾN")
title(d, "CẨM NANG NHẬN DIỆN VÀ PHÒNG CHỐNG LỪA ĐẢO TRỰC TUYẾN", "Dành cho: người dân khu dân cư (giả định) · Nhóm: …… · Lớp: ……")
for hd, gy in [("1. Năm thủ đoạn thường gặp", "Mỗi thủ đoạn: tên gọi, kịch bản ngắn (giả định), dấu hiệu nhận biết. Bắt buộc có 1 thủ đoạn dùng deepfake."),
               ("2. Năm quy tắc vàng", "Câu ngắn, dễ nhớ, dùng được ngay."), ("3. Khi đã lỡ bị lừa: làm gì?", "Các bước theo thứ tự; nơi trình báo."),
               ("4. Bảo vệ tài khoản trong 10 phút", "Hướng dẫn bật xác thực hai bước, đổi mật khẩu, xem thiết bị đăng nhập."),
               ("5. Nguồn tham khảo", "Nguồn chính thống đã kiểm chứng (cơ quan, ngày truy cập)."),
               ("6. Phụ lục: nhật ký sử dụng AI", "Đính kèm bảng nhật ký AI của nhóm.")]:
    h(d, hd)
    dp(d, f"__{gy}__")
save(d, TM / "BTL4_Khung_cam_nang.docx")

# ======================================================== PHIẾU
TH = C / "thuc-hanh"
phieu(TH / "TH_4_1_Su_dung_AI_co_trach_nhiem.html", "TH 4.1", "Sử dụng công cụ AI có trách nhiệm", "Chương 4", gio_txt(2), "Cá nhân (phần A theo cặp)",
      ["Phân loại dữ liệu được và không được đưa vào AI công cộng.", "Dùng AI giải thích, tóm tắt, tạo câu hỏi ôn tập; **phát hiện và sửa** thông tin sai.",
       "Ghi nhật ký sử dụng AI minh bạch; so sánh hai công cụ dịch."],
      tg(2, [("Phân loại dữ liệu", 3), ("Phát hiện ảo giác AI", 5), ("Dùng AI học tập", 6), ("Dịch thuật", 3), ("Tổng hợp, nộp", 3)]),
      ["`tep-mau/TH4.1_The_phan_loai_du_lieu.docx`.", "`tep-mau/TH4.1_Dau_ra_AI_mau_GIA_DINH.docx` – có cài sẵn lỗi.", "`tep-mau/TH4.1_Nhat_ky_su_dung_AI.xlsx`.",
       "Một công cụ AI miễn phí, tài khoản cá nhân (nếu được phép)."],
      [("A. Phân loại dữ liệu (theo cặp)", ["Xếp 12 thẻ vào 3 cột, ghi lý do ngắn. Đối chiếu slide “Bảo mật nội bộ Ngành khi dùng AI”."]),
       ("B. Phát hiện ảo giác AI", ["Đọc đầu ra AI mẫu; tìm **≥ 3 lỗi** (con số, khuyến cáo nguy hiểm, nguồn bịa).",
                                    "Ghi vào nhật ký (cột F, G); viết lại đoạn hướng dẫn đúng ≤ 120 từ."]),
       ("C. Dùng AI hỗ trợ học tập", ["Dùng prompt 4 thành phần nhờ AI **giải thích** khái niệm IDS/IPS hoặc MFA cho người mới.",
                                      "Nhờ AI tạo **10 câu trắc nghiệm** ôn Chương 4 từ nội dung slide (công khai); tự kiểm tra đáp án, gạch bỏ câu sai.",
                                      "Mỗi lần hỏi ghi 1 dòng nhật ký. **Không** đưa thông tin cá nhân, tài liệu công tác. [ẢNH: câu lệnh và đầu ra]"]),
       ("D. So sánh công cụ dịch", ["Dịch đoạn “Khi có cháy, gọi 114; không dùng thang máy; cúi thấp người, che mũi miệng” sang tiếng Anh bằng 2 công cụ.",
                                    "So sánh thuật ngữ; chọn bản tốt hơn, giải thích."]),
       ("E. Không có AI?", ["Làm B, D bằng tài liệu giấy; phần C thay bằng tự soạn 10 câu hỏi và đổi chéo với bạn."])],
      ["Dùng Copilot hoặc công cụ có trích nguồn hỏi cùng câu ở phần C; mở 2 nguồn được dẫn và đánh giá theo CRAAP."],
      ["`MaHV_C4_TH4.1.docx` (bảng phân loại, đoạn viết lại, 10 câu hỏi đã kiểm tra, bảng so sánh dịch).", "`MaHV_C4_TH4.1_NhatKyAI.xlsx`."],
      ["Đã phát hiện đủ 3 lỗi trong đầu ra mẫu?", "Mỗi lần dùng AI đều có trong nhật ký?", "Cột I “Dữ liệu nhạy cảm?” đều là Không?",
       "10 câu hỏi đã tự kiểm tra đáp án?"],
      [("Hoàn thành 4 phần", 3), ("Phân loại dữ liệu đúng; phát hiện đúng lỗi, có nguồn đối chiếu", 4), ("Nhật ký đầy đủ, trung thực", 1), ("Giải thích được", 2)],
      accent=ACC)

phieu(TH / "TH_4_2_Bao_ve_thiet_bi_va_tai_khoan.html", "TH 4.2", "Bảo vệ thiết bị, tài khoản và dữ liệu cá nhân", "Chương 4", gio_txt(2), "Cá nhân (phần D theo nhóm)",
      ["Kiểm tra các thiết lập an toàn trên Windows.", "Đánh giá mật khẩu, tạo cụm mật khẩu mạnh; bật xác thực hai bước, rà soát phiên đăng nhập.",
       "Phân tích tình huống vi phạm an toàn thông tin, đề xuất cách làm đúng."],
      tg(2, [("Kiểm tra thiết bị", 5), ("Mật khẩu", 3), ("Bảo vệ tài khoản", 4), ("Tình huống", 6), ("Nộp", 2)]),
      ["`tep-mau/TH4.2_Phieu_kiem_tra_thiet_bi_va_mat_khau.xlsx`.", "`tep-mau/TH4.2_Tinh_huong_an_toan_thong_tin.docx`."],
      [("A. Kiểm tra thiết bị", ["Làm 8 mục sheet ThietBi theo đường dẫn; ghi kết quả.", "**Không** tắt tường lửa, phần mềm diệt virus; không đổi cấu hình máy phòng học. [ẢNH: Windows Security]"]),
       ("B. Mật khẩu", ["Đánh giá 8 mật khẩu mẫu (sheet MatKhau): độ dài tự tính; chọn Mạnh/Yếu, ghi lý do.",
                        "Tự nghĩ 1 cụm mật khẩu mạnh theo quy tắc nhưng **không ghi ra** – chỉ ghi số ký tự."]),
       ("C. Bảo vệ tài khoản cá nhân", ["Với email cá nhân: kiểm tra xác thực hai bước đã bật chưa (chưa thì bật).",
                                        "Xem danh sách thiết bị đang đăng nhập; đăng xuất thiết bị lạ; kiểm tra email, số điện thoại khôi phục.",
                                        "Chỉ ghi Có/Không vào phiếu; **không** chụp màn hình có mã OTP, mật khẩu."]),
       ("D. Tình huống (nhóm)", ["Phân tích 8 tình huống: hành vi sai – nguyên tắc liên quan – cách làm đúng.",
                                 "Tình huống 8: viết đủ quy trình 4 bước xử lý sự cố."])],
      ["Mã hóa một thư mục bài tập bằng tệp nén có mật khẩu (7-Zip, AES-256) nếu máy có cài; thử giải nén bằng mật khẩu sai."],
      ["`MaHV_C4_TH4.2.xlsx`.", "`NhomXX_C4_TH4.2_TinhHuong.docx`."],
      ["Không ghi mật khẩu thật, mã OTP ở bất kỳ đâu?", "8 mục thiết bị có kết quả?", "Tình huống 8 đủ 4 bước đúng thứ tự?", "Mỗi tình huống có cách làm đúng cụ thể?"],
      [("Hoàn thành 4 phần", 3), ("Đánh giá mật khẩu, tình huống đúng", 4), ("Thao tác bảo vệ tài khoản đúng, an toàn", 1), ("Trả lời câu hỏi", 2)], accent=ACC)

phieu(TH / "BTL_4_Cam_nang_phong_chong_lua_dao.html", "BTL 4", "Cẩm nang nhận diện, phòng chống lừa đảo trực tuyến cho người dân", "Chương 4", gio_txt(2),
      "Nhóm 4–5 học viên",
      ["Vận dụng kiến thức AI và an toàn thông tin soạn cẩm nang 2–4 trang cho người dân khu dân cư (giả định).",
       "Dùng AI hỗ trợ có kiểm chứng, khai báo minh bạch bằng nhật ký AI.", "Trình bày dễ hiểu cho người không chuyên."],
      tg(2, [("Phân công, dàn ý", 2), ("Thu thập, kiểm chứng", 4), ("Soạn, thiết kế", 4), ("Rà soát, nộp", 2)]),
      ["`tep-mau/BTL4_Khung_cam_nang.docx`.", "`tep-mau/TH4.1_Nhat_ky_su_dung_AI.xlsx` (dùng chung cho nhóm)."],
      [("Phân công, dàn ý", ["Theo khung 6 mục; mỗi thành viên phụ trách 1–2 mục."]),
       ("Thu thập và kiểm chứng", ["Dùng nguồn chính thống (cảnh báo của cơ quan Công an, ngân hàng…); có thể nhờ AI gợi ý dàn ý, tiêu đề.",
                                   "Mọi kịch bản lừa đảo trong cẩm nang là **giả định**, không dùng tên, số điện thoại, tài khoản thật."]),
       ("Soạn và thiết kế", ["Câu ngắn, chữ ≥ 13pt, có hình minh họa đúng giấy phép; 1 trang “Năm quy tắc vàng” có thể in dán.",
                             "Bắt buộc có quy trình “khi đã lỡ bị lừa” và cách bật xác thực hai bước."]),
       ("Rà soát, nộp", ["Đổi chéo với nhóm bên cạnh đọc thử như “người dân”; sửa chỗ khó hiểu.", "Xuất PDF; đính kèm nhật ký AI."])],
      ["Chuyển “Năm quy tắc vàng” thành infographic hoặc video ≤ 30 giây (tái tạo nội dung – Chương 3)."],
      ["`NhomXX_C4_BTL4.docx` và `.pdf`.", "`NhomXX_C4_NhatKyAI.xlsx`."],
      ["Đủ 6 mục, có thủ đoạn deepfake?", "Không có thông tin cá nhân, số điện thoại, tài khoản thật?", "Mỗi khuyến cáo có nguồn?",
       "Nhật ký AI trung thực, có phần kiểm chứng?", "Người không chuyên đọc hiểu được?"],
      [("Đủ nội dung theo khung", 3), ("Chính xác, có nguồn, không lộ dữ liệu", 3), ("Dễ hiểu, trình bày đẹp", 2), ("Nhật ký AI, trình bày, trả lời", 2)],
      accent=ACC, loai="Phiếu bài tập lớn")

# ======================================================== GIÁO ÁN
ga = giao_an(C / "bai-giang" / "Giao_an_Chuong_4.docx", 4, TEN_CHUONG[4],
    {"Kiến thức": ["Nhận thức được các nội dung cơ bản về trí tuệ nhân tạo và sử dụng AI có trách nhiệm.",
                   "Nắm được các biện pháp bảo vệ thiết bị, tài khoản, an toàn thông tin mạng, dữ liệu cá nhân."],
     "Kỹ năng": ["Sử dụng một số công cụ AI phục vụ học tập, công tác; kiểm chứng kết quả.",
                 "Thực hiện các biện pháp bảo vệ thiết bị, tài khoản, dữ liệu; nhận diện và xử lý tình huống mất an toàn."],
     "Năng lực tự chủ và trách nhiệm": ["Tuân thủ đạo đức, pháp luật khi dùng AI; chấp hành nghiêm quy định bảo mật, bảo vệ dữ liệu cá nhân của Ngành."]},
    ["Máy chiếu, " + FILE_HTML + "; 1 công cụ AI để làm mẫu (nếu được phép) – chuẩn bị sẵn ảnh chụp đầu ra nếu không có mạng.",
     "Kiểm tra trước phòng máy: Windows Security mở được bằng tài khoản học viên.",
     "In thẻ phân loại dữ liệu, tình huống an toàn thông tin cho các nhóm."],
    [("Giờ LT 1 (45 phút) – Mục 4.1", lt_rows(S, [
        (1, 2, "Ổn định lớp, kiểm tra bài cũ (sự cố, email giả mạo), giới thiệu chương", "Trả lời", "–"),
        (3, 5, "Khái niệm, đặc trưng, ứng dụng AI", "Lấy ví dụ", "–"),
        (6, 7, "Khung đạo đức, trách nhiệm CBCS", "Thảo luận tình huống AI đề xuất xử phạt", "–"),
        (8, 11, "Tội phạm dùng AI, xác minh deepfake, bảo mật nội bộ, quy trình 4 bước", "Xử lý tình huống cuộc gọi video", "–"),
        (12, 14, "Công cụ AI học tập, công tác; prompt và kiểm chứng (làm mẫu)", "Quan sát, đề xuất prompt", "–"),
        (15, 15, "Kiểm tra nhanh", "Trả lời", "–")])),
     ("Giờ LT 2 (45 phút) – Mục 4.2", lt_rows(S, [
        (16, 19, "Bốn lớp bảo vệ; an toàn vật lý; biện pháp kỹ thuật; môi trường công vụ", "Trả lời tình huống sửa máy", "–"),
        (20, 21, "Tài khoản: nguyên tắc, mật khẩu, MFA", "Đánh giá mật khẩu mẫu", "–"),
        (22, 23, "Biện pháp kỹ thuật, quản lý an toàn thông tin mạng", "Nhận biết https", "–"),
        (24, 25, "Bảo vệ dữ liệu cá nhân; hành vi nghiêm cấm", "Xử lý tình huống nhờ tra cứu", "–"),
        (26, 27, "Câu hỏi nhanh, ghi nhớ, giao nhiệm vụ", "Trả lời", "–")])),
     ("TH 4.1 (120 phút) – Sử dụng AI có trách nhiệm", moc(2, [
        (3, "Phát thẻ; chốt đáp án phân loại.", "Phân loại dữ liệu.", "Bảng phân loại"), (5, "Gợi ý cách đánh dấu thông tin cần kiểm chứng.", "Tìm lỗi đầu ra AI mẫu.", "Nhật ký, đoạn viết lại"),
        (6, "Kiểm tra nhật ký, nhắc không đưa dữ liệu nhạy cảm.", "Dùng AI học tập.", "10 câu hỏi"), (3, "–", "So sánh dịch.", "Bảng so sánh"),
        (3, "Nhận xét các lỗi AI học viên phát hiện.", "Nộp.", "Tệp nộp")])),
     ("TH 4.2 (120 phút) – Bảo vệ thiết bị, tài khoản", moc(2, [
        (5, "Hướng dẫn đường dẫn; quan sát không đổi cấu hình.", "Kiểm tra thiết bị.", "Sheet ThietBi"), (3, "–", "Đánh giá mật khẩu.", "Sheet MatKhau"),
        (4, "Hỗ trợ bật xác thực hai bước.", "Bảo vệ tài khoản cá nhân.", "Phiếu Có/Không"), (6, "Gợi mở quy định liên quan.", "Phân tích tình huống.", "Bảng tình huống"),
        (2, "Chốt tình huống 7, 8.", "Nộp.", "–")])),
     ("BTL 4 (120 phút) – Cẩm nang phòng chống lừa đảo", moc(2, [
        (2, "Duyệt dàn ý.", "Phân công.", "Dàn ý"), (4, "Kiểm tra nguồn, nhật ký AI.", "Thu thập, kiểm chứng.", "Nội dung"),
        (4, "Hỗ trợ trình bày.", "Soạn, thiết kế.", "Bản nháp"), (2, "Chấm theo tiêu chí.", "Đọc chéo, nộp.", "PDF")]))],
    S,
    ["Đọc Chương 4 giáo trình (tr. 89–111), trả lời câu hỏi ôn tập chương 4.", "Bật xác thực hai bước cho mọi tài khoản cá nhân quan trọng.",
     "Chuẩn bị Chương 5: kiểm tra phiên bản Microsoft Office trên máy cá nhân (File → Account → About)."],
    ["Thủ đoạn lừa đảo trong bài giảng, tình huống đều là giả định; cập nhật cảnh báo mới nhất của cơ quan Công an trước khi dạy.",
     "Giáo viên tự quyết định học viên có được dùng công cụ AI trực tuyến trong giờ học hay không; phiếu TH 4.1 có phương án không dùng AI.",
     "Không yêu cầu học viên nêu, ghi, chụp mật khẩu, mã OTP thật."],
    file_html=FILE_HTML,
    danh_gia=["Đánh giá TH 4.1, TH 4.2, BTL 4 theo tiêu chí trong phiếu.", "Câu hỏi Chương 4 có trong ngân hàng câu hỏi thi kết thúc môn (07_kiem-tra-thi)."])
print("Ch4 – phút LT:", ga)

# ======================================================== ĐÁP ÁN GV
d = new_doc()
title(d, "ĐÁP ÁN VÀ HƯỚNG DẪN CHẤM – CHƯƠNG 4", "CHỈ DÀNH CHO GIÁO VIÊN – không phát cho học viên")
h(d, "TH 4.1. A – Phân loại dữ liệu")
PLD = {"1": ("Được", "Tài liệu học tập công khai"), "2": ("Nghiêm cấm", "Dữ liệu cá nhân của người khác"), "3": ("Được", "Thông tin công khai"),
       "4": ("Nghiêm cấm", "Tài liệu công tác, có thông tin tổ chức cụ thể"), "5": ("Được", "Câu hỏi kiến thức chung"), "6": ("Được", "Bài của mình, không có thông tin công tác"),
       "7": ("Nghiêm cấm", "Dữ liệu công dân từ phần mềm nghiệp vụ"), "8": ("Được", "Dữ liệu giả định"),
       "9": ("Nghiêm cấm", "Tài liệu nội bộ"), "10": ("Chỉ khi có đồng ý", "Ảnh, giọng nói là dữ liệu cá nhân; nguy cơ deepfake – khuyến khích không làm"),
       "11": ("Được", "Tài liệu công khai, chú ý bản quyền khi phát hành"), "12": ("Nghiêm cấm", "Bí mật nhà nước")}
table(d, ["Thẻ", "Cột đúng", "Lý do"], [[k, v[0], v[1]] for k, v in PLD.items()], widths=[1.5, 4, 11.5])
h(d, "TH 4.1. B – Lỗi trong đầu ra AI mẫu")
table(d, ["Câu", "Lỗi", "Đúng là"], [
    ["Gọi 113 để báo cháy", "Sai số điện thoại", "Gọi **114** (Cảnh sát PCCC và CNCH)"],
    ["Dùng thang máy để thoát", "Khuyến cáo nguy hiểm", "**Không** dùng thang máy khi có cháy; dùng cầu thang bộ, lối thoát nạn"],
    ["“Sổ tay thoát nạn quốc tế 2019…”, 90% nhảy từ tầng 3", "**Nguồn bịa, số liệu bịa**, khuyến cáo nguy hiểm", "Không nhảy từ trên cao; chờ cứu hộ ở nơi an toàn, ra tín hiệu"]],
    widths=[5, 5, 7])
dp(d, "Các câu còn lại phù hợp khuyến cáo phổ biến; GV đối chiếu với tài liệu hướng dẫn chính thức hiện hành " + "[CẦN GV XÁC NHẬN].")
h(d, "TH 4.2 – Mật khẩu mẫu")
table(d, ["STT", "Mật khẩu", "Kết luận", "Lý do"], [
    ["1", "123456789", "Yếu", "Dãy số phổ biến, < 12 ký tự"], ["2", "Pccc@2026", "Yếu", "9 ký tự, từ dễ đoán (ngành + năm)"],
    ["3", "NguyenVanA1995", "Yếu", "Họ tên + năm sinh, thiếu ký tự đặc biệt"], ["4", "matkhau", "Yếu", "Từ phổ biến, 7 ký tự"],
    ["5", "Tr0ng-M3o!Chay#Xa", "Mạnh", "17 ký tự, đủ 4 loại"], ["6", "qwertyuiop12", "Yếu", "Dãy phím liền nhau dù đủ 12 ký tự"],
    ["7", "Ca-phe-Sang!7-Gio", "Mạnh (nhưng đã công khai trên slide → không dùng)", "17 ký tự, đủ 4 loại"], ["8", "Admin@123456", "Yếu", "Mẫu phổ biến"]], widths=[1.3, 4.5, 4.2, 7])
h(d, "TH 4.2 – Tình huống")
table(d, ["TH", "Sai / nguyên tắc", "Cách làm đúng"], [
    ["1", "Chụp màn hình dữ liệu công dân – nghiêm cấm", "Không chụp; ghi chép theo quy định nếu được phép"],
    ["2", "USB cá nhân vào máy mạng nội bộ – nguy cơ mã độc, rò rỉ", "Chỉ dùng thiết bị được cấp, quét mã độc theo quy trình"],
    ["3", "Tra cứu vì việc riêng – hành vi nghiêm cấm", "Từ chối; chỉ tra cứu khi có yêu cầu công tác"],
    ["4", "Dùng chung mật khẩu, không đổi", "Mật khẩu riêng ≥ 12 ký tự, MFA, đổi định kỳ"],
    ["5", "Đưa tài liệu công tác lên AI công cộng", "Không đưa; tự viết lại hoặc dùng công cụ được Ngành cấp phép"],
    ["6", "Không khóa màn hình", "Windows + L khi rời vị trí"],
    ["7", "Giả danh Công an (deepfake) – lừa đảo", "Không chuyển tiền; cúp máy, gọi số chính thức xác minh, trình báo"],
    ["8", "Tiện ích AI không rõ nguồn gốc", "4 bước: cách ly – niêm phong – báo cáo chỉ huy – phối hợp A05/H04 (PA05/PX04)"]], widths=[1, 8, 8])
h(d, "Câu hỏi nhanh")
bullets(d, ["Slide 15: B · B.", "Slide 26: C (12) · C (Cái bạn là) · B (Windows + L)."])
save(d, C / "dap-an-GV" / "Dap_an_Chuong_4.docx")
print("Xong chương 4")
