# -*- coding: utf-8 -*-
"""Chương 1. Nhận thức chung về năng lực số và chuyển đổi số (LT 1 · TH 3 · BTL 2 = 6 giờ)."""
from docx import Document

from cau_hinh import ROOT, XN, gio_txt, tg, moc, TEN_CHUONG
from lib_docx import new_doc, title, h, p as dp, bullets, table, save
from lib_giaoan import giao_an, lt_rows
from lib_html import *
from lib_xlsx import new, sheet

N = 1
C = ROOT / "chuong-1"
ACC = "#ea580c"
FILE_HTML = "Chuong_1_Nhan_thuc_chung_ve_nang_luc_so_va_chuyen_doi_so.html"

# 6 miền, 24 năng lực thành phần (Thông tư 02/2025/TT-BGDĐT) – dùng cho slide và phiếu tự đánh giá
MIEN = [
    ("1. Khai thác dữ liệu và thông tin", ["1.1 Duyệt, tìm kiếm và lọc dữ liệu, thông tin và nội dung số", "1.2 Đánh giá dữ liệu, thông tin và nội dung số",
                                           "1.3 Quản lý dữ liệu, thông tin và nội dung số"]),
    ("2. Giao tiếp và hợp tác trong môi trường số", ["2.1 Tương tác thông qua công nghệ số", "2.2 Chia sẻ thông tin và nội dung thông qua công nghệ số",
                                                     "2.3 Sử dụng công nghệ số để thực hiện trách nhiệm công dân", "2.4 Hợp tác thông qua công nghệ số",
                                                     "2.5 Thực hiện quy tắc ứng xử trên mạng", "2.6 Quản lý danh tính số"]),
    ("3. Sáng tạo nội dung số", ["3.1 Phát triển nội dung số", "3.2 Tích hợp và tái tạo nội dung số", "3.3 Thực thi bản quyền và giấy phép", "3.4 Lập trình"]),
    ("4. An toàn", ["4.1 Bảo vệ thiết bị", "4.2 Bảo vệ dữ liệu cá nhân và quyền riêng tư", "4.3 Bảo vệ sức khỏe và an sinh số", "4.4 Bảo vệ môi trường"]),
    ("5. Giải quyết vấn đề", ["5.1 Giải quyết các vấn đề kỹ thuật", "5.2 Xác định nhu cầu và giải pháp công nghệ", "5.3 Sử dụng sáng tạo công nghệ số",
                              "5.4 Xác định các vấn đề cần cải thiện về năng lực số"]),
    ("6. Ứng dụng trí tuệ nhân tạo", ["6.1 Hiểu biết về trí tuệ nhân tạo", "6.2 Sử dụng trí tuệ nhân tạo", "6.3 Đánh giá trí tuệ nhân tạo"]),
]
assert sum(len(x[1]) for x in MIEN) == 24

S = []
S.append(cover(1, ACC, "Năng lực số", "và chuyển đổi số",
               ["Năng lực số", "Khung năng lực số", "Chủ trương chuyển đổi số", "Dịch vụ công trực tuyến", "Quản lý nhà nước về an toàn thông tin mạng"]))
S[-1].minutes, S[-1].say = 1, "Giới thiệu môn Tin học trung cấp 57 giờ (5 chương) và Chương 1: 6 giờ gồm 1 LT, 3 TH, 2 BTL."
S.append(Slide("Chương này học gì?",
    goals(["Trình bày **khái niệm, vai trò năng lực số**; cấu trúc **Khung năng lực số cho người học** và **trong CAND**.",
           "Nắm được **chủ trương** của Đảng, Nhà nước, Bộ Công an về khoa học, công nghệ và chuyển đổi số.",
           "Sử dụng và **hướng dẫn người dân** dùng **Cổng Dịch vụ công quốc gia** và **Cổng Dịch vụ công Bộ Công an**.",
           "Biết **hệ thống văn bản** và **cơ quan quản lý** an toàn thông tin mạng."])
    + stats([("1", "giờ", "lý thuyết"), ("3", "giờ", "thực hành: TH 1.1–1.3"), ("2", "giờ", "bài tập lớn: cẩm nang dịch vụ công")]),
    s="0", minutes=2, say="Nêu 4 mục tiêu. Nhấn mạnh sản phẩm cuối chương: cẩm nang hướng dẫn người dân làm một thủ tục trực tuyến.",
    ask="Đồng chí đã từng làm thủ tục hành chính nào trên mạng chưa? Dùng ứng dụng gì?"))

S.append(Slide("Năng lực số là gì?",
    p("**Năng lực số** là tổng hợp **kiến thức, kỹ năng, thái độ** và khả năng vận dụng công nghệ số một cách **hiệu quả, an toàn, sáng tạo và có trách nhiệm** để học tập, làm việc và tham gia xã hội số.")
    + tiles([("📘", "Kiến thức số", "Hiểu công nghệ số, dữ liệu, nền tảng số, AI, đám mây và pháp luật về không gian mạng."),
             ("🛠️", "Kỹ năng số", "Dùng thành thạo thiết bị, phần mềm để tìm, xử lý, chia sẻ thông tin; giao tiếp; sáng tạo nội dung."),
             ("⚖️", "Thái độ, đạo đức số", "Đúng pháp luật, tôn trọng quyền riêng tư và sở hữu trí tuệ, ứng xử văn minh."),
             ("🚀", "Đổi mới, thích ứng", "Học suốt đời, chủ động tiếp cận công nghệ mới.")]),
    sec="1.1.1", minutes=3, say="Bốn thành tố có quan hệ hữu cơ: thiếu thái độ đúng thì kỹ năng giỏi vẫn có thể gây hại (ví dụ: lộ dữ liệu).",
    ask="Một người gõ văn bản rất nhanh nhưng hay chia sẻ tin chưa kiểm chứng: thiếu thành tố nào?"))
S.append(Slide("Vai trò của năng lực số",
    grid2(card("👤 Đối với cá nhân", ul(["Học tập, làm việc hiệu quả hơn nhờ học liệu mở, công cụ cộng tác.",
                                         "Có tư duy phản biện, **nhận diện thông tin sai lệch**."])),
          card("🏛️ Đối với cơ quan nhà nước và CAND", ul(["Xây dựng nền hành chính hiện đại, **dịch vụ công trực tuyến**.",
                                                         "CAND: quản lý an ninh trật tự, phòng chống tội phạm công nghệ cao, bảo đảm an ninh mạng."])))
    + note("🌐 Đối với xã hội", "Nền tảng của xã hội số, kinh tế số; thu hẹp khoảng cách số; xây dựng văn hóa số."),
    sec="1.1.1", minutes=2, say="Liên hệ: chiến sĩ PCCC cơ sở thường là người hướng dẫn người dân về thủ tục trực tuyến, tuyên truyền trên mạng.",
    ask="Kể một việc trong công tác PCCC và CNCH cần đến năng lực số."))
S.append(Slide("Khung năng lực số cho người học",
    side(p(f"Ban hành theo **Thông tư 02/2025/TT-BGDĐT** ngày 24/01/2025 của Bộ GD&ĐT, tham khảo khung năng lực số công dân của Liên minh châu Âu.")
         + stats([("6", "miền", "năng lực"), ("24", "năng lực", "thành phần"), ("8", "bậc", "trong 4 trình độ")])
         + ok("Mục tiêu của môn học: đạt **bậc 4** (cuối trình độ trung cấp) " + XN + "."),
         tiles([("🔎", "Khai thác dữ liệu và thông tin", "Chương 2"), ("🤝", "Giao tiếp và hợp tác", "Chương 2"),
                ("✍️", "Sáng tạo nội dung số", "Chương 3, 5"), ("🛡️", "An toàn", "Chương 4"),
                ("🧩", "Giải quyết vấn đề", "Chương 3"), ("🤖", "Ứng dụng trí tuệ nhân tạo", "Chương 4")])),
    sec="1.1.2", minutes=5, say="Chỉ ra mỗi miền ứng với chương nào. Giáo trình ghi 'bậc 4/8', chương trình môn học ghi 'bậc 4/6': GV thống nhất cách nói trước khi dạy.",
    ask="Miền nào đồng chí tự thấy còn yếu nhất? (Sẽ tự đánh giá ở TH 1.1.)"))
S.append(Slide("Bốn trình độ, tám bậc",
    ladder([("1–2", "**Cơ bản**: làm theo hướng dẫn những việc đơn giản"), ("3–4", "**Trung cấp**: tự làm việc quen thuộc, giải quyết vấn đề rõ ràng"),
            ("5–6", "**Nâng cao**: xử lý việc mới, **hướng dẫn người khác**"), ("7–8", "**Chuyên sâu**: sáng tạo giải pháp, dẫn dắt")])
    + tip("Ví dụ bậc 4 ở miền An toàn: tự bật xác thực hai lớp, tự nhận ra thư lừa đảo thông thường và biết báo cho người có trách nhiệm."),
    sec="1.1.2", minutes=2, say=f"Cách chia 4 trình độ/8 bậc theo giáo trình; GV đối chiếu phụ lục Thông tư 02/2025/TT-BGDĐT.",
    ask="Đồng chí tự xếp mình ở bậc mấy ở miền Khai thác dữ liệu?"))
S.append(Slide("Khung năng lực số trong Công an nhân dân",
    p("**Quyết định 8473/QĐ-BCA** ngày 19/11/2024 ban hành Khung năng lực số trong CAND (phiên bản 1.0): **6 năng lực, 15 tiêu chí**, mỗi tiêu chí **4 cấp độ** (cơ bản, trung bình, nâng cao, chuyên sâu).")
    + tiles([("💻", "Vận hành thiết bị và phần mềm", "Năng lực nền tảng"), ("🗂️", "Khai thác dữ liệu", "Tìm, đánh giá, quản lý, chia sẻ"),
             ("💬", "Tương tác trên môi trường mạng", "Đúng chuẩn mực, pháp luật, quy định Ngành"), ("🔐", "An toàn thông tin số", "Dữ liệu cá nhân, dấu chân số"),
             ("🎨", "Tạo lập nội dung số", "Tạo, chỉnh sửa, lập trình cơ bản"), ("🚔", "Nghiệp vụ Công an liên quan kỹ thuật số", "Dùng công nghệ số hoàn thành nhiệm vụ")]),
    sec="1.1.3", minutes=3, say="So sánh với khung của Bộ GD&ĐT: khung CAND thêm năng lực nghiệp vụ Công an liên quan đến kỹ thuật số.",
    ask="Năng lực nào của khung CAND có ở khung người học nhưng đổi tên?"))

S.append(Slide("Chủ trương của Đảng, Nhà nước",
    tl([("22/12/2024", "Nghị quyết 57-NQ/TW của Bộ Chính trị", "Đột phá phát triển khoa học, công nghệ, đổi mới sáng tạo và chuyển đổi số quốc gia: trở thành **động lực chủ yếu**.", True),
        ("09/01/2025", "Nghị quyết 03/NQ-CP của Chính phủ", "Chương trình hành động thực hiện NQ 57: thể chế, hạ tầng số, dữ liệu dùng chung, nhân lực số.", False),
        ("19/02/2025", "Nghị quyết 193/2025/QH15 của Quốc hội", "Thí điểm cơ chế, chính sách đặc biệt cho khoa học, công nghệ và chuyển đổi số.", False),
        ("2025", "Luật Khoa học, công nghệ và đổi mới sáng tạo", "Hành lang pháp lý cho nghiên cứu, đổi mới sáng tạo; phát triển học liệu số.", False)]),
    sec="1.2.1", minutes=3, say="Nhấn mạnh tinh thần NQ 57: KHCN, ĐMST và CĐS là nền tảng, động lực; giáo dục phải nâng năng lực số cho người học.",
    ask="Nghị quyết nào là chủ trương gốc, các văn bản còn lại để làm gì?"))
S.append(Slide("Lãnh đạo, chỉ đạo của Bộ Công an",
    side(card("Nghị quyết 26-NQ/ĐUCA (30/6/2025)", ul(["Trọng tâm: **thể chế – nhân lực – hạ tầng – dữ liệu**.",
                                                      "**4 lĩnh vực đột phá**: Đề án 06, Trung tâm dữ liệu quốc gia, truyền dẫn cáp quang, công nghiệp an ninh.",
                                                      "**5 khâu đột phá CĐS**: pháp lý, dữ liệu, nền tảng số thống nhất, hạ tầng CNTT, trí tuệ nhân tạo."])),
         card("Đề án CĐS toàn diện trong CAND đến 2030", ul(["QĐ 5338/QĐ-BCA ngày 24/6/2025, triển khai ở 3 cấp Công an.",
                                                              "Hình thành thế hệ cán bộ **“Công an số”**.", "Bảo vệ an ninh mạng theo triết lý phòng thủ đa lớp, “Zero Trust”."])))
    + ok("Dữ liệu phải **đúng – đủ – sạch – sống – thống nhất – dùng chung**."),
    sec="1.2.2", minutes=5, say="Chỉ nêu nội dung đã công bố trong giáo trình. Câu khẩu hiệu dữ liệu 6 chữ nên cho học viên đọc to.",
    ask="Là chiến sĩ PCCC cơ sở, đồng chí góp phần vào khâu 'dữ liệu' bằng việc gì?"))

S.append(Slide("Dịch vụ công trực tuyến",
    p("Là hình thức **cung cấp dịch vụ hành chính công của cơ quan nhà nước trên môi trường số**, cho phép làm **toàn bộ hoặc một phần** thủ tục bằng phương thức điện tử.")
    + flow([("🔎", "Tra cứu", "thủ tục, hồ sơ"), ("📝", "Kê khai", "biểu mẫu điện tử"), ("📤", "Nộp hồ sơ", "nhận mã hồ sơ"),
            ("💳", "Thanh toán", "phí, lệ phí"), ("⏱️", "Theo dõi", "tiến độ xử lý"), ("📥", "Nhận kết quả", "điện tử hoặc trực tiếp")])
    + tip("Vai trò: Nhà nước minh bạch, cải cách hành chính · Người dân tiết kiệm thời gian, chi phí · Xã hội giảm giấy tờ, thúc đẩy xã hội số."),
    sec="1.3.1", minutes=3, say="Phân biệt với dịch vụ thương mại điện tử: chủ thể cung cấp là cơ quan nhà nước.",
    ask="Bước nào trong 6 bước người dân hay gặp khó khăn nhất?"))
S.append(Slide("Hai cổng dịch vụ công cần biết",
    cmp("Cổng Dịch vụ công quốc gia", "Cổng Dịch vụ công Bộ Công an", [
        ("`dichvucong.gov.vn`", "Địa chỉ", "`dichvucong.bocongan.gov.vn`"),
        ("Đầu mối thống nhất cho thủ tục của mọi bộ, ngành, địa phương", "Phạm vi", "Thủ tục thuộc quản lý nhà nước của CAND"),
        ("Tài khoản định danh điện tử **VNeID** hoặc phương thức theo quy định", "Đăng nhập", "**VNeID**; dữ liệu tự điền từ CSDL quốc gia về dân cư"),
        ("Tra cứu, nộp, thanh toán, theo dõi, phản ánh kiến nghị", "Tính năng", "Cư trú, căn cước, đăng ký xe, nộp phạt giao thông…")])
    + warn("Không đưa mật khẩu, **mã OTP** cho ai · Kiểm tra đúng tên miền **.gov.vn** · Đăng xuất khi dùng máy công cộng · Lưu biên nhận, kết quả điện tử."),
    sec="1.3.2", minutes=5, say="Mở trực tiếp hai cổng trên máy chiếu nếu có Internet; nếu không dùng ảnh trong giáo trình (Hình 1.2, 1.4). TH 1.3 sẽ tra cứu thật.",
    ask="Người dân gọi điện nhờ đọc mã OTP để 'hỗ trợ nộp hồ sơ': đồng chí xử lý thế nào?"))
S.append(Slide("Một số dịch vụ của Cổng Dịch vụ công Bộ Công an",
    tbl(["Dịch vụ", "Các bước chính"], [
        ["**Đăng ký, khai báo cư trú**", "Đăng nhập VNeID → nhóm “Cư trú” → chọn thủ tục → kê khai, đính kèm → gửi → theo dõi, nhận kết quả"],
        ["**Cấp, đổi, cấp lại căn cước**", "Đăng nhập → kiểm tra thông tin tự đồng bộ → chọn nơi tiếp nhận, đặt lịch → đến thu nhận sinh trắc học"],
        ["**Đăng ký, cấp biển số xe**", "Chọn thủ tục → kê khai chủ xe, phương tiện → nộp lệ phí trực tuyến → đưa xe đến kiểm tra"],
        ["**Nộp phạt vi phạm giao thông**", "Tra cứu quyết định xử phạt → kiểm tra nội dung, mức phạt → thanh toán → theo dõi xác nhận"]])
    + note("Liên hệ chuyên ngành", f"Cổng còn có các thủ tục về **PCCC và CNCH** (thẩm định thiết kế, nghiệm thu…). Tên thủ tục, mức độ trực tuyến: tra cứu thật ở TH 1.3 {XN}."),
    sec="1.3.3", minutes=3, say="Đây là các dịch vụ học viên sẽ được người dân hỏi nhiều nhất. BTL 1 chọn một trong các dịch vụ này.",
    ask="Thủ tục nào trong bảng phải đến cơ quan Công an ít nhất một lần? Vì sao?"))

S.append(Slide("Hệ thống văn bản về an toàn thông tin mạng",
    tbl(["Nhóm", "Văn bản (theo Giáo trình)"], [
        ["**Luật**", "Luật Dữ liệu 2024 · Luật Bảo vệ dữ liệu cá nhân 2025 · Luật An ninh mạng 2025 (thay Luật 2018) · Luật Giao dịch điện tử · Luật Bảo vệ bí mật nhà nước"],
        ["**Nghị định**", "85/2016/NĐ-CP (an toàn hệ thống thông tin theo cấp độ) · 147/2024/NĐ-CP (Internet, thông tin trên mạng) · 174/2026/NĐ-CP (xử phạt vi phạm hành chính)"],
        ["**Bộ Công an**", "TT 39/2026/TT-BCA (bảo vệ bí mật nhà nước trong CAND) · TT 47/2026, 48/2026/TT-BCA (quy chuẩn an ninh mạng) · QĐ 778/QĐ-BCA-A05 (6 thủ tục về bảo vệ dữ liệu cá nhân)"]])
    + tip("Trước khi trích dẫn: tra **số hiệu, ngày, tình trạng hiệu lực** trên Cơ sở dữ liệu quốc gia về văn bản pháp luật – làm ở TH 1.2."),
    sec="1.4.1", minutes=3, say="Không yêu cầu học thuộc số hiệu; yêu cầu biết tra cứu và phân biệt luật – nghị định – thông tư.",
    ask="Luật An ninh mạng 2018 còn được trích dẫn trong báo cáo năm 2026 được không?"))
S.append(Slide("Cơ quan quản lý và tổ chức thực hiện",
    flow([("🏛️", "Chính phủ", "thống nhất quản lý nhà nước về an toàn thông tin mạng, an ninh mạng"),
          ("🏢", "Bộ, ngành, UBND các cấp", "bảo đảm an toàn hệ thống thông tin thuộc phạm vi quản lý"),
          ("🏭", "Doanh nghiệp viễn thông, công nghệ", "biện pháp kỹ thuật, phối hợp xử lý sự cố")])
    + side(card("Bộ Công an", p("**Cục A05** – An ninh mạng và phòng, chống tội phạm sử dụng công nghệ cao: tham mưu, kiểm tra, điều tra tấn công, lừa đảo công nghệ cao.")),
           card("Công an tỉnh, thành phố", p("**Phòng PA05**: hướng dẫn bảo mật, kiểm tra an toàn hệ thống thông tin của cơ quan, doanh nghiệp trên địa bàn."))),
    sec="1.4.2", minutes=2, say="Gắn với thực tế: khi người dân bị lừa đảo trực tuyến, hướng dẫn trình báo Công an nơi gần nhất; vụ việc công nghệ cao do PA05 phối hợp xử lý.",
    ask="Đơn vị nào của Công an tỉnh tiếp nhận vụ lừa đảo qua mạng?"))
S.append(Slide("Câu hỏi nhanh",
    quiz([("Khung năng lực số cho người học có bao nhiêu miền?", ["4 miền", "6 miền", "8 miền"], 1, "6 miền, 24 năng lực thành phần, 8 bậc."),
          ("Khung năng lực số trong CAND được ban hành bằng văn bản nào?", ["Thông tư 02/2025/TT-BGDĐT", "Quyết định 8473/QĐ-BCA", "Nghị quyết 57-NQ/TW"], 1, "QĐ 8473/QĐ-BCA ngày 19/11/2024."),
          ("Người dân dùng tài khoản nào để đăng nhập Cổng Dịch vụ công Bộ Công an?", ["Tài khoản mạng xã hội", "Tài khoản định danh điện tử VNeID", "Email bất kỳ"], 1, "VNeID, dữ liệu tự đồng bộ từ CSDL quốc gia về dân cư."),
          ("Đơn vị nào của Bộ Công an quản lý nhà nước về an toàn thông tin mạng?", ["Cục A05", "Cục C07", "Cục H01"], 0, "Cục An ninh mạng và phòng, chống tội phạm sử dụng công nghệ cao (A05).")]),
    s="0", minutes=2, say="Cho học viên giơ tay chọn rồi mới bấm đáp án.", ask=""))
S.append(Slide("Ghi nhớ",
    summ([("Năng lực số", "Kiến thức + kỹ năng + thái độ, đạo đức + đổi mới, thích ứng."),
          ("Hai khung năng lực số", "Người học: 6 miền, 24 năng lực, 8 bậc · CAND: 6 năng lực, 15 tiêu chí, 4 cấp độ."),
          ("Chủ trương", "NQ 57-NQ/TW → NQ 03/NQ-CP, NQ 193 → NQ 26-NQ/ĐUCA, Đề án CĐS trong CAND."),
          ("Dịch vụ công – an toàn thông tin", "Hai cổng DVC, đăng nhập VNeID, giữ OTP · Chính phủ thống nhất quản lý; Bộ Công an: A05, PA05.")])
    + note("Thực hành tiếp theo", "**TH 1.1** Tự đánh giá năng lực số · **TH 1.2** Tra cứu văn bản · **TH 1.3** Dịch vụ công trực tuyến · **BTL 1** Cẩm nang dịch vụ công."),
    s="0", badge="Tóm tắt", minutes=1, say="Giao nhiệm vụ: đọc Chương 1 giáo trình, mang điện thoại đã cài VNeID (nếu có) cho TH 1.3.", ask=""))

assert sum(s.minutes for s in S) == 45, sum(s.minutes for s in S)
deck(C / "bai-giang" / FILE_HTML, "Chương 1: Nhận thức chung về năng lực số và chuyển đổi số", S)

# ======================================================== TỆP MẪU
TM = C / "tep-mau"
wb = new()
rows = []
for m, ds in MIEN:
    for nl in ds:
        rows.append([m, nl, None, None, "", ""])
ws = sheet(wb, "TuDanhGia", "PHIẾU TỰ ĐÁNH GIÁ NĂNG LỰC SỐ (theo Thông tư 02/2025/TT-BGDĐT) – điền cột C, D, E, F",
           ["Miền năng lực", "Năng lực thành phần", "Bậc tự đánh giá (1–8)", "Minh chứng: việc đã làm được", "Bậc mục tiêu cuối khóa", "Việc sẽ làm để đạt mục tiêu"],
           rows, widths=[30, 52, 14, 40, 14, 40], lists={"C": [str(i) for i in range(1, 9)], "E": [str(i) for i in range(1, 9)]}, first=True)
r = len(rows) + 3
ws.cell(r, 1, "Bậc trung bình (tự tính):"); ws.cell(r, 3, f"=ROUND(AVERAGE(C3:C{len(rows) + 2}),1)")
ws.cell(r + 1, 1, "Số năng lực dưới bậc 4:"); ws.cell(r + 1, 3, f'=COUNTIF(C3:C{len(rows) + 2},"<4")')
sheet(wb, "ThangBac", "Gợi ý mức bậc", ["Bậc", "Trình độ", "Mô tả ngắn"],
      [["1–2", "Cơ bản", "Làm được việc đơn giản khi có hướng dẫn"], ["3–4", "Trung cấp", "Tự làm việc quen thuộc, vấn đề rõ ràng"],
       ["5–6", "Nâng cao", "Xử lý việc mới, hướng dẫn được người khác"], ["7–8", "Chuyên sâu", "Sáng tạo giải pháp, dẫn dắt người khác"]], widths=[8, 14, 60])
wb.save(TM / "TH1.1_Phieu_tu_danh_gia_nang_luc_so.xlsx")

VB = [["Nghị quyết về đột phá phát triển khoa học, công nghệ, đổi mới sáng tạo và chuyển đổi số quốc gia", "Bộ Chính trị"],
      ["Nghị quyết ban hành Chương trình hành động của Chính phủ thực hiện Nghị quyết 57-NQ/TW", "Chính phủ"],
      ["Nghị quyết thí điểm một số cơ chế, chính sách đặc biệt tạo đột phá phát triển khoa học, công nghệ, ĐMST và CĐS quốc gia", "Quốc hội"],
      ["Quyết định ban hành Khung năng lực số trong Công an nhân dân", "Bộ Công an"],
      ["Thông tư quy định Khung năng lực số cho người học", "Bộ Giáo dục và Đào tạo"],
      ["Luật Dữ liệu", "Quốc hội"], ["Luật Bảo vệ dữ liệu cá nhân", "Quốc hội"], ["Luật An ninh mạng (bản mới nhất)", "Quốc hội"],
      ["Nghị định về bảo đảm an toàn hệ thống thông tin theo cấp độ", "Chính phủ"],
      ["Nghị định về quản lý, cung cấp, sử dụng dịch vụ Internet và thông tin trên mạng", "Chính phủ"]]
wb = new()
sheet(wb, "VanBan", "BẢNG TỔNG HỢP VĂN BẢN VỀ CHUYỂN ĐỔI SỐ VÀ AN TOÀN THÔNG TIN MẠNG – điền các cột C đến H",
      ["STT", "Tên văn bản (đã cho)", "Số hiệu", "Ngày ban hành", "Cơ quan ban hành", "Nội dung chính (1–2 câu)", "Tình trạng hiệu lực", "Nơi tra cứu (đường dẫn)"],
      [[i + 1, v[0], "", "", "", "", "", ""] for i, v in enumerate(VB)], widths=[5, 52, 20, 14, 18, 42, 16, 36],
      lists={"G": ["Còn hiệu lực", "Hết hiệu lực một phần", "Hết hiệu lực", "Chưa có hiệu lực"]}, first=True)
wb.save(TM / "TH1.2_Bang_tong_hop_van_ban.xlsx")

wb = new()
sheet(wb, "TraCuu", "PHIẾU TRA CỨU THỦ TỤC HÀNH CHÍNH TRỰC TUYẾN – mỗi dòng một thủ tục",
      ["STT", "Tên thủ tục", "Cổng tra cứu", "Lĩnh vực", "Mức độ trực tuyến", "Cơ quan giải quyết", "Thời hạn giải quyết", "Phí, lệ phí",
       "Thành phần hồ sơ chính", "Các bước thực hiện trên cổng", "Lưu ý an toàn khi hướng dẫn người dân"],
      [[i, "", "", "", "", "", "", "", "", "", ""] for i in range(1, 5)], widths=[5, 32, 22, 16, 16, 22, 14, 12, 36, 40, 34],
      lists={"C": ["Cổng DVC quốc gia", "Cổng DVC Bộ Công an"], "E": ["Toàn trình", "Một phần", "Chưa rõ"]}, first=True)
wb.save(TM / "TH1.3_Phieu_tra_cuu_thu_tuc.xlsx")

# Khung cẩm nang cho BTL 1
d = new_doc(header_text="BÀI TẬP LỚN 1 – CẨM NANG DỊCH VỤ CÔNG TRỰC TUYẾN (KHUNG)")
title(d, "CẨM NANG HƯỚNG DẪN NGƯỜI DÂN THỰC HIỆN THỦ TỤC TRỰC TUYẾN", "Tên thủ tục: ………………………………… · Nhóm: …… · Lớp: ……")
for hd, gy in [("1. Thủ tục này dùng khi nào?", "Đối tượng, trường hợp áp dụng (2–3 câu)."),
               ("2. Cần chuẩn bị gì?", "Tài khoản (VNeID mức mấy), giấy tờ cần số hóa, định dạng và dung lượng tệp, phí/lệ phí."),
               ("3. Các bước thực hiện", "Đánh số từng bước; mỗi bước 1 câu ngắn + 1 ảnh minh họa đã che thông tin cá nhân."),
               ("4. Theo dõi và nhận kết quả", "Tra mã hồ sơ ở đâu; nhận kết quả điện tử hay trực tiếp."),
               ("5. Những lỗi người dân hay gặp và cách xử lý", "Ít nhất 3 lỗi."),
               ("6. Cảnh báo an toàn", "OTP, trang giả mạo, cuộc gọi giả danh cán bộ… (ít nhất 3 cảnh báo)."),
               ("7. Nguồn tham khảo", "Đường dẫn trang chính thức, ngày truy cập."),
               ("8. Phân công nhóm và tự đánh giá năng lực số", "Bảng: thành viên – việc – miền năng lực số đã dùng – bậc tự đánh giá.")]:
    h(d, hd)
    dp(d, f"__{gy}__")
save(d, TM / "BTL1_Khung_cam_nang.docx")

# ======================================================== PHIẾU
TH = C / "thuc-hanh"
phieu(TH / "TH_1_1_Tu_danh_gia_nang_luc_so.html", "TH 1.1", "Tự đánh giá năng lực số cá nhân", "Chương 1", gio_txt(1), "Cá nhân",
      ["Đối chiếu bản thân với 24 năng lực thành phần của Khung năng lực số cho người học.", "Xác định bậc hiện tại, bậc mục tiêu (bậc 4) và 3 việc cần làm để cải thiện.",
       "So sánh với 6 năng lực của Khung năng lực số trong CAND."],
      tg(1, [("Nghe hướng dẫn", 1), ("Tự đánh giá 24 năng lực", 5), ("Lập kế hoạch cải thiện", 3), ("Trao đổi cặp đôi, nộp", 3)]),
      ["`tep-mau/TH1.1_Phieu_tu_danh_gia_nang_luc_so.xlsx` – sheet **TuDanhGia** (24 dòng) và **ThangBac** (gợi ý mức bậc)."],
      [("Đọc thang bậc", ["Mở sheet ThangBac. Bậc 1–2 cơ bản · 3–4 trung cấp · 5–6 nâng cao · 7–8 chuyên sâu."]),
       ("Tự đánh giá (cột C, D)", ["Với mỗi năng lực, chọn bậc trong danh sách thả xuống.", "Cột D ghi **một việc cụ thể** đã làm được (ví dụ: “Đã tự bật xác thực hai lớp cho Gmail”). Không ghi chung chung."]),
       ("Đặt mục tiêu (cột E, F)", ["Mục tiêu cuối khóa ít nhất **bậc 4** cho mọi năng lực của miền 1, 2, 4.", "Cột F: việc sẽ làm, gắn với chương nào của môn học."]),
       ("Đọc kết quả tự tính", ["Ô Bậc trung bình và Số năng lực dưới bậc 4 ở cuối bảng tự tính, **không gõ đè**."]),
       ("So sánh với khung CAND", ["Ghi vào ô ghi chú cuối bảng: năng lực nào của khung CAND chưa có trong khung người học (gợi ý: slide 7)."]),
       ("Trao đổi cặp đôi", ["Đổi phiếu với bạn bên cạnh, mỗi người góp ý 1 minh chứng còn chung chung."])],
      ["Lập kế hoạch học tập theo mô hình SMART (sẽ học ở Chương 3) cho 1 năng lực yếu nhất."],
      ["Tệp `MaHV_C1_TH1.1.xlsx` đã điền đủ 24 dòng."],
      ["Không còn ô C, E trống?", "Cột D là việc cụ thể, kiểm chứng được?", "Có ít nhất 3 việc cải thiện ở cột F?", "Đã ghi nhận xét so sánh với khung CAND?"],
      [("Hoàn thành đủ 24 năng lực, đủ cột", 4), ("Minh chứng cụ thể, bậc tự đánh giá hợp lý", 3), ("Kế hoạch cải thiện rõ ràng, gắn với môn học", 1),
       ("Trả lời được câu hỏi của giáo viên về 1 năng lực bất kỳ", 2)], accent=ACC)

phieu(TH / "TH_1_2_Tra_cuu_van_ban_CDS_ATTT.html", "TH 1.2", "Tra cứu văn bản về chuyển đổi số và an toàn thông tin mạng", "Chương 1", gio_txt(1), "Cặp đôi",
      ["Tra cứu được số hiệu, ngày ban hành, cơ quan ban hành, tình trạng hiệu lực của văn bản trên nguồn chính thống.",
       "Tóm tắt nội dung chính của văn bản trong 1–2 câu.", "Phân biệt luật, nghị quyết, nghị định, thông tư, quyết định."],
      tg(1, [("Hướng dẫn nguồn tra cứu", 1), ("Tra cứu 10 văn bản", 7), ("Kiểm tra chéo, nộp", 2)]),
      ["`tep-mau/TH1.2_Bang_tong_hop_van_ban.xlsx` – 10 văn bản đã cho tên, điền cột C–H."],
      [("Chọn nguồn chính thống", ["Cơ sở dữ liệu quốc gia về văn bản pháp luật, Công báo, cổng thông tin của Chính phủ, Quốc hội, Bộ Công an, Bộ GD&ĐT.",
                                   "Không dùng trang chia sẻ tài liệu không rõ chủ sở hữu làm nguồn chính."]),
       ("Tra cứu từng văn bản", ["Gõ từ khóa chính trong tên văn bản, lọc theo cơ quan ban hành.", "Điền số hiệu, ngày, cơ quan ban hành, tình trạng hiệu lực.",
                                 "[ẢNH: trang kết quả tra cứu có hiển thị tình trạng hiệu lực]"]),
       ("Tóm tắt", ["Cột F: 1–2 câu, viết bằng lời của mình. Không chép nguyên đoạn."]),
       ("Ghi nguồn", ["Cột H: đường dẫn trang chính thức đã mở."]),
       ("Kiểm tra chéo", ["Đổi bảng với cặp bên cạnh, đối chiếu 3 văn bản bất kỳ; sửa nếu khác nhau."])],
      ["Tìm thêm 1 văn bản của Bộ Công an về an toàn thông tin hoặc văn hóa ứng xử trên mạng (gợi ý: Chương 2 giáo trình) và bổ sung vào dòng 11."],
      ["Tệp `MaHV_C1_TH1.2.xlsx`."],
      ["Đủ 10 văn bản, không ô trống ở cột C–H?", "Số hiệu viết đúng dạng (ví dụ `57-NQ/TW`, `03/NQ-CP`)?", "Tình trạng hiệu lực có căn cứ (đã ghi nơi tra)?", "Tóm tắt bằng lời của mình?"],
      [("Đủ 10 văn bản, đủ thông tin", 4), ("Số hiệu, ngày, cơ quan, hiệu lực chính xác", 3), ("Tóm tắt ngắn gọn, đúng ý", 1), ("Giải thích được cách tra 1 văn bản", 2)], accent=ACC)

phieu(TH / "TH_1_3_Dich_vu_cong_truc_tuyen.html", "TH 1.3", "Sử dụng Cổng Dịch vụ công quốc gia và Cổng Dịch vụ công Bộ Công an", "Chương 1", gio_txt(1), "Cá nhân",
      ["Truy cập đúng hai cổng dịch vụ công, nhận biết trang giả mạo.", "Tra cứu đầy đủ thông tin của 4 thủ tục hành chính, trong đó ít nhất 1 thủ tục về PCCC và CNCH.",
       "Ghi được các bước thực hiện và lưu ý an toàn để hướng dẫn người dân."],
      tg(1, [("Làm mẫu trên máy chiếu", 1), ("Tra cứu 4 thủ tục", 7), ("Trao đổi, nộp", 2)]),
      ["`tep-mau/TH1.3_Phieu_tra_cuu_thu_tuc.xlsx`.", "Điện thoại có ứng dụng VNeID (không bắt buộc)."],
      [("Truy cập đúng địa chỉ", ["Gõ trực tiếp `dichvucong.gov.vn` và `dichvucong.bocongan.gov.vn`, **không** bấm đường dẫn lạ.",
                                  "Kiểm tra biểu tượng ổ khóa và tên miền kết thúc bằng `.gov.vn`."]),
       ("Tra cứu thủ tục (không cần đăng nhập)", ["Cổng DVC Bộ Công an: chọn 2 thủ tục trong nhóm Cư trú, Căn cước, Đăng ký xe, Xử lý vi phạm.",
                                                  "Tìm thêm **1 thủ tục về PCCC và CNCH** (gõ “phòng cháy” vào ô tìm kiếm).", "Cổng DVC quốc gia: chọn 1 thủ tục bất kỳ thuộc lĩnh vực khác.",
                                                  "[ẢNH: trang chi tiết thủ tục, thấy thời hạn và thành phần hồ sơ]"]),
       ("Điền phiếu", ["Mỗi thủ tục 1 dòng, đủ 11 cột. Cột J ghi các bước như sẽ hướng dẫn người dân."]),
       ("Đăng nhập thử (nếu có VNeID)", ["Chỉ đăng nhập tài khoản **của chính mình**, xem mục Quản lý hồ sơ rồi **đăng xuất**.", "**Không** chụp màn hình có số định danh, địa chỉ, ảnh chân dung."])],
      ["So sánh 1 thủ tục làm trực tuyến và làm trực tiếp: tiết kiệm được gì (thời gian, số lần đi lại, giấy tờ)?"],
      ["Tệp `MaHV_C1_TH1.3.xlsx`: 4 thủ tục."],
      ["Có ít nhất 1 thủ tục về PCCC và CNCH?", "Cột “Mức độ trực tuyến” đúng như trên cổng?", "Cột K có ít nhất 2 lưu ý an toàn?", "Không có thông tin cá nhân thật trong tệp?"],
      [("Đủ 4 thủ tục, đủ cột", 4), ("Thông tin tra cứu chính xác, đúng cổng", 3), ("Các bước, lưu ý an toàn rõ ràng", 1), ("Hướng dẫn miệng được 1 thủ tục cho giáo viên đóng vai người dân", 2)], accent=ACC)

phieu(TH / "BTL_1_Cam_nang_dich_vu_cong.html", "BTL 1", "Cẩm nang hướng dẫn người dân thực hiện một thủ tục trực tuyến", "Chương 1", gio_txt(2), "Nhóm 3–4 học viên",
      ["Vận dụng TH 1.3 để soạn tài liệu hướng dẫn người dân thực hiện **một** thủ tục trên Cổng DVC Bộ Công an hoặc Cổng DVC quốc gia.",
       "Lồng ghép cảnh báo an toàn tài khoản, mã OTP, trang giả mạo.", "Phân công nhóm và tự đánh giá năng lực số đã sử dụng."],
      tg(2, [("Chọn thủ tục, phân công", 1), ("Thu thập thông tin, chụp và che ảnh", 4), ("Soạn cẩm nang", 5), ("Rà soát chéo", 1), ("Trình bày 3 phút/nhóm", 1)]),
      ["`tep-mau/BTL1_Khung_cam_nang.docx` – khung 8 mục.", "Phiếu tra cứu TH 1.3 của các thành viên."],
      [("Chọn thủ tục", ["Mỗi nhóm một thủ tục khác nhau (giáo viên điều phối): cư trú, căn cước, đăng ký xe, nộp phạt, thủ tục về PCCC…"]),
       ("Soạn đủ 8 mục của khung", ["Ngắn gọn, dễ hiểu với người dân lớn tuổi: câu ngắn, đánh số bước.", "Ảnh minh họa: **che toàn bộ** thông tin cá nhân (số định danh, họ tên, địa chỉ, ảnh)."]),
       ("Cảnh báo an toàn", ["Ít nhất 3 cảnh báo cụ thể, có ví dụ tình huống lừa đảo (giả định)."]),
       ("Ghi nguồn", ["Đường dẫn trang chính thức và ngày truy cập."]),
       ("Rà soát chéo", ["Đổi cẩm nang với nhóm khác: một người đóng vai người dân làm theo từng bước, ghi chỗ khó hiểu."]),
       ("Hoàn thiện, nộp", ["Lưu `NhomXX_C1_BTL1.docx` và xuất thêm bản PDF."])],
      ["Làm thêm 1 tờ rơi 1 trang (Canva hoặc Word) tóm tắt cẩm nang để in phát cho người dân."],
      ["`NhomXX_C1_BTL1.docx` và `.pdf`.", "Bảng phân công và tự đánh giá năng lực số (mục 8)."],
      ["Người không biết gì làm theo được không?", "Đã che hết thông tin cá nhân trong ảnh?", "Có ít nhất 3 lỗi hay gặp và 3 cảnh báo an toàn?", "Có nguồn chính thức và ngày truy cập?"],
      [("Đủ 8 mục, đúng thủ tục đã chọn", 3), ("Các bước chính xác, đúng như trên cổng", 3), ("Dễ hiểu, trình bày rõ, ảnh đã che thông tin cá nhân", 2),
       ("Trình bày và trả lời câu hỏi; phân công rõ ràng", 2)], accent=ACC, loai="Phiếu bài tập lớn")

# ======================================================== GIÁO ÁN
ga = giao_an(C / "bai-giang" / "Giao_an_Chuong_1.docx", 1, TEN_CHUONG[1],
    {"Kiến thức": ["Trình bày được khái niệm, vai trò của năng lực số; cấu trúc Khung năng lực số cho người học và Khung năng lực số trong CAND.",
                   "Nắm được chủ trương của Đảng, Nhà nước, Bộ Công an về khoa học, công nghệ và chuyển đổi số.",
                   "Hiểu hệ thống dịch vụ công quốc gia, dịch vụ công Bộ Công an; công tác quản lý nhà nước về an toàn thông tin mạng."],
     "Kỹ năng": ["Tự đánh giá năng lực số của bản thân; tra cứu văn bản trên nguồn chính thống.",
                 "Sử dụng thành thạo và hướng dẫn được người dân thực hiện thủ tục hành chính trực tuyến."],
     "Năng lực tự chủ và trách nhiệm": ["Tự giác chấp hành chủ trương về chuyển đổi số; chủ động tự đánh giá, phát triển năng lực số."]},
    ["Máy chiếu, trình duyệt mở " + FILE_HTML + "; kiểm tra Internet và truy cập được hai cổng dịch vụ công trước giờ học.",
     "Tệp mẫu Chương 1 chép vào thư mục chung của phòng máy.", "Văn bản gốc Thông tư 02/2025/TT-BGDĐT, QĐ 8473/QĐ-BCA để đối chiếu slide 5–7.",
     "Phương án mất mạng: dùng ảnh Hình 1.2–1.4 trong giáo trình; TH 1.2 dùng bảng in sẵn tên văn bản và giáo trình."],
    [("Giờ LT 1 (45 phút) – Mục 1.1 đến 1.4", lt_rows(S, [
        (1, 2, "Ổn định lớp, giới thiệu môn học, mục tiêu chương", "Nghe, ghi lịch học", "–"),
        (3, 7, "Năng lực số; Khung năng lực số người học và CAND", "Tự xếp bậc, trả lời câu hỏi", "Câu trả lời miệng"),
        (8, 9, "Chủ trương của Đảng, Nhà nước, Bộ Công an", "Đọc to khẩu hiệu dữ liệu, nêu ví dụ", "–"),
        (10, 12, "Dịch vụ công trực tuyến, hai cổng, dịch vụ Bộ Công an", "Xử lý tình huống OTP", "Ý kiến tình huống"),
        (13, 14, "Văn bản, cơ quan quản lý an toàn thông tin mạng", "Phân biệt luật – nghị định – thông tư", "–"),
        (15, 16, "Câu hỏi nhanh, ghi nhớ, giao nhiệm vụ", "Trả lời câu hỏi nhanh", "–")])),
     ("TH 1.1 (60 phút) – Tự đánh giá năng lực số", moc(1, [
        (1, "Phát phiếu, làm mẫu 1 dòng (năng lực 4.1).", "Mở tệp mẫu.", "–"), (6, "Đi vòng, nhắc minh chứng phải cụ thể.", "Tự đánh giá 24 năng lực.", "Cột C, D"),
        (3, "Gợi ý gắn việc cải thiện với chương học.", "Đặt mục tiêu, kế hoạch.", "Cột E, F"), (2, "Gọi 2 học viên chia sẻ.", "Trao đổi cặp, nộp.", "MaHV_C1_TH1.1.xlsx")])),
     ("TH 1.2 (60 phút) – Tra cứu văn bản", moc(1, [
        (1, "Giới thiệu nguồn chính thống, làm mẫu tra NQ 57-NQ/TW.", "Ghi địa chỉ nguồn.", "–"), (7, "Hỗ trợ tra cứu, kiểm tra cách đọc tình trạng hiệu lực.", "Tra 10 văn bản.", "Bảng văn bản"),
        (2, "Tổ chức kiểm tra chéo, chốt đáp án 3 văn bản.", "Đối chiếu, sửa, nộp.", "MaHV_C1_TH1.2.xlsx")])),
     ("TH 1.3 (60 phút) – Dịch vụ công trực tuyến", moc(1, [
        (1, "Làm mẫu tra 1 thủ tục trên Cổng DVC Bộ Công an.", "Quan sát.", "–"), (7, "Hỗ trợ, nhắc không chụp thông tin cá nhân.", "Tra cứu 4 thủ tục, đăng nhập thử.", "Phiếu tra cứu"),
        (2, "Đóng vai người dân, gọi 2 học viên hướng dẫn.", "Hướng dẫn miệng, nộp.", "MaHV_C1_TH1.3.xlsx")])),
     ("BTL 1 (120 phút) – Cẩm nang dịch vụ công", moc(2, [
        (1, "Chia nhóm, giao thủ tục khác nhau cho mỗi nhóm.", "Phân công.", "Bảng phân công"),
        (9, "Hỗ trợ nội dung, kiểm tra việc che thông tin cá nhân.", "Thu thập, soạn cẩm nang.", "Bản nháp"),
        (1, "Tổ chức rà soát chéo theo cặp nhóm.", "Đóng vai người dân, góp ý.", "Phiếu góp ý"),
        (1, "Nghe trình bày 3 phút/nhóm, nhận xét, chấm theo tiêu chí.", "Trình bày, nộp.", "NhomXX_C1_BTL1.docx/.pdf")]))],
    S,
    ["Đọc Chương 1 giáo trình (tr. 5–25), trả lời câu hỏi ôn tập 1, 3, 5.", "Hoàn thiện phiếu tự đánh giá; giữ lại để so sánh cuối khóa.",
     "Chuẩn bị Chương 2: tìm hiểu một trang mạng xã hội chính thức của lực lượng Cảnh sát PCCC và CNCH."],
    ["Slide 5, 6, 12 có nội dung gắn [CẦN GV XÁC NHẬN]: bậc mục tiêu (CTMH ghi 4/6, giáo trình ghi 4/8) và tên thủ tục PCCC trên Cổng DVC Bộ Công an.",
     "Số hiệu văn bản lấy theo giáo trình; GV cập nhật nếu có văn bản thay thế.",
     "Không yêu cầu học viên nộp ảnh chụp chứa thông tin cá nhân thật."],
    file_html=FILE_HTML,
    danh_gia=["Đánh giá thường xuyên qua sản phẩm TH 1.1–1.3 và BTL 1 (thang 10, tiêu chí trong phiếu).",
              "Nội dung Chương 1 nằm trong bài kiểm tra thường xuyên (trắc nghiệm, cuối TH 2.2) và kiểm tra định kỳ 1 (cuối Chương 3)."])
print("Ch1 – phút LT:", ga)

# ======================================================== ĐÁP ÁN GV
d = new_doc()
title(d, "ĐÁP ÁN VÀ HƯỚNG DẪN CHẤM – CHƯƠNG 1", "CHỈ DÀNH CHO GIÁO VIÊN – không phát cho học viên")
h(d, "TH 1.1. Tự đánh giá năng lực số")
bullets(d, ["Không có đáp án đúng/sai cho bậc tự đánh giá; chấm sự **nhất quán giữa bậc và minh chứng**.",
            "Minh chứng chung chung (“biết dùng máy tính”, “biết tìm trên mạng”) → trừ điểm tiêu chí 2.",
            "So sánh với khung CAND: năng lực **“Thực hiện các hoạt động nghiệp vụ Công an liên quan đến kỹ thuật số”** không có trong khung người học; "
            "**“Vận hành thiết bị và phần mềm”** được tách riêng thành năng lực nền tảng."])
h(d, "TH 1.2. Bảng văn bản – đáp án theo Giáo trình (GV kiểm tra lại tình trạng hiệu lực tại thời điểm dạy)")
table(d, ["STT", "Số hiệu", "Ngày", "Cơ quan"], [
    [1, "57-NQ/TW", "22/12/2024", "Bộ Chính trị"], [2, "03/NQ-CP", "09/01/2025", "Chính phủ"], [3, "193/2025/QH15", "19/02/2025", "Quốc hội"],
    [4, "8473/QĐ-BCA", "19/11/2024", "Bộ Công an"], [5, "02/2025/TT-BGDĐT", "24/01/2025", "Bộ GD&ĐT"], [6, "Luật Dữ liệu (năm 2024)", "[GV tra]", "Quốc hội"],
    [7, "Luật Bảo vệ dữ liệu cá nhân (năm 2025)", "[GV tra]", "Quốc hội"], [8, "Luật An ninh mạng (năm 2025, thay Luật 2018)", "[GV tra]", "Quốc hội"],
    [9, "85/2016/NĐ-CP", "01/7/2016", "Chính phủ"], [10, "147/2024/NĐ-CP", "09/11/2024", "Chính phủ"]], widths=[1.3, 6, 3, 4])
dp(d, "Ô [GV tra]: giáo trình không ghi ngày ban hành; GV tra trước để có đáp án. Chấp nhận ngày thông qua hoặc ngày ký nếu học viên ghi rõ.")
h(d, "TH 1.3. Dịch vụ công")
bullets(d, ["Thông tin thủ tục (thời hạn, lệ phí, mức độ) thay đổi theo thời gian: GV tra trước 1 ngày, lưu ảnh làm đáp án.",
            "Lưu ý an toàn tối thiểu chấp nhận: không cung cấp OTP/mật khẩu; kiểm tra tên miền .gov.vn; đăng xuất trên máy công cộng; không nộp hộ bằng tài khoản người khác.",
            "Học viên đóng vai hướng dẫn: đủ thứ tự bước, nhắc chuẩn bị giấy tờ số hóa, nhắc lưu mã hồ sơ."])
h(d, "BTL 1. Gợi ý chấm")
table(d, ["Lỗi hay gặp", "Trừ / gợi ý"], [
    ["Ảnh còn lộ số định danh, họ tên thật", "Trừ toàn bộ điểm tiêu chí 3; yêu cầu sửa trước khi lưu hành."],
    ["Bước thực hiện sai thứ tự so với cổng", "Trừ tiêu chí 2; cho nhóm mở lại cổng đối chiếu."],
    ["Cảnh báo an toàn chung chung", "Yêu cầu nêu tình huống cụ thể (giả định)."],
    ["Không ghi nguồn, ngày truy cập", "Trừ 0,5 điểm tiêu chí 3."]], widths=[8, 9])
h(d, "Câu hỏi nhanh slide 15")
bullets(d, ["Câu 1: B (6 miền) · Câu 2: B (QĐ 8473/QĐ-BCA) · Câu 3: B (VNeID) · Câu 4: A (Cục A05)."])
save(d, C / "dap-an-GV" / "Dap_an_Chuong_1.docx")
print("Xong chương 1")
