# Các mục cần GV / Khoa xác nhận trước khi sử dụng

Mỗi mục ghi: nội dung cần xác nhận, nơi xuất hiện, và phần sẽ sửa (trong `cong-cu/`) nếu mục đó thay đổi. Sửa xong thì chạy `python chay_tat_ca.py --kiem-tra`.

## A. Đề xuất về tổ chức dạy học (CTMH chưa quy định)
1. **Quy đổi giờ:** 1 giờ LT = 45 phút; 1 giờ TH, BTL, KT = 60 phút. Sửa ở `cau_hinh.py` (PHUT_LT, PHUT_TH). Nếu đổi số phút LT thì phải chia lại phút cho các slide.
2. **Vị trí và hình thức kiểm tra:**
   - KTTX: 20 câu trắc nghiệm trong 20 phút, làm ở cuối TH 2.2.
   - KTĐK1: 2 giờ ở cuối Chương 3 (30 câu trắc nghiệm + thực hành).
   - KTĐK2: 2 giờ thực hành Word, Excel, PowerPoint ở cuối Chương 5.

   Sửa ở `gen_kiem_tra.py`, `gen_ch2.py`, `gen_ch3.py`, `gen_ch5.py`.
3. **Thi kết thúc môn:** đề xuất hình thức kết hợp, gồm 40 câu trắc nghiệm (40 phút, 4 điểm) và thực hành Word, Excel (50 phút, 6 điểm), tổng 90 phút. Cần đối chiếu với quy định thi của Học viện. Sửa ở `gen_kiem_tra.py`.
4. **Điều kiện dự thi và cách tính điểm trung bình kiểm tra:** cần đối chiếu theo quy chế đào tạo trung cấp hiện hành, nằm trong `Ke_hoach_va_ma_tran_danh_gia.docx`. Hệ số đang dùng theo CTMH: KTTX ×1, KTĐK ×2; điểm môn = 40% kiểm tra + 60% thi.
5. **BTL 3 (5 giờ):** đề xuất chia 2 buổi, gồm 3 giờ sản xuất và 2 giờ hậu kỳ, trình bày.

## B. Nội dung chuyên môn cần đối chiếu
6. **Bậc năng lực mục tiêu:** CTMH ghi "bậc 4/6", giáo trình ghi "bậc 4/8". Chỗ xuất hiện: Chương 1, slide 5, 6, 12.
7. **Tên và mức độ trực tuyến của các thủ tục PCCC, CNCH trên Cổng DVC (Bộ Công an):** nội dung ở Chương 1 và TH 1.3. Cần tra trên cổng thật vào thời điểm dạy.
8. **Tình trạng hiệu lực của các văn bản pháp luật** mà giáo trình trích dẫn (Chương 1 và Chương 2, slide 22). Lấy số hiệu theo giáo trình, đối chiếu lại trên CSDL quốc gia về văn bản pháp luật.
9. **Đáp án TH 4.1, phần khuyến cáo an toàn PCCC:** tệp "đầu ra AI" giả định có cài 3 lỗi (113 thay cho 114; khuyên dùng thang máy khi có cháy; nguồn "Sổ tay… 2019" bịa). Các câu còn lại theo khuyến cáo phổ biến; cần đối chiếu với hướng dẫn chính thức hiện hành.
10. **Định mức m²/bình chữa cháy** trong `lib_du_lieu.py` (DINH_MUC: KD 50, NH 40, NT 50, XU 30, VP 75) là **giả định**, chỉ dùng để luyện hàm Excel. Đây không phải tiêu chuẩn kỹ thuật, nên GV cần nói rõ điều này với học viên.

## C. Điều kiện phòng máy
11. **Phiên bản Office:** tệp mẫu và đáp án đã viết để chạy được trên Office 2013 (dùng IF lồng, không dùng IFS). Hàm IFS chỉ có từ Excel 2019 / Microsoft 365 và chỉ được giới thiệu trên slide. Nếu phòng máy đã có Office mới hơn thì có thể cho học viên dùng IFS.
12. Các thao tác ở TH 5.3 (mục lục, bảo vệ tài liệu) và TH 5.5 (xuất PDF, đặt mật khẩu) đã viết theo menu Office 2013–2019. Với phiên bản khác thì cần kiểm tra lại tên menu.

## D. Ngân hàng câu hỏi
13. Ngân hàng đã được bổ sung lên **200 câu, mỗi chương 40 câu**: 100 câu cũ và 100 câu mới, câu nào cũng bám theo nội dung giáo trình. Đáp án đúng được phân bố A43 · B54 · C53 · D50.
    - Ở 100 câu mới, các phương án được viết dài tương đương nhau. Đáp án đúng là phương án dài nhất trong 31% số câu, gần mức ngẫu nhiên (khoảng 25%).
    - 100 câu cũ vẫn lệch: đáp án đúng là phương án dài nhất trong 67% số câu. GV nên rà lại và viết dài thêm các phương án sai của nhóm này.
    - Mọi câu hỏi cần được thẩm định trước khi dùng cho thi chính thức. Lưu ý riêng các câu về số hiệu, ngày ban hành văn bản: lấy theo giáo trình, cần đối chiếu lại tình trạng hiệu lực.
14. Đề thi mẫu vẫn rút từ chung ngân hàng với KTTX và KTĐK1. Hiện có 25/70 câu của 2 đề thi mẫu trùng với câu đã dùng trong các đề kiểm tra. Khi tổ chức thi thật, nên rút đề từ những câu chưa dùng cho kiểm tra, hoặc tách thành ngân hàng riêng.

## E. Vận hành web
15. Mật khẩu `editor.php`: tệp `.editor_auth.php` được chép từ bộ đại học, nên hai bộ đang dùng chung mật khẩu. Nên tạo chuỗi băm mới, ví dụ bằng `php -r "echo password_hash('MAT_KHAU_MOI', PASSWORD_DEFAULT);"`.
16. Việc chặn `dap-an-GV/`, `07_kiem-tra-thi/` và `cong-cu/` bằng `.htaccess` chỉ có tác dụng trên máy chủ Apache. Nếu chép bộ giáo án qua USB hoặc ổ chung thì phải tự bỏ các thư mục này ra.

## F. Chấm tự động trên CHAM-OFFICE (đề xuất, cần Khoa duyệt)
17. **Quy đổi điểm KTĐK2 trên nền tảng (đề xuất):** điểm = Word × 0,4 + Excel (thang 4) + PowerPoint × 0,2, thang 10. Nếu Khoa quy định hệ số khác thì sửa lại phần đáp án trong `gen_kiem_tra.py` và `max_score` trong `gen_cham_office.py`.
18. **Bài trắc nghiệm trên nền tảng rút ngẫu nhiên từ toàn bộ ngân hàng 200 câu:**
    - KTTN01 lấy 10 câu chương 1 và 10 câu chương 2;
    - KTTN02 lấy 30 câu;
    - THITN01 lấy 40 câu.
    Vì vậy, đề thi trắc nghiệm có thể trùng câu với đề kiểm tra và với bài ôn tập TN1–TN6 (xem mục 14). Thi thật nên dùng ngân hàng riêng, sửa trong `TRAC_NGHIEM/Thi/THITN01.json`.
19. Thời gian làm bài và số lần làm là đề xuất, cần Khoa duyệt:
    - KTTN01: 20 phút;
    - KTTN02: 30 phút;
    - THITN01: 40 phút;
    - mỗi bài kiểm tra/thi chỉ làm 1 lần;
    - bài ôn tập làm không giới hạn.
20. **Phát đề KTĐK2 và đề thi:** chọn chế độ "lần lượt" ở cả 3 bộ (Word, Excel, PowerPoint), để học viên nhận cùng số đề 01/02 ở cả 3 phần. Sau khi phát cần kiểm tra lại danh sách.
21. **Những yêu cầu máy không chấm**, GV chấm bổ sung theo barem:
    - đường kẻ dưới quốc hiệu và tên cơ quan (TH 5.2);
    - xuất PDF, tên tệp nộp;
    - lọc và sắp xếp dữ liệu Excel;
    - in đậm một phần đoạn văn, ví dụ cụm "Thứ nhất…" ở TH 5.1.
    Thang điểm Word trên nền tảng dùng chung cho mọi bài. Điểm máy chấm chỉ là điểm phần thao tác có thể kiểm tra tự động.
22. **Lộ đề Word:** máy chấm so bài nộp với tệp đáp án mẫu. Trang đề cho học viên chỉ được ghi yêu cầu, không được kèm ảnh hay bản xem trước của tệp đáp án.
23. **Vận hành máy chấm:**
    - Đổi mật khẩu GV mặc định `giaovien` ngay lần đầu.
    - Thêm `E:\GITHUB-PROGRAM\CHAM-OFFICE-TRUNG-CAP\data\work` vào Trusted Locations của Word, Excel và PowerPoint.
    - Mở Word bằng tay một lần trên máy chấm để tắt hộp thoại kích hoạt.
    - Tiêu chí chấm Word chỉ được sinh khi chạy `--cham-office --kiem-tra`. Sau khi sửa TH 5.1, TH 5.2, KTĐK2 hay đề thi phải chạy lại với `--kiem-tra`.
24. Nhánh `trung-cap-trac-nghiem` của CHAM-OFFICE chưa commit. Trước khi gộp vào nhánh chính, người quản lý mã nguồn nền tảng cần xem lại.
