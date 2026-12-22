# Hướng dẫn sử dụng bộ giáo án Tin học trung cấp (57 giờ)

Mã môn TC.K2.01TH, 2 tín chỉ: LT 9 · TH 26 · BTL 18 · KT 4. Đơn vị phụ trách: Khoa 2.

## 1. Mở bộ giáo án
- Mở `index.html` bằng Chrome hoặc Edge. Trang này dẫn tới bài giảng và phiếu thực hành của 5 chương.
- Bộ này chạy được không cần Internet: mỗi tệp slide là một tệp HTML độc lập.

| Chương | Nội dung | LT | TH | BTL | KT |
|---|---|---|---|---|---|
| 1 | Nhận thức chung về năng lực số và chuyển đổi số | 1 | 3 | 2 | – |
| 2 | Khai thác dữ liệu, thông tin; giao tiếp và hợp tác | 2 | 4 | 2 | (KTTX 20 phút trong TH 2.2) |
| 3 | Sáng tạo nội dung số và giải quyết vấn đề | 2 | 4 | 5 | KTĐK1: 2 giờ |
| 4 | Ứng dụng AI và an toàn thông tin | 2 | 4 | 2 | – |
| 5 | Tin học văn phòng cơ bản (Word, Excel, PowerPoint) | 2 | 11 | 7 | KTĐK2: 2 giờ |

## 2. Trình chiếu bài giảng
- Phím → hoặc Space: sang slide sau. Phím ←: lùi lại. Phím F: toàn màn hình.
- Mỗi giờ lý thuyết (45 phút) đã chia thời lượng sẵn cho từng slide. Số phút ghi trong giáo án.
- Lời giảng và câu hỏi gợi ý cho từng slide nằm trong `bai-giang/Giao_an_Chuong_N.docx`. Học viên không nhìn thấy phần này trên slide.

## 3. Thực hành và bài tập lớn
- Phiếu nằm trong `chuong-N/thuc-hanh/`. Có thể in ra (A4, tối đa 2 trang) hoặc để học viên mở trực tiếp.
- Nút tải trên phiếu lấy tệp mẫu trong `chuong-N/tep-mau/`. Các tệp có chữ `GIA_DINH` chứa dữ liệu giả định, chỉ dùng cho luyện tập.
- Đáp án, bài giải mẫu và barem nằm trong `chuong-N/dap-an-GV/`. **Đừng chép thư mục này cho học viên.** Khi đưa lên máy chủ web, tệp `.htaccess` sẽ chặn truy cập vào đó.

## 4. Kiểm tra và thi (thư mục `07_kiem-tra-thi/`, chỉ GV dùng)
- KTTX, KTĐK1, KTĐK2 và đề thi mẫu: mỗi loại có 2 đề (01, 02), kèm tệp dữ liệu cho phần thực hành.
- `Ke_hoach_va_ma_tran_danh_gia.docx`: kế hoạch, hệ số, ma trận đề.
- Đáp án nằm trong `07_kiem-tra-thi/dap-an-GV/`.
- Ngân hàng 200 câu trắc nghiệm (mỗi chương 40 câu) có ở cả bản Word và bản Excel; GV có thể lọc theo chương và mức độ.
- **Trước khi dùng đề thật**, cần thẩm định câu hỏi và rút đề từ những câu chưa dùng cho kiểm tra (xem CAN-KIEM-TRA.md, mục D).

## 5. Sửa nội dung
- **Sửa nhanh trên web:** mở `editor.php` trên máy chủ có PHP, đăng nhập bằng mật khẩu (chuỗi băm lưu trong `.editor_auth.php`; bộ này đang dùng chung mật khẩu với bộ đại học, nên đổi sang mật khẩu riêng). Lưu ý: nếu sau đó chạy lại công cụ sinh thì những chỗ đã sửa bằng editor sẽ bị ghi đè.
- **Sửa lâu dài:** sửa script trong `cong-cu/` (ví dụ `gen_ch3.py` cho Chương 3), rồi chạy:
  ```
  cd cong-cu
  set PYTHONIOENCODING=utf-8
  python chay_tat_ca.py --kiem-tra
  ```
  Cần Python 3 với các gói python-docx, openpyxl và playwright (playwright chỉ cần cho bước kiểm tra).

## 6. Trước khi đưa vào giảng dạy
Xem `CAN-KIEM-TRA.md`. Trong đó liệt kê các mục được gắn **[CẦN GV XÁC NHẬN]** và các đề xuất cần Khoa duyệt.

## 7. Dạy và chấm trên nền tảng CHAM-OFFICE
Bộ giáo án có thể chạy trên nền tảng web chấm bài Office tự động (`E:\GITHUB-PROGRAM\CHAM-OFFICE`, nhánh `trung-cap-trac-nghiem`). Trên nền tảng này có sẵn học liệu, bài trắc nghiệm và bài chấm tự động.

**Sinh gói** (sinh lại mỗi khi sửa giáo án):
```
cd cong-cu
set PYTHONIOENCODING=utf-8
python chay_tat_ca.py --kiem-tra --cham-office
```
- Gói được ghi ra `E:\GITHUB-PROGRAM\CHAM-OFFICE-TRUNG-CAP`.
- Có `--kiem-tra` thì công cụ sinh thêm tiêu chí chấm Word. Bước này cũng cho chấm thử từng bài mẫu và mỗi bài phải đạt điểm tối đa. Lần sinh đầu tiên bắt buộc phải có `--kiem-tra`.

**Chạy:**
1. Mở `chay_cham_office.bat` trên máy GV. Muốn dừng thì mở `dung_cham_office.bat`.
2. Học viên vào `http://<IP máy GV>:8081`.
3. GV vào `http://localhost:8081/teacher.html`. Mật khẩu mặc định là `giaovien`; vào Cài đặt đổi ngay.
4. Máy GV cần cài Office 2013 trở lên, Node.js và Python có pywin32, rapidfuzz.

**Học viên làm bài nào trên nền tảng:**

| Bài trên nền tảng | Gắn với | Cách chấm |
|---|---|---|
| W1, W2 | TH 5.1, TH 5.2 | Word, chấm tự động |
| E01 | TH 5.4 | Excel. Hệ thống đổi số liệu của bài để công thức gõ tay không lọt qua được. |
| PP1 | TH 5.6 | PowerPoint, chấm tự động. Có 3 yêu cầu bắt buộc: tự chuyển slide sau 5 giây; slide 2 có hiệu ứng xuất hiện; slide 3 có Float In và Float Out. |
| TN1–TN5, TN6 | Ôn tập từng chương / ôn tập tổng hợp | Trắc nghiệm, làm không giới hạn số lần, có xem đáp án |
| KTTN01, KTTN02 | KTTX, KTĐK1 | Trắc nghiệm, làm 1 lần, có giờ, không hiện đáp án |
| KTW/KTE/KTP 01–02 | KTĐK2 | Mỗi đề gồm 3 bài: Word, Excel, PowerPoint |
| THITN01, KTHPW/KTHP 01–02 | Đề thi mẫu | Trắc nghiệm, kèm bài Word và bài Excel |

**Các menu trên nền tảng:**
- **GV → Giảng dạy → Lộ trình môn học**
  - Mở hoặc đóng từng chương cho học viên.
  - Mở slide, phiếu, giáo án và đáp án; xem thống kê điểm từng bài.
  - Chuyển nhanh sang ô quản lý bài.
- **GV → nhóm Trắc nghiệm:** xem và sửa đề (tệp JSON), xem tỉ lệ đúng của từng câu, xem số học viên đang làm bài.
- **GV → Cài đặt → Phát đề:** mở bộ Kiểm tra hoặc Thi rồi phát đề 01/02. Phát đề KTĐK2 ở chế độ "lần lượt", để mỗi học viên nhận cùng một số đề ở cả 3 bài Word, Excel, PowerPoint.
- **Học viên → Lộ trình học:**
  - Chỉ hiện các chương GV đã mở.
  - Có phiếu, tệp mẫu và nút vào bài chấm, kèm điểm đã đạt.
  - Học viên không mở được đáp án, giáo án và thư mục `07_kiem-tra-thi/`.

**Trình tự một buổi học:**
1. GV mở chương và trình chiếu bài giảng từ Lộ trình môn học.
2. Học viên mở phiếu, tải tệp mẫu, làm bài rồi nộp. Điểm và lỗi hiện ngay sau khi nộp.
3. Cuối chương, học viên làm bài ôn tập trắc nghiệm.
4. Đến buổi kiểm tra, GV phát đề, mở bộ Kiểm tra, rồi đóng bộ này khi hết giờ.

Phiếu in vẫn dùng được như trước. Một số yêu cầu máy không chấm, GV chấm bổ sung bằng barem: đường kẻ, xuất PDF, tên tệp, lọc và sắp xếp (xem CAN-KIEM-TRA.md, mục F).
