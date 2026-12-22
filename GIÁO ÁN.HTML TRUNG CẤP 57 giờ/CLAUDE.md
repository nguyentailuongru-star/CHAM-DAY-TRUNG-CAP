# Bộ giáo án HTML – Tin học trình độ trung cấp (TC.K2.01TH, 57 giờ)

Đơn vị phụ trách: Khoa 2. Nguồn nội dung là 2 tệp ở thư mục gốc: `GIÁO TRÌNH TRUNG CẤP.docx` và `Trung cấp-CTMH Tin học 2026 (Dự thảo).docx`. Không di chuyển, không sửa 2 tệp này.
Khuôn mẫu gốc là bộ đại học: `E:\ADMIN-GDRIVE\CÔNG VIỆC 2026-2027\GIÁO ÁN .HTML 2.08 ĐẠI HỌC CQ 105 giờ`.

## Nguyên tắc: mọi thứ được sinh bằng script
- Mọi tệp trong `chuong-*/`, `07_kiem-tra-thi/` và `index.html` đều do script trong `cong-cu/` sinh ra. Muốn sửa lâu dài thì sửa script rồi sinh lại, đừng sửa tệp đầu ra (lần sinh sau sẽ ghi đè).
- Chạy lệnh: `cd cong-cu && PYTHONIOENCODING=utf-8 python chay_tat_ca.py --kiem-tra`. Bắt buộc có PYTHONIOENCODING, nếu không console cp1252 sẽ lỗi khi in tiếng Việt.
- Có thể chạy riêng từng script:
  - `gen_ch1.py` … `gen_ch5.py`: từng chương;
  - `gen_kiem_tra.py`: đề KTTX, KTĐK1, KTĐK2, đề thi, ngân hàng câu hỏi;
  - `gen_index.py`: trang mục lục;
  - `gen_cham_office.py`: sinh gói cho nền tảng CHAM-OFFICE vào `E:\GITHUB-PROGRAM\CHAM-OFFICE-TRUNG-CAP` (không ghi vào ADMIN-GDRIVE). Gói gồm bài chấm W/E/PP, bài kiểm tra KTW/KTE/KTP/KTHP, trắc nghiệm TN/KTTN/THITN, bản chép học liệu và `khoa-hoc.json` (lộ trình). Chạy qua `chay_tat_ca.py --cham-office`; thêm `--kiem-tra` để sinh tiêu chí Word và chấm thử mỗi bài mẫu, bài nào cũng phải đạt điểm tối đa.
- Ngân hàng 200 câu nằm ở `lib_ngan_hang.py`. Văn bản hành chính dùng ở TH 5.2, KTĐK2 và đề thi nằm ở `lib_vanban.py`. Bộ số liệu giả định của từng đề nằm ở `DE_DU_LIEU` trong `lib_du_lieu.py`.
- Mã nguồn nền tảng (`E:\GITHUB-PROGRAM\CHAM-OFFICE`, nhánh `trung-cap-trac-nghiem`) đã có thêm loại bài trắc nghiệm (`server/quiz.js`) và trang lộ trình (`server/course.js`, `public/hoc-lieu.html`).
- Cấu hình chung nằm trong `cau_hinh.py`: PHAN_BO giờ từng chương, TEN_CHUONG, PHUT_LT=45, PHUT_TH=60, XN.
- Dữ liệu cơ sở giả định dùng chung cho TH 5.4, BTL 5B, KTĐK2 và đề thi nằm trong `lib_du_lieu.py`. Các hàm `cong_thuc` / `tinh` ở đây phải luôn cho cùng kết quả.

## Mỗi chương có
- `bai-giang/Chuong_N_*.html`: slide tự chứa. Tổng phút slide của mỗi giờ LT phải đúng 45; script có assert kiểm tra.
- `bai-giang/Giao_an_Chuong_N.docx`.
- `thuc-hanh/TH_*.html`, `BTL_*.html`: phiếu A4, tối đa 2 trang. Liên kết `tep-mau/...` tự thành nút tải.
- `tep-mau/`: tệp cho học viên.
- `dap-an-GV/`: chỉ dành cho GV, có `.htaccess` chặn truy cập. Thư mục `07_kiem-tra-thi/` và `cong-cu/` cũng bị chặn.

## Quy ước nội dung
- Không bịa tiêu chuẩn, số liệu hay số hiệu văn bản. Chưa chắc thì gắn `XN` (`[CẦN GV XÁC NHẬN]`) và ghi thêm vào `CAN-KIEM-TRA.md`.
- Dữ liệu tự tạo phải ghi "giả định" (tên tệp có `_GIA_DINH`). Không dùng dữ liệu cá nhân thật.
- Tương thích Office 2013 ở phòng máy: tệp mẫu và đáp án không dùng IFS, XLOOKUP, FILTER, mà dùng IF lồng hoặc VLOOKUP. IFS chỉ được giới thiệu trên slide, kèm ghi chú.
- Ghi chú dành cho GV (say/ask của slide) không bao giờ hiện trong HTML của học viên; chúng chỉ nằm trong giáo án .docx.
- Ví dụ chuyên ngành ưu tiên PCCC và CNCH.

## Kiểm tra sau khi sửa
- `chay_tat_ca.py --kiem-tra` kiểm tra:
  - slide không tràn ở 1366×768 và 1920×1080;
  - phiếu không quá 2 trang A4.
- Tệp Excel đáp án: mở lại bằng Excel (win32com) để tính lại, rồi so với giá trị Python tính ra.
- Văn bản hành chính mẫu (TH 5.2): xuất PDF bằng Word, xem lại thể thức và kiểm tra vẫn vừa 1 trang.
