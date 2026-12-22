# Gói chấm tự động – Tin học trình độ trung cấp

Sinh tự động bởi `cong-cu/gen_cham_office.py` của bộ giáo án (đừng sửa tay: lần sinh sau ghi đè, trừ `data/app.db`,
`data/access.json`, bài nộp và cài đặt của giáo viên).

- Chạy: `chay_cham_office.bat` → học viên http://<máy GV>:8081, giáo viên http://localhost:8081/teacher.html
  (mật khẩu mặc định `giaovien` – đổi ngay ở Cài đặt).
- Gói chạy độc lập: `server/` (Node, có sẵn `node_modules`) và `grader/` (Python) được chép từ `E:\GITHUB-PROGRAM\CHAM-OFFICE`
  (nhánh `trung-cap-trac-nghiem`) mỗi lần sinh gói. Sửa nền tảng thì sửa ở `E:\GITHUB-PROGRAM\CHAM-OFFICE` rồi sinh lại gói.
- Máy chạy cần: Node.js, Python 3 + `pip install -r grader\requirements.txt`, Office 2013 trở lên.
- Tài khoản: giáo viên chỉ có **mật khẩu** (không có tên đăng nhập), học viên do giáo viên tạo ở menu **Sinh viên**.
- Thêm thư mục `E:\GITHUB-PROGRAM\CHAM-OFFICE-TRUNG-CAP\data\work` vào **Trusted Locations** của Word, Excel, PowerPoint (File → Options → Trust Center)
  để Office không mở bài nộp ở Protected View.
- Quy trình trên lớp: Giáo viên → **Lộ trình môn học** (mở chương, trình chiếu, phiếu, đáp án) → học viên vào **Lộ trình học**
  (phiếu, tệp mẫu) → làm bài chấm tự động → ôn tập trắc nghiệm → kiểm tra (Cài đặt → Phát đề, mở bộ Kiểm tra).
