# Đề trắc nghiệm (CHAM-OFFICE)

Mỗi đề là 1 tệp JSON: `On_tap/TNn.json` (ôn tập – làm nhiều lần), `Kiem_tra/KTTNnn.json`, `Thi/THITNnn.json` (1 lần, chỉ báo điểm).

```json
{ "title": "Ôn tập Chương 1", "description": "…", "time_limit_min": 20, "max_score": 10,
  "attempts": 0, "show_answers": true, "shuffle_questions": true, "shuffle_options": true,
  "draw": 20,                       // hoặc {"1": 10, "2": 10} rút theo chương; bỏ trống = làm toàn bộ
  "questions": [ { "id": "C1-01", "chapter": 1, "level": "NB", "q": "Câu hỏi…",
                   "options": ["Đúng", "Sai 1", "Sai 2", "Sai 3"], "answer": 0 } ] }
```

- `answer` là chỉ số phương án đúng (0 = phương án đầu). Phương án được xáo cho từng học viên.
- Bộ kiểm tra / thi luôn: 1 lần làm, không xem đáp án, giờ tính ở máy chủ, hết giờ tự nộp phần đã lưu.
- Bộ giáo án trung cấp sinh các tệp này từ `cong-cu/lib_ngan_hang.py`; sửa câu hỏi ở đó rồi chạy `gen_cham_office.py`.
