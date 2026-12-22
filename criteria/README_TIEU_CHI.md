# Định dạng file tiêu chí (criteria/Wx.json)

```json
{
  "exercise": "W2",
  "title": "Biên bản",
  "max_score": 10,              // điểm quy đổi cuối cùng
  "match_threshold": 60,        // độ giống nội dung tối thiểu (0-100) để ghép 1 đoạn bài làm với đáp án
  "tolerance": { "size": 0.5, "length_cm": 0.1, "tab_cm": 0.1 },
  "criteria": [ { ...tiêu chí... } ]
}
```

## Một tiêu chí

| Khóa | Ý nghĩa |
|---|---|
| `id` | mã ngắn, không dấu |
| `description` | mô tả tiếng Việt (hiện cho sinh viên) |
| `points` | điểm của tiêu chí (tổng các tiêu chí được quy đổi về `max_score`) |
| `scope` | phạm vi áp dụng – xem dưới |
| `checks` | danh sách thuộc tính cần kiểm |
| `scoring` | `"proportional"` (mặc định: điểm theo tỉ lệ số mục đạt) hoặc `"all_or_nothing"` |

### Phạm vi (`scope`) — luôn tham chiếu tới đoạn trong **file đáp án**

- `{"texts": ["Địa điểm", "Chủ trì"]}` – các đoạn đáp án **bắt đầu bằng** chuỗi này (phân biệt hoa/thường).
  Thêm `"match": "contains"` để tìm chuỗi nằm trong đoạn; `"all": true` để lấy mọi đoạn trùng (vd "Họ và tên").
- `{"region": {"from": "Ghi chú", "to": "5 Ghi chức vụ"}}` – từ đoạn bắt đầu bằng `from` đến đoạn bắt đầu bằng `to`
  (bỏ `to` = đến hết văn bản). Đoạn trống bị bỏ qua.
- `{"document": true}` – kiểm tra cấp tài liệu (trang, bảng).

Sau đó hệ thống tự tìm đoạn tương ứng trong bài làm theo **độ giống nội dung**, nên sinh viên gõ sai thứ tự dòng
vẫn được chấm đúng dòng.

### Kiểm tra (`checks`)

Mỗi mục: `{"property": "...", "value": ..., "tolerance": ...}`. `"value": "$key"` = lấy đúng giá trị trong file đáp án.
Thêm `"only": ["THƯ KÝ"]` để mục chỉ áp cho một số dòng trong phạm vi.
Thêm `"part": "\\(.*\\)"` (biểu thức chính quy) để chỉ xét phần chữ khớp trong đoạn (cho đậm/nghiêng/gạch chân/cỡ/phông).

| property | value | Ghi chú |
|---|---|---|
| `font` | `"Times New Roman"` | |
| `size` | `12` | dung sai mặc định ±0,5pt |
| `bold`, `italic`, `underline` | `true`/`false` | mọi ký tự (không kể khoảng trắng) phải đạt |
| `alignment` | `left` / `center` / `right` / `justify` | |
| `left_indent_cm`, `right_indent_cm`, `first_line_cm`, `hanging_cm` | số (cm) | ±0,1cm |
| `space_before_pt`, `space_after_pt` | số (pt) | ±0,1cm (≈2,8pt) |
| `line_spacing` | `{"rule":"multiple","lines":1.5}` hoặc `{"rule":"exactly","value_pt":18}` | |
| `dot_leader_tab` | vị trí cm, vd `16` | **Quy tắc đặc biệt**: đúng khi có tab stop tại vị trí đó với leader dấu chấm, có ký tự Tab, và KHÔNG có dấu chấm gõ tay |
| `tab_stop` | `{"pos_cm":16,"align":"right","leader":"dots"}` | tab bất kỳ |
| `superscript`, `subscript` | danh sách chuỗi, vd `["1"]` hoặc `"$key"` | các chuỗi phải là chỉ số trên/dưới |
| `no_hand_dots` | `true` | không được có chuỗi "....." gõ tay |
| `page.paper` / `page.orientation` / `page.margin_top_cm` … | (scope document) | lề ±0,1cm |
| `table.count` | (scope document) | số bảng tối thiểu |

## Sinh tiêu chí nháp

```
python grader/make_criteria.py W3          # -> criteria/W3.draft.json
```
Mở file nháp, xóa các tiêu chí không cần, gộp các dòng cùng yêu cầu vào một tiêu chí, sửa `points`,
rồi lưu thành `criteria/W3.json`.
