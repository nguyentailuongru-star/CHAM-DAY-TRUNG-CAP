"""Cấu hình chung cho lõi chấm (Python)."""
import os
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DATA_DIR = Path(os.environ.get("CHAM_DATA_DIR", ROOT / "data"))   # đổi được để chạy bản thử

# Bài Word: data/MS_word/Thuc_hanh_Word/Wx.docx (đáp án), data/MS_word/question/Wx.jpg (ảnh đề có ghi chú)
WORD_DIR = Path(os.environ.get("GRADER_WORD_DIR", DATA_DIR / "MS_word"))
ANSWER_KEY_DIR = WORD_DIR / "Thuc_hanh_Word"
QUESTION_DIR = WORD_DIR / "question"
# Bài Excel: mỗi file Exx.xlsx gồm sheet 1 = đáp án, sheet 2 = bảng thô (đề), sheet 3 = câu hỏi
EXCEL_DIR = Path(os.environ.get("GRADER_EXCEL_DIR", DATA_DIR / "MS_excel" / "Thuc_hanh_excel"))
# Bài PowerPoint: mỗi file PPn.pptx là bài trình chiếu mẫu (đáp án)
PPT_DIR = Path(os.environ.get("GRADER_PPT_DIR", DATA_DIR / "MS_power_point" / "Thuc_hanh_PPTX"))
CRITERIA_DIR = Path(os.environ.get("CHAM_CRITERIA_DIR", ROOT / "criteria"))

# Các bộ bài: thực hành / kiểm tra / thi KTHP cho từng loại. Mã bài xác định bộ bài (và thư mục):
#   Word  W1 · KTW01 · KTHPW01   Excel  E01 · KTE01 · KTHP01   PowerPoint  PP1 · KTP01 · KTHPP01
# (giữ đồng bộ với server/config.js)
SETS = [
    ("word", re.compile(r"^W\d{1,3}$"), ANSWER_KEY_DIR, ".docx"),
    ("word", re.compile(r"^KTW\d{2,3}$"), WORD_DIR / "Kiem_tra_Word", ".docx"),
    ("word", re.compile(r"^KTHPW\d{2,3}$"), WORD_DIR / "THI_KTHP_WORD", ".docx"),
    ("excel", re.compile(r"^E\d{2,3}$"), EXCEL_DIR, ".xlsx"),
    ("excel", re.compile(r"^KTE\d{2,3}$"), DATA_DIR / "MS_excel" / "Kiem_tra_excel", ".xlsx"),
    ("excel", re.compile(r"^KTHP\d{2,3}$"), DATA_DIR / "MS_excel" / "THI_KTHP_EXCEL", ".xlsx"),
    ("ppt", re.compile(r"^PP\d{1,3}$"), PPT_DIR, ".pptx"),
    ("ppt", re.compile(r"^KTP\d{2,3}$"), DATA_DIR / "MS_power_point" / "Kiem_tra_PPTX", ".pptx"),
    ("ppt", re.compile(r"^KTHPP\d{2,3}$"), DATA_DIR / "MS_power_point" / "THI_KTHP_PPTX", ".pptx"),
]


def _set_of(exercise: str):
    for s in SETS:
        if s[1].match(exercise or ""):
            return s
    return None


def kind_of(exercise: str) -> str:
    """'word' | 'excel' | 'ppt' theo mã bài (mặc định word)."""
    s = _set_of(exercise)
    return s[0] if s else "word"


def src_path(exercise: str) -> Path:
    """File đáp án/đề của bài. Mã bài lạ -> đường dẫn không tồn tại trong thư mục thực hành Word."""
    s = _set_of(exercise)
    if not s:
        return ANSWER_KEY_DIR / f"{exercise}.docx"
    return s[2] / f"{exercise}{s[3]}"

# Thư mục chứa file đang chấm. PHẢI thêm thư mục này vào Trusted Locations của Word
# (xem README) để Word không mở file ở Protected View.
WORK_DIR = Path(os.environ.get("GRADER_WORK_DIR", DATA_DIR / "work"))

# Thời gian tối đa (giây) cho mỗi file. Quá thời gian -> kill WINWORD.EXE của worker.
FILE_TIMEOUT = int(os.environ.get("GRADER_TIMEOUT", "30"))

# Số tiến trình Word giữ sẵn (dùng ở giai đoạn 3).
WORKER_COUNT = int(os.environ.get("GRADER_WORKERS", "2"))

# Dung sai mặc định
TOL_FONT_SIZE_PT = 0.5
TOL_LENGTH_CM = 0.1
TOL_TAB_CM = 0.1

for _d in (WORK_DIR,):
    _d.mkdir(parents=True, exist_ok=True)
