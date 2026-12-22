"""Hàm chấm cấp cao: grade_file(exercise, path). Đáp án được trích xuất 1 lần rồi lưu cache
(tự làm mới khi file đáp án thay đổi)."""
from __future__ import annotations

import hashlib
import json
import os

import config
from extract_cli import extract_file
from grading import grade, load_criteria
from word_extract import WordInstance

KEY_CACHE_DIR = config.DATA_DIR / "cache" / "keys"
KEY_CACHE_DIR.mkdir(parents=True, exist_ok=True)


def _fingerprint(path) -> str:
    return hashlib.sha1(path.read_bytes()).hexdigest()


def key_extract(exercise: str, word: WordInstance | None = None) -> dict:
    src = config.src_path(exercise)
    if not src.exists():
        raise FileNotFoundError(f"Chưa có file đáp án {src.name}")
    fp = _fingerprint(src)
    cache = KEY_CACHE_DIR / f"{exercise}.json"
    if cache.exists():
        try:
            data = json.loads(cache.read_text(encoding="utf-8"))
            if data.get("_fingerprint") == fp:
                return data
        except Exception:
            pass
    data = extract_file(src, word=word)
    data["_fingerprint"] = fp
    tmp = cache.with_suffix(f".{os.getpid()}.tmp")   # ghi nguyên tử: nhiều worker có thể cùng ghi
    tmp.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    os.replace(tmp, cache)
    return data


def grade_file(exercise: str, path, word: WordInstance | None = None) -> dict:
    criteria = load_criteria(exercise)
    key = key_extract(exercise, word)
    student = extract_file(path, word=word)
    result = grade(student, key, criteria)
    result["elapsed_extract_s"] = student.get("elapsed_s")
    return result
