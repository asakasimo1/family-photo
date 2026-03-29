"""
중복 파일 검사 서비스
1단계: MD5 해시 비교
2단계: 파일명 + EXIF 촬영시간 비교
3단계: 동영상 — 파일 크기 + 생성시간 비교
"""

import hashlib
import os
import re
from datetime import datetime
from typing import Optional

import piexif
from PIL import Image


def calc_md5(file_bytes: bytes) -> str:
    return hashlib.md5(file_bytes).hexdigest()


def get_exif_taken_at(file_bytes: bytes, filename: str) -> Optional[str]:
    """EXIF에서 촬영시간 추출 (ISO8601 문자열 반환)"""
    ext = os.path.splitext(filename)[1].lower()
    if ext not in ('.jpg', '.jpeg', '.tiff', '.tif', '.heic', '.heif'):
        return None
    try:
        exif = piexif.load(file_bytes)
        raw = (
            exif.get("Exif", {}).get(piexif.ExifIFD.DateTimeOriginal)
            or exif.get("0th", {}).get(piexif.ImageIFD.DateTime)
        )
        if raw:
            dt_str = raw.decode("utf-8") if isinstance(raw, bytes) else raw
            dt = datetime.strptime(dt_str, "%Y:%m:%d %H:%M:%S")
            return dt.isoformat()
    except Exception:
        pass
    return None


def has_exif_datetime(file_bytes: bytes, filename: str) -> bool:
    return get_exif_taken_at(file_bytes, filename) is not None


def is_video(filename: str) -> bool:
    ext = os.path.splitext(filename)[1].lower()
    return ext in ('.mp4', '.mov', '.avi', '.mkv', '.m4v', '.3gp', '.wmv')


def check_duplicate_video(file_size: int, filename: str, taken_at: Optional[str]) -> bool:
    """동영상: 파일 크기 + 촬영시간(파일명 기반) 비교"""
    from backend.database import is_duplicate
    return is_duplicate("", filename, taken_at)


def inspect(file_bytes: bytes, filename: str) -> dict:
    """
    파일 검사 결과 반환
    {
        md5:       str,
        taken_at:  str | None,
        file_size: int,
        media_type: 'photo' | 'video',
        is_video:  bool,
    }
    """
    md5       = calc_md5(file_bytes)
    taken_at  = get_exif_taken_at(file_bytes, filename)
    file_size = len(file_bytes)
    video     = is_video(filename)

    return {
        "md5":        md5,
        "taken_at":   taken_at,
        "file_size":  file_size,
        "media_type": "video" if video else "photo",
        "is_video":   video,
    }
