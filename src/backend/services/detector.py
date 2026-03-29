"""
문서·스크린샷 감지 서비스
감지 기준:
  1. EXIF DateTimeOriginal 없음
  2. 파일명 패턴 매칭 (Screenshot_, KakaoTalk_ 등)
"""

import re
import os
from typing import Optional

# 스크린샷/문서로 판단할 파일명 패턴
SCREENSHOT_PATTERNS = [
    r'^screenshot',
    r'^screen_shot',
    r'^screen shot',
    r'^screencapture',
    r'^kakaotalk',
    r'^카카오톡',
    r'^capture',
    r'^캡처',
    r'저장된.?이미지',
    r'^img_캡처',
    r'_screenshot',
    r'kakao_',
]

_compiled = [re.compile(p, re.IGNORECASE) for p in SCREENSHOT_PATTERNS]


def detect(filename: str, has_exif: bool) -> Optional[str]:
    """
    스크린샷/문서로 판단되면 감지 사유를 반환, 아니면 None
    """
    name_lower = os.path.splitext(filename)[0].lower()

    for pattern in _compiled:
        if pattern.search(name_lower):
            return f"파일명 패턴 일치: {filename}"

    if not has_exif:
        ext = os.path.splitext(filename)[1].lower()
        # 사진 확장자인데 EXIF가 없으면 스크린샷 가능성
        if ext in ('.jpg', '.jpeg', '.png', '.webp'):
            return f"EXIF 촬영정보 없음: {filename}"

    return None
