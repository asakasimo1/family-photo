"""
Family Photo Manager — FastAPI 백엔드
실행: uvicorn backend.main:app --reload --port 8000
"""

import os
import time
import shutil
from typing import Optional

from fastapi import FastAPI, File, Form, UploadFile, HTTPException, BackgroundTasks
from fastapi.middleware.cors import CORSMiddleware
from fastapi.staticfiles import StaticFiles
from fastapi.responses import FileResponse, JSONResponse

from backend import database as db
from backend.services import dedup, detector
from backend.storage.google_photos import GooglePhotosStorage

# ── 초기화 ──────────────────────────────────────────────
app = FastAPI(title="Family Photo Manager", version="1.0.0")

_CORS_ORIGINS = os.environ.get("CORS_ORIGINS", "*")
app.add_middleware(
    CORSMiddleware,
    allow_origins=_CORS_ORIGINS.split(",") if _CORS_ORIGINS != "*" else ["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

BASE_DIR    = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
_DATA_DIR   = os.environ.get("DATA_DIR", BASE_DIR)
UPLOAD_DIR  = os.path.join(_DATA_DIR, "uploads")
FRONTEND_DIR = os.path.join(BASE_DIR, "frontend")
os.makedirs(UPLOAD_DIR, exist_ok=True)

storage = GooglePhotosStorage()

PIN = "1234"  # 변경하세요

@app.on_event("startup")
def startup():
    db.init_db()
    print("DB 초기화 완료")


# ── 인증 ────────────────────────────────────────────────

@app.post("/api/auth/verify")
def verify_pin(pin: str = Form(...)):
    if pin != PIN:
        raise HTTPException(status_code=401, detail="PIN이 올바르지 않습니다")
    return {"ok": True}


# ── 업로드 ──────────────────────────────────────────────

def _add_to_album_bg(media_id: str, album_name: str):
    """앨범 추가 백그라운드 작업 — 클라이언트 응답 후 실행"""
    for attempt in range(3):
        time.sleep(2)
        try:
            album_id = storage.get_or_create_album(album_name)
            storage.add_to_album(media_id, album_id)
            print(f"  [BG] 앨범 추가 성공: {album_name} (시도 {attempt+1})")
            return
        except Exception as e:
            print(f"  [BG] 앨범 추가 실패 (시도 {attempt+1}): {e}")


@app.post("/api/upload")
def upload_file(
    background_tasks: BackgroundTasks,
    file:        UploadFile = File(...),
    event_name:  str        = Form(default=""),
    uploaded_by: str        = Form(default="가족"),
):
    file_bytes = file.file.read()
    filename   = file.filename or "unknown"
    print(f"[업로드 수신] {filename} ({len(file_bytes):,} bytes) event={event_name!r}")

    # 1. 파일 검사
    try:
        info = dedup.inspect(file_bytes, filename)
    except Exception as e:
        print(f"[오류] dedup.inspect 실패: {e}")
        raise HTTPException(status_code=500, detail=f"파일 분석 오류: {e}")

    # 2. 중복 검사
    if db.is_duplicate(info["md5"], filename, info["taken_at"]):
        db.save_uploaded(
            info["md5"], filename, info["taken_at"], info["file_size"],
            info["media_type"], event_name or None, None, uploaded_by, status="skipped"
        )
        return {"result": "skipped", "reason": "중복 파일", "filename": filename}

    # 3. 스크린샷 감지
    has_exif      = info["taken_at"] is not None
    detect_reason = detector.detect(filename, has_exif)
    if detect_reason:
        temp_path = os.path.join(UPLOAD_DIR, f"pending_{filename}")
        with open(temp_path, "wb") as f:
            f.write(file_bytes)
        db.add_pending(filename, temp_path, detect_reason)
        return {"result": "pending_review", "reason": detect_reason, "filename": filename}

    # 4. 앨범명 결정
    album = _resolve_album(event_name, info["taken_at"])
    db.get_or_create_event(album)

    # 5. Google Photos 업로드 (파일만 전송, 앨범 추가는 백그라운드)
    try:
        upload_token = storage._upload_bytes(file_bytes, filename)
        media_id     = storage._create_media_item(upload_token, filename)
    except Exception as e:
        raise HTTPException(status_code=502, detail=f"Google Photos 업로드 실패: {e}")

    # 6. 이력 저장
    db.save_uploaded(
        info["md5"], filename, info["taken_at"], info["file_size"],
        info["media_type"], album, media_id, uploaded_by
    )

    # 7. 앨범 추가는 백그라운드에서 처리 (클라이언트 대기 없음)
    if media_id:
        background_tasks.add_task(_add_to_album_bg, media_id, album)

    return {
        "result":   "uploaded",
        "filename": filename,
        "album":    album,
        "media_id": media_id,
    }


def _resolve_album(event_name: str, taken_at: Optional[str]) -> str:
    if event_name and event_name.strip():
        return event_name.strip()
    if taken_at:
        ym = taken_at[:7].replace("-", "-")  # YYYY-MM
        return f"미분류_{ym}"
    return "미분류_기타"


# ── 검토 대기 ────────────────────────────────────────────

@app.get("/api/pending")
def list_pending():
    return db.get_pending()


@app.post("/api/pending/{pending_id}/resolve")
async def resolve_pending(pending_id: int, action: str = Form(...)):
    """action: keep | delete"""
    items = db.get_pending()
    item  = next((i for i in items if i["id"] == pending_id), None)
    if not item:
        raise HTTPException(status_code=404, detail="항목을 찾을 수 없습니다")

    if action == "keep":
        # Google Photos에 스크린샷 앨범으로 업로드
        try:
            with open(item["temp_path"], "rb") as f:
                file_bytes = f.read()
            media_id = storage.upload(file_bytes, item["filename"], "스크린샷")
            info = dedup.inspect(file_bytes, item["filename"])
            db.save_uploaded(
                info["md5"], item["filename"], info["taken_at"], info["file_size"],
                info["media_type"], "스크린샷", media_id, "검토완료"
            )
        except Exception as e:
            raise HTTPException(status_code=502, detail=str(e))

    # 임시 파일 삭제
    if os.path.exists(item["temp_path"]):
        os.remove(item["temp_path"])

    db.resolve_pending(pending_id, action)
    return {"ok": True, "action": action}


# ── 이벤트 ──────────────────────────────────────────────

@app.get("/api/events")
def list_events():
    return db.get_events()


@app.post("/api/events")
def create_event(name: str = Form(...)):
    if not name.strip():
        raise HTTPException(status_code=400, detail="이벤트명을 입력하세요")
    event = db.get_or_create_event(name.strip())
    return event


# ── 이력 / 통계 ──────────────────────────────────────────

@app.get("/api/history")
def get_history(limit: int = 100):
    return db.get_history(limit)


@app.get("/api/stats")
def get_stats():
    return db.get_stats()


# ── 프론트엔드 서빙 ──────────────────────────────────────

@app.get("/")
def serve_index():
    index = os.path.join(FRONTEND_DIR, "index.html")
    if os.path.exists(index):
        return FileResponse(index)
    return JSONResponse({"message": "Family Photo Manager API 실행 중"})
