"""
Google Photos API 연동
- 파일 업로드 (2단계: upload token → mediaItems.batchCreate)
- 앨범 생성 / 조회 / 미디어 추가
- API 한도 대응: 초당 5 요청 제한 + 실패 시 재시도
"""

import time
import asyncio
import os
import requests
from typing import Optional

from backend.storage.base import StorageBase
from backend.auth import get_credentials

PHOTOS_BASE = "https://photoslibrary.googleapis.com/v1"
MAX_RETRIES = 3


class GooglePhotosStorage(StorageBase):

    def __init__(self):
        self._creds  = None
        self._albums: dict[str, str] = {}  # name → album_id 캐시

    def _headers(self) -> dict:
        if not self._creds or not self._creds.valid:
            self._creds = get_credentials()
        return {"Authorization": f"Bearer {self._creds.token}"}

    def _get(self, url, **kwargs):
        return self._request("GET", url, **kwargs)

    def _post(self, url, **kwargs):
        return self._request("POST", url, **kwargs)

    def _request(self, method, url, retries=MAX_RETRIES, **kwargs):
        for attempt in range(retries):
            try:
                # 토큰 갱신
                if not self._creds or not self._creds.valid:
                    self._creds = get_credentials()
                    kwargs.setdefault("headers", {})["Authorization"] = f"Bearer {self._creds.token}"

                resp = requests.request(method, url, **kwargs)

                if resp.status_code == 429:  # Rate limit
                    wait = 2 ** attempt
                    print(f"  Rate limit — {wait}초 대기 후 재시도...")
                    time.sleep(wait)
                    continue

                if resp.status_code == 401:  # 토큰 만료
                    self._creds = get_credentials()
                    kwargs.setdefault("headers", {})["Authorization"] = f"Bearer {self._creds.token}"
                    continue

                resp.raise_for_status()
                return resp

            except requests.RequestException as e:
                if attempt == retries - 1:
                    raise
                time.sleep(2 ** attempt)
        raise RuntimeError(f"API 요청 실패: {url}")

    # ── 업로드 ─────────────────────────────────────────

    def upload(self, file_bytes: bytes, filename: str, album_name: str) -> str:
        """
        파일을 Google Photos에 업로드하고 미디어 ID 반환
        album_name이 있으면 해당 앨범에 추가
        """
        # 1단계: 업로드 토큰 취득
        upload_token = self._upload_bytes(file_bytes, filename)

        # 2단계: mediaItem 생성
        media_id = self._create_media_item(upload_token, filename)

        # 3단계: 앨범에 추가 (미디어 준비 대기 후 재시도)
        if album_name and media_id:
            album_id = self.get_or_create_album(album_name)
            for attempt in range(3):
                time.sleep(2)  # 미디어 인덱싱 대기
                try:
                    self.add_to_album(media_id, album_id)
                    print(f"  앨범 추가 성공: {album_name} (시도 {attempt+1})")
                    break
                except Exception as e:
                    print(f"  앨범 추가 실패 (시도 {attempt+1}): {e}")

        return media_id

    def _upload_bytes(self, file_bytes: bytes, filename: str) -> str:
        """바이너리 업로드 → upload token 반환"""
        mime = self._guess_mime(filename)
        headers = {
            **self._headers(),
            "Content-Type": "application/octet-stream",
            "X-Goog-Upload-Content-Type": mime,
            "X-Goog-Upload-Protocol": "raw",
        }
        resp = self._post(
            f"{PHOTOS_BASE}/uploads",
            headers=headers,
            data=file_bytes,
        )
        return resp.text

    def _create_media_item(self, upload_token: str, filename: str) -> str:
        """upload token → mediaItem ID"""
        body = {
            "newMediaItems": [{
                "description": filename,
                "simpleMediaItem": {"uploadToken": upload_token, "fileName": filename},
            }]
        }
        resp = self._post(
            f"{PHOTOS_BASE}/mediaItems:batchCreate",
            headers=self._headers(),
            json=body,
        )
        data   = resp.json()
        result = data.get("newMediaItemResults", [{}])[0]
        status = result.get("status", {})
        if status.get("message", "").lower() != "success" and status.get("code", 0) != 0:
            # 이미 존재하는 파일일 수 있음 (code=6)
            pass
        return result.get("mediaItem", {}).get("id", "")

    # ── 앨범 ───────────────────────────────────────────

    def create_album(self, name: str) -> str:
        resp = self._post(
            f"{PHOTOS_BASE}/albums",
            headers=self._headers(),
            json={"album": {"title": name}},
        )
        return resp.json().get("id", "")

    def get_or_create_album(self, name: str) -> str:
        # 1. 메모리 캐시
        if name in self._albums:
            return self._albums[name]

        # 2. DB에서 확인 (Google API 호출 없이)
        from backend.database import get_events, update_event_album_id
        for ev in get_events():
            if ev["name"] == name and ev.get("google_album_id"):
                self._albums[name] = ev["google_album_id"]
                return ev["google_album_id"]

        # 3. 없으면 새로 생성
        album_id = self.create_album(name)
        update_event_album_id(name, album_id)
        self._albums[name] = album_id
        return album_id

    def add_to_album(self, media_id: str, album_id: str):
        if not media_id or not album_id:
            return
        self._post(
            f"{PHOTOS_BASE}/albums/{album_id}:batchAddMediaItems",
            headers=self._headers(),
            json={"mediaItemIds": [media_id]},
        )

    # ── 유틸 ───────────────────────────────────────────

    @staticmethod
    def _guess_mime(filename: str) -> str:
        ext = os.path.splitext(filename)[1].lower()
        return {
            ".jpg": "image/jpeg", ".jpeg": "image/jpeg",
            ".png": "image/png",  ".gif":  "image/gif",
            ".webp": "image/webp",".heic": "image/heic",
            ".heif": "image/heif",".tiff": "image/tiff",
            ".mp4": "video/mp4",  ".mov":  "video/quicktime",
            ".avi": "video/x-msvideo", ".mkv": "video/x-matroska",
            ".m4v": "video/mp4",
        }.get(ext, "application/octet-stream")
