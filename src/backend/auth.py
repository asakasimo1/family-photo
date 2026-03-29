"""
Google OAuth 2.0 인증 모듈
- 로컬: token.json 파일 사용
- Railway: GOOGLE_TOKEN_JSON 환경변수 사용 (자동 갱신)
"""

import os
import json
import tempfile
from google.oauth2.credentials import Credentials
from google.auth.transport.requests import Request
from google_auth_oauthlib.flow import InstalledAppFlow

SCOPES = [
    "https://www.googleapis.com/auth/photoslibrary.appendonly",
    "https://www.googleapis.com/auth/photoslibrary.readonly",
    "https://www.googleapis.com/auth/photoslibrary.edit.appcreateddata",
    "https://www.googleapis.com/auth/photoslibrary.sharing",
]

BASE_DIR         = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CREDENTIALS_FILE = os.path.join(BASE_DIR, "credentials.json")
TOKEN_FILE       = os.path.join(BASE_DIR, "token.json")


def get_credentials() -> Credentials:
    """유효한 Google 자격증명을 반환한다."""
    creds = None

    # Railway 환경: 환경변수에서 토큰 로드
    token_env = os.environ.get("GOOGLE_TOKEN_JSON")
    if token_env:
        creds = Credentials.from_authorized_user_info(json.loads(token_env), SCOPES)
    elif os.path.exists(TOKEN_FILE):
        creds = Credentials.from_authorized_user_file(TOKEN_FILE, SCOPES)

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            # 액세스 토큰 자동 갱신 (refresh_token 사용)
            creds.refresh(Request())
            # 갱신된 토큰 저장 (파일 쓰기 가능한 경우)
            try:
                with open(TOKEN_FILE, "w") as f:
                    f.write(creds.to_json())
            except Exception:
                pass  # Railway 읽기 전용 환경 — 다음 요청 시 재갱신
        else:
            # 최초 인증 (로컬 실행 전용)
            creds_env = os.environ.get("GOOGLE_CREDENTIALS_JSON")
            if creds_env:
                with tempfile.NamedTemporaryFile(mode="w", suffix=".json", delete=False) as tmp:
                    tmp.write(creds_env)
                    tmp_path = tmp.name
                try:
                    flow = InstalledAppFlow.from_client_secrets_file(tmp_path, SCOPES)
                    creds = flow.run_local_server(port=0)
                finally:
                    os.unlink(tmp_path)
            elif os.path.exists(CREDENTIALS_FILE):
                flow = InstalledAppFlow.from_client_secrets_file(CREDENTIALS_FILE, SCOPES)
                creds = flow.run_local_server(port=0)
            else:
                raise FileNotFoundError(
                    f"credentials.json 파일이 없습니다: {CREDENTIALS_FILE}\n"
                    "Google Cloud Console에서 OAuth 클라이언트 JSON을 다운로드하거나\n"
                    "GOOGLE_CREDENTIALS_JSON 환경변수를 설정하세요."
                )
            try:
                with open(TOKEN_FILE, "w") as f:
                    f.write(creds.to_json())
            except Exception:
                pass

    return creds
