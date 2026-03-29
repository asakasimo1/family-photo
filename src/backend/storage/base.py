"""
스토리지 추상 인터페이스 — 향후 NAS 교체 시 이 인터페이스만 구현하면 됨
"""

from abc import ABC, abstractmethod


class StorageBase(ABC):

    @abstractmethod
    def upload(self, file_bytes: bytes, filename: str, album_name: str) -> str:
        """파일 업로드 후 미디어 ID 반환"""
        ...

    @abstractmethod
    def create_album(self, name: str) -> str:
        """앨범 생성 후 앨범 ID 반환"""
        ...

    @abstractmethod
    def get_or_create_album(self, name: str) -> str:
        """앨범이 없으면 생성, 있으면 기존 ID 반환"""
        ...

    @abstractmethod
    def add_to_album(self, media_id: str, album_id: str):
        """미디어를 앨범에 추가"""
        ...
