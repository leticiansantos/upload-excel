"""In-memory state for uploaded files and ingestions (single app instance; persisted audit lives in Delta)."""
from __future__ import annotations

import os
import shutil
import tempfile
import threading
import uuid
from dataclasses import dataclass, field
from typing import Optional

from backend.app.models import FileAnalysis, IngestionState

UPLOAD_ROOT = os.environ.get("UPLOAD_DIR") or os.path.join(tempfile.gettempdir(), "excel-to-delta-uploads")


@dataclass
class FileRecord:
    file_id: str
    file_name: str
    path: str
    size_bytes: int
    owner: str  # user name that uploaded it; other users cannot read it
    password: Optional[str] = field(default=None, repr=False)  # kept in memory only, never logged
    analysis: Optional[FileAnalysis] = None
    persisted: bool = False  # original saved under <staging>/uploads/ (see persist.py)


class Store:
    def __init__(self) -> None:
        self._lock = threading.Lock()
        self.files: dict[str, FileRecord] = {}
        self.ingestions: dict[str, IngestionState] = {}
        self.ingestion_owner: dict[str, str] = {}

    def new_file(self, file_name: str, data: bytes, owner: str) -> FileRecord:
        ext = os.path.splitext(file_name)[1].lower()[:6]
        return self.restore_file(uuid.uuid4().hex, file_name, ext, data, owner)

    def restore_file(self, file_id: str, file_name: str, ext: str, data: bytes, owner: str) -> FileRecord:
        directory = os.path.join(UPLOAD_ROOT, file_id)
        os.makedirs(directory, exist_ok=True)
        # The stored name is fixed; the user-provided name is only metadata (no path traversal).
        path = os.path.join(directory, "original" + ext)
        with open(path, "wb") as fh:
            fh.write(data)
        rec = FileRecord(file_id=file_id, file_name=file_name, path=path, size_bytes=len(data), owner=owner)
        with self._lock:
            self.files[file_id] = rec
        return rec

    def get_file(self, file_id: str) -> Optional[FileRecord]:
        with self._lock:
            return self.files.get(file_id)

    def delete_file(self, file_id: str) -> None:
        with self._lock:
            rec = self.files.pop(file_id, None)
        if rec:
            shutil.rmtree(os.path.dirname(rec.path), ignore_errors=True)

    def put_ingestion(self, state: IngestionState, owner: str) -> None:
        with self._lock:
            self.ingestions[state.ingestion_id] = state
            self.ingestion_owner[state.ingestion_id] = owner

    def get_ingestion(self, ingestion_id: str) -> tuple[Optional[IngestionState], Optional[str]]:
        with self._lock:
            return self.ingestions.get(ingestion_id), self.ingestion_owner.get(ingestion_id)


store = Store()
