"""Persist uploaded originals to the staging volume so file_ids survive an app restart/redeploy.

Layout: <staging_root>/uploads/<owner_hash>/<file_id>/original<ext> + meta.json {file_name, owner}.
Passwords are never persisted: a rehydrated encrypted file asks for the password again.
"""
from __future__ import annotations

import hashlib
import json
import logging
import os
import re
from typing import Optional

from backend.app.store import FileRecord, store

log = logging.getLogger("excel_to_delta.persist")
_FILE_ID_RE = re.compile(r"^[0-9a-f]{32}$")


def _dir(owner: str, file_id: str) -> str:
    from backend.app.databricks import volume

    owner_hash = hashlib.sha256(owner.encode("utf-8")).hexdigest()[:16]
    return f"{volume.staging_root()}/uploads/{owner_hash}/{file_id}"


def original_path(rec: FileRecord) -> str:
    ext = os.path.splitext(rec.path)[1]
    return f"{_dir(rec.owner, rec.file_id)}/original{ext}"


def save(token: Optional[str], rec: FileRecord) -> None:
    """Best effort, run in a background thread; failures are logged and the ingestion re-uploads the original."""
    from backend.app.databricks import volume
    from backend.app.databricks.client import context_for_token

    ctx = context_for_token(token)
    try:
        with open(rec.path, "rb") as fh:
            volume.upload_bytes(ctx, fh.read(), original_path(rec))
        meta = {"file_name": rec.file_name, "owner": rec.owner, "ext": os.path.splitext(rec.path)[1]}
        volume.upload_bytes(ctx, json.dumps(meta).encode("utf-8"), f"{_dir(rec.owner, rec.file_id)}/meta.json")
        rec.persisted = True
    except Exception as exc:
        log.warning("could not persist upload %s to the staging volume: %s", rec.file_id, type(exc).__name__)
    finally:
        ctx.close()


def rehydrate(ctx, file_id: str) -> Optional[FileRecord]:
    """Reload a file uploaded by the same user before a restart. Returns None if it doesn't exist."""
    from backend.app.databricks import volume

    if not _FILE_ID_RE.fullmatch(file_id):
        return None
    base = _dir(ctx.user_name, file_id)
    try:
        meta = json.loads(volume.download_bytes(ctx, f"{base}/meta.json"))
        if meta.get("owner") != ctx.user_name:
            return None
        ext = meta.get("ext") or ""
        if not re.fullmatch(r"\.[a-z]{2,5}", ext):
            return None
        data = volume.download_bytes(ctx, f"{base}/original{ext}")
    except Exception:
        return None
    rec = store.restore_file(file_id, meta["file_name"], ext, data, ctx.user_name)
    rec.persisted = True
    log.info("rehydrated upload %s from the staging volume", file_id)
    return rec
