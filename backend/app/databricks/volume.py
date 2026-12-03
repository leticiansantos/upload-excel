"""Staging UC Volume helpers (Files API, as the calling user)."""
from __future__ import annotations

import io
import logging
import os
import re

from databricks.sdk.errors import NotFound

from ..errors import ApiError
from .client import DbContext
from .errors import map_exception
from .identifiers import validate_identifier

log = logging.getLogger(__name__)

_SAFE_PATH_RE = re.compile(r"^/Volumes/[A-Za-z0-9_\-]+/[A-Za-z0-9_\-]+/[A-Za-z0-9_\-]+(/[A-Za-z0-9_\-.=]+)*/?$")


def staging_volume() -> tuple[str, str, str]:
    """(catalog, schema, volume) from env STAGING_VOLUME="catalog.schema.volume"."""
    raw = os.environ.get("STAGING_VOLUME", "").strip()
    parts = raw.split(".")
    if len(parts) != 3:
        raise ApiError(500, "CONFIG_ERROR", "STAGING_VOLUME não está configurado (formato catalog.schema.volume).")
    for p in parts:
        validate_identifier(p, "volume")
    return parts[0], parts[1], parts[2]


def staging_root() -> str:
    c, s, v = staging_volume()
    return f"/Volumes/{c}/{s}/{v}"


def check_path(path: str) -> str:
    """Only allow /Volumes/<c>/<s>/<v>/<safe segments>; rejects '..', spaces, quotes."""
    if not _SAFE_PATH_RE.fullmatch(path) or "/../" in path + "/" or "/./" in path + "/":
        raise ApiError(400, "INVALID_PATH", f"Caminho de volume inválido: {path!r}.")
    return path


def upload_bytes(ctx: DbContext, data: bytes, volume_path: str) -> None:
    check_path(volume_path)
    try:
        ctx.ws.files.upload(volume_path, io.BytesIO(data), overwrite=True)
    except Exception as exc:
        raise map_exception(exc, subject=volume_path) from exc


def download_bytes(ctx: DbContext, volume_path: str) -> bytes:
    check_path(volume_path)
    try:
        resp = ctx.ws.files.download(volume_path)
        with resp.contents as fh:
            return fh.read()
    except Exception as exc:
        raise map_exception(exc, subject=volume_path) from exc


def delete_file(ctx: DbContext, volume_path: str, *, missing_ok: bool = True) -> None:
    check_path(volume_path)
    try:
        ctx.ws.files.delete(volume_path)
    except NotFound:
        if not missing_ok:
            raise
    except Exception as exc:
        raise map_exception(exc, subject=volume_path) from exc


def delete_dir(ctx: DbContext, dir_path: str) -> None:
    """Recursively delete a directory (files first, then empty directories)."""
    check_path(dir_path)
    dir_path = dir_path.rstrip("/")
    try:
        entries = list(ctx.ws.files.list_directory_contents(dir_path))
    except NotFound:
        return
    except Exception as exc:
        raise map_exception(exc, subject=dir_path) from exc
    try:
        for e in entries:
            if e.is_directory:
                delete_dir(ctx, e.path.rstrip("/"))
            else:
                ctx.ws.files.delete(e.path)
        ctx.ws.files.delete_directory(dir_path)
    except NotFound:
        pass
    except ApiError:
        raise
    except Exception as exc:
        raise map_exception(exc, subject=dir_path) from exc
