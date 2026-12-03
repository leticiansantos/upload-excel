"""Catalog / schema listing for the target picker (as the calling user)."""
from __future__ import annotations

from .client import DbContext
from .errors import map_exception
from .identifiers import validate_identifier

_HIDDEN_SCHEMAS = {"information_schema"}


def list_catalogs(ctx: DbContext) -> list[str]:
    try:
        return sorted({c.name for c in ctx.ws.catalogs.list() if c.name}, key=str.lower)
    except Exception as exc:
        raise map_exception(exc) from exc


def list_schemas(ctx: DbContext, catalog: str) -> list[str]:
    validate_identifier(catalog, "catálogo")
    try:
        names = {s.name for s in ctx.ws.schemas.list(catalog_name=catalog) if s.name}
    except Exception as exc:
        raise map_exception(exc, subject=f"`{catalog}`") from exc
    return sorted((n for n in names if n.lower() not in _HIDDEN_SCHEMAS), key=str.lower)
