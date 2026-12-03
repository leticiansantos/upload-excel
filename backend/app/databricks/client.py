"""Databricks clients per request: on-behalf-of-user (Databricks Apps) or local CLI profile.

- Inside Databricks Apps the proxy forwards the user's token in ``X-Forwarded-Access-Token``.
  The OBO client is built from an explicit ``Config(host, token, auth_type="pat")`` so the app
  service principal credentials present in the environment (DATABRICKS_CLIENT_ID/SECRET) are
  never used for user operations.
- Locally (no header) the CLI profile from ``DATABRICKS_CONFIG_PROFILE`` is used.

Tokens are never logged nor returned; caches are keyed by a SHA-256 hash of the token.
"""
from __future__ import annotations

import hashlib
import logging
import os
import threading
from dataclasses import dataclass, field
from typing import Any, Optional

from databricks.sdk import WorkspaceClient
from databricks.sdk.config import Config

log = logging.getLogger(__name__)

TOKEN_HEADER = "X-Forwarded-Access-Token"

_identity_cache: dict[str, tuple[str, tuple[str, ...]]] = {}
_identity_lock = threading.Lock()
_host_cache: Optional[str] = None


def _normalize_host(host: str) -> str:
    host = host.strip().rstrip("/")
    if not host.startswith("http://") and not host.startswith("https://"):
        host = "https://" + host
    return host


def workspace_host() -> str:
    """Workspace URL (https://..., no trailing slash) from DATABRICKS_HOST or the default SDK config."""
    global _host_cache
    if _host_cache is None:
        env_host = os.environ.get("DATABRICKS_HOST")
        if env_host:
            _host_cache = _normalize_host(env_host)
        else:
            profile = os.environ.get("DATABRICKS_CONFIG_PROFILE")
            _host_cache = _normalize_host(Config(profile=profile).host if profile else Config().host)
    return _host_cache


def warehouse_id() -> str:
    wid = os.environ.get("WAREHOUSE_ID") or os.environ.get("DATABRICKS_WAREHOUSE_ID")
    if not wid:
        raise RuntimeError("WAREHOUSE_ID is not configured")
    return wid


def _cache_key(token: Optional[str]) -> str:
    if token:
        return "tok:" + hashlib.sha256(token.encode()).hexdigest()
    return "profile:" + (os.environ.get("DATABRICKS_CONFIG_PROFILE") or "<default>")


@dataclass
class DbContext:
    ws: WorkspaceClient
    token: Optional[str]
    host: str
    _conn: Any = field(default=None, repr=False)
    _lock: threading.Lock = field(default_factory=threading.Lock, repr=False)

    def __repr__(self) -> str:  # never expose the token
        return f"DbContext(host={self.host!r}, obo={self.token is not None})"

    # ---- identity -------------------------------------------------------------------------
    def _identity(self) -> tuple[str, tuple[str, ...]]:
        key = _cache_key(self.token)
        with _identity_lock:
            hit = _identity_cache.get(key)
        if hit:
            return hit
        me = self.ws.current_user.me()
        groups = tuple(g.display for g in (me.groups or []) if g.display)
        ident = (me.user_name or "", groups)
        with _identity_lock:
            _identity_cache[key] = ident
        return ident

    @property
    def user_name(self) -> str:
        return self._identity()[0]

    @property
    def groups(self) -> tuple[str, ...]:
        """Workspace/account groups the user is a direct member of (display names)."""
        return self._identity()[1]

    # ---- SQL --------------------------------------------------------------------------------
    def sql_connect(self):
        """New databricks-sql-connector connection on WAREHOUSE_ID (caller closes it)."""
        from databricks import sql as dbsql

        kwargs: dict[str, Any] = {
            "server_hostname": self.host.split("://", 1)[-1],
            "http_path": f"/sql/1.0/warehouses/{warehouse_id()}",
        }
        if self.token:
            kwargs["access_token"] = self.token
        else:
            cfg = self.ws.config
            kwargs["credentials_provider"] = lambda: cfg.authenticate
        return dbsql.connect(**kwargs)

    def _connection(self):
        if self._conn is None:
            self._conn = self.sql_connect()
        return self._conn

    def close(self) -> None:
        with self._lock:
            if self._conn is not None:
                try:
                    self._conn.close()
                except Exception:  # pragma: no cover - best effort
                    pass
                self._conn = None


def context_from_request(request: Any) -> DbContext:
    """Build a DbContext from a FastAPI/Starlette request (or anything with ``.headers``)."""
    headers = getattr(request, "headers", None) or {}
    token = headers.get(TOKEN_HEADER) or headers.get(TOKEN_HEADER.lower())
    return context_for_token(token or None)


def context_for_token(token: Optional[str]) -> DbContext:
    if token:
        host = workspace_host()
        # Explicit config: auth_type="pat" makes the SDK use only this token, ignoring the app SP
        # client id/secret that Databricks Apps injects into the environment.
        cfg = Config(host=host, token=token, auth_type="pat")
        return DbContext(ws=WorkspaceClient(config=cfg), token=token, host=host)
    profile = os.environ.get("DATABRICKS_CONFIG_PROFILE")
    ws = WorkspaceClient(profile=profile) if profile else WorkspaceClient()
    return DbContext(ws=ws, token=None, host=_normalize_host(ws.config.host))


def execute(ctx: DbContext, sql: str, params: Optional[dict[str, Any]] = None) -> list[dict]:
    """Run one statement with native named parameters (``:name``); returns rows as dicts.

    Reuses one connection per context (serialized by a lock). Raises the connector's exceptions
    untouched; callers map them with ``errors.map_exception``.
    """
    with ctx._lock:
        for attempt in (1, 2):
            conn = ctx._connection()
            try:
                with conn.cursor() as cur:
                    cur.execute(sql, parameters=params or None)
                    if not cur.description:
                        return []
                    cols = [d[0] for d in cur.description]
                    return [dict(zip(cols, row)) for row in cur.fetchall()]
            except Exception as exc:
                if attempt == 1 and _is_dead_session(exc):
                    log.info("SQL session expired, reconnecting")
                    try:
                        conn.close()
                    except Exception:
                        pass
                    ctx._conn = None
                    continue
                raise
    return []  # unreachable


def _is_dead_session(exc: Exception) -> bool:
    text = str(exc).lower()
    return "invalid sessionhandle" in text or "session is closed" in text or "cursor is closed" in text
