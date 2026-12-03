"""Audit tables in the target schema: `_ingestion_log` (one row per block) and `_ingestion_issues`.

All failures raise ``AuditWriteError`` (an ApiError with code AUDIT_WRITE_FAILED) so the orchestrator can
surface them as a warning issue (``exc.to_issue()``) without failing the ingestion.
"""
from __future__ import annotations

import datetime as dt
from typing import Iterable, Optional

from ..errors import ApiError
from ..models import IngestionResult, Issue, Target
from .client import DbContext, execute
from .errors import map_exception
from .identifiers import quote, validate_identifier

LOG_TABLE = "_ingestion_log"
ISSUES_TABLE = "_ingestion_issues"
_ROWS_PER_INSERT = 20  # 11 params/row → 220 params per statement

_LOG_COLS = ["ingestion_id", "user", "file", "sheet", "block", "target_table", "status", "rows_written",
             "started_at", "finished_at", "error"]
_ISSUE_COLS = ["ingestion_id", "file", "sheet", "block", "cell_range", "column", "issue_code", "severity",
               "message", "suggested_action", "affected_count"]


class AuditWriteError(ApiError):
    def __init__(self, cause: ApiError, what: str):
        super().__init__(500, "AUDIT_WRITE_FAILED",
                         f"Não foi possível gravar a auditoria ({what}): {cause.message}",
                         {"cause": cause.code, **cause.details})

    def to_issue(self, **ctx) -> Issue:
        return Issue(code="AUDIT_WRITE_FAILED", severity="warning", message=self.message,
                     suggested_action="Os dados foram gravados, mas o registro de auditoria falhou. Verifique se "
                                      "você tem CREATE TABLE e MODIFY no schema de destino.", **ctx)


def _names(target: Target) -> tuple[str, str]:
    c = validate_identifier(target.catalog, "catálogo")
    s = validate_identifier(target.schema_, "schema")
    return quote(c, s, LOG_TABLE), quote(c, s, ISSUES_TABLE)


def ensure_audit_tables(ctx: DbContext, target: Target) -> None:
    log_t, issues_t = _names(target)
    try:
        execute(ctx, f"""CREATE TABLE IF NOT EXISTS {log_t} (
  `ingestion_id` STRING, `user` STRING, `file` STRING, `sheet` STRING, `block` STRING, `target_table` STRING,
  `status` STRING, `rows_written` BIGINT, `started_at` TIMESTAMP, `finished_at` TIMESTAMP, `error` STRING
) COMMENT 'Log de ingestões do app excel-to-delta (uma linha por bloco)'""")
        execute(ctx, f"""CREATE TABLE IF NOT EXISTS {issues_t} (
  `ingestion_id` STRING, `file` STRING, `sheet` STRING, `block` STRING, `cell_range` STRING, `column` STRING,
  `issue_code` STRING, `severity` STRING, `message` STRING, `suggested_action` STRING, `affected_count` BIGINT
) COMMENT 'Problemas encontrados nas ingestões do app excel-to-delta'""")
    except Exception as exc:
        raise AuditWriteError(map_exception(exc), "criação das tabelas de auditoria") from exc


def _insert(ctx: DbContext, table: str, cols: list[str], rows: list[dict], what: str) -> None:
    if not rows:
        return
    col_sql = ", ".join(f"`{c}`" for c in cols)
    try:
        for start in range(0, len(rows), _ROWS_PER_INSERT):
            chunk = rows[start:start + _ROWS_PER_INSERT]
            params: dict = {}
            values = []
            for i, row in enumerate(chunk):
                ph = []
                for j, c in enumerate(cols):
                    key = f"p{i}_{j}"
                    params[key] = row.get(c)
                    ph.append(_typed(key, c, row.get(c)))
                values.append("(" + ", ".join(ph) + ")")
            execute(ctx, f"INSERT INTO {table} ({col_sql}) VALUES " + ", ".join(values), params)
    except Exception as exc:
        raise AuditWriteError(map_exception(exc), what) from exc


def _typed(key: str, col: str, value) -> str:
    # NULL parameters have no inferable type; cast every marker to the column type explicitly.
    if col in ("rows_written", "affected_count"):
        return f"CAST(:{key} AS BIGINT)"
    if col in ("started_at", "finished_at"):
        return f"CAST(:{key} AS TIMESTAMP)"
    return f"CAST(:{key} AS STRING)"


def _utc(ts: Optional[dt.datetime]) -> Optional[dt.datetime]:
    if ts is None:
        return None
    return ts.replace(tzinfo=dt.timezone.utc) if ts.tzinfo is None else ts.astimezone(dt.timezone.utc)


def log_result(ctx: DbContext, target: Target, ingestion_id: str, user: str, result: IngestionResult,
               started_at: dt.datetime, finished_at: Optional[dt.datetime]) -> None:
    log_t, _ = _names(target)
    row = {
        "ingestion_id": ingestion_id, "user": user, "file": result.file_name, "sheet": result.sheet,
        "block": result.block_id, "target_table": result.table, "status": result.status,
        "rows_written": int(result.rows_written or 0), "started_at": _utc(started_at),
        "finished_at": _utc(finished_at), "error": result.error,
    }
    _insert(ctx, log_t, _LOG_COLS, [row], "registro em _ingestion_log")


def log_issues(ctx: DbContext, target: Target, ingestion_id: str, file_name: str, sheet: str,
               block_id: Optional[str], issues: Iterable[Issue]) -> None:
    _, issues_t = _names(target)
    rows = [{
        "ingestion_id": ingestion_id, "file": file_name, "sheet": i.sheet or sheet,
        "block": i.block_id or block_id, "cell_range": i.cell_range, "column": i.column,
        "issue_code": i.code, "severity": i.severity, "message": i.message,
        "suggested_action": i.suggested_action, "affected_count": i.affected_count,
    } for i in issues]
    _insert(ctx, issues_t, _ISSUE_COLS, rows, "registro em _ingestion_issues")
