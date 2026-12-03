"""Background ingestion orchestration: per block extract → parquet → Delta, with audit and a pollable state."""
from __future__ import annotations

import logging
import threading
import traceback
import uuid
from datetime import datetime, timezone

from backend.app.errors import ApiError
from backend.app.models import (
    SEVERITY_RANK, BlockMapping, IngestionRequest, IngestionResult, IngestionState, Issue, Target, TableIntent,
)
from backend.app.store import FileRecord, store

log = logging.getLogger("excel_to_delta.ingest")
_state_lock = threading.Lock()


def snapshot(state: IngestionState) -> dict:
    with _state_lock:
        return state.model_dump(by_alias=True)


def _update(result: IngestionResult, **changes) -> None:
    with _state_lock:
        for key, value in changes.items():
            setattr(result, key, value)


def table_url(host: str, target: Target, table: str) -> str:
    return f"{host.rstrip('/')}/explore/data/{target.catalog}/{target.schema_}/{table}"


def plan_ingestion(ctx, req: IngestionRequest) -> tuple[IngestionState, list[tuple[FileRecord, BlockMapping | None, IngestionResult]]]:
    """Validate the request (files, blocks, names, permissions) synchronously; raise ApiError on problems.

    Completeness rule (contract, round 3): every file and every block gets a result row, so the report always
    lists what was NOT converted. Rows decided here (excluded blocks, unreadable/encrypted files) are created
    as ``not_converted`` and are only audited by run_ingestion; the rest are ``pending`` and get converted.
    """
    from backend.app.databricks import identifiers, permissions

    identifiers.validate_identifier(req.target.catalog)
    identifiers.validate_identifier(req.target.schema_)

    work: list[tuple[FileRecord, BlockMapping | None, IngestionResult]] = []
    seen_tables: dict[str, str] = {}
    seen_files: set[str] = set()
    fq_prefix = f"{req.target.catalog}.{req.target.schema_}."
    for f in req.files:
        if f.file_id in seen_files:
            continue
        seen_files.add(f.file_id)
        rec = store.get_file(f.file_id)
        if rec is None:
            from backend.app import persist

            rec = persist.rehydrate(ctx, f.file_id)
            if rec is not None and rec.analysis is None:
                from backend.app.excel import engine

                rec.analysis = engine.analyze_file(rec.path, rec.file_id, rec.file_name, None)
        if rec is None or rec.owner != ctx.user_name:
            raise ApiError(404, "FILE_NOT_FOUND", "Arquivo não encontrado. Envie o arquivo novamente.",
                           {"file_id": f.file_id})

        file_row = _file_not_converted_row(rec)
        if file_row is not None:
            work.append((rec, None, file_row))
            continue

        known_blocks = {b.block_id: (s.name, b) for s in rec.analysis.sheets for b in s.blocks}
        sent = {m.block_id: m for m in f.blocks}
        for m in f.blocks:
            if m.block_id not in known_blocks:
                raise ApiError(404, "BLOCK_NOT_FOUND", f"Bloco {m.block_id} não existe em “{rec.file_name}”.",
                               {"file_id": f.file_id, "block_id": m.block_id})
        # Blocks the client did not send are reported as excluded too (the report must be complete).
        for block_id, (sheet, block) in known_blocks.items():
            m = sent.get(block_id)
            if m is None or not m.include:
                work.append((rec, None, _excluded_block_row(rec, sheet, block)))
                continue
            table = m.table_name.strip()
            identifiers.validate_sanitized(table, kind="tabela")
            if table.startswith("_ingestion_"):
                raise ApiError(400, "RESERVED_TABLE_NAME",
                               f"O nome de tabela “{table}” é reservado para a auditoria do app.")
            for c in m.columns:
                if c.include:
                    identifiers.validate_sanitized(c.name, kind="coluna")
            key = table.lower()
            if key in seen_tables and req.mode != "append":
                raise ApiError(400, "DUPLICATE_TABLE_NAME",
                               f"A tabela “{table}” foi escolhida para mais de um bloco. Use nomes diferentes "
                               "ou o modo “append” para juntar os blocos na mesma tabela.",
                               {"table": table, "blocks": [seen_tables[key], m.block_id]})
            seen_tables[key] = m.block_id
            pre_issues: list[Issue] = []
            if table[0].isdigit():
                pre_issues.append(Issue(
                    code="TABLE_NAME_STARTS_WITH_DIGIT", severity="warning", sheet=sheet, block_id=m.block_id,
                    message=f"O nome da tabela “{table}” começa com um número. Ele funciona, mas exige crases "
                            f"(`{table}`) em toda consulta SQL.",
                    suggested_action=f"Prefira um nome que comece com letra, por exemplo “t_{table}”."))
            work.append((rec, m, IngestionResult(
                file_id=rec.file_id, file_name=rec.file_name, block_id=m.block_id, sheet=sheet,
                table=fq_prefix + table, status="pending", issues=pre_issues)))

    to_convert = [r for _, m, r in work if m is not None]
    if not to_convert:
        raise ApiError(400, "NOTHING_TO_CONVERT",
                       "Nenhum bloco foi incluído para conversão. Inclua ao menos um bloco convertível.",
                       {"not_convertible": len(work)})

    # Re-check permissions right before every ingestion (contract).
    # Only rows that will actually be written are checked (excluded/unreadable rows have no table).
    tables = [TableIntent(name=t, mode=req.mode) for t in dict.fromkeys(r.table.split(".")[-1] for r in to_convert)]
    check = permissions.check_target(ctx, req.target, tables)
    if not check.ok:
        failing = [c.model_dump() for c in check.checks if not c.ok]
        if all(c["name"] == "TABLE_EXISTS" for c in failing):
            names = ", ".join(c.get("table") or "" for c in failing)
            raise ApiError(409, "TABLE_ALREADY_EXISTS",
                           f"Modo “falhar se existir”: a(s) tabela(s) {names} já existe(m) no destino. "
                           "Escolha outro nome ou use o modo overwrite/append.", {"checks": failing})
        if any(c.get("reason") == "STORAGE_UNAVAILABLE" for c in failing):
            raise ApiError(503, "STORAGE_UNAVAILABLE",
                           "O local de armazenamento do catálogo está indisponível (credencial de storage inválida). "
                           "Fale com o administrador ou escolha outro catálogo.", {"checks": failing})
        raise ApiError(403, "PERMISSION_DENIED",
                       "Você não tem as permissões necessárias no destino escolhido. Veja os detalhes de cada verificação.",
                       {"checks": failing})

    state = IngestionState(ingestion_id=uuid.uuid4().hex, state="running", target=req.target, mode=req.mode,
                           results=[r for _, _, r in work])
    return state, work


def run_ingestion(ctx, state: IngestionState, work) -> None:
    """Executed in a background thread."""
    from backend.app.databricks import audit, errors as dberrors, volume, writer
    from backend.app.excel import engine, issues as issue_catalog

    target = state.target
    ingestion_id = state.ingestion_id
    ingested_at = datetime.now(timezone.utc)
    root = volume.staging_root()
    audit_ok = True
    audit_error: Issue | None = None
    try:
        audit.ensure_audit_tables(ctx, target)
    except Exception as exc:  # surfaced on every result, never silent
        audit_ok = False
        audit_error = _audit_issue(exc)
        log.warning("audit tables unavailable for ingestion %s: %s", ingestion_id, type(exc).__name__)

    uploaded: dict[str, str | None] = {}
    try:
        for rec, mapping, result in work:
            started = datetime.now(timezone.utc)
            if mapping is None:  # decided at plan time (excluded block / unreadable file): audit only
                if audit_ok:
                    try:
                        audit.log_result(ctx, target, ingestion_id, ctx.user_name, result, started, started)
                        audit.log_issues(ctx, target, ingestion_id, rec.file_name, result.sheet, result.block_id,
                                         result.issues)
                    except Exception as exc:
                        audit_ok = False
                        audit_error = _audit_issue(exc)
                        log.warning("audit write failed for ingestion %s: %s", ingestion_id, type(exc).__name__)
                continue
            _update(result, status="running")
            result_issues: list[Issue] = list(result.issues)  # validation warnings from plan_ingestion
            try:
                if rec.file_id not in uploaded and rec.persisted:
                    uploaded[rec.file_id] = None  # original already in <staging>/uploads/
                if rec.file_id not in uploaded:
                    try:
                        with open(rec.path, "rb") as fh:
                            dest = f"{root}/originals/{ingestion_id}/{rec.file_id}/{_safe_name(rec.file_name)}"
                            volume.upload_bytes(ctx, fh.read(), dest)
                        uploaded[rec.file_id] = None
                    except Exception as exc:
                        api = exc if isinstance(exc, ApiError) else dberrors.map_exception(exc)
                        uploaded[rec.file_id] = api.message
                        log.warning("original upload failed for %s: %s", rec.file_id, api.code)
                if uploaded[rec.file_id]:
                    result_issues.append(Issue(
                        code="ORIGINAL_UPLOAD_FAILED", severity="warning",
                        message=f"O arquivo original não pôde ser guardado no volume de staging: {uploaded[rec.file_id]}",
                        suggested_action="Verifique o privilégio WRITE VOLUME no volume de staging."))

                result_issues.extend(_inherited_issues(rec, result.sheet))
                extracted = engine.extract_block(rec.path, rec.file_id, rec.file_name, rec.password, mapping)
                result_issues.extend(extracted.issues)
                result_issues.extend(_block_analysis_issues(rec, mapping))
                excluded = _rows_excluded_issue(rec, mapping, len(extracted.df) if extracted.convertible else None)
                if excluded is not None:
                    result_issues.append(excluded)
                result_issues = _dedupe(result_issues, result.sheet, mapping.block_id)
                if not extracted.convertible:
                    errors_ = [i for i in result_issues if i.severity == "error"]
                    reason = errors_[0].message if errors_ else "O bloco não contém dados convertíveis."
                    _update(result, status="not_converted", issues=result_issues, error=reason)
                else:
                    table = result.table.split(".")[-1]
                    staging_dir = f"{root}/staging/{ingestion_id}/{rec.file_id}/{mapping.block_id}"
                    rows = writer.write_block(ctx, target, table, state.mode, extracted, ingestion_id=ingestion_id,
                                              file_name=rec.file_name, staging_dir=staging_dir,
                                              ingested_at=ingested_at)
                    worst = max((SEVERITY_RANK[i.severity] for i in result_issues), default=0)
                    _update(result, status="converted_with_warnings" if worst >= 1 else "converted",
                            rows_written=rows, issues=result_issues, table_url=table_url(ctx.host, target, table))
            except Exception as exc:
                api = exc if isinstance(exc, ApiError) else dberrors.map_exception(exc)
                if not isinstance(exc, ApiError):
                    log.error("block %s/%s failed: %s", rec.file_id, mapping.block_id,
                              traceback.format_exception_only(type(exc), exc)[-1].strip()[:500])
                result_issues.append(Issue(code=api.code, severity="error", message=api.message,
                                           sheet=result.sheet, block_id=mapping.block_id))
                _update(result, status="not_converted", issues=result_issues, error=api.message)

            if audit_ok:
                try:
                    audit.log_result(ctx, target, ingestion_id, ctx.user_name, result, started,
                                     datetime.now(timezone.utc))
                    audit.log_issues(ctx, target, ingestion_id, rec.file_name, result.sheet, mapping.block_id,
                                     result.issues)
                except Exception as exc:
                    audit_ok = False
                    audit_error = _audit_issue(exc)
                    log.warning("audit write failed for ingestion %s: %s", ingestion_id, type(exc).__name__)
        if audit_error is not None:
            with _state_lock:
                for r in state.results:
                    r.issues.append(audit_error)
                    if r.status == "converted":
                        r.status = "converted_with_warnings"
        with _state_lock:
            state.state = "done"
    except Exception as exc:  # unexpected orchestration failure
        log.error("ingestion %s failed: %s", ingestion_id, type(exc).__name__)
        with _state_lock:
            for r in state.results:
                if r.status in ("pending", "running"):
                    r.status = "not_converted"
                    r.error = "A conversão foi interrompida por um erro inesperado."
            state.state = "failed"
    finally:
        ctx.close()


def _inherited_issues(rec: FileRecord, sheet: str) -> list[Issue]:
    """Workbook- and sheet-level caveats (macros, external links, pivots, Power Query...) apply to every block.

    Errors at file level that did not block the conversion (e.g. POWER_QUERY_DATA_MODEL) are downgraded to
    warnings here: the block itself was converted, but the caveat must be visible on the result.
    """
    out: list[Issue] = []
    analysis = rec.analysis
    if analysis is None:
        return out
    sheet_issues = [i for s in analysis.sheets if s.name == sheet for i in s.issues]
    for i in list(analysis.issues) + sheet_issues:
        if i.severity == "info":
            continue
        # Pivot tables are scoped to the pivot's own sheet (lead decision): blocks on other sheets (e.g. the
        # pivot's source data) are raw data. The pivot's block gets its block-level PIVOT_TABLE issue anyway.
        if i.code == "PIVOT_TABLE" and i.sheet != sheet:
            continue
        copy = i.model_copy()
        if copy.severity == "error":
            copy.severity = "warning"
        if copy.sheet is None and i in sheet_issues:
            copy.sheet = sheet
        out.append(copy)
    return out


def _file_not_converted_row(rec: FileRecord) -> IngestionResult | None:
    """One row for a file that cannot be converted at all (unreadable, corrupt, unsupported, still encrypted,
    or without any data block). Returns None when the file has blocks to report individually."""
    a = rec.analysis
    if a is not None and not a.needs_password and any(s.blocks for s in a.sheets):
        return None
    issues = [i.model_copy() for i in (a.issues if a else [])]
    if a is None:
        reason = "O arquivo não pôde ser analisado. Envie-o novamente."
    elif a.needs_password:
        reason = ("O arquivo está protegido por senha e a senha não foi informada (ou está incorreta); "
                  "nenhuma aba pôde ser lida.")
    else:
        errors_ = [i for i in issues if i.severity == "error"]
        if errors_:
            reason = errors_[0].message
        else:
            reason = "Nenhuma tabela de dados foi encontrada no arquivo (abas vazias ou só com gráficos/imagens)."
            issues.append(Issue(code="NO_DATA_BLOCKS", severity="error", message=reason,
                                suggested_action="Confira se o arquivo correto foi enviado."))
    return IngestionResult(file_id=rec.file_id, file_name=rec.file_name, block_id=None, sheet=None, table=None,
                           status="not_converted", rows_written=0, issues=issues, error=reason)


def _excluded_block_row(rec: FileRecord, sheet: str, block) -> IngestionResult:
    """A block that will not be converted: excluded by the user, or not convertible (its blocking errors)."""
    blocking = [i.model_copy() for i in block.issues if i.severity == "error"]
    if block.status == "error" and blocking:
        issues, reason = blocking, blocking[0].message
    else:
        reason = "Bloco excluído da conversão pelo usuário."
        issues = [Issue(code="BLOCK_EXCLUDED_BY_USER", severity="info", sheet=sheet, block_id=block.block_id,
                        cell_range=block.range,
                        message=f"O bloco {block.range} da aba “{sheet}” foi excluído da conversão pelo usuário "
                                f"({block.row_count} linha(s) não gravadas).",
                        suggested_action="Para convertê-lo, marque o bloco como incluído no mapeamento.")]
    for i in issues:
        i.sheet = i.sheet or sheet
        i.block_id = i.block_id or block.block_id
    return IngestionResult(file_id=rec.file_id, file_name=rec.file_name, block_id=block.block_id, sheet=sheet,
                           table=None, status="not_converted", rows_written=0, issues=issues, error=reason)


def _find_block(rec: FileRecord, block_id: str):
    if rec.analysis is None:
        return None
    return next((b for s in rec.analysis.sheets for b in s.blocks if b.block_id == block_id), None)


def _block_analysis_issues(rec: FileRecord, mapping: BlockMapping) -> list[Issue]:
    """Block-level warnings from the analysis (e.g. TOTAL_ROWS_DETECTED, PIVOT_TABLE) that extract_block drops
    once the mapping resolves them. Errors are NOT copied: if still present, extract_block reports them itself
    (and marks the block not convertible); if the mapping resolved them (e.g. the column was excluded) they no
    longer apply. Issues about columns the user excluded are skipped too."""
    block = _find_block(rec, mapping.block_id)
    if block is None:
        return []
    excluded_cols: set[str] = set()
    for idx, col in enumerate(block.columns):
        m = mapping.columns[idx] if idx < len(mapping.columns) else None
        if m is not None and m.source_name != col.source_name:
            m = next((c for c in mapping.columns if c.source_name == col.source_name), m)
        if m is not None and not m.include:
            excluded_cols.add(col.name)
    return [i.model_copy() for i in block.issues
            if i.severity == "warning" and not (i.column and i.column in excluded_cols)]


def _rows_excluded_issue(rec: FileRecord, mapping: BlockMapping, written: int | None) -> Issue | None:
    """Explicit caveat in the final report when the user excluded rows (e.g. totals): what was not written."""
    import re

    block = _find_block(rec, mapping.block_id)
    if block is None or not mapping.excluded_rows:
        return None
    m = re.match(r"^[A-Z]+(\d+):[A-Z]+(\d+)$", block.range or "")
    first_data = block.header_row + block.header_rows
    last = int(m.group(2)) if m else max(mapping.excluded_rows)
    rows = sorted({r for r in mapping.excluded_rows if first_data <= r <= last})
    if not rows:
        return None
    shown = ", ".join(str(r) for r in rows[:20]) + ("…" if len(rows) > 20 else "")
    total = block.row_count
    tail = f" {written} de {total} linha(s) de dados foram gravadas." if written is not None else ""
    return Issue(code="ROWS_EXCLUDED", severity="warning", sheet=block.sheet, block_id=block.block_id,
                 affected_count=len(rows),
                 message=f"{len(rows)} linha(s) foram excluídas da conversão conforme o mapeamento "
                         f"(linhas {shown} do Excel, por exemplo totais e subtotais).{tail}",
                 suggested_action="Se alguma dessas linhas deveria estar na tabela, inclua-a no mapeamento e "
                                  "converta novamente.")


def _dedupe(issues: list[Issue], sheet: str, block_id: str) -> list[Issue]:
    """One issue per (code, sheet, block, column); keep the most severe, fill sheet/block for the audit rows."""
    out: dict[tuple, Issue] = {}
    for i in issues:
        i = i.model_copy()
        if i.sheet is None and i.code not in _FILE_LEVEL_CODES:
            i.sheet = sheet
        if i.block_id is None and i.code not in _FILE_LEVEL_CODES:
            i.block_id = block_id
        # File-level caveats may arrive twice (inherited copy + block-level copy): one per code, prefer the
        # more severe, then the more specific (with block_id/cell_range).
        key = (i.code, i.column) if i.code in _FILE_LEVEL_CODES else (i.code, i.sheet, i.block_id, i.column)
        prev = out.get(key)
        if (prev is None or SEVERITY_RANK[i.severity] > SEVERITY_RANK[prev.severity]
                or (SEVERITY_RANK[i.severity] == SEVERITY_RANK[prev.severity] and prev.block_id is None
                    and i.block_id is not None)):
            out[key] = i
    return list(out.values())


_FILE_LEVEL_CODES = {"VBA_MACROS_PRESENT", "EXTERNAL_LINKS", "POWER_QUERY_DATA_MODEL", "DATA_CONNECTIONS",
                     "LARGE_FILE", "ORIGINAL_UPLOAD_FAILED", "AUDIT_WRITE_FAILED", "PIVOT_TABLE"}


def _audit_issue(exc: Exception) -> Issue:
    from backend.app.databricks import errors as dberrors

    api = exc if isinstance(exc, ApiError) else dberrors.map_exception(exc)
    return Issue(code="AUDIT_WRITE_FAILED", severity="warning",
                 message=f"Os dados foram processados, mas o registro de auditoria (_ingestion_log/_ingestion_issues) "
                         f"não pôde ser gravado: {api.message}",
                 suggested_action="Verifique o privilégio CREATE TABLE/MODIFY no schema de destino.")


def _safe_name(name: str) -> str:
    import re

    base = re.sub(r"[^A-Za-z0-9._-]+", "_", name).strip("._") or "arquivo"
    return base[:200]
