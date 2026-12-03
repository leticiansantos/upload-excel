"""Write one extracted block to a Delta table: parquet on the staging volume → CTAS / INSERT via the warehouse.

SQL templates (identifiers validated + backtick-quoted, path passed as a native parameter):

  overwrite        CREATE OR REPLACE TABLE <t> COMMENT '<tbl comment>' AS <select>
  fail_if_exists   CREATE TABLE <t> COMMENT '<tbl comment>' AS <select>       (TABLE_OR_VIEW_ALREADY_EXISTS → 409)
  append           INSERT INTO <t> (<cols>) <select>                          (table missing → CREATE TABLE ... AS)
  then (created)   ALTER TABLE <t> ALTER COLUMN <c1> COMMENT '<header>', <c2> COMMENT '...', ...

  <select> = SELECT CAST(`c` AS <TYPE>) AS `c`, ..., CAST(`_source_file` AS STRING) AS `_source_file`, ...
             FROM read_files(:path, format => 'parquet')

Delta CTAS does not accept a column list (with types or comments), so types come from explicit CASTs and the
column comments are applied in one multi-column ALTER right after the atomic CTAS.
"""
from __future__ import annotations

import datetime as dt
import decimal
import io
import logging
from typing import TYPE_CHECKING, Optional

import pandas as pd
import pyarrow as pa
import pyarrow.parquet as pq

from ..errors import ApiError
from ..models import Target
from .client import DbContext, execute
from .errors import map_exception
from .identifiers import quote, sql_string, validate_identifier, validate_sanitized
from .volume import check_path, delete_file, upload_bytes

if TYPE_CHECKING:  # pragma: no cover
    from ..excel.engine import ExtractedBlock

log = logging.getLogger(__name__)

APP_NAME = "excel-to-delta"
_DEC_Q = decimal.Decimal(1).scaleb(-10)

PA_TYPES: dict[str, pa.DataType] = {
    "STRING": pa.string(),
    "BIGINT": pa.int64(),
    "DOUBLE": pa.float64(),
    "DECIMAL(38,10)": pa.decimal128(38, 10),
    "BOOLEAN": pa.bool_(),
    "DATE": pa.date32(),
    "TIMESTAMP": pa.timestamp("us"),
}

LINEAGE: list[tuple[str, str, str]] = [
    ("_source_file", "STRING", "Linhagem: nome do arquivo de origem"),
    ("_source_sheet", "STRING", "Linhagem: aba de origem"),
    ("_source_row", "BIGINT", "Linhagem: linha de origem no Excel (1-based)"),
    ("_ingested_at", "TIMESTAMP", "Linhagem: momento da ingestão (UTC)"),
    ("_ingestion_id", "STRING", "Linhagem: id da ingestão no app excel-to-delta"),
]


# ---- parquet ----------------------------------------------------------------------------------

def _none_if_na(v):
    try:
        return None if v is None or pd.isna(v) else v
    except (TypeError, ValueError):
        return v


def _to_arrow(series: pd.Series, sql_type: str) -> pa.Array:
    t = PA_TYPES[sql_type]
    if sql_type == "STRING":
        vals = [None if (v := _none_if_na(x)) is None else str(v) for x in series]
        return pa.array(vals, type=t)
    if sql_type == "DECIMAL(38,10)":
        out = []
        for x in series:
            v = _none_if_na(x)
            if v is None:
                out.append(None)
                continue
            d = v if isinstance(v, decimal.Decimal) else decimal.Decimal(str(v))
            out.append(d.quantize(_DEC_Q, rounding=decimal.ROUND_HALF_UP) if d.is_finite() else None)
        return pa.array(out, type=t)
    if sql_type == "DATE":
        out = []
        for x in series:
            v = _none_if_na(x)
            if isinstance(v, (pd.Timestamp, dt.datetime)):
                v = v.date()
            out.append(v)
        return pa.array(out, type=t)
    if sql_type == "TIMESTAMP":
        s = pd.to_datetime(series, errors="coerce")
        if getattr(s.dt, "tz", None) is not None:
            s = s.dt.tz_convert("UTC").dt.tz_localize(None)
        return pa.array(s, from_pandas=True).cast(t, safe=False)
    if sql_type == "BIGINT":
        return pa.array(pd.array(series, dtype="Int64"), type=t)
    if sql_type == "BOOLEAN":
        return pa.array(pd.array(series, dtype="boolean"), type=t)
    if sql_type == "DOUBLE":
        return pa.array(pd.to_numeric(series, errors="coerce").astype("float64"), type=t, from_pandas=True)
    raise ValueError(f"unsupported type {sql_type}")


def build_parquet(extracted: "ExtractedBlock", *, ingestion_id: str, file_name: str,
                  ingested_at: dt.datetime) -> tuple[bytes, list[tuple[str, str, str]]]:
    """Parquet bytes with an explicit schema + the full column list [(name, type, comment)]."""
    df = extracted.df
    n = len(df)
    arrays, fields, cols = [], [], []
    for name, sql_type, source_name in extracted.columns:
        validate_sanitized(name, "coluna")
        if sql_type not in PA_TYPES:
            raise ApiError(400, "INVALID_TYPE", f"Tipo de coluna não suportado: {sql_type}.")
        arrays.append(_to_arrow(df[name], sql_type))
        fields.append(pa.field(name, PA_TYPES[sql_type]))
        cols.append((name, sql_type, str(source_name if source_name is not None else name)))

    if ingested_at.tzinfo is None:
        ingested_at = ingested_at.replace(tzinfo=dt.timezone.utc)
    src_row = df["_source_row"] if "_source_row" in df.columns else pd.Series([None] * n)
    lineage_arrays = [
        pa.array([file_name] * n, type=pa.string()),
        pa.array([extracted.sheet] * n, type=pa.string()),
        pa.array(pd.array(src_row, dtype="Int64"), type=pa.int64()),
        pa.array([ingested_at] * n, type=pa.timestamp("us", tz="UTC")),
        pa.array([ingestion_id] * n, type=pa.string()),
    ]
    lineage_types = [pa.string(), pa.string(), pa.int64(), pa.timestamp("us", tz="UTC"), pa.string()]
    for (name, sql_type, comment), arr, t in zip(LINEAGE, lineage_arrays, lineage_types):
        arrays.append(arr)
        fields.append(pa.field(name, t))
        cols.append((name, sql_type, comment))

    table = pa.Table.from_arrays(arrays, schema=pa.schema(fields))
    buf = io.BytesIO()
    pq.write_table(table, buf, compression="snappy")
    return buf.getvalue(), cols


# ---- SQL --------------------------------------------------------------------------------------

def _select_sql(cols: list[tuple[str, str, str]]) -> str:
    projections = ", ".join(f"CAST(`{c}` AS {t}) AS `{c}`" for c, t, _ in cols)
    return f"SELECT {projections} FROM read_files(:path, format => 'parquet')"


def _comments_sql(qt: str, cols: list[tuple[str, str, str]]) -> str:
    parts = ", ".join(f"`{c}` COMMENT {sql_string(comment[:1000])}" for c, _, comment in cols)
    return f"ALTER TABLE {qt} ALTER COLUMN {parts}"


def _ctas(ctx: DbContext, qt: str, cols, path: str, table_comment: str, replace: bool) -> None:
    verb = "CREATE OR REPLACE TABLE" if replace else "CREATE TABLE"
    execute(ctx, f"{verb} {qt} COMMENT {sql_string(table_comment)} AS {_select_sql(cols)}", {"path": path})
    try:
        execute(ctx, _comments_sql(qt, cols))
    except Exception as exc:  # data is already committed; comments are best effort
        log.warning("column comments failed on %s: %s", qt, map_exception(exc).code)


def _rows_from(result: list[dict]) -> Optional[int]:
    if result:
        for k in ("num_inserted_rows", "num_affected_rows"):
            if result[0].get(k) is not None:
                return int(result[0][k])
    return None


def write_block(
    ctx: DbContext,
    target: Target,
    table: str,
    mode: str,
    extracted: "ExtractedBlock",
    *,
    ingestion_id: str,
    file_name: str,
    staging_dir: str,
    ingested_at: Optional[dt.datetime] = None,
) -> int:
    """Write ``extracted`` into ``target.table`` with ``mode``; returns rows written.

    Raises ApiError (mapped): TABLE_ALREADY_EXISTS (fail_if_exists), SCHEMA_MISMATCH (append), PERMISSION_DENIED,
    STORAGE_UNAVAILABLE, WAREHOUSE_UNAVAILABLE, ...
    """
    if mode not in ("overwrite", "append", "fail_if_exists"):
        raise ApiError(400, "INVALID_MODE", f"Modo de gravação inválido: {mode!r}.")
    cat = validate_identifier(target.catalog, "catálogo")
    sch = validate_identifier(target.schema_, "schema")
    tname = validate_sanitized(table, "tabela")
    qt = quote(cat, sch, tname)
    ingested_at = ingested_at or dt.datetime.now(dt.timezone.utc)

    data, cols = build_parquet(extracted, ingestion_id=ingestion_id, file_name=file_name, ingested_at=ingested_at)
    path = check_path(f"{staging_dir.rstrip('/')}/data.parquet")
    upload_bytes(ctx, data, path)
    table_comment = f"Importado de {file_name} / {extracted.sheet} pelo app {APP_NAME}"
    n = len(extracted.df)

    try:
        if mode == "overwrite":
            _ctas(ctx, qt, cols, path, table_comment, replace=True)
            rows = n
        elif mode == "fail_if_exists":
            _ctas(ctx, qt, cols, path, table_comment, replace=False)
            rows = n
        else:
            col_list = ", ".join(f"`{c}`" for c, _, _ in cols)
            insert = f"INSERT INTO {qt} ({col_list}) {_select_sql(cols)}"
            try:
                rows = _rows_from(execute(ctx, insert, {"path": path}))
            except Exception as exc:
                if map_exception(exc).code != "TABLE_NOT_FOUND":
                    raise
                try:
                    _ctas(ctx, qt, cols, path, table_comment, replace=False)
                    rows = n
                except Exception as exc2:  # created concurrently → insert again
                    if map_exception(exc2).code != "TABLE_ALREADY_EXISTS":
                        raise
                    rows = _rows_from(execute(ctx, insert, {"path": path}))
            if rows is None:
                rows = n
    except ApiError:
        raise
    except Exception as exc:
        raise map_exception(exc, subject=qt) from exc

    try:
        delete_file(ctx, path)
    except Exception as exc:  # keep going; the staging dir is just larger
        log.warning("could not delete staging parquet %s: %s", path, getattr(exc, "code", type(exc).__name__))
    return rows
