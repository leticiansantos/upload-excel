"""Pydantic models mirroring tasks/api-contract.md exactly (single source of truth)."""
from __future__ import annotations

from typing import Literal, Optional, Union

from pydantic import BaseModel, Field

Severity = Literal["info", "warning", "error"]
ColumnType = Literal["STRING", "BIGINT", "DOUBLE", "DECIMAL(38,10)", "BOOLEAN", "DATE", "TIMESTAMP"]
FileFormat = Literal["xlsx", "xlsm", "xls", "xlsb", "csv"]
Status = Literal["ok", "warning", "error"]
WriteMode = Literal["overwrite", "append", "fail_if_exists"]
CellValue = Union[str, int, float, bool, None]

SEVERITY_RANK = {"info": 0, "warning": 1, "error": 2}
STATUS_BY_SEVERITY = {"info": "ok", "warning": "warning", "error": "error"}


class Issue(BaseModel):
    code: str
    severity: Severity
    message: str
    suggested_action: Optional[str] = None
    sheet: Optional[str] = None
    block_id: Optional[str] = None
    column: Optional[str] = None
    cell_range: Optional[str] = None
    affected_count: Optional[int] = None


class ColumnSpec(BaseModel):
    source_name: str
    name: str
    type: ColumnType
    nullable_pct: float
    conformity_pct: float
    include: bool = True


class Block(BaseModel):
    block_id: str
    sheet: str
    range: str
    source: Literal["excel_table", "detected_island", "whole_sheet"]
    header_row: int
    header_rows: int
    row_count: int
    suggested_table_name: str
    columns: list[ColumnSpec]
    preview: list[list[CellValue]]
    status: Status
    issues: list[Issue]
    excluded_rows: Optional[list[int]] = None


class SheetInfo(BaseModel):
    name: str
    index: int
    hidden: bool
    blocks: list[Block]
    issues: list[Issue]


class FileAnalysis(BaseModel):
    file_id: str
    file_name: str
    size_bytes: int
    format: FileFormat
    status: Status
    sheets: list[SheetInfo]
    issues: list[Issue]
    needs_password: Optional[bool] = None


class Target(BaseModel):
    catalog: str
    schema_: str = Field(alias="schema")

    model_config = {"populate_by_name": True}

    def dump(self) -> dict:
        return {"catalog": self.catalog, "schema": self.schema_}


class MappingColumn(BaseModel):
    source_name: str
    name: str
    type: ColumnType
    include: bool = True


class BlockMapping(BaseModel):
    block_id: str
    include: bool = True
    table_name: str
    header_row: int
    header_rows: int = 1
    columns: list[MappingColumn] = []
    excluded_rows: list[int] = []


class TableIntent(BaseModel):
    name: str
    mode: WriteMode


class TargetCheckRequest(BaseModel):
    target: Target
    tables: Optional[list[TableIntent]] = None


CheckName = Literal[
    "CATALOG_EXISTS", "USE_CATALOG", "SCHEMA_EXISTS", "USE_SCHEMA", "CREATE_TABLE", "CREATE_SCHEMA",
    "TABLE_EXISTS", "MODIFY_TABLE", "STAGING_VOLUME_WRITE",
]


class Check(BaseModel):
    name: CheckName
    table: Optional[str] = None
    ok: bool
    message: str
    reason: Optional[str] = None  # machine-readable cause of a failed check, e.g. "STORAGE_UNAVAILABLE"


class TargetCheckResponse(BaseModel):
    target: Target
    ok: bool
    checks: list[Check]
    can_create_schema: bool


class SchemaCreateRequest(BaseModel):
    target: Target


class PasswordRequest(BaseModel):
    password: str


class IngestionFile(BaseModel):
    file_id: str
    blocks: list[BlockMapping]


class IngestionRequest(BaseModel):
    target: Target
    mode: WriteMode
    files: list[IngestionFile]


ResultStatus = Literal["converted", "converted_with_warnings", "not_converted", "pending", "running"]


class IngestionResult(BaseModel):
    file_id: str
    file_name: str
    block_id: Optional[str] = None  # null for a whole file that could not be read (round-3 completeness rule)
    sheet: Optional[str] = None
    table: Optional[str] = None  # null when nothing was written (excluded block / unreadable file)
    status: ResultStatus
    rows_written: int = 0
    issues: list[Issue] = []
    error: Optional[str] = None
    table_url: Optional[str] = None


class IngestionState(BaseModel):
    ingestion_id: str
    state: Literal["running", "done", "failed"]
    target: Target
    mode: WriteMode
    results: list[IngestionResult]


def worst_status(issues: list[Issue]) -> Status:
    worst = max((SEVERITY_RANK[i.severity] for i in issues), default=0)
    return ["ok", "warning", "error"][worst]  # type: ignore[return-value]
