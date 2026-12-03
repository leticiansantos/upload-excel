// Hand-written from tasks/api-contract.md — keep in sync.
export type Severity = "info" | "warning" | "error";
export type Status = "ok" | "warning" | "error";
export type ColType = "STRING" | "BIGINT" | "DOUBLE" | "DECIMAL(38,10)" | "BOOLEAN" | "DATE" | "TIMESTAMP";
export const COL_TYPES: ColType[] = ["STRING", "BIGINT", "DOUBLE", "DECIMAL(38,10)", "BOOLEAN", "DATE", "TIMESTAMP"];

export interface Issue {
  code: string; severity: Severity; message: string; suggested_action?: string;
  sheet?: string; block_id?: string; column?: string; cell_range?: string; affected_count?: number;
}
export interface ColumnSpec {
  source_name: string; name: string; type: ColType; nullable_pct: number; conformity_pct: number; include: boolean;
}
export type Cell = string | number | boolean | null;
export interface Block {
  block_id: string; sheet: string; range: string;
  source: "excel_table" | "detected_island" | "whole_sheet";
  header_row: number; header_rows: number; row_count: number; suggested_table_name: string;
  columns: ColumnSpec[]; preview: Cell[][]; status: Status; issues: Issue[]; excluded_rows?: number[];
}
export interface SheetInfo { name: string; index: number; hidden: boolean; blocks: Block[]; issues: Issue[] }
export interface FileAnalysis {
  file_id: string; file_name: string; size_bytes: number;
  format: "xlsx" | "xlsm" | "xls" | "xlsb" | "csv";
  status: Status; sheets: SheetInfo[]; issues: Issue[]; needs_password?: boolean;
}
export interface Target { catalog: string; schema: string }
export interface BlockMapping {
  block_id: string; include: boolean; table_name: string; header_row: number; header_rows: number;
  columns: { source_name: string; name: string; type: ColType; include: boolean }[];
  excluded_rows: number[];
}
export type WriteMode = "overwrite" | "append" | "fail_if_exists";
export interface AppConfig { default_target: Target; staging_volume: string; max_file_mb: number; user: string }
export type CheckName = "CATALOG_EXISTS" | "USE_CATALOG" | "SCHEMA_EXISTS" | "USE_SCHEMA" | "CREATE_TABLE"
  | "CREATE_SCHEMA" | "TABLE_EXISTS" | "MODIFY_TABLE" | "STAGING_VOLUME_WRITE";
export interface TargetCheck { name: CheckName; table?: string | null; ok: boolean; message: string; reason?: string | null }
export interface TargetCheckResult { target: Target; ok: boolean; checks: TargetCheck[]; can_create_schema: boolean }
export type ResultStatus = "converted" | "converted_with_warnings" | "not_converted" | "pending" | "running";
export interface IngestionResult {
  file_id: string; file_name: string; block_id: string | null; sheet: string | null; table: string | null;
  status: ResultStatus; rows_written: number; issues: Issue[]; error?: string; table_url?: string;
}
export interface Ingestion {
  ingestion_id: string; state: "running" | "done" | "failed"; target: Target; mode: WriteMode; results: IngestionResult[];
}
export interface ApiErrorBody { error: { code: string; message: string; details?: Record<string, unknown> } }
