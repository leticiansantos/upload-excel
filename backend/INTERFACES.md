# Backend internal interfaces (xl1-backend). Contract types live in backend/app/models.py.

## backend/app/excel (pure Python, no Databricks)
- `engine.analyze_file(path: str, file_id: str, file_name: str, password: str | None = None) -> FileAnalysis`
  Never raises for bad input: corrupt/unsupported → status "error" + FILE_CORRUPT / UNSUPPORTED_FORMAT issue;
  encrypted without (correct) password → needs_password=True, issue FILE_ENCRYPTED / WRONG_PASSWORD, sheets=[].
- `engine.preview_block(path, file_id, file_name, password, mapping: BlockMapping) -> Block`
  Re-analysis of one block using the user's header_row/header_rows/column types/excluded_rows.
  Raises KeyError if block_id is unknown.
- `engine.extract_block(path, file_id, file_name, password, mapping: BlockMapping) -> ExtractedBlock`
  ExtractedBlock (dataclass): `df: pandas.DataFrame` with ONLY included columns, final names, dtypes matching
  the mapping types (STRING→object str, BIGINT→Int64, DOUBLE→float64, DECIMAL(38,10)→object decimal.Decimal,
  BOOLEAN→boolean, DATE→object datetime.date, TIMESTAMP→datetime64[ns]); plus column `_source_row` (Int64, 1-based
  Excel row). Excluded rows removed. `columns: list[tuple[name, type, source_name]]` (in order, without _source_row),
  `sheet: str`, `issues: list[Issue]` (conversion issues, e.g. values that failed casting → nulls + count),
  `convertible: bool` (False if block status error).
- `python -m backend.app.excel.inspect <file> [--password X] [--json]` triage CLI.
- `issues.py`: `make_issue(code, **ctx) -> Issue` with catalog of stable codes, severities, pt-BR messages, actions.

## backend/app/databricks
- `client.DbContext` dataclass: `ws: WorkspaceClient`, `token: str | None`, `host: str`, `user_name: str` (lazy),
  `sql_connect()` → databricks.sql connection on WAREHOUSE_ID. Built by `client.context_from_request(request)`:
  X-Forwarded-Access-Token header → token auth (auth_type="pat"); else `Config(profile=DATABRICKS_CONFIG_PROFILE)`.
  Never logs tokens.
- `client.execute(ctx, sql, params: dict | None = None) -> list[dict]` (named :params).
- `identifiers.validate_identifier(name) -> str` (raises ApiError 400 INVALID_IDENTIFIER), `quote(*parts) -> "`a`.`b`"`.
- `errors.map_exception(exc) -> ApiError` mapping PERMISSION_DENIED, SCHEMA_NOT_FOUND, CATALOG_NOT_FOUND,
  TABLE_OR_VIEW_ALREADY_EXISTS, TABLE_OR_VIEW_NOT_FOUND, warehouse errors... → pt-BR messages.
- `catalog.list_catalogs(ctx) -> list[str]`, `catalog.list_schemas(ctx, catalog) -> list[str]`.
- `permissions.check_target(ctx, target: Target, tables: list[TableIntent] | None) -> TargetCheckResponse`
- `permissions.create_schema(ctx, target) -> bool` (raises ApiError 403 PERMISSION_DENIED).
- `volume.upload_bytes(ctx, data: bytes, volume_path: str)`; `volume.staging_root() -> "/Volumes/c/s/v"`.
- `writer.write_block(ctx, target, table, mode, extracted: ExtractedBlock, *, ingestion_id, file_name, staging_dir)
   -> int rows_written` — writes parquet (with lineage columns _source_file, _source_sheet, _source_row,
  _ingested_at, _ingestion_id) to staging_dir on the volume, then CTAS (overwrite/new, fail_if_exists honored) or
  INSERT (append) from read_files(parquet), then column COMMENTs with original header.
- `audit.ensure_audit_tables(ctx, target)`; `audit.log_result(ctx, target, ingestion_id, user, result: IngestionResult,
   started_at, finished_at)`; `audit.log_issues(ctx, target, ingestion_id, file_name, sheet, issues)`.

## Env
WAREHOUSE_ID (<warehouse-id>), DEFAULT_CATALOG (<catalog>), DEFAULT_SCHEMA (excel_ingestion),
STAGING_VOLUME (<catalog>.excel_ingestion._excel_uploads), MAX_FILE_MB (50), DATABRICKS_CONFIG_PROFILE (your CLI profile, locally).
