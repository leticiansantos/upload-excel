# Expected-result spec format (qa/expected/<fixture_stem>.yaml)

Issue codes are not frozen by the backend yet, so issues are matched by **regex on `code`** (case-insensitive),
optionally with a severity. Every key is optional unless stated.

```yaml
fixture: 01_clean_single.xlsx        # required, file name inside qa/fixtures/
description: "texto pt-BR"
catalog: [1, 16]                     # catalog items (tasks/todo.md) covered
password: null                       # if set, harness calls POST /api/files/{id}/password with it
expect:
  upload_http: 200                   # expected HTTP status of POST /api/files (default 200)
  format: xlsx
  file_status: ok|warning|error
  needs_password: false
  sheet_count: 1
  hidden_sheets: ["Oculta"]
  file_issues:                       # workbook-level issues that MUST appear (file.issues or any sheet/block issue)
    - {code: "VBA|MACRO", severity: warning}
  forbidden_issues: ["ERROR"]        # regexes that must NOT appear anywhere
  convertible: true                  # false => every block must be status=error or ingestion result not_converted
  block_count: 1                     # total blocks across all sheets (exact) ; or block_count_min
  blocks:
    - sheet: "Vendas"                # required; matched with `nth` (0-based order within that sheet, by block_id)
      nth: 0
      source: excel_table|detected_island|whole_sheet
      range: "A1:E11"
      header_row: 1
      header_rows: 1
      row_count: 10                  # analysis row_count
      status: ok|warning|error
      columns:                       # ordered list of the NON-lineage columns (exact names) ; types optional
        - {name: id, type: BIGINT}
        - {name: data_venda, type: DATE}
      columns_subset: true           # if true, listed columns must exist (any order) instead of exact list
      issues:                        # block issues that MUST appear (also searched in sheet/file issues)
        - {code: "MERGED", severity: warning, column: null, affected_count: 3}
      excluded_rows_contains: [12]
      ingest: true                   # include in ingestion (default true unless status=error)
      delta:                         # checks on the resulting Delta table (only if ingested)
        row_count: 10
        result_status: converted|converted_with_warnings|not_converted
        types: {valor: "DECIMAL(38,10)", data_venda: DATE}   # Delta column type (DESCRIBE)
        values:                      # spot checks, row selected by _source_row (Excel row number)
          - {source_row: 2, column: valor, equals: "1234.56"}   # compared as strings after normalisation
          - {source_row: 3, column: formula_col, is_null: true}
        sql:                         # free SQL; {table} replaced by fully-qualified table
          - {query: "SELECT sum(valor) FROM {table}", equals: [["5500.0000000000"]]}
```
Lineage columns checked for every ingested table: `_source_file, _source_sheet, _source_row, _ingested_at, _ingestion_id`.
Audit checks: `<target>._ingestion_log` has a row for the ingestion_id + table; `_ingestion_issues` rows count ≥ number of issues reported.

## Additions (QA lead)
- Block matching: if a block spec has `range`, match the block with exactly that range in that sheet first; fall back to `nth`.
- `columns_valid_names: true` → every column name matches `^[a-z_][a-z0-9_]*$` and names are unique within the block.
- `delta.comments: {col: "Original Header"}` → column COMMENT in Delta contains the original header text.
- `block_count_min: N` → at least N blocks.
- `sheet_blocks: {"Vazia": 0}` → exact number of blocks on that sheet.
