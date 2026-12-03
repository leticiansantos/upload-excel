// Mock layer, enabled only with VITE_MOCK=1 (dev). Final verification must use the real backend.
import type * as T from "./types";

const delay = <R,>(v: R, ms = 400) => new Promise<R>((r) => setTimeout(() => r(v), ms));

const mkBlock = (id: string, sheet: string, over: Partial<T.Block> = {}): T.Block => ({
  block_id: id, sheet, range: "A1:D6", source: "excel_table", header_row: 1, header_rows: 1, row_count: 5,
  suggested_table_name: sheet.toLowerCase(),
  columns: [
    { source_name: "Produto", name: "produto", type: "STRING", nullable_pct: 0, conformity_pct: 100, include: true },
    { source_name: "Preço Unitário", name: "preco_unitario", type: "DECIMAL(38,10)", nullable_pct: 0, conformity_pct: 96, include: true },
    { source_name: "Qtd", name: "qtd", type: "BIGINT", nullable_pct: 10, conformity_pct: 100, include: true },
    { source_name: "Data", name: "data", type: "DATE", nullable_pct: 0, conformity_pct: 100, include: true },
  ],
  preview: [["Caneta", 1.5, 10, "2024-01-02"], ["Caderno", 12.9, 3, "2024-01-03"], ["Lápis", 0.8, null, "2024-01-05"],
    ["Total", 15.2, 13, null]],
  status: "ok", issues: [], excluded_rows: [], ...over,
});

const analysis = (name: string): T.FileAnalysis => ({
  file_id: "f_" + Math.random().toString(36).slice(2, 8), file_name: name, size_bytes: 48213, format: "xlsx",
  status: "warning",
  issues: [{ code: "VBA_MACROS_PRESENT", severity: "warning", message: "O arquivo contém macros VBA. Elas não são executadas; os dados podem estar desatualizados.", suggested_action: "Abra o arquivo no Excel, recalcule e salve antes de enviar." }],
  sheets: [
    { name: "Vendas", index: 0, hidden: false, issues: [], blocks: [
      mkBlock("0-1", "Vendas", { status: "warning", excluded_rows: [5],
        issues: [{ code: "TOTAL_ROW", severity: "warning", message: "A linha 5 parece um total e foi sugerida para exclusão.", suggested_action: "Confirme a exclusão no mapeamento.", cell_range: "A5:D5" }] }),
      mkBlock("0-2", "Vendas", { range: "G3:H9", source: "detected_island", suggested_table_name: "vendas_2" })] },
    { name: "Estoque", index: 1, hidden: true, issues: [], blocks: [
      mkBlock("1-1", "Estoque", { status: "error", issues: [{ code: "FORMULA_NO_CACHED_VALUE", severity: "error", message: "Coluna com fórmulas sem valor em cache (3 células).", column: "preco_unitario", affected_count: 3, suggested_action: "Abra e salve o arquivo no Excel." }] })] },
  ],
});

let ing = 0;
export const mockApi = {
  config: () => delay<T.AppConfig>({ default_target: { catalog: "demo_catalog", schema: "excel_ingestion" }, staging_volume: "demo_catalog.excel_ingestion._excel_uploads", max_file_mb: 50, user: "user@example.com" }),
  catalogs: () => delay({ catalogs: ["demo_catalog", "main", "samples"] }),
  schemas: (c: string) => delay({ schemas: c === "demo_catalog" ? ["excel_ingestion", "default"] : ["default"] }),
  checkTarget: (target: T.Target) => delay<T.TargetCheckResult>({
    target, ok: target.schema === "excel_ingestion", can_create_schema: target.schema !== "excel_ingestion",
    checks: [
      { name: "CATALOG_EXISTS", ok: true, message: "O catálogo existe." },
      { name: "USE_CATALOG", ok: true, message: "Você pode usar o catálogo." },
      { name: "SCHEMA_EXISTS", ok: target.schema === "excel_ingestion", message: target.schema === "excel_ingestion" ? "O schema existe." : "O schema não existe." },
      { name: "CREATE_TABLE", ok: target.schema === "excel_ingestion", message: "Permissão para criar tabelas." },
      { name: "STAGING_VOLUME_WRITE", ok: true, message: "Escrita no volume de staging permitida." },
    ] }),
  createSchema: (_t: T.Target) => delay({ created: true }),
  uploadFile: (f: File, _p?: string) => delay(analysis(f.name), 900),
  getFile: (_id: string) => delay(analysis("x.xlsx")),
  sendPassword: (_id: string, _p: string) => delay(analysis("protegido.xlsx")),
  previewBlock: (_f: string, b: string, m: T.BlockMapping) => delay(mkBlock(b, "Vendas", { header_row: m.header_row, header_rows: m.header_rows })),
  startIngestion: (_b: unknown) => delay({ ingestion_id: "ing_" + ++ing }),
  getIngestion: (id: string) => delay<T.Ingestion>({
    ingestion_id: id, state: "done", target: { catalog: "demo_catalog", schema: "excel_ingestion" }, mode: "overwrite",
    results: [
      { file_id: "a", file_name: "vendas.xlsx", block_id: "0-1", sheet: "Vendas", table: "demo_catalog.excel_ingestion.vendas", status: "converted_with_warnings", rows_written: 4, issues: [], table_url: "#" },
      { file_id: "a", file_name: "vendas.xlsx", block_id: "1-1", sheet: "Estoque", table: "demo_catalog.excel_ingestion.estoque", status: "not_converted", rows_written: 0, issues: [], error: "Fórmulas sem valor em cache." },
    ] }),
  reportUrl: (id: string) => `/api/ingestions/${id}/report.csv`,
};
