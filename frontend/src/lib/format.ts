import type { BlockMapping, Block, Severity } from "../api/types";
export const fmtBytes = (n: number) => n < 1024 ? `${n} B` : n < 1048576 ? `${(n / 1024).toFixed(1).replace(".", ",")} KB` : `${(n / 1048576).toFixed(1).replace(".", ",")} MB`;
export const fmtInt = (n: number) => n.toLocaleString("pt-BR");
export const TABLE_NAME_RE = /^[a-z][a-z0-9_]*$/;
export function validateTableName(n: string): string | null {
  if (!n) return "Informe o nome da tabela.";
  if (n.length > 128) return "O nome deve ter no máximo 128 caracteres.";
  if (!/^[a-z0-9_]+$/.test(n)) return "Use apenas letras minúsculas (a–z), números e _.";
  if (!/^[a-z_]/.test(n)) return "O nome não pode começar com número.";
  return null;
}
export function blockToMapping(b: Block): BlockMapping {
  return {
    block_id: b.block_id, include: b.status !== "error", table_name: b.suggested_table_name,
    header_row: b.header_row, header_rows: b.header_rows,
    columns: b.columns.map((c) => ({ source_name: c.source_name, name: c.name, type: c.type, include: c.include })),
    excluded_rows: [...(b.excluded_rows ?? [])],
  };
}
export const sevOrder: Severity[] = ["error", "warning", "info"];
export const sevLabel: Record<Severity, string> = { error: "Erros", warning: "Avisos", info: "Informações" };
