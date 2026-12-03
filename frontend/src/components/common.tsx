import type { ReactNode } from "react";
import type { Cell, Issue, Severity, Status } from "../api/types";
import { Icon } from "./Icon";
import { sevLabel, sevOrder } from "../lib/format";

const statusMeta: Record<Status, { cls: string; icon: string; label: string }> = {
  ok: { cls: "chip-ok", icon: "check", label: "OK" },
  warning: { cls: "chip-warning", icon: "warn", label: "Aviso" },
  error: { cls: "chip-error", icon: "error", label: "Erro" },
};
export function StatusChip({ status, label }: { status: Status; label?: string }) {
  const m = statusMeta[status];
  return <span className={`chip ${m.cls}`}><Icon name={m.icon} size={12} />{label ?? m.label}</span>;
}
export function SeverityIcon({ s, size = 16 }: { s: Severity; size?: number }) {
  const color = s === "error" ? "var(--err-fg)" : s === "warning" ? "var(--warn-fg)" : "var(--info-fg)";
  return <span style={{ color, display: "inline-flex" }} title={sevLabel[s]}><Icon name={s === "error" ? "error" : s === "warning" ? "warn" : "info"} size={size} /></span>;
}

export function Loading({ text = "Carregando…" }: { text?: string }) {
  return <div role="status" aria-live="polite" style={{ display: "flex", alignItems: "center", gap: 10, padding: 24, color: "var(--gray-text)" }}>
    <span className="inline-block size-4 animate-spin rounded-full border-2 border-current border-t-transparent" />{text}</div>;
}
export function ErrorBox({ message, onRetry }: { message: string; onRetry?: () => void }) {
  return <div role="alert" className="callout callout-error" style={{ alignItems: "center" }}>
    <Icon name="error" /><span style={{ flex: 1 }}>{message}</span>
    {onRetry && <button className="rounded border px-2 py-1 text-xs font-semibold" style={{ borderColor: "var(--err-bd)", background: "#fff" }} onClick={onRetry}>Tentar novamente</button>}
  </div>;
}
export function EmptyState({ icon = "file", title, children }: { icon?: string; title: string; children?: ReactNode }) {
  return <div style={{ textAlign: "center", padding: "32px 16px", color: "var(--gray-text)" }}>
    <div style={{ display: "inline-flex", padding: 10, borderRadius: 999, background: "var(--oat-dark)", marginBottom: 8 }}><Icon name={icon} size={20} /></div>
    <div style={{ fontWeight: 600, color: "var(--navy)" }}>{title}</div><div>{children}</div></div>;
}
export function Callout({ kind, title, children }: { kind: "ok" | "warning" | "error" | "info"; title?: string; children?: ReactNode }) {
  const icon = kind === "ok" ? "check" : kind === "warning" ? "warn" : kind === "error" ? "error" : "info";
  return <div className={`callout callout-${kind}`} role={kind === "error" ? "alert" : undefined}>
    <span style={{ marginTop: 1 }}><Icon name={icon} /></span>
    <div>{title && <div style={{ fontWeight: 700 }}>{title}</div>}<div>{children}</div></div></div>;
}

/** Issues grouped by severity with suggested actions. */
export function IssueList({ issues, compact }: { issues: Issue[]; compact?: boolean }) {
  if (!issues.length) return <div style={{ color: "var(--gray-text)" }}>Nenhum problema encontrado.</div>;
  return <div style={{ display: "grid", gap: 10 }}>
    {sevOrder.map((sev) => {
      const list = issues.filter((i) => i.severity === sev);
      if (!list.length) return null;
      const head = <div style={{ fontSize: 12, fontWeight: 700, textTransform: "uppercase", letterSpacing: ".04em", color: "var(--gray-text)", marginBottom: 4 }}>{sevLabel[sev]} ({list.length})</div>;
      const body =
        <ul style={{ listStyle: "none", margin: 0, padding: 0, display: "grid", gap: 6 }}>
          {list.map((i, k) => <li key={k} className={`callout callout-${sev}`} style={{ padding: compact ? "6px 10px" : undefined }}>
            <SeverityIcon s={sev} />
            <div style={{ minWidth: 0 }}>
              <div>{i.message}</div>
              <div style={{ fontSize: 12, opacity: .85, display: "flex", flexWrap: "wrap", gap: "2px 12px" }}>
                <span className="mono">{i.code}</span>
                {i.sheet && <span>Aba: {i.sheet}</span>}{i.column && <span>Coluna: {i.column}</span>}
                {i.cell_range && <span>Intervalo: <span className="mono">{i.cell_range}</span></span>}
                {i.affected_count != null && <span>{i.affected_count.toLocaleString("pt-BR")} item(ns) afetado(s)</span>}
              </div>
              {i.suggested_action && <div style={{ marginTop: 2 }}><strong>Ação sugerida:</strong> {i.suggested_action}</div>}
            </div></li>)}
        </ul>;
      return sev === "info" && list.length > 2
        ? <details key={sev}><summary style={{ cursor: "pointer", marginBottom: 6, display: "list-item" }}>{head}</summary>{body}</details>
        : <section key={sev} aria-label={sevLabel[sev]}>{head}{body}</section>;
    })}
  </div>;
}

/** Preview grid with sticky header + row numbers and horizontal scroll. firstRow = Excel row number of first data row. */
export function PreviewGrid({ headers, rows, firstRow, excluded = [], maxHeight }: { headers: string[]; rows: Cell[][]; firstRow?: number; excluded?: number[]; maxHeight?: number }) {
  if (!rows.length) return <EmptyState icon="table" title="Sem linhas para pré-visualizar" />;
  return <div className="grid-wrap" style={maxHeight ? { maxHeight } : undefined} tabIndex={0} role="region" aria-label="Pré-visualização dos dados">
    <table className="dgrid">
      <thead><tr>{firstRow != null && <th className="rownum">#</th>}{headers.map((h, i) => <th key={i}>{h || <em style={{ fontWeight: 400 }}>(sem nome)</em>}</th>)}</tr></thead>
      <tbody>{rows.map((r, ri) => {
        const rn = firstRow != null ? firstRow + ri : undefined;
        return <tr key={ri} className={rn != null && excluded.includes(rn) ? "excluded" : undefined}>
          {rn != null && <td className="rownum">{rn}</td>}
          {r.map((c, ci) => <td key={ci} className={c == null ? "null" : typeof c === "number" ? "num" : undefined} title={c == null ? "" : String(c)}>
            {c == null ? "nulo" : typeof c === "number" ? c.toLocaleString("pt-BR", { maximumFractionDigits: 10 }) : String(c)}</td>)}
        </tr>;
      })}</tbody></table></div>;
}

export function Logo({ size = 28 }: { size?: number }) {
  return <svg width={size} height={size} viewBox="0 0 32 32" aria-hidden="true"><path d="M16 4l11 6-11 6-11-6z M5 15l11 6 11-6 M5 20.5l11 6 11-6" fill="none" stroke="#FF3621" strokeWidth="2.6" strokeLinejoin="round" /></svg>;
}
