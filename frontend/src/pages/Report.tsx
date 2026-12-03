import { useCallback, useEffect, useMemo, useRef, useState, type CSSProperties } from "react";
import { api, ApiError } from "../api/client";
import type { Ingestion, IngestionResult, ResultStatus, WriteMode } from "../api/types";
import { Callout, EmptyState, ErrorBox, IssueList, Loading } from "../components/common";
import { Icon } from "../components/Icon";
import { fmtInt } from "../lib/format";
import { useApp } from "../state";

const POLL_MS = 1500;
const MAX_FAILURES = 5;

const modeLabel: Record<WriteMode, string> = {
  overwrite: "Sobrescrever tabela existente",
  append: "Acrescentar às linhas existentes",
  fail_if_exists: "Falhar se a tabela já existir",
};

const statusMeta: Record<ResultStatus, { cls: string; icon: string; label: string }> = {
  converted: { cls: "chip-ok", icon: "check", label: "Convertido" },
  converted_with_warnings: { cls: "chip-warning", icon: "warn", label: "Convertido com ressalvas" },
  not_converted: { cls: "chip-error", icon: "error", label: "Não convertido" },
  pending: { cls: "chip-neutral", icon: "info", label: "Pendente" },
  running: { cls: "chip-info", icon: "", label: "Em execução" },
};
const statusRank: Record<ResultStatus, number> = { not_converted: 0, converted_with_warnings: 1, running: 2, pending: 3, converted: 4 };

const Spinner = ({ size = 12 }: { size?: number }) =>
  <span aria-hidden="true" className="inline-block animate-spin rounded-full border-2 border-current border-t-transparent" style={{ width: size, height: size }} />;

const excludedByUser = (r: IngestionResult) => r.status === "not_converted" && r.issues.some((i) => i.code === "BLOCK_EXCLUDED_BY_USER");

function ResultChip({ status, excluded }: { status: ResultStatus; excluded?: boolean }) {
  if (excluded) return <span className="chip chip-neutral"><Icon name="info" size={12} />Excluído por você</span>;
  const m = status === "not_converted" ? { ...statusMeta.not_converted, label: "Não convertível" } : statusMeta[status];
  return <span className={`chip ${m.cls}`}>{status === "running" ? <Spinner /> : <Icon name={m.icon} size={12} />}{m.label}</span>;
}

const btn: CSSProperties = { display: "inline-flex", alignItems: "center", gap: 6, padding: "6px 12px", borderRadius: 6, fontWeight: 600, fontSize: 13, border: "1px solid var(--input)", background: "#fff", color: "var(--navy)", cursor: "pointer", textDecoration: "none" };
const btnPrimary: CSSProperties = { ...btn, background: "var(--primary)", borderColor: "var(--primary)", color: "var(--primary-foreground)" };

function Stat({ label, value, kind, note }: { label: string; value: string; note?: string; kind: "ok" | "warning" | "error" | "info" | "neutral" }) {
  const fg = kind === "neutral" ? "var(--navy)" : `var(--${kind === "info" ? "info" : kind === "ok" ? "ok" : kind === "warning" ? "warn" : "err"}-fg)`;
  return <div className="panel" style={{ padding: "10px 14px", minWidth: 150, flex: "1 1 150px" }}>
    <div style={{ fontSize: 12, color: "var(--gray-text)" }}>{label}</div>
    <div style={{ fontSize: 22, fontWeight: 700, color: fg, fontVariantNumeric: "tabular-nums" }}>{value}</div>
    {note && <div style={{ fontSize: 12, color: "var(--gray-text)" }}>{note}</div>}
  </div>;
}

function ResultRow({ r, open, onToggle }: { r: IngestionResult; open: boolean; onToggle: () => void }) {
  const excluded = excludedByUser(r);
  const bad = r.status === "not_converted" && !excluded;
  const hasDetail = !!r.error || r.issues.length > 0;
  const cell: CSSProperties = { padding: "7px 10px", verticalAlign: "top", borderBottom: "1px solid var(--gray-line)" };
  const bg = bad ? "var(--err-bg)" : undefined;
  return <>
    <tr style={{ background: bg }}>
      <td style={{ ...cell, width: 28, paddingRight: 0, borderLeft: bad ? "4px solid var(--err-fg)" : "4px solid transparent" }}>
        {hasDetail && <button type="button" onClick={onToggle} aria-expanded={open} aria-label={open ? "Recolher detalhes" : "Expandir detalhes"}
          style={{ background: "none", border: 0, cursor: "pointer", padding: 2, color: "var(--navy)", transform: open ? "rotate(90deg)" : undefined }}>
          <Icon name="chevron" size={14} /></button>}
      </td>
      <td style={cell}>{r.file_name}</td>
      <td style={cell}>{r.sheet ?? "—"}</td>
      <td style={cell}>
        <div className="mono" style={{ wordBreak: "break-all" }}>{r.table ?? "—"}</div>
        {r.table_url && <a href={r.table_url} target="_blank" rel="noopener noreferrer" style={{ fontSize: 12, color: "var(--info-fg)", display: "inline-flex", gap: 4, alignItems: "center" }}>
          <Icon name="link" size={12} />Abrir no Catalog Explorer</a>}
      </td>
      <td style={cell}><ResultChip status={r.status} excluded={excluded} /></td>
      <td style={{ ...cell, textAlign: "right", fontVariantNumeric: "tabular-nums" }}>{r.status === "pending" || r.status === "running" ? "—" : fmtInt(r.rows_written)}</td>
    </tr>
    {open && hasDetail && <tr style={{ background: bg }}>
      <td style={{ ...cell, borderLeft: bad ? "4px solid var(--err-fg)" : "4px solid transparent" }} />
      <td colSpan={5} style={{ ...cell, display: "table-cell" }}>
        <div style={{ display: "grid", gap: 8 }}>
          {r.error && (bad
            ? (r.issues.some((i) => i.message === r.error) ? null : <Callout kind="error" title="Por que não foi convertido">{r.error}</Callout>)
            : <Callout kind="warning" title="Detalhe">{r.error}</Callout>)}
          {r.issues.length > 0 && <IssueList issues={r.issues} compact />}
        </div>
      </td>
    </tr>}
  </>;
}

export default function ReportPage() {
  const { ingestionId, reset, go, target, mode } = useApp();
  const [data, setData] = useState<Ingestion | null>(null);
  const [failures, setFailures] = useState(0);
  const [fatal, setFatal] = useState<string | null>(null);
  const [gone, setGone] = useState(false);
  const [attempt, setAttempt] = useState(0); // bump to restart polling
  const [expanded, setExpanded] = useState<Record<string, boolean>>({});
  const [userToggled, setUserToggled] = useState<Record<string, boolean>>({});
  const lastError = useRef("");

  useEffect(() => {
    if (!ingestionId) return;
    let cancelled = false;
    let timer: ReturnType<typeof setTimeout> | undefined;
    let consecutive = 0;
    setFatal(null); setFailures(0); setGone(false);
    const tick = async () => {
      try {
        const d = await api.getIngestion(ingestionId);
        if (cancelled) return;
        consecutive = 0; setFailures(0); setData(d);
        if (d.state === "running") timer = setTimeout(tick, POLL_MS);
      } catch (e) {
        if (cancelled) return;
        if (e instanceof ApiError && e.status === 404) {
          setFatal("Esta conversão não foi encontrada no servidor (ele pode ter sido reiniciado). Volte ao mapeamento e inicie a conversão novamente."); setFailures(0); setGone(true); return;
        }
        consecutive += 1; setFailures(consecutive);
        lastError.current = e instanceof ApiError ? e.message : "Falha ao consultar o andamento da conversão.";
        if (consecutive >= MAX_FAILURES) { setFatal(lastError.current); return; }
        timer = setTimeout(tick, POLL_MS);
      }
    };
    void tick(); // sequential: next tick is scheduled only after the previous request settles
    return () => { cancelled = true; if (timer) clearTimeout(timer); };
  }, [ingestionId, attempt]);

  const retry = useCallback(() => setAttempt((a) => a + 1), []);
  const toggle = (key: string, def: boolean) => {
    setUserToggled((u) => ({ ...u, [key]: true }));
    setExpanded((x) => ({ ...x, [key]: !(userToggled[key] ? x[key] : def) }));
  };

  const results = data?.results ?? [];
  const sorted = useMemo(() => results.map((r, i) => ({ r, i })).sort((a, b) => statusRank[a.r.status] - statusRank[b.r.status] || a.i - b.i).map((x) => x.r), [results]);
  const count = (s: ResultStatus) => results.filter((r) => r.status === s).length;
  const finished = results.filter((r) => r.status !== "pending" && r.status !== "running").length;
  const total = results.length;
  const pct = total ? Math.round((finished / total) * 100) : 0;
  const allNotConv = results.filter((r) => r.status === "not_converted");
  const userExcluded = allNotConv.filter(excludedByUser);
  const notConv = allNotConv.filter((r) => !excludedByUser(r));
  const rowsWritten = results.reduce((s, r) => s + (r.rows_written || 0), 0);

  const header = <>
    <h1 className="page-title">Conversão e relatório</h1>
    <p className="page-sub">Acompanhe a conversão das planilhas em tabelas Delta e confira o resultado de cada uma.</p>
  </>;

  if (!ingestionId) {
    return <div className="fade-in">{header}
      <div className="panel"><EmptyState icon="upload" title="Nenhuma conversão em andamento">
        Revise o mapeamento e inicie a conversão para ver o relatório aqui.
        <div style={{ marginTop: 12 }}><button type="button" style={btnPrimary} onClick={() => go("mapeamento")}>Voltar ao mapeamento</button></div>
      </EmptyState></div></div>;
  }

  if (fatal && !data) return <div className="fade-in">{header}
    <ErrorBox message={`Não foi possível obter o andamento da conversão. ${fatal}`} onRetry={gone ? undefined : retry} />
    <div style={{ marginTop: 12, display: "flex", gap: 8 }}>
      <button type="button" style={btnPrimary} onClick={() => go("mapeamento")}>Voltar ao mapeamento</button>
      <button type="button" style={btnPrimary} onClick={() => reset()}>Novo upload</button>
    </div></div>;
  if (!data) return <div className="fade-in">{header}<div className="panel">
    <Loading text="Carregando a conversão…" />
    {failures > 0 && <div style={{ padding: "0 14px 14px" }}><Callout kind="warning">Falha temporária ao consultar o servidor. Tentando novamente… ({failures}/{MAX_FAILURES})</Callout></div>}
  </div></div>;

  const running = data.state === "running" && !gone;
  const failed = data.state === "failed";
  const done = data.state === "done";
  const tgt = data.target ?? target;
  const md = data.mode ?? mode;

  return <div className="fade-in" style={{ display: "grid", gap: 12 }}>
    <div>{header}</div>

    {fatal && (gone ? <ErrorBox message={fatal} /> : <ErrorBox message={`Perdemos a conexão com o servidor: ${fatal} A conversão pode continuar em segundo plano.`} onRetry={retry} />)}
    {!fatal && failures > 0 && <Callout kind="warning">Falha temporária ao atualizar o andamento. Tentando novamente… ({failures}/{MAX_FAILURES})</Callout>}

    {failed && <Callout kind="error" title="A conversão falhou">
      A ingestão inteira falhou e nem todas as tabelas foram criadas.{results.length ? " Veja abaixo o que foi processado antes da falha." : " Nenhum resultado foi registrado."}
    </Callout>}

    {notConv.length > 0 && !running && <Callout kind="error" title={`${notConv.length} ${notConv.length === 1 ? "item não foi convertido" : "itens não foram convertidos"}`}>
      <ul style={{ margin: "4px 0 0", paddingLeft: 18 }}>
        {notConv.map((r, i) => <li key={i}><strong>{r.file_name}{r.sheet ? ` / ${r.sheet}` : ""}</strong>{r.table && <> (<span className="mono">{r.table}</span>)</>}: {r.error ?? r.issues.find((x) => x.severity === "error")?.message ?? "motivo não informado."}</li>)}
      </ul>
    </Callout>}

    {userExcluded.length > 0 && !running && <Callout kind="info" title={`${userExcluded.length} ${userExcluded.length === 1 ? "bloco foi excluído por você" : "blocos foram excluídos por você"}`}>
      Eles não foram convertidos porque você os desmarcou no mapeamento. Volte ao mapeamento se quiser incluí-los.
    </Callout>}

    {done && notConv.length === 0 && count("converted_with_warnings") === 0 && total > 0 &&
      <Callout kind="ok" title="Conversão concluída">Todas as tabelas foram convertidas com sucesso.</Callout>}

    {running && <div className="panel"><div className="panel-b" style={{ display: "grid", gap: 6 }} role="status" aria-live="polite">
      <div style={{ display: "flex", justifyContent: "space-between", fontWeight: 600 }}>
        <span style={{ display: "inline-flex", alignItems: "center", gap: 8 }}><Spinner size={14} />Convertendo tabelas…</span>
        <span style={{ fontVariantNumeric: "tabular-nums" }}>{finished} de {total} ({pct}%)</span>
      </div>
      <div role="progressbar" aria-valuemin={0} aria-valuemax={100} aria-valuenow={pct} aria-label="Progresso geral da conversão"
        style={{ height: 8, borderRadius: 999, background: "var(--oat-dark)", overflow: "hidden" }}>
        <div style={{ width: `${pct}%`, height: "100%", background: "var(--primary)", transition: "width .3s" }} />
      </div>
    </div></div>}

    {!running && total > 0 && <div style={{ display: "flex", flexWrap: "wrap", gap: 10 }}>
      <Stat kind="ok" label="Convertidas" value={fmtInt(count("converted"))} />
      <Stat kind="warning" label="Convertidas com ressalvas" value={fmtInt(count("converted_with_warnings"))} />
      <Stat kind="error" label="Não convertidas" value={fmtInt(allNotConv.length)} note={userExcluded.length ? `${fmtInt(userExcluded.length)} excluída(s) por você` : undefined} />
      <Stat kind="neutral" label="Linhas gravadas" value={fmtInt(rowsWritten)} />
    </div>}

    <div className="panel"><div className="panel-b" style={{ display: "flex", flexWrap: "wrap", gap: "4px 24px", fontSize: 13 }}>
      <span><span style={{ color: "var(--gray-text)" }}>Destino: </span><span className="mono">{tgt.catalog}.{tgt.schema}</span></span>
      <span><span style={{ color: "var(--gray-text)" }}>Modo: </span>{modeLabel[md] ?? md}</span>
    </div></div>

    <div className="panel">
      <div className="panel-h">Resultado por tabela {total > 0 && <span style={{ color: "var(--gray-text)", fontWeight: 400 }}>({total})</span>}</div>
      {total === 0
        ? (running ? <Loading text="Aguardando o início da conversão…" /> : <EmptyState icon="table" title="Nenhum resultado disponível" />)
        : <div style={{ overflowX: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
            <thead><tr style={{ background: "var(--oat-dark)", textAlign: "left" }}>
              {["", "Arquivo", "Aba", "Tabela", "Status", "Linhas gravadas"].map((h, i) =>
                <th key={i} scope="col" style={{ padding: "6px 10px", fontWeight: 600, borderBottom: "1px solid var(--gray-line)", textAlign: i === 5 ? "right" : "left" }}>{h}</th>)}
            </tr></thead>
            <tbody>
              {sorted.map((r) => {
                const key = `${r.file_id}:${r.block_id ?? "file"}:${r.table ?? ""}`;
                const def = r.status === "not_converted" && !excludedByUser(r);
                const open = userToggled[key] ? !!expanded[key] : def;
                return <ResultRow key={key} r={r} open={open} onToggle={() => toggle(key, def)} />;
              })}
            </tbody>
          </table>
        </div>}
    </div>

    <div style={{ display: "flex", flexWrap: "wrap", gap: 8 }}>
      <a href={api.reportUrl(ingestionId)} download style={btnPrimary}><Icon name="download" size={14} />Baixar relatório (CSV)</a>
      <button type="button" style={btn} onClick={() => go("mapeamento")}>Voltar ao mapeamento</button>
      <button type="button" style={btn} onClick={reset}><Icon name="plus" size={14} />Novo upload</button>
    </div>
  </div>;
}
