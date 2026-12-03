import { useMemo, useState } from "react";
import { Button } from "@databricks/appkit-ui/react";
import { useApp, effectiveBlock } from "../state";
import type { Block, FileAnalysis, Issue, SheetInfo, Status } from "../api/types";
import { Callout, EmptyState, IssueList, PreviewGrid, StatusChip } from "../components/common";
import { Icon } from "../components/Icon";
import { fmtBytes, fmtInt } from "../lib/format";

const sourceLabel: Record<Block["source"], string> = {
  excel_table: "Tabela do Excel", detected_island: "Ilha detectada", whole_sheet: "Aba inteira",
};
const plural = (n: number, s: string, p: string) => `${fmtInt(n)} ${n === 1 ? s : p}`;

type Sel = { kind: "file"; f: string } | { kind: "sheet"; f: string; s: number } | { kind: "block"; f: string; b: string };
const selKey = (s: Sel | null) => (s ? (s.kind === "file" ? `f:${s.f}` : s.kind === "sheet" ? `s:${s.f}:${s.s}` : `b:${s.f}:${s.b}`) : "");

const issueCounts = (issues: Issue[]) => ({
  error: issues.filter((i) => i.severity === "error").length,
  warning: issues.filter((i) => i.severity === "warning").length,
});

export default function AnalysisPage() {
  const { files, go, blockOverrides } = useApp();
  const [sel, setSel] = useState<Sel | null>(null);
  const [open, setOpen] = useState<Record<string, boolean>>({});

  // Files with block overrides applied.
  const view = useMemo(() => files.map((f) => ({
    ...f,
    sheets: f.sheets.map((s) => ({ ...s, blocks: s.blocks.map((b) => effectiveBlock(blockOverrides, f.file_id, b)) })),
  })), [files, blockOverrides]);

  const stats = useMemo(() => {
    let sheets = 0, blocks = 0, convertible = 0; const all: Issue[] = [];
    view.forEach((f) => {
      all.push(...f.issues);
      f.sheets.forEach((s) => {
        sheets++; all.push(...s.issues);
        s.blocks.forEach((b) => { blocks++; if (b.status !== "error") convertible++; all.push(...b.issues); });
      });
    });
    return { sheets, blocks, convertible, ...issueCounts(all) };
  }, [view]);

  if (!view.length) {
    return <div>
      <h1 className="page-title">Análise</h1>
      <p className="page-sub">Revise o que foi detectado em cada arquivo antes de mapear as colunas.</p>
      <div className="panel"><div className="panel-b">
        <EmptyState icon="upload" title="Nenhum arquivo para analisar">Envie ao menos um arquivo na etapa anterior.</EmptyState>
        <div style={{ textAlign: "center" }}><Button onClick={() => go("upload")}>Ir para o upload</Button></div>
      </div></div></div>;
  }

  const toggle = (k: string) => setOpen((o) => ({ ...o, [k]: !(o[k] ?? true) }));
  const isOpen = (k: string) => open[k] ?? true;
  const current: Sel = sel ?? { kind: "file", f: view[0].file_id };
  const file = view.find((f) => f.file_id === current.f) ?? view[0];

  return <div>
    <h1 className="page-title">Análise</h1>
    <p className="page-sub">Veja os arquivos, abas e blocos de dados detectados, além dos problemas encontrados. Blocos com erro não podem ser convertidos.</p>

    <div className="panel" style={{ marginBottom: 12 }}>
      <div className="panel-b" role="status" aria-label="Resumo da análise" style={{ display: "flex", flexWrap: "wrap", gap: "6px 20px", alignItems: "center", padding: "10px 14px" }}>
        <span><strong>{plural(view.length, "arquivo", "arquivos")}</strong></span>
        <span><strong>{plural(stats.sheets, "aba", "abas")}</strong></span>
        <span><strong>{plural(stats.blocks, "bloco", "blocos")}</strong></span>
        <span className={`chip ${stats.error ? "chip-error" : "chip-neutral"}`}><Icon name="error" size={12} />{plural(stats.error, "erro", "erros")}</span>
        <span className={`chip ${stats.warning ? "chip-warning" : "chip-neutral"}`}><Icon name="warn" size={12} />{plural(stats.warning, "aviso", "avisos")}</span>
      </div>
    </div>

    {view.filter((f) => f.issues.some((i) => i.severity !== "info")).map((f) => {
      const hasErr = f.issues.some((i) => i.severity === "error");
      const hasWarn = f.issues.some((i) => i.severity === "warning");
      return <div key={f.file_id} style={{ marginBottom: 12 }}>
        <Callout kind={hasErr ? "error" : hasWarn ? "warning" : "info"} title={hasErr || hasWarn ? `Problemas no arquivo ${f.file_name}` : `Observações sobre o arquivo ${f.file_name}`}>
          <div style={{ marginTop: 6, color: "var(--foreground)" }}><IssueList issues={f.issues} compact /></div>
        </Callout></div>;
    })}

    <div>
      <Layout>
        <nav className="panel" aria-label="Estrutura dos arquivos">
          <div className="panel-h">Arquivos, abas e blocos</div>
          <ul role="tree" style={{ listStyle: "none", margin: 0, padding: 6 }}>
            {view.map((f) => <FileNode key={f.file_id} f={f} sel={current} setSel={setSel} isOpen={isOpen} toggle={toggle} />)}
          </ul>
        </nav>
        <section aria-live="polite" style={{ minWidth: 0 }}>
          <Detail file={file} sel={current} setSel={setSel} />
        </section>
      </Layout>
    </div>

    <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 12, marginTop: 16, flexWrap: "wrap" }}>
      <Button variant="outline" onClick={() => go("upload")}>Voltar</Button>
      <div style={{ display: "flex", alignItems: "center", gap: 12, flexWrap: "wrap" }}>
        {!stats.convertible && <span id="an-cont-help" style={{ color: "var(--err-fg)", fontSize: 13 }}>Nenhum bloco pode ser convertido. Corrija os erros e envie o arquivo novamente.</span>}
        <Button disabled={!stats.convertible} aria-describedby={!stats.convertible ? "an-cont-help" : undefined} onClick={() => go("mapeamento")}>Continuar para o mapeamento</Button>
      </div>
    </div>
  </div>;
}

/** Two-column wrapper: left ~340px, right fluid; stacks on narrow screens via container auto-fit. */
function Layout({ children }: { children: React.ReactNode }) {
  return <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(min(100%, 340px), 1fr))", gap: 12, alignItems: "start" }} className="an-two">
    <style>{`@media (min-width: 900px){.an-two{grid-template-columns:340px minmax(0,1fr)!important}}`}</style>
    {children}</div>;
}

const nodeBtn = (selected: boolean): React.CSSProperties => ({
  display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap", flex: 1, minWidth: 0, textAlign: "left", padding: "5px 6px",
  borderRadius: 6, border: "1px solid transparent", cursor: "pointer", fontSize: 13, color: "var(--navy)",
  background: selected ? "var(--oat-dark)" : "transparent", borderColor: selected ? "var(--gray-line)" : "transparent",
  boxShadow: selected ? "inset 3px 0 0 var(--lava)" : undefined,
});

function Expander({ expanded, onClick, label }: { expanded: boolean; onClick: () => void; label: string }) {
  return <button type="button" onClick={onClick} aria-expanded={expanded} aria-label={`${expanded ? "Recolher" : "Expandir"} ${label}`}
    style={{ border: 0, background: "transparent", padding: 4, cursor: "pointer", color: "var(--gray-text)", display: "inline-flex" }}>
    <Icon name={expanded ? "chevdown" : "chevron"} size={14} /></button>;
}

function FileNode({ f, sel, setSel, isOpen, toggle }: { f: FileAnalysis; sel: Sel; setSel: (s: Sel) => void; isOpen: (k: string) => boolean; toggle: (k: string) => void }) {
  const k = `f:${f.file_id}`; const exp = isOpen(k);
  const total = f.issues.length + f.sheets.reduce((n, s) => n + s.issues.length + s.blocks.reduce((m, b) => m + b.issues.length, 0), 0);
  const selected = selKey(sel) === k;
  return <li role="treeitem" aria-expanded={exp} aria-selected={selected}>
    <div style={{ display: "flex", alignItems: "center" }}>
      <Expander expanded={exp} onClick={() => toggle(k)} label={f.file_name} />
      <button type="button" style={nodeBtn(selected)} aria-current={selected ? "true" : undefined} onClick={() => setSel({ kind: "file", f: f.file_id })}>
        <Icon name="file" size={14} /><strong style={{ overflowWrap: "anywhere" }}>{f.file_name}</strong>
        <span className="chip chip-neutral">{f.format.toUpperCase()}</span>
        <span style={{ color: "var(--gray-text)", fontSize: 12 }}>{fmtBytes(f.size_bytes)}</span>
        <StatusChip status={f.status} />
        {total > 0 && <span style={{ fontSize: 12, color: "var(--gray-text)" }}>{plural(total, "problema", "problemas")}</span>}
      </button></div>
    {exp && <ul role="group" style={{ listStyle: "none", margin: 0, paddingLeft: 16 }}>
      {f.sheets.length === 0 && <li style={{ padding: "4px 8px", color: "var(--gray-text)", fontSize: 12 }}>Nenhuma aba.</li>}
      {f.sheets.map((s) => <SheetNode key={s.index} f={f} s={s} sel={sel} setSel={setSel} isOpen={isOpen} toggle={toggle} />)}
    </ul>}
  </li>;
}

function SheetNode({ f, s, sel, setSel, isOpen, toggle }: { f: FileAnalysis; s: SheetInfo; sel: Sel; setSel: (s: Sel) => void; isOpen: (k: string) => boolean; toggle: (k: string) => void }) {
  const k = `s:${f.file_id}:${s.index}`; const exp = isOpen(k); const selected = selKey(sel) === k;
  return <li role="treeitem" aria-expanded={exp} aria-selected={selected}>
    <div style={{ display: "flex", alignItems: "center" }}>
      <Expander expanded={exp} onClick={() => toggle(k)} label={`aba ${s.name}`} />
      <button type="button" style={nodeBtn(selected)} onClick={() => setSel({ kind: "sheet", f: f.file_id, s: s.index })}>
        <Icon name="sheet" size={14} /><span style={{ fontWeight: 600, overflowWrap: "anywhere" }}>{s.name}</span>
        {s.hidden && <span className="chip chip-neutral">oculta</span>}
        {s.issues.length > 0 && <span style={{ fontSize: 12, color: "var(--warn-fg)" }}>{plural(s.issues.length, "problema na aba", "problemas na aba")}</span>}
      </button></div>
    {exp && <ul role="group" style={{ listStyle: "none", margin: 0, paddingLeft: 16 }}>
      {s.blocks.length === 0 && <li style={{ padding: "4px 8px", color: "var(--gray-text)", fontSize: 12 }}>Nenhum bloco de dados.</li>}
      {s.blocks.map((b) => {
        const bs = selKey(sel) === `b:${f.file_id}:${b.block_id}`;
        return <li key={b.block_id} role="treeitem" aria-selected={bs}>
          <button type="button" style={{ ...nodeBtn(bs), width: "100%", marginLeft: 0 }} onClick={() => setSel({ kind: "block", f: f.file_id, b: b.block_id })}>
            <Icon name="table" size={14} />
            <span className="mono" style={{ fontWeight: 600 }}>{b.range}</span>
            <span className="mono" style={{ overflowWrap: "anywhere" }}>{b.suggested_table_name}</span>
            <span style={{ fontSize: 12, color: "var(--gray-text)" }}>{plural(b.row_count, "linha", "linhas")} · {sourceLabel[b.source]}</span>
            <StatusChip status={b.status} />
          </button></li>;
      })}
    </ul>}
  </li>;
}

function Detail({ file, sel, setSel }: { file: FileAnalysis; sel: Sel; setSel: (s: Sel) => void }) {
  if (sel.kind === "file") return <FileDetail file={file} setSel={setSel} />;
  if (sel.kind === "sheet") {
    const s = file.sheets.find((x) => x.index === sel.s);
    return s ? <SheetDetail file={file} sheet={s} setSel={setSel} /> : <FileDetail file={file} setSel={setSel} />;
  }
  const b = file.sheets.flatMap((s) => s.blocks).find((x) => x.block_id === sel.b);
  return b ? <BlockDetail block={b} /> : <FileDetail file={file} setSel={setSel} />;
}

function PanelHead({ icon, title, status, sub }: { icon: string; title: string; status?: Status; sub?: React.ReactNode }) {
  return <div className="panel-h" style={{ flexWrap: "wrap" }}><Icon name={icon} size={16} /><span style={{ overflowWrap: "anywhere" }}>{title}</span>
    {status && <StatusChip status={status} />}{sub && <span style={{ fontWeight: 400, color: "var(--gray-text)", fontSize: 12 }}>{sub}</span>}</div>;
}

function BlockList({ file, blocks, setSel }: { file: FileAnalysis; blocks: Block[]; setSel: (s: Sel) => void }) {
  return <ul style={{ listStyle: "none", margin: 0, padding: 0, display: "grid", gap: 6 }}>
    {blocks.map((b) => <li key={b.block_id}>
      <button type="button" onClick={() => setSel({ kind: "block", f: file.file_id, b: b.block_id })}
        style={{ ...nodeBtn(false), width: "100%", border: "1px solid var(--gray-line)", padding: "8px 10px" }}>
        <span className="mono" style={{ fontWeight: 600 }}>{b.range}</span><span className="mono">{b.suggested_table_name}</span>
        <span style={{ fontSize: 12, color: "var(--gray-text)" }}>{plural(b.row_count, "linha", "linhas")} · {sourceLabel[b.source]}</span>
        <StatusChip status={b.status} />
      </button></li>)}
  </ul>;
}

function FileDetail({ file, setSel }: { file: FileAnalysis; setSel: (s: Sel) => void }) {
  const blocks = file.sheets.flatMap((s) => s.blocks);
  const sheetIssues = file.sheets.flatMap((s) => s.issues);
  return <div className="panel">
    <PanelHead icon="file" title={file.file_name} status={file.status} sub={`${file.format.toUpperCase()} · ${fmtBytes(file.size_bytes)}`} />
    <div className="panel-b" style={{ display: "grid", gap: 14 }}>
      {file.issues.length > 0 && <div>
        <h2 style={{ fontSize: 14, margin: "0 0 6px" }}>Problemas do arquivo</h2><IssueList issues={file.issues} /></div>}
      {sheetIssues.length > 0 && <div>
        <h2 style={{ fontSize: 14, margin: "0 0 6px" }}>Problemas nas abas</h2><IssueList issues={sheetIssues} compact /></div>}
      <div>
        <h2 style={{ fontSize: 14, margin: "0 0 6px" }}>Blocos de dados ({blocks.length})</h2>
        {blocks.length === 0
          ? <EmptyState icon="table" title="Nenhum bloco de dados detectado">
            Não encontramos dados tabulares neste arquivo. Verifique se as abas não estão vazias, se contêm apenas imagens/gráficos ou se há cabeçalhos reconhecíveis.</EmptyState>
          : <BlockList file={file} blocks={blocks} setSel={setSel} />}
      </div>
    </div></div>;
}

function SheetDetail({ file, sheet, setSel }: { file: FileAnalysis; sheet: SheetInfo; setSel: (s: Sel) => void }) {
  return <div className="panel">
    <PanelHead icon="sheet" title={`Aba ${sheet.name}`} sub={<>{sheet.hidden && <span className="chip chip-neutral" style={{ marginRight: 6 }}>oculta</span>}{file.file_name}</>} />
    <div className="panel-b" style={{ display: "grid", gap: 14 }}>
      {sheet.hidden && <Callout kind="info">Esta aba está oculta no Excel. Confirme se os dados devem mesmo ser convertidos.</Callout>}
      <div><h2 style={{ fontSize: 14, margin: "0 0 6px" }}>Problemas da aba</h2><IssueList issues={sheet.issues} compact /></div>
      <div>
        <h2 style={{ fontSize: 14, margin: "0 0 6px" }}>Blocos de dados ({sheet.blocks.length})</h2>
        {sheet.blocks.length === 0
          ? <EmptyState icon="table" title="Nenhum bloco de dados detectado">Esta aba não tem dados tabulares reconhecíveis (está vazia ou contém apenas objetos como imagens e gráficos).</EmptyState>
          : <BlockList file={file} blocks={sheet.blocks} setSel={setSel} />}
      </div>
    </div></div>;
}

function Meta({ label, children }: { label: string; children: React.ReactNode }) {
  return <div><dt style={{ fontSize: 11, textTransform: "uppercase", letterSpacing: ".04em", color: "var(--gray-text)" }}>{label}</dt>
    <dd style={{ margin: 0, fontWeight: 600 }}>{children}</dd></div>;
}

function BlockDetail({ block: b }: { block: Block }) {
  const headers = b.columns.map((c) => c.source_name || c.name);
  const hasErr = b.status === "error";
  const errIssues = b.issues.filter((i) => i.severity === "error");
  return <div className="panel">
    <PanelHead icon="table" title={`${b.sheet} · ${b.range}`} status={b.status} sub={<span className="mono">{b.suggested_table_name}</span>} />
    <div className="panel-b" style={{ display: "grid", gap: 14 }}>
      {hasErr && <Callout kind="error" title="Este bloco não pode ser convertido">
        {errIssues.length
          ? <ul style={{ margin: "4px 0 0", paddingLeft: 18 }}>{errIssues.map((i, k) => <li key={k}>{i.message}</li>)}</ul>
          : "Foram encontrados erros na análise. Veja os detalhes abaixo."}
        <div style={{ marginTop: 4 }}>Ele será ignorado nas próximas etapas.</div>
      </Callout>}

      <dl style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(130px, 1fr))", gap: 10, margin: 0 }}>
        <Meta label="Linha de cabeçalho">{b.header_row}</Meta>
        <Meta label="Linhas de cabeçalho">{b.header_rows}</Meta>
        <Meta label="Nº de linhas">{fmtInt(b.row_count)}</Meta>
        <Meta label="Origem">{sourceLabel[b.source]}</Meta>
      </dl>

      <div>
        <h2 style={{ fontSize: 14, margin: "0 0 6px" }}>Colunas ({b.columns.length})</h2>
        {b.columns.length === 0 ? <div style={{ color: "var(--gray-text)" }}>Nenhuma coluna detectada.</div> :
          <div className="grid-wrap" tabIndex={0} role="region" aria-label="Colunas detectadas">
            <table className="dgrid">
              <thead><tr><th>Origem</th><th>Coluna</th><th>Tipo</th><th style={{ textAlign: "right" }}>% nulos</th><th style={{ textAlign: "right" }}>Conformidade</th></tr></thead>
              <tbody>{b.columns.map((c, i) => {
                const low = c.conformity_pct < 95;
                return <tr key={i} style={c.include ? undefined : { opacity: .6 }}>
                  <td>{c.source_name || <em>(sem nome)</em>}</td>
                  <td className="mono">{c.name}</td>
                  <td className="mono">{c.type}</td>
                  <td className="num">{c.nullable_pct.toLocaleString("pt-BR", { maximumFractionDigits: 1 })}%</td>
                  <td className="num" style={low ? { background: "var(--warn-bg)", color: "var(--warn-fg)", fontWeight: 700 } : undefined}>
                    {low && <span style={{ marginRight: 4, verticalAlign: "middle", display: "inline-flex" }}><Icon name="warn" size={12} /></span>}
                    {c.conformity_pct.toLocaleString("pt-BR", { maximumFractionDigits: 1 })}%
                    {low && <span style={{ position: "absolute", width: 1, height: 1, overflow: "hidden", clip: "rect(0 0 0 0)" }}> (abaixo de 95%)</span>}
                  </td>
                </tr>;
              })}</tbody></table></div>}
      </div>

      <div>
        <h2 style={{ fontSize: 14, margin: "0 0 6px" }}>Pré-visualização</h2>
        <PreviewGrid headers={headers} rows={b.preview} firstRow={b.header_row + b.header_rows} excluded={b.excluded_rows} maxHeight={320} />
        {!!b.excluded_rows?.length && <div style={{ fontSize: 12, color: "var(--gray-text)", marginTop: 4 }}>
          Linhas sugeridas para exclusão (Excel): {b.excluded_rows.join(", ")}.</div>}
      </div>

      <div>
        <h2 style={{ fontSize: 14, margin: "0 0 6px" }}>Problemas do bloco</h2>
        <IssueList issues={b.issues} />
      </div>
    </div></div>;
}
