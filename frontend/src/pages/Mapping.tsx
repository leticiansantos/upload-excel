import { useEffect, useMemo, useRef, useState } from "react";
import { Button, Checkbox, Input, Label, RadioGroup, RadioGroupItem, Select, SelectContent, SelectItem, SelectTrigger, SelectValue, Switch } from "@databricks/appkit-ui/react";
import { useApp } from "../state";
import { api, ApiError } from "../api/client";
import { COL_TYPES, type Block, type BlockMapping, type ColType, type FileAnalysis, type TargetCheck, type WriteMode } from "../api/types";
import { Callout, IssueList, Loading, PreviewGrid, StatusChip, EmptyState } from "../components/common";
import { Icon } from "../components/Icon";
import { validateTableName } from "../lib/format";

const MODES: { id: WriteMode; label: string; help: string }[] = [
  { id: "overwrite", label: "Sobrescrever", help: "Substitui todo o conteúdo da tabela de destino." },
  { id: "append", label: "Acrescentar", help: "Adiciona as linhas ao final da tabela existente." },
  { id: "fail_if_exists", label: "Falhar se existir", help: "Cancela a conversão se a tabela já existir." },
];
const COL_NAME_RE = /^[a-z_][a-z0-9_]*$/;
const LOW_CONFORMITY = 95;
const pct = (n: number) => `${n.toLocaleString("pt-BR", { maximumFractionDigits: 1 })}%`;

interface Validation { table: string | null; cols: Record<number, string>; noCols: boolean; ok: boolean }
function validate(m: BlockMapping): Validation {
  const table = validateTableName(m.table_name);
  const cols: Record<number, string> = {};
  const seen = new Map<string, number>();
  m.columns.forEach((c, i) => {
    if (!c.include) return;
    if (!COL_NAME_RE.test(c.name)) cols[i] = "Use snake_case ASCII: letras minúsculas, números e _, sem começar por número.";
    else if (seen.has(c.name)) cols[i] = "Nome de coluna duplicado.";
    seen.set(c.name, i);
  });
  const noCols = !m.columns.some((c) => c.include);
  return { table, cols, noCols, ok: !table && !noCols && Object.keys(cols).length === 0 };
}

const errText: React.CSSProperties = { color: "var(--err-fg)", fontSize: 12, marginTop: 2 };
const muted: React.CSSProperties = { color: "var(--gray-text)", fontSize: 12 };

function BlockCard({ file, block, defaultOpen, duplicate, onPreviewBusy }: {
  file: FileAnalysis; block: Block; defaultOpen: boolean; duplicate: boolean; onPreviewBusy: (id: string, busy: boolean) => void;
}) {
  const { getMapping, setMapping, setBlockOverride, blockOverrides } = useApp();
  const fid = file.file_id;
  const eff = blockOverrides[fid]?.[block.block_id] ?? block;
  const m = getMapping(fid, block);
  const v = validate(m);
  const [open, setOpen] = useState(defaultOpen);
  const [showPreview, setShowPreview] = useState(false);
  const [showIssues, setShowIssues] = useState(false);
  const [loading, setLoading] = useState(false);
  const [previewErr, setPreviewErr] = useState<string | null>(null);
  const [rowInput, setRowInput] = useState("");
  const timer = useRef<ReturnType<typeof setTimeout> | undefined>(undefined);
  const reqId = useRef(0);
  const latest = useRef(m); latest.current = m;
  const busyKey = `${fid}/${block.block_id}`;

  useEffect(() => () => { clearTimeout(timer.current); reqId.current++; }, []);

  const update = (patch: Partial<BlockMapping>) => setMapping(fid, { ...latest.current, ...patch });
  const updateCol = (i: number, patch: Partial<BlockMapping["columns"][number]>) =>
    update({ columns: m.columns.map((c, k) => (k === i ? { ...c, ...patch } : c)) });

  const runPreview = async () => {
    const id = ++reqId.current;
    const sent = latest.current;
    setLoading(true); setPreviewErr(null); onPreviewBusy(busyKey, true);
    try {
      const nb = await api.previewBlock(fid, block.block_id, sent);
      if (id !== reqId.current) return;
      setBlockOverride(fid, nb);
      const cur = latest.current;
      const old = new Map(cur.columns.map((c) => [c.source_name, c]));
      setMapping(fid, {
        ...cur, header_row: nb.header_row, header_rows: nb.header_rows,
        columns: nb.columns.map((c) => {
          const o = old.get(c.source_name);
          return { source_name: c.source_name, name: o ? o.name : c.name, type: c.type, include: o ? o.include : c.include };
        }),
      });
    } catch (e) {
      if (id !== reqId.current) return;
      setPreviewErr(e instanceof ApiError ? e.message : "Não foi possível atualizar a pré-visualização.");
    } finally {
      if (id === reqId.current) { setLoading(false); onPreviewBusy(busyKey, false); }
    }
  };
  const onHeader = (key: "header_row" | "header_rows", raw: string) => {
    const n = Math.max(1, Math.floor(Number(raw)) || 1);
    update({ [key]: n });
    clearTimeout(timer.current);
    timer.current = setTimeout(runPreview, 500);
  };

  const addRow = () => {
    const n = Math.floor(Number(rowInput));
    if (!n || n < 1) return;
    if (!m.excluded_rows.includes(n)) update({ excluded_rows: [...m.excluded_rows, n].sort((a, b) => a - b) });
    setRowInput("");
  };

  const errIssues = eff.issues.filter((i) => i.severity === "error");
  const incl = m.columns.filter((c) => c.include).length;
  const firstRow = m.header_row + m.header_rows;
  const headers = eff.columns.map((c) => c.source_name);
  const tableErr = v.table ?? (duplicate && m.include ? "Outro bloco selecionado usa o mesmo nome de tabela." : null);
  const idp = `${fid}-${block.block_id}`;

  return (
    <section className="panel fade-in" aria-label={`${file.file_name}, ${eff.sheet}, ${eff.range}`} style={{ opacity: m.include ? 1 : 0.85 }}>
      <div className="panel-h" style={{ gap: 10, flexWrap: "wrap" }}>
        <button type="button" onClick={() => setOpen((o) => !o)} aria-expanded={open} aria-controls={`b-${idp}`}
          style={{ display: "flex", alignItems: "center", gap: 8, background: "none", border: 0, padding: 0, cursor: "pointer", color: "inherit", font: "inherit", textAlign: "left", flex: 1, minWidth: 0 }}>
          <span style={{ display: "inline-flex", transform: open ? "rotate(90deg)" : "none", transition: "transform .15s" }}><Icon name="chevron" size={14} /></span>
          <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
            {file.file_name} <span style={{ color: "var(--gray-text)" }}>›</span> {eff.sheet} <span style={{ color: "var(--gray-text)" }}>›</span> <span className="mono">{eff.range}</span>
          </span>
        </button>
        <StatusChip status={eff.status} />
        <span style={{ display: "inline-flex", alignItems: "center", gap: 6 }}>
          <Switch id={`inc-${idp}`} checked={m.include} onCheckedChange={(c) => update({ include: c })} aria-label={`Incluir bloco ${eff.range} da aba ${eff.sheet}`} />
          <Label htmlFor={`inc-${idp}`} style={{ fontSize: 12 }}>{m.include ? "Incluído" : "Excluído"}</Label>
        </span>
      </div>

      {open && (
        <div id={`b-${idp}`} className="panel-b" style={{ display: "grid", gap: 14, position: "relative" }}>
          {eff.status === "error" && (
            <Callout kind="error" title="Este bloco não pode ser convertido como está">
              {errIssues.length ? errIssues.map((i, k) => <div key={k}>{i.message}</div>) : "Foram encontrados erros na análise."}
              {" "}Ele foi excluído por padrão; você pode incluí-lo manualmente.
            </Callout>
          )}

          <div style={{ display: "flex", flexWrap: "wrap", gap: 14, alignItems: "flex-start" }}>
            <div style={{ flex: "1 1 260px", minWidth: 220 }}>
              <Label htmlFor={`tn-${idp}`}>Nome da tabela</Label>
              <Input id={`tn-${idp}`} value={m.table_name} className="mono" aria-invalid={!!tableErr} aria-describedby={tableErr ? `tn-err-${idp}` : undefined}
                onChange={(e) => update({ table_name: e.target.value })} />
              {tableErr && <div id={`tn-err-${idp}`} role="alert" style={errText}>{tableErr}</div>}
            </div>
            <div style={{ width: 130 }}>
              <Label htmlFor={`hr-${idp}`}>Linha do cabeçalho</Label>
              <Input id={`hr-${idp}`} type="number" min={1} value={m.header_row} onChange={(e) => onHeader("header_row", e.target.value)} />
            </div>
            <div style={{ width: 130 }}>
              <Label htmlFor={`hn-${idp}`}>Linhas de cabeçalho</Label>
              <Input id={`hn-${idp}`} type="number" min={1} value={m.header_rows} onChange={(e) => onHeader("header_rows", e.target.value)} />
            </div>
            <div style={{ ...muted, alignSelf: "flex-end", paddingBottom: 8 }}>{eff.row_count.toLocaleString("pt-BR")} linhas · {incl} de {m.columns.length} colunas</div>
          </div>

          {previewErr && <Callout kind="error">{previewErr} <Button type="button" size="sm" variant="outline" onClick={runPreview}>Tentar novamente</Button></Callout>}

          <div>
            <div style={{ fontWeight: 600, marginBottom: 4 }}>Colunas</div>
            {v.noCols && <div role="alert" style={errText}>Selecione ao menos uma coluna.</div>}
            <div className="grid-wrap" role="region" aria-label="Mapeamento de colunas" tabIndex={0} style={{ maxHeight: 320 }}>
              <table className="dgrid" style={{ width: "100%" }}>
                <thead><tr><th style={{ width: 40 }}>Incluir</th><th>Origem</th><th>Nome no destino</th><th>Tipo</th><th>Conformidade</th><th>Nulos</th></tr></thead>
                <tbody>
                  {m.columns.map((c, i) => {
                    const spec = eff.columns.find((s) => s.source_name === c.source_name);
                    const low = spec ? spec.conformity_pct < LOW_CONFORMITY : false;
                    return (
                      <tr key={i} style={{ opacity: c.include ? 1 : 0.55 }}>
                        <td><Checkbox checked={c.include} onCheckedChange={(x) => updateCol(i, { include: x === true })} aria-label={`Incluir coluna ${c.source_name || i + 1}`} /></td>
                        <td title={c.source_name}>{c.source_name || <em>(sem nome)</em>}</td>
                        <td style={{ minWidth: 180 }}>
                          <Input value={c.name} className="mono h-7" aria-label={`Nome da coluna ${c.source_name || i + 1}`} aria-invalid={!!v.cols[i]} disabled={!c.include}
                            onChange={(e) => updateCol(i, { name: e.target.value })} />
                          {v.cols[i] && <div role="alert" style={{ ...errText, whiteSpace: "normal" }}>{v.cols[i]}</div>}
                        </td>
                        <td>
                          <Select value={c.type} onValueChange={(t) => updateCol(i, { type: t as ColType })} disabled={!c.include}>
                            <SelectTrigger className="h-7" style={{ minWidth: 160 }} aria-label={`Tipo da coluna ${c.source_name || i + 1}`}><SelectValue /></SelectTrigger>
                            <SelectContent>{COL_TYPES.map((t) => <SelectItem key={t} value={t}>{t}</SelectItem>)}</SelectContent>
                          </Select>
                        </td>
                        <td>{spec ? <span className={low ? "chip chip-warning" : undefined} title={low ? "Parte dos valores não se encaixa neste tipo." : undefined}>
                          {low && <Icon name="warn" size={12} />}{pct(spec.conformity_pct)}</span> : "—"}</td>
                        <td style={{ color: "var(--gray-text)" }}>{spec ? pct(spec.nullable_pct) : "—"}</td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>

          <div>
            <div style={{ fontWeight: 600, marginBottom: 4 }}>Linhas excluídas</div>
            {(block.excluded_rows?.length ?? 0) > 0 && <div style={{ ...muted, marginBottom: 4 }}>Linhas sugeridas como total/subtotal ({block.excluded_rows!.join(", ")}).</div>}
            <div style={{ display: "flex", flexWrap: "wrap", gap: 6, alignItems: "center" }}>
              {m.excluded_rows.length === 0 && <span style={muted}>Nenhuma linha excluída.</span>}
              {m.excluded_rows.map((r) => (
                <span key={r} className="chip chip-neutral">
                  Linha {r}
                  <button type="button" aria-label={`Remover exclusão da linha ${r}`} onClick={() => update({ excluded_rows: m.excluded_rows.filter((x) => x !== r) })}
                    style={{ background: "none", border: 0, padding: 0, cursor: "pointer", color: "inherit", display: "inline-flex" }}><Icon name="x" size={12} /></button>
                </span>
              ))}
              <Input type="number" min={1} value={rowInput} placeholder="Nº da linha no Excel" aria-label="Número da linha do Excel a excluir" className="h-7"
                style={{ width: 170 }} onChange={(e) => setRowInput(e.target.value)} onKeyDown={(e) => { if (e.key === "Enter") { e.preventDefault(); addRow(); } }} />
              <Button type="button" size="sm" variant="outline" onClick={addRow} disabled={!rowInput}><Icon name="plus" size={12} />Adicionar</Button>
            </div>
          </div>

          <div>
            <button type="button" onClick={() => setShowPreview((s) => !s)} aria-expanded={showPreview} style={{ background: "none", border: 0, padding: 0, cursor: "pointer", font: "inherit", fontWeight: 600, display: "inline-flex", gap: 6, alignItems: "center" }}>
              <Icon name={showPreview ? "chevdown" : "chevron"} size={14} />Pré-visualização dos dados
            </button>
            {showPreview && <div style={{ marginTop: 6 }}><PreviewGrid headers={headers} rows={eff.preview} firstRow={firstRow} excluded={m.excluded_rows} maxHeight={260} /></div>}
          </div>

          <div>
            <button type="button" onClick={() => setShowIssues((s) => !s)} aria-expanded={showIssues} style={{ background: "none", border: 0, padding: 0, cursor: "pointer", font: "inherit", fontWeight: 600, display: "inline-flex", gap: 6, alignItems: "center" }}>
              <Icon name={showIssues ? "chevdown" : "chevron"} size={14} />Problemas do bloco ({eff.issues.length})
            </button>
            {showIssues && <div style={{ marginTop: 6 }}><IssueList issues={eff.issues} compact /></div>}
          </div>

          {loading && (
            <div style={{ position: "absolute", inset: 0, background: "rgba(249,247,244,.7)", display: "flex", alignItems: "center", justifyContent: "center", borderRadius: 8 }}>
              <Loading text="Atualizando pré-visualização…" />
            </div>
          )}
        </div>
      )}
    </section>
  );
}

export default function MappingPage() {
  const { files, getMapping, target, mode, setMode, setIngestionId, go } = useApp();
  const [busy, setBusy] = useState<Set<string>>(new Set());
  const [working, setWorking] = useState(false);
  const [failChecks, setFailChecks] = useState<TargetCheck[] | null>(null);
  const [submitErr, setSubmitErr] = useState<string | null>(null);

  const onPreviewBusy = (id: string, b: boolean) => setBusy((s) => { const n = new Set(s); if (b) n.add(id); else n.delete(id); return n; });

  const rows = useMemo(() => files.flatMap((f) => f.sheets.flatMap((s) => s.blocks.map((b) => {
    return { file: f, block: b, m: getMapping(f.file_id, b) };
  }))), [files, getMapping]);

  const included = rows.filter((r) => r.m.include);
  const nameCount = new Map<string, number>();
  included.forEach((r) => nameCount.set(r.m.table_name, (nameCount.get(r.m.table_name) ?? 0) + 1));
  const dup = (name: string) => (nameCount.get(name) ?? 0) > 1;
  const hasDup = [...nameCount.values()].some((n) => n > 1);
  const hasInvalid = included.some((r) => !validate(r.m).ok);
  const fileCount = new Set(included.map((r) => r.file.file_id)).size;
  const blocked = included.length === 0 || hasDup || hasInvalid || busy.size > 0;

  const convert = async () => {
    setWorking(true); setFailChecks(null); setSubmitErr(null);
    try {
      const check = await api.checkTarget(target, included.map((r) => ({ name: r.m.table_name, mode })));
      if (!check.ok) { setFailChecks(check.checks.filter((c) => !c.ok)); return; }
      // Completeness rule: send EVERY uploaded file and EVERY block (include=false too), so the report lists what was not converted.
      const payload = files.map((f) => ({
        file_id: f.file_id, blocks: rows.filter((r) => r.file.file_id === f.file_id).map((r) => r.m),
      }));
      const { ingestion_id } = await api.startIngestion({ target, mode, files: payload });
      setIngestionId(ingestion_id); go("relatorio");
    } catch (e) {
      if (e instanceof ApiError && e.status === 403 && e.code === "PERMISSION_DENIED") {
        const checks = (e.details?.checks as TargetCheck[] | undefined)?.filter((c) => !c.ok);
        if (checks?.length) setFailChecks(checks);
        setSubmitErr(e.message);
      } else setSubmitErr(e instanceof ApiError ? e.message : "Não foi possível iniciar a conversão.");
    } finally { setWorking(false); }
  };

  return (
    <div style={{ display: "grid", gap: 14 }}>
      <div>
        <h1 className="page-title">Mapeamento</h1>
        <p className="page-sub" style={{ marginBottom: 0 }}>Defina como cada bloco será gravado como tabela Delta.</p>
      </div>

      <div className="panel"><div className="panel-b" style={{ display: "grid", gap: 10 }}>
        <div style={{ display: "flex", flexWrap: "wrap", gap: 8, alignItems: "center" }}>
          <Icon name="db" size={16} /><span style={{ fontWeight: 600 }}>Destino:</span>
          <span className="mono">{target.catalog}.{target.schema}</span>
        </div>
        <fieldset style={{ border: 0, padding: 0, margin: 0 }}>
          <legend style={{ fontWeight: 600, marginBottom: 6 }}>Modo de gravação</legend>
          <RadioGroup value={mode} onValueChange={(v) => setMode(v as WriteMode)} aria-label="Modo de gravação"
            style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(220px, 1fr))", gap: 8 }}>
            {MODES.map((o) => (
              <Label key={o.id} htmlFor={`mode-${o.id}`} style={{ display: "flex", gap: 8, alignItems: "flex-start", padding: "8px 10px", cursor: "pointer",
                border: `1px solid ${mode === o.id ? "var(--navy)" : "var(--gray-line)"}`, borderRadius: 6, background: mode === o.id ? "var(--oat)" : "#fff" }}>
                <RadioGroupItem id={`mode-${o.id}`} value={o.id} style={{ marginTop: 2 }} />
                <span><span style={{ fontWeight: 600, display: "block" }}>{o.label}</span><span style={{ ...muted, fontWeight: 400 }}>{o.help}</span></span>
              </Label>
            ))}
          </RadioGroup>
        </fieldset>
      </div></div>

      <div role="status" aria-live="polite" style={{ display: "flex", gap: 8, alignItems: "center", fontWeight: 600 }}>
        <span className="chip chip-neutral">{included.length} {included.length === 1 ? "bloco selecionado" : "blocos selecionados"} / {fileCount} {fileCount === 1 ? "arquivo" : "arquivos"}</span>
        {hasDup && <span className="chip chip-error"><Icon name="error" size={12} />Nomes de tabela duplicados</span>}
      </div>

      {rows.length === 0 && <div className="panel"><EmptyState icon="table" title="Nenhum bloco para mapear">Volte e envie ao menos um arquivo.</EmptyState></div>}
      {(() => {
        let first = true;
        return files.flatMap((f) => f.sheets.flatMap((s) => s.blocks.map((b) => {
          const open = first; first = false;
          return <BlockCard key={`${f.file_id}/${b.block_id}`} file={f} block={b} defaultOpen={open}
            duplicate={dup(getMapping(f.file_id, b).table_name)} onPreviewBusy={onPreviewBusy} />;
        })));
      })()}

      {(failChecks || submitErr) && (
        <Callout kind="error" title={failChecks ? "A conversão não pode começar" : "Erro ao iniciar a conversão"}>
          {submitErr && <div>{submitErr}</div>}
          {failChecks && <ul style={{ margin: "4px 0 0", padding: 0, listStyle: "none" }}>
            {failChecks.map((c, i) => <li key={i}>✗ {c.message}{c.table ? ` (${c.table})` : ""}</li>)}</ul>}
        </Callout>
      )}

      <div style={{ display: "flex", justifyContent: "space-between", gap: 8 }}>
        <Button type="button" variant="outline" onClick={() => go("analise")} disabled={working}>Voltar</Button>
        <Button type="button" onClick={convert} disabled={blocked || working} aria-busy={working}>
          {working && <span className="inline-block size-4 animate-spin rounded-full border-2 border-current border-t-transparent" aria-hidden="true" />}
          {working ? "Verificando…" : "Converter para Delta"}
        </Button>
      </div>
    </div>
  );
}
