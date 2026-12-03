import { useCallback, useRef, useState, type DragEvent, type KeyboardEvent } from "react";
import { Button, Input, Progress } from "@databricks/appkit-ui/react";
import { api, ApiError } from "../api/client";
import type { FileAnalysis } from "../api/types";
import { EmptyState, ErrorBox, StatusChip } from "../components/common";
import { Icon } from "../components/Icon";
import { fmtBytes } from "../lib/format";
import { useApp } from "../state";

const EXTS = [".xlsx", ".xlsm", ".xls", ".xlsb", ".csv"];
const MAX_PARALLEL = 3;
const errMsg = (e: unknown) => (e instanceof ApiError ? e.message : "Ocorreu um erro inesperado. Tente novamente.");

/** In-flight or failed upload (successful ones live in the app context). */
interface Item { id: string; name: string; size: number; file?: File; state: "queued" | "uploading" | "error"; error?: string }

function Indeterminate() {
  return (
    <div style={{ position: "relative", overflow: "hidden", borderRadius: 999 }}>
      <style>{`@keyframes xl-ind{0%{transform:translateX(-100%)}100%{transform:translateX(250%)}}
        @media (prefers-reduced-motion: reduce){.xl-ind{animation:none!important;width:100%!important}}`}</style>
      <Progress value={0} className="h-1.5" aria-label="Enviando e analisando" />
      <div className="xl-ind" style={{ position: "absolute", inset: 0, width: "40%", background: "var(--lava-700)", borderRadius: 999, animation: "xl-ind 1.2s ease-in-out infinite" }} />
    </div>
  );
}

function PasswordRow({ file }: { file: FileAnalysis }) {
  const { upsertFile } = useApp();
  const [pwd, setPwd] = useState("");
  const [busy, setBusy] = useState(false);
  const [err, setErr] = useState<string | null>(null);
  const submit = async () => {
    if (!pwd) return;
    setBusy(true); setErr(null);
    try {
      const r = await api.sendPassword(file.file_id, pwd);
      if (r.needs_password) setErr("Não foi possível abrir o arquivo com essa senha. Tente novamente.");
      setPwd(""); upsertFile(r);
    } catch (e) {
      setErr(e instanceof ApiError && e.code === "WRONG_PASSWORD" ? e.message : errMsg(e));
    } finally { setBusy(false); }
  };
  return (
    <form onSubmit={(e) => { e.preventDefault(); void submit(); }} style={{ marginTop: 8 }}>
      <div style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap" }}>
        <Icon name="lock" size={14} />
        <Input type="password" value={pwd} onChange={(e) => setPwd(e.target.value)} placeholder="Senha do arquivo"
          aria-label={`Senha do arquivo ${file.file_name}`} autoComplete="off" style={{ maxWidth: 240 }} />
        <Button type="submit" size="sm" disabled={busy || !pwd}>{busy ? "Desbloqueando…" : "Desbloquear"}</Button>
      </div>
      {err && <div role="alert" style={{ color: "var(--err-fg)", fontSize: 12, marginTop: 4 }}>{err}</div>}
    </form>
  );
}

export default function UploadPage() {
  const { config, files, upsertFile, removeFile, go } = useApp();
  const [items, setItems] = useState<Item[]>([]);
  const [over, setOver] = useState(false);
  const inputRef = useRef<HTMLInputElement>(null);
  const queue = useRef<string[]>([]);
  const active = useRef(0);
  const store = useRef(new Map<string, File>());

  const patch = useCallback((id: string, p: Partial<Item>) => setItems((l) => l.map((i) => (i.id === id ? { ...i, ...p } : i))), []);

  const pump = useCallback(() => {
    while (active.current < MAX_PARALLEL && queue.current.length) {
      const id = queue.current.shift()!; const file = store.current.get(id);
      if (!file) continue;
      active.current++; patch(id, { state: "uploading", error: undefined });
      api.uploadFile(file)
        .then((a) => { upsertFile(a); store.current.delete(id); setItems((l) => l.filter((i) => i.id !== id)); })
        .catch((e) => patch(id, { state: "error", error: errMsg(e) }))
        .finally(() => { active.current--; pump(); });
    }
  }, [patch, upsertFile]);

  const add = (list: FileList | File[]) => {
    const maxMb = config?.max_file_mb ?? 0;
    const next: Item[] = [];
    for (const f of Array.from(list)) {
      const id = `${Date.now()}-${Math.random().toString(36).slice(2)}`;
      const ext = f.name.slice(f.name.lastIndexOf(".")).toLowerCase();
      let error: string | undefined;
      if (!EXTS.includes(ext)) error = `Formato não suportado. Use ${EXTS.join(", ")}.`;
      else if (maxMb && f.size > maxMb * 1048576) error = `O arquivo excede o limite de ${maxMb} MB.`;
      next.push({ id, name: f.name, size: f.size, state: error ? "error" : "queued", error, file: error ? undefined : f });
      if (!error) { store.current.set(id, f); queue.current.push(id); }
    }
    setItems((l) => [...l, ...next]); pump();
  };
  const retry = (id: string) => { patch(id, { state: "queued", error: undefined }); queue.current.push(id); pump(); };
  const dismiss = (id: string) => { store.current.delete(id); queue.current = queue.current.filter((x) => x !== id); setItems((l) => l.filter((i) => i.id !== id)); };

  const onDrop = (e: DragEvent) => { e.preventDefault(); setOver(false); if (e.dataTransfer.files.length) add(e.dataTransfer.files); };
  const onKey = (e: KeyboardEvent) => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); inputRef.current?.click(); } };

  const canContinue = files.some((f) => !f.needs_password);
  const empty = !files.length && !items.length;

  return (
    <div className="fade-in">
      <h1 className="page-title">Upload</h1>
      <p className="page-sub">Envie os arquivos que serão convertidos em tabelas Delta.</p>

      <div role="button" tabIndex={0} aria-label="Selecionar arquivos ou arrastar e soltar"
        onClick={() => inputRef.current?.click()} onKeyDown={onKey}
        onDragOver={(e) => { e.preventDefault(); setOver(true); }} onDragLeave={() => setOver(false)} onDrop={onDrop}
        style={{ border: `2px dashed ${over ? "var(--lava)" : "var(--input)"}`, background: over ? "var(--err-bg)" : "#fff", borderRadius: 8,
          padding: "22px 16px", textAlign: "center", cursor: "pointer", marginBottom: 12, color: "var(--navy)" }}>
        <Icon name="upload" size={22} style={{ display: "inline-block" }} />
        <div style={{ fontWeight: 600, marginTop: 4 }}>Arraste arquivos aqui ou clique para selecionar</div>
        <div style={{ color: "var(--gray-text)", fontSize: 12 }}>
          {EXTS.join(", ")}{config ? ` · até ${config.max_file_mb} MB por arquivo` : ""}
        </div>
        <input ref={inputRef} type="file" multiple accept={EXTS.join(",")} hidden
          onChange={(e) => { if (e.target.files?.length) add(e.target.files); e.target.value = ""; }} />
      </div>

      <div className="panel" style={{ marginBottom: 12 }}>
        <div className="panel-h"><Icon name="file" />Arquivos ({files.length + items.length})</div>
        {empty ? <EmptyState icon="file" title="Nenhum arquivo enviado">Adicione ao menos um arquivo para continuar.</EmptyState> : (
          <ul style={{ listStyle: "none", margin: 0, padding: 0 }}>
            {items.map((i) => (
              <li key={i.id} style={{ padding: "10px 14px", borderBottom: "1px solid var(--gray-line)" }}>
                <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                  <Icon name="file" size={16} />
                  <span style={{ fontWeight: 600, minWidth: 0, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{i.name}</span>
                  <span style={{ color: "var(--gray-text)", fontSize: 12 }}>{fmtBytes(i.size)}</span>
                  <span style={{ flex: 1 }} />
                  {i.state === "error" && <StatusChip status="error" />}
                  {i.state !== "error" && <span className="chip chip-neutral">{i.state === "queued" ? "Na fila" : "Enviando e analisando…"}</span>}
                  {i.state === "error" && i.file && <Button variant="outline" size="sm" onClick={() => retry(i.id)}>Tentar novamente</Button>}
                  <Button variant="ghost" size="icon-sm" aria-label={`Remover ${i.name}`} onClick={() => dismiss(i.id)}><Icon name="trash" size={14} /></Button>
                </div>
                {i.state === "uploading" && <div style={{ marginTop: 6 }}><Indeterminate /></div>}
                {i.state === "error" && i.error && <div style={{ marginTop: 6 }}><ErrorBox message={i.error} /></div>}
              </li>
            ))}
            {files.map((f) => (
              <li key={f.file_id} style={{ padding: "10px 14px", borderBottom: "1px solid var(--gray-line)" }}>
                <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                  <Icon name="sheet" size={16} />
                  <span style={{ fontWeight: 600, minWidth: 0, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{f.file_name}</span>
                  <span style={{ color: "var(--gray-text)", fontSize: 12 }}>{fmtBytes(f.size_bytes)}</span>
                  <span style={{ flex: 1 }} />
                  {f.needs_password ? <span className="chip chip-warning"><Icon name="lock" size={12} />Protegido por senha</span> : <StatusChip status={f.status} />}
                  <Button variant="ghost" size="icon-sm" aria-label={`Remover ${f.file_name}`} onClick={() => removeFile(f.file_id)}><Icon name="trash" size={14} /></Button>
                </div>
                {f.needs_password && <PasswordRow file={f} />}
              </li>
            ))}
          </ul>
        )}
      </div>

      <div style={{ display: "flex", justifyContent: "space-between" }}>
        <Button variant="outline" onClick={() => go("destino")}>Voltar</Button>
        <Button disabled={!canContinue} onClick={() => go("analise")}>Continuar para análise</Button>
      </div>
    </div>
  );
}
