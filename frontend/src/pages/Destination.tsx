import { useCallback, useEffect, useRef, useState } from "react";
import { Button, Input, Label, Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from "@databricks/appkit-ui/react";
import { api, ApiError } from "../api/client";
import type { CheckName, Target, TargetCheckResult } from "../api/types";
import { Callout, ErrorBox, Loading } from "../components/common";
import { Icon } from "../components/Icon";
import { useApp } from "../state";

const CHECK_LABEL: Record<CheckName, string> = {
  CATALOG_EXISTS: "Catálogo existe",
  USE_CATALOG: "Permissão de uso do catálogo",
  SCHEMA_EXISTS: "Schema existe",
  USE_SCHEMA: "Permissão de uso do schema",
  CREATE_TABLE: "Criar tabelas",
  CREATE_SCHEMA: "Criar schema",
  TABLE_EXISTS: "Tabela existe",
  MODIFY_TABLE: "Modificar tabela",
  STAGING_VOLUME_WRITE: "Escrita no volume de staging",
};

function Inline({ text }: { text: string }) {
  return <>{text.split("`").map((t, i) => (i % 2 ? <code key={i} className="mono">{t}</code> : t))}</>;
}
const errMsg = (e: unknown) => (e instanceof ApiError ? e.message : "Ocorreu um erro inesperado. Tente novamente.");
const withCurrent = (list: string[], cur: string) => (cur && !list.includes(cur) ? [cur, ...list] : list);

function Picker({ id, label, value, options, disabled, placeholder, onChange }: {
  id: string; label: string; value: string; options: string[]; disabled?: boolean; placeholder: string; onChange: (v: string) => void;
}) {
  return (
    <div style={{ display: "grid", gap: 4, minWidth: 0 }}>
      <Label htmlFor={id}>{label}</Label>
      <Select value={value || undefined} onValueChange={onChange} disabled={disabled}>
        <SelectTrigger id={id} className="w-full"><SelectValue placeholder={placeholder} /></SelectTrigger>
        <SelectContent>
          {withCurrent(options, value).map((o) => <SelectItem key={o} value={o}>{o}</SelectItem>)}
        </SelectContent>
      </Select>
    </div>
  );
}

export default function DestinationPage() {
  const { config, target, setTarget, setTargetOk, go } = useApp();
  const [catalogs, setCatalogs] = useState<string[] | null>(null);
  const [catErr, setCatErr] = useState<string | null>(null);
  const [schemas, setSchemas] = useState<string[] | null>(null);
  const [schErr, setSchErr] = useState<string | null>(null);
  const [checking, setChecking] = useState(false);
  const [result, setResult] = useState<TargetCheckResult | null>(null);
  const [checkErr, setCheckErr] = useState<string | null>(null);
  const [creating, setCreating] = useState(false);
  const [createErr, setCreateErr] = useState<string | null>(null);
  const [nonce, setNonce] = useState(0);
  const reqId = useRef(0);

  const loadCatalogs = useCallback(() => {
    setCatErr(null);
    api.catalogs().then((r) => setCatalogs(r.catalogs)).catch((e) => setCatErr(errMsg(e)));
  }, []);
  useEffect(() => { loadCatalogs(); }, [loadCatalogs]);

  const [schNonce, setSchNonce] = useState(0);
  const [newSchema, setNewSchema] = useState(false);
  const [newName, setNewName] = useState("");
  useEffect(() => {
    if (!target.catalog) { setSchemas(null); return; }
    let stale = false;
    setSchemas(null); setSchErr(null);
    api.schemas(target.catalog)
      .then((r) => { if (!stale) setSchemas(r.schemas); })
      .catch((e) => { if (!stale) setSchErr(errMsg(e)); });
    return () => { stale = true; };
  }, [target.catalog, schNonce]);

  // Debounced permission check; stale responses are ignored.
  useEffect(() => {
    const id = ++reqId.current;
    setTargetOk(false); setResult(null); setCheckErr(null);
    if (!target.catalog || !target.schema) { setChecking(false); return; }
    setChecking(true);
    const t = setTimeout(() => {
      api.checkTarget(target)
        .then((r) => { if (id === reqId.current) { setResult(r); setTargetOk(r.ok); setChecking(false); } })
        .catch((e) => { if (id === reqId.current) { setCheckErr(errMsg(e)); setChecking(false); } });
    }, 300);
    return () => clearTimeout(t);
  }, [target.catalog, target.schema, nonce, setTargetOk]); // eslint-disable-line react-hooks/exhaustive-deps

  const change = (t: Target) => { setCreateErr(null); setTarget(t); };

  const createSchema = async () => {
    setCreating(true); setCreateErr(null);
    try { await api.createSchema(target); setSchNonce((n) => n + 1); setNonce((n) => n + 1); }
    catch (e) {
      setCreateErr(e instanceof ApiError && e.code === "PERMISSION_DENIED"
        ? "Você não tem permissão para criar este schema. Escolha um schema existente ou peça acesso ao administrador."
        : errMsg(e));
    } finally { setCreating(false); }
  };

  if (!config) return <div><h1 className="page-title">Destino</h1><Loading text="Carregando configuração…" /></div>;

  const schemaMissing = !!result?.checks.some((c) => c.name === "SCHEMA_EXISTS" && !c.ok);
  const failed = result?.checks.filter((c) => !c.ok) ?? [];
  const storageDown = failed.some((c) => c.reason === "STORAGE_UNAVAILABLE" || (/armazenamento|storage/i.test(c.message) && /indispon/i.test(c.message)));
  const canContinue = !checking && !!result?.ok;

  return (
    <div className="fade-in">
      <h1 className="page-title">Destino</h1>
      <p className="page-sub">Escolha o catálogo e o schema do Unity Catalog onde as tabelas serão criadas.</p>

      <div className="panel" style={{ marginBottom: 12 }}>
        <div className="panel-h"><Icon name="db" />Local de destino</div>
        <div className="panel-b">
          {catErr ? <ErrorBox message={catErr} onRetry={loadCatalogs} />
            : !catalogs ? <Loading text="Carregando catálogos…" />
            : <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(220px, 1fr))", gap: 12, alignItems: "start" }}>
                <Picker id="catalog" label="Catálogo" value={target.catalog} options={catalogs} placeholder="Selecione um catálogo"
                  onChange={(v) => change({ catalog: v, schema: v === target.catalog ? target.schema : "" })} />
                <div>
                  {schErr ? <ErrorBox message={schErr} onRetry={() => setSchNonce((n) => n + 1)} />
                    : <Picker id="schema" label="Schema" value={target.schema} options={schemas ?? []} disabled={!target.catalog || !schemas}
                        placeholder={!target.catalog ? "Selecione um catálogo primeiro" : !schemas ? "Carregando…" : "Selecione um schema"}
                        onChange={(v) => change({ ...target, schema: v })} />}
                  {!schErr && target.catalog && schemas && <div style={{ marginTop: 6 }}>
                    {!newSchema
                      ? <button type="button" onClick={() => setNewSchema(true)} style={{ background: "none", border: 0, padding: 0, color: "var(--info-fg)", cursor: "pointer", fontSize: 12.5, textDecoration: "underline" }}>
                          O schema não está na lista? Informar um novo schema</button>
                      : <div>
                          <Label htmlFor="new-schema">Nome do novo schema</Label>
                          <Input id="new-schema" value={newName} placeholder="ex.: excel_ingestion_teste" autoComplete="off"
                            aria-invalid={!!newName && !/^[a-z][a-z0-9_]*$/.test(newName)}
                            onChange={(e) => { const v = e.target.value.trim().toLowerCase(); setNewName(v); if (/^[a-z][a-z0-9_]*$/.test(v)) change({ ...target, schema: v }); }} />
                          {!!newName && !/^[a-z][a-z0-9_]*$/.test(newName) &&
                            <div role="alert" style={{ color: "var(--err-fg)", fontSize: 12.5, marginTop: 4 }}>Use letras minúsculas, números e _, começando por uma letra.</div>}
                        </div>}
                  </div>}
                </div>
              </div>}
          <dl style={{ display: "grid", gridTemplateColumns: "auto 1fr", gap: "2px 12px", margin: "12px 0 0", fontSize: 13, color: "var(--gray-text)" }}>
            <dt>Volume de staging</dt><dd style={{ margin: 0 }} className="mono">{config.staging_volume}</dd>
            <dt>Usuário</dt><dd style={{ margin: 0 }}>{config.user}</dd>
          </dl>
        </div>
      </div>

      <div className="panel" style={{ marginBottom: 12 }}>
        <div className="panel-h"><Icon name="lock" />Verificação de permissões</div>
        <div className="panel-b" aria-live="polite">
          {!target.catalog || !target.schema ? <div style={{ color: "var(--gray-text)" }}>Selecione o catálogo e o schema para verificar as permissões.</div>
            : checking ? <Loading text="Verificando permissões…" />
            : checkErr ? <ErrorBox message={checkErr} onRetry={() => setNonce((n) => n + 1)} />
            : result && (
              <ul style={{ listStyle: "none", margin: 0, padding: 0, display: "grid", gap: 6 }}>
                {result.checks.map((c, i) => (
                  <li key={i} style={{ display: "flex", gap: 8, alignItems: "flex-start", color: c.ok ? "var(--ok-fg)" : "var(--err-fg)" }}>
                    <span style={{ marginTop: 2 }}><Icon name={c.ok ? "check" : "x"} size={14} /></span>
                    <span><strong>{CHECK_LABEL[c.name] ?? c.name}{c.table ? ` (${c.table})` : ""}</strong>
                      <span style={{ color: "var(--foreground)" }}> — <Inline text={c.message} /></span></span>
                  </li>
                ))}
              </ul>
            )}
        </div>
      </div>

      {!checking && result && !result.ok && (
        <div style={{ display: "grid", gap: 8, marginBottom: 12 }}>
          {schemaMissing && result.can_create_schema
            ? <Callout kind="warning" title="O schema ainda não existe">Você tem permissão para criá-lo. Use o botão “Criar schema” abaixo ou escolha outro destino.</Callout>
            : storageDown
              ? <Callout kind="error" title="O armazenamento deste destino está indisponível">
                  O local de armazenamento do catálogo não pôde ser acessado, mesmo que as permissões estejam corretas. Fale com o administrador do workspace ou escolha outro catálogo.
                </Callout>
              : <Callout kind="error" title="Não é possível continuar com este destino">
                  {failed.length ? `Falha em: ${failed.map((c) => CHECK_LABEL[c.name] ?? c.name).join(", ")}. ` : ""}
                  Escolha outro destino ou solicite as permissões necessárias ao administrador.
                </Callout>}
          {schemaMissing && result.can_create_schema && (
            <div><Button variant="outline" onClick={createSchema} disabled={creating}>
              {creating ? "Criando…" : `Criar schema ${target.schema}`}</Button></div>
          )}
          {createErr && <ErrorBox message={createErr} />}
        </div>
      )}

      <div style={{ display: "flex", justifyContent: "flex-end" }}>
        <Button disabled={!canContinue} onClick={() => { setTargetOk(true); go("upload"); }}>Continuar</Button>
      </div>
    </div>
  );
}
