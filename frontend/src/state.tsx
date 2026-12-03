import { createContext, useCallback, useContext, useMemo, useState, type ReactNode } from "react";
import type { AppConfig, Block, BlockMapping, FileAnalysis, Target, WriteMode } from "./api/types";
import { blockToMapping } from "./lib/format";

export type StepId = "destino" | "upload" | "analise" | "mapeamento" | "relatorio";
export const STEPS: { id: StepId; label: string }[] = [
  { id: "destino", label: "Destino" }, { id: "upload", label: "Upload" }, { id: "analise", label: "Análise" },
  { id: "mapeamento", label: "Mapeamento" }, { id: "relatorio", label: "Conversão" },
];

interface Ctx {
  config: AppConfig | null; setConfig: (c: AppConfig) => void;
  step: StepId; go: (s: StepId) => void; reached: number;
  target: Target; setTarget: (t: Target) => void;
  targetOk: boolean; setTargetOk: (b: boolean) => void;
  mode: WriteMode; setMode: (m: WriteMode) => void;
  files: FileAnalysis[]; upsertFile: (f: FileAnalysis, replaceId?: string) => void; removeFile: (id: string) => void;
  /** Mapping per file/block. Initialised lazily from analysis. */
  mappings: Record<string, Record<string, BlockMapping>>;
  getMapping: (fileId: string, b: Block) => BlockMapping;
  setMapping: (fileId: string, m: BlockMapping) => void;
  /** Blocks re-analysed by the user (preview endpoint) override the original ones. */
  blockOverrides: Record<string, Record<string, Block>>;
  setBlockOverride: (fileId: string, b: Block) => void;
  ingestionId: string | null; setIngestionId: (id: string | null) => void;
  reset: () => void;
}
const C = createContext<Ctx>(null as unknown as Ctx);
export const useApp = () => useContext(C);

export function AppProvider({ children }: { children: ReactNode }) {
  const [config, setConfig] = useState<AppConfig | null>(null);
  const [step, setStep] = useState<StepId>("destino");
  const [reached, setReached] = useState(0);
  const [target, setTarget] = useState<Target>({ catalog: "", schema: "" });
  const [targetOk, setTargetOk] = useState(false);
  const [mode, setMode] = useState<WriteMode>("overwrite");
  const [files, setFiles] = useState<FileAnalysis[]>([]);
  const [mappings, setMappings] = useState<Record<string, Record<string, BlockMapping>>>({});
  const [blockOverrides, setOverrides] = useState<Record<string, Record<string, Block>>>({});
  const [ingestionId, setIngestionId] = useState<string | null>(null);

  const go = useCallback((s: StepId) => {
    setStep(s); const i = STEPS.findIndex((x) => x.id === s);
    setReached((r) => Math.max(r, i)); window.scrollTo({ top: 0 });
  }, []);
  const upsertFile = useCallback((f: FileAnalysis, replaceId?: string) => setFiles((fs) => {
    const key = replaceId ?? f.file_id; const i = fs.findIndex((x) => x.file_id === key);
    return i < 0 ? [...fs, f] : fs.map((x, k) => (k === i ? f : x));
  }), []);
  const removeFile = useCallback((id: string) => setFiles((fs) => fs.filter((f) => f.file_id !== id)), []);
  const setMapping = useCallback((fid: string, m: BlockMapping) =>
    setMappings((s) => ({ ...s, [fid]: { ...(s[fid] ?? {}), [m.block_id]: m } })), []);
  const getMapping = useCallback((fid: string, b: Block) => mappings[fid]?.[b.block_id] ?? blockToMapping(blockOverrides[fid]?.[b.block_id] ?? b), [mappings, blockOverrides]);
  const setBlockOverride = useCallback((fid: string, b: Block) =>
    setOverrides((s) => ({ ...s, [fid]: { ...(s[fid] ?? {}), [b.block_id]: b } })), []);
  const reset = useCallback(() => {
    setFiles([]); setMappings({}); setOverrides({}); setIngestionId(null); setStep("destino"); setReached(0);
  }, []);

  const value = useMemo<Ctx>(() => ({
    config, setConfig, step, go, reached, target, setTarget, targetOk, setTargetOk, mode, setMode, files, upsertFile, removeFile,
    mappings, getMapping, setMapping, blockOverrides, setBlockOverride, ingestionId, setIngestionId, reset,
  }), [config, step, go, reached, target, targetOk, mode, files, upsertFile, removeFile, mappings, getMapping, setMapping, blockOverrides, setBlockOverride, ingestionId, reset]);
  return <C.Provider value={value}>{children}</C.Provider>;
}
/** The block as the user currently sees it (re-analysis override applied). */
export const effectiveBlock = (ov: Record<string, Record<string, Block>>, fileId: string, b: Block) => ov[fileId]?.[b.block_id] ?? b;
