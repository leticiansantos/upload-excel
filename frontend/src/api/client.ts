import type * as T from "./types";
import { mockApi } from "./mock";

export class ApiError extends Error {
  code: string; status: number; details?: Record<string, unknown>;
  constructor(status: number, code: string, message: string, details?: Record<string, unknown>) {
    super(message); this.status = status; this.code = code; this.details = details;
  }
}

async function req<R>(method: string, path: string, body?: unknown, form?: FormData): Promise<R> {
  let res: Response;
  try {
    res = await fetch(`/api${path}`, {
      method,
      headers: body !== undefined ? { "Content-Type": "application/json" } : undefined,
      body: form ?? (body !== undefined ? JSON.stringify(body) : undefined),
    });
  } catch {
    throw new ApiError(0, "NETWORK", "Não foi possível conectar ao servidor. Verifique sua conexão e tente novamente.");
  }
  if (!res.ok) {
    let parsed: Partial<T.ApiErrorBody> | undefined;
    try { parsed = await res.json(); } catch { /* not json */ }
    throw new ApiError(res.status, parsed?.error?.code ?? "HTTP_" + res.status,
      parsed?.error?.message ?? `Erro inesperado do servidor (HTTP ${res.status}).`, parsed?.error?.details);
  }
  return res.json() as Promise<R>;
}

const enc = encodeURIComponent;

const real = {
  config: () => req<T.AppConfig>("GET", "/config"),
  catalogs: () => req<{ catalogs: string[] }>("GET", "/catalogs"),
  schemas: (c: string) => req<{ schemas: string[] }>("GET", `/catalogs/${enc(c)}/schemas`),
  checkTarget: (target: T.Target, tables?: { name: string; mode: T.WriteMode }[]) =>
    req<T.TargetCheckResult>("POST", "/targets/check", { target, tables }),
  createSchema: (target: T.Target) => req<{ created: boolean }>("POST", "/targets/schema", { target }),
  uploadFile: (file: File, password?: string) => {
    const fd = new FormData(); fd.append("file", file); if (password) fd.append("password", password);
    return req<T.FileAnalysis>("POST", "/files", undefined, fd);
  },
  getFile: (id: string) => req<T.FileAnalysis>("GET", `/files/${enc(id)}`),
  sendPassword: (id: string, password: string) => req<T.FileAnalysis>("POST", `/files/${enc(id)}/password`, { password }),
  previewBlock: (fileId: string, blockId: string, m: T.BlockMapping) =>
    req<T.Block>("POST", `/files/${enc(fileId)}/blocks/${enc(blockId)}/preview`, m),
  startIngestion: (body: { target: T.Target; mode: T.WriteMode; files: { file_id: string; blocks: T.BlockMapping[] }[] }) =>
    req<{ ingestion_id: string }>("POST", "/ingestions", body),
  getIngestion: (id: string) => req<T.Ingestion>("GET", `/ingestions/${enc(id)}`),
  reportUrl: (id: string) => `/api/ingestions/${enc(id)}/report.csv`,
};

export const USE_MOCK = import.meta.env.VITE_MOCK === "1";
export const api: typeof real = USE_MOCK ? mockApi : real;
