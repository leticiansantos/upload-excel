"""FastAPI app for excel-to-delta. Implements tasks/api-contract.md and serves the React build (frontend/dist)."""
from __future__ import annotations

import csv
import io
import logging
import os
import threading
from pathlib import Path
from typing import Optional

from fastapi import FastAPI, File, Form, Request, UploadFile
from fastapi.exceptions import RequestValidationError
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse, Response
from fastapi.staticfiles import StaticFiles
from starlette.concurrency import run_in_threadpool
from starlette.exceptions import HTTPException as StarletteHTTPException

from backend.app.errors import ApiError
from backend.app.models import (
    Block, BlockMapping, FileAnalysis, IngestionRequest, PasswordRequest, SchemaCreateRequest, TargetCheckRequest,
    TargetCheckResponse,
)
from backend.app.store import FileRecord, store

logging.basicConfig(level=os.environ.get("LOG_LEVEL", "INFO"),
                    format="%(asctime)s %(levelname)s %(name)s: %(message)s")
log = logging.getLogger("excel_to_delta")

ALLOWED_EXTENSIONS = {".xlsx", ".xlsm", ".xls", ".xlsb", ".csv"}
MAX_FILE_MB = int(os.environ.get("MAX_FILE_MB", "50"))
DEFAULT_CATALOG = os.environ.get("DEFAULT_CATALOG", "main")
DEFAULT_SCHEMA = os.environ.get("DEFAULT_SCHEMA", "excel_ingestion")
STAGING_VOLUME = os.environ.get("STAGING_VOLUME", f"{DEFAULT_CATALOG}.{DEFAULT_SCHEMA}._excel_uploads")
FRONTEND_DIST = Path(os.environ.get("FRONTEND_DIST", Path(__file__).resolve().parents[2] / "frontend" / "dist"))

app = FastAPI(title="excel-to-delta", docs_url="/api/docs", openapi_url="/api/openapi.json")

if os.environ.get("DATABRICKS_APP_NAME") is None:  # local dev only
    app.add_middleware(CORSMiddleware, allow_origins=["http://localhost:5173", "http://127.0.0.1:5173"],
                       allow_credentials=True, allow_methods=["*"], allow_headers=["*"])


# ---------------------------------------------------------------- errors
@app.exception_handler(ApiError)
async def _api_error(_: Request, exc: ApiError):
    return JSONResponse(status_code=exc.status_code, content=exc.body())


@app.exception_handler(RequestValidationError)
async def _validation_error(_: Request, exc: RequestValidationError):
    details = [{"loc": list(e.get("loc", [])), "msg": e.get("msg")} for e in exc.errors()]
    return JSONResponse(status_code=400, content=ApiError(
        400, "VALIDATION_ERROR", "A requisição contém dados inválidos.", {"errors": details}).body())


@app.exception_handler(StarletteHTTPException)
async def _http_error(_: Request, exc: StarletteHTTPException):
    code = {404: "NOT_FOUND", 405: "METHOD_NOT_ALLOWED"}.get(exc.status_code, "HTTP_ERROR")
    msg = {404: "Recurso não encontrado.", 405: "Método não permitido."}.get(exc.status_code, str(exc.detail))
    return JSONResponse(status_code=exc.status_code, content=ApiError(exc.status_code, code, msg).body())


@app.exception_handler(Exception)
async def _unexpected(_: Request, exc: Exception):
    from backend.app.databricks import errors as dberrors

    api = dberrors.map_exception(exc)
    if api.status_code >= 500:
        log.exception("unhandled error: %s", type(exc).__name__)
    return JSONResponse(status_code=api.status_code, content=api.body())


# ---------------------------------------------------------------- helpers
def _ctx(request: Request):
    """One DbContext per request; its SQL connection is closed by the middleware below."""
    ctx = getattr(request.state, "db_ctx", None)
    if ctx is None:
        from backend.app.databricks.client import context_from_request

        ctx = context_from_request(request)
        request.state.db_ctx = ctx
    return ctx


@app.middleware("http")
async def _close_db_ctx(request: Request, call_next):
    try:
        return await call_next(request)
    finally:
        ctx = getattr(request.state, "db_ctx", None)
        if ctx is not None:
            await run_in_threadpool(ctx.close)


def _own_file(ctx, file_id: str) -> FileRecord:
    rec = store.get_file(file_id)
    if rec is None:
        from backend.app import persist

        rec = persist.rehydrate(ctx, file_id)  # survives app restarts/redeploys
    if rec is None or rec.owner != ctx.user_name:
        raise ApiError(404, "FILE_NOT_FOUND", "Arquivo não encontrado. Envie o arquivo novamente.",
                       {"file_id": file_id})
    return rec


def _analyze(rec: FileRecord, password: Optional[str]) -> FileAnalysis:
    from backend.app.excel import engine

    analysis = engine.analyze_file(rec.path, rec.file_id, rec.file_name, password)
    rec.analysis = analysis
    if not analysis.needs_password:
        rec.password = password
    return analysis


# ---------------------------------------------------------------- config / catalog
@app.get("/api/health")
def health():
    return {"status": "ok"}


@app.get("/api/config")
def get_config(request: Request):
    ctx = _ctx(request)
    return {"default_target": {"catalog": DEFAULT_CATALOG, "schema": DEFAULT_SCHEMA},
            "staging_volume": STAGING_VOLUME, "max_file_mb": MAX_FILE_MB, "user": ctx.user_name}


@app.get("/api/catalogs")
def get_catalogs(request: Request):
    from backend.app.databricks import catalog

    return {"catalogs": catalog.list_catalogs(_ctx(request))}


@app.get("/api/catalogs/{catalog_name}/schemas")
def get_schemas(catalog_name: str, request: Request):
    from backend.app.databricks import catalog, identifiers

    identifiers.validate_identifier(catalog_name)
    return {"schemas": catalog.list_schemas(_ctx(request), catalog_name)}


@app.post("/api/targets/check", response_model=TargetCheckResponse)
def check_target(body: TargetCheckRequest, request: Request):
    from backend.app.databricks import identifiers, permissions

    identifiers.validate_identifier(body.target.catalog)
    identifiers.validate_identifier(body.target.schema_)
    for t in body.tables or []:
        identifiers.validate_sanitized(t.name, kind="tabela")
    return permissions.check_target(_ctx(request), body.target, body.tables)


@app.post("/api/targets/schema")
def create_schema(body: SchemaCreateRequest, request: Request):
    from backend.app.databricks import identifiers, permissions

    identifiers.validate_identifier(body.target.catalog)
    identifiers.validate_identifier(body.target.schema_)
    return {"created": permissions.create_schema(_ctx(request), body.target)}


# ---------------------------------------------------------------- files
@app.post("/api/files", response_model=FileAnalysis, response_model_exclude_none=True)
async def upload_file(request: Request, file: UploadFile = File(...), password: Optional[str] = Form(None)):
    ctx = await run_in_threadpool(_ctx, request)
    name = os.path.basename(file.filename or "").strip()
    ext = os.path.splitext(name)[1].lower()
    if not name or ext not in ALLOWED_EXTENSIONS:
        raise ApiError(415, "UNSUPPORTED_FORMAT",
                       "Formato de arquivo não suportado. Envie arquivos .xlsx, .xlsm, .xls, .xlsb ou .csv.",
                       {"file_name": name})
    limit = MAX_FILE_MB * 1024 * 1024
    data = await file.read(limit + 1)
    if len(data) > limit:
        raise ApiError(413, "FILE_TOO_LARGE",
                       f"O arquivo tem mais de {MAX_FILE_MB} MB, o limite configurado no app.",
                       {"max_file_mb": MAX_FILE_MB})
    if not data:
        raise ApiError(400, "EMPTY_FILE", "O arquivo enviado está vazio.", {"file_name": name})
    rec = store.new_file(name, data, ctx.user_name)
    from backend.app import persist

    threading.Thread(target=persist.save, args=(ctx.token, rec), daemon=True).start()
    return await run_in_threadpool(_analyze, rec, password or None)


@app.get("/api/files/{file_id}", response_model=FileAnalysis, response_model_exclude_none=True)
def get_file(file_id: str, request: Request):
    rec = _own_file(_ctx(request), file_id)
    return rec.analysis or _analyze(rec, rec.password)


@app.post("/api/files/{file_id}/password", response_model=FileAnalysis, response_model_exclude_none=True)
def submit_password(file_id: str, body: PasswordRequest, request: Request):
    rec = _own_file(_ctx(request), file_id)
    analysis = _analyze(rec, body.password)
    wrong = next((i for i in analysis.issues if i.code == "WRONG_PASSWORD"), None)
    if wrong is not None:
        raise ApiError(400, "WRONG_PASSWORD", wrong.message, {"file_id": file_id, "needs_password": True})
    return analysis


@app.post("/api/files/{file_id}/blocks/{block_id}/preview", response_model=Block, response_model_exclude_none=True)
def preview_block(file_id: str, block_id: str, body: BlockMapping, request: Request):
    from backend.app.excel import engine

    rec = _own_file(_ctx(request), file_id)
    if body.block_id != block_id:
        raise ApiError(400, "BLOCK_ID_MISMATCH", "O bloco do corpo da requisição não corresponde ao da URL.")
    if rec.analysis is None or rec.analysis.needs_password:
        raise ApiError(409, "FILE_NOT_READY", "Informe a senha do arquivo antes de pré-visualizar.")
    try:
        return engine.preview_block(rec.path, rec.file_id, rec.file_name, rec.password, body)
    except KeyError:
        raise ApiError(404, "BLOCK_NOT_FOUND", f"Bloco {block_id} não existe neste arquivo.",
                       {"block_id": block_id})


# ---------------------------------------------------------------- ingestions
@app.post("/api/ingestions")
def start_ingestion(body: IngestionRequest, request: Request):
    from backend.app import ingest
    from backend.app.databricks.client import context_for_token

    ctx = _ctx(request)
    state, work = ingest.plan_ingestion(ctx, body)
    store.put_ingestion(state, ctx.user_name)
    # The background job gets its own context (own SQL connection), closed by run_ingestion.
    bg_ctx = context_for_token(ctx.token)
    threading.Thread(target=ingest.run_ingestion, args=(bg_ctx, state, work), daemon=True,
                     name=f"ingestion-{state.ingestion_id}").start()
    return {"ingestion_id": state.ingestion_id}


def _own_ingestion(request: Request, ingestion_id: str):
    ctx = _ctx(request)
    state, owner = store.get_ingestion(ingestion_id)
    if state is None or owner != ctx.user_name:
        raise ApiError(404, "INGESTION_NOT_FOUND", "Conversão não encontrada.", {"ingestion_id": ingestion_id})
    return state


@app.get("/api/ingestions/{ingestion_id}")
def get_ingestion(ingestion_id: str, request: Request):
    from backend.app import ingest

    data = ingest.snapshot(_own_ingestion(request, ingestion_id))
    for r in data["results"]:
        for i in r["issues"]:
            for k in [k for k, v in i.items() if v is None]:
                del i[k]
        for k in ("error", "table_url"):
            if r.get(k) is None:
                r.pop(k, None)
    return data


@app.get("/api/ingestions/{ingestion_id}/report.csv")
def get_report(ingestion_id: str, request: Request):
    from backend.app import ingest

    data = ingest.snapshot(_own_ingestion(request, ingestion_id))
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(["ingestion_id", "file_name", "sheet", "block_id", "table", "status", "rows_written", "error",
                "issue_code", "severity", "message", "suggested_action", "column", "cell_range", "affected_count"])
    for r in data["results"]:
        base = [data["ingestion_id"], r["file_name"], r["sheet"], r["block_id"], r["table"], r["status"],
                r["rows_written"], r.get("error") or ""]
        if not r["issues"]:
            w.writerow(base + [""] * 7)
        for i in r["issues"]:
            w.writerow(base + [i["code"], i["severity"], i["message"], i.get("suggested_action") or "",
                               i.get("column") or "", i.get("cell_range") or "",
                               "" if i.get("affected_count") is None else i["affected_count"]])
    # BOM so Excel (pt-BR) opens the accents correctly
    return Response(content="﻿" + buf.getvalue(), media_type="text/csv; charset=utf-8",
                    headers={"Content-Disposition": f'attachment; filename="relatorio_{ingestion_id}.csv"'})


# ---------------------------------------------------------------- SPA
@app.api_route("/api/{path:path}", methods=["GET", "POST", "PUT", "DELETE", "PATCH"], include_in_schema=False)
def api_not_found(path: str):
    raise ApiError(404, "NOT_FOUND", "Endpoint não encontrado.", {"path": f"/api/{path}"})


if (FRONTEND_DIST / "assets").is_dir():
    app.mount("/assets", StaticFiles(directory=FRONTEND_DIST / "assets"), name="assets")


@app.get("/{path:path}", include_in_schema=False)
def spa(path: str):
    index = FRONTEND_DIST / "index.html"
    if path:
        candidate = (FRONTEND_DIST / path).resolve()
        if candidate.is_file() and FRONTEND_DIST.resolve() in candidate.parents:
            return FileResponse(candidate)
    if index.is_file():
        return FileResponse(index, headers={"Cache-Control": "no-cache"})
    return JSONResponse(status_code=404, content=ApiError(
        404, "FRONTEND_NOT_BUILT", "O frontend ainda não foi compilado (frontend/dist).").body())
