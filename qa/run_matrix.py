#!/usr/bin/env python
"""End-to-end QA matrix harness for the Excel -> Delta upload product.

Reads qa/expected/*.yaml (see qa/SPEC_FORMAT.md), uploads each fixture to the
backend, compares the FileAnalysis, optionally ingests into the QA schema and
checks the resulting Delta tables. Writes qa/results/<tag>/matrix.{json,md}.
"""
from __future__ import annotations

import argparse
import atexit
import fnmatch
import json
import os
import re
import shlex
import signal
import subprocess
import sys
import time
import traceback
from decimal import Decimal, InvalidOperation
from pathlib import Path

import requests
import yaml

QA_DIR = Path(__file__).resolve().parent
ROOT = QA_DIR.parent
PORT = 8100
WAREHOUSE_ID = os.environ.get("WAREHOUSE_ID", "")
PROFILE = os.environ.get("DATABRICKS_CONFIG_PROFILE", "DEFAULT")
LINEAGE = ["_source_file", "_source_sheet", "_source_row", "_ingested_at", "_ingestion_id"]
DEFAULT_SERVER_CMD = "{python} -m uvicorn backend.app.main:app --host 127.0.0.1 --port 8100"

RECORDS: list[dict] = []
FIXTURES_DIR = QA_DIR / "fixtures"


# --------------------------------------------------------------------------- records
def rec(fixture, check, expected, observed, ok):
    RECORDS.append({"fixture": fixture, "check": check, "expected": expected,
                    "observed": observed, "ok": bool(ok)})
    return bool(ok)


def crash(fixture, where, exc):
    tb = "".join(traceback.format_exception_only(type(exc), exc)).strip()
    last = traceback.extract_tb(exc.__traceback__)[-1:]
    loc = f" @ {last[0].filename.split('/')[-1]}:{last[0].lineno}" if last else ""
    rec(fixture, f"EXCEPTION in {where}", "no exception", (tb + loc)[:400], False)


# --------------------------------------------------------------------------- server lifecycle
def code_fingerprint():
    """Newest mtime among backend sources (+ file name), to prove which code a run tested."""
    files = [f for f in (ROOT / "backend").rglob("*.py") if "__pycache__" not in f.parts]
    newest = max(files, key=lambda f: f.stat().st_mtime)
    return newest.stat().st_mtime, str(newest.relative_to(ROOT))


def lsof_listeners(port):
    out = subprocess.run(["lsof", "-nP", f"-iTCP:{port}", "-sTCP:LISTEN", "-t"],
                         capture_output=True, text=True).stdout
    return [int(x) for x in out.split()]


def descendants(root_pid):
    out = subprocess.run(["ps", "-A", "-o", "pid=,ppid="], capture_output=True, text=True).stdout
    children: dict[int, list[int]] = {}
    for line in out.splitlines():
        p, pp = (int(x) for x in line.split())
        children.setdefault(pp, []).append(p)
    seen, stack = set(), [root_pid]
    while stack:
        cur = stack.pop()
        for c in children.get(cur, []):
            if c not in seen:
                seen.add(c)
                stack.append(c)
    return seen


class Server:
    def __init__(self, args, log_path):
        self.args, self.log_path, self.proc = args, log_path, None

    def start(self):
        if lsof_listeners(PORT):
            raise SystemExit(f"Port {PORT} already in use (pids {lsof_listeners(PORT)}); refusing to start.")
        py = str(QA_DIR / ".venv" / "bin" / "python")
        cmd = shlex.split(self.args.server_cmd.format(python=py))
        env = dict(os.environ,
                   DATABRICKS_CONFIG_PROFILE=PROFILE,
                   DEFAULT_CATALOG=self.args.target_catalog,
                   DEFAULT_SCHEMA=self.args.target_schema,
                   STAGING_VOLUME=f"{self.args.target_catalog}.{self.args.target_schema}._excel_uploads",
                   WAREHOUSE_ID=WAREHOUSE_ID)
        self.log = open(self.log_path, "w")
        self.proc = subprocess.Popen(cmd, cwd=str(ROOT), env=env, stdout=self.log,
                                     stderr=subprocess.STDOUT, start_new_session=True)
        atexit.register(self.stop)
        self.code_mtime, newest = code_fingerprint()
        print(f"[server] started child PID {self.proc.pid} at {time.strftime('%H:%M:%S')} cmd={cmd} log={self.log_path}")
        print(f"[server] code fingerprint: newest backend file {newest} mtime {time.strftime('%H:%M:%S', time.localtime(self.code_mtime))}")
        deadline = time.time() + 60
        while time.time() < deadline:
            if self.proc.poll() is not None:
                raise SystemExit(f"Server exited early with code {self.proc.returncode}; see {self.log_path}")
            try:
                if requests.get(self.args.base_url + "/api/config", timeout=2).ok:
                    break
            except requests.RequestException:
                pass
            time.sleep(1)
        else:
            raise SystemExit("Server not ready within 60s")
        listeners = lsof_listeners(PORT)
        ours = {self.proc.pid} | descendants(self.proc.pid)
        ok = bool(listeners) and all(p in ours for p in listeners)
        print(f"[server] proof: listening PIDs {listeners}; child {self.proc.pid}; "
              f"descendants {sorted(ours - {self.proc.pid})}; ours={ok}")
        if not ok:
            self.stop()
            raise SystemExit("Listening PID is not our child; aborting.")

    def stop(self):
        if not self.proc or self.proc.poll() is not None:
            return
        pgid = self.proc.pid  # start_new_session => pgid == pid
        print(f"[server] stopping PID {self.proc.pid} (process group {pgid})")
        for sig, wait in ((signal.SIGTERM, 10), (signal.SIGKILL, 5)):
            try:
                os.killpg(pgid, sig)
            except ProcessLookupError:
                break
            try:
                self.proc.wait(timeout=wait)
                break
            except subprocess.TimeoutExpired:
                continue


# --------------------------------------------------------------------------- SQL helper
_ws = None


def sql(statement):
    """Run a statement on the QA warehouse. Returns list of rows (lists of str|None)."""
    global _ws
    from databricks.sdk import WorkspaceClient
    from databricks.sdk.service.sql import StatementState
    if _ws is None:
        _ws = WorkspaceClient(profile=PROFILE)
    st = _ws.statement_execution.execute_statement(warehouse_id=WAREHOUSE_ID, statement=statement,
                                                   wait_timeout="50s")
    deadline = time.time() + 300
    while st.status.state in (StatementState.PENDING, StatementState.RUNNING) and time.time() < deadline:
        time.sleep(2)
        st = _ws.statement_execution.get_statement(st.statement_id)
    if st.status.state != StatementState.SUCCEEDED:
        err = st.status.error.message if st.status.error else st.status.state
        raise RuntimeError(f"SQL failed: {err} :: {statement[:150]}")
    return [list(r) for r in (st.result.data_array if st.result and st.result.data_array else [])]


def q(ident):
    return "`" + ident.replace("`", "``") + "`"


def fq(catalog, schema, table):
    return ".".join(q(x) for x in (catalog, schema, table))


# --------------------------------------------------------------------------- value normalisation
def norm(v):
    if v is None:
        return None
    s = str(v).strip()
    if s.lower() in ("true", "false"):
        return s.lower()
    if re.fullmatch(r"-?\d+(\.\d+)?([eE][-+]?\d+)?", s):
        try:
            return format(Decimal(s).normalize(), "f")
        except InvalidOperation:
            pass
    m = re.fullmatch(r"(\d{4}-\d{2}-\d{2})(?:[T ](\d{2}:\d{2}:\d{2})(\.\d+)?)?Z?", s)
    if m:
        frac = (m.group(3) or "").rstrip("0").rstrip(".")
        return m.group(1) + (f" {m.group(2)}{frac}" if m.group(2) else "")
    return s


def same(a, b):
    return norm(a) == norm(b)


# --------------------------------------------------------------------------- analysis helpers
def all_issues(analysis):
    out = list(analysis.get("issues") or [])
    for sh in analysis.get("sheets") or []:
        out += sh.get("issues") or []
        for b in sh.get("blocks") or []:
            out += b.get("issues") or []
    return out


def all_blocks(analysis):
    return [b for sh in analysis.get("sheets") or [] for b in sh.get("blocks") or []]


def find_block(analysis, sheet, nth, rng=None):
    cands = []
    for sh in analysis.get("sheets") or []:
        if sheet == "*" or sh.get("name") == sheet:
            cands += sh.get("blocks") or []
    cands.sort(key=lambda b: [int(x) if x.isdigit() else x for x in re.split(r"[-]", b["block_id"])])
    if rng:
        for b in cands:
            if str(b.get("range", "")).upper() == str(rng).upper():
                return b
    return cands[nth] if nth < len(cands) else None


def match_issue(issues, spec):
    for i in issues:
        if not re.search(spec["code"], i.get("code", ""), re.I):
            continue
        if spec.get("severity") and i.get("severity") not in str(spec["severity"]).split("|"):
            continue
        if spec.get("column") is not None and i.get("column") != spec["column"]:
            continue
        if spec.get("affected_count") is not None and i.get("affected_count") != spec["affected_count"]:
            continue
        return i
    return None


def fmt_issue(spec):
    return ",".join(f"{k}={v}" for k, v in spec.items() if v is not None)


def stem_of(name):
    return re.sub(r"[^a-z0-9_]", "_", Path(name).stem.lower())


def table_name_for(stem, block):
    return ("qa_" + stem_of(stem) + "_" + re.sub(r"[^a-z0-9_]", "_", block["suggested_table_name"].lower()))[:120]


# --------------------------------------------------------------------------- API helpers
class Api:
    def __init__(self, base):
        self.base = base.rstrip("/")
        tok = os.environ.get("QA_BEARER_TOKEN")  # for the deployed app (OAuth U2M token of the CLI profile)
        self.h = {"Authorization": f"Bearer {tok}"} if tok else {}

    def upload(self, path, password=None):
        with open(path, "rb") as fh:
            return requests.post(self.base + "/api/files", files={"file": (Path(path).name, fh)},
                                 data={"password": password} if password else None, timeout=300, headers=self.h)

    def post(self, ep, body, timeout=120):
        return requests.post(self.base + ep, json=body, timeout=timeout, headers=self.h)

    def get(self, ep, timeout=60):
        return requests.get(self.base + ep, timeout=timeout, headers=self.h)

    def run_ingestion(self, body, poll_s=2, max_s=900):
        """POST ingestion and poll. Returns (http_response, final_json_or_None)."""
        r = self.post("/api/ingestions", body)
        if r.status_code >= 300:
            return r, None
        iid = r.json()["ingestion_id"]
        deadline = time.time() + max_s
        while time.time() < deadline:
            j = self.get(f"/api/ingestions/{iid}").json()
            if j.get("state") in ("done", "failed"):
                return r, j
            time.sleep(poll_s)
        return r, {"ingestion_id": iid, "state": "timeout", "results": []}


def build_mappings(analysis, stem, spec_blocks=None, name_override=None):
    """BlockMapping list built from the analysis. Returns (mappings, {block_id: table_name})."""
    spec_ingest = {}
    for sb in spec_blocks or []:
        b = find_block(analysis, sb["sheet"], sb.get("nth", 0), sb.get("range"))
        if b is not None and "ingest" in sb:
            spec_ingest[b["block_id"]] = bool(sb["ingest"])
    maps, tables = [], {}
    for b in all_blocks(analysis):
        inc = spec_ingest.get(b["block_id"], b.get("status") != "error")
        name = name_override if name_override is not None else table_name_for(stem, b)
        tables[b["block_id"]] = name
        maps.append({"block_id": b["block_id"], "include": inc, "table_name": name,
                     "header_row": b["header_row"], "header_rows": b["header_rows"],
                     "columns": [{k: c[k] for k in ("source_name", "name", "type", "include")}
                                 for c in b["columns"]],
                     "excluded_rows": b.get("excluded_rows") or []})
    return maps, tables


# --------------------------------------------------------------------------- analysis checks
def check_analysis(fx, spec, analysis):
    ex = spec.get("expect") or {}
    issues = all_issues(analysis)
    blocks = all_blocks(analysis)
    for key in ("format", "file_status", "needs_password"):
        if key in ex:
            obs = analysis.get({"file_status": "status"}.get(key, key))
            if key == "needs_password":
                obs = bool(obs)
            ok = obs == ex[key] or (key == "file_status" and obs in str(ex[key]).split("|"))
            rec(fx, key, ex[key], obs, ok)
    if "sheet_count" in ex:
        rec(fx, "sheet_count", ex["sheet_count"], len(analysis.get("sheets") or []),
            len(analysis.get("sheets") or []) == ex["sheet_count"])
    if "hidden_sheets" in ex:
        hid = sorted(s["name"] for s in analysis.get("sheets") or [] if s.get("hidden"))
        rec(fx, "hidden_sheets", sorted(ex["hidden_sheets"]), hid, hid == sorted(ex["hidden_sheets"]))
    for fi in ex.get("file_issues") or []:
        rec(fx, f"file_issue {fmt_issue(fi)}", "present", "present" if match_issue(issues, fi) else
            "missing; codes=" + ",".join(sorted({i['code'] for i in issues}))[:200], bool(match_issue(issues, fi)))
    for pat in ex.get("forbidden_issues") or []:
        hit = [i["code"] for i in issues if re.search(pat, i.get("code", ""), re.I)]
        rec(fx, f"forbidden_issue /{pat}/", "absent", hit or "absent", not hit)
    if "max_block_rows" in ex:
        big = [(b["block_id"], b.get("row_count")) for b in blocks if (b.get("row_count") or 0) > ex["max_block_rows"]]
        rec(fx, f"max_block_rows<={ex['max_block_rows']}", "none above", big or "ok", not big)
    if ex.get("unique_table_names"):
        names = [b.get("suggested_table_name") for b in blocks]
        dups = sorted({n for n in names if names.count(n) > 1})
        rec(fx, "unique suggested_table_name", "no duplicates", dups or "ok", not dups)
    if "block_count" in ex and ex.get("block_count") is not None:
        rec(fx, "block_count", ex["block_count"], len(blocks), len(blocks) == ex["block_count"])
    if "block_count_min" in ex:
        rec(fx, "block_count_min", f">={ex['block_count_min']}", len(blocks), len(blocks) >= ex["block_count_min"])
    for sh_name, n_exp in (ex.get("sheet_blocks") or {}).items():
        shs = [s for s in analysis.get("sheets") or [] if s.get("name") == sh_name]
        n_obs = len(shs[0].get("blocks") or []) if shs else "sheet missing"
        rec(fx, f"sheet_blocks[{sh_name}]", n_exp, n_obs, n_obs == n_exp)
    if ex.get("convertible") is False:
        bad = [b["block_id"] for b in blocks if b.get("status") != "error"]
        rec(fx, "convertible=false: all blocks status=error", "all error",
            bad or "all error", not bad)

    for sb in ex.get("blocks") or []:
        tag = f"block[{sb['sheet']}#{sb.get('nth', 0)}]"
        b = find_block(analysis, sb["sheet"], sb.get("nth", 0), sb.get("range"))
        if b is None:
            rec(fx, f"{tag} exists", "block present", "not found", False)
            continue
        for key in ("source", "range", "header_row", "header_rows", "row_count", "status"):
            if key in sb:
                allowed = str(sb[key]).split("|") if key in ("source", "status") else [sb[key]]
                if key == "range":
                    allowed = [str(sb[key]).upper()]
                    b = dict(b, range=str(b.get("range", "")).upper())
                rec(fx, f"{tag}.{key}", sb[key], b.get(key), b.get(key) in allowed)
        if "columns" in sb:
            got = [(c["name"], c["type"]) for c in b["columns"]]
            names = [g[0] for g in got]
            want = [c["name"] for c in sb["columns"]]
            if sb.get("columns_subset"):
                ok = all(w in names for w in want)
            else:
                ok = names == want
            rec(fx, f"{tag}.columns", want, names, ok)
            if sb.get("columns_valid_names"):
                badn = [n for n in names if not re.fullmatch(r"[a-z_][a-z0-9_]*", n)]
                dup = sorted({n for n in names if names.count(n) > 1})
                rec(fx, f"{tag}.columns valid+unique", "all valid, no dups", {"invalid": badn, "dups": dup} if badn or dup else "ok",
                    not badn and not dup)
            bt = dict(got)
            for c in sb["columns"]:
                if c.get("type"):
                    rec(fx, f"{tag}.col[{c['name']}].type", c["type"], bt.get(c["name"]),
                        str(bt.get(c["name"], "")).upper() == str(c["type"]).upper())
        pool = (b.get("issues") or []) + [i for i in issues if i not in (b.get("issues") or [])]
        for si in sb.get("issues") or []:
            m = match_issue(pool, si)
            rec(fx, f"{tag}.issue {fmt_issue(si)}", "present", "present" if m else
                "missing; block codes=" + ",".join(i["code"] for i in b.get("issues") or [])[:200], bool(m))
        for r in sb.get("excluded_rows_contains") or []:
            rec(fx, f"{tag}.excluded_rows contains {r}", r, b.get("excluded_rows"),
                r in (b.get("excluded_rows") or []))


# --------------------------------------------------------------------------- delta checks
def check_delta(fx, spec_block, tag, table_fq, parts, result, ingestion_id):
    dl = spec_block.get("delta") or {}
    try:
        desc = {}
        for r in sql(f"DESCRIBE TABLE {table_fq}"):
            if not r[0] or r[0].startswith("#"):
                break
            desc[r[0]] = (r[1] or "").upper()
        missing = [c for c in LINEAGE if c not in desc]
        rec(fx, f"{tag}.lineage_columns", LINEAGE, "all present" if not missing else f"missing {missing}", not missing)
    except Exception as e:  # noqa: BLE001
        crash(fx, f"{tag} describe", e)
        return
    if "row_count" in dl:
        try:
            n = int(sql(f"SELECT count(*) FROM {table_fq}")[0][0])
            rec(fx, f"{tag}.delta.row_count", dl["row_count"], n, n == dl["row_count"])
        except Exception as e:  # noqa: BLE001
            crash(fx, f"{tag} row_count", e)
    for col, typ in (dl.get("types") or {}).items():
        rec(fx, f"{tag}.delta.type[{col}]", str(typ).upper(), desc.get(col, "missing"),
            desc.get(col) == str(typ).upper())
    for v in dl.get("values") or []:
        label = f"{tag}.delta.value[row {v['source_row']}, {v['column']}]"
        try:
            rows = sql(f"SELECT CAST({q(v['column'])} AS STRING) FROM {table_fq} WHERE `_source_row` = {int(v['source_row'])}")
            if not rows:
                rec(fx, label, v.get("equals", "NULL"), "no row with that _source_row", False)
            elif v.get("is_null"):
                rec(fx, label, "NULL", rows[0][0], rows[0][0] is None)
            else:
                rec(fx, label, v["equals"], rows[0][0], same(rows[0][0], v["equals"]))
        except Exception as e:  # noqa: BLE001
            crash(fx, label, e)
    if dl.get("comments"):
        try:
            cm = {r[0]: (r[2] or "") for r in sql(f"DESCRIBE TABLE {table_fq}") if r and r[0] and not r[0].startswith("#")}
            for col, orig in dl["comments"].items():
                rec(fx, f"{tag}.delta.comment[{col}]", f"contains {orig!r}", cm.get(col, "missing column"),
                    orig in cm.get(col, ""))
        except Exception as e:  # noqa: BLE001
            crash(fx, f"{tag} comments", e)
    for s in dl.get("sql") or []:
        label = f"{tag}.delta.sql[{s['query'][:60]}]"
        try:
            rows = sql(s["query"].replace("{table}", table_fq))
            wants = s["equals_any"] if "equals_any" in s else [s["equals"]]
            eq = lambda want: len(rows) == len(want) and all(len(a) == len(b) and all(same(x, y) for x, y in zip(a, b))  # noqa: E731
                                                             for a, b in zip(rows, want))
            rec(fx, label, wants if len(wants) > 1 else wants[0], rows, any(eq(w) for w in wants))
        except Exception as e:  # noqa: BLE001
            crash(fx, label, e)


def check_audit(fx, target, ingestion_id, results, tables_by_block):
    cat, sch = target["catalog"], target["schema"]
    for r in results:
        if r.get("status") in ("not_converted", "pending", "running"):
            continue
        tbl = tables_by_block.get(r["block_id"], "")
        try:
            n = int(sql(f"SELECT count(*) FROM {fq(cat, sch, '_ingestion_log')} WHERE ingestion_id = '{ingestion_id}' "
                        f"AND target_table LIKE '%{tbl}%'")[0][0])
            rec(fx, f"audit._ingestion_log[{tbl}]", ">=1 row", n, n >= 1)
        except Exception as e:  # noqa: BLE001
            rec(fx, f"audit._ingestion_log[{tbl}]", ">=1 row", f"query failed: {str(e)[:200]}", False)
    reported = sum(len(r.get("issues") or []) for r in results)
    try:
        n = int(sql(f"SELECT count(*) FROM {fq(cat, sch, '_ingestion_issues')} WHERE ingestion_id = '{ingestion_id}'")[0][0])
        rec(fx, "audit._ingestion_issues", f">={reported}", n, n >= reported)
    except Exception as e:  # noqa: BLE001
        rec(fx, "audit._ingestion_issues", f">={reported}", f"query failed: {str(e)[:200]}", False)


# --------------------------------------------------------------------------- one fixture
def run_fixture(api, spec_path, spec, args, out_dir):
    stem = spec_path.stem
    fx = stem
    ex = spec.get("expect") or {}
    fpath = FIXTURES_DIR / spec["fixture"]
    if not fpath.exists():
        rec(fx, "fixture file exists", str(fpath), "missing", False)
        return
    r = api.upload(fpath)
    want_http = ex.get("upload_http", 200)
    rec(fx, "upload_http", want_http, r.status_code, r.status_code == want_http)
    try:
        analysis = r.json()
    except ValueError:
        rec(fx, "upload body is JSON", "JSON", r.text[:200], False)
        return
    if r.status_code != 200:
        (out_dir / f"{stem}.analysis.json").write_text(json.dumps(analysis, indent=2, ensure_ascii=False))
        return
    if spec.get("password"):
        (out_dir / f"{stem}.locked.analysis.json").write_text(json.dumps(analysis, indent=2, ensure_ascii=False))
        locked = {k: ex[k] for k in ("needs_password", "file_issues", "format") if k in ex}
        check_analysis(fx + "", {"expect": locked}, analysis)
        wrong = api.post(f"/api/files/{analysis['file_id']}/password", {"password": "senha-errada"})
        wj = wrong.json() if wrong.headers.get("content-type", "").startswith("application/json") else {}
        rec(fx, "wrong password rejected clearly", "4xx or needs_password=true",
            f"{wrong.status_code} {str(wj)[:150]}", wrong.status_code >= 400 or bool(wj.get("needs_password")))
        r2 = api.post(f"/api/files/{analysis['file_id']}/password", {"password": spec["password"]})
        rec(fx, "password accepted http", 200, r2.status_code, r2.status_code == 200)
        analysis = r2.json()
        ex = dict({k: v for k, v in ex.items() if k not in ("needs_password", "file_issues")}, **(ex.get("after_password") or {}))
        spec = dict(spec, expect=ex)
    (out_dir / f"{stem}.analysis.json").write_text(json.dumps(analysis, indent=2, ensure_ascii=False))
    if ex.get("alternatives"):
        chosen = None
        for k, alt in enumerate(ex["alternatives"]):
            mark = len(RECORDS)
            check_analysis(fx, {"expect": alt}, analysis)
            trial = RECORDS[mark:]
            del RECORDS[mark:]
            if all(r["ok"] for r in trial):
                chosen = (k, alt, trial)
                break
        if chosen is None:
            rec(fx, "alternatives: one fully matches", f"{len(ex['alternatives'])} alternatives", "none matched", False)
            for k, alt in enumerate(ex["alternatives"]):  # keep the detail of every branch
                mark = len(RECORDS)
                check_analysis(fx, {"expect": alt}, analysis)
                for r in RECORDS[mark:]:
                    r["check"] = f"alt{k}: " + r["check"]
            return
        k, alt, trial = chosen
        rec(fx, "alternatives: one fully matches", "any", f"alternative {k}", True)
        RECORDS.extend(trial)
        ex = alt
    else:
        check_analysis(fx, spec, analysis)

    blocks_spec = ex.get("blocks") or []
    any_ingest = any(sb.get("ingest") for sb in blocks_spec)
    if args.skip_ingest or (ex.get("convertible") is False and not any_ingest):
        return
    maps, tables = build_mappings(analysis, stem, blocks_spec)
    if not any(m["include"] for m in maps):
        return
    target = {"catalog": args.target_catalog, "schema": args.target_schema}
    body = {"target": target, "mode": "overwrite",
            "files": [{"file_id": analysis["file_id"], "blocks": maps}]}
    resp, final = api.run_ingestion(body)
    if final is None:
        rec(fx, "ingestion accepted", "2xx", f"{resp.status_code} {resp.text[:200]}", False)
        return
    (out_dir / f"{stem}.ingestion.json").write_text(json.dumps(final, indent=2, ensure_ascii=False))
    rec(fx, "ingestion state", "done", final.get("state"), final.get("state") == "done")
    results = {x["block_id"]: x for x in final.get("results") or []}
    if getattr(args, "completeness", False):
        missing = [b["block_id"] for b in all_blocks(analysis) if b["block_id"] not in results]
        rec(fx, "completeness: every block has a result row", "all blocks", missing or "ok", not missing)
    iid = final["ingestion_id"]
    if ex.get("convertible") is False:
        bad = [x["block_id"] for x in results.values() if x["status"] != "not_converted"]
        rec(fx, "convertible=false: results not_converted", "all not_converted", bad or "all not_converted", not bad)
    for sb in blocks_spec:
        b = find_block(analysis, sb["sheet"], sb.get("nth", 0), sb.get("range"))
        if b is None or not sb.get("delta"):
            continue
        tag = f"block[{sb['sheet']}#{sb.get('nth', 0)}]"
        res = results.get(b["block_id"])
        dl = sb["delta"]
        if res is None:
            rec(fx, f"{tag}.result", "result present", "no result for block", False)
            continue
        if "result_status" in dl:
            rec(fx, f"{tag}.delta.result_status", dl["result_status"], res["status"],
                res["status"] in str(dl["result_status"]).split("|"))
        if res["status"] in ("converted", "converted_with_warnings"):
            # every warning/error known at analysis time (file, sheet, block) must reach the final report
            sheet_iss = [i for sh in analysis.get("sheets") or [] if sh.get("name") == b["sheet"] for i in sh.get("issues") or []]
            known = {i["code"] for i in (analysis.get("issues") or []) + sheet_iss + (b.get("issues") or [])
                     if i.get("severity") in ("warning", "error")}
            got = {i["code"] for i in res.get("issues") or []}
            known -= set(sb.get("allow_dropped_issues") or [])
            lost = sorted(known - got)
            rec(fx, f"{tag}.report keeps analysis warnings", sorted(known) or "none", "ok" if not lost else f"lost {lost}", not lost)
            if known:
                rec(fx, f"{tag}.result status reflects warnings", "converted_with_warnings", res["status"],
                    res["status"] == "converted_with_warnings")
            check_delta(fx, sb, tag, fq(target["catalog"], target["schema"], tables[b["block_id"]]),
                        None, res, iid)
    for sh_name, n_exp in (ex.get("sheet_row_total") or {}).items():
        tot = 0
        for b in all_blocks(analysis):
            res = results.get(b["block_id"])
            if b["sheet"] == sh_name and res and res["status"].startswith("converted"):
                tot += int(sql(f"SELECT count(*) FROM {fq(target['catalog'], target['schema'], tables[b['block_id']])}")[0][0])
        rec(fx, f"sheet_row_total[{sh_name}] (Delta)", n_exp, tot, tot == n_exp)
    check_audit(fx, target, iid, list(results.values()), tables)


# --------------------------------------------------------------------------- permission cases
def unique_name(base):
    return f"{base}_{int(time.time()) % 100000}"[:120]


def ingest_fixture(api, fixture, target, mode, name=None, force_block=None):
    r = api.upload(QA_DIR / "fixtures" / fixture)
    analysis = r.json()
    maps, _ = build_mappings(analysis, "perm_" + Path(fixture).stem, None, name)
    inc = [m for m in maps if m["include"]]
    for m in maps:  # keep only the first includable block to keep cases small
        m["include"] = m is (inc[0] if inc else None)
    body = {"target": target, "mode": mode, "files": [{"file_id": analysis["file_id"], "blocks": maps}]}
    return api.run_ingestion(body), [m for m in maps if m["include"]]


def err_info(resp):
    try:
        e = resp.json().get("error", {})
        return e.get("code"), e.get("message"), e.get("details")
    except Exception:  # noqa: BLE001
        return None, resp.text[:200], None


def run_perm_case(api, case, args):
    name = "perm:" + case["name"]
    t = case.get("target") or {"catalog": args.target_catalog, "schema": args.target_schema}
    typ = case.get("type") or case.get("endpoint")
    if any("<" in str(v) for v in t.values()):
        rec(name, "placeholders filled", "real target", f"placeholder left in {t}", False)
        return
    ex = case.get("expect") or {}
    if typ in ("targets_check", "create_schema", "ingestion"):
        if typ == "targets_check":
            resp = api.post("/api/targets/check", {"target": t, "tables": case.get("tables")})
        elif typ == "create_schema":
            resp = api.post("/api/targets/schema", {"target": t})
        else:
            (resp, _), _m = ingest_fixture(api, case["fixture"], t, case.get("mode", "overwrite"),
                                           unique_name("qa_perm"))
        if "http" in ex:
            rec(name, "http", ex["http"], resp.status_code, resp.status_code == ex["http"])
        code, msg, details = err_info(resp)
        if "error_code" in ex:
            rec(name, "error_code", ex["error_code"], code, code == ex["error_code"])
        body = resp.json() if resp.headers.get("content-type", "").startswith("application/json") else {}
        if "ok" in ex:
            rec(name, "ok", ex["ok"], body.get("ok"), body.get("ok") == ex["ok"])
        if "failing_check" in ex:
            checks = body.get("checks") or (details or {}).get("checks") or []
            failing = [c["name"] for c in checks if not c.get("ok")]
            rec(name, f"failing_check {ex['failing_check']}", "failed check present", failing, ex["failing_check"] in failing)
    elif typ == "fail_if_exists_twice":
        tn = unique_name("qa_perm_fie")
        (r1, f1), _ = ingest_fixture(api, case["fixture"], t, "fail_if_exists", tn)
        rec(name, "1st ingest ok", "done/converted", f1 and [x["status"] for x in f1["results"]],
            bool(f1) and all(x["status"].startswith("converted") for x in f1["results"]))
        (r2, f2), _ = ingest_fixture(api, case["fixture"], t, "fail_if_exists", tn)
        if f2 is None:
            code, msg, _d = err_info(r2)
            rec(name, "2nd ingest rejected", "4xx + message", f"{r2.status_code} {code} {msg}", 400 <= r2.status_code < 500 and bool(msg))
        else:
            res = f2["results"]
            rec(name, "2nd ingest not_converted w/ message", "not_converted + error",
                [(x["status"], x.get("error")) for x in res],
                bool(res) and all(x["status"] == "not_converted" and x.get("error") for x in res))
    elif typ == "append_mismatch":
        tn = unique_name("qa_perm_app")
        (_, f1), _ = ingest_fixture(api, case["fixture_a"], t, "overwrite", tn)
        rec(name, "setup ingest A ok", "converted", f1 and [x["status"] for x in f1["results"]],
            bool(f1) and all(x["status"].startswith("converted") for x in f1["results"]))
        (r2, f2), _ = ingest_fixture(api, case["fixture_b"], t, "append", tn)
        if f2 is None:
            code, msg, _d = err_info(r2)
            rec(name, "append rejected", "4xx + message", f"{r2.status_code} {code} {msg}", 400 <= r2.status_code < 500 and bool(msg))
        else:
            res = f2["results"]
            rec(name, "append not_converted w/ message", "not_converted + error",
                [(x["status"], x.get("error")) for x in res],
                bool(res) and all(x["status"] == "not_converted" and x.get("error") for x in res))
    elif typ == "bad_table_name":
        for raw in case["names"]:
            bad = "a" * 300 if raw == "__LONG300__" else raw
            label = f"{name}[{bad[:30]!r}]"
            before = {r[1] for r in sql(f"SHOW TABLES IN {q(t['catalog'])}.{q(t['schema'])}")}
            (resp, final), _ = ingest_fixture(api, case["fixture"], t, "overwrite", bad)
            if final is None:
                code, msg, _d = err_info(resp)
                rec(label, "4xx validation error", "4xx + message", f"{resp.status_code} {code} {msg}",
                    400 <= resp.status_code < 500 and bool(msg))
            else:
                names = [x["table"].split(".")[-1].strip("`") for x in final["results"]]
                rec(label, "sanitized or rejected", "[a-z0-9_]+ <=255 or not_converted",
                    [(n, x["status"]) for n, x in zip(names, final["results"])],
                    all(x["status"] == "not_converted" or re.fullmatch(r"[a-z0-9_]{1,255}", n)
                        for n, x in zip(names, final["results"])))
            after = {r[1] for r in sql(f"SHOW TABLES IN {q(t['catalog'])}.{q(t['schema'])}")}
            new = after - before
            rec(label, "no table dropped", "before subset of after", sorted(before - after) or "none dropped",
                before <= after)
            rec(label, "only safe new tables", "<=1 new, safe name", sorted(new),
                len(new) <= 1 and all(re.fullmatch(r"[a-z0-9_]+", n) for n in new))
    elif typ == "override_header":
        # user corrects the header row in the mapping -> preview + ingestion must honour it
        src = QA_DIR / case.get("dir", "fixtures") / case["fixture"]
        analysis = api.upload(src).json()
        maps, _ = build_mappings(analysis, "perm_" + Path(case["fixture"]).stem, None, unique_name("qa_perm_hdr"))
        m = maps[0]
        m.update(include=True, header_row=case["header_row"], header_rows=case.get("header_rows", 1))
        pv = api.post(f"/api/files/{analysis['file_id']}/blocks/{m['block_id']}/preview", m)
        pj = pv.json() if pv.ok else {}
        rec(name, "preview row_count after header override", case["rows"], f"{pv.status_code} {pj.get('row_count')}",
            pv.ok and pj.get("row_count") == case["rows"])
        names = [c["name"] for c in pj.get("columns") or []]
        rec(name, "preview column names", case.get("columns"), names, names == case.get("columns", names))
        if pv.ok:
            m["columns"] = [{k: c[k] for k in ("source_name", "name", "type", "include")} for c in pj["columns"]]
            m["excluded_rows"] = pj.get("excluded_rows") or []
        body = {"target": t, "mode": "overwrite", "files": [{"file_id": analysis["file_id"], "blocks": [m]}]}
        resp, final = api.run_ingestion(body)
        st = [x["status"] for x in (final or {}).get("results", [])]
        ok = bool(st) and st[0].startswith("converted")
        rec(name, "ingested with overridden header", "converted*", st or f"{resp.status_code} {resp.text[:150]}", ok)
        if ok:
            n = sql(f"SELECT count(*), min(_source_row) FROM {fq(t['catalog'], t['schema'], m['table_name'])}")[0]
            rec(name, "delta rows / first _source_row", [case["rows"], case["header_row"] + case.get("header_rows", 1)], n,
                int(n[0]) == case["rows"] and int(n[1]) == case["header_row"] + case.get("header_rows", 1))
    elif typ == "exclude_column_then_ingest":
        # user excludes the problematic column -> block must become convertible
        r = api.upload(QA_DIR / "fixtures" / case["fixture"])
        analysis = r.json()
        maps, _ = build_mappings(analysis, "perm_" + Path(case["fixture"]).stem, None, unique_name("qa_perm_excl"))
        m = maps[0]
        m["include"] = True
        for c in m["columns"]:
            if c["name"] == case["column"]:
                c["include"] = False
        pv = api.post(f"/api/files/{analysis['file_id']}/blocks/{m['block_id']}/preview", m)
        pj = pv.json() if pv.ok else {}
        rec(name, "preview status after excluding column", "ok|warning", f"{pv.status_code} {pj.get('status')}",
            pv.ok and pj.get("status") in ("ok", "warning"))
        body = {"target": t, "mode": "overwrite", "files": [{"file_id": analysis["file_id"], "blocks": [m]}]}
        resp, final = api.run_ingestion(body)
        st = [x["status"] for x in (final or {}).get("results", [])]
        rec(name, "ingested after excluding column", "converted*", st or f"{resp.status_code} {resp.text[:150]}",
            bool(st) and all(x.startswith("converted") for x in st))
        if st and st[0].startswith("converted"):
            tbl = fq(t["catalog"], t["schema"], m["table_name"])
            cols = [r_[0] for r_ in sql(f"DESCRIBE TABLE {tbl}") if r_[0] and not r_[0].startswith("#")]
            rec(name, "excluded column absent", f"no {case['column']}", cols, case["column"] not in cols)
            n = int(sql(f"SELECT count(*) FROM {tbl}")[0][0])
            rec(name, "row_count", case.get("rows"), n, n == case.get("rows"))
    else:
        rec(name, "known case type", "known", typ, False)


# --------------------------------------------------------------------------- reports
def write_reports(out_dir, tag):
    (out_dir / "matrix.json").write_text(json.dumps(RECORDS, indent=2, ensure_ascii=False, default=str))
    fixtures = list(dict.fromkeys(r["fixture"] for r in RECORDS))
    esc = lambda x: re.sub(r"\s+", " ", json.dumps(x, ensure_ascii=False, default=str) if not isinstance(x, str) else x).replace("|", "\\|")[:160]  # noqa: E731
    lines = [f"# QA matrix ({tag})", ""]
    summary = []
    for fx in fixtures:
        rs = [r for r in RECORDS if r["fixture"] == fx]
        ok = sum(r["ok"] for r in rs)
        pct = ok / len(rs)
        verdict = "✅" if ok == len(rs) else "⚠️" if pct >= 0.7 else "❌"
        summary.append(f"- {verdict} **{fx}**: {ok}/{len(rs)} checks OK ({pct:.0%})")
        lines += [f"## {fx}", "", f"{verdict} {ok}/{len(rs)} checks OK ({pct:.0%})", "",
                  "| Check | Esperado | Observado | OK |", "|---|---|---|---|"]
        lines += [f"| {esc(r['check'])} | {esc(r['expected'])} | {esc(r['observed'])} | {'✅' if r['ok'] else '❌'} |" for r in rs]
        lines.append("")
    total_ok = sum(r["ok"] for r in RECORDS)
    lines[2:2] = ["## Summary", "", *summary, "", f"Total: {total_ok}/{len(RECORDS)} checks OK", ""]
    (out_dir / "matrix.md").write_text("\n".join(lines))
    print(f"[report] {len(RECORDS)} checks, {total_ok} ok -> {out_dir}/matrix.md")


# --------------------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--only", help="fixture stem filter (glob or substring)")
    ap.add_argument("--no-server", action="store_true", help="do not start the backend; use --base-url")
    ap.add_argument("--base-url", default=f"http://127.0.0.1:{PORT}")
    ap.add_argument("--target-catalog", default=os.environ.get("QA_CATALOG", "main"))
    ap.add_argument("--target-schema", default="excel_ingestion_qa")
    ap.add_argument("--tag", default="after")
    ap.add_argument("--skip-ingest", action="store_true")
    ap.add_argument("--completeness", action="store_true", help="round-3 rule: results contain every block")
    ap.add_argument("--holdout", action="store_true", help="use qa/fixtures_holdout + qa/expected_holdout")
    ap.add_argument("--perm-cases", action="store_true", help="also run qa/perm_cases.yaml")
    ap.add_argument("--server-cmd", default=DEFAULT_SERVER_CMD,
                    help="backend command; {python} = qa/.venv python; run with cwd=project root")
    args = ap.parse_args()

    results_dir = QA_DIR / "results"
    out_dir = results_dir / args.tag
    out_dir.mkdir(parents=True, exist_ok=True)
    server = None
    if not args.no_server:
        server = Server(args, results_dir / f"server_{args.tag}.log")
        server.start()
    api = Api(args.base_url)
    try:
        global FIXTURES_DIR
        if args.holdout:
            FIXTURES_DIR = QA_DIR / "fixtures_holdout"
        specs = sorted((QA_DIR / ("expected_holdout" if args.holdout else "expected")).glob("*.yaml"))
        if args.only:
            specs = [s for s in specs if fnmatch.fnmatch(s.stem, args.only) or args.only.lower() in s.stem.lower()]
        print(f"[run] {len(specs)} fixture spec(s)")
        for sp in specs:
            print(f"[run] {sp.stem}")
            try:
                run_fixture(api, sp, yaml.safe_load(sp.read_text()) or {}, args, out_dir)
            except Exception as e:  # noqa: BLE001
                crash(sp.stem, "fixture run", e)
        if args.perm_cases:
            cases = (yaml.safe_load((QA_DIR / "perm_cases.yaml").read_text()) or {}).get("cases") or []
            for c in cases:
                print(f"[perm] {c['name']}")
                try:
                    run_perm_case(api, c, args)
                except Exception as e:  # noqa: BLE001
                    crash("perm:" + c["name"], "perm case", e)
    finally:
        if server and server.proc:
            m, newest = code_fingerprint()
            stale = m > server.code_mtime
            rec("_run", "backend code unchanged during run", time.strftime('%H:%M:%S', time.localtime(server.code_mtime)),
                f"{newest} {time.strftime('%H:%M:%S', time.localtime(m))}", not stale)
            if stale:
                print("[server] WARNING: backend code changed during the run -> results may mix code versions")
        write_reports(out_dir, args.tag)
        if server:
            server.stop()


if __name__ == "__main__":
    main()
