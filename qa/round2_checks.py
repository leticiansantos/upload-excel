"""Round-2 targeted checks (not a unit test): ingestion 503 STORAGE_UNAVAILABLE path and file rehydration after restart.
Starts/stops its OWN backend on :8100 via run_matrix.Server (PID-proven). Writes qa/results/round2/checks.json.
"""
import json, os, sys, time
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent))
import run_matrix as rm

class A: pass
args = A(); args.server_cmd = rm.DEFAULT_SERVER_CMD; args.base_url = "http://127.0.0.1:8100"
args.target_catalog = os.environ.get("QA_CATALOG", "main"); args.target_schema = "excel_ingestion_qa"
out = rm.QA_DIR / "results" / "round2"; out.mkdir(parents=True, exist_ok=True)
api = rm.Api(args.base_url)
QA = {"catalog": args.target_catalog, "schema": "excel_ingestion_qa"}
log = {}

def ingest_body(analysis, target, table, mode="overwrite"):
    maps, _ = rm.build_mappings(analysis, "r2", None, table)
    maps = maps[:1]; maps[0]["include"] = True
    return {"target": target, "mode": mode, "files": [{"file_id": analysis["file_id"], "blocks": maps}]}

s1 = rm.Server(args, out / "server_r2_a.log"); s1.start()
try:
    a01 = api.upload(rm.QA_DIR / "fixtures" / "01_clean_single.xlsx").json()
    a24 = api.upload(rm.QA_DIR / "fixtures" / "24_encrypted.xlsx").json()
    a24u = api.post(f"/api/files/{a24['file_id']}/password", {"password": "Senha@123"}).json()
    log["pre_restart"] = {"01": a01["file_id"], "24": a24["file_id"], "24_unlocked_status": a24u.get("status")}
    # 503 path: broken-storage catalog with valid grants
    t0 = time.time()
    r = api.post("/api/ingestions", ingest_body(a01, {"catalog": os.environ.get("QA_BROKEN_STORAGE_CATALOG", "broken_storage_catalog"), "schema": "default"}, "qa_r2_storage_probe"))
    log["storage_ingestion"] = {"http": r.status_code, "body": r.json(), "seconds": round(time.time() - t0, 1)}
    chk = api.post("/api/targets/check", {"target": {"catalog": os.environ.get("QA_BROKEN_STORAGE_CATALOG", "broken_storage_catalog"), "schema": "default"},
                                          "tables": [{"name": "qa_r2_storage_probe", "mode": "overwrite"}]})
    log["storage_check"] = {"http": chk.status_code, "body": chk.json()}
finally:
    s1.stop()
time.sleep(2)
s2 = rm.Server(args, out / "server_r2_b.log"); s2.start()
try:
    g01 = api.get(f"/api/files/{a01['file_id']}")
    g24 = api.get(f"/api/files/{a24['file_id']}")
    log["after_restart_get"] = {"01": [g01.status_code, g01.json().get("status"), len((g01.json().get("sheets") or []))],
                                "24": [g24.status_code, g24.json().get("status"), g24.json().get("needs_password")]}
    if g01.ok:
        tn = rm.unique_name("qa_r2_rehydrated")
        resp, final = api.run_ingestion(ingest_body(g01.json(), QA, tn))
        log["after_restart_ingest_01"] = {"http": resp.status_code, "final": final and [(x["status"], x["rows_written"]) for x in final["results"]]}
        if final and final["results"][0]["status"].startswith("converted"):
            log["after_restart_delta"] = rm.sql(f"SELECT count(*), sum(quantidade), min(_source_file) FROM {rm.fq(QA['catalog'], QA['schema'], tn)}")
    if g24.ok and not g24.json().get("needs_password"):
        tn = rm.unique_name("qa_r2_rehydrated_enc")
        resp, final = api.run_ingestion(ingest_body(g24.json(), QA, tn))
        log["after_restart_ingest_24"] = {"http": resp.status_code, "final": final and [(x["status"], x["rows_written"]) for x in final["results"]]}
    elif g24.ok:
        u = api.post(f"/api/files/{a24['file_id']}/password", {"password": "Senha@123"})
        log["after_restart_24_unlock"] = [u.status_code, u.json().get("status")]
finally:
    s2.stop()
(out / "checks.json").write_text(json.dumps(log, indent=2, ensure_ascii=False, default=str))
print(json.dumps(log, indent=2, ensure_ascii=False, default=str)[:4000])
