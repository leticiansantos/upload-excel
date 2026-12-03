#!/usr/bin/env bash
# Run the backend locally with auto-reload on port 8006 (8000 is used by another project).
set -euo pipefail

ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
cd "$ROOT"
[[ -x backend/.venv/bin/uvicorn ]] || { echo "Run scripts/setup_local.sh first." >&2; exit 1; }

# Required: WAREHOUSE_ID and DEFAULT_CATALOG. Optional: DATABRICKS_CONFIG_PROFILE (default: DEFAULT).
: "${WAREHOUSE_ID:?Set WAREHOUSE_ID to your SQL warehouse id}"
: "${DEFAULT_CATALOG:?Set DEFAULT_CATALOG to the default target catalog}"
export DATABRICKS_CONFIG_PROFILE="${DATABRICKS_CONFIG_PROFILE:-DEFAULT}"
export WAREHOUSE_ID DEFAULT_CATALOG
export DEFAULT_SCHEMA="${DEFAULT_SCHEMA:-excel_ingestion}"
export STAGING_VOLUME="${STAGING_VOLUME:-$DEFAULT_CATALOG.$DEFAULT_SCHEMA._excel_uploads}"
export MAX_FILE_MB="${MAX_FILE_MB:-50}"

exec backend/.venv/bin/uvicorn backend.app.main:app --host 127.0.0.1 --port "${PORT:-8006}" --reload --reload-dir backend
