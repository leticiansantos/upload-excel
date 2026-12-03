#!/usr/bin/env bash
# Build the frontend, validate + deploy the bundle, (re)start the app and print its status.
# Idempotent: safe to re-run. Usage: PROFILE=<cli-profile> TARGET=<bundle-target> scripts/deploy.sh
# Requires databricks.yml (copy databricks.yml.example and fill in your values).
set -euo pipefail

PROFILE="${PROFILE:-DEFAULT}"
TARGET="${TARGET:-dev}"
ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
cd "$ROOT"

[[ -f databricks.yml ]] || { echo "ERROR: databricks.yml not found. Run: cp databricks.yml.example databricks.yml and fill in your values." >&2; exit 1; }

if [[ -f package.json ]]; then
  echo "ERROR: a root package.json exists; Databricks Apps would try to run an npm build. Remove it." >&2
  exit 1
fi

echo "==> Building frontend"
if [[ "${SKIP_FRONTEND_BUILD:-0}" == "1" ]]; then
  echo "SKIP_FRONTEND_BUILD=1: using the existing frontend/dist."
elif [[ -f frontend/package.json ]]; then
  (cd frontend && npm ci && npm run build)
else
  echo "WARNING: frontend/package.json not found; skipping frontend build." >&2
fi
if [[ ! -f frontend/dist/index.html ]]; then
  echo "WARNING: frontend/dist/index.html missing; the app will not serve the UI." >&2
fi

echo "==> Validating bundle (profile=$PROFILE, target=$TARGET)"
databricks bundle validate --profile "$PROFILE" -t "$TARGET"

APP_NAME="$(databricks bundle validate --profile "$PROFILE" -t "$TARGET" -o json | python3 -c 'import json,sys; print(json.load(sys.stdin)["resources"]["apps"]["excel_to_delta"]["name"])')"
echo "App name: $APP_NAME"

echo "==> Deploying bundle"
databricks bundle deploy --profile "$PROFILE" -t "$TARGET"

echo "==> Deploying source code and starting the app"
databricks bundle run excel_to_delta --profile "$PROFILE" -t "$TARGET"

echo "==> App status"
databricks apps get "$APP_NAME" --profile "$PROFILE" -o json | python3 -c '
import json, sys
a = json.load(sys.stdin)
print("URL:            ", a.get("url"))
print("App status:     ", (a.get("app_status") or {}).get("state"), "-", (a.get("app_status") or {}).get("message"))
print("Compute status: ", (a.get("compute_status") or {}).get("state"))
print("User scopes:    ", a.get("effective_user_api_scopes") or a.get("user_api_scopes"))
'
