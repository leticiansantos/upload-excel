# excel-to-delta

A Databricks App that lets users upload Excel/CSV files (`.xlsx`, `.xlsm`, `.xls`, `.xlsb`, `.csv`), inspect the sheets and table blocks, map the columns, and write them as Unity Catalog Delta tables **on behalf of the user** (OBO auth).

- **Backend:** FastAPI (`backend/app`). Excel parsing in `backend/app/excel`, Databricks integration in `backend/app/databricks`.
- **Frontend:** React + Vite + `@databricks/appkit-ui` (`frontend/`). The backend serves the built `frontend/dist`.
- **QA:** an end-to-end correctness harness with synthetic fixtures (`qa/`).

See `backend/INTERFACES.md` and `backend/ISSUE_CODES.md` for internals.

<img width="1264" height="495" alt="Screenshot 2026-12-03 at 11 22 00" src="https://github.com/user-attachments/assets/fcafcb31-17dc-4e1a-8656-c8c228a67899" />

<img width="1280" height="959" alt="Screenshot 2026-12-03 at 11 21 37" src="https://github.com/user-attachments/assets/04f3b88e-f91d-426d-89b4-635a686ff428" />

<img width="1231" height="992" alt="Screenshot 2026-12-03 at 11 21 44" src="https://github.com/user-attachments/assets/3ff47fc2-cb9f-486c-8753-27cae35a730e" />


## Requirements

- Python 3.11, Node 20+, Databricks CLI (with bundle support)
- A SQL warehouse and a catalog/schema where users can create tables and a volume

## Configuration

Copy the example bundle config and fill in your values (the real file is git-ignored):

```bash
cp databricks.yml.example databricks.yml
# edit: workspace.host, warehouse_id, default_catalog
```

The bundle generates the app's `app.yaml` at deploy time, so no `app.yaml` is needed.

## Run locally

```bash
scripts/setup_local.sh             # creates backend/.venv and installs frontend deps
(cd frontend && npm run build)     # or `npm run dev` for the Vite dev server

export DATABRICKS_CONFIG_PROFILE=<your-cli-profile>
export WAREHOUSE_ID=<your-sql-warehouse-id>
export DEFAULT_CATALOG=<your-catalog>
scripts/dev.sh                     # http://127.0.0.1:8006
```

## Deploy

```bash
PROFILE=<your-cli-profile> TARGET=dev scripts/deploy.sh
```

This builds the frontend, validates and deploys the bundle, starts the app, and prints its URL and status.

## QA harness

```bash
python qa/make_fixtures.py         # regenerates qa/fixtures + qa/expected
WAREHOUSE_ID=<id> DATABRICKS_CONFIG_PROFILE=<profile> QA_CATALOG=<catalog> \
  python qa/run_matrix.py [--holdout] [--perm-cases]
```

Edit `qa/perm_cases.yaml` so the example catalogs match your workspace.
