"""Triage CLI: python -m backend.app.excel.inspect <file> [--password X] [--json] [--preview N]"""
from __future__ import annotations

import argparse
import json
import os
import sys
import time

from backend.app.excel.engine import analyze_file
from backend.app.models import FileAnalysis, Issue

ICON = {"info": "ℹ", "warning": "⚠", "error": "✖", "ok": "✔"}


def _issue_line(i: Issue, indent: str) -> str:
    extra = []
    if i.column:
        extra.append(f"col={i.column}")
    if i.cell_range:
        extra.append(f"range={i.cell_range}")
    if i.affected_count is not None:
        extra.append(f"n={i.affected_count}")
    tail = f" [{', '.join(extra)}]" if extra else ""
    return f"{indent}{ICON[i.severity]} {i.code}{tail}: {i.message}"


def render(fa: FileAnalysis, preview_rows: int = 3) -> str:
    out = [f"{ICON[fa.status]} {fa.file_name}  ({fa.format}, {fa.size_bytes:,} bytes)  status={fa.status}"
           + ("  needs_password" if fa.needs_password else "")]
    for i in fa.issues:
        out.append(_issue_line(i, "  "))
    for sh in fa.sheets:
        out.append(f"  ├─ Aba [{sh.index}] \"{sh.name}\"" + ("  (oculta)" if sh.hidden else "")
                   + f"  blocos={len(sh.blocks)}")
        for i in sh.issues:
            out.append(_issue_line(i, "  │    "))
        for b in sh.blocks:
            out.append(f"  │  ├─ {ICON[b.status]} bloco {b.block_id}  {b.range}  source={b.source}  "
                       f"header_row={b.header_row} header_rows={b.header_rows}  rows={b.row_count}  "
                       f"tabela={b.suggested_table_name}" + (f"  excluded_rows={b.excluded_rows}" if b.excluded_rows else ""))
            for c in b.columns:
                flag = "" if c.include else "  (excluída)"
                out.append(f"  │  │    • {c.name:<28} {c.type:<15} conf={c.conformity_pct:>6.2f}%  "
                           f"nulos={c.nullable_pct:>6.2f}%  ← \"{c.source_name}\"{flag}")
            for i in b.issues:
                out.append(_issue_line(i, "  │  │    "))
            for row in b.preview[:preview_rows]:
                out.append("  │  │    » " + json.dumps(row, ensure_ascii=False)[:200])
    return "\n".join(out)


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Analisa um arquivo Excel/CSV e mostra abas, blocos, tipos e issues.")
    ap.add_argument("file")
    ap.add_argument("--password", default=None)
    ap.add_argument("--json", action="store_true", help="imprime o FileAnalysis em JSON")
    ap.add_argument("--preview", type=int, default=3, help="linhas de prévia por bloco (modo texto)")
    args = ap.parse_args(argv)
    if not os.path.exists(args.file):
        print(f"Arquivo não encontrado: {args.file}", file=sys.stderr)
        return 2
    t0 = time.time()
    fa = analyze_file(args.file, file_id="cli", file_name=os.path.basename(args.file), password=args.password)
    if args.json:
        print(json.dumps(fa.model_dump(mode="json"), ensure_ascii=False, indent=2))
    else:
        print(render(fa, args.preview))
        print(f"  ({time.time() - t0:.2f}s)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
