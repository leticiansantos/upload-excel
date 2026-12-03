"""Build the pt-BR fixture x expected x observed x verdict table for qa/report.md from matrix.json runs.
Usage: qa/.venv/bin/python qa/build_matrix_table.py before after [holdout_before holdout_after]
"""
import json, sys, yaml
from pathlib import Path
QA = Path(__file__).resolve().parent

def load(tag):
    p = QA / "results" / tag / "matrix.json"
    return json.loads(p.read_text()) if p.exists() else []

def verdict(rs):
    if not rs:
        return "—"
    ok = sum(r["ok"] for r in rs)
    return ("✅" if ok == len(rs) else "⚠️" if ok / len(rs) >= 0.7 else "❌") + f" {ok}/{len(rs)}"

def fails(rs):
    return "; ".join(r["check"].replace("|", "/")[:90] for r in rs if not r["ok"])[:300] or "—"

def table(before, after, expdir):
    B, A = load(before), load(after)
    out = ["| Fixture | Esperado (resumo) | Antes | Depois | Falhas restantes |", "|---|---|---|---|---|"]
    for sp in sorted((QA / expdir).glob("*.yaml")):
        d = yaml.safe_load(sp.read_text())
        desc = d.get("description", "").replace("|", "/").replace("\n", " ")[:160]
        rb = [r for r in B if r["fixture"] == sp.stem]
        ra = [r for r in A if r["fixture"] == sp.stem]
        out.append(f"| `{d['fixture']}` | {desc} | {verdict(rb)} | {verdict(ra)} | {fails(ra or rb)} |")
    perm = sorted({r["fixture"] for r in B + A if r["fixture"].startswith("perm:")})
    for f in perm if expdir == "expected" else []:
        out.append(f"| `{f}` | caso de permissão/negativo | {verdict([r for r in B if r['fixture']==f])} | "
                   f"{verdict([r for r in A if r['fixture']==f])} | {fails([r for r in A if r['fixture']==f] or [r for r in B if r['fixture']==f])} |")
    return "\n".join(out)

if __name__ == "__main__":
    a = sys.argv[1:]
    print(table(a[0], a[1], "expected"))
    if len(a) >= 4:
        print()
        print(table(a[2], a[3], "expected_holdout"))
