"""Block (table) detection: Excel Tables first, then data islands; header-row and multi-row header heuristics,
total/subtotal row detection. Pure geometry over a `SheetGrid` (0-based rows/cols internally)."""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Any, Optional

from openpyxl.utils import get_column_letter

from backend.app.excel.inspector import TableDef
from backend.app.excel.issues import make_issue
from backend.app.excel.normalize import (parse_text_date, parse_text_number, sanitize_name, sanitize_table_name,
                                         strip_accents)
from backend.app.excel.readers import NO_CACHE, ErrorVal, SheetGrid
from backend.app.models import Issue

HEADER_SCAN_ROWS = 20
MAX_HEADER_ROWS = 3
TITLE_GAP_ROWS = 3
Rect = tuple[int, int, int, int]  # r1, c1, r2, c2 (0-based inclusive)


def a1(r1: int, c1: int, r2: int, c2: int) -> str:
    return f"{get_column_letter(c1 + 1)}{r1 + 1}:{get_column_letter(c2 + 1)}{r2 + 1}"


def col_letter(c: int) -> str:
    return get_column_letter(c + 1)


@dataclass
class BlockGeom:
    block_id: str
    sheet_index: int
    source: str  # excel_table | detected_island | whole_sheet
    top: int
    left: int
    bottom: int
    right: int
    header_row: int  # 0-based
    header_rows: int
    table: Optional[TableDef] = None
    data_bottom: int = -1  # last data row (tables: excludes totals rows)
    issues: list[Issue] = field(default_factory=list)  # detection issues (titles above header...)

    def __post_init__(self) -> None:
        if self.data_bottom < 0:
            self.data_bottom = self.bottom


# ------------------------------------------------------------------------------------------ occupancy
class Occupancy:
    """Cell occupancy with Excel Table/pivot masks and merged ranges treated as filled."""

    def __init__(self, grid: SheetGrid, masks: list[Rect]):
        self.g = grid
        self.masks_by_row: dict[int, list[tuple[int, int]]] = {}
        for r1, c1, r2, c2 in masks:
            for r in range(r1, r2 + 1):
                self.masks_by_row.setdefault(r, []).append((c1, c2))
        self.merge_by_row: dict[int, list[tuple[int, int]]] = {}
        for r1, c1, r2, c2 in grid.merged:
            if grid.get(r1, c1) is None:
                continue
            if any(m[0] <= r1 <= m[2] and m[1] <= c1 <= m[3] for m in masks):
                continue
            for r in range(r1, r2 + 1):
                self.merge_by_row.setdefault(r, []).append((c1, c2))

    def _masked(self, r: int, c: int) -> bool:
        return any(a <= c <= b for a, b in self.masks_by_row.get(r, ()))

    def filled(self, r: int, c: int) -> bool:
        if self._masked(r, c):
            return False
        if self.g.get(r, c) is not None:
            return True
        return any(a <= c <= b for a, b in self.merge_by_row.get(r, ()))

    def row_has(self, r: int, left: int, right: int) -> bool:
        if r >= len(self.g.rows):
            return False
        row = self.g.rows[r]
        if r not in self.masks_by_row and r not in self.merge_by_row:
            for v in row[left:right + 1]:
                if v is not None:
                    return True
            return False
        return any(self.filled(r, c) for c in range(left, right + 1))

    def col_has(self, c: int, top: int, bottom: int) -> bool:
        rows = self.g.rows
        for r in range(top, min(bottom, len(rows) - 1) + 1):
            row = rows[r]
            if r in self.masks_by_row or r in self.merge_by_row:
                if self.filled(r, c):
                    return True
            elif c < len(row) and row[c] is not None:
                return True
        return False


def _runs(flags: list[bool], offset: int) -> list[tuple[int, int]]:
    out, start = [], None
    for i, f in enumerate(flags):
        if f and start is None:
            start = i
        elif not f and start is not None:
            out.append((start + offset, i - 1 + offset))
            start = None
    if start is not None:
        out.append((start + offset, len(flags) - 1 + offset))
    return out


def xy_cut(occ: Occupancy, top: int, left: int, bottom: int, right: int, depth: int = 0) -> list[Rect]:
    row_runs = _runs([occ.row_has(r, left, right) for r in range(top, bottom + 1)], top)
    out: list[Rect] = []
    for rt, rb in row_runs:
        col_runs = _runs([occ.col_has(c, rt, rb) for c in range(left, right + 1)], left)
        for cl, cr in col_runs:
            if (rt, cl, rb, cr) == (top, left, bottom, right) or depth > 40:
                out.append((rt, cl, rb, cr))
            else:
                out.extend(xy_cut(occ, rt, cl, rb, cr, depth + 1))
    return out


# ------------------------------------------------------------------------------------------ row helpers
def _is_texty(v: Any) -> bool:
    """A 'label-like' string (not a number/date written as text)."""
    if not isinstance(v, str):
        return False
    s = v.strip()
    return bool(s) and parse_text_number(s) is None and parse_text_date(s) is None


def row_values(grid: SheetGrid, r: int, left: int, right: int) -> list[Any]:
    row = grid.rows[r] if 0 <= r < len(grid.rows) else []
    seg = row[left:right + 1]
    return seg + [None] * (right - left + 1 - len(seg))


def _row_stats(grid: SheetGrid, r: int, left: int, right: int) -> tuple[int, int]:
    vals = [v for v in row_values(grid, r, left, right) if v is not None]
    return len(vals), sum(1 for v in vals if _is_texty(v))


def _text_only_small(grid: SheetGrid, rect: Rect) -> bool:
    r1, c1, r2, c2 = rect
    cells = 0
    for r in range(r1, r2 + 1):
        vals = [v for v in row_values(grid, r, c1, c2) if v is not None]
        if len(vals) > 1 or any(not isinstance(v, str) for v in vals):
            return False
        cells += len(vals)
        if cells > 6:
            return False
    return cells > 0


def _h_merges_in_row(grid: SheetGrid, r: int, left: int, right: int) -> list[Rect]:
    return [m for m in grid.merged if m[0] == r and m[1] >= left and m[3] <= right and m[3] > m[1]]


def _is_year(v: Any) -> bool:
    if isinstance(v, bool):
        return False
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return isinstance(v, int) and 1900 <= v <= 2100


def _year_header_row(grid: SheetGrid, r: int, left: int, right: int, bottom: int) -> bool:
    """Headers made of years as numbers (2024, 2025, 2026 — optionally with text labels like "Produto").

    The row counts as header when every cell is filled, the numeric cells are distinct years, at least two of
    them exist, and the rows below do not look like years in those same columns (so a plain column of years
    as data is not mistaken for a header).
    """
    if r >= bottom:
        return False
    vals = row_values(grid, r, left, right)
    if any(v is None for v in vals):
        return False
    year_cols = [i for i, v in enumerate(vals) if _is_year(v)]
    other = [v for i, v in enumerate(vals) if i not in year_cols]
    if len(year_cols) < 2 or any(not _is_texty(v) for v in other):
        return False
    if len({int(vals[i]) for i in year_cols}) != len(year_cols):
        return False
    below = [row_values(grid, rr, left, right) for rr in range(r + 1, min(bottom, r + 20) + 1)]
    below_vals = [row[i] for row in below for i in year_cols if row[i] is not None]
    if not below_vals:
        return False
    return sum(1 for v in below_vals if _is_year(v)) < 0.5 * len(below_vals)


def detect_header(grid: SheetGrid, top: int, left: int, bottom: int, right: int) -> tuple[int, int]:
    """Return (header_row 0-based, header_rows). header_rows=0 when no header is found."""
    last = min(bottom, top + HEADER_SCAN_ROWS)
    stats = [_row_stats(grid, r, left, right) for r in range(top, last + 1)]
    width_eff = max((s[0] for s in stats), default=0)
    header = None
    for i, (filled, texty) in enumerate(stats):
        r = top + i
        if filled == 0:
            continue
        if filled == 1 and width_eff >= 2 and r < bottom:
            # single cell in a wide block -> title/note line, unless a vertical merge explains the gap
            continue
        if texty >= max(1, 0.5 * filled) and filled >= max(1, 0.5 * width_eff):
            header = r
            break
        if texty < 0.5 * filled:
            break  # reached typed data without a header
    if header is None:
        if _year_header_row(grid, top, left, right, bottom):
            return top, 1
        return top, 0
    # multi-row headers
    n = 1
    while n < MAX_HEADER_ROWS and header + n <= bottom:
        cur, nxt = header + n - 1, header + n
        f2, t2 = _row_stats(grid, nxt, left, right)
        if f2 == 0 or t2 < 0.8 * f2:
            break
        has_merge = bool(_h_merges_in_row(grid, cur, left, right))
        vertical = any(m[0] == header and m[2] >= nxt and m[1] >= left and m[3] <= right for m in grid.merged)
        gaps_filled = False
        upper = row_values(grid, cur, left, right)
        lower = row_values(grid, nxt, left, right)
        if any(u is None and lo is not None for u, lo in zip(upper, lower)) and any(u is not None for u in upper):
            after = header + n + 1
            if after <= bottom:
                f3, t3 = _row_stats(grid, after, left, right)
                gaps_filled = f3 > 0 and t3 < 0.8 * f3
        if has_merge or vertical or gaps_filled:
            n += 1
        else:
            break
    return header, n


def header_names(grid: SheetGrid, header_row: int, header_rows: int, left: int, right: int) -> list[str]:
    """Flatten (possibly multi-row/merged) headers: 'Vendas' over 'Q1' -> 'Vendas / Q1' (raw source names)."""
    width = right - left + 1
    if header_rows <= 0:
        return [""] * width
    matrix = [row_values(grid, header_row + k, left, right) for k in range(header_rows)]
    # merged ranges inside the header area: replicate the anchor value
    for r1, c1, r2, c2 in grid.merged:
        if r2 < header_row or r1 > header_row + header_rows - 1 or c2 < left or c1 > right:
            continue
        anchor = grid.get(r1, c1)
        if anchor is None:
            continue
        for r in range(max(r1, header_row), min(r2, header_row + header_rows - 1) + 1):
            for c in range(max(c1, left), min(c2, right) + 1):
                matrix[r - header_row][c - left] = anchor
    # non-merged gaps in upper rows: forward-fill from the left where a lower header exists
    for k in range(header_rows - 1):
        prev = None
        for j in range(width):
            v = matrix[k][j]
            if v is not None:
                prev = v
            elif prev is not None and any(matrix[x][j] is not None for x in range(k + 1, header_rows)):
                matrix[k][j] = prev
            else:
                prev = None if v is None and not any(matrix[x][j] is not None for x in range(k + 1, header_rows)) else prev
    out = []
    for j in range(width):
        parts: list[str] = []
        for k in range(header_rows):
            v = matrix[k][j]
            if v is None or isinstance(v, ErrorVal) or v is NO_CACHE:
                continue
            s = _header_text(v)
            if s and (not parts or parts[-1] != s):
                parts.append(s)
        out.append(" / ".join(parts))
    return out


def _header_text(v: Any) -> str:
    import datetime as dt

    if isinstance(v, dt.datetime):
        return v.date().isoformat() if (v.hour, v.minute, v.second) == (0, 0, 0) else v.isoformat(sep=" ")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return " ".join(str(v).split())


# ------------------------------------------------------------------------------------------ totals
_TOTAL_RE = re.compile(r"^(sub\s*-?\s*total|total|totais|soma|somatorio|grand total|total geral)\b", re.I)
_SUM_RE = re.compile(r"\b(SUM|SUBTOTAL|SOMA|AGGREGATE)\s*\(", re.I)
_SUM_RANGE_RE = re.compile(r"\b(?:SUM|SOMA)\(\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)\)", re.I)


def is_total_label(v: Any) -> bool:
    return isinstance(v, str) and bool(_TOTAL_RE.match(strip_accents(v.strip()).lower()))


def detect_total_rows(grid: SheetGrid, rows: list[int], left: int, right: int) -> list[int]:
    """Return 0-based sheet rows that look like total/subtotal rows."""
    out: list[int] = []
    for r in rows:
        vals = row_values(grid, r, left, right)
        texts = [v for v in vals if isinstance(v, str)][:3]
        if any(is_total_label(t) for t in texts):
            out.append(r)
    if rows and rows[-1] not in out:
        r = rows[-1]
        fcols = grid.formulas.get(r, {})
        hits = 0
        for c, text in fcols.items():
            if not left <= c <= right:
                continue
            m = _SUM_RANGE_RE.search(text or "")
            if m and m.group(1).upper() == m.group(3).upper() == col_letter(c).upper() and int(m.group(4)) < r + 1:
                hits += 1
        if hits:
            out.append(r)
    return out


# ------------------------------------------------------------------------------------------ detection
def detect_blocks(grid: SheetGrid, sheet_index: int, single_sheet_csv: bool = False) -> tuple[list[BlockGeom], list[Issue]]:
    sheet_issues: list[Issue] = []
    if not grid.rows or grid.ncols == 0:
        return [], sheet_issues
    tables = list(grid.part.tables) if grid.part else []
    pivots = list(grid.part.pivots) if grid.part else []
    masks = [t.ref for t in tables] + [p.ref for p in pivots]
    geoms: list[tuple[str, Rect, Optional[TableDef], int, int, list[Issue]]] = []

    for t in sorted(tables, key=lambda t: (t.ref[0], t.ref[1])):
        r1, c1, r2, c2 = t.ref
        hr = t.header_rows if t.header_rows in (0, 1) else 1
        issues: list[Issue] = []
        if t.totals_rows:
            issues.append(make_issue("EXCEL_TABLE_TOTALS_ROW", name=t.name,
                                     cell_range=a1(r2 - t.totals_rows + 1, c1, r2, c2)))
        geoms.append(("excel_table", (r1, c1, r2 - t.totals_rows, c2), t, r1, hr, issues))

    occ = Occupancy(grid, masks)
    islands = xy_cut(occ, 0, 0, len(grid.rows) - 1, max(grid.ncols - 1, 0))
    islands.sort()
    # titles / notes: tiny text-only islands
    data_islands = [i for i in islands if not _text_only_small(grid, i)]
    text_islands = [i for i in islands if _text_only_small(grid, i)]
    attached: dict[Rect, int] = {}
    ignored: list[Rect] = []
    has_other = bool(data_islands or tables)
    for ti in text_islands:
        below = [d for d in data_islands if 0 < d[0] - ti[2] <= TITLE_GAP_ROWS + 1
                 and d[1] <= ti[3] and ti[1] <= d[3]]
        if below:
            target = min(below, key=lambda d: d[0])
            attached[target] = min(attached.get(target, target[0]), ti[0])
        elif has_other:
            ignored.append(ti)
        else:
            data_islands.append(ti)
    if ignored:
        sheet_issues.append(make_issue("TEXT_CELLS_IGNORED", sheet=grid.name,
                                       cell_range=", ".join(a1(*i) for i in ignored[:5]),
                                       affected_count=len(ignored)))
    data_islands.sort()
    # vertical continuation: same columns, lower part has no header of its own
    merged_islands: list[Rect] = []
    for isl in data_islands:
        if merged_islands:
            prev = merged_islands[-1]
            if (prev[1], prev[3]) == (isl[1], isl[3]) and isl[0] - prev[2] <= 3 and prev[2] - prev[0] >= 1:
                f, t = _row_stats(grid, isl[0], isl[1], isl[3])
                pf, pt = _row_stats(grid, prev[0], prev[1], prev[3])
                if f and t < 0.5 * f and pf and pt >= 0.5 * pf:
                    merged_islands[-1] = (prev[0], prev[1], isl[2], prev[3])
                    continue
        merged_islands.append(isl)

    for isl in merged_islands:
        r1, c1, r2, c2 = isl
        top = attached.get(isl, r1)
        trimmed = _trim_footnotes(grid, r1, c1, r2, c2)
        if trimmed < r2:
            sheet_issues.append(make_issue("TEXT_CELLS_IGNORED", sheet=grid.name, cell_range=a1(trimmed + 1, c1, r2, c2),
                                           affected_count=r2 - trimmed))
        r2 = trimmed
        hdr, nh = detect_header(grid, r1, c1, r2, c2)
        if top < r1 and nh == 0:
            nh, hdr = 1, r1
        issues = []
        if nh == 0:
            issues.append(make_issue("HEADER_NOT_DETECTED"))
        title_rows = sum(1 for r in range(top, hdr) if occ.row_has(r, c1, c2))
        if hdr > top and title_rows:
            issues.append(make_issue("HEADER_NOT_FIRST_ROW", header_row=hdr + 1, title_rows=title_rows,
                                     cell_range=a1(top, c1, hdr - 1, c2)))
        geoms.append(("detected_island", (top, c1, r2, c2), None, hdr, nh, issues))

    result: list[BlockGeom] = []
    for n, (source, (top, c1, r2, c2), table, hdr, nh, issues) in enumerate(geoms, start=1):
        if (source == "detected_island" and len(geoms) == 1 and top == 0 and c1 == 0
                and r2 == len(grid.rows) - 1 and c2 == grid.ncols - 1 and single_sheet_csv):
            source = "whole_sheet"
        bottom = table.ref[2] if table else r2
        result.append(BlockGeom(block_id=f"{sheet_index}-{n}", sheet_index=sheet_index, source=source, top=top,
                                left=c1, bottom=bottom, right=c2, header_row=hdr, header_rows=nh, table=table,
                                data_bottom=r2, issues=issues))
    return result, sheet_issues


_FOOTNOTE_RE = re.compile(r"^(fonte|obs|observa|nota|notas|\*|elaborado|gerado|atualizado|source|note)", re.I)


def _trim_footnotes(grid: SheetGrid, r1: int, c1: int, r2: int, c2: int) -> int:
    """Drop trailing single-cell text rows that look like footnotes ('Fonte: ...')."""
    if c2 - c1 < 2:
        return r2
    while r2 > r1 + 1:
        vals = [v for v in row_values(grid, r2, c1, c2) if v is not None]
        if len(vals) == 1 and isinstance(vals[0], str) and (
            _FOOTNOTE_RE.match(strip_accents(vals[0].strip())) or len(vals[0]) > 60
        ) and not is_total_label(vals[0]):
            r2 -= 1
        else:
            break
    return r2


def suggested_names(sheet_name: str, geoms: list[BlockGeom], csv_stem: Optional[str] = None) -> dict[str, str]:
    base = sanitize_table_name(csv_stem if csv_stem else sheet_name) or "planilha"
    out = {}
    for g in geoms:
        if g.table is not None and g.table.name:
            out[g.block_id] = sanitize_table_name(g.table.name, camel=True) or base
        elif len(geoms) == 1:
            out[g.block_id] = base
        else:
            out[g.block_id] = f"{base}_{g.block_id.split('-')[1]}"
    return out
