"""Public API of the Excel analysis engine.

- analyze_file(path, file_id, file_name, password=None) -> FileAnalysis   (never raises for bad input)
- preview_block(path, file_id, file_name, password, mapping) -> Block      (KeyError for unknown block_id)
- extract_block(path, file_id, file_name, password, mapping) -> ExtractedBlock
"""
from __future__ import annotations

import logging
import os
import threading
from collections import Counter, OrderedDict
from dataclasses import dataclass, field
from typing import Any, Optional

import pandas as pd

from backend.app.excel import normalize as nz
from backend.app.excel.blocks import (
    BlockGeom,
    a1,
    col_letter,
    detect_blocks,
    detect_total_rows,
    header_names,
    row_values,
    suggested_names,
)
from backend.app.excel.issues import make_issue, worst
from backend.app.excel.readers import (
    NO_CACHE,
    ErrorVal,
    PasswordError,
    ReaderError,
    SheetGrid,
    WorkbookData,
    format_hint,
    load_workbook_data,
)
from backend.app.models import Block, BlockMapping, ColumnSpec, FileAnalysis, Issue, SheetInfo

log = logging.getLogger(__name__)
PREVIEW_ROWS = 20
CACHE_SIZE = int(os.environ.get("EXCEL_ENGINE_CACHE_SIZE", "3"))


# ------------------------------------------------------------------------------------------ cache
@dataclass
class Loaded:
    wd: Optional[WorkbookData] = None
    error_code: Optional[str] = None
    error_detail: str = ""
    geoms: dict[int, list[BlockGeom]] = field(default_factory=dict)
    sheet_issues: dict[int, list[Issue]] = field(default_factory=dict)
    names: dict[str, str] = field(default_factory=dict)
    by_id: dict[str, BlockGeom] = field(default_factory=dict)


_cache: "OrderedDict[tuple, Loaded]" = OrderedDict()
_lock = threading.Lock()
_load_locks: dict[tuple, threading.Lock] = {}


def _key(path: str, password: Optional[str]) -> tuple:
    try:
        st = os.stat(path)
        return (os.path.realpath(path), st.st_mtime_ns, st.st_size, password or "")
    except OSError:
        return (path, 0, 0, password or "")


def clear_cache() -> None:
    with _lock:
        _cache.clear()


def _load(path: str, file_name: str, password: Optional[str]) -> Loaded:
    key = _key(path, password)
    with _lock:
        if key in _cache:
            _cache.move_to_end(key)
            return _cache[key]
        klock = _load_locks.setdefault(key, threading.Lock())
    with klock:
        with _lock:
            if key in _cache:
                return _cache[key]
        loaded = _do_load(path, file_name, password)
        with _lock:
            _cache[key] = loaded
            while len(_cache) > CACHE_SIZE:
                _cache.popitem(last=False)
            _load_locks.pop(key, None)
        return loaded


def _do_load(path: str, file_name: str, password: Optional[str]) -> Loaded:
    lo = Loaded()
    try:
        wd = load_workbook_data(path, file_name, password)
    except PasswordError as e:
        lo.error_code = e.code
        return lo
    except ReaderError as e:
        log.info("cannot read %s: %s (cause: %r)", file_name, e.code, e.__cause__)
        lo.error_code, lo.error_detail = e.code, e.detail
        return lo
    except MemoryError:
        lo.error_code, lo.error_detail = "FILE_CORRUPT", "Memória insuficiente para ler o arquivo."
        return lo
    except Exception as e:  # noqa: BLE001 - never raise on bad input
        log.exception("unexpected error reading %s", file_name)
        lo.error_code, lo.error_detail = "FILE_CORRUPT", ""
        return lo
    lo.wd = wd
    used: set[str] = set()
    csv_stem = wd.sheets[0].name if wd.format == "csv" and wd.sheets else None
    for grid in wd.sheets:
        try:
            geoms, sissues = detect_blocks(grid, grid.index, single_sheet_csv=wd.format == "csv")
        except Exception:  # noqa: BLE001
            log.exception("block detection failed on sheet %s", grid.name)
            geoms, sissues = [], []
        lo.geoms[grid.index] = geoms
        lo.sheet_issues[grid.index] = sissues
        names = suggested_names(grid.name, geoms, csv_stem)
        for g in geoms:
            base = names[g.block_id]
            cand, k = base, 2
            while cand in used:
                cand = f"{base}_{k}"
                k += 1
            used.add(cand)
            lo.names[g.block_id] = cand
            lo.by_id[g.block_id] = g
    return lo


# ------------------------------------------------------------------------------------------ block building
@dataclass
class _Col:
    pos: int  # 0-based sheet column
    source_name: str
    name: str
    type: str
    include: bool
    prof: nz.ColumnProfile
    values: list[Any]  # cleaned values aligned with kept rows
    spec: Optional[ColumnSpec] = None
    issues: list[Issue] = field(default_factory=list)


@dataclass
class _Built:
    block: Block
    geom: BlockGeom
    grid: SheetGrid
    cols: list[_Col]
    rows: list[int]  # kept 0-based sheet rows
    table_name: str


def _excel_rows_text(rows: list[int], limit: int = 12) -> str:
    s = ", ".join(str(r + 1) for r in rows[:limit])
    return s + ("..." if len(rows) > limit else "")


def _cast_failures(cleaned: list[Any], fmts: list[Optional[str]], typ: str, prof: nz.ColumnProfile,
                   exact: bool) -> tuple[int, list[str], float]:
    """(values that fail the cast to `typ` and become null, up to 3 distinct examples, conformity 0..1).
    Exact up to 200k rows (or when `exact`); above that, estimated from a sample and scaled."""
    failed, examples = 0, []
    vals_to_check = cleaned if exact or len(cleaned) <= 200_000 else nz.sample(cleaned, fmts)[0]
    for v in vals_to_check:
        if v is None:
            continue
        try:
            nz.cast(v, typ, prof)
        except nz.CastError:
            failed += 1
            ex = nz.preview_text(v)
            if len(examples) < 3 and ex not in examples:
                examples.append(ex)
    nn = sum(1 for v in vals_to_check if v is not None)
    conformity = (nn - failed) / nn if nn else 1.0
    scale = len(cleaned) / len(vals_to_check) if vals_to_check else 1
    return int(round(failed * scale)), examples, conformity


def _build(lo: Loaded, geom: BlockGeom, mapping: Optional[BlockMapping], exact: bool = False) -> _Built:
    wd = lo.wd
    assert wd is not None
    grid = wd.sheets[geom.sheet_index]
    sheet = grid.name
    bid = geom.block_id
    left, right = geom.left, geom.right
    width = right - left + 1
    issues: list[Issue] = []
    table_name = mapping.table_name if mapping and mapping.table_name else lo.names.get(bid, "")

    # ---- header (detected or user override)
    header_row, header_rows = geom.header_row, geom.header_rows
    geom_issues = list(geom.issues)
    header_overridden = False
    if mapping is not None and (mapping.header_row - 1 != geom.header_row or mapping.header_rows != geom.header_rows):
        header_overridden = True
        header_row, header_rows = mapping.header_row - 1, max(0, mapping.header_rows)
        geom_issues = [i for i in geom_issues if i.code == "EXCEL_TABLE_TOTALS_ROW"]
        if not (geom.top <= header_row <= geom.data_bottom) or header_row + header_rows - 1 > geom.data_bottom:
            iss = make_issue("HEADER_ROW_OUT_OF_RANGE", header_row=mapping.header_row, block_id=bid, sheet=sheet,
                             cell_range=a1(geom.top, left, geom.data_bottom, right))
            blk = Block(block_id=bid, sheet=sheet, range=a1(geom.top, left, geom.data_bottom, right),
                        source=geom.source, header_row=mapping.header_row, header_rows=mapping.header_rows,
                        row_count=0, suggested_table_name=table_name, columns=[], preview=[], status="error",
                        issues=[iss], excluded_rows=list(mapping.excluded_rows))
            return _Built(blk, geom, grid, [], [], table_name)
        if header_row > geom.top:
            title_rows = sum(1 for r in range(geom.top, header_row) if any(
                v is not None for v in row_values(grid, r, left, right)))
            if title_rows:
                geom_issues.append(make_issue("HEADER_NOT_FIRST_ROW", header_row=header_row + 1,
                                              title_rows=title_rows, cell_range=a1(geom.top, left, header_row - 1, right)))
    for i in geom_issues:
        issues.append(i.model_copy(update={"sheet": sheet, "block_id": bid}))
    data_start = header_row + header_rows
    bottom = geom.data_bottom

    # ---- merged cells in the data area -> forward fill
    fill: dict[int, dict[int, Any]] = {}
    merged_count = 0
    merged_ranges: list[str] = []
    for r1, c1, r2, c2 in grid.merged:
        rr1, rr2, cc1, cc2 = max(r1, data_start), min(r2, bottom), max(c1, left), min(c2, right)
        if rr1 > rr2 or cc1 > cc2:
            continue
        anchor = grid.get(r1, c1)
        if anchor is None:
            continue
        n_before = merged_count
        for r in range(rr1, rr2 + 1):
            for c in range(cc1, cc2 + 1):
                if (r, c) != (r1, c1):
                    fill.setdefault(r, {})[c] = anchor
                    merged_count += 1
        if merged_count > n_before:
            merged_ranges.append(a1(r1, c1, r2, c2))

    # ---- data rows (column-wise)
    raw_cols: list[list[Any]] = [[] for _ in range(width)]
    all_rows: list[int] = []
    blank_rows = 0
    rows = grid.rows
    for r in range(data_start, min(bottom, len(rows) - 1) + 1):
        row = rows[r]
        seg = row[left:right + 1]
        if len(seg) < width:
            seg = seg + [None] * (width - len(seg))
        f = fill.get(r)
        if f:
            seg = list(seg)
            for c, v in f.items():
                seg[c - left] = v
        if all(v is None for v in seg):
            blank_rows += 1
            continue
        all_rows.append(r)
        for j in range(width):
            raw_cols[j].append(seg[j])

    # ---- totals / excluded rows
    detected_totals = detect_total_rows(grid, all_rows, left, right) if all_rows else []
    if mapping is None:
        excluded = set(detected_totals)
    else:
        excluded = {r - 1 for r in mapping.excluded_rows}
    keep_idx = [i for i, r in enumerate(all_rows) if r not in excluded]
    kept_rows = [all_rows[i] for i in keep_idx]
    pending_totals = [r for r in detected_totals if r not in excluded]
    if mapping is None and detected_totals:
        issues.append(make_issue("TOTAL_ROWS_DETECTED", sheet=sheet, block_id=bid,
                                 affected_count=len(detected_totals), rows=_excel_rows_text(detected_totals)))
    elif pending_totals:
        issues.append(make_issue("TOTAL_ROWS_DETECTED", sheet=sheet, block_id=bid,
                                 affected_count=len(pending_totals), rows=_excel_rows_text(pending_totals)))

    # ---- column names
    raw_names = header_names(grid, header_row, header_rows, left, right)
    if geom.table is not None and geom.table.columns and len(geom.table.columns) == width:
        raw_names = [n or geom.table.columns[j] for j, n in enumerate(raw_names)]
    sanitized = [nz.sanitize_name(n) for n in raw_names]
    auto_names = nz.unique_names(sanitized)
    renamed = [(raw_names[j], auto_names[j]) for j in range(width)
               if auto_names[j] != " ".join(raw_names[j].split()).lower()]

    # ---- mapping columns: by position when the count matches, else by source_name
    mcols: list[Any] = [None] * width
    if mapping is not None and mapping.columns:
        if len(mapping.columns) == width:
            mcols = list(mapping.columns)
        else:
            pool = list(mapping.columns)
            for j in range(width):
                for k, mc in enumerate(pool):
                    if mc is not None and mc.source_name == raw_names[j]:
                        mcols[j] = mc
                        pool[k] = None
                        break

    # Mapping columns built from another header (e.g. the user moved the header row, so the mapping still says
    # col_1 with source_name "") are stale: name and type come from the header actually used; only the include
    # flag is kept. source_name is not user-editable, so a mismatch always means a stale mapping.
    stale = {j for j in range(width) if mcols[j] is not None and mcols[j].source_name != raw_names[j]}

    # ---- per column
    cols: list[_Col] = []
    formula_cells = 0
    formula_cols: list[str] = []
    fmt_kind = grid.fmt_kind
    formulas = grid.formulas
    for j in range(width):
        c = left + j
        raw = raw_cols[j]
        kept = [raw[i] for i in keep_idx]
        mc = mcols[j]
        name = (mc.name if mc is not None and mc.name and j not in stale else auto_names[j])
        include = mc.include if mc is not None else True
        cissues: list[Issue] = []
        crange = a1(data_start, c, bottom, c) if data_start <= bottom else None
        # formulas / errors
        no_cache = err_n = 0
        err_codes: Counter[str] = Counter()
        cleaned: list[Any] = []
        for v in kept:
            if v is NO_CACHE:
                no_cache += 1
                cleaned.append(None)
            elif isinstance(v, ErrorVal):
                err_n += 1
                err_codes[v.code] += 1
                cleaned.append(None)
            else:
                cleaned.append(v)
        fcount = 0
        if formulas:
            for r in kept_rows:
                fr = formulas.get(r)
                if fr and c in fr:
                    fcount += 1
        if fcount - no_cache > 0:
            formula_cells += fcount - no_cache
            formula_cols.append(name)
        if no_cache:
            cissues.append(make_issue("FORMULA_NO_CACHED_VALUE", sheet=sheet, block_id=bid, column=name,
                                      cell_range=crange, affected_count=no_cache))
        if err_n:
            codes = ", ".join(f"{k}: {v}" for k, v in err_codes.most_common())
            cissues.append(make_issue("FORMULA_ERRORS", sheet=sheet, block_id=bid, column=name, cell_range=crange,
                                      affected_count=err_n, codes=codes))
        fmts = [fmt_kind.get(r, {}).get(c) for r in kept_rows] if fmt_kind else [None] * len(kept_rows)
        sample_vals, _ = nz.sample(cleaned, fmts)
        prof = nz.build_profile((v for v in sample_vals if isinstance(v, str)), wd.date1904)
        inf = nz.infer_column(cleaned, fmts, prof)
        user_type = mc.type if mc is not None and j not in stale else None
        typ = user_type or inf.type
        nonnull = sum(1 for v in cleaned if v is not None)
        nullable_pct = round(100.0 * (len(cleaned) - nonnull) / len(cleaned), 2) if cleaned else 100.0

        # conformity / cast failures
        if user_type and user_type != inf.type or exact:
            failed, examples, conformity = _cast_failures(cleaned, fmts, typ, prof, exact)
            if failed and include:
                cissues.append(make_issue("CAST_FAILED", sheet=sheet, block_id=bid, column=name, type=typ,
                                          cell_range=crange, affected_count=failed,
                                          examples=", ".join(f'"{e}"' for e in examples)))
        else:
            conformity = inf.conformity
            if typ != "STRING" and inf.conformity < 1.0:
                # count the values that the cast will really turn into nulls (not a sample estimate)
                bad, examples, _ = _cast_failures(cleaned, fmts, typ, prof, exact)
                if bad:
                    cissues.append(make_issue(
                        "MIXED_TYPES_PARTIAL", sheet=sheet, block_id=bid, column=name, type=typ, cell_range=crange,
                        conformity=nz.pct(inf.conformity), affected_count=bad,
                        examples=", ".join(f'"{e}"' for e in examples) or "-"))
            elif typ == "STRING":
                mixed = nz.mixed_detail(inf)
                if mixed:
                    detail, incompatible = mixed
                    cissues.append(make_issue("MIXED_TYPES", sheet=sheet, block_id=bid, column=name,
                                              cell_range=crange, detail=detail, affected_count=incompatible))
        if not user_type or user_type == inf.type:
            if typ in ("DATE", "TIMESTAMP") and inf.native_dates and wd.format != "csv":
                cissues.append(make_issue("DATE_SERIAL_CONVERTED", sheet=sheet, block_id=bid, column=name, type=typ,
                                          epoch=" (sistema de datas 1904)" if wd.date1904 else "",
                                          affected_count=inf.native_dates))
            if typ in ("DATE", "TIMESTAMP") and inf.text_dates:
                cissues.append(make_issue("TEXT_DATES_PARSED", sheet=sheet, block_id=bid, column=name, type=typ,
                                          example=inf.example_text_date, affected_count=inf.text_dates,
                                          date_format="dia/mês/ano" if prof.date_order == "dmy" else "mês/dia/ano"))
            if typ in ("BIGINT", "DOUBLE", "DECIMAL(38,10)") and inf.text_decimals:
                cissues.append(make_issue(
                    "NUMBER_TEXT_CONVERTED", sheet=sheet, block_id=bid, column=name, type=typ,
                    locale="brasileiro" if prof.locale == "pt" else "americano",
                    example=inf.example_text_number, affected_count=inf.text_decimals,
                    pct_note=" Percentuais viram fração (15% → 0,15)." if inf.pct_values else ""))
            if typ == "DECIMAL(38,10)" and inf.formatted:
                kinds = " e ".join({"pct": "percentual", "cur": "moeda"}[k] for k in sorted(inf.formatted))
                cissues.append(make_issue(
                    "FORMATTED_NUMBER_DECIMAL", sheet=sheet, block_id=bid, column=name, kind=kinds, type=typ,
                    affected_count=sum(inf.formatted.values()),
                    pct_note=" Percentuais ficam como fração (12,5% → 0,125)." if "pct" in inf.formatted else ""))
        spec = ColumnSpec(source_name=raw_names[j], name=name, type=typ,  # type: ignore[arg-type]
                          nullable_pct=nullable_pct, conformity_pct=round(conformity * 100, 2), include=include)
        cols.append(_Col(pos=c, source_name=raw_names[j], name=name, type=typ, include=include, prof=prof,
                         values=cleaned,
                         spec=spec, issues=cissues))

    included = [c for c in cols if c.include]
    for c in included:
        issues.extend(c.issues)

    # ---- block level issues
    if header_rows > 1:
        ex = ", ".join(c.name for c in cols if "/" in c.source_name)[:120] or ", ".join(c.name for c in cols[:3])
        issues.append(make_issue("MULTI_ROW_HEADER", sheet=sheet, block_id=bid, header_rows=header_rows, example=ex,
                                 cell_range=a1(header_row, left, header_row + header_rows - 1, right)))
    if merged_count:
        issues.append(make_issue("MERGED_CELLS", sheet=sheet, block_id=bid, affected_count=merged_count,
                                 cell_range=", ".join(merged_ranges[:10])))
    if formula_cells:
        issues.append(make_issue("FORMULAS_CACHED", sheet=sheet, block_id=bid, affected_count=formula_cells,
                                 columns=", ".join(formula_cols[:8])))
    if renamed and mapping is None:
        ex = "; ".join(f'"{a}" → {b}' if a else f"(vazio) → {b}" for a, b in renamed[:6])
        issues.append(make_issue("COLUMN_NAMES_SANITIZED", sheet=sheet, block_id=bid, affected_count=len(renamed),
                                 examples=ex))
    hr = sorted(r for r in grid.hidden_rows if data_start <= r <= bottom)
    if hr:
        issues.append(make_issue("HIDDEN_ROWS", sheet=sheet, block_id=bid, affected_count=len(hr),
                                 rows=_excel_rows_text(hr)))
    hc = sorted(c for c in grid.hidden_cols if left <= c <= right)
    if hc:
        issues.append(make_issue("HIDDEN_COLUMNS", sheet=sheet, block_id=bid, affected_count=len(hc),
                                 columns=", ".join(col_letter(c) for c in hc[:20])))
    if blank_rows and all_rows:
        issues.append(make_issue("BLANK_ROWS_SKIPPED", sheet=sheet, block_id=bid, affected_count=blank_rows))
    if not kept_rows:
        issues.append(make_issue("BLOCK_NO_DATA", sheet=sheet, block_id=bid,
                                 cell_range=a1(header_row, left, max(bottom, header_row), right)))
    elif not included:
        issues.append(make_issue("NO_COLUMNS_INCLUDED", sheet=sheet, block_id=bid))
    elif all(v is None for c in included for v in c.values):
        issues.append(make_issue("BLOCK_ONLY_ERRORS", sheet=sheet, block_id=bid,
                                 cell_range=a1(data_start, left, bottom, right)))
    seen: dict[str, int] = {}
    for c in included:
        seen[c.name] = seen.get(c.name, 0) + 1
    for n, k in seen.items():
        if k > 1:
            issues.append(make_issue("DUPLICATE_COLUMN_NAME", sheet=sheet, block_id=bid, column=n, affected_count=k))

    # ---- preview
    preview: list[list[Any]] = []
    for i in range(min(PREVIEW_ROWS, len(kept_rows))):
        out = []
        for c in cols:
            v = c.values[i]
            try:
                out.append(nz.to_json(nz.cast(v, c.type, c.prof)))
            except nz.CastError:
                out.append(None)
        preview.append(out)

    rng_top = header_row if header_rows else data_start
    rng = a1(rng_top, left, max(bottom, rng_top), right)
    for p in wd.package.orphan_pivots:  # pivot part not linked to a sheet: flag the block covering its range
        if p.ref_a1 and p.ref_a1.replace("$", "").upper() == rng:
            issues.append(make_issue("PIVOT_TABLE", name=p.name, sheet=sheet, block_id=bid, cell_range=rng,
                                     where=f'na aba "{sheet}" ({rng})',
                                     source=f" Fonte original: {p.source}." if p.source else ""))
    blk = Block(
        block_id=bid, sheet=sheet, range=rng, source=geom.source,
        header_row=header_row + 1, header_rows=header_rows, row_count=len(all_rows),
        suggested_table_name=table_name, columns=[c.spec for c in cols if c.spec is not None], preview=preview,
        status=worst(issues), issues=issues,
        excluded_rows=sorted(r + 1 for r in excluded),
    )
    return _Built(blk, geom, grid, cols, kept_rows, table_name)


# ------------------------------------------------------------------------------------------ analysis
def _error_analysis(file_id: str, file_name: str, size: int, code: str, detail: str = "") -> FileAnalysis:
    needs_pw = code in ("FILE_ENCRYPTED", "WRONG_PASSWORD")
    iss = make_issue(code, detail=detail)
    return FileAnalysis(file_id=file_id, file_name=file_name, size_bytes=size,
                        format=format_hint(file_name), status="error", sheets=[], issues=[iss],  # type: ignore[arg-type]
                        needs_password=needs_pw or None)


def _file_issues(wd: WorkbookData) -> list[Issue]:
    out: list[Issue] = []
    pkg = wd.package
    if pkg.has_vba:
        out.append(make_issue("VBA_MACROS_PRESENT"))
    if pkg.external_links:
        out.append(make_issue("EXTERNAL_LINKS", count=len(pkg.external_links),
                              targets=", ".join(pkg.external_links[:5]), affected_count=len(pkg.external_links)))
    for sp in pkg.sheets:
        for p in sp.pivots:
            out.append(make_issue("PIVOT_TABLE", name=p.name, sheet=sp.name, cell_range=p.ref_a1,
                                  where=f'na aba "{sp.name}" ({p.ref_a1}), que não foi incluída entre os blocos '
                                        'de dados',
                                  source=f" Fonte original: {p.source}." if p.source else ""))
    for p in pkg.orphan_pivots:
        out.append(make_issue("PIVOT_TABLE", name=p.name or "sem nome", cell_range=p.ref_a1 or None,
                              where=f"({p.ref_a1 or 'intervalo não identificado'}; aba não identificada)",
                              source=f" Fonte original: {p.source}." if p.source else ""))
    if pkg.power_query_parts:
        out.append(make_issue("POWER_QUERY_DATA_MODEL", parts=" e ".join(pkg.power_query_parts)))
    if pkg.data_connections:
        out.append(make_issue("DATA_CONNECTIONS", count=pkg.data_connections, affected_count=pkg.data_connections))
    if wd.date1904:
        out.append(make_issue("DATE_1904_EPOCH"))
    if len(wd.sheets) > 1:
        out.append(make_issue("MULTIPLE_SHEETS", count=len(wd.sheets), affected_count=len(wd.sheets)))
    out.extend(wd.issues)
    return out


def _sheet_issues(lo: Loaded, grid: SheetGrid, n_blocks: int) -> list[Issue]:
    out: list[Issue] = []
    s = grid.name
    if grid.state != "visible":
        out.append(make_issue("SHEET_HIDDEN", sheet=s,
                              state=("oculta (só pode ser exibida por macro/VBA)" if grid.state == "veryHidden"
                                     else "oculta")))
    if n_blocks == 0:
        out.append(make_issue("SHEET_EMPTY", sheet=s))
    elif n_blocks > 1:
        out.append(make_issue("MULTIPLE_BLOCKS", sheet=s, count=n_blocks, affected_count=n_blocks))
    sp = grid.part
    if sp is not None:
        for code, n in (("CHARTS_IGNORED", sp.charts), ("IMAGES_IGNORED", sp.images), ("SHAPES_IGNORED", sp.shapes),
                        ("COMMENTS_IGNORED", sp.comments)):
            if n:
                out.append(make_issue(code, sheet=s, affected_count=n))
    if grid.data_validations:
        out.append(make_issue("DATA_VALIDATION_IGNORED", sheet=s, affected_count=grid.data_validations))
    if grid.conditional_formats:
        out.append(make_issue("CONDITIONAL_FORMATTING_IGNORED", sheet=s, affected_count=grid.conditional_formats))
    out.extend(lo.sheet_issues.get(grid.index, []))
    return out


def analyze_file(path: str, file_id: str, file_name: str, password: Optional[str] = None) -> FileAnalysis:
    try:
        size = os.path.getsize(path)
    except OSError:
        size = 0
    lo = _load(path, file_name, password)
    if lo.wd is None:
        return _error_analysis(file_id, file_name, size, lo.error_code or "FILE_CORRUPT", lo.error_detail)
    wd = lo.wd
    file_issues = _file_issues(wd)
    sheets: list[SheetInfo] = []
    all_issues = list(file_issues)
    for grid in wd.sheets:
        blocks: list[Block] = []
        for g in lo.geoms.get(grid.index, []):
            try:
                blocks.append(_build(lo, g, None).block)
            except Exception as e:  # noqa: BLE001
                log.exception("failed to build block %s", g.block_id)
                iss = make_issue("FILE_CORRUPT", detail="Ocorreu uma falha inesperada ao analisar este bloco de dados.",
                                 sheet=grid.name, block_id=g.block_id)
                blocks.append(Block(block_id=g.block_id, sheet=grid.name, range=a1(g.top, g.left, g.bottom, g.right),
                                    source=g.source, header_row=g.header_row + 1, header_rows=g.header_rows,
                                    row_count=0, suggested_table_name=lo.names.get(g.block_id, ""), columns=[],
                                    preview=[], status="error", issues=[iss]))
        sissues = _sheet_issues(lo, grid, len(blocks))
        all_issues += sissues + [i for b in blocks for i in b.issues]
        sheets.append(SheetInfo(name=grid.name, index=grid.index, hidden=grid.state != "visible",
                                blocks=blocks, issues=sissues))
    return FileAnalysis(file_id=file_id, file_name=file_name, size_bytes=size, format=wd.format,  # type: ignore
                        status=worst(all_issues), sheets=sheets, issues=file_issues, needs_password=False)


def _geom(lo: Loaded, block_id: str) -> BlockGeom:
    if lo.wd is None:
        raise KeyError(block_id)
    return lo.by_id[block_id]


def preview_block(path: str, file_id: str, file_name: str, password: Optional[str], mapping: BlockMapping) -> Block:
    lo = _load(path, file_name, password)
    return _build(lo, _geom(lo, mapping.block_id), mapping).block


# ------------------------------------------------------------------------------------------ extraction
@dataclass
class ExtractedBlock:
    df: pd.DataFrame
    columns: list[tuple[str, str, str]]  # (name, type, source_name), without _source_row
    sheet: str
    issues: list[Issue]
    convertible: bool
    block_id: str = ""
    table_name: str = ""


def _series(values: list[Any], typ: str) -> pd.Series:
    if typ == "BIGINT":
        return pd.Series(pd.array(values, dtype="Int64"))
    if typ == "DOUBLE":
        return pd.Series([float("nan") if v is None else v for v in values], dtype="float64")
    if typ == "BOOLEAN":
        return pd.Series(pd.array(values, dtype="boolean"))
    if typ == "TIMESTAMP":
        return pd.Series(pd.to_datetime(pd.Series(values, dtype="object"), errors="coerce")).astype("datetime64[ns]")
    return pd.Series(values, dtype="object")


def extract_block(path: str, file_id: str, file_name: str, password: Optional[str],
                  mapping: BlockMapping) -> ExtractedBlock:
    lo = _load(path, file_name, password)
    built = _build(lo, _geom(lo, mapping.block_id), mapping, exact=True)
    blk = built.block
    data: dict[str, pd.Series] = {}
    out_cols: list[tuple[str, str, str]] = []
    for c in built.cols:
        if not c.include:
            continue
        vals: list[Any] = []
        for v in c.values:
            try:
                vals.append(nz.cast(v, c.type, c.prof))
            except nz.CastError:
                vals.append(None)
        if c.name in data:
            continue  # duplicate names make the block non-convertible anyway
        data[c.name] = _series(vals, c.type)
        out_cols.append((c.name, c.type, c.source_name))
    df = pd.DataFrame(data) if data else pd.DataFrame(index=range(len(built.rows)))
    df["_source_row"] = pd.Series(pd.array([r + 1 for r in built.rows], dtype="Int64"))
    convertible = blk.status != "error" and bool(built.rows) and bool(out_cols)
    return ExtractedBlock(df=df, columns=out_cols, sheet=blk.sheet, issues=blk.issues, convertible=convertible,
                          block_id=blk.block_id, table_name=built.table_name)


__all__ = ["analyze_file", "preview_block", "extract_block", "ExtractedBlock", "clear_cache"]
