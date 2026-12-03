"""Workbook package inspection (zip level, no cell parsing).

Detects VBA, external links, pivot tables (+ ranges and sources), Power Query / Data Model, data connections,
the 1904 date system, and per-sheet objects (Excel Tables, charts, images, shapes, comments).
Works for .xlsx/.xlsm and (partially) .xlsb packages.
"""
from __future__ import annotations

import posixpath
import re
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, field
from typing import Optional
from urllib.parse import unquote

from openpyxl.utils.cell import range_boundaries

REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


@dataclass
class TableDef:
    name: str
    ref: tuple[int, int, int, int]  # 0-based inclusive (r1, c1, r2, c2)
    header_rows: int = 1
    totals_rows: int = 0
    columns: list[str] = field(default_factory=list)


@dataclass
class PivotDef:
    name: str
    ref: tuple[int, int, int, int]
    ref_a1: str
    source: str = ""


@dataclass
class SheetPart:
    name: str
    part: str  # path inside the zip
    state: str = "visible"  # visible | hidden | veryHidden
    kind: str = "worksheet"  # worksheet | chartsheet | other
    tables: list[TableDef] = field(default_factory=list)
    pivots: list[PivotDef] = field(default_factory=list)
    charts: int = 0
    images: int = 0
    shapes: int = 0
    comments: int = 0
    _pivot_parts: list[str] = field(default_factory=list)


@dataclass
class PackageInfo:
    sheets: list[SheetPart] = field(default_factory=list)
    has_vba: bool = False
    external_links: list[str] = field(default_factory=list)
    power_query_parts: list[str] = field(default_factory=list)
    data_connections: int = 0
    date1904: bool = False
    orphan_pivots: list[PivotDef] = field(default_factory=list)  # pivot parts not linked to any sheet


def to_bounds(ref: str) -> Optional[tuple[int, int, int, int]]:
    """'B3:D10' -> (2, 1, 9, 3) 0-based inclusive (r1, c1, r2, c2)."""
    try:
        ref = ref.replace("$", "").split("!")[-1].strip()
        if ":" not in ref:
            ref = f"{ref}:{ref}"
        c1, r1, c2, r2 = range_boundaries(ref)
        if None in (c1, r1, c2, r2):
            return None
        return r1 - 1, c1 - 1, r2 - 1, c2 - 1
    except Exception:
        return None


def _xml(zf: zipfile.ZipFile, name: str) -> Optional[ET.Element]:
    try:
        return ET.fromstring(zf.read(name))
    except Exception:
        return None


def _rels(zf: zipfile.ZipFile, part: str, names: set[str]) -> list[tuple[str, str, str]]:
    """Return [(rId, type_suffix, resolved_target)] for a part's relationships."""
    d, b = posixpath.split(part)
    rels_name = posixpath.join(d, "_rels", b + ".rels")
    if rels_name not in names:
        return []
    root = _xml(zf, rels_name)
    if root is None:
        return []
    out = []
    for rel in root.iter():
        if not rel.tag.endswith("Relationship"):
            continue
        target = rel.get("Target", "")
        rtype = rel.get("Type", "").rsplit("/", 1)[-1]
        if rel.get("TargetMode") == "External":
            resolved = target
        elif target.startswith("/"):
            resolved = target.lstrip("/")
        else:
            resolved = posixpath.normpath(posixpath.join(d, target))
        out.append((rel.get("Id", ""), rtype, resolved))
    return out


def _count(zf: zipfile.ZipFile, name: str, pattern: bytes) -> int:
    try:
        return len(re.findall(pattern, zf.read(name)))
    except Exception:
        return 0


def _parse_table(zf: zipfile.ZipFile, name: str) -> Optional[TableDef]:
    root = _xml(zf, name)
    if root is None:
        return None
    bounds = to_bounds(root.get("ref", ""))
    if bounds is None:
        return None
    cols = [c.get("name", "") for c in root.iter() if c.tag.endswith("}tableColumn")]
    return TableDef(
        name=root.get("displayName") or root.get("name") or "",
        ref=bounds,
        header_rows=int(root.get("headerRowCount", "1") or 1),
        totals_rows=int(root.get("totalsRowCount", "0") or 0),
        columns=cols,
    )


def _parse_pivot(zf: zipfile.ZipFile, name: str, names: set[str]) -> Optional[PivotDef]:
    root = _xml(zf, name)
    if root is None:
        return None
    loc = next((e for e in root.iter() if e.tag.endswith("}location")), None)
    ref = loc.get("ref", "") if loc is not None else ""
    bounds = to_bounds(ref) if ref else None
    if bounds is None:
        return None
    source = ""
    for _rid, rtype, target in _rels(zf, name, names):
        if rtype == "pivotCacheDefinition":
            croot = _xml(zf, target)
            if croot is None:
                continue
            ws = next((e for e in croot.iter() if e.tag.endswith("}worksheetSource")), None)
            if ws is not None:
                if ws.get("sheet"):
                    source = f"{ws.get('sheet')}!{ws.get('ref', '')}"
                else:
                    source = ws.get("name", "")
    return PivotDef(name=root.get("name", ""), ref=bounds, ref_a1=ref, source=source)


def _link_label(target: str) -> str:
    """'file:///C:/Financeiro/Orcamento%202026.xlsx' -> 'C:/Financeiro/Orcamento 2026.xlsx' (user-facing)."""
    t = unquote(target)
    return re.sub(r"^file:/*", "", t, flags=re.I) or t


def inspect_package(zf: zipfile.ZipFile, sheet_targets: Optional[list[tuple[str, str]]] = None) -> PackageInfo:
    """Inspect an OOXML package. `sheet_targets` [(name, part)] is required for .xlsb (binary workbook)."""
    names = set(zf.namelist())
    info = PackageInfo()
    info.has_vba = any(n.lower().endswith("vbaproject.bin") for n in names)

    # --- workbook: sheets, states, 1904
    wb_part = "xl/workbook.xml" if "xl/workbook.xml" in names else "xl/workbook.bin"
    wb_rels = {rid: (rtype, target) for rid, rtype, target in _rels(zf, wb_part, names)}
    sheet_list: list[SheetPart] = []
    if wb_part.endswith(".xml"):
        root = _xml(zf, wb_part)
        if root is not None:
            pr = next((e for e in root.iter() if e.tag.endswith("}workbookPr")), None)
            if pr is not None and pr.get("date1904", "0").lower() in ("1", "true"):
                info.date1904 = True
            for sh in root.iter():
                if not sh.tag.endswith("}sheet"):
                    continue
                rid = sh.get(f"{{{REL_NS}}}id") or ""
                rtype, target = wb_rels.get(rid, ("", ""))
                kind = "worksheet" if rtype == "worksheet" else ("chartsheet" if rtype == "chartsheet" else "other")
                sheet_list.append(SheetPart(name=sh.get("name", ""), part=target,
                                            state=sh.get("state", "visible") or "visible", kind=kind))
    elif sheet_targets:
        for name, target in sheet_targets:
            part = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join("xl", target))
            kind = "chartsheet" if "chartsheet" in part else "worksheet"
            sheet_list.append(SheetPart(name=name, part=part, kind=kind))

    # --- per sheet relationships
    for sp in sheet_list:
        if sp.kind == "chartsheet":
            sp.charts = 1
        legacy_comments = threaded = 0
        for _rid, rtype, target in _rels(zf, sp.part, names):
            if rtype == "table" and target in names:
                t = _parse_table(zf, target)
                if t:
                    sp.tables.append(t)
            elif rtype == "pivotTable" and target in names:
                sp._pivot_parts.append(target)
                p = _parse_pivot(zf, target, names)
                if p:
                    sp.pivots.append(p)
            elif rtype == "drawing" and target in names:
                for _r, dtype, _t in _rels(zf, target, names):
                    if dtype == "chart":
                        sp.charts += 1
                    elif dtype == "image":
                        sp.images += 1
                sp.shapes += _count(zf, target, rb"<(?:\w+:)?sp[ >]")
            elif rtype == "comments" and target in names:
                legacy_comments += _count(zf, target, rb"<(?:\w+:)?comment[ >]")
            elif rtype == "threadedComment" and target in names:
                threaded += _count(zf, target, rb"<(?:\w+:)?threadedComment[ >]")
        sp.comments = legacy_comments or threaded
    info.sheets = sheet_list
    linked = {p for sp in sheet_list for p in sp._pivot_parts} if sheet_list else set()
    for n in sorted(names):
        if n.startswith("xl/pivotTables/") and n.endswith(".xml") and "/_rels/" not in n and n not in linked:
            info.orphan_pivots.append(_parse_pivot(zf, n, names) or PivotDef(name="", ref=(0, 0, 0, 0),
                                                                             ref_a1=""))

    # --- external links
    for n in sorted(names):
        if n.startswith("xl/externalLinks/") and (n.endswith(".xml") or n.endswith(".bin")) and "/_rels/" not in n:
            targets = [t for _r, rtype, t in _rels(zf, n, names) if rtype in ("externalLinkPath", "xlExternalLinkPath")]
            info.external_links.append(_link_label(targets[0]) if targets else "origem não identificada")

    # --- power query / data model / connections
    pq: list[str] = []
    if any(n.startswith("xl/model/") for n in names):
        pq.append("o Modelo de Dados (Power Pivot)")
    mashup_utf16 = "DataMashup".encode("utf-16-le")
    for n in sorted(names):
        if n.startswith("customXml/item") and n.endswith(".xml"):
            try:
                with zf.open(n) as f:
                    head = f.read(4096)
            except Exception:
                continue
            if b"DataMashup" in head or mashup_utf16 in head:
                pq.append("o Power Query")
                break
    if "xl/connections.xml" in names:
        root = _xml(zf, "xl/connections.xml")
        if root is not None:
            pq_conn = 0
            for c in root.iter():
                if not c.tag.endswith("}connection"):
                    continue
                db = next((e for e in c.iter() if e.tag.endswith("}dbPr")), None)
                conn_str = (db.get("connection", "") if db is not None else "") or ""
                if "Microsoft.Mashup" in conn_str or (c.get("name", "").startswith("Query - ")):
                    pq_conn += 1
                elif c.get("type") != "100" and "ThisWorkbookDataModel" not in c.get("name", ""):
                    info.data_connections += 1
            if pq_conn and not any(p.startswith("o Power Query") for p in pq):
                pq.append(f"o Power Query ({pq_conn} consulta(s))")
    info.power_query_parts = pq
    return info
