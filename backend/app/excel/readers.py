"""Format detection and readers that turn xlsx/xlsm/xls/xlsb/csv into a common in-memory grid.

Grid conventions: rows/cols are 0-based internally; `rows[r][c]` holds the cached cell value:
str | int | float | bool | datetime | date | time | timedelta | ErrorVal | NO_CACHE | None.
`ErrorVal` = Excel error cell (#REF!, #N/A ...); `NO_CACHE` = formula present but no cached value.
"""
from __future__ import annotations

import csv
import datetime as dt
import io
import os
import re
import zipfile
from dataclasses import dataclass, field
from typing import Any, Optional

from backend.app.excel.inspector import PackageInfo, SheetPart, inspect_package, to_bounds
from backend.app.excel.issues import make_issue
from backend.app.models import Issue

LARGE_FILE_BYTES = int(os.environ.get("EXCEL_LARGE_FILE_MB", "15")) * 1024 * 1024
LARGE_FILE_CELLS = int(os.environ.get("EXCEL_LARGE_FILE_CELLS", "2000000"))

OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
ZIP_MAGIC = b"PK\x03\x04"


class ErrorVal:
    __slots__ = ("code",)
    _cache: dict[str, "ErrorVal"] = {}

    def __new__(cls, code: str) -> "ErrorVal":
        inst = cls._cache.get(code)
        if inst is None:
            inst = super().__new__(cls)
            inst.code = code
            cls._cache[code] = inst
        return inst

    def __repr__(self) -> str:
        return f"ErrorVal({self.code})"


class _NoCache:
    __slots__ = ()

    def __repr__(self) -> str:
        return "NO_CACHE"


NO_CACHE = _NoCache()


class ReaderError(Exception):
    """Raised by readers with an issue code to report (FILE_CORRUPT, UNSUPPORTED_FORMAT...)."""

    def __init__(self, code: str, detail: str = "", **ctx: Any):
        super().__init__(f"{code}: {detail}")
        self.code = code
        self.detail = detail
        self.ctx = ctx


class PasswordError(Exception):
    def __init__(self, code: str):  # FILE_ENCRYPTED | WRONG_PASSWORD
        super().__init__(code)
        self.code = code


@dataclass
class SheetGrid:
    name: str
    index: int
    state: str = "visible"
    kind: str = "worksheet"
    rows: list[list[Any]] = field(default_factory=list)
    ncols: int = 0
    merged: list[tuple[int, int, int, int]] = field(default_factory=list)
    hidden_rows: set[int] = field(default_factory=set)
    hidden_cols: set[int] = field(default_factory=set)
    formulas: dict[int, dict[int, str]] = field(default_factory=dict)  # row -> col -> formula text (0-based)
    fmt_kind: dict[int, dict[int, str]] = field(default_factory=dict)  # row -> col -> 'pct' | 'cur'
    part: Optional[SheetPart] = None
    data_validations: int = 0
    conditional_formats: int = 0

    @property
    def nrows(self) -> int:
        return len(self.rows)

    def get(self, r: int, c: int) -> Any:
        if r < 0 or r >= len(self.rows):
            return None
        row = self.rows[r]
        return row[c] if 0 <= c < len(row) else None


@dataclass
class WorkbookData:
    format: str
    sheets: list[SheetGrid]
    package: PackageInfo = field(default_factory=PackageInfo)
    date1904: bool = False
    has_formats: bool = True
    issues: list[Issue] = field(default_factory=list)
    large: bool = False
    csv_delimiter: Optional[str] = None
    csv_encoding: Optional[str] = None


# ------------------------------------------------------------------------------------------ detection
def detect_format(data: bytes, file_name: str = "") -> str:
    """Return xlsx | xlsm | xlsb | xls | ole_encrypted | csv | zip_other | unknown | empty (by content)."""
    if not data:
        return "empty"
    head = data[:8]
    if head.startswith(ZIP_MAGIC) or head.startswith(b"PK\x05\x06"):
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as zf:
                names = set(zf.namelist())
                if "xl/workbook.xml" in names:
                    ct = zf.read("[Content_Types].xml") if "[Content_Types].xml" in names else b""
                    if "xl/vbaProject.bin" in names or b"macroEnabled" in ct:
                        return "xlsm"
                    return "xlsx"
                if "xl/workbook.bin" in names:
                    return "xlsb"
                return "zip_other"
        except zipfile.BadZipFile:
            return "zip_corrupt"
        except Exception:
            return "zip_corrupt"
    if head == OLE2_MAGIC:
        try:
            import olefile

            ole = olefile.OleFileIO(io.BytesIO(data))
            streams = {"/".join(s) for s in ole.listdir()}
            ole.close()
            if "EncryptionInfo" in streams or "EncryptedPackage" in streams:
                return "ole_encrypted"
            if "Workbook" in streams or "Book" in streams:
                return "xls"
            return "ole_other"
        except Exception:
            return "xls"
    if _looks_like_text(data[:65536]):
        return "csv"
    return "unknown"


def _looks_like_text(sample: bytes) -> bool:
    if sample.startswith((b"\xff\xfe", b"\xfe\xff")):
        return True
    if b"\x00" in sample:
        return False
    if sample.startswith(b"%PDF"):
        return False
    ctrl = sum(1 for b in sample if b < 9 or 13 < b < 32)
    return ctrl <= max(1, len(sample) // 1000)


# ------------------------------------------------------------------------------------------ decryption
def decrypt(data: bytes, password: Optional[str]) -> bytes:
    """Decrypt an encrypted OLE2 Office file in memory. Raises PasswordError."""
    import msoffcrypto
    from msoffcrypto import exceptions as mexc

    office = msoffcrypto.OfficeFile(io.BytesIO(data))
    try:
        encrypted = office.is_encrypted()
    except Exception:
        encrypted = True
    if not encrypted:
        return data
    candidates = [password] if password else ["VelvetSweatshop"]  # Excel's default "read-only" password
    for pw in candidates:
        try:
            office = msoffcrypto.OfficeFile(io.BytesIO(data))
            office.load_key(password=pw)
            out = io.BytesIO()
            office.decrypt(out)
            return out.getvalue()
        except (mexc.InvalidKeyError, mexc.DecryptionError):
            continue
        except Exception:
            continue
    raise PasswordError("WRONG_PASSWORD" if password else "FILE_ENCRYPTED")


def is_encrypted_xls(data: bytes) -> bool:
    try:
        import msoffcrypto

        return bool(msoffcrypto.OfficeFile(io.BytesIO(data)).is_encrypted())
    except Exception:
        return False


# ------------------------------------------------------------------------------------------ helpers
_PCT_RE = re.compile(r"%")
_CUR_RE = re.compile(r"R\$|\$|€|£|¥|\[\$|BRL|USD|EUR|_\(|_-")
_fmt_cache: dict[str, Optional[str]] = {}


def classify_number_format(fmt: Optional[str]) -> Optional[str]:
    if not fmt or fmt == "General":
        return None
    kind = _fmt_cache.get(fmt, "?")
    if kind == "?":
        clean = re.sub(r'"[^"]*"', "", fmt)
        if _PCT_RE.search(clean):
            kind = "pct"
        elif _CUR_RE.search(fmt) or "#,##0.00" in fmt and ("(" in fmt or "*" in fmt):
            kind = "cur"
        else:
            kind = None
        _fmt_cache[fmt] = kind
    return kind


def _clean_str(v: str) -> Optional[str]:
    return v if v.strip() else None


# ------------------------------------------------------------------------------------------ xlsx reader
def read_xlsx(data: bytes, fmt: str) -> WorkbookData:
    import openpyxl
    from openpyxl.styles.numbers import BUILTIN_FORMATS, BUILTIN_FORMATS_MAX_SIZE
    from openpyxl.worksheet._reader import FORMULA_TAG, VALUE_TAG, WorkSheetParser

    try:
        zf = zipfile.ZipFile(io.BytesIO(data))
        bad = zf.testzip()
        if bad:
            raise ReaderError("FILE_CORRUPT", "Uma parte interna do arquivo está danificada.")
    except zipfile.BadZipFile as e:
        raise ReaderError("FILE_CORRUPT") from e

    pkg = inspect_package(zf)
    try:
        wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True, keep_links=False)
    except Exception as e:  # noqa: BLE001
        raise ReaderError("FILE_CORRUPT") from e

    epoch_1904 = wb.epoch != openpyxl.utils.datetime.WINDOWS_EPOCH or pkg.date1904
    cell_styles = wb._cell_styles
    number_formats = wb._number_formats
    style_kind: dict[int, Optional[str]] = {}

    def kind_for_style(sid: int) -> Optional[str]:
        k = style_kind.get(sid, "?")
        if k == "?":
            try:
                num_id = cell_styles[sid].numFmtId
                if num_id < BUILTIN_FORMATS_MAX_SIZE:
                    f = BUILTIN_FORMATS.get(num_id, "General")
                else:
                    f = number_formats[num_id - BUILTIN_FORMATS_MAX_SIZE]
            except Exception:
                f = None
            k = classify_number_format(f)
            style_kind[sid] = k
        return k

    class Parser(WorkSheetParser):
        """Single pass: cached value + formula text + style kind for every cell."""

        def __init__(self, *a: Any, **kw: Any):
            super().__init__(*a, **kw)
            self.formula_cells: dict[int, dict[int, str]] = {}

        def parse_cell(self, element):  # type: ignore[override]
            res = super().parse_cell(element)
            f = element.find(FORMULA_TAG)
            if f is not None:
                try:
                    text = self.parse_formula(element)
                    text = getattr(text, "text", None) or str(text)
                except Exception:
                    text = "=" + (f.text or "")
                self.formula_cells.setdefault(res["row"], {})[res["column"]] = text or "="
                if res["value"] is None:
                    v = element.find(VALUE_TAG)
                    if res["data_type"] == "str" or (v is not None and element.get("t") in ("str", "s")):
                        res["value"] = ""  # cached empty-string result
                    else:
                        res["value"] = NO_CACHE
            return res

    total_cells = 0
    sheets: list[SheetGrid] = []
    by_name = {ws.title: ws for ws in wb.worksheets}
    for idx, sp in enumerate(pkg.sheets):
        grid = SheetGrid(name=sp.name, index=idx, state=sp.state, kind=sp.kind, part=sp)
        sheets.append(grid)
        ws = by_name.get(sp.name)
        if sp.kind != "worksheet" or ws is None:
            continue
        try:
            src = zf.open(ws._worksheet_path)
        except KeyError:
            continue
        parser = Parser(src, ws._shared_strings, data_only=True, epoch=wb.epoch,
                        date_formats=wb._date_formats, timedelta_formats=wb._timedelta_formats)
        rows = grid.rows
        fmt_kind = grid.fmt_kind
        ncols = 0
        try:
            for row_idx, cells in parser.parse():
                r = row_idx - 1
                vals: list[Any] = []
                for cd in cells:
                    v = cd["value"]
                    if v is None:
                        continue
                    t = cd["data_type"]
                    if t == "e":
                        v = ErrorVal(str(v))
                    elif isinstance(v, str):
                        if not v.strip():
                            continue  # blank text or cached empty-string formula result
                    elif t == "n" and cd["style_id"]:
                        k = kind_for_style(cd["style_id"])
                        if k:
                            fmt_kind.setdefault(r, {})[cd["column"] - 1] = k
                    c = cd["column"] - 1
                    if c >= len(vals):
                        vals.extend([None] * (c + 1 - len(vals)))
                    vals[c] = v
                if vals:
                    if r >= len(rows):
                        rows.extend([[]] * (r + 1 - len(rows)))
                    rows[r] = vals
                    ncols = max(ncols, len(vals))
        except Exception as e:  # noqa: BLE001
            raise ReaderError("FILE_CORRUPT", f"Não foi possível ler a aba \"{sp.name}\".") from e
        finally:
            src.close()
        grid.ncols = ncols
        grid.formulas = {r - 1: {c - 1: t for c, t in cols.items()} for r, cols in parser.formula_cells.items()}
        if parser.merged_cells is not None:
            for mc in parser.merged_cells.mergeCell:
                b = to_bounds(mc.ref)
                if b and (b[0] != b[2] or b[1] != b[3]):
                    grid.merged.append(b)
        for rk, attrs in parser.row_dimensions.items():
            if str(attrs.get("hidden", "0")).lower() in ("1", "true"):
                grid.hidden_rows.add(int(rk) - 1)
        for _letter, attrs in parser.column_dimensions.items():
            if str(attrs.get("hidden", "0")).lower() in ("1", "true"):
                lo, hi = int(attrs.get("min", 0)), int(attrs.get("max", 0))
                if hi - lo < 16384:
                    grid.hidden_cols.update(range(lo - 1, min(hi, lo + 1000)))
        dv = getattr(parser, "data_validations", None)
        grid.data_validations = len(getattr(dv, "dataValidation", []) or []) if dv else 0
        grid.conditional_formats = sum(len(cf.rules) for cf in parser.formatting)
        total_cells += sum(len(r) for r in rows)
    wb.close()
    wd = WorkbookData(format=fmt, sheets=sheets, package=pkg, date1904=epoch_1904)
    _flag_large(wd, len(data), total_cells)
    return wd


def _flag_large(wd: WorkbookData, size: int, cells: int) -> None:
    if size > LARGE_FILE_BYTES or cells > LARGE_FILE_CELLS:
        wd.large = True
        wd.issues.append(make_issue("LARGE_FILE", size_mb=f"{size / 1024 / 1024:.1f}".replace(".", ","),
                                    cells=f"{cells:,}".replace(",", ".")))


# ------------------------------------------------------------------------------------------ xls reader
_XLRD_ERRORS = {0x00: "#NULL!", 0x07: "#DIV/0!", 0x0F: "#VALUE!", 0x17: "#REF!", 0x1D: "#NAME?",
                0x24: "#NUM!", 0x2A: "#N/A"}


def read_xls(data: bytes) -> WorkbookData:
    import xlrd

    try:
        try:
            book = xlrd.open_workbook(file_contents=data, formatting_info=True, on_demand=True)
            has_fmt = True
        except NotImplementedError:
            book = xlrd.open_workbook(file_contents=data, on_demand=True)
            has_fmt = False
    except Exception as e:  # noqa: BLE001
        raise ReaderError("FILE_CORRUPT") from e

    sheets: list[SheetGrid] = []
    total = 0
    for idx in range(book.nsheets):
        sh = book.sheet_by_index(idx)
        state = {0: "visible", 1: "hidden", 2: "veryHidden"}.get(getattr(sh, "visibility", 0), "visible")
        grid = SheetGrid(name=sh.name, index=idx, state=state)
        for r in range(sh.nrows):
            vals: list[Any] = []
            for c in range(sh.ncols):
                ct = sh.cell_type(r, c)
                v: Any = None
                if ct in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                    continue
                raw = sh.cell_value(r, c)
                if ct == xlrd.XL_CELL_TEXT:
                    v = _clean_str(raw)
                elif ct == xlrd.XL_CELL_NUMBER:
                    v = int(raw) if float(raw).is_integer() and abs(raw) < 2**53 else raw
                    if has_fmt:
                        try:
                            xf = book.xf_list[sh.cell_xf_index(r, c)]
                            k = classify_number_format(book.format_map[xf.format_key].format_str)
                            if k:
                                grid.fmt_kind.setdefault(r, {})[c] = k
                        except Exception:
                            pass
                elif ct == xlrd.XL_CELL_DATE:
                    try:
                        v = xlrd.xldate_as_datetime(raw, book.datemode)
                        if raw < 1:
                            v = v.time()
                    except Exception:
                        v = raw
                elif ct == xlrd.XL_CELL_BOOLEAN:
                    v = bool(raw)
                elif ct == xlrd.XL_CELL_ERROR:
                    v = ErrorVal(_XLRD_ERRORS.get(raw, "#ERRO"))
                if v is None:
                    continue
                if c >= len(vals):
                    vals.extend([None] * (c + 1 - len(vals)))
                vals[c] = v
            grid.rows.append(vals)
            grid.ncols = max(grid.ncols, len(vals))
        while grid.rows and not grid.rows[-1]:
            grid.rows.pop()
        if has_fmt:
            for rlo, rhi, clo, chi in sh.merged_cells:
                if rhi - rlo > 1 or chi - clo > 1:
                    grid.merged.append((rlo, clo, rhi - 1, chi - 1))
            for r, info in sh.rowinfo_map.items():
                if getattr(info, "hidden", 0):
                    grid.hidden_rows.add(r)
            for c, info in sh.colinfo_map.items():
                if getattr(info, "hidden", 0):
                    grid.hidden_cols.add(c)
        total += sum(len(r) for r in grid.rows)
        sheets.append(grid)
    wd = WorkbookData(format="xls", sheets=sheets, date1904=bool(book.datemode), has_formats=has_fmt)
    wd.issues.append(make_issue("XLS_LIMITED"))
    _flag_large(wd, len(data), total)
    return wd


# ------------------------------------------------------------------------------------------ xlsb reader
def read_xlsb(data: bytes) -> WorkbookData:
    import pyxlsb

    try:
        zf = zipfile.ZipFile(io.BytesIO(data))
        book = pyxlsb.Workbook(fp=zf)
    except Exception as e:  # noqa: BLE001
        raise ReaderError("FILE_CORRUPT") from e
    pkg = inspect_package(zf, sheet_targets=list(book._sheets))
    sheets: list[SheetGrid] = []
    total = 0
    for idx, name in enumerate(book.sheets):
        part = pkg.sheets[idx] if idx < len(pkg.sheets) else None
        grid = SheetGrid(name=name, index=idx, part=part, kind=part.kind if part else "worksheet")
        sheets.append(grid)
        if grid.kind != "worksheet":
            continue
        try:
            with book.get_sheet(idx + 1) as sh:
                for row in sh.rows(sparse=True):
                    vals: list[Any] = []
                    r = None
                    for cell in row:
                        r = cell.r
                        v = cell.v
                        if v is None:
                            continue
                        if isinstance(v, str):
                            v = _clean_str(v)
                            if v is None:
                                continue
                        elif isinstance(v, float) and v.is_integer() and abs(v) < 2**53:
                            v = int(v)
                        if cell.c >= len(vals):
                            vals.extend([None] * (cell.c + 1 - len(vals)))
                        vals[cell.c] = v
                    if r is not None and vals:
                        if r >= len(grid.rows):
                            grid.rows.extend([[]] * (r + 1 - len(grid.rows)))
                        grid.rows[r] = vals
                        grid.ncols = max(grid.ncols, len(vals))
        except Exception as e:  # noqa: BLE001
            raise ReaderError("FILE_CORRUPT", f"Não foi possível ler a aba \"{name}\".") from e
        total += sum(len(r) for r in grid.rows)
    wd = WorkbookData(format="xlsb", sheets=sheets, package=pkg, has_formats=False)
    wd.issues.append(make_issue("XLSB_LIMITED"))
    _flag_large(wd, len(data), total)
    return wd


# ------------------------------------------------------------------------------------------ csv reader
def decode_text(data: bytes) -> tuple[str, str]:
    if data.startswith(b"\xef\xbb\xbf"):
        return data[3:].decode("utf-8", errors="replace"), "UTF-8 (com BOM)"
    if data.startswith((b"\xff\xfe", b"\xfe\xff")):
        return data.decode("utf-16"), "UTF-16"
    try:
        return data.decode("utf-8"), "UTF-8"
    except UnicodeDecodeError:
        pass
    # Not UTF-8: Brazilian exports are almost always Windows-1252 (a superset of Latin-1 for text).
    try:
        return data.decode("cp1252"), "Windows-1252"
    except UnicodeDecodeError:
        return data.decode("latin-1"), "Latin-1"


def sniff_delimiter(text: str) -> str:
    lines = [ln for ln in text.splitlines()[:50] if ln.strip()]
    best, best_score = ",", -1.0
    for d in (";", ",", "\t", "|"):
        counts = []
        for ln in lines:
            try:
                counts.append(len(next(csv.reader([ln], delimiter=d))) - 1)
            except Exception:
                counts.append(0)
        if not counts or max(counts) == 0:
            continue
        mode = max(set(counts), key=counts.count)
        if mode == 0:
            continue
        consistency = counts.count(mode) / len(counts)
        score = consistency * 10 + min(mode, 50) / 50
        if score > best_score:
            best, best_score = d, score
    return best


def read_csv(data: bytes, sheet_name: str) -> WorkbookData:
    text, enc = decode_text(data)
    delim = sniff_delimiter(text)
    grid = SheetGrid(name=sheet_name, index=0)
    try:
        reader = csv.reader(io.StringIO(text, newline=""), delimiter=delim)
        expected_len = None
        ragged = 0
        for rec in reader:
            if any(v.strip() for v in rec):
                if expected_len is None:
                    expected_len = len(rec)
                elif len(rec) != expected_len:
                    ragged += 1
            vals = [(v if v.strip() else None) for v in rec]
            while vals and vals[-1] is None:
                vals.pop()
            grid.rows.append(vals)
            grid.ncols = max(grid.ncols, len(vals))
    except csv.Error as e:
        raise ReaderError("FILE_CORRUPT", "O CSV tem aspas ou separadores fora do padrão.") from e
    while grid.rows and not grid.rows[-1]:
        grid.rows.pop()
    wd = WorkbookData(format="csv", sheets=[grid], has_formats=False, csv_delimiter=delim, csv_encoding=enc)
    label = {"\t": "tabulação"}.get(delim, f"\"{delim}\"")
    wd.issues.append(make_issue("CSV_FORMAT_DETECTED", delimiter=label, encoding=enc))
    if ragged:
        wd.issues.append(make_issue("CSV_RAGGED_ROWS", sheet=sheet_name, affected_count=ragged))
    _flag_large(wd, len(data), sum(len(r) for r in grid.rows))
    return wd


# ------------------------------------------------------------------------------------------ entry point
EXT_FORMATS = {".xlsx": "xlsx", ".xlsm": "xlsm", ".xls": "xls", ".xlsb": "xlsb", ".csv": "csv", ".txt": "csv",
               ".xltx": "xlsx", ".xltm": "xlsm", ".tsv": "csv"}


def load_workbook_data(path: str, file_name: str, password: Optional[str]) -> WorkbookData:
    """Read any supported file. Raises ReaderError / PasswordError."""
    with open(path, "rb") as f:
        data = f.read()
    kind = detect_format(data, file_name)
    stem = os.path.splitext(os.path.basename(file_name or path))[0] or "dados"
    if kind == "empty":
        raise ReaderError("FILE_EMPTY")
    if kind in ("ole_encrypted",) or (kind == "xls" and is_encrypted_xls(data)):
        data = decrypt(data, password)
        kind = detect_format(data, file_name)
        if kind == "ole_encrypted":
            raise PasswordError("WRONG_PASSWORD" if password else "FILE_ENCRYPTED")
    if kind in ("xlsx", "xlsm"):
        return read_xlsx(data, kind)
    if kind == "xlsb":
        return read_xlsb(data)
    if kind == "xls":
        return read_xls(data)
    if kind == "csv":
        ext = os.path.splitext(file_name or path)[1].lower()
        if ext in (".xlsx", ".xlsm", ".xls", ".xlsb"):
            # text content under an Excel extension: still readable as CSV, but warn via detail
            pass
        return read_csv(data, stem)
    if kind == "zip_corrupt":
        raise ReaderError("FILE_CORRUPT", "O envio pode ter sido interrompido.")
    if kind == "zip_other":
        raise ReaderError("UNSUPPORTED_FORMAT", " (o conteúdo não é uma planilha do Excel)")
    if kind == "ole_other":
        raise ReaderError("UNSUPPORTED_FORMAT", " (é um documento do Office, mas não uma planilha)")
    if data.startswith(b"%PDF"):
        raise ReaderError("UNSUPPORTED_FORMAT", " (o conteúdo é um PDF)")
    raise ReaderError("UNSUPPORTED_FORMAT", "")


def format_hint(file_name: str) -> str:
    return EXT_FORMATS.get(os.path.splitext(file_name or "")[1].lower(), "xlsx")


def excel_date(serial: float, date1904: bool) -> dt.datetime:
    from openpyxl.utils.datetime import CALENDAR_MAC_1904, CALENDAR_WINDOWS_1900, from_excel

    return from_excel(serial, CALENDAR_MAC_1904 if date1904 else CALENDAR_WINDOWS_1900)
