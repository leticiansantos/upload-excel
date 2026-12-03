"""Column-name sanitization, per-column type inference (with conformity %) and value casting."""
from __future__ import annotations

import datetime as dt
import math
import re
import unicodedata
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from typing import Any, Iterable, Optional

from backend.app.excel.readers import NO_CACHE, ErrorVal, excel_date

DOMINANT_THRESHOLD = 0.95
MIXED_REPORT_THRESHOLD = 0.5
SAMPLE_SIZE = 50_000
DEC_QUANT = Decimal("1e-10")
INT64_MIN, INT64_MAX = -(2**63), 2**63 - 1

# ------------------------------------------------------------------------------------------ names
_CAMEL1 = re.compile(r"([a-z0-9])([A-Z])")
_CAMEL2 = re.compile(r"([A-Z]+)([A-Z][a-z])")


def strip_accents(s: str) -> str:
    s = s.replace("ß", "ss").replace("æ", "ae").replace("ø", "o").replace("Æ", "AE").replace("Ø", "O")
    return "".join(ch for ch in unicodedata.normalize("NFKD", s) if not unicodedata.combining(ch))


def sanitize_name(raw: Any, camel: bool = False, digit_prefix: str = "c_") -> str:
    """'Preço Unitário' -> 'preco_unitario'. Returns '' when nothing usable is left.

    A name starting with a digit gets `digit_prefix` ('c_' for columns, 't_' for tables)."""
    s = "" if raw is None else str(raw)
    s = strip_accents(s.strip())
    if camel:
        s = _CAMEL2.sub(r"\1_\2", _CAMEL1.sub(r"\1_\2", s))
    s = s.lower().replace("%", " pct ").replace("#", " num ").replace("&", " e ")
    s = re.sub(r"[^a-z0-9]+", "_", s).strip("_")
    s = re.sub(r"_+", "_", s)
    if s and s[0].isdigit():
        s = digit_prefix + s
    return s[:255].rstrip("_")


def sanitize_table_name(raw: Any, camel: bool = False) -> str:
    """Table name variant of `sanitize_name`: '2024' -> 't_2024'."""
    return sanitize_name(raw, camel=camel, digit_prefix="t_")


def unique_names(names: list[str], fallback_prefix: str = "col") -> list[str]:
    """Fill empties with col_<n> (1-based position) and dedupe with _2, _3..."""
    out: list[str] = []
    seen: set[str] = set()
    for i, n in enumerate(names, start=1):
        base = n or f"{fallback_prefix}_{i}"
        cand, k = base, 2
        while cand in seen:
            suffix = f"_{k}"
            cand = base[: 255 - len(suffix)] + suffix
            k += 1
        seen.add(cand)
        out.append(cand)
    return out


# ------------------------------------------------------------------------------------------ text parsing
BOOL_TRUE = {"true", "verdadeiro", "sim", "s", "yes", "y", "v"}
BOOL_FALSE = {"false", "falso", "nao", "não", "n", "no"}
_CUR_PREFIX = re.compile(r"^(R\$|US\$|U\$|\$|€|£|BRL|USD|EUR)\s*", re.I)
_PT_ONLY = [re.compile(r"^\d+,\d{1,2}$"), re.compile(r"^\d+,\d{4,}$"), re.compile(r"^\d{1,3}(\.\d{3})+,\d+$"),
            re.compile(r"^\d{1,3}(\.\d{3}){2,}$")]
_EN_ONLY = [re.compile(r"^\d+\.\d{1,2}$"), re.compile(r"^\d+\.\d{4,}$"), re.compile(r"^\d{1,3}(,\d{3})+\.\d+$"),
            re.compile(r"^\d{1,3}(,\d{3}){2,}$")]
_PT_NUM = re.compile(r"^(\d{1,3}(\.\d{3})+|\d+)(,\d+)?$")
_EN_NUM = re.compile(r"^(\d{1,3}(,\d{3})+|\d+)(\.\d+)?$")
_SCI = re.compile(r"^\d+(\.\d+)?[eE][+-]?\d+$")
_DMY = re.compile(r"^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$")
_ISO = re.compile(r"^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2})(?::(\d{2})(?:\.(\d{1,6}))?)?)?Z?$")


@dataclass
class ParsedNumber:
    value: Decimal
    decimalish: bool  # has fraction digits / currency / percent -> DECIMAL
    pct: bool = False
    cur: bool = False


def _split_number(s: str) -> Optional[tuple[str, bool, bool, bool]]:
    """Strip sign/currency/percent. Returns (digits, negative, currency, percent)."""
    t = s.strip().replace(" ", " ")
    if not t or len(t) > 40:
        return None
    neg = cur = pct = False
    if t.startswith("(") and t.endswith(")"):
        neg, t = True, t[1:-1].strip()
    if t[:1] and t[0] in "-+":
        neg, t = t[0] == "-", t[1:].strip()
    m = _CUR_PREFIX.match(t)
    if m:
        cur, t = True, t[m.end():]
        if t[:1] and t[0] in "-+":
            neg, t = neg or t[0] == "-", t[1:].strip()
    if not t:
        return None
    if t.endswith("%"):
        pct, t = True, t[:-1].strip()
    if t.endswith("-") and not neg:
        neg, t = True, t[:-1].strip()
    t = t.replace(" ", "")
    if not t or not t[0].isdigit() or not t[-1].isdigit():
        return None
    return t, neg, cur, pct


def number_locale_votes(s: str) -> tuple[int, int]:
    sp = _split_number(s)
    if not sp:
        return 0, 0
    t = sp[0]
    return int(any(p.match(t) for p in _PT_ONLY)), int(any(p.match(t) for p in _EN_ONLY))


def parse_text_number(s: str, locale: str = "pt") -> Optional[ParsedNumber]:
    sp = _split_number(s)
    if not sp:
        return None
    t, neg, cur, pct = sp
    if t.isdigit():
        if not (cur or pct) and ((len(t) > 1 and t[0] == "0") or len(t) > 15):
            return None  # codes with leading zeros / long identifiers stay text
        val = Decimal(t)
        frac = False
    elif _SCI.match(t):
        try:
            val = Decimal(t)
        except InvalidOperation:
            return None
        frac = True
    else:
        rx = _PT_NUM if locale == "pt" else _EN_NUM
        m = rx.match(t)
        if not m:
            return None
        if locale == "pt":
            norm = t.replace(".", "").replace(",", ".")
        else:
            norm = t.replace(",", "")
        try:
            val = Decimal(norm)
        except InvalidOperation:
            return None
        frac = m.group(len(m.groups())) is not None
        if not frac and m.group(1).startswith("0") and len(m.group(1)) > 1:
            return None
    if neg:
        val = -val
    if pct:
        val = val / 100
    return ParsedNumber(val, frac or cur or pct, pct, cur)


def parse_text_date(s: str, order: str = "dmy") -> Optional[dt.datetime]:
    t = s.strip()
    if len(t) < 8 or len(t) > 32:
        return None
    m = _ISO.match(t)
    try:
        if m:
            y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
            hh, mi, ss = int(m.group(4) or 0), int(m.group(5) or 0), int(m.group(6) or 0)
            us = int((m.group(7) or "0").ljust(6, "0"))
            return dt.datetime(y, mo, d, hh, mi, ss, us)
        m = _DMY.match(t)
        if m:
            a, b, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
            d, mo = (a, b) if order == "dmy" else (b, a)
            hh, mi, ss = int(m.group(4) or 0), int(m.group(5) or 0), int(m.group(6) or 0)
            return dt.datetime(y, mo, d, hh, mi, ss)
    except ValueError:
        return None
    return None


def parse_bool(s: str) -> Optional[bool]:
    t = s.strip().lower()
    if t in BOOL_TRUE:
        return True
    if t in BOOL_FALSE:
        return False
    return None


# ------------------------------------------------------------------------------------------ inference
@dataclass
class ColumnProfile:
    locale: str = "pt"
    date_order: str = "dmy"
    date1904: bool = False


@dataclass
class Inference:
    type: str
    conformity: float  # 0..1 over non-null sample values
    nonnull: int
    total: int
    counts: dict[str, int] = field(default_factory=dict)
    text_numbers: int = 0
    text_decimals: int = 0  # decimal/currency/percent/thousands-separated text
    text_dates: int = 0
    native_dates: int = 0
    formatted: dict[str, int] = field(default_factory=dict)  # pct/cur formatted numeric cells
    pct_values: int = 0
    nonconforming_examples: list[str] = field(default_factory=list)
    example_text_number: str = ""
    example_text_date: str = ""


def _is_midnight(v: dt.datetime) -> bool:
    return v.hour == 0 and v.minute == 0 and v.second == 0 and v.microsecond == 0


def classify(v: Any, fmt_kind: Optional[str], prof: ColumnProfile) -> str:
    """Kind of one non-null value: bool|int|float|dec|date|ts|time|str (+ 'tnum'/'tdec'/'tdate'/'tts' for text)."""
    if isinstance(v, bool):
        return "bool"
    if isinstance(v, int):
        return "dec" if fmt_kind else "int"
    if isinstance(v, float):
        if fmt_kind:
            return "dec"
        return "int" if v.is_integer() and abs(v) < 2**63 else "float"
    if isinstance(v, dt.datetime):
        return "date" if _is_midnight(v) else "ts"
    if isinstance(v, dt.date):
        return "date"
    if isinstance(v, (dt.time, dt.timedelta)):
        return "time"
    if isinstance(v, Decimal):
        return "dec"
    if isinstance(v, str):
        if parse_bool(v) is not None:
            return "bool"
        n = parse_text_number(v, prof.locale)
        if n is not None:
            return "tdec" if n.decimalish else "tnum"
        d = parse_text_date(v, prof.date_order)
        if d is not None:
            return "tdate" if _is_midnight(d) else "tts"
        return "str"
    return "str"


def build_profile(values: Iterable[Any], date1904: bool) -> ColumnProfile:
    pt = en = 0
    dmy_votes = mdy_votes = 0
    for v in values:
        if isinstance(v, str):
            a, b = number_locale_votes(v)
            pt += a
            en += b
            m = _DMY.match(v.strip())
            if m:
                x, y = int(m.group(1)), int(m.group(2))
                if x > 12 >= y:
                    dmy_votes += 1
                elif y > 12 >= x:
                    mdy_votes += 1
    return ColumnProfile(locale="en" if en > pt else "pt", date_order="mdy" if mdy_votes > dmy_votes else "dmy",
                         date1904=date1904)


def sample(values: list[Any], fmt: list[Optional[str]]) -> tuple[list[Any], list[Optional[str]]]:
    if len(values) <= SAMPLE_SIZE:
        return values, fmt
    step = len(values) / SAMPLE_SIZE
    idx = [int(i * step) for i in range(SAMPLE_SIZE)]
    return [values[i] for i in idx], [fmt[i] for i in idx]


def infer_column(values: list[Any], fmt: list[Optional[str]], prof: ColumnProfile) -> Inference:
    """values: cleaned (errors/no-cache already None). fmt: parallel 'pct'/'cur'/None."""
    total = len(values)
    vals, fm = sample(values, fmt)
    counts: dict[str, int] = {}
    kinds: list[str] = []
    inf = Inference(type="STRING", conformity=1.0, nonnull=0, total=total)
    for v, k in zip(vals, fm):
        if v is None:
            kinds.append("")
            continue
        kind = classify(v, k, prof)
        kinds.append(kind)
        counts[kind] = counts.get(kind, 0) + 1
        if kind == "tdec" or (kind == "tnum" and not str(v).strip().lstrip("-").isdigit()):
            inf.text_decimals += 1
            if not inf.example_text_number:
                inf.example_text_number = str(v).strip()
        if kind in ("tdate", "tts") and not inf.example_text_date:
            inf.example_text_date = str(v).strip()
        if k and kind == "dec":
            inf.formatted[k] = inf.formatted.get(k, 0) + 1
        if isinstance(v, str) and v.strip().endswith("%") and kind == "tdec":
            inf.pct_values += 1
    n = sum(counts.values())
    inf.counts = counts
    inf.nonnull = n
    if n == 0:
        return inf
    c = counts.get
    num_int = c("int", 0) + c("tnum", 0)
    num_all = num_int + c("float", 0) + c("dec", 0) + c("tdec", 0)
    dates = c("date", 0) + c("tdate", 0)
    tss = c("ts", 0) + c("tts", 0)
    bools = c("bool", 0)
    if bools / n >= DOMINANT_THRESHOLD:
        inf.type, ok = "BOOLEAN", {"bool"}
    elif num_all / n >= DOMINANT_THRESHOLD:
        if c("dec", 0) + c("tdec", 0) > 0:
            inf.type = "DECIMAL(38,10)"
        elif c("float", 0) > 0:
            inf.type = "DOUBLE"
        else:
            inf.type = "BIGINT"
        ok = {"int", "tnum", "float", "dec", "tdec"}
    elif (dates + tss) / n >= DOMINANT_THRESHOLD:
        inf.type = "TIMESTAMP" if tss else "DATE"
        ok = {"date", "tdate", "ts", "tts"}
    else:
        inf.type, ok = "STRING", set(counts)
    good = sum(counts[k] for k in counts if k in ok)
    inf.conformity = good / n
    inf.text_numbers = c("tnum", 0) + c("tdec", 0) if inf.type in ("BIGINT", "DOUBLE", "DECIMAL(38,10)") else 0
    inf.text_dates = c("tdate", 0) + c("tts", 0) if inf.type in ("DATE", "TIMESTAMP") else 0
    inf.native_dates = c("date", 0) + c("ts", 0) if inf.type in ("DATE", "TIMESTAMP") else 0
    if len(vals) < total:  # sampled: scale counters back to the full column
        scale = total / len(vals)
        inf.text_numbers = int(round(inf.text_numbers * scale))
        inf.text_decimals = int(round(inf.text_decimals * scale))
        inf.text_dates = int(round(inf.text_dates * scale))
        inf.native_dates = int(round(inf.native_dates * scale))
        inf.formatted = {k: int(round(v * scale)) for k, v in inf.formatted.items()}
        inf.nonnull = int(round(n * scale))
    if inf.type != "STRING":
        for v, kind in zip(vals, kinds):
            if kind and kind not in ok and len(inf.nonconforming_examples) < 3:
                ex = preview_text(v)
                if ex not in inf.nonconforming_examples:
                    inf.nonconforming_examples.append(ex)
    return inf


def mixed_detail(inf: Inference) -> Optional[tuple[str, int]]:
    """For a STRING column whose best typed share is significant: (pt-BR breakdown, number of values that are
    incompatible with that dominant type, scaled to the whole column)."""
    n = sum(inf.counts.values())  # sample-based counters
    if not n or inf.type != "STRING":
        return None
    c = inf.counts.get
    groups = {
        "numéricos": c("int", 0) + c("tnum", 0) + c("float", 0) + c("dec", 0) + c("tdec", 0),
        "datas": c("date", 0) + c("tdate", 0) + c("ts", 0) + c("tts", 0),
        "booleanos": c("bool", 0),
    }
    name, best = max(groups.items(), key=lambda kv: kv[1])
    if best == 0 or best / n < MIXED_REPORT_THRESHOLD:
        return None
    incompatible = int(round((n - best) * inf.nonnull / n))  # inf.nonnull is already scaled to the full column
    return f"{pct(best / n)}% {name} e {pct(1 - best / n)}% texto ou outros", incompatible


def pct(x: float) -> str:
    v = round(x * 100, 1)
    return (f"{v:.1f}".rstrip("0").rstrip(".")).replace(".", ",")


# ------------------------------------------------------------------------------------------ casting
class CastError(Exception):
    pass


def _to_decimal(v: Any, prof: ColumnProfile) -> Decimal:
    if isinstance(v, bool):
        raise CastError
    if isinstance(v, int):
        d = Decimal(v)
    elif isinstance(v, float):
        if math.isnan(v) or math.isinf(v):
            raise CastError
        d = Decimal(repr(v))
    elif isinstance(v, Decimal):
        d = v
    elif isinstance(v, str):
        n = parse_text_number(v, prof.locale)
        if n is None:
            raise CastError
        d = n.value
    else:
        raise CastError
    return d


def _to_datetime(v: Any, prof: ColumnProfile) -> dt.datetime:
    if isinstance(v, dt.datetime):
        return v
    if isinstance(v, dt.date):
        return dt.datetime(v.year, v.month, v.day)
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        if 1 <= v < 2958466:
            return excel_date(v, prof.date1904)
        raise CastError
    if isinstance(v, str):
        d = parse_text_date(v, prof.date_order)
        if d is None:
            raise CastError
        return d
    raise CastError


def to_string(v: Any) -> str:
    if isinstance(v, str):
        return v.strip()
    if isinstance(v, bool):
        return "true" if v else "false"
    if isinstance(v, float):
        if v.is_integer() and abs(v) < 1e16:
            return str(int(v))
        return repr(v)
    if isinstance(v, dt.datetime):
        return v.date().isoformat() if _is_midnight(v) else v.isoformat(sep=" ")
    if isinstance(v, (dt.date, dt.time)):
        return v.isoformat()
    if isinstance(v, dt.timedelta):
        secs = int(v.total_seconds())
        return f"{secs // 3600:02d}:{secs % 3600 // 60:02d}:{secs % 60:02d}"
    if isinstance(v, Decimal):
        return format(v.normalize(), "f")
    return str(v)


def cast(v: Any, typ: str, prof: ColumnProfile) -> Any:
    """Cast a cleaned (non-error) value to `typ`. None stays None. Raises CastError."""
    if v is None:
        return None
    if typ == "STRING":
        return to_string(v)
    if typ == "BIGINT":
        d = _to_decimal(v, prof)
        if d != d.to_integral_value():
            raise CastError
        i = int(d)
        if not INT64_MIN <= i <= INT64_MAX:
            raise CastError
        return i
    if typ == "DOUBLE":
        return float(_to_decimal(v, prof))
    if typ == "DECIMAL(38,10)":
        d = _to_decimal(v, prof)
        try:
            q = d.quantize(DEC_QUANT)
        except InvalidOperation as e:
            raise CastError from e
        if len(q.as_tuple().digits) > 38:
            raise CastError
        return q
    if typ == "BOOLEAN":
        if isinstance(v, bool):
            return v
        if isinstance(v, (int, float)) and v in (0, 1):
            return bool(v)
        if isinstance(v, str):
            b = parse_bool(v)
            if b is None:
                raise CastError
            return b
        raise CastError
    if typ == "DATE":
        return _to_datetime(v, prof).date()
    if typ == "TIMESTAMP":
        d = _to_datetime(v, prof)
        if not 1677 < d.year < 2262:
            raise CastError
        return d
    raise CastError


def clean(v: Any) -> Any:
    """Errors / formulas without cache -> None."""
    if v is NO_CACHE or isinstance(v, ErrorVal):
        return None
    return v


def to_json(v: Any) -> Any:
    if v is None:
        return None
    if isinstance(v, Decimal):
        f = float(v)
        return int(f) if f.is_integer() and abs(f) < 2**53 else f
    if isinstance(v, float):
        if math.isnan(v) or math.isinf(v):
            return None
        return v
    if isinstance(v, dt.datetime):
        return v.isoformat()
    if isinstance(v, (dt.date, dt.time)):
        return v.isoformat()
    if isinstance(v, (str, int, bool)):
        return v
    return to_string(v)


def preview_text(v: Any, limit: int = 40) -> str:
    s = to_string(v) if not isinstance(v, ErrorVal) else v.code
    return s if len(s) <= limit else s[: limit - 1] + "…"
