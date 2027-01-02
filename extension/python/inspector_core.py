"""Calc Inspector analysis core — pure Python, no UNO.

Receives cells already extracted from the live document:
cells: {(sheet, row0, col0): {"formula", "text", "value", "type", "error"}}
       type in {"FORMULA", "TEXT", "VALUE", "EMPTY"}; error = int code (0 = ok)
named: {name: content}   e.g. {"VATRate": "$'Detail.2026'.$B$10"}
hidden: set of hidden sheets

Formulas are the English cell.Formula ones (';' separators,
Sheet.B2 references, $Sheet.$B$2:$B$10, 'Sheet.with.dots'.B4).

Returns problems grouped by root cause: error cells that depend on
other error cells are propagated and sit under the cause; cycles
are a single cause.
"""
import bisect
import functools
import re
from collections import Counter, defaultdict

from i18n import STRINGS, cat_label, normalize_lang, tr

NUMBER_RE = re.compile(r"^[+-]?(\d{1,3}([. ]\d{3})+|\d+)(,\d+)?%?$|^[+-]?\d+\.\d+$")
DATE_TEXT_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$|^\d{1,2}/\d{1,2}/\d{4}$")
VOLATILE_RE = re.compile(r"\b(INDIRECT|OFFSET|NOW|TODAY|RAND|RANDBETWEEN|RANDARRAY)\s*\(")
ERROR_HINT_CODES = {522: "circular_ref"}

# Function names as Calc shows them in Italian: the report always
# uses the localised name (RIF.RIGA, not ROW).
FN_IT = {
    "SUM": "SOMMA", "AVERAGE": "MEDIA", "IF": "SE", "IFERROR": "SE.ERRORE",
    "IFNA": "SE.NON.DISP", "VLOOKUP": "CERCA.VERT", "HLOOKUP": "CERCA.ORIZZ",
    "MATCH": "CONFRONTA", "INDEX": "INDICE", "XLOOKUP": "CERCA.X",
    "SUMPRODUCT": "MATR.SOMMA.PRODOTTO", "SUBTOTAL": "SUBTOTALE",
    "INDIRECT": "INDIRETTO", "OFFSET": "SCARTO", "TODAY": "OGGI",
    "NOW": "ADESSO", "RAND": "CASUALE", "RANDBETWEEN": "CASUALE.TRA",
    "ROW": "RIF.RIGA", "COLUMN": "RIF.COLONNA", "ROWS": "RIGHE",
    "COLUMNS": "COLONNE", "COUNT": "CONTA.NUMERI", "COUNTA": "CONTA.VALORI",
    "COUNTIF": "CONTA.SE", "SUMIF": "SOMMA.SE", "MAX": "MASSIMO",
    "MIN": "MINIMO", "ROUND": "ARROTONDA", "NA": "NON.DISP",
    "FILTER": "FILTRO", "SORT": "ORDINA", "SORTBY": "ORDINA.PER",
    "UNIQUE": "UNICI", "SEQUENCE": "SEQUENZA", "MMULT": "MATR.PRODOTTO",
    "TRANSPOSE": "MATR.TRASPOSTA", "RANDARRAY": "MATR.CASUALE",
}


def fn_it(name):
    return FN_IT.get(name.upper(), name.upper())


# Names of functions cited in messages, in the other UI languages.
# (The displayed formula always stays FormulaLocal.)
FN_LOCAL = {
    "fr": {"SUM": "SOMME", "AVERAGE": "MOYENNE", "IF": "SI",
           "IFERROR": "SIERREUR", "IFNA": "SI.NON.DISP",
           "VLOOKUP": "RECHERCHEV", "HLOOKUP": "RECHERCHEH",
           "MATCH": "EQUIV", "INDEX": "INDEX", "SUMPRODUCT": "SOMMEPROD",
           "SUBTOTAL": "SOUS.TOTAL", "INDIRECT": "INDIRECT",
           "OFFSET": "DECALER", "TODAY": "AUJOURDHUI", "NOW": "MAINTENANT",
           "RAND": "ALEA", "RANDBETWEEN": "ALEA.ENTRE.BORNES",
           "FILTER": "FILTRE", "SORT": "TRIER", "SORTBY": "TRIER.PAR",
           "MMULT": "PRODUITMAT"},
    "es": {"SUM": "SUMA", "AVERAGE": "PROMEDIO", "IF": "SI",
           "IFERROR": "SI.ERROR", "IFNA": "SI.ND",
           "VLOOKUP": "BUSCARV", "HLOOKUP": "BUSCARH",
           "MATCH": "COINCIDIR", "INDEX": "INDICE",
           "SUMPRODUCT": "SUMAPRODUCTO", "SUBTOTAL": "SUBTOTALES",
           "INDIRECT": "INDIRECTO", "OFFSET": "DESREF", "TODAY": "HOY",
           "NOW": "AHORA", "RAND": "ALEATORIO",
           "RANDBETWEEN": "ALEATORIO.ENTRE", "FILTER": "FILTRAR",
           "SORT": "ORDENAR", "SORTBY": "ORDENAR.POR", "MMULT": "MMULT"},
    "de": {"SUM": "SUMME", "AVERAGE": "MITTELWERT", "IF": "WENN",
           "IFERROR": "WENNFEHLER", "IFNA": "WENNNV",
           "VLOOKUP": "SVERWEIS", "HLOOKUP": "WVERWEIS",
           "MATCH": "VERGLEICH", "INDEX": "INDEX",
           "SUMPRODUCT": "SUMMENPRODUKT", "SUBTOTAL": "TEILERGEBNIS",
           "INDIRECT": "INDIREKT", "OFFSET": "VERSCHIEBUNG",
           "TODAY": "HEUTE", "NOW": "JETZT", "RAND": "ZUFALLSZAHL",
           "RANDBETWEEN": "ZUFALLSBEREICH", "FILTER": "FILTER",
           "SORT": "SORTIEREN", "SORTBY": "SORTIERENNACH",
           "MMULT": "MMULT"},
}


def fn_name(name, lang="it"):
    """Function name as Calc shows it in the interface language.

    The displayed formula stays FormulaLocal; only the names
    cited in messages are translated here (in English the name is
    already the internal one, e.g. ROW; in Italian RIF.RIGA).
    """
    if lang == "it":
        return fn_it(name)
    return FN_LOCAL.get(lang, {}).get(name.upper(), name.upper())


def display_formula(cell):
    """Formula as the user sees it in the sheet (localised)."""
    return cell.get("formula_local") or cell.get("formula") or ""


_find_calls_re = {}
_find_calls_cache = {}


def find_calls(formula, names):
    """Function calls: [(name, [arguments], start, end)]."""
    key = (formula, tuple(names))
    hit = _find_calls_cache.get(key)
    if hit is not None:
        return list(hit)
    if not any(name in formula for name in names):
        if len(_find_calls_cache) < 200000:
            _find_calls_cache[key] = []
        return []
    out = []
    pattern = _find_calls_re.get(tuple(names))
    if pattern is None:
        pattern = re.compile(r"\b(" + "|".join(names) + r")\s*\(")
        _find_calls_re[tuple(names)] = pattern
    for m in pattern.finditer(formula):
        depth, i, args, start = 1, m.end(), [], m.end()
        while i < len(formula) and depth:
            ch = formula[i]
            if ch == '"':
                i += 1
                while i < len(formula) and formula[i] != '"':
                    i += 1
            elif ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
                if depth == 0:
                    args.append(formula[start:i].strip())
            elif ch in ";," and depth == 1:
                args.append(formula[start:i].strip())
                start = i + 1
            i += 1
        out.append((m.group(1), [a for a in args if a != ""], m.start(), i))
    if len(_find_calls_cache) < 200000:
        _find_calls_cache[key] = out
    return list(out)


def _range_size(arg, sheet, cells, named):
    """(rows, columns) if the argument is a single range."""
    _, ranges, _ = parse_refs(arg, sheet, cells, named)
    if len(ranges) != 1:
        return None
    _, r1, c1, r2, c2 = ranges[0]
    if r1 is None:
        return None
    return abs(r2 - r1) + 1, abs(c2 - c1) + 1


_END = r"(?:\$?(?:'[^']+'|[A-Za-z_][\w.]*)\.)?\$?[A-Z]{1,3}(?:\$?\d+)?"
RANGE_RE = re.compile(rf"(?<![\w$.'])({_END}):({_END})(?![\w(])")
SINGLE_RE = re.compile(
    r"(?<![\w$.'])(?:\$?(?:'([^']+)'|([A-Za-z_][\w.]*))\.)?\$?([A-Z]{1,3})\$?(\d+)(?![\w(])")
ENDPOINT_RE = re.compile(
    r"^(?:\$?(?:'([^']+)'|([A-Za-z_][\w.]*))\.)?\$?([A-Z]{1,3})(?:\$?(\d+))?$")


def col_name(n):
    s = ""
    n += 1
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def col_index(name):
    n = 0
    for ch in name:
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def where_of(node):
    sheet, r, c = node
    return f"{sheet}!{col_name(c)}{r + 1}"


def is_date_format(fmt, fmt_type=None):
    """True when a number format is a date (not just a number).

    fmt_type is the UNO NumberFormat Type when available
    (com.sun.star.util.NumberFormat: DATE=2, TIME=4,
    DATETIME=6, CURRENCY=8, NUMBER=16; DEFINED=1 may be ORed
    in): the DATE bit decides, so currency/amount formats are
    never dates however they are written.

    Without it, parse the format string properly: quoted text,
    bracket sections ([RED], [$-409], conditions) and escapes
    are not format codes. The old check searched [YMD] in the
    raw string, so an amount format with red negatives,
    [RED]-#.##0,00, matched the D of RED and every negative
    amount (and 0,00 in the same format) was reported as an
    anomalous date (point 36).
    """
    if isinstance(fmt_type, int) and fmt_type:
        return bool(fmt_type & 2)
    if not fmt:
        return False
    # Default format name in LibreOffice (Italian locale too):
    # "Standard" ends in D, which the date-code regex below
    # matched, so every plain default cell (0.15 in a percent
    # column, serial 45661 in a date column) was censused as a
    # date and 44 sub 3/4 never flagged it (field 1 Jan 2027,
    # sheets 30 B7 / 34 B6, diag fmt=5/9 plain=0).
    if fmt.strip().lower() in ("general", "standard", "@"):
        return False
    cleaned = re.sub(r'"[^"]*"|\[[^\]]*\]|\\.', " ", fmt)
    # date codes, English canonical (DD/MM/YYYY) and the
    # localised spellings some locales expose (GG/MM/AAAA);
    # a bare M is a month only with a date separator and no
    # time colon (otherwise it is minutes)
    if re.search(r"Y{1,4}|A{4}|D{1,4}|G{2,4}", cleaned,
                 re.IGNORECASE):
        return True
    return bool(re.search(r"M{1,4}\s*[/.\-]|[/.\-]\s*M{1,4}",
                          cleaned, re.IGNORECASE)
                and ":" not in cleaned)


INNOCUOUS_CONSTANTS = {0.0, 1.0, 2.0, 7.0, 12.0, 24.0, 60.0, 100.0, 365.0}

def _format_sections(fmt):
    secs, cur, inq, esc = [], "", False, False
    for ch in fmt or "":
        if esc: cur+=ch; esc=False; continue
        if ch=="\\": cur+=ch; esc=True; continue
        if ch=='"': inq=not inq
        if ch==";" and not inq: secs.append(cur); cur=""
        else: cur+=ch
    secs.append(cur); return secs

def format_hides_value(fmt, value):
    """44 sub 1: applicable format section shows nothing for value.
    Returns 'all'|'positive'|'negative'|'zero' or None. Deterministic:
    ;;;, empty sections (0.00;;0.00 hides negatives), quoted-empty
    conditional sections ([>0]""), section of literal text only."""
    if not fmt or isinstance(value, bool) or \
            not isinstance(value, (int, float)) or value != value or \
            value in (float("inf"), float("-inf")):
        return None
    if fmt.strip().lower() in ("general", "standard", "@"):
        return None
    secs=_format_sections(fmt)
    # conditional sections
    chosen=None; has_cond=False
    for sec in secs:
        m=re.match(r"\s*\[(>=|<=|<>|>|<|=)\s*(-?[\d.,]+)\]", sec)
        if m:
            has_cond=True
            try: lim=float(m.group(2).replace(",","."))
            except ValueError: continue
            ok={">":value>lim,"<":value<lim,">=":value>=lim,"<=":value<=lim,"=":value==lim,"<>":value!=lim}[m.group(1)]
            if ok: chosen=sec; break
    if chosen is None and has_cond:
        # no condition matched: last unconditional section, if any
        rest=[x for x in secs if not re.match(r"\s*\[(>=|<=|<>|>|<|=)",x)]
        if not rest: return None
        chosen=rest[-1]
    if chosen is None:
        if len(secs)==1: chosen=secs[0]
        elif len(secs)==2: chosen=secs[0] if value>=0 else secs[1]
        else: chosen=secs[0] if value>0 else secs[1] if value<0 else secs[2]
    body=re.sub(r"\[[^\]]*\]","",chosen)
    body=re.sub(r'"[^"]*"',"",body)
    body=re.sub(r"\\.","",body).strip()
    if re.search(r"[0#?]",body): return None
    if "@" in body: return None
    # A hiding section must be empty/quoted-empty, or literal-only
    # alongside a numeric section.  Named/date formats (General,
    # DD/MM/YYYY, ...) have no empty section and no numeric
    # placeholder section: they show the value, never flag them.
    def _plain(sec):
        return re.sub(r'\[[^\]]*\]|"[^"]*"|\\.', "", sec).strip()
    has_numeric_section = any(re.search(r"[0#?]", _plain(sec))
                              for sec in secs)
    chosen_plain = _plain(chosen)
    if not has_numeric_section and not (
            len(secs) >= 2 and not chosen_plain):
        return None
    if chosen_plain and not has_numeric_section:
        return None
    # empty / literal-only section: value not shown
    if value==0: return "zero"
    return "positive" if value>0 else "negative"

def scientific_or_fraction_format(fmt):
    """44 sub 11: 'scientific'|'fraction'|None, outside quotes."""
    if not fmt: return None
    body=re.sub(r'"[^"]*"|\[[^\]]*\]|\\.'," ",fmt)
    if re.search(r"[0#?](?:\.[0#?]*)?[Ee][+-][0#?]",body): return "scientific"
    if re.search(r"[#?0]+\s*/\s*[#?0]+",body): return "fraction"
    return None


_CURRENCY_SYMBOLS = "€$£¥₹₽₩¢"
_CURRENCY_CODES = ("EUR", "USD", "GBP", "CHF", "JPY", "CNY", "AUD",
                   "CAD", "SEK", "NOK", "DKK", "PLN", "CZK", "HUF",
                   "RON", "BGN", "TRY", "BRL", "MXN", "ZAR", "INR",
                   "KRW", "NZD", "SGD", "HKD")


def _fmt_body(fmt):
    """Format with quoted text, bracket sections, escapes removed."""
    return re.sub(r'"[^"]*"|\[[^\]]*\]|\\.', " ", fmt or "")


def currency_of_format(fmt):
    """44 sub 10: currency token of a format (€, $, EUR...) or None.

    Symbols/codes live in quoted text or bracket sections
    ([$€-x-euro], [$$-409], #.##0,00 "€"), so search the raw
    string, but only next to a numeric placeholder section."""
    if not fmt or not re.search(r"[0#?]", _fmt_body(fmt)):
        return None
    for ch in _CURRENCY_SYMBOLS:
        if ch in fmt:
            return ch
    m = re.search(r"\b(" + "|".join(_CURRENCY_CODES) + r")\b",
                  fmt.upper())
    return m.group(1) if m else None


def format_locale(fmt):
    """44 sub 9: explicit locale code of a format ([$$-409],
    [$\u20ac-407], [$-411]DD/MM/YYYY) or None.  LibreOffice writes
    the Windows LCID in hex after the currency/language token;
    [$-x-sysdate] and friends carry no numeric locale."""
    if not fmt:
        return None
    m = re.search(r"\[\$[^\]-]*-([0-9A-Fa-f]{3,4})\]", fmt)
    return m.group(1).upper() if m else None


def is_percent_format(fmt):
    """44 sub 3: % outside quoted text / bracket sections."""
    return bool(fmt) and "%" in _fmt_body(fmt)


def is_text_format(fmt):
    """44 sub 5: @ placeholder, no numeric placeholder."""
    body = _fmt_body(fmt)
    return "@" in body and not re.search(r"[0#?]", body)


def decimals_shown(fmt):
    """44 sub 2: decimals displayed by the first numeric section,
    or None when the format shows no fixed decimals (General,
    date, scientific...)."""
    if not fmt or fmt.strip().lower() in ("general", "standard", "@"):
        return None
    if scientific_or_fraction_format(fmt) or is_date_format(fmt):
        return None
    for sec in _format_sections(fmt):
        body = _fmt_body(sec)
        # last separator wins: #.##0,00 / #,##0.00 have a grouping
        # separator before the decimal one; a lone #,##0 / #.##0
        # is grouping only (3 placeholders after, # before)
        seps = [(m.start(), m.group(1)) for m in
                re.finditer(r"[.,]([0#?]+)(?![0#?.,])", body)]
        if seps:
            pos, dec = seps[-1]
            before = body[:pos]
            if len(seps) == 1 and len(dec) == 3 and \
                    not re.search(r"[0?]", before):
                pass  # grouping only, integer format below
            else:
                return len(dec)
        if re.search(r"[0#?]", body):
            # integer format only if it forces digits (0, #,##0);
            # a bare # shows whatever precision the value has
            return 0 if "0" in body else None
    return None


def year_digits(fmt):
    """45 sub 2: 2 or 4 for the year code of a date format."""
    if not fmt or not is_date_format(fmt):
        return None
    body = _fmt_body(fmt).upper()
    m = re.search(r"(?<![A-Z])(Y{2,4}|A{2}|A{4})(?![A-Z])", body)
    if not m:
        return None
    return 2 if len(m.group(1)) == 2 else 4


def time_style(fmt):
    """45 sub 3: 'ampm'|'24h'|'duration'|None for a time format.

    [H]:MM is elapsed duration, H:MM AM/PM is 12-hour clock,
    HH:MM is 24-hour clock.  A bare H without AM/PM still
    shows 13:30 in Calc, so there is no ambiguous 12-hour
    format to flag; mixing the three styles is the signal."""
    if not fmt or fmt.strip().lower() in ("general", "standard", "@"):
        return None
    if re.search(r"\[\s*[Hh]+\s*\]", fmt):
        return "duration"
    body = _fmt_body(fmt)
    if re.search(r"AM/PM|A/P", body, re.IGNORECASE):
        return "ampm"
    if re.search(r"(?<![A-Za-z])[Hh]{1,2}\s*:", body) or \
            re.search(r":\s*[Mm]{2}\s*:\s*[Ss]{2}", body):
        return "24h"
    return None


def is_time_only_format(fmt):
    """True for a clock/duration format with no date part.

    LibreOffice CellFlags.DATETIME covers both dates and times,
    so extraction used to mark every HH:MM cell is_date and the
    anomalous-date check reported 09:30 as a date outside
    1990-2100 (field sheet 41, 2 Jan 2027).  A combined
    date-time format is not time-only: its date part can still
    be anomalous.
    """
    if not fmt or is_date_format(fmt):
        return False
    if time_style(fmt):
        return True
    body = _fmt_body(fmt)
    return bool(
        re.search(r"\[\s*[HhMmSs]+\s*\]", fmt) or
        re.search(r"(?<![A-Za-z])[Mm]{1,2}\s*:\s*[Ss]{2}", body) or
        re.search(r":\s*[Ss]{2}(?:\.0+)?", body))


def _first_numeric_section(fmt):
    for sec in _format_sections(fmt or ""):
        body = _fmt_body(sec)
        if re.search(r"[0#?]", body):
            return sec, body
    return "", ""


def has_grouping(fmt):
    """45 sub 4: thousands grouping in the first numeric section
    (#.##0,00 / #,##0.00), not a decimal separator (0,00)."""
    if not fmt or is_date_format(fmt) or is_percent_format(fmt) or \
            scientific_or_fraction_format(fmt):
        return False
    _sec, body = _first_numeric_section(fmt)
    return bool(re.search(r"[0#?][.,][0#?]{3}(?![0#?])", body))


def negative_style(fmt):
    """45 sub 5: 'paren'|'red'|'minus'|'unsigned' for negatives.

    Second section decides when present; a single section is
    the implicit minus (red only when [RED] colours it)."""
    if not fmt or fmt.strip().lower() in ("general", "standard", "@"):
        return "minus"
    secs = _format_sections(fmt)
    sec = secs[1] if len(secs) >= 2 else secs[0]
    body = _fmt_body(sec)
    if not re.search(r"[0#?]", body):
        return None  # hides negatives: 44 sub 1 territory
    if "(" in body and ")" in body:
        return "paren"
    if re.search(r"\[\s*(RED|ROSSO|ROUGE|ROJO|ROT)\s*\]", sec,
                 re.IGNORECASE):
        return "red"
    if "-" in body or len(secs) == 1:
        return "minus"
    return "unsigned"


def fixed_decimals(fmt):
    """45 sub 6: decimals always shown (trailing zeros forced).
    0,00 -> 2, 0,## -> 0, General/date/scientific -> None."""
    if not fmt or fmt.strip().lower() in ("general", "standard", "@"):
        return None
    if scientific_or_fraction_format(fmt) or is_date_format(fmt) or \
            is_percent_format(fmt):
        return None
    _sec, body = _first_numeric_section(fmt)
    if not body:
        return None
    seps = [(m.start(), m.group(1)) for m in
            re.finditer(r"[.,]([0#?]+)(?![0#?.,])", body)]
    if seps:
        pos, dec = seps[-1]
        if len(seps) == 1 and len(dec) == 3 and \
                not re.search(r"[0?]", body[:pos]):
            return 0  # grouping only, integer format
        # 0,00 -> 2, 0,0# -> 1, 0,#0 -> 2, 0,## -> 0
        if dec.endswith("0"):
            return len(dec)
        return len(dec) - len(dec.lstrip("0"))
    return 0 if "0" in body else None


def zero_pad_width(fmt):
    """45 sub 1: width of a zero-padded integer format (00000)."""
    if not fmt or is_date_format(fmt) or is_percent_format(fmt):
        return 0
    _sec, body = _first_numeric_section(fmt)
    m = re.search(r"(?<![0#?.,])(0{3,})(?![0#?])", body)
    return len(m.group(1)) if m else 0


_COND_SECTION_RE = re.compile(
    r"^\s*\[\s*(>=|<=|<>|>|<|=)\s*(-?[\d]+(?:[.,][\d]+)?)\s*\]")


def _cond_interval_of(op, lim):
    """(lo, lo_closed, hi, hi_closed) for one format condition."""
    inf = float("inf")
    return {
        ">": (lim, False, inf, True),
        ">=": (lim, True, inf, True),
        "<": (-inf, True, lim, False),
        "<=": (-inf, True, lim, True),
        "=": (lim, True, lim, True),
        "<>": None,  # two rays: never proves shadowing alone
    }[op]


def _interval_covered(inner, outer):
    """True when every value of inner is already caught by outer."""
    if inner is None or outer is None:
        return False
    lo_ok = outer[0] < inner[0] or (
        outer[0] == inner[0] and (outer[1] or not inner[1]))
    hi_ok = outer[2] > inner[2] or (
        outer[2] == inner[2] and (outer[3] or not inner[3]))
    return lo_ok and hi_ok


def _section_scaling(body):
    """Trailing scaling separators of a numeric section body.

    The scaling separator is the locale grouping separator
    repeated right after the integer placeholders: #,##0,
    shows thousands in en-US (1500000 -> 1,500), but the same
    format reaches an Italian/German/Spanish LibreOffice as
    #.##0. (trailing dot), #.##0.. millions, #.##0.,0
    thousands with one decimal.  Field evidence 0.22.0:
    FormatString was [>=1000000]#.##0.;#.##0 and a comma-only
    check missed it.  A separator followed directly by
    placeholders is grouping (#,##0) or decimals (#.##0,00),
    never scaling.  Returns 0, 1 or 2.
    """
    m = re.search(
        r"[0#?]([.,])(\1?)(?=(?:[.,][0#?]+)?(?:[^0#?.,]|$))",
        body)
    if not m:
        return 0
    return 2 if m.group(2) else 1


def _estimated_text_width_100mm(text, height_pt):
    """Rendered width estimate by character class (1/100 mm).

    Digits are tabular (~0.56 em), narrow letters/spaces and
    punctuation far less.  A flat 0.55 em per character
    overestimated unit labels: "1.500 mila" at 11 pt in a
    19.1 mm column was flagged ### while fully readable
    (field 0.22.0); by class it estimates ~17.4 mm.
    """
    em = 0.0
    for ch in text:
        if ch in " iljtf.,:;|'":
            em += 0.30
        elif ch in "MW@%":
            em += 0.85
        elif ch.isdigit():
            em += 0.56
        elif ch.isupper():
            em += 0.62
        else:
            em += 0.52
    return em * height_pt * 0.3528 * 100


def conditional_format_issue(fmt, value):
    """45 sub 7: deterministic conditional-format trap.

    Returns (issue, info) or None:
    - ("scale", factor): the section applying to this value
      scales it down (trailing commas) with no unit label in
      the format saying so, so 1500000 reads as 1,500.
    - ("hide", condition): a conditional section hides the
      value for values matching its condition, but the current
      value does not match yet (when it already matches, 44
      sub 1 format-hides reports it: no duplicate here).
    - ("never", condition): a conditional section can never
      apply because an earlier section already catches every
      value it would catch ([>100]...;[>200]...).
    Colour-only conditional sections ([RED][>100]0) and
    scaling with an explicit unit label ("k", "mila", ...)
    are legitimate choices and never flagged.
    """
    if not fmt or isinstance(value, bool) or \
            not isinstance(value, (int, float)) or value != value or \
            value in (float("inf"), float("-inf")):
        return None
    if fmt.strip().lower() in ("general", "standard", "@"):
        return None
    if is_date_format(fmt) or is_percent_format(fmt):
        return None
    secs = _format_sections(fmt)
    parsed = []
    for sec in secs:
        m = _COND_SECTION_RE.match(sec)
        cond = None
        if m:
            try:
                lim = float(m.group(2).replace(",", "."))
            except ValueError:
                lim = None
            if lim is not None:
                cond = (m.group(1), lim,
                        f"[{m.group(1)}{m.group(2)}]")
        body = _fmt_body(sec)
        parsed.append((sec, cond, body))
    if not any(cond for _s, cond, _b in parsed):
        # unconditional scaling is a deliberate thousands/
        # millions display, usually labelled in the header:
        # only conditional sections are in scope here
        return None

    def _holds(cond):
        op, lim, _txt = cond
        return {">": value > lim, "<": value < lim,
                ">=": value >= lim, "<=": value <= lim,
                "=": value == lim, "<>": value != lim}[op]

    def _hides(body):
        return not re.search(r"[0#?@]", body)

    # never-reachable conditional section (shadowed earlier)
    earlier = []
    for _sec, cond, _body in parsed:
        if cond is None:
            continue
        interval = _cond_interval_of(cond[0], cond[1])
        if interval is not None and any(
                _interval_covered(interval, prev)
                for prev in earlier):
            return ("never", cond[2])
        if interval is not None:
            earlier.append(interval)
    # section applying to the current value
    chosen = None
    for sec, cond, body in parsed:
        if cond is not None and _holds(cond):
            chosen = (sec, cond, body)
            break
    if chosen is None:
        rest = [p for p in parsed if p[1] is None]
        chosen = rest[-1] if rest else None
    if chosen is not None:
        sec, _cond, body = chosen
        scaling = _section_scaling(body)
        if scaling and abs(value) >= 1000 ** scaling:
            # an explicit unit label makes the scaling honest
            if not re.search(
                    r'"[^"]*(k|mila|thousand|million|mio|tsd|'
                    r'millier|miles|mil)[^"]*"', sec, re.IGNORECASE):
                return ("scale", 1000 ** scaling)
        if _hides(body):
            return None  # already hidden: 44 sub 1 reports it
    # a conditional section that will hide matching values,
    # while the current value is still shown normally
    for _sec, cond, body in parsed:
        if cond is not None and _hides(body) and not _holds(cond):
            return ("hide", cond[2])
    return None


@functools.lru_cache(maxsize=100000)
def _strip_strings(formula):
    return re.sub(r'"[^"]*"', '""', formula)


def _endpoint(text, current_sheet):
    m = ENDPOINT_RE.match(text.strip())
    if not m:
        return None
    sheet = m.group(1) or m.group(2)  # None if not explicit
    row = int(m.group(4)) - 1 if m.group(4) else None
    return sheet, col_index(m.group(3)), row


_named_re_cache = {}


def _named_re(name):
    rx = _named_re_cache.get(name)
    if rx is None:
        rx = re.compile(rf"(?<![\w.]){re.escape(name)}(?![\w(])")
        _named_re_cache[name] = rx
    return rx


_TOTAL_RE = re.compile(r"=\s*(SUM|SUBTOTAL|AVERAGE)\s*\(")
_special_cache = {}


def _special_set(cells):
    """Cells that covered must contain: errors, merged, totals."""
    entry = _special_cache.get("entry")
    if not entry or entry[0] is not cells:
        # only errors and merged cells: SUM totals are everywhere in real
        # files and would inflate covered for every cited range;
        # the double-count check queries them separately.
        special = {node for node, cell in cells.items()
                   if cell["error"] or cell.get("merged")}
        by_sheet = {}
        for node in special:
            by_sheet.setdefault(node[0], []).append(node)
        index = {}
        for sheet, nodes in by_sheet.items():
            nodes.sort(key=lambda n: (n[1], n[2]))
            index[sheet] = ([n[1] for n in nodes], nodes)
        entry = (cells, special, index)
        _special_cache["entry"] = entry
    return entry[1]


def _special_index(cells):
    _special_set(cells)
    return _special_cache["entry"][2]


_totals_cache = {}


def _totals_in(cells, ranges, singles=()):
    """First total cells (SUM/SUBTOTAL/AVERAGE) in the ranges.

    The first 4 in order are enough for the detail: thousands of
    totals are not enumerated for every formula citing the column.
    """
    entry = _totals_cache.get("entry")
    if not entry or entry[0] is not cells:
        by_sheet = {}
        for node, cell in cells.items():
            if cell["formula"] and _TOTAL_RE.match(cell["formula"]):
                by_sheet.setdefault(node[0], []).append(node)
        index = {}
        for sheet, nodes in by_sheet.items():
            nodes.sort(key=lambda n: (n[1], n[2]))
            index[sheet] = ([n[1] for n in nodes], nodes)
        entry = (cells, index)
        _totals_cache["entry"] = entry
    index = entry[1]
    found = []
    for (s, r1, c1, r2, c2) in ranges:
        rows, nodes = index.get(s, ((), ()))
        ra = 0 if r1 is None else min(r1, r2)
        rb = 1048575 if r1 is None else max(r1, r2)
        ca, cb = min(c1, c2), max(c1, c2)
        lo = bisect.bisect_left(rows, ra)
        hi = bisect.bisect_right(rows, rb)
        taken = 0
        for node in nodes[lo:hi]:
            if ca <= node[2] <= cb:
                found.append(node)
                taken += 1
                if taken >= 4:
                    break
    for node in singles:
        cell = cells.get(node)
        if cell and cell["formula"] and _TOTAL_RE.match(cell["formula"]):
            found.append(node)
    return sorted(set(found))[:4]


class _RangeBucket:
    """Ranges of one column: segment tree over rows.

    Point query (row r): returns the ranges covering r not yet
    exhausted in this visit, marking them exhausted. Each range
    is returned once per visit: the downstream of a table cited
    by 50,000 formulas costs O(50,000), not O(cells x formulas).
    """

    def __init__(self, entries):
        # entries: [(r1, r2, c1, c2, nodi, uid)]
        self.entries = entries
        coords = sorted({e[0] for e in entries}
                        | {e[1] + 1 for e in entries})
        self.coords = coords
        self.tree = [[] for _ in range(4 * max(1, len(coords)))]
        for idx, e in enumerate(entries):
            self._insert(1, 0, len(coords) - 1,
                         bisect.bisect_left(coords, e[0]),
                         bisect.bisect_left(coords, e[1] + 1) - 1, idx)

    def _insert(self, node, lo, hi, qlo, qhi, idx):
        if qlo > hi or qhi < lo:
            return
        if qlo <= lo and hi <= qhi:
            self.tree[node].append(idx)
            return
        mid = (lo + hi) // 2
        self._insert(node * 2, lo, mid, qlo, qhi, idx)
        self._insert(node * 2 + 1, mid + 1, hi, qlo, qhi, idx)

    def query_entries(self, r, c, out):
        """uids of the ranges covering (r, c)."""
        if not self.entries or r < self.coords[0] \
                or r >= self.coords[-1]:
            return
        leaf = bisect.bisect_right(self.coords, r) - 1
        node, lo, hi = 1, 0, len(self.coords) - 1
        while True:
            for idx in self.tree[node]:
                e = self.entries[idx]
                if e[2] <= c <= e[3]:
                    out.add(e[5])
            if lo == hi:
                return
            mid = (lo + hi) // 2
            if leaf <= mid:
                node, hi = node * 2, mid
            else:
                node, lo = node * 2 + 1, mid + 1

    def query(self, r, c, exhausted, out):
        if not self.entries or r < self.coords[0] \
                or r >= self.coords[-1]:
            return
        leaf = bisect.bisect_right(self.coords, r) - 1
        node, lo, hi = 1, 0, len(self.coords) - 1
        while True:
            for idx in self.tree[node]:
                e = self.entries[idx]
                if e[5] not in exhausted and e[2] <= c <= e[3]:
                    exhausted.add(e[5])
                    out.update(e[4])
            if lo == hi:
                return
            mid = (lo + hi) // 2
            if leaf <= mid:
                node, hi = node * 2, mid
            else:
                node, lo = node * 2 + 1, mid + 1


_graph_cache = {}


def _graph(cells, named):
    """Dependencies without materialising ranges.

    Returns (deps_err, rev_singles, buckets):
    deps_err node->cited error cells; rev_singles cell->formulas
    citing it singly; buckets (sheet, column)->_RangeBucket of
    the distinct cited ranges (column None = wide ranges).
    """
    entry = _graph_cache.get("entry")
    if entry and entry[0] is cells and entry[1] is named:
        return entry[2]
    errors = {n for n, cell in cells.items() if cell["error"]}
    deps_err, rev_singles = {}, defaultdict(set)
    range_nodes = {}
    for node, cell in cells.items():
        if not cell["formula"]:
            deps_err[node] = set()
            continue
        singles, ranges, covered = parse_refs(
            cell["formula"], node[0], cells, named)
        deps_err[node] = covered & errors
        for target in singles:
            if target in cells:
                rev_singles[target].add(node)
        for (s, r1, c1, r2, c2) in ranges:
            ra = 0 if r1 is None else min(r1, r2)
            rb = 1048575 if r1 is None else max(r1, r2)
            key = (s, ra, min(c1, c2), rb, max(c1, c2))
            range_nodes.setdefault(key, set()).add(node)
    buckets = {}
    range_entries = [None] * len(range_nodes)
    grouped = defaultdict(list)
    for uid, ((s, ra, ca, rb, cb), nodes) in enumerate(
            range_nodes.items()):
        entry_r = (ra, rb, ca, cb, frozenset(nodes), uid)
        range_entries[uid] = (s, entry_r)
        if cb - ca + 1 <= 64:
            for c in range(ca, cb + 1):
                grouped[(s, c)].append(entry_r)
        else:
            grouped[(s, None)].append(entry_r)
    for key, entries in grouped.items():
        buckets[key] = _RangeBucket(entries)
    graph = (deps_err, rev_singles, buckets, range_entries)
    _graph_cache["entry"] = (cells, named, graph)
    return graph


def _downstream(cells, named, starts):
    """Downstream formulas of starts (starts excluded), via ranges."""
    _, rev_singles, buckets, _ = _graph(cells, named)
    starts = set(starts)
    seen, frontier, exhausted = set(), list(starts), set()
    while frontier:
        nxt = []
        for node in frontier:
            found = set(rev_singles.get(node, ()))
            bucket = buckets.get((node[0], node[2]))
            if bucket:
                bucket.query(node[1], node[2], exhausted, found)
            wide = buckets.get((node[0], None))
            if wide:
                wide.query(node[1], node[2], exhausted, found)
            for dep in found:
                if dep not in seen and dep not in starts:
                    seen.add(dep)
                    nxt.append(dep)
        frontier = nxt
    return seen



def _direct_precedents(cells, named, node, cap=200):
    cell = cells.get(node) or {}
    if not cell.get("formula"):
        return []
    singles, ranges, _covered = parse_refs(
        cell["formula"], node[0], cells, named)
    out, seen = [], set()
    for t in singles:
        if t != node and t not in seen:
            seen.add(t); out.append(t)
    for (sh, r1, c1, r2, c2) in ranges:
        ra = 0 if r1 is None else min(r1, r2)
        rb = 1048575 if r1 is None else max(r1, r2)
        ca, cb = min(c1, c2), max(c1, c2)
        inside = [n for n in cells
                  if n[0] == sh and ra <= n[1] <= rb
                  and ca <= n[2] <= cb]
        # Existing cells in the range, capped; empty range:
        # its corners still show where the formula reads.
        for t in sorted(inside)[:cap] or \
                [(sh, ra, ca), (sh, min(rb, ra + 999), cb)]:
            if t != node and t not in seen and len(out) < cap:
                seen.add(t); out.append(t)
    return out[:cap]


def _direct_dependents(cells, named, node, cap=200):
    _deps, rev, buckets, _re = _graph(cells, named)
    found = set(rev.get(node, ()))
    exhausted = set()
    bucket = buckets.get((node[0], node[2]))
    if bucket:
        bucket.query(node[1], node[2], exhausted, found)
    wide = buckets.get((node[0], None))
    if wide:
        wide.query(node[1], node[2], exhausted, found)
    return sorted(found - {node})[:cap]


def trace_edges(cells, named, node, kind, cap=500):
    """40: edges (from_node, to_node) to draw as own arrows.

    precedents: direct precedents -> node.
    dependents: node -> direct dependents.
    error: upstream error chain to the root cause(s), plus
    the roots' own precedents (native red/blue dots: sheet
    28 B2 -> B3 -> B4 -> B5). Cycle-safe, capped.
    """
    if node not in cells:
        return []
    if kind == "precedents":
        return [(t, node) for t in
                _direct_precedents(cells, named, node)]
    if kind == "dependents":
        return [(node, t) for t in
                _direct_dependents(cells, named, node)]
    if kind != "error":
        return []
    edges, seen_e, seen_n = [], set(), {node}
    frontier = [node]
    while frontier and len(edges) < cap:
        nxt = []
        for n in frontier:
            prec = _direct_precedents(cells, named, n)
            err_prec = [t for t in prec
                        if (cells.get(t) or {}).get("error")]
            # Root of the chain: also show what feeds it.
            show = err_prec or prec
            for t in show:
                if (t, n) not in seen_e:
                    seen_e.add((t, n)); edges.append((t, n))
            for t in err_prec:
                if t not in seen_n:
                    seen_n.add(t); nxt.append(t)
        frontier = nxt
    return edges[:cap]


class _Downstream:
    """Downstream counts and first cells, for many queries.

    Auxiliary graph: vertices = formulas + distinct range nodes.
    Edges: cell -> ranges covering it, range -> formulas citing
    it, cell -> formulas citing it singly. SCC + bitset DP over
    components: a table cited by 50,000 formulas collapses into
    one component and every count is immediate, instead of a
    50,000-node BFS for every reported problem. If the bitset
    memory estimate is excessive, fall back to per-query BFS
    (local downstream in huge files).
    """

    def __init__(self, cells, named, progress=None, query_nodes=None):
        self.cells, self.named = cells, named
        _, rev_singles, buckets, range_entries = _graph(cells, named)
        self.rev_singles, self.buckets = rev_singles, buckets
        self.formulas = sorted(n for n, c in cells.items()
                               if c["formula"])
        self.findex = {n: i for i, n in enumerate(self.formulas)}
        # Extra vertices for non-formula cells that will be
        # queried (problems on value/text cells, conditional
        # rules...): without them, each one launched a full BFS
        # on the downstream graph (500 problems = tens of seconds).
        self.extra_nodes = sorted(
            n for n in (query_nodes or ())
            if n in cells and n not in self.findex)
        self.extra_index = {n: len(self.formulas) + len(range_entries) + i
                            for i, n in enumerate(self.extra_nodes)}
        n_ranges = len(range_entries)
        adj = [[] for _ in range(len(self.formulas) + n_ranges
                                 + len(self.extra_nodes))]
        for uid, (sheet, entry) in enumerate(range_entries):
            adj[len(self.formulas) + uid] = [
                self.findex[n] for n in entry[4]]
        for node in self.formulas:
            v = self.findex[node]
            uids = set()
            bucket = buckets.get((node[0], node[2]))
            if bucket:
                bucket.query_entries(node[1], node[2], uids)
            wide = buckets.get((node[0], None))
            if wide:
                wide.query_entries(node[1], node[2], uids)
            adj[v] = [len(self.formulas) + u for u in uids]
            adj[v] += [self.findex[n]
                       for n in rev_singles.get(node, ())]
        for node in self.extra_nodes:
            v = self.extra_index[node]
            uids = set()
            bucket = buckets.get((node[0], node[2]))
            if bucket:
                bucket.query_entries(node[1], node[2], uids)
            wide = buckets.get((node[0], None))
            if wide:
                wide.query_entries(node[1], node[2], uids)
            adj[v] = [len(self.formulas) + u for u in uids]
            adj[v] += [self.findex[n]
                       for n in rev_singles.get(node, ())]
        self.adj = adj
        comps = self._scc(adj)
        self.comp_of = [0] * len(adj)
        for ci, comp in enumerate(comps):
            for v in comp:
                self.comp_of[v] = ci
        # Successors per component; a component with no formulas of
        # its own and a single successor shares its bitset
        # (no copy): the memory estimate counts only the
        # components that actually materialise a bitset.
        succs, own_list = [], []
        for ci, comp in enumerate(comps):
            succ, own = set(), []
            for v in comp:
                if v < len(self.formulas):
                    own.append(v)
                for w in adj[v]:
                    cw = self.comp_of[w]
                    if cw != ci:
                        succ.add(cw)
            succs.append(succ)
            own_list.append(own)
        materializing = sum(1 for ci in range(len(comps))
                            if own_list[ci] or len(succs[ci]) != 1)
        est = materializing * (len(self.formulas) // 8 + 1)
        self.bits = None
        self.comp_count = None
        self.comp_first = None
        if est <= 256_000_000:
            own = [0] * len(comps)
            for ci, vs in enumerate(own_list):
                b = 0
                for v in vs:
                    b |= 1 << v
                own[ci] = b
            # Tarjan emits SCCs from sinks upward: a component's
            # successors have already been processed.
            bits = [0] * len(comps)
            for ci in range(len(comps)):
                if not own[ci] and len(succs[ci]) == 1:
                    bits[ci] = bits[next(iter(succs[ci]))]
                    continue
                b = own[ci]
                for cw in succs[ci]:
                    b |= bits[cw]
                bits[ci] = b
            self.bits = bits
        else:
            # Full bitsets too large: exact downstream counts
            # per component with DP over blocks of formula indices
            # (4096-bit bitsets, bounded memory, OR in C).
            # Without this, every reported problem launched a BFS
            # over the whole graph: quadratic on large chains/tables
            # (stuck at 87% in the field).
            n_formulas = len(self.formulas)
            block = 4096
            n_blocks = (n_formulas + block - 1) // block
            if len(comps) * max(1, n_blocks) <= 40_000_000:
                comp_count = [0] * len(comps)
                comp_first = [[] for _ in comps]
                # own formulas per component, already sorted
                for b0 in range(0, n_formulas, block):
                    b1 = min(n_formulas, b0 + block)
                    bits = [0] * len(comps)
                    counts = [0] * len(comps)
                    for ci in range(len(comps)):
                        own = [v - b0 for v in own_list[ci]
                               if b0 <= v < b1]
                        succ = succs[ci]
                        if not own and len(succ) == 1:
                            cw = next(iter(succ))
                            bits[ci] = bits[cw]
                            counts[ci] = counts[cw]
                        elif not succ and not own:
                            pass
                        else:
                            b = 0
                            for v in own:
                                b |= 1 << v
                            for cw in succ:
                                b |= bits[cw]
                            bits[ci] = b
                            counts[ci] = b.bit_count()
                        comp_count[ci] += counts[ci]
                        if len(comp_first[ci]) < 8 and bits[ci]:
                            bb = bits[ci]
                            while bb and len(comp_first[ci]) < 8:
                                lsb = bb & -bb
                                comp_first[ci].append(
                                    b0 + lsb.bit_length() - 1)
                                bb ^= lsb
                    if progress is not None:
                        progress(0.5 + 0.5 * b1 / max(1, n_formulas))
                self.comp_count = comp_count
                self.comp_first = [tuple(x) for x in comp_first]
        self._bfs_cache = {}
        self._count_cache = {}
        self._comp_cache = {}

    @staticmethod
    def _scc(adj):
        index = [-1] * len(adj)
        low = [0] * len(adj)
        on_stack = [False] * len(adj)
        stack, comps, counter = [], [], [0]
        for start in range(len(adj)):
            if index[start] != -1:
                continue
            work = [(start, 0)]
            while work:
                v, pi = work[-1]
                if pi == 0:
                    index[v] = low[v] = counter[0]
                    counter[0] += 1
                    stack.append(v)
                    on_stack[v] = True
                recurse = False
                for i in range(pi, len(adj[v])):
                    w = adj[v][i]
                    if index[w] == -1:
                        work[-1] = (v, i + 1)
                        work.append((w, 0))
                        recurse = True
                        break
                    if on_stack[w]:
                        low[v] = min(low[v], index[w])
                if recurse:
                    continue
                work.pop()
                if work:
                    parent = work[-1][0]
                    low[parent] = min(low[parent], low[v])
                if low[v] == index[v]:
                    comp = []
                    while True:
                        w = stack.pop()
                        on_stack[w] = False
                        comp.append(w)
                        if w == v:
                            break
                    comps.append(comp)
        return comps

    def _bits_for(self, starts):
        b = 0
        for node in starts:
            v = self.findex.get(node)
            if v is not None:
                b |= self.bits[self.comp_of[v]]
            else:
                # non-formula cell: direct dependents
                for dep in self.rev_singles.get(node, ()):
                    b |= self.bits[self.comp_of[self.findex[dep]]]
                uids = set()
                bucket = self.buckets.get((node[0], node[2]))
                if bucket:
                    bucket.query_entries(node[1], node[2], uids)
                wide = self.buckets.get((node[0], None))
                if wide:
                    wide.query_entries(node[1], node[2], uids)
                for u in uids:
                    b |= self.bits[self.comp_of[
                        len(self.formulas) + u]]
        for node in starts:
            v = self.findex.get(node)
            if v is not None:
                b &= ~(1 << v)
        return b

    def count_first(self, starts, exclude=(), first=6):
        """(downstream count, first `first` cells in order)."""
        starts = set(starts)
        cache_key = (frozenset(starts), frozenset(exclude), first)
        hit = self._count_cache.get(cache_key)
        if hit is not None:
            return hit
        result = self._count_first(starts, exclude, first)
        self._count_cache[cache_key] = result
        return result

    def _count_first(self, starts, exclude=(), first=6):
        if self.bits is not None and len(starts) == 1 and not exclude:
            node = next(iter(starts))
            v = self.findex.get(node)
            if v is None and node in self.extra_index:
                comp = self.comp_of[self.extra_index[node]]
                b = self.bits[comp]
                shown = []
                bb = b
                while bb and len(shown) < first:
                    lsb = bb & -bb
                    shown.append(self.formulas[lsb.bit_length() - 1])
                    bb ^= lsb
                return b.bit_count(), shown
            if v is not None:
                comp = self.comp_of[v]
                base = self._comp_cache.get(comp)
                if base is None:
                    b = self.bits[comp]
                    shown = []
                    bb = b
                    while bb and len(shown) < 7:
                        lsb = bb & -bb
                        shown.append(
                            self.formulas[lsb.bit_length() - 1])
                        bb ^= lsb
                    base = (b.bit_count(), shown,
                            bool(b >> v & 1))
                    self._comp_cache[comp] = base
                count, shown, _ = base
                if self.bits[comp] >> v & 1:
                    count -= 1
                shown = [n for n in shown if n != node][:first]
                return count, shown
        if self.bits is not None:
            b = self._bits_for(starts)
            for node in exclude:
                v = self.findex.get(node)
                if v is not None:
                    b &= ~(1 << v)
            count = b.bit_count()
            shown = []
            while b and len(shown) < first:
                lsb = b & -b
                shown.append(self.formulas[lsb.bit_length() - 1])
                b ^= lsb
            return count, shown
        if self.comp_count is not None and len(starts) == 1 \
                and not exclude and first <= 7:
            node = next(iter(starts))
            v = self.findex.get(node)
            if v is not None:
                comp = self.comp_of[v]
                shown = [self.formulas[i]
                         for i in self.comp_first[comp] if i != v]
                return self.comp_count[comp] - 1, shown[:first]
            if node in self.extra_index:
                comp = self.comp_of[self.extra_index[node]]
                shown = [self.formulas[i]
                         for i in self.comp_first[comp]]
                return self.comp_count[comp], shown[:first]
        key = frozenset(starts)
        if key not in self._bfs_cache:
            self._bfs_cache[key] = _downstream(
                self.cells, self.named, starts)
        down = sorted(self._bfs_cache[key] - set(exclude))
        return len(down), down[:first]


_downstream_cache = {}


def _downstream_info(cells, named, progress=None, query_nodes=None):
    entry = _downstream_cache.get("entry")
    if entry and entry[0] is cells and entry[1] is named:
        have = set(entry[2].extra_nodes)
        want = {n for n in (query_nodes or ())
                if n in cells and n not in entry[2].findex}
        if want <= have:
            return entry[2]
        query_nodes = want | have
    entry = (cells, named, _Downstream(cells, named, progress=progress,
                                       query_nodes=query_nodes))
    _downstream_cache["entry"] = entry
    return entry[2]


def _parse_refs(formula, sheet, cells, named):
    """References of a formula.

    Returns (singles, ranges, covered_cells):
    singles = [(sheet, row, col)], ranges = [(sheet, r1, c1, r2, c2)]
    with row None for a whole column, covered_cells = cited existing nodes.
    """
    body = _strip_strings(formula)
    singles, ranges, covered, spans = [], [], set(), []

    special = _special_index(cells)

    def expand(sheet_, r1, c1, r2, c2):
        # covered is only needed for special cells (error, merged,
        # SUM/SUBTOTAL/AVERAGE totals): expanding every range over
        # all cells exploded with lookup tables cited by
        # thousands of formulas (OOM on real files). _graph rebuilds
        # the full downstream dependencies from the ranges,
        # without materialising them.
        ca, cb = min(c1, c2), max(c1, c2)
        if r1 is None:
            ra, rb = 0, 1048575
        else:
            ra, rb = min(r1, r2), max(r1, r2)
        rows, nodes = special.get(sheet_, ((), ()))
        lo = bisect.bisect_left(rows, ra)
        hi = bisect.bisect_right(rows, rb)
        for node in nodes[lo:hi]:
            if ca <= node[2] <= cb:
                covered.add(node)

    for m in RANGE_RE.finditer(body):
        e1, e2 = _endpoint(m.group(1), sheet), _endpoint(m.group(2), sheet)
        if not e1 or not e2:
            continue
        # a true range has rows in both ends or in neither (whole column)
        if (e1[2] is None) != (e2[2] is None):
            continue
        # the second end inherits the first one's sheet ($Data.A1:B8)
        sheet_r = e1[0] or e2[0] or sheet
        spans.append(m.span())
        ranges.append((sheet_r, e1[2], e1[1], e2[2], e2[1]))
        expand(sheet_r, e1[2], e1[1], e2[2], e2[1])

    for m in SINGLE_RE.finditer(body):
        if any(a <= m.start() < b for a, b in spans):
            continue
        target_sheet = m.group(1) or m.group(2) or sheet
        r, c = int(m.group(4)) - 1, col_index(m.group(3))
        if r > 1048575 or c > 16383:
            continue
        singles.append((target_sheet, r, c))
        if (target_sheet, r, c) in _special_set(cells):
            covered.add((target_sheet, r, c))

    # With thousands of defined names, searching each one in every
    # formula is quadratic: intersect the formula tokens with
    # the name index (cache on the identity of named).
    _named_items = []
    if named:
        entry = _named_index_cache.get("entry")
        if not entry or entry[0] is not named:
            token_named, other_named = {}, []
            for idx, (name, content) in enumerate(named.items()):
                if re.fullmatch(r"[A-Za-z_][\w.]*", name):
                    token_named[name] = (idx, content)
                else:
                    other_named.append((idx, name, content))
            entry = (named, token_named, other_named)
            _named_index_cache["entry"] = entry
        _tokens = set(re.findall(r"[A-Za-z_][\w.]*", body))
        _matched = [(entry[1][tok][0], tok, entry[1][tok][1])
                    for tok in _tokens if tok in entry[1]]
        _matched += entry[2]
        _named_items = [(name, content)
                        for _, name, content in sorted(_matched)]
    for name, content in _named_items:
        if content and _named_re(name).search(body):
            parts = content.split(":")
            eps = [_endpoint(p, sheet) for p in parts]
            if all(eps):
                if len(eps) == 1 and eps[0][2] is not None:
                    node = (eps[0][0] or sheet, eps[0][2], eps[0][1])
                    singles.append(node)
                    if node in _special_set(cells):
                        covered.add(node)
                elif len(eps) >= 2:
                    sheet_n = eps[0][0] or eps[-1][0] or sheet
                    ranges.append((sheet_n, eps[0][2], eps[0][1],
                                   eps[-1][2], eps[-1][1]))
                    expand(sheet_n, eps[0][2], eps[0][1],
                           eps[-1][2], eps[-1][1])
    return singles, ranges, covered


_parse_cache = {}
_named_index_cache = {}


def parse_refs(formula, sheet, cells, named):
    """Cached parse_refs: analyse/grouped/structured/performance
    parse the same formulas; the cache lives as long as the
    document (key on the identity of cells/named, references
        kept alive)."""
    entry = _parse_cache.get("entry")
    if not entry or entry[0] is not cells or entry[1] is not named:
        entry = (cells, named, {})
        _parse_cache["entry"] = entry
    cache = entry[2]
    key = (formula, sheet)
    hit = cache.get(key)
    if hit is None:
        hit = _parse_refs(formula, sheet, cells, named)
        if len(cache) < 200000:
            cache[key] = hit
    return hit


@functools.lru_cache(maxsize=100000)
def normalize_formula(formula):
    body = _strip_strings(formula)
    return re.sub(r"(\$?[A-Z]{1,3})\$?\d+(?![\w(])", r"\1#", body)


_analyse_cache = {}


def analyse(cells, named, hidden, extra=None, lang="it",
            progress=None):
    lang = normalize_lang(lang)
    extra = extra or {}
    # grouped_report and structured_rows ask for the same analysis
    # on the same objects: reuse it instead of recomputing.
    # Identity, with references kept alive in the entry: keying on
    # id() alone is unsafe, a freed temporary extra/named/hidden
    # dict can have its id reused by the next call's dict and the
    # stale result would be returned (field failure 1 Jan 2027 on
    # Windows: ;;; test got the previous call's format-hides row,
    # partial-hide test got the previous invisible row).
    hit = _analyse_cache.get("entry")
    if hit and hit[0] is cells and hit[1] is named and \
            hit[2] is hidden and hit[3] is extra and \
            hit[4] == lang and hit[5] == len(cells) and \
            hit[6] == extra.get("include_globals", True):
        return list(hit[7])
    result = _analyse(cells, named, hidden, extra, lang, progress)
    _analyse_cache["entry"] = (cells, named, hidden, extra, lang,
                                len(cells),
                                extra.get("include_globals", True),
                                result)
    return list(result)


_hidden_sorted_cache = {}


def _sorted_hidden(mapping, sheet):
    entry = _hidden_sorted_cache.get("entry")
    if not entry or entry[0] is not mapping:
        entry = (mapping, {})
        _hidden_sorted_cache["entry"] = entry
    if sheet not in entry[1]:
        entry[1][sheet] = sorted(mapping.get(sheet, ()))
    return entry[1][sheet]


def _cond_candidate_pairs(rules, expand=0):
    """Pairs (i, j), i<j, of rules on the same sheet with overlapping
    ranges (expand=0) or also adjacent ones (expand=1), in
    original order. With thousands of rules the full pairwise
    comparison is quadratic and blocks the analysis; sweep over
        rows here."""
    by_sheet = defaultdict(list)
    for i, rule in enumerate(rules):
        for (r1, c1, r2, c2) in rule.get("ranges") or []:
            by_sheet[rule.get("sheet")].append(
                (min(r1, r2), max(r1, r2), min(c1, c2), max(c1, c2), i))
    pairs = set()
    for entries in by_sheet.values():
        entries.sort()
        active = []
        for ra, rb, ca, cb, i in entries:
            active = [e for e in active if e[1] + expand >= ra]
            for ea, eb, eca, ecb, j in active:
                if j != i and eca - expand <= cb and ca - expand <= ecb:
                    pairs.add((min(i, j), max(i, j)))
            active.append((ra, rb, ca, cb, i))
    return sorted(pairs)


def _analyse(cells, named, hidden, extra, lang, progress=None):
    """Flat list: [(severity, where, kind, detail, node_or_None)]."""
    problems = []
    sheets = defaultdict(dict)
    for (sheet, r, c), cell in cells.items():
        sheets[sheet][(r, c)] = cell
    all_formulas = []
    # 44 sub 5 pre-pass: numeric text that a sum silently skips.
    # Specific finding (below, formats block) replaces the generic
    # number-as-text one when the cell carries a text (@) format
    # or sits in a mostly numeric column; a lone numeric label
    # keeps only the generic finding.
    _fmt_of = {}
    for _n5, _f5 in extra.get("formats") or []:
        _fmt_of.setdefault(_n5, _f5)
    _num_col = Counter()
    for (_s5, _r5, _c5), _cell5 in cells.items():
        if not _cell5.get("error") and _cell5.get("type") != "TEXT":
            _num_col[(_s5, _c5)] += 1
    # 45 sub 1: a leading-zero code kept as text (00123) is
    # intentional: converting it to a number would lose the
    # zero, so it is never number-as-text / sub 5.
    def _is_code_text(cell_c):
        return cell_c.get("type") == "TEXT" and \
            not cell_c.get("formula") and \
            bool(re.fullmatch(r"0\d+", (cell_c.get("text") or "").strip()))
    _sub5_nodes = set()
    for _n5, _cell5 in cells.items():
        if _cell5.get("formula") or _cell5.get("type") != "TEXT" or \
                _cell5.get("error") or _is_code_text(_cell5):
            continue
        if not NUMBER_RE.match((_cell5.get("text") or "").strip()):
            continue
        if is_text_format(_fmt_of.get(_n5, "")) or \
                _num_col[(_n5[0], _n5[2])] >= 3:
            _sub5_nodes.add(_n5)

    _total = max(1, len(cells))
    def _prog(frac):
        if progress is not None:
            progress(max(0.0, min(1.0, frac)))
    # 42: value breaking its own validation rule (sheet 29:
    # B3=5 with whole-number 1..3 gave no finding at all).
    # Only rules we can evaluate exactly: numeric constants,
    # whole/decimal/date/time/text-length. List/range/custom
    # rules are left to the native Mark Invalid Data circles.
    def _num(txt):
        try:
            return float(str(txt).strip().replace(",", ".")
                         .lstrip("="))
        except Exception:
            return None
    for entry_v in extra.get("validations") or []:
        if len(entry_v) < 5:
            continue
        sheet_v, where_v = entry_v[0], entry_v[1]
        ranges_v = entry_v[3] or []
        vtype, vop, vf1, vf2 = entry_v[4]
        if vtype not in ("WHOLE", "DECIMAL", "DATE", "TIME",
                         "TEXTLEN", "TEXT_LENGTH", "TEXT_LEN") or not ranges_v:
            continue
        r_v, c_v = ranges_v[0][0], ranges_v[0][1]
        cell_v = cells.get((sheet_v, r_v, c_v))
        if not cell_v or cell_v.get("error"):
            continue
        if vtype in ("TEXTLEN", "TEXT_LENGTH", "TEXT_LEN"):
            value_v = len(cell_v.get("text") or "")
            shown_v = str(value_v)
        elif cell_v.get("type") == "TEXT" and not cell_v.get("formula"):
            continue
        else:
            value_v = cell_v.get("value") or 0
            shown_v = f"{value_v:g}"
        lo_v, hi_v = _num(vf1), _num(vf2)
        if lo_v is None:
            continue
        bad_v = False
        if vtype == "WHOLE" and abs(value_v - round(value_v)) > 1e-9:
            bad_v = True
        if vop == "EQUAL":
            bad_v = bad_v or value_v != lo_v
        elif vop == "NOT_EQUAL":
            bad_v = bad_v or value_v == lo_v
        elif vop == "GREATER":
            bad_v = bad_v or not value_v > lo_v
        elif vop == "GREATER_EQUAL":
            bad_v = bad_v or not value_v >= lo_v
        elif vop == "LESS":
            bad_v = bad_v or not value_v < lo_v
        elif vop == "LESS_EQUAL":
            bad_v = bad_v or not value_v <= lo_v
        elif vop in ("BETWEEN", "NOT_BETWEEN") and hi_v is not None:
            inside = lo_v <= value_v <= hi_v
            bad_v = bad_v or (not inside if vop == "BETWEEN"
                              else inside)
        if bad_v:
            rule_v = f"{vf1}..{vf2}" if hi_v is not None and \
                vop in ("BETWEEN", "NOT_BETWEEN") else str(vf1)
            problems.append(
                ("SOSPETTO", f"{sheet_v}!{where_v}",
                 tr(lang, "kind_invalid_data"),
                 tr(lang, "detail_invalid_data",
                    value=shown_v, rule=rule_v),
                 (sheet_v, r_v, c_v)))
    for _i, node in enumerate(sorted(cells)):
        if _i % 2000 == 0:
            _prog(0.68 * _i / _total)
        sheet, r, c = node
        cell = cells[node]
        where, formula, text = where_of(node), cell["formula"], cell["text"]
        disp = display_formula(cell)
        if formula:
            all_formulas.append(formula)
        is_error = bool(cell["error"])
        if is_error:
            hint = ERROR_HINT_CODES.get(cell["error"])
            kind = tr(lang, "kind_error_value")
            if hint:
                kind += f" ({tr(lang, hint)})"
            problems.append(("ERRORE", where, kind,
                             f"{text}  {tr(lang, 'formula_label')}: "
                             f"{disp or '-'}", node))
        if formula and ("#REF" in formula or "#RIF" in formula):
            problems.append(("ERRORE", where,
                             tr(lang, "kind_broken_ref_formula"),
                             disp, node))
        if formula and ("[" in formula or "file:" in formula
                        or re.search(r"\b(DDE|WEBSERVICE)\s*\(", formula)):
            problems.append(("COLLEGAMENTO", where,
                             tr(lang, "kind_external_link"),
                             disp, node))
        if not formula and cell["type"] == "TEXT" and \
                node not in _sub5_nodes and not _is_code_text(cell) and \
                NUMBER_RE.match(text.strip()):
            problems.append(("SOSPETTO", where,
                             tr(lang, "kind_number_as_text"),
                             repr(text.strip()), node))
        if not formula and cell["type"] == "TEXT" and DATE_TEXT_RE.match(text.strip()):
            problems.append(("SOSPETTO", where,
                             tr(lang, "kind_date_as_text"),
                             repr(text.strip()), node))
        if formula:
            for fn in sorted(set(VOLATILE_RE.findall(formula))):
                problems.append(("INFO", where, tr(lang, "kind_volatile_fn"),
                                 f"{fn_name(fn, lang)} in {disp}", node))
            singles, ranges, covered = parse_refs(formula, sheet, cells, named)
            # formula without references: a disguised constant. Excluded:
            # legitimate volatile/no-argument ones (TODAY, NOW, RAND,
            # NA, ROW/COLUMN with no argument, PI...),
            # error cells (already reported) and single literals.
            if not is_error and not singles and not ranges and \
                    "[" not in formula and "#" not in formula and \
                    "file:" not in formula:
                body_nr = _strip_strings(formula)
                fns_nr = set(re.findall(r"\b([A-Z][A-Z0-9.]*)\s*\(",
                                        body_nr.upper()))
                legit_nr = {"TODAY", "NOW", "RAND", "RANDBETWEEN", "NA",
                            "TRUE", "FALSE", "PI", "ROW", "COLUMN",
                            "INDIRECT", "OFFSET", "CELL", "INFO"}
                has_op = bool(re.search(r"[+\-*/^&=<>]", body_nr[1:]))
                if not (fns_nr & legit_nr) and (fns_nr or has_op):
                    problems.append(
                        ("INFO", where, tr(lang, "kind_no_ref_formula"),
                         tr(lang, "detail_no_ref_formula", formula=disp),
                         node))
            for (s2, r1, c1, r2, c2) in ranges:
                if r1 is None:
                    problems.append(("SOSPETTO", where,
                                     tr(lang, "kind_whole_column"),
                                     disp, node))
                    break
            _hidden_dep_done = set()
            for (s2, r1, c1, r2, c2) in ranges:
                if s2 in hidden and s2 != sheet and \
                        s2 not in _hidden_dep_done:
                    _hidden_dep_done.add(s2)
                    problems.append(("INFO", where,
                                     tr(lang, "kind_hidden_sheet_dep"),
                                     f"{s2}!{col_name(min(c1, c2))}"
                                     f"{(min(r1, r2) + 1) if r1 is not None else ''}",
                                     node))
            for target in singles:
                if target[0] in hidden and target[0] != sheet and \
                        target[0] not in _hidden_dep_done:
                    _hidden_dep_done.add(target[0])
                    problems.append(("INFO", where,
                                     tr(lang, "kind_hidden_sheet_dep"),
                                     where_of(target), node))
                if target[0] in sheets and target not in cells:
                    problems.append(("SOSPETTO", where,
                                     tr(lang, "kind_empty_cell_ref"),
                                     f"{where_of(target)} in {disp}", node))
            # sum/average excluding an adjacent numeric cell
            for m in re.finditer(r"\b(SUM|AVERAGE)\s*\(([^()]*)\)",
                                 _strip_strings(formula)):
                _, rr, _ = parse_refs(m.group(2), sheet, cells, named)
                for (s2, r1, c1, r2, c2) in rr:
                    if s2 != sheet or c1 != c2 or r1 is None:
                        continue
                    for adj_r, lato in [(max(r1, r2) + 1, "side_after"),
                                        (min(r1, r2) - 1, "side_before")]:
                        adj = sheets[sheet].get((adj_r, c1))
                        if adj and not adj["formula"] and adj["type"] == "VALUE":
                            problems.append(
                                ("SOSPETTO", where,
                                 tr(lang, "kind_sum_excludes",
                                    fn=fn_name(m.group(1), lang),
                                    side=tr(lang, lato)),
                                 tr(lang, "detail_outside",
                                    cell=f"{col_name(c1)}{adj_r + 1}",
                                    value=adj["text"],
                                    rng=f"{col_name(c1)}{min(r1, r2) + 1}:"
                                        f"{col_name(c2)}{max(r1, r2) + 1}"),
                                 node))
            if not is_error:
                body = _strip_strings(formula)
                # lookup/index arguments are not magic numbers
                for _, _, a, b in sorted(find_calls(
                        body, ["VLOOKUP", "HLOOKUP", "MATCH", "INDEX",
                               "FILTER", "SORTBY", "SEQUENCE", "ROW",
                               "COLUMN"]), reverse=True):
                    body = body[:a] + " " + body[b:]
                # code parameters are not embedded constants:
                # SUBTOTAL(9;...) 9 = SUM, AGGREGATE(1;4;...),
                # WEEKDAY(date;2), ROUND(x;2) decimals, etc.
                for fn_c, args_c, a, b in sorted(find_calls(
                        body, ["SUBTOTAL", "AGGREGATE"]), reverse=True):
                    if args_c:
                        pos = body.find(args_c[0], a, b)
                        if pos >= 0:
                            body = body[:pos] + " " + \
                                body[pos + len(args_c[0]):]
                    if fn_c == "AGGREGATE" and len(args_c) > 1:
                        pos = body.find(args_c[1], a, b)
                        if pos >= 0:
                            body = body[:pos] + " " + \
                                body[pos + len(args_c[1]):]
                body = RANGE_RE.sub("", body)
                body = SINGLE_RE.sub("", body)
                magic = [x for x in re.findall(r"(?<![\w$.])(\d+(?:\.\d+)?)(?![\w(])", body)
                         if float(x) not in INNOCUOUS_CONSTANTS]
                if magic:
                    problems.append(("SOSPETTO", where,
                                     tr(lang, "kind_magic_number"),
                                     f"{', '.join(magic)}  in {disp}", node))

            # 1. error masked by IFERROR / IFNA
            if not is_error:
                for fn, args, _, _ in find_calls(formula, ["IFERROR", "IFNA"]):
                    bad = sorted(n for n in covered if cells[n]["error"])
                    if bad:
                        problems.append(
                            ("SOSPETTO", where,
                             tr(lang, "kind_masked_error",
                                fn=fn_name(fn, lang)),
                             tr(lang, "detail_error_precedent",
                                cells=", ".join(where_of(n)
                                                for n in bad[:4]),
                                formula=disp),
                             node))
                        break
            # 2. division by an empty or zero cell
            for m in re.finditer(r"/\s*\(?\s*(" + _END + r")\s*\)?",
                                 _strip_strings(formula)):
                ep = _endpoint(m.group(1), sheet)
                if not ep or ep[2] is None:
                    continue
                target = (ep[0] or sheet, ep[2], ep[1])
                tcell = cells.get(target)
                if tcell is None or (not tcell["error"] and tcell["value"] == 0
                                     and tcell["type"] in ("VALUE", "FORMULA")):
                    problems.append(
                        ("SOSPETTO", where,
                         tr(lang, "kind_division_empty_zero"),
                         tr(lang, "detail_denominator",
                            cell=where_of(target), formula=disp), node))
                    break
            # 3. undeclared approximate lookup
            for fn, args, _, _ in find_calls(
                    formula, ["VLOOKUP", "HLOOKUP", "MATCH"]):
                if fn in ("VLOOKUP", "HLOOKUP"):
                    approx = len(args) < 4 or args[3].strip().upper() in (
                        "TRUE", "1", "VERO")
                else:
                    approx = len(args) < 3 or args[2].strip() != "0"
                if approx:
                    problems.append(
                        ("SOSPETTO", where,
                         tr(lang, "kind_approx_lookup",
                            fn=fn_name(fn, lang)),
                         tr(lang, "detail_exact_not_required",
                            formula=disp), node))
                    break
            # 4. ranges of different sizes (array and dynamic)
            for fn, args, _, _ in find_calls(
                    formula, ["SUMPRODUCT", "MMULT", "FILTER", "SORTBY"]):
                sizes = [_range_size(a, sheet, cells, named) for a in args]
                sizes = [z for z in sizes if z]
                if fn == "MMULT" and len(sizes) >= 2:
                    mismatch = sizes[0][1] != sizes[1][0]
                elif len(sizes) >= 2:
                    mismatch = len(set(sizes)) > 1
                else:
                    mismatch = False
                if mismatch:
                    problems.append(
                        ("SOSPETTO", where,
                         tr(lang, "kind_size_mismatch",
                            fn=fn_name(fn, lang)),
                         tr(lang, "detail_sizes",
                            sizes=", ".join(f"{r}x{c}" for r, c in sizes),
                            formula=disp),
                         node))
                    break
            # 4b. INDEX outside the range
            for fn, args, _, _ in find_calls(formula, ["INDEX"]):
                if len(args) >= 2 and args[1].strip().isdigit():
                    size = _range_size(args[0], sheet, cells, named)
                    if size and int(args[1]) > max(size):
                        problems.append(
                            ("SOSPETTO", where,
                             tr(lang, "kind_index_out_of_range",
                                fn=fn_name(fn, lang)),
                             tr(lang, "detail_index", index=args[1],
                                rows=size[0], cols=size[1], formula=disp),
                             node))
                        break
            # 5. possible double counting in totals
            done_dc = False
            for fn, args, _, _ in find_calls(formula, ["SUM", "AVERAGE"]):
                if done_dc:
                    break
                for arg in args:
                    ss, rr, _ = parse_refs(arg, sheet, cells, named)
                    totals = [n for n in _totals_in(cells, rr, ss)
                              if n != node]
                    if totals:
                        problems.append(
                            ("SOSPETTO", where,
                             tr(lang, "kind_double_count",
                                fn=fn_name(fn, lang)),
                             tr(lang, "detail_includes_total",
                                cells=", ".join(
                                    where_of(n) for n in totals),
                                formula=disp), node))
                        done_dc = True
                        break
            # 6. fragile comparison
            body_cmp = formula
            fragile = None
            if '""' in body_cmp and re.search(r'""\s*[^<>=]*=|=\s*""', body_cmp[1:]):
                fragile = tr(lang, "cmp_empty_string")
            elif re.search(_END + r"\s*=(?![=])\s*" + _END, body_cmp[1:]) and \
                    ("/" in body_cmp or re.search(r"\d+\.\d+", body_cmp)):
                fragile = tr(lang, "cmp_exact_equality")
            if fragile:
                problems.append(("SOSPETTO", where,
                                 tr(lang, "kind_fragile_cmp"),
                                 f"{fragile}  in {disp}", node))
            # 8. formula including itself in the range
            for (s2, r1, c1, r2, c2) in ranges:
                if s2 == sheet and r1 is not None and \
                        min(r1, r2) <= r <= max(r1, r2) and \
                        min(c1, c2) <= c <= max(c1, c2):
                    problems.append(
                        ("ERRORE", where, tr(lang, "kind_self_include"),
                         tr(lang, "detail_range_contains", where=where,
                            formula=disp), node))
                    break
            # 9. spill-range reference (#) on a non-dynamic cell
            for m in re.finditer(
                    r"(?<![\w$.'])(\$?(?:'[^']+'|[A-Za-z_][\w.]*)\.)?"
                    r"\$?([A-Z]{1,3})\$?(\d+)#", _strip_strings(formula)):
                t_sheet = (m.group(1) or "").rstrip(".").strip("$'") or sheet
                target = (t_sheet, int(m.group(3)) - 1, col_index(m.group(2)))
                tcell = cells.get(target)
                dyn = ("FILTER", "SORT", "SORTBY", "UNIQUE", "SEQUENCE",
                       "TAKE", "DROP", "EXPAND", "HSTACK", "VSTACK",
                       "MAP", "SCAN", "BYROW", "BYCOL", "RANDARRAY")
                _tf = (tcell or {}).get("formula") or ""
                _outer = re.match(
                    r"^=\s*(" + "|".join(dyn) + r")\s*\(",
                    _tf.upper())
                if not tcell or not _tf or not _outer:
                    problems.append(
                        ("SOSPETTO", where, tr(lang, "kind_spill_doubt"),
                         tr(lang, "detail_not_dynamic",
                            cell=where_of(target), formula=disp), node))
                    break

    _prog(0.69)
    # column blocks: inconsistent formula and constant among formulas
    for sheet, sheet_cells in sheets.items():
        by_col = defaultdict(list)
        for (r, c), cell in sheet_cells.items():
            by_col[c].append((r, cell))
        for c, items in by_col.items():
            items.sort()
            segments, seg = [], [items[0]]
            for prev, cur in zip(items, items[1:]):
                if cur[0] == prev[0] + 1:
                    seg.append(cur)
                else:
                    segments.append(seg); seg = [cur]
            segments.append(seg)
            for seg in segments:
                formulas = [(r, cell) for r, cell in seg if cell["formula"]]
                if len(formulas) >= 4:
                    patterns = Counter(normalize_formula(cell["formula"])
                                       for _, cell in formulas)
                    common, count = patterns.most_common(1)[0]
                    if count >= len(formulas) - 1:
                        for r, cell in formulas:
                            if normalize_formula(cell["formula"]) != common:
                                node = (sheet, r, c)
                                problems.append(
                                    ("SOSPETTO", where_of(node),
                                     tr(lang, "kind_inconsistent_formula"),
                                     tr(lang, "detail_neighbors_pattern",
                                        formula=cell["formula"],
                                        pattern=common),
                                     node))
                constants = [(r, cell) for r, cell in seg
                             if not cell["formula"] and cell["type"] == "VALUE"]
                if len(seg) >= 5 and len(formulas) >= 3 and constants:
                    patterns = Counter(normalize_formula(cell["formula"])
                                       for _, cell in formulas)
                    common, count = patterns.most_common(1)[0]
                    if count >= len(formulas) - 1:
                        for r, cell in constants:
                            if formulas[0][0] < r < formulas[-1][0]:
                                node = (sheet, r, c)
                                problems.append(
                                    ("SOSPETTO", where_of(node),
                                     tr(lang, "kind_constant_in_block"),
                                     tr(lang, "detail_constant",
                                        value=cell["text"], pattern=common),
                                     node))


    _prog(0.72)
    # ---------- Links ----------
    named_local = extra.get("named_local") or {}
    for sheet_l, local in named_local.items():
        for name, content in local.items():
            if name in named and (named[name] or "") != (content or ""):
                problems.append(
                    ("SOSPETTO", f"{sheet_l}!{name}",
                     tr(lang, "kind_local_shadows"),
                     tr(lang, "detail_local_global", local=content,
                        global_=named[name]), None))
    _include_globals = extra.get("include_globals", True)
    _used_tokens = set(re.findall(
        r"[A-Za-z_][\w.]*", " ".join(all_formulas)))
    _global_items = [(n, c) for n, c in named.items()
                     if _include_globals or n in _used_tokens]
    all_named = _global_items + [
        (f"{sh}!{n}", c) for sh, loc in named_local.items()
        for n, c in loc.items()]
    for name, content in all_named:
        content = content or ""
        if "file:" in content or "[" in content:
            problems.append(("COLLEGAMENTO", name,
                             tr(lang, "kind_named_external"),
                             content, None))
        else:
            eps = [_endpoint(x, None) for x in content.split(":")]
            if len(eps) == 1 and eps[0] and eps[0][0] and eps[0][2] is not None:
                node = (eps[0][0], eps[0][2], eps[0][1])
                if eps[0][0] in sheets and node not in cells:
                    problems.append(("SOSPETTO", name,
                                     tr(lang, "kind_named_empty"),
                                     content, None))

    # ---------- Data ----------
    hidden_rows = extra.get("hidden_rows") or {}
    hidden_cols = extra.get("hidden_cols") or {}
    for _i, node in enumerate(sorted(cells)):
        if _i % 4000 == 0:
            _prog(0.73 + 0.11 * _i / _total)
        sheet, r, c = node
        cell = cells[node]
        if cell.get("is_date") and \
                not is_time_only_format(_fmt_of.get(node, "")) and \
                not (32874 <= cell["value"] <= 73415):  # 1990..2100
            problems.append(("SOSPETTO", where_of(node),
                             tr(lang, "kind_anomalous_date"),
                             tr(lang, "detail_date_outside",
                                text=cell["text"]),
                             node))
        if cell["formula"]:
            _, ranges_h, covered_h = parse_refs(
                cell["formula"], sheet, cells, named)
            for (s2, r1, c1, r2, c2) in ranges_h:
                if r1 is None:
                    continue
                hr_all = _sorted_hidden(hidden_rows, s2)
                hc_all = _sorted_hidden(hidden_cols, s2)
                hr = hr_all[bisect.bisect_left(hr_all, min(r1, r2)):
                            bisect.bisect_right(hr_all, max(r1, r2))]
                hc = hc_all[bisect.bisect_left(hc_all, min(c1, c2)):
                            bisect.bisect_right(hc_all, max(c1, c2))]
                if hr or hc:
                    what = []
                    if hr:
                        what.append(tr(lang, "hidden_rows",
                                       rows=sorted(x + 1 for x in hr)[:5]))
                    if hc:
                        what.append(tr(lang, "hidden_cols",
                                       cols=sorted(col_name(x)
                                                   for x in hc)[:5]))
                    problems.append(
                        ("SOSPETTO", where_of(node),
                         tr(lang, "kind_hidden_range"),
                         f"{', '.join(what)} in {display_formula(cell)}", node))
                    break
            merged_in = [n for n in covered_h if cells[n].get("merged")]
            if merged_in:
                problems.append(
                    ("SOSPETTO", where_of(node),
                     tr(lang, "kind_merged_range"),
                     f"{', '.join(where_of(n) for n in sorted(merged_in)[:4])}"
                     f" in {display_formula(cell)}", node))
    _prog(0.85)
    # duplicates in a key column and outliers, per column
    for sheet, sheet_cells in sheets.items():
        by_col = defaultdict(list)
        for (r, c), cell in sheet_cells.items():
            by_col[c].append((r, cell))
        for c, items in by_col.items():
            items.sort()
            vals = [(r, cell) for r, cell in items
                    if not cell["formula"] and cell["type"] in ("TEXT", "VALUE")
                    and cell["text"].strip()]
            if len(vals) >= 6:
                texts = [cell["text"].strip() for _, cell in vals]
                dup = [t for t, n in Counter(texts).items() if n > 1]
                if dup and len(set(texts)) >= 0.8 * len(texts):
                    rows_by_text = defaultdict(list)
                    for r, cell in vals:
                        rows_by_text[cell["text"].strip()].append(r)
                    for d in dup:  # one entry per duplicated value
                        dup_rows = rows_by_text[d]
                        where_dup = [f"{col_name(c)}{r + 1}"
                                     for r in dup_rows]
                        problems.append(
                            ("SOSPETTO", f"{sheet}!{col_name(c)}",
                             tr(lang, "kind_dup_key"),
                             tr(lang, "detail_repeated",
                                values=f"{d} (×{len(dup_rows)})",
                                cells=", ".join(where_dup[:6])),
                             (sheet, dup_rows[0], c),
                             [(sheet, r, c) for r in dup_rows]))
            nums = [(r, cell["value"]) for r, cell in items
                    if not cell["formula"] and cell["type"] == "VALUE"
                    and not cell.get("is_date")]
            if len(nums) >= 8:
                vs = sorted(v for _, v in nums)
                med = vs[len(vs) // 2]
                dev = sorted(abs(v - med) for v in vs)
                mad = dev[len(dev) // 2] or 1
                for r, v in nums:
                    if abs(v - med) > 10 * mad and abs(v) > 5 * max(1, abs(med)):
                        problems.append(
                            ("SOSPETTO", f"{sheet}!{col_name(c)}{r + 1}",
                             tr(lang, "kind_outlier"),
                             tr(lang, "detail_vs_median",
                                value=f"{v:g}", median=f"{med:g}"),
                             (sheet, r, c)))

    _prog(0.89)
    # ---------- Structure ----------
    for sheet_v in sorted(extra.get("very_hidden") or ()):
        problems.append(("INFO", sheet_v, tr(lang, "kind_very_hidden"),
                         tr(lang, "detail_very_hidden"),
                         None))
    for kind_key, entries in (
            ("cond_format", extra.get("cond_formats") or []),
            ("data_validation", extra.get("validations") or [])):
        for entry_e in entries:
            sheet_e, where_e, formula_e = entry_e[:3]
            ranges_e = entry_e[3] if len(entry_e) > 3 else None
            if formula_e and ("#REF" in formula_e or "#RIF" in formula_e):
                where_full = f"{sheet_e}!{where_e}" if where_e else sheet_e
                if ranges_e and not where_e:
                    r1, c1, r2, c2 = ranges_e[0]
                    where_full = (f"{sheet_e}!{col_name(c1)}{r1 + 1}:"
                                  f"{col_name(c2)}{r2 + 1}")
                prob_e = ("ERRORE", where_full,
                          tr(lang, "kind_broken_ref_in",
                             what=tr(lang, kind_key)),
                          localize_error_tokens(formula_e, lang), None)
                if ranges_e:
                    prob_e = prob_e + (None, [(sheet_e, r1, c1, r2, c2)
                                              for r1, c1, r2, c2
                                              in ranges_e])
                problems.append(prob_e)
    for _i, node in enumerate(sorted(cells)):
        if _i % 4000 == 0:
            _prog(0.90 + 0.03 * _i / _total)
        cell = cells[node]
        if not cell["formula"]:
            continue
        if len(cell["formula"]) > 300:
            problems.append(("INFO", where_of(node),
                             tr(lang, "kind_very_long_formula"),
                             tr(lang, "detail_chars",
                                n=len(cell["formula"]),
                                formula=display_formula(cell)[:60]), node))
        # depth of nested IFs
        depth = max_depth = 0
        for m in re.finditer(r"\bIF\s*\(|[()]", _strip_strings(cell["formula"])):
            tok = m.group(0)
            if tok.startswith("IF"):
                depth += 1
                max_depth = max(max_depth, depth)
            elif tok == ")":
                depth = max(0, depth - 1)
        if max_depth >= 5:
            problems.append(("SOSPETTO", where_of(node),
                             tr(lang, "kind_nested_if",
                                fn=fn_name("IF", lang)),
                             tr(lang, "detail_levels", n=max_depth,
                                formula=display_formula(cell)[:60]), node))
    _prog(0.94)
    # inconsistent mixed references in copied blocks
    for sheet, sheet_cells in sheets.items():
        by_col = defaultdict(list)
        for (r, c), cell in sheet_cells.items():
            if cell["formula"]:
                by_col[c].append((r, cell))
        for c, items in by_col.items():
            items.sort()
            if len(items) < 4:
                continue
            def dollar_pattern(f):
                return re.sub(r"(\$?[A-Z]{1,3})\$?\d+(?![\w(])",
                              lambda m: m.group(0).replace(
                                  re.search(r"\d+", m.group(0)).group(0), "#"),
                              _strip_strings(f))
            pats = [dollar_pattern(cell["formula"]) for _, cell in items]
            patterns = Counter(pats)
            common, count = patterns.most_common(1)[0]
            if count >= len(items) - 1 and count >= 3:
                common_norm = normalize_formula(common.replace("#", "1"))
                for (r, cell), pat in zip(items, pats):
                    if pat != common and \
                            normalize_formula(cell["formula"]) == \
                            common_norm:
                        problems.append(
                            ("SOSPETTO", f"{sheet}!{col_name(c)}{r + 1}",
                             tr(lang, "kind_mixed_refs"),
                             tr(lang, "detail_dollar_schema",
                                formula=display_formula(cell),
                                pattern=common), (sheet, r, c)))

    _prog(0.97)
    joined = " ".join(all_formulas)
    joined_tokens = set(re.findall(r"[A-Za-z_][\w.]*", joined))
    for name in sorted(named):
        if name.startswith("_xlnm"):
            continue
        if not extra.get("include_globals", True) and \
                name not in joined_tokens:
            continue
        content = named[name] or ""
        if "#REF" in content or "#RIF" in content or content.startswith("Err:"):
            problems.append(("ERRORE", name, tr(lang, "kind_named_broken"),
                             content, None))
        elif name not in joined_tokens or \
                not _named_re(name).search(joined):
            problems.append(("INFO", name, tr(lang, "kind_named_unused"),
                             content, None))

    # ---------- Unlocked cells on a protected sheet ----------
    # extra["unlocked"]: {sheet: {"cells": [nodes], "formulas": [nodes]}}
    # filled by extraction only if the sheet is protected.
    for sheet_u, unl in sorted((extra.get("unlocked") or {}).items()):
        for key_u, kind_u, detail_u, sev_u in (
                ("formulas", "kind_unlocked_formulas",
                 "detail_unlocked_formulas", "SOSPETTO"),
                ("cells", "kind_unlocked_cells",
                 "detail_unlocked_cells", "INFO")):
            nodes_u = sorted(unl.get(key_u) or [])
            if nodes_u:
                where_u = where_of(nodes_u[0]) + (
                    f" +{len(nodes_u) - 1}" if len(nodes_u) > 1 else "")
                shown_u = ", ".join(where_of(n) for n in nodes_u[:12])
                if len(nodes_u) > 12:
                    shown_u += tr(lang, "and_more",
                                  n=len(nodes_u) - 12)
                problems.append(
                    (sev_u, where_u, tr(lang, kind_u),
                     tr(lang, detail_u, n=len(nodes_u), cells=shown_u),
                     nodes_u[0], list(nodes_u)))
    # ---------- Invisible cells ----------
    # extra["invisible"]: [(node, reason, text, fmt)], reason in
    # {"color", "format", "hidden"}; content cells only.
    for node_i, reason_i, text_i, fmt_i in extra.get("invisible") or []:
        if reason_i == "format":
            detail_i = tr(lang, "detail_invisible_format",
                          fmt=fmt_i, text=text_i)
        elif reason_i == "hidden":
            detail_i = tr(lang, "detail_invisible_hidden", text=text_i)
        else:
            detail_i = tr(lang, "detail_invisible_color", text=text_i)
        problems.append(("SOSPETTO", where_of(node_i),
                         tr(lang, "kind_invisible_cell"), detail_i, node_i))


    # ---------- 44 sub 6: merged cells inside a data block ----------
    # Title merges sit at the top / span labels with no data below in
    # the same columns; a merge with content both above and below in
    # its column (or left and right in its row, away from row 1)
    # breaks sorting/filtering/pivot. One finding per merged node
    # not already reported via a formula range.
    _merged_reported = {p[4] for p in problems
                        if p[2] == tr(lang, "kind_merged_range")}
    _col_span, _row_span = {}, {}
    for (sh, r, c) in cells:
        a = _col_span.setdefault((sh, c), [r, r]); a[0]=min(a[0],r); a[1]=max(a[1],r)
        b = _row_span.setdefault((sh, r), [c, c]); b[0]=min(b[0],c); b[1]=max(b[1],c)
    for (sheet_m, r_m, c_m), cell_m in sorted(cells.items()):
        if not cell_m.get("merged") or (sheet_m, r_m, c_m) in _merged_reported:
            continue
        cs = _col_span[(sheet_m, c_m)]; rs = _row_span[(sheet_m, r_m)]
        in_col = cs[0] < r_m < cs[1]
        in_row = r_m > 0 and rs[0] < c_m < rs[1]
        if in_col or in_row:
            problems.append(("SOSPETTO", where_of((sheet_m, r_m, c_m)),
                             tr(lang, "kind_merged_in_data"),
                             tr(lang, "detail_merged_in_data",
                                text=(cell_m.get("text") or "")[:40]),
                             (sheet_m, r_m, c_m)))
    _pre_format_nodes = {p[4] for p in problems if len(p) > 4}
    # ---------- 44 sub 1/2/3/4/5/10/11: number formats ----------
    # extra["formats"]: [(node, format_string)] numeric content
    # cells, plus numeric-looking text cells (sub 5).  Every
    # heuristic here is column-context based with a dominant
    # pattern and a minority offender, so a uniformly formatted
    # column (all %, all $, all dates, all rounded amounts) is
    # never flagged: only the cell that breaks its column.
    # Field 1 Jan 2027 sheets 30/34: plain default cells may be
    # missing from extra["formats"] entirely (NumberFormat key
    # lookup fails / returns nothing for the default format), so
    # the minority plain cell never entered the census.  Any
    # numeric non-error, non-date cell without a format entry is
    # plain "General" by definition.
    _formats = list(extra.get("formats") or [])
    _have_fmt = {n for n, _f in _formats}
    for _n, _c in cells.items():
        if _n not in _have_fmt and not _c.get("error") and \
                not _c.get("is_date") and \
                _c.get("type") in ("VALUE", "FORMULA") and \
                isinstance(_c.get("value"), (int, float)) and \
                not isinstance(_c.get("value"), bool):
            _formats.append((_n, "General"))
    _fmt_by_col = {}
    for node_f, fmt_f in _formats:
        _fmt_by_col.setdefault((node_f[0], node_f[2]),
                               []).append((node_f, fmt_f))

    def _col_stats(colkey):
        """Format census of one column (numeric cells only)."""
        pct, cur, dates, plain, amounts = [], Counter(), [], [], []
        exact, inexact = [], []
        for n_c, f_c in _fmt_by_col.get(colkey, []):
            cell_c = cells.get(n_c)
            if cell_c is None or cell_c.get("error") or \
                    cell_c.get("type") in ("TEXT", "EMPTY"):
                continue
            v_c = cell_c.get("value")
            if not isinstance(v_c, (int, float)):
                continue
            if is_percent_format(f_c):
                pct.append((n_c, v_c))
            elif currency_of_format(f_c):
                cur[currency_of_format(f_c)] += 1
                amounts.append((n_c, v_c))
            elif is_date_format(f_c):
                dates.append((n_c, v_c))
            elif not scientific_or_fraction_format(f_c) and \
                    not is_text_format(f_c):
                plain.append((n_c, f_c, v_c))
                if decimals_shown(f_c) == 2:
                    amounts.append((n_c, v_c))
            d_c = decimals_shown(f_c)
            if d_c is not None and not is_date_format(f_c):
                if abs(v_c - round(v_c, d_c)) <= 1e-9:
                    exact.append(n_c)
                elif round(v_c, d_c) != 0:
                    inexact.append(n_c)
        return pct, cur, dates, plain, amounts, exact, inexact

    _stats_cache = {}

    def _stats(colkey):
        if colkey not in _stats_cache:
            _stats_cache[colkey] = _col_stats(colkey)
        return _stats_cache[colkey]

    import datetime as _dt
    for node_f, fmt_f in _formats:
        cell_f = cells.get(node_f)
        if cell_f is None or cell_f.get("error"):
            continue
        # --- 44 sub 5: number stored as text, skipped by sums ---
        if node_f in _sub5_nodes:
            problems.append(("SOSPETTO", where_of(node_f),
                             tr(lang, "kind_number_text_format"),
                             tr(lang, "detail_number_text_format",
                                text=(cell_f.get("text") or "").strip()),
                             node_f))
            continue
        if cell_f.get("type") in ("TEXT", "EMPTY"):
            continue
        value_f = cell_f.get("value")
        if not isinstance(value_f, (int, float)) or \
                isinstance(value_f, bool):
            continue
        hides = format_hides_value(fmt_f, value_f)
        if hides:
            # One finding per cell for a hiding format: if extraction
            # already reported this node invisible-by-format (;;; or
            # a partial hide whose applicable section is empty), that
            # row stands and no second format-hides row is added,
            # even if the two extractions spell the format
            # differently.  Without that invisible row, ;;; and
            # partial hides alike get the format-hides finding here,
            # so a missed extraction never means a silent cell.
            already_invisible = node_f in {
                n_i for n_i, r_i, _t_i, _f_i
                in (extra.get("invisible") or []) if r_i == "format"}
            if not already_invisible:
                problems.append(("SOSPETTO", where_of(node_f),
                                 tr(lang, "kind_format_hides"),
                                 tr(lang, "detail_format_hides",
                                    what=tr(lang, "hides_" + hides),
                                    fmt=fmt_f,
                                    text=(cell_f.get("text") or "")[:40]),
                                 node_f))
            continue
        kind_sf = scientific_or_fraction_format(fmt_f)
        if kind_sf:
            # amounts column: at least 3 numeric cells in the column
            # and this format is the minority (others plain/currency),
            # or the value itself looks like money (2 decimals)
            col_f = _fmt_by_col.get((node_f[0], node_f[2]), [])
            others = [f for n, f in col_f
                      if n != node_f and not scientific_or_fraction_format(f)]
            if len(col_f) >= 3 and len(others) >= 2:
                problems.append(("SOSPETTO", where_of(node_f),
                                 tr(lang, "kind_sci_fraction_amount"),
                                 tr(lang, "detail_sci_fraction_amount",
                                    what=tr(lang, "fmt_" + kind_sf),
                                    fmt=fmt_f,
                                    text=(cell_f.get("text") or "")[:40]),
                                 node_f))
            continue
        pct, cur, dates, plain, amounts, exact, inexact = \
            _stats((node_f[0], node_f[2]))
        is_pct = is_percent_format(fmt_f)
        cur_f = currency_of_format(fmt_f)
        is_date_f = is_date_format(fmt_f)
        # --- 44 sub 3: percent missing / doubled ---
        if is_pct:
            others_pct = [abs(v) for n, v in pct if n != node_f]
            if abs(value_f) >= 5 and len(others_pct) >= 3 and \
                    sum(1 for v in others_pct if v <= 2) >= \
                    0.75 * len(others_pct):
                problems.append(
                    ("SOSPETTO", where_of(node_f),
                     tr(lang, "kind_percent_suspect"),
                     tr(lang, "detail_percent_double",
                        shown=f"{value_f * 100:g}",
                        meant=f"{value_f:g}"),
                     node_f))
                continue
        elif not cur_f and not is_date_f and \
                not is_text_format(fmt_f):
            # plain fraction in a percent column: 0.22 among 22%
            if 0 < abs(value_f) < 1 and len(pct) >= 3 and \
                    len(plain) <= max(1, len(pct) // 3):
                problems.append(
                    ("SOSPETTO", where_of(node_f),
                     tr(lang, "kind_percent_suspect"),
                     tr(lang, "detail_percent_missing",
                        value=f"{value_f:g}",
                        shown=f"{value_f * 100:g}"),
                     node_f))
                continue
        # --- 44 sub 10: mixed / missing currency ---
        if cur and sum(cur.values()) >= 4:
            dom_cur, dom_n = cur.most_common(1)[0]
            if dom_n >= 3 and dom_n >= 0.6 * sum(cur.values()):
                if cur_f and cur_f != dom_cur:
                    problems.append(
                        ("SOSPETTO", where_of(node_f),
                         tr(lang, "kind_currency_mixed"),
                         tr(lang, "detail_currency_mixed",
                            cur=cur_f, dom=dom_cur),
                         node_f))
                    continue
                if not cur_f and not is_pct and not is_date_f and \
                        decimals_shown(fmt_f) == 2 and value_f != 0 and \
                        len(plain) <= max(1, sum(cur.values()) // 3):
                    problems.append(
                        ("SOSPETTO", where_of(node_f),
                         tr(lang, "kind_currency_mixed"),
                         tr(lang, "detail_currency_missing",
                            dom=dom_cur),
                         node_f))
                    continue
        # --- 44 sub 4: date serial as number / amount as date ---
        if not is_date_f and not is_pct and not cur_f and \
                float(value_f).is_integer() and \
                32874 <= value_f <= 73415 and len(dates) >= 3 and \
                len(plain) <= max(1, len(dates) // 3):
            day = _dt.date(1899, 12, 30) + _dt.timedelta(
                days=int(value_f))
            problems.append(
                ("SOSPETTO", where_of(node_f),
                 tr(lang, "kind_date_serial"),
                 tr(lang, "detail_date_serial",
                    value=f"{value_f:g}", day=day.isoformat()),
                 node_f))
            continue
        if is_date_f and 32874 <= value_f <= 73415 and \
                len(amounts) >= 4 and \
                len(dates) <= max(1, len(amounts) // 3):
            problems.append(
                ("SOSPETTO", where_of(node_f),
                 tr(lang, "kind_date_serial"),
                 tr(lang, "detail_amount_as_date",
                    text=(cell_f.get("text") or "")[:40],
                    value=f"{value_f:g}"),
                 node_f))
            continue
        # --- 44 sub 2: misleading display rounding ---
        d_f = decimals_shown(fmt_f)
        if d_f is not None and d_f <= 2 and not is_date_f:
            shown_f = round(value_f, d_f)
            diff_f = abs(value_f - shown_f)
            if value_f != 0 and shown_f == 0 and diff_f > 1e-12:
                # nonzero value displayed as 0 / 0,00 / 0%
                problems.append(
                    ("SOSPETTO", where_of(node_f),
                     tr(lang, "kind_rounding_display"),
                     tr(lang, "detail_rounding_zero",
                        value=f"{value_f:g}"),
                     node_f))
            elif diff_f > 10 ** -(d_f + 1) and len(exact) >= 3 and \
                    len(inexact) <= max(1, len(exact) // 3) and \
                    node_f in inexact:
                # exact-cents column, this cell alone carries
                # hidden precision: displayed column will not
                # add up to the displayed total
                problems.append(
                    ("SOSPETTO", where_of(node_f),
                     tr(lang, "kind_rounding_display"),
                     tr(lang, "detail_rounding_display",
                        value=f"{value_f:g}",
                        shown=f"{shown_f:.{d_f}f}"),
                     node_f))

    # sub 5 nodes extraction gave no format entry for (column rule
    # only): still report them, generic finding was suppressed
    _fmt_nodes = {n for n, _f in _formats}
    for node_5 in sorted(_sub5_nodes - _fmt_nodes):
        problems.append(("SOSPETTO", where_of(node_5),
                         tr(lang, "kind_number_text_format"),
                         tr(lang, "detail_number_text_format",
                            text=(cells[node_5].get("text") or "").strip()),
                         node_5))

    # ---------- 45 sub 1-9: display format consistency ----------
    # Same guardrails as 44: dominant column pattern (>=4 data
    # cells, >=60%), small minority (<= dominant/3), uniform or
    # balanced columns never flagged, headers/text do not vote
    # (sub 1 text codes excepted), visible effect required.
    # One formatting finding per cell: cells already flagged by
    # 44 (hides/percent/currency/serial/rounding/...) are
    # skipped here, and the weak signals below skip these.
    _fmt_flagged = {p[4] for p in problems if len(p) > 4} - \
        _pre_format_nodes

    def _col_minority(entries):
        """entries [(node, key)] -> [(dominant_key, minority)]"""
        by_col = {}
        for node_w, key_w in entries:
            cell_w = cells.get(node_w)
            if cell_w is None or cell_w.get("error") or \
                    node_w[1] == 0 or \
                    cell_w.get("type") in ("EMPTY", "TEXT"):
                continue
            by_col.setdefault((node_w[0], node_w[2]),
                              []).append((node_w, key_w))
        out = []
        for _col, items in by_col.items():
            if len(items) < 5:
                continue
            counts = Counter(k for _n, k in items)
            dom, dom_n = counts.most_common(1)[0]
            minority = [(n, k) for n, k in items if k != dom]
            if dom_n >= 4 and dom_n >= 0.6 * len(items) and \
                    0 < len(minority) <= max(1, dom_n // 3):
                out.append((dom, minority))
        return out

    def _flag45(sev, node, kind_key, detail_key, **kw):
        if node in _fmt_flagged:
            return False
        _fmt_flagged.add(node)
        problems.append((sev, where_of(node), tr(lang, kind_key),
                         tr(lang, detail_key, **kw), node))
        return True

    def _numeric_entries(pred):
        out = []
        for node_e, fmt_e in _formats:
            cell_e = cells.get(node_e)
            if cell_e is None or cell_e.get("error") or \
                    cell_e.get("type") in ("TEXT", "EMPTY"):
                continue
            value_e = cell_e.get("value")
            if not isinstance(value_e, (int, float)) or \
                    isinstance(value_e, bool):
                continue
            key_e = pred(fmt_e, value_e)
            if key_e is not None:
                out.append((node_e, key_e))
        return out

    # sub 7: conditional format section that scales the value
    # down, will hide matching values, or can never apply.
    # Deterministic per cell (no column census needed); cells
    # already flagged by 44 (format-hides above all) are
    # skipped by _flag45, so a value already hidden gets the
    # 44 sub 1 row only.
    for node_e, fmt_e in _formats:
        cell_e = cells.get(node_e)
        if cell_e is None or cell_e.get("error") or \
                cell_e.get("type") in ("TEXT", "EMPTY"):
            continue
        value_e = cell_e.get("value")
        if not isinstance(value_e, (int, float)) or \
                isinstance(value_e, bool):
            continue
        issue_e = conditional_format_issue(fmt_e, value_e)
        if not issue_e:
            continue
        kind_e, info_e = issue_e
        if kind_e == "scale":
            _flag45("SOSPETTO", node_e, "kind_cond_format_scale",
                    "detail_cond_format_scale",
                    value=f"{value_e:g}",
                    shown=f"{value_e / info_e:g}",
                    factor=f"{info_e:g}", fmt=fmt_e)
        elif kind_e == "hide":
            _flag45("SOSPETTO", node_e, "kind_cond_format_hide",
                    "detail_cond_format_hide",
                    cond=info_e, fmt=fmt_e)
        else:
            _flag45("SOSPETTO", node_e, "kind_cond_format_never",
                    "detail_cond_format_never",
                    cond=info_e, fmt=fmt_e)

    # sub 1: leading zeros lost.  Only with probative context:
    # a column of text codes (00123) or zero-padded format
    # (00000), and a plain numeric cell too short for the code
    # width.  Without context 100 is a legitimate number.
    _code_cols = {}
    for node_e, cell_e in cells.items():
        if node_e[1] == 0 or not _is_code_text(cell_e):
            continue
        _code_cols.setdefault((node_e[0], node_e[2]),
                              []).append(len(cell_e["text"].strip()))
    for node_e, fmt_e in _formats:
        cell_e = cells.get(node_e)
        if cell_e is None or cell_e.get("error") or node_e[1] == 0 or \
                cell_e.get("type") not in ("VALUE", "FORMULA"):
            continue
        value_e = cell_e.get("value")
        if not isinstance(value_e, (int, float)) or \
                isinstance(value_e, bool) or value_e < 0 or \
                not float(value_e).is_integer():
            continue
        if zero_pad_width(fmt_e) or is_date_format(fmt_e) or \
                is_percent_format(fmt_e) or currency_of_format(fmt_e) or \
                scientific_or_fraction_format(fmt_e) or \
                is_text_format(fmt_e):
            continue
        digits_e = len(str(int(value_e)))
        widths = _code_cols.get((node_e[0], node_e[2]), [])
        width_e = None
        if len(widths) >= 4:
            width_e, n_w = Counter(widths).most_common(1)[0]
            if n_w < 4 or n_w < 0.6 * len(widths):
                width_e = None
        if width_e is None:
            padded = [zero_pad_width(f) for n, f in
                      _fmt_by_col.get((node_e[0], node_e[2]), [])
                      if zero_pad_width(f)]
            if len(padded) >= 4:
                width_e, n_w = Counter(padded).most_common(1)[0]
                if n_w < 4:
                    width_e = None
        if width_e and digits_e < width_e:
            _flag45("SOSPETTO", node_e, "kind_leading_zeros",
                    "detail_leading_zeros",
                    value=f"{value_e:g}",
                    code=str(int(value_e)).zfill(width_e),
                    width=width_e)
    # sub 2: two-digit year minority in a four-digit column
    for _dom, _minority in _col_minority(
            _numeric_entries(lambda f, v: year_digits(f))):
        if _dom != 4:
            continue
        for node_e, _k in _minority:
            if _k == 2:
                _flag45("INFO", node_e, "kind_year_two_digits",
                        "detail_year_two_digits",
                        text=(cells[node_e].get("text") or "")[:40])
    # sub 3: clock/duration style minority (AM/PM vs 24h Info,
    # duration mixed with clock time Sospetto)
    for _dom, _minority in _col_minority(
            _numeric_entries(lambda f, v: time_style(f))):
        for node_e, style_e in _minority:
            sev_e = "SOSPETTO" if "duration" in (_dom, style_e) \
                else "INFO"
            _flag45(sev_e, node_e, "kind_time_style",
                    "detail_time_style",
                    style=tr(lang, "time_" + style_e),
                    dom=tr(lang, "time_" + _dom))
    # sub 4: no thousands separator where the column groups,
    # only when the value is big enough to show it
    for _dom, _minority in _col_minority(_numeric_entries(
            lambda f, v: has_grouping(f)
            if not is_date_format(f) and not is_percent_format(f)
            and not scientific_or_fraction_format(f)
            and not is_text_format(f) else None)):
        if _dom is not True:
            continue
        for node_e, _k in _minority:
            if _k is False and abs(cells[node_e]["value"]) >= 1000:
                _flag45("INFO", node_e, "kind_grouping_missing",
                        "detail_grouping_missing",
                        value=f"{cells[node_e]['value']:g}")
    # sub 5: negative style minority, only on a negative cell
    # (visible effect) in a column with visible negatives
    _neg_entries = _numeric_entries(
        lambda f, v: negative_style(f)
        if not is_date_format(f) and not is_percent_format(f)
        and not scientific_or_fraction_format(f)
        and not is_text_format(f) else None)
    for _dom, _minority in _col_minority(_neg_entries):
        dom_neg = sum(1 for n, k in _neg_entries
                      if k == _dom and cells[n]["value"] < 0)
        if dom_neg < 2:
            continue
        for node_e, style_e in _minority:
            if cells[node_e]["value"] < 0:
                _flag45("INFO", node_e, "kind_negative_style",
                        "detail_negative_style",
                        style=tr(lang, "neg_" + style_e),
                        dom=tr(lang, "neg_" + _dom))
    # sub 6: fixed decimals minority at exact values (hidden
    # precision is 44 sub 2); a formula total below the block
    # is a legitimate 0-decimal row, never flagged
    _dec_entries = _numeric_entries(
        lambda f, v: fixed_decimals(f)
        if not is_text_format(f) else None)
    for _dom, _minority in _col_minority(_dec_entries):
        dom_rows = [n[1] for n, k in _dec_entries if k == _dom]
        for node_e, dec_e in _minority:
            value_e = cells[node_e]["value"]
            if abs(value_e - round(value_e, dec_e)) > 1e-9:
                continue  # hidden precision: sub 2 territory
            if cells[node_e].get("formula") and dom_rows and \
                    node_e[1] > max(dom_rows):
                continue  # total row below the data block
            _flag45("INFO", node_e, "kind_decimals_inconsistent",
                    "detail_decimals_inconsistent",
                    dec=dec_e, dom=_dom)

    # ---------- 44 sub 12/8/9/7: weak signals, Info only ----------
    # Column-context like sub 2/3/4/10: dominant pattern (>=4
    # data cells, >=60%) and a small minority breaking it.
    # Uniform columns are never flagged; headers (row 1) and
    # error/empty cells do not vote.  extra["cell_styles"]:
    # [(node, style_name)]; extra["cell_visual"]: [(node,
    # (background, border_signature))]; extra["col_widths"]:
    # {(sheet, col): width_1_100mm}.
    _weak_minority = _col_minority

    _weak_flagged = set()
    for _dom, _minority in _weak_minority(
            [(n, str(v or "")) for n, v in
             (extra.get("cell_styles") or [])]):
        for node_w, style_w in _minority:
            if node_w in _fmt_flagged or node_w in _weak_flagged:
                continue  # one formatting finding per cell
            _weak_flagged.add(node_w)
            problems.append(
                ("INFO", where_of(node_w),
                 tr(lang, "kind_style_inconsistent"),
                 tr(lang, "detail_style_inconsistent",
                    style=style_w or "?", dom=_dom or "?"),
                 node_w))
    for _dom, _minority in _weak_minority(
            [(n, tuple(v) if isinstance(v, (list, tuple)) else v)
             for n, v in (extra.get("cell_visual") or [])]):
        for node_w, _vis in _minority:
            if node_w in _weak_flagged or node_w in _fmt_flagged:
                continue  # same cell, one weak signal is enough
            _weak_flagged.add(node_w)
            problems.append(
                ("INFO", where_of(node_w),
                 tr(lang, "kind_border_bg_inconsistent"),
                 tr(lang, "detail_border_bg_inconsistent"),
                 node_w))
    # sub 9: explicit format locale breaking the column locale.
    # Only cells carrying an explicit locale vote: a lone foreign
    # format in an otherwise implicit column is a choice, not a
    # signal; 4+ of one locale and a minority of another is.
    # currency formats excluded: mixed currency is sub 10, a
    # second locale row on the same cell would be noise
    _fmt_by_node = dict(_formats)
    _locale_entries = [(n, loc) for n, loc in
                       (extra.get("format_locales") or [])
                       if loc and not currency_of_format(
                           _fmt_by_node.get(n, ""))]
    if not _locale_entries:
        _locale_entries = [(n, format_locale(f)) for n, f in _formats
                           if format_locale(f)
                           and not currency_of_format(f)]
    for _dom, _minority in _weak_minority(_locale_entries):
        for node_w, loc_w in _minority:
            if node_w in _fmt_flagged or node_w in _weak_flagged:
                continue
            _weak_flagged.add(node_w)
            problems.append(
                ("INFO", where_of(node_w),
                 tr(lang, "kind_format_locale"),
                 tr(lang, "detail_format_locale",
                    loc=loc_w, dom=_dom),
                 node_w))
    # 45 sub 9: font family/size minority in a numeric column.
    # extra["cell_fonts"]: [(node, (font_name, height_pt))].
    # Bold/italic/colour are semantic (totals, negatives) and
    # never vote; only family and size do.  The column must be
    # mostly numeric data, so a label column with a few numbers
    # is never censused.  Dedup with style/border/locale above
    # via _weak_flagged: one formatting finding per cell.
    _font_entries = []
    _col_data = Counter()
    for _n9, _c9 in cells.items():
        if _n9[1] > 0 and not _c9.get("error") and \
                _c9.get("type") != "EMPTY":
            _col_data[(_n9[0], _n9[2])] += 1
    for node_w, font_w in (extra.get("cell_fonts") or []):
        cell_w = cells.get(node_w)
        if cell_w is None or cell_w.get("error") or node_w[1] == 0 or \
                cell_w.get("type") not in ("VALUE", "FORMULA") or \
                not isinstance(cell_w.get("value"), (int, float)) or \
                isinstance(cell_w.get("value"), bool):
            continue
        try:
            name_w, height_w = font_w
            height_w = float(height_w)
        except Exception:
            continue
        name_w = str(name_w or "").strip()
        if not name_w or not height_w:
            continue
        _font_entries.append(
            (node_w, (name_w, round(height_w * 2) / 2)))
    _font_by_col = Counter((n[0], n[2]) for n, _k in _font_entries)
    _font_entries = [
        (n, k) for n, k in _font_entries
        if _font_by_col[(n[0], n[2])] >=
        0.6 * max(1, _col_data[(n[0], n[2])])]
    for _dom, _minority in _weak_minority(_font_entries):
        for node_w, font_w in _minority:
            if node_w in _fmt_flagged or node_w in _weak_flagged:
                continue
            _weak_flagged.add(node_w)
            problems.append(
                ("INFO", where_of(node_w),
                 tr(lang, "kind_font_inconsistent"),
                 tr(lang, "detail_font_inconsistent",
                    font=font_w[0], size=f"{font_w[1]:g}",
                    dom_font=_dom[0], dom_size=f"{_dom[1]:g}"),
                 node_w))
    # sub 7: column too narrow, value shown as ###.  Calc gives
    # the formatted text, not the ### glyphs, so estimate the
    # rendered width by character class at the cell font height
    # (extra["col_widths"] in 1/100 mm, font height in
    # extra["cell_font_heights"] pt, default 11).  Only numeric
    # / date cells: text spills into empty neighbours instead.
    _widths = extra.get("col_widths") or {}
    _heights = extra.get("cell_font_heights") or {}
    if _widths:
        _narrow_by_col = {}
        for node_w, cell_w in cells.items():
            width_w = _widths.get((node_w[0], node_w[2]))
            if not width_w or cell_w.get("error") or \
                    cell_w.get("type") in ("TEXT", "EMPTY"):
                continue
            text_w = (cell_w.get("text") or "").strip()
            if not text_w:
                continue
            height_w = _heights.get(node_w) or 11
            est_w = _estimated_text_width_100mm(text_w, height_w)
            if text_w.startswith("###") or est_w > width_w * 1.05:
                _narrow_by_col.setdefault(
                    (node_w[0], node_w[2]), []).append(node_w)
        for (sheet_w, col_w), nodes_w in sorted(
                _narrow_by_col.items()):
            nodes_w.sort()
            problems.append(
                ("INFO", where_of(nodes_w[0]),
                 tr(lang, "kind_column_narrow"),
                 tr(lang, "detail_column_narrow",
                    col=col_name(col_w), n=len(nodes_w)),
                 nodes_w[0], None,
                 [(sheet_w, nodes_w[0][1], col_w,
                   nodes_w[-1][1], col_w)]))

    # ---------- 45 sub 8: truncated text ----------
    # extra["text_layout"]: {node: {"wrapped", "shrink",
    # "justify"}}; extra["row_heights"]: {(sheet, row):
    # height_1_100mm}; extra["row_optimal"]: {(sheet, row)}.
    # Any missing piece (extraction failure, unknown width or
    # height) silences the check for that cell: it must never
    # guess.  Non-wrapped text is flagged only with strong
    # evidence: long text, estimated width well over the
    # column, neighbour occupied so it cannot spill, no wrap,
    # no shrink-to-fit, not merged.  Wrapped text is flagged
    # only when the fixed row height clearly cannot hold the
    # estimated lines.
    _layout = extra.get("text_layout") or {}
    _row_heights = extra.get("row_heights") or {}
    _row_optimal = extra.get("row_optimal") or set()
    if _layout and _widths:
        _reported_nodes = {p[4] for p in problems if len(p) > 4}

        def _occupied(node_t):
            cell_t = cells.get(node_t)
            return cell_t is not None and bool(
                cell_t.get("merged") or cell_t.get("formula") or
                (cell_t.get("text") or "").strip() or
                cell_t.get("type") in ("VALUE", "FORMULA"))

        for node_t in sorted(_layout):
            cell_t = cells.get(node_t)
            if cell_t is None or cell_t.get("error") or \
                    node_t[1] == 0 or node_t in _reported_nodes or \
                    cell_t.get("merged") or \
                    cell_t.get("type") not in ("TEXT", "FORMULA"):
                continue
            text_t = (cell_t.get("text") or "").strip()
            if len(text_t) < 12 or text_t.startswith("###"):
                continue
            lay_t = _layout.get(node_t) or {}
            if lay_t.get("shrink"):
                continue
            justify_t = str(lay_t.get("justify") or "").upper()
            if justify_t in ("BLOCK", "REPEAT", "JUSTIFY"):
                continue
            width_t = _widths.get((node_t[0], node_t[2]))
            if not width_t:
                continue
            height_t = _heights.get(node_t) or 11
            est_t = max(
                _estimated_text_width_100mm(part, height_t)
                for part in text_t.split("\n"))
            if lay_t.get("wrapped"):
                lines_t = max(
                    text_t.count("\n") + 1,
                    -(-int(est_t) // int(width_t)))
                row_h = _row_heights.get((node_t[0], node_t[1]))
                if lines_t < 2 or not row_h or \
                        (node_t[0], node_t[1]) in _row_optimal:
                    continue
                needed_t = lines_t * height_t * 0.3528 * 100 * 1.25
                if row_h >= needed_t * 0.82:
                    continue
                problems.append(
                    ("INFO", where_of(node_t),
                     tr(lang, "kind_text_truncated"),
                     tr(lang, "detail_text_truncated_wrap",
                        text=text_t[:40], lines=lines_t),
                     node_t))
                _reported_nodes.add(node_t)
                continue
            # not wrapped: neighbour must block the spill
            if justify_t == "RIGHT":
                blocked = node_t[2] > 0 and _occupied(
                    (node_t[0], node_t[1], node_t[2] - 1))
            elif justify_t == "CENTER":
                blocked = _occupied(
                    (node_t[0], node_t[1], node_t[2] + 1)) or \
                    (node_t[2] > 0 and _occupied(
                        (node_t[0], node_t[1], node_t[2] - 1)))
            else:
                blocked = _occupied(
                    (node_t[0], node_t[1], node_t[2] + 1))
            if not blocked:
                continue
            if est_t <= width_t * 1.15 or est_t - width_t <= 800:
                continue
            problems.append(
                ("SOSPETTO", where_of(node_t),
                 tr(lang, "kind_text_truncated"),
                 tr(lang, "detail_text_truncated",
                    text=text_t[:40], col=col_name(node_t[2])),
                 node_t))
            _reported_nodes.add(node_t)

    # ---------- Hidden inventory / formatting beyond the data ----------
    for sheet_i, inv in sorted((extra.get("hidden_inventory") or {}).items()):
        mr, fr, mc, fc, first = inv[:5]
        rows_i = inv[5] if len(inv) > 5 else []
        cols_i = inv[6] if len(inv) > 6 else []
        if mr or fr or mc or fc:
            detail_i = tr(lang, "detail_hidden_inventory",
                          mr=mr, fr=fr, mc=mc, fc=fc)
            parts_i = []
            if rows_i:
                parts_i.append(tr(lang, "hidden_rows", rows=", ".join(
                    str(r + 1) for r in rows_i[:10]) + (
                    tr(lang, "and_more", n=len(rows_i) - 10)
                    if len(rows_i) > 10 else "")))
            if cols_i:
                parts_i.append(tr(lang, "hidden_cols", cols=", ".join(
                    col_name(c) for c in cols_i[:10]) + (
                    tr(lang, "and_more", n=len(cols_i) - 10)
                    if len(cols_i) > 10 else "")))
            if parts_i:
                detail_i += " — " + "; ".join(parts_i)
            where_i = where_of(first) if first else sheet_i
            problems.append(
                ("INFO", where_i, tr(lang, "kind_hidden_inventory"),
                 detail_i, first))
    for sheet_f, fb in sorted((extra.get("formatting_beyond") or {}).items()):
        n, max_r, max_c, first = fb[:4]
        origins = fb[4] if len(fb) > 4 else []
        select_ranges = fb[5] if len(fb) > 5 else []
        if n:
            detail_f = tr(lang, "detail_formatting_beyond", n=n,
                          where=f"{col_name(max_c)}{max_r + 1}")
            for kind_o, det_o, n_o, r1_o, c1_o, r2_o, c2_o in origins:
                rng_o = (f"{col_name(c1_o)}{r1_o + 1}:"
                         f"{col_name(c2_o)}{r2_o + 1}")
                if kind_o == "style":
                    detail_f += " — " + tr(
                        lang, "fmt_origin_style", n=n_o, rng=rng_o,
                        style=det_o)
                else:
                    detail_f += " — " + tr(
                        lang, "fmt_origin_direct", n=n_o, rng=rng_o,
                        props=det_o)
            if select_ranges:
                detail_f += " — " + tr(lang, "fmt_select_hint")
            problems.append(
                ("SOSPETTO", where_of(first) if first else sheet_f,
                 tr(lang, "kind_formatting_beyond"),
                 detail_f, first, None, list(select_ranges)))
    _prog(0.98)
    # ---------- Conditional formatting rule analysis ----------
    rules = extra.get("cond_rules") or []
    for rule in rules:
        sheet_r = rule.get("sheet", "")
        for (r1, c1, r2, c2) in rule.get("ranges") or []:
            area = (abs(r2 - r1) + 1) * (abs(c2 - c1) + 1)
            rng = f"{sheet_r}.{col_name(min(c1,c2))}{min(r1,r2)+1}:" \
                  f"{col_name(max(c1,c2))}{max(r1,r2)+1}"
            node_r = (sheet_r, min(r1, r2), min(c1, c2))
            if area > 100000:
                problems.append(("SOSPETTO", rng, tr(lang, "kind_cond_huge"),
                                 tr(lang, "detail_cond", rng=rng,
                                    detail=tr(lang, "detail_cond_cells", area=area)), node_r,
                                 None, [(sheet_r, r1, c1, r2, c2)]))
            content = _count_in_range(cells, sheet_r, r1, c1, r2, c2)
            if area >= 100 and content < 0.05 * area:
                problems.append(("SOSPETTO", rng, tr(lang, "kind_cond_empty"),
                                 tr(lang, "detail_cond", rng=rng,
                                    detail=tr(lang, "detail_cond_content", content=content, area=area)),
                                 node_r, None,
                                 [(sheet_r, r1, c1, r2, c2)]))
    for i, j in _cond_candidate_pairs(rules, expand=1):
        a, b = rules[i], rules[j]
        if True:
            for ra in a.get("ranges") or []:
                for rb in b.get("ranges") or []:
                    same = ra == rb
                    adjacent = (ra[1] == rb[1] and ra[3] == rb[3]
                                and abs(ra[2] - rb[0]) == 1) or \
                               (ra[0] == rb[0] and ra[2] == rb[2]
                                and abs(ra[3] - rb[1]) == 1)
                    pair_ranges = [(a.get("sheet", ""), ra[0], ra[1], ra[2], ra[3]),
                                   (b.get("sheet", ""), rb[0], rb[1], rb[2], rb[3])]
                    rng = f"{a.get('sheet','')}.{col_name(ra[1])}{ra[0]+1}"
                    node_r = (a.get("sheet", ""), ra[0], ra[1])
                    if same and (a.get("formula"), a.get("style")) != \
                            (b.get("formula"), b.get("style")):
                        rel = _cond_relation(a.get("formula"),
                                             b.get("formula"))
                        if rel == "shadowed":
                            problems.append(
                                ("ERRORE", rng,
                                 tr(lang, "kind_cond_overlap"),
                                 tr(lang, "detail_cond", rng=rng,
                                    detail=tr(lang, "detail_cond_overlap")),
                                 node_r, None, pair_ranges))
                        elif rel == "disjoint":
                            problems.append(
                                ("INFO", rng,
                                 tr(lang, "kind_cond_complementary_same"),
                                 tr(lang, "detail_cond", rng=rng,
                                    detail=tr(lang, "detail_cond_disjoint")),
                                 node_r, None, pair_ranges))
                    elif adjacent and a.get("formula") == b.get("formula") \
                            and a.get("style") == b.get("style"):
                        merged = (f"{a.get('sheet','')}."
                                  f"{col_name(min(ra[1], rb[1]))}"
                                  f"{min(ra[0], rb[0]) + 1}:"
                                  f"{col_name(max(ra[3], rb[3]))}"
                                  f"{max(ra[2], rb[2]) + 1}")
                        problems.append(
                            ("INFO", rng,
                             tr(lang, "kind_cond_complementary"),
                             tr(lang, "detail_cond", rng=rng,
                                detail=tr(lang, "detail_cond_adjacent",
                                          merged=merged)),
                             node_r, None, pair_ranges))
    # rules never true on current data: simple numeric conditions
    # and comparable numeric values only, cautious about false
    # positives (at least 5 values, coverage >=80% of content).
    for rule in rules:
        cond = _cond_interval(rule.get("formula"))
        if cond is None:
            continue
        for (r1, c1, r2, c2) in rule.get("ranges") or []:
            vals, content_n = [], 0
            for cell in _cells_in_range(cells, rule.get("sheet"),
                                        r1, c1, r2, c2):
                content_n += 1
                if not cell["error"] and cell["type"] in (
                        "VALUE", "FORMULA") and cell["text"].strip():
                    vals.append(cell["value"])
            if len(vals) >= 5 and content_n and \
                    len(vals) >= 0.8 * content_n and \
                    not any(_cond_holds(cond, v) for v in vals):
                rng = (f"{rule.get('sheet','')}."
                       f"{col_name(min(c1, c2))}{min(r1, r2) + 1}:"
                       f"{col_name(max(c1, c2))}{max(r1, r2) + 1}")
                problems.append(
                    ("SOSPETTO", rng, tr(lang, "kind_cond_never_true"),
                     tr(lang, "detail_cond_never_true",
                        formula=rule.get("formula"), rng=rng,
                        n=len(vals)),
                     (rule.get("sheet", ""), min(r1, r2), min(c1, c2)), None,
                     [(rule.get("sheet", ""), r1, c1, r2, c2)]))
    # shadowed by a higher-priority rule / suspicious order: list
    # order is priority order (first = highest). Identical ranges
    # already handled above: here only partial/contained overlaps.
    _intervals = [_cond_interval(rule.get("formula")) for rule in rules]
    for i, j in _cond_candidate_pairs(rules, expand=0):
        a, b = rules[i], rules[j]
        ia = _intervals[i]
        if ia is None:
            continue
        if True:
            ib = _intervals[j]
            if ib is None or ia == ib:
                continue
            if not _interval_includes(ia, ib):
                continue
            for ra in a.get("ranges") or []:
                for rb in b.get("ranges") or []:
                    if ra == rb:
                        continue  # already reported as overlapped
                    overlap = not (ra[2] < rb[0] or rb[2] < ra[0] or
                                   ra[3] < rb[1] or rb[3] < ra[1])
                    if not overlap:
                        continue
                    rng_b = (f"{b.get('sheet','')}."
                             f"{col_name(rb[1])}{rb[0] + 1}")
                    node_b = (b.get("sheet", ""), rb[0], rb[1])
                    contained = (ra[0] <= rb[0] and ra[1] <= rb[1] and
                                 ra[2] >= rb[2] and ra[3] >= rb[3])
                    if contained:
                        problems.append(
                            ("ERRORE", rng_b,
                             tr(lang, "kind_cond_shadowed"),
                             tr(lang, "detail_cond_shadowed",
                                formula=b.get("formula"), rng=rng_b,
                                earlier=a.get("formula")),
                             node_b, None,
                             [(a.get("sheet", ""), ra[0], ra[1], ra[2], ra[3]),
                              (b.get("sheet", ""), rb[0], rb[1], rb[2], rb[3])]))
                    else:
                        problems.append(
                            ("SOSPETTO", rng_b,
                             tr(lang, "kind_cond_priority"),
                             tr(lang, "detail_cond_priority",
                                formula=b.get("formula"), rng=rng_b,
                                earlier=a.get("formula")),
                             node_b, None,
                             [(a.get("sheet", ""), ra[0], ra[1], ra[2], ra[3]),
                              (b.get("sheet", ""), rb[0], rb[1], rb[2], rb[3])]))
    _prog(1.0)
    return _dedupe_problems(problems, cells, lang, named)


_ERROR_TOKENS = {
    "it": {"#REF!": "#RIF!", "#VALUE!": "#VALORE!", "#NAME?": "#NOME?",
           "#N/A": "#N/D"},
    "fr": {"#VALUE!": "#VALEUR!", "#NAME?": "#NOM?", "#NUM!": "#NOMBRE!"},
    "es": {"#REF!": "#¡REF!", "#VALUE!": "#¡VALOR!",
           "#NAME?": "#¿NOMBRE?", "#NUM!": "#¡NUM!"},
    "de": {"#REF!": "#BEZUG!", "#VALUE!": "#WERT!", "#N/A": "#NV"},
}


def localize_error_tokens(formula, lang):
    out = formula or ""
    for en, loc in _ERROR_TOKENS.get(lang, {}).items():
        out = out.replace(en, loc)
    return out


def _dedupe_problems(problems, cells, lang, named=None):
    """One finding per problem, highest severity wins.

    Error cells are already shown once as root cause / propagated
    rows: drop their duplicate flat findings (error value, broken
    ref, division, size mismatch, self-include). Same for
    division+empty-ref, no-ref+constant, and defined names
    reported both as empty/external/shadowed and unused.
    """
    def kind_is(prob, key):
        template = tr(lang, key)
        if prob[2] == template or prob[2].startswith(template):
            return True
        # templated kinds ("{fn} out of range"): match the fixed
        # suffix after the placeholder, not the raw template
        if "{" in template:
            prefix = template.split("{", 1)[0]
            suffix = template.rsplit("}", 1)[-1]
            return (not prefix or prob[2].startswith(prefix)) and \
                (not suffix or prob[2].endswith(suffix)) and \
                bool(prefix or suffix)
        return False
    by_node = defaultdict(list)
    for p in problems:
        if p[4] is not None:
            by_node[p[4]].append(p)
    drop = set()
    for node, ps in by_node.items():
        kinds = [p[2] for p in ps]
        is_err = bool(cells.get(node, {}).get("error"))
        for p in ps:
            if is_err and (kind_is(p, "kind_error_value") or
                           kind_is(p, "kind_broken_ref_formula") or
                           kind_is(p, "kind_division_empty_zero") or
                           kind_is(p, "kind_size_mismatch") or
                           kind_is(p, "kind_self_include") or
                           kind_is(p, "kind_index_out_of_range") or
                           kind_is(p, "kind_spill_doubt")):
                drop.add(id(p))
            if kind_is(p, "kind_empty_cell_ref") and any(
                    kind_is(q, "kind_division_empty_zero") for q in ps):
                drop.add(id(p))
            if kind_is(p, "kind_volatile_fn") and \
                    _downstream(cells, named or {}, {node}):
                drop.add(id(p))
            if kind_is(p, "kind_magic_number") and any(
                    kind_is(q, "kind_no_ref_formula") for q in ps):
                drop.add(id(p))
    # defined names: one finding per name, most severe
    named_keys = ("kind_named_broken", "kind_named_external",
                  "kind_local_shadows", "kind_named_empty",
                  "kind_named_unused")
    by_name = defaultdict(list)
    for p in problems:
        if p[4] is None and any(kind_is(p, k) for k in named_keys):
            by_name[p[1]].append(p)
    for name, ps in by_name.items():
        if len(ps) > 1:
            order = {"ERRORE": 0, "COLLEGAMENTO": 0, "SOSPETTO": 1,
                     "INFO": 2}
            ps_sorted = sorted(ps, key=lambda p: order.get(p[0], 3))
            for p in ps_sorted[1:]:
                drop.add(id(p))
    out, seen = [], set()
    for p in problems:
        if id(p) in drop:
            continue
        key = (p[0], p[1], p[2], p[3])
        if key in seen:
            continue
        seen.add(key)
        out.append(p)
    return out


def _cells_in_range(cells, sheet, r1, c1, r2, c2):
    ra, rb = min(r1, r2), max(r1, r2)
    ca, cb = min(c1, c2), max(c1, c2)
    if (rb - ra + 1) * (cb - ca + 1) <= len(cells):
        for r in range(ra, rb + 1):
            for c in range(ca, cb + 1):
                cell = cells.get((sheet, r, c))
                if cell is not None:
                    yield cell
    else:
        for (s, r, c), cell in cells.items():
            if s == sheet and ra <= r <= rb and ca <= c <= cb:
                yield cell


def _count_in_range(cells, sheet, r1, c1, r2, c2):
    return sum(1 for _ in _cells_in_range(cells, sheet, r1, c1, r2, c2))


def _cond_interval(f):
    """Simple numeric condition -> (lo, lo_incl, hi, hi_incl).

    None for complex or non-numeric formulas: no false positives.
    """
    m = re.match(r"^\s*(>=|<=|>|<|=)\s*(-?[\d.,]+)\s*$", f or "")
    if not m:
        return None
    try:
        v = float(m.group(2).replace(",", "."))
    except ValueError:
        return None
    op = m.group(1)
    inf = float("inf")
    return {">": (v, False, inf, True), ">=": (v, True, inf, True),
            "<": (-inf, True, v, False), "<=": (-inf, True, v, True),
            "=": (v, True, v, True)}[op]


def _cond_holds(interval, value):
    lo, lo_inc, hi, hi_inc = interval
    return (value > lo or (lo_inc and value == lo)) and \
        (value < hi or (hi_inc and value == hi))


def _interval_includes(outer, inner):
    """True if every value satisfying inner also satisfies outer."""
    lo_ok = outer[0] < inner[0] or (outer[0] == inner[0] and
                                    (outer[1] or not inner[1]))
    hi_ok = outer[2] > inner[2] or (outer[2] == inner[2] and
                                    (outer[3] or not inner[3]))
    return lo_ok and hi_ok


def _cond_relation(f1, f2):
    """Relation between two simple numeric conditions (>100, <100...).

    'shadowed': one includes the other (the second never applies);
    'disjoint': complementary, never true together; None: undecidable.
    """
    def parse(f):
        m = re.match(r"^\s*(>=|<=|>|<|=)\s*(-?[\d.,]+)\s*$", f or "")
        if not m:
            return None
        try:
            return m.group(1), float(m.group(2).replace(",", "."))
        except ValueError:
            return None
    p1, p2 = parse(f1), parse(f2)
    if not p1 or not p2:
        return None
    (o1, v1), (o2, v2) = p1, p2
    if o1 in (">", ">=") and o2 in ("<", "<="):
        return "disjoint" if v2 <= v1 else None
    if o1 in ("<", "<=") and o2 in (">", ">="):
        return "disjoint" if v1 <= v2 else None
    if o1 in (">", ">=") and o2 in (">", ">="):
        return "shadowed" if v1 != v2 else None
    if o1 in ("<", "<=") and o2 in ("<", "<="):
        return "shadowed" if v1 != v2 else None
    return None


def _scc(nodes, deps):
    visited, order = set(), []
    for start in nodes:
        if start in visited:
            continue
        stack = [(start, iter(sorted(deps.get(start, ()) & nodes)))]
        visited.add(start)
        while stack:
            node, it = stack[-1]
            nxt = next(it, None)
            if nxt is None:
                order.append(node); stack.pop()
            elif nxt not in visited:
                visited.add(nxt)
                stack.append((nxt, iter(sorted(deps.get(nxt, ()) & nodes))))
    rev = defaultdict(set)
    for n in nodes:
        for d in deps.get(n, ()) & nodes:
            rev[d].add(n)
    comps, seen = [], set()
    for start in reversed(order):
        if start in seen:
            continue
        comp, stack = set(), [start]
        seen.add(start)
        while stack:
            node = stack.pop(); comp.add(node)
            for nxt in rev[node]:
                if nxt not in seen:
                    seen.add(nxt); stack.append(nxt)
        comps.append(comp)
    return comps


@functools.lru_cache(maxsize=None)
def _action_for(kind, lang):
    """Finding without a cell -> management window to open."""
    for key in ("cond_format", "kind_cond_huge", "kind_cond_empty",
                "kind_cond_overlap", "kind_cond_complementary",
                "kind_cond_complementary_same", "kind_cond_never_true",
                "kind_cond_shadowed", "kind_cond_priority"):
        try:
            if tr(lang, key) in kind or kind == tr(lang, key):
                return "condformat"
        except Exception:
            pass
    if tr(lang, "data_validation") in kind:
        return "validation"
    if kind == tr(lang, "kind_external_link"):
        return "links"
    for key in ("kind_named_broken", "kind_named_unused",
                "kind_named_empty", "kind_named_external",
                "kind_local_shadows"):
        try:
            if kind == tr(lang, key):
                return "names"
        except Exception:
            pass
    return None


CATEGORIES = ("errors", "formulas", "data", "formatting",
              "condformat", "names", "links", "structure",
              "performance")

# Every finding kind is assigned explicitly (point 46): no silent
# fallback, a missing kind must fail the coverage test instead of
# landing under "formulas". Performance rows are not kinds; they
# carry category "performance" directly.
_KIND_CATEGORY = {
    # errors (2)
    "kind_broken_ref_formula": "errors", "kind_error_value": "errors",
    # formulas (20)
    "kind_approx_lookup": "formulas", "kind_constant_in_block": "formulas",
    "kind_division_empty_zero": "formulas", "kind_double_count": "formulas",
    "kind_empty_cell_ref": "formulas", "kind_fragile_cmp": "formulas",
    "kind_inconsistent_formula": "formulas", "kind_index_out_of_range": "formulas",
    "kind_magic_number": "formulas", "kind_masked_error": "formulas",
    "kind_mixed_refs": "formulas", "kind_nested_if": "formulas",
    "kind_no_ref_formula": "formulas", "kind_self_include": "formulas",
    "kind_size_mismatch": "formulas", "kind_spill_doubt": "formulas",
    "kind_sum_excludes": "formulas", "kind_very_long_formula": "formulas",
    "kind_volatile_fn": "formulas", "kind_whole_column": "formulas",
    # data (6)
    "kind_anomalous_date": "data", "kind_date_as_text": "data",
    "kind_dup_key": "data", "kind_invalid_data": "data",
    "kind_number_as_text": "data", "kind_outlier": "data",
    # formatting (21)
    "kind_border_bg_inconsistent": "formatting", "kind_column_narrow": "formatting",
    "kind_currency_mixed": "formatting", "kind_date_serial": "formatting",
    "kind_decimals_inconsistent": "formatting", "kind_font_inconsistent": "formatting",
    "kind_format_hides": "formatting", "kind_format_locale": "formatting",
    "kind_formatting_beyond": "formatting", "kind_grouping_missing": "formatting",
    "kind_invisible_cell": "formatting", "kind_leading_zeros": "formatting",
    "kind_negative_style": "formatting", "kind_number_text_format": "formatting",
    "kind_percent_suspect": "formatting", "kind_rounding_display": "formatting",
    "kind_sci_fraction_amount": "formatting", "kind_style_inconsistent": "formatting",
    "kind_text_truncated": "formatting", "kind_time_style": "formatting",
    "kind_year_two_digits": "formatting",
    # condformat (12)
    "kind_broken_ref_in": "condformat", "kind_cond_complementary": "condformat",
    "kind_cond_complementary_same": "condformat", "kind_cond_empty": "condformat",
    "kind_cond_format_hide": "condformat", "kind_cond_format_never": "condformat",
    "kind_cond_format_scale": "condformat", "kind_cond_huge": "condformat",
    "kind_cond_never_true": "condformat", "kind_cond_overlap": "condformat",
    "kind_cond_priority": "condformat", "kind_cond_shadowed": "condformat",
    # names (5)
    "kind_local_shadows": "names", "kind_named_broken": "names",
    "kind_named_empty": "names", "kind_named_external": "names",
    "kind_named_unused": "names",
    # links (1)
    "kind_external_link": "links",
    # structure (8)
    "kind_hidden_inventory": "structure", "kind_hidden_range": "structure",
    "kind_hidden_sheet_dep": "structure", "kind_merged_in_data": "structure",
    "kind_merged_range": "structure", "kind_unlocked_cells": "structure",
    "kind_unlocked_formulas": "structure", "kind_very_hidden": "structure",
}


def _kind_key(kind, lang):
    """i18n key of a translated finding kind (templates included)."""
    for key, template in STRINGS.get(lang, {}).items():
        if not key.startswith("kind_") or not isinstance(template, str):
            continue
        if "{" not in template:
            if kind == template:
                return key
        else:
            pattern = re.escape(template)
            pattern = re.sub(r"\\\{\w+\\\}", ".+", pattern)
            if re.fullmatch(pattern, kind):
                return key
    return None


@functools.lru_cache(maxsize=None)
def _category_for(kind, lang):
    action = _action_for(kind, lang)
    if action in ("condformat", "validation"):
        return "condformat"
    if action == "names":
        return "names"
    key = _kind_key(kind, lang)
    # coverage test asserts every kind is in the map; an unknown
    # kind at runtime is itself an error, never filed as formulas
    return _KIND_CATEGORY.get(key, "errors")

def grouped_report(cells, named, hidden, extra=None, lang="it",
                   progress=None):
    """Rows for the interface: [{cat, text, node, section}] by cause.

    section: 'header' summary, 'other' other-problems heading,
    'total' final row, '' normal rows (the interface filters on
    this, not on the translated text).
    """
    lang = normalize_lang(lang)
    def _prog(frac):
        if progress is not None:
            progress(max(0.0, min(1.0, frac)))
    problems = analyse(cells, named, hidden, extra, lang=lang,
                       progress=lambda f: _prog(0.55 * f))
    _prog(0.58)
    deps = _graph(cells, named)[0]
    down_info = _downstream_info(
        cells, named, progress=lambda f: _prog(0.58 + 0.17 * f),
        query_nodes={p[4] for p in problems if p[4] is not None})
    _prog(0.76)

    errors = {n for n, cell in cells.items() if cell["error"]}
    comps = _scc(errors, deps)
    comp_of = {node: i for i, comp in enumerate(comps) for node in comp}
    root_comps = [i for i, comp in enumerate(comps)
                  if not any(comp_of[d] != i for node in comp
                             for d in deps[node] & errors)]
    root_set = set(root_comps)

    _roots_cache = {}
    def roots_reached(node):
        # one BFS per propagated cell, not per (cause x propagated):
        # with thousands of errors the product was quadratic.
        hit = _roots_cache.get(node)
        if hit is not None:
            return hit
        found, seen, frontier, depth = {}, set(), {node}, 0
        while frontier:
            nxt = set()
            for n in frontier:
                if comp_of[n] in root_set and (n != node or depth == 0):
                    found.setdefault(comp_of[n], depth)
                for d in deps[n] & errors:
                    if d not in seen:
                        seen.add(d); nxt.add(d)
            frontier, depth = nxt, depth + 1
        _roots_cache[node] = found
        return found

    reasons = defaultdict(list)
    for prob in problems:
        sev, where, kind, detail, node = prob[:5]
        if node is not None and not kind.startswith(
                tr(lang, "kind_error_value")):
            reasons[node].append(kind)

    def describe(node):
        cell = cells[node]
        extra = list(reasons.get(node, []))
        # cause notes on the row itself (22/23), not only tooltip
        if cell.get("error") == 522 and \
                tr(lang, "circular_ref") not in extra:
            extra.append(tr(lang, "circular_ref"))
        for _m in re.finditer(
                r"(?<![\w$.'])(\$?(?:'[^']+'|[A-Za-z_][\w.]*)\.)?"
                r"\$?([A-Z]{1,3})\$?(\d+)#",
                _strip_strings(cell.get("formula") or "")):
            _ts = (_m.group(1) or "").rstrip(".").strip("$'") or node[0]
            _tc = cells.get((_ts, int(_m.group(3)) - 1,
                             col_index(_m.group(2))))
            if _tc and re.search(
                    r"\b(FILTER|SORT|SORTBY|UNIQUE|SEQUENCE|TAKE|DROP|"
                    r"EXPAND|HSTACK|VSTACK|MAP|SCAN|BYROW|BYCOL|"
                    r"RANDARRAY)\s*\(", _tc.get("formula") or ""):
                if tr(lang, "spill_valid_note") not in extra:
                    extra.append(tr(lang, "spill_valid_note"))
        _txt = (cell.get("text") or "").upper()
        if any(k in _txt for k in ("#NAME?", "#NOME?", "#NOM?",
                                   "#¿NOMBRE?", "#NOMBRE?")) and \
                re.search(r"[A-Za-z_][\w.]*\s*\(",
                          cell.get("formula") or "") and \
                tr(lang, "unknown_function") not in extra:
            extra.append(tr(lang, "unknown_function"))
        if "#REF" in (cell["formula"] or "") and \
                tr(lang, "kind_broken_ref_formula") not in extra:
            extra.append(tr(lang, "kind_broken_ref_formula"))
        tag = f"  [{'; '.join(extra)}]" if extra else ""
        formula = display_formula(cell)
        if len(formula) > 55:  # the whole formula stays in the export
            formula = formula[:52] + '…'
        return f"{where_of(node)} {cell['text']}  {formula}{tag}"

    lines = [{"cat": "ERRORE", "node": None, "section": "header",
              "error_cells": len(errors), "roots": len(root_comps),
              "text": tr(lang, "errors_by_cause", errors=len(errors),
                         roots=len(root_comps))}]
    def blank(cat):
        lines.append({"cat": cat, "node": None, "section": "blank", "text": ""})

    propagated = {n for n in errors if comp_of[n] not in root_set}
    _children = defaultdict(list)
    for _n in propagated:
        for _i, _steps in roots_reached(_n).items():
            _children[_i].append((_steps, _n))
    for _i in _children:
        _children[_i].sort()
    _roots_sorted = sorted(root_comps, key=lambda i: min(comps[i]))
    for _ri, i in enumerate(_roots_sorted):
        if _ri % 200 == 0:
            _prog(0.76 + 0.10 * _ri / max(1, len(_roots_sorted)))
        comp = sorted(comps[i])
        is_cycle = len(comp) > 1 or any(n in deps[n] for n in comp)
        label = tr(lang, "cause_cycle" if is_cycle else "cause")
        # child arrows aligned under the first letter of the cause's
        # cell reference (after "[CAUSE] "), in every language
        indent = " " * (len(label) + 4)
        _cause_idx = len(lines)
        _ext = any(tr(lang, "kind_external_link") in reasons.get(n, [])
                   for n in comp)
        lines.append({"cat": "ERRORE", "node": comp[0], "section": "",
                      "kind": tr(lang, "kind_error_value"),
                      "where": " <-> ".join(where_of(n) for n in comp),
                      "category": "errors",
                      "action": "links" if _ext else None,
                      "text": f"[{label}] " + " <-> ".join(describe(n) for n in comp)})
        for steps, n in _children.get(i, []):
            _ext_n = tr(lang, "kind_external_link") in reasons.get(n, [])
            lines.append({"cat": "ERRORE", "node": n, "section": "",
                          "kind": tr(lang, "kind_error_value"),
                          "where": f"→ {where_of(n)}",
                          "category": "errors",
                          "action": "links" if _ext_n else None,
                          "text": f"{indent}↳ {tr(lang, 'propagated')} ({steps} "
                                  f"{tr(lang, 'step' if steps == 1 else 'steps')}): "
                                  f"{describe(n)}"})
        n_down, first_down = down_info.count_first(
            set(comp), exclude=errors | propagated)
        if n_down:
            shown = ", ".join(where_of(n) for n in first_down)
            more = tr(lang, "and_more", n=n_down - 6) \
                if n_down > 6 else ""
            # downstream impact integrated in the cause row,
            # not a separate counted finding
            lines[_cause_idx]["text"] += (
                f"  [{tr(lang, 'downstream_no_error')}: {shown}{more}]")

    for prob in problems:
        sev, where, kind, detail, node = prob[:5]
        if node is None and sev in ("ERRORE", "COLLEGAMENTO"):
            lines.append({"cat": "ERRORE", "node": None, "section": "",
                          "kind": kind,
                          "where": where,
                          "cells": prob[5] if len(prob) > 5 else None,
                          "ranges": prob[6] if len(prob) > 6 else None,
                          "category": _category_for(kind, lang),
                          "action": _action_for(kind, lang),
                          "text": f"[{tr(lang, 'cause')}] {where} — "
                                  f"{kind}: {detail}"})

    others = [p for p in problems
              if p[0] in ("SOSPETTO", "INFO")
              or (p[0] == "ERRORE" and p[4] is not None)
              or (p[0] == "COLLEGAMENTO" and p[4] is not None
                  and not cells.get(p[4], {}).get("error"))]
    if others:
        blank("SOSPETTO")
        lines.append({"cat": "SOSPETTO", "node": None, "section": "other",
                      "text": "─" * 56})
        lines.append({"cat": "SOSPETTO", "node": None, "section": "other",
                      "text": tr(lang, "other_problems")})
        blank("SOSPETTO")
    order = {"ERRORE": 0, "COLLEGAMENTO": 1, "SOSPETTO": 1, "INFO": 2}
    prev_sev = None
    _others_sorted = sorted(others, key=lambda p: (order[p[0]], p[1]))
    for _i, prob in enumerate(_others_sorted):
        if _i % 4000 == 0:
            _prog(0.87 + 0.13 * _i / max(1, len(_others_sorted)))
        sev, where, kind, detail, node = prob[:5]
        prob_cells = prob[5] if len(prob) > 5 else None
        prob_ranges = prob[6] if len(prob) > 6 else None
        if prev_sev is not None and sev != prev_sev:
            blank(sev)
        prev_sev = sev
        suffix = ""
        if node is not None and kind != tr(lang, "kind_dup_key"):
            n_down, first_down = down_info.count_first({node})
            if n_down:
                shown = ", ".join(where_of(n) for n in first_down)
                more = tr(lang, "and_more", n=n_down - 6) \
                    if n_down > 6 else ""
                suffix = tr(lang, "downstream_suffix", n=n_down,
                            shown=shown, more=more)
        lines.append({"cat": "SOSPETTO" if sev == "COLLEGAMENTO" else sev, "node": node, "section": "",
                      "kind": kind,
                      "where": where,
                      "cells": prob_cells,
                      "ranges": prob_ranges,
                      # point 39: click selects every empty
                      # formatted cell, user presses Ctrl+M
                      "select_all": bool(prob_ranges) and kind ==
                      tr(lang, "kind_formatting_beyond"),
                      "category": _category_for(kind, lang),
                      "action": _action_for(kind, lang),
                      "text": f"[{cat_label(lang, sev)}] {where} — "
                              f"{kind}: {detail}{suffix}"})
    blank("INFO")
    lines.append({"cat": "INFO", "node": None, "section": "total",
                  "text": tr(lang, "total_line", problems=len(problems),
                             cases=len({p[1] for p in problems}),
                             roots=len(root_comps),
                             indirect=fn_name("INDIRECT", lang))})
    return lines


def structured_rows(cells, named, hidden, extra=None, lang="it",
                    progress=None):
    """Structured rows for the .ods export.

    Each row: (category, role, cell, value, formula, kind,
    detail, root_cause, steps, downstream_cells)
    """
    lang = normalize_lang(lang)
    def _prog(frac):
        if progress is not None:
            progress(max(0.0, min(1.0, frac)))
    problems = analyse(cells, named, hidden, extra, lang=lang,
                       progress=lambda f: _prog(0.70 * f))
    _prog(0.72)
    deps = _graph(cells, named)[0]
    down_info = _downstream_info(
        cells, named, progress=lambda f: _prog(0.72 + 0.13 * f),
        query_nodes={p[4] for p in problems if p[4] is not None})
    _prog(0.86)

    def downstream_count(start):
        return down_info.count_first({start}, first=0)[0]

    errors = {n for n, cell in cells.items() if cell["error"]}
    comps = _scc(errors, deps)
    comp_of = {node: i for i, comp in enumerate(comps) for node in comp}
    root_comps = {i for i, comp in enumerate(comps)
                  if not any(comp_of[d] != i for node in comp
                             for d in deps[node] & errors)}

    def roots_reached(node):
        found, seen, frontier, depth = {}, set(), {node}, 0
        while frontier:
            nxt = set()
            for n in frontier:
                if comp_of[n] in root_comps and (n != node or depth == 0):
                    found.setdefault(comp_of[n], depth)
                for d in deps[n] & errors:
                    if d not in seen:
                        seen.add(d); nxt.add(d)
            frontier, depth = nxt, depth + 1
        return found

    # error cells deduped from flat problems still get a row
    _covered_err = {p[4] for p in problems if p[4] in errors}
    def _export_kind(n):
        kind = tr(lang, "kind_error_value")
        if cells[n].get("error") == 522:
            kind += f" ({tr(lang, 'circular_ref')})"
        _txt = (cells[n].get("text") or "").upper()
        if any(k in _txt for k in ("#NAME?", "#NOME?", "#NOM?",
                                   "#¿NOMBRE?")) and re.search(
                r"[A-Za-z_][\w.]*\s*\(",
                cells[n].get("formula") or ""):
            kind += f" ({tr(lang, 'unknown_function')})"
        return kind
    problems = list(problems) + [
        ("ERRORE", where_of(n), _export_kind(n),
         f"{cells[n]['text']}  {tr(lang, 'formula_label')}: "
         f"{display_formula(cells[n]) or '-'}", n)
        for n in sorted(errors - _covered_err)]
    rows = []
    for _i, prob in enumerate(problems):
        if _i % 4000 == 0:
            _prog(0.86 + 0.14 * _i / max(1, len(problems)))
        sev, where, kind, detail, node = prob[:5]
        cat = "ERRORE" if sev in ("ERRORE", "COLLEGAMENTO") else sev
        # cat stays the internal code (filters); role is already
        # translated, the category is translated at export time.
        ruolo, causa, passi = cat_label(lang, cat).capitalize(), "", ""
        if node is not None and node in errors:
            if comp_of[node] in root_comps:
                comp = comps[comp_of[node]]
                ruolo = tr(lang, "role_cause_cycle") \
                    if len(comp) > 1 or node in deps[node] \
                    else tr(lang, "role_cause")
            else:
                ruolo = tr(lang, "role_propagated")
                reached = roots_reached(node)
                causa = ", ".join(
                    where_of(n) for i in sorted(reached)
                    for n in sorted(comps[i]))
                passi = min(reached.values()) if reached else ""
        elif node is None and cat == "ERRORE":
            ruolo = tr(lang, "role_cause")
        cell = cells.get(node, {}) if node else {}
        rows.append((cat, ruolo, where, cell.get("text", ""),
                     display_formula(cell), kind, detail, causa, passi,
                     downstream_count(node) if node else ""))
    order = {"ERRORE": 0, "SOSPETTO": 1, "INFO": 2}
    rows.sort(key=lambda r: (order[r[0]], r[2], r[5]))
    return rows


def performance_report(cells, named, hidden, extra=None, lang="it",
                       progress=None):
    """Performance view: {cat,text,node,section} rows with suggestions."""
    lang = normalize_lang(lang)
    def _prog(frac):
        if progress is not None:
            progress(max(0.0, min(1.0, frac)))
    down_info = _downstream_info(
        cells, named, progress=lambda f: _prog(0.30 * f))
    _prog(0.32)

    def downstream(start):
        return down_info.count_first({start}, first=0)[0]

    lines = [{"cat": "INFO", "node": None, "section": "header",
              "text": tr(lang, "perf_title")}]
    found = False
    # volatiles with cascade
    for node in sorted(cells):
        f = cells[node]["formula"]
        if f:
            for fn in sorted(set(VOLATILE_RE.findall(f))):
                n = downstream(node)
                if n:
                    found = True
                    lines.append({"cat": "PRESTAZIONI", "category": "performance", "node": node, "section": "",
                                  "text": f"{where_of(node)} — " + tr(
                                      lang, "perf_volatile",
                                      fn=fn_name(fn, lang), n=n)})
    _prog(0.45)
    # repeated subexpressions (normalised calls)
    expr_count, expr_node, expr_nodes = Counter(), {}, {}
    for node in sorted(cells):
        f = cells[node]["formula"]
        if not f:
            continue
        for fn, args, a, b in find_calls(
                f, ["VLOOKUP", "HLOOKUP", "INDEX", "SUMIF", "COUNTIF",
                    "SUMPRODUCT", "IFERROR"]):
            expr = f[a:b].replace("$", "")
            if len(expr) >= 12:
                expr_count[expr] += 1
                expr_node.setdefault(expr, node)
                expr_nodes.setdefault(expr, []).append(node)
    for expr, n in expr_count.most_common(10):
        if n >= 3:
            found = True
            _nodes_r = sorted(set(expr_nodes.get(expr, [])))
            _shown_r = ", ".join(where_of(n) for n in _nodes_r[:12])
            if len(_nodes_r) > 12:
                _shown_r += tr(lang, "and_more", n=len(_nodes_r) - 12)
            lines.append({"cat": "PRESTAZIONI", "category": "performance", "node": expr_node[expr],
                          "cells": _nodes_r,
                          "section": "",
                          "text": f"{where_of(expr_node[expr])} — " + tr(
                              lang, "perf_repeated_benefit", n=n,
                              expr=expr, saved=n - 1) +
                          f" [{_shown_r}]"})
    _prog(0.60)
    # ranges cited by many formulas / whole columns
    range_count, whole, whole_node = Counter(), 0, None
    for node, cell in cells.items():
        if cell["formula"]:
            _, ranges, _ = parse_refs(cell["formula"], node[0], cells, named)
            for (s, r1, c1, r2, c2) in ranges:
                if r1 is None:
                    whole += 1
                    whole_node = whole_node or node
                else:
                    range_count[(s, r1, c1, r2, c2)] += 1
    for (s, r1, c1, r2, c2), n in range_count.most_common(5):
        if n >= 20:
            found = True
            rng = f"{s}.{col_name(c1)}{r1+1}:{col_name(c2)}{r2+1}"
            lines.append({"cat": "PRESTAZIONI", "category": "performance", "node": (s, r1, c1), "section": "",
                          "text": tr(lang, "perf_range_repeated", rng=rng, n=n)})
    _prog(0.72)
    # linear exact lookups on large ranges
    linear = {}
    for node in sorted(cells):
        f = cells[node]["formula"]
        if not f:
            continue
        for fn, args, _, _ in find_calls(
                f, ["VLOOKUP", "HLOOKUP", "MATCH"]):
            if fn == "MATCH":
                exact = len(args) >= 3 and args[2].strip() == "0"
                rng_arg = args[1] if len(args) >= 2 else ""
            else:
                exact = len(args) >= 4 and args[3].strip().upper() in (
                    "FALSE", "0", "FALSO")
                rng_arg = args[1] if len(args) >= 2 else ""
            if not exact:
                continue
            size = _range_size(rng_arg, node[0], cells, named)
            if not size:
                continue
            span = size[0] if fn != "HLOOKUP" else size[1]
            if span >= 1000:
                key = (fn, rng_arg.strip(), span)
                ent = linear.setdefault(key, [0, node])
                ent[0] += 1
    for (fn, rng_arg, span), (n, node) in sorted(
            linear.items(), key=lambda kv: -kv[1][0]):
        found = True
        lines.append({"cat": "PRESTAZIONI", "category": "performance", "node": node, "section": "",
                      "text": f"{where_of(node)} — " + tr(
                          lang, "perf_linear_lookup",
                          fn=fn_name(fn, lang), n=n, rows=span)})
    _prog(0.84)
    # SUMPRODUCT with many conditions on large ranges
    sump = {}
    for node in sorted(cells):
        f = cells[node]["formula"]
        if not f:
            continue
        for fn, args, _, _ in find_calls(f, ["SUMPRODUCT"]):
            conds = sum(a.count("=") + a.count("<") + a.count(">")
                        for a in args)
            spans = []
            for a in args:
                _, rr, _ = parse_refs(a, node[0], cells, named)
                spans += [abs(r2 - r1) + 1 for (_, r1, _, r2, _) in rr
                          if r1 is not None]
            rows_sp = max(spans, default=0)
            if conds >= 3 and rows_sp >= 1000:
                key = (conds, rows_sp)
                ent = sump.setdefault(key, [0, node])
                ent[0] += 1
    for (conds, rows_sp), (n, node) in sorted(sump.items()):
        found = True
        lines.append({"cat": "PRESTAZIONI", "category": "performance", "node": node, "section": "",
                      "text": f"{where_of(node)} — " + tr(
                          lang, "perf_sumproduct",
                          fn=fn_name("SUMPRODUCT", lang), conds=conds,
                          rows=rows_sp, n=n)})
    _prog(0.93)
    # numerous external links
    ext_nodes = [node for node in sorted(cells)
                 if cells[node]["formula"] and (
                     "[" in cells[node]["formula"] or
                     "file:" in cells[node]["formula"] or
                     re.search(r"\b(DDE|WEBSERVICE)\s*\(",
                               cells[node]["formula"]))]
    if len(ext_nodes) >= 10:
        found = True
        lines.append({"cat": "PRESTAZIONI", "category": "performance", "node": ext_nodes[0],
                      "section": "",
                      "text": f"{where_of(ext_nodes[0])} — " + tr(
                          lang, "perf_external_many", n=len(ext_nodes))})
    # inflated used area: huge rectangle, sparse content
    by_sheet = defaultdict(list)
    for (s, r, c) in cells:
        by_sheet[s].append((r, c))
    for s in sorted(by_sheet):
        pts = by_sheet[s]
        area = (max(r for r, _ in pts) - min(r for r, _ in pts) + 1) * \
            (max(c for _, c in pts) - min(c for _, c in pts) + 1)
        if area >= 10000 and area > 20 * len(pts):
            found = True
            # farthest real cell from the bulk: the one stretching
            # the used area (clickable)
            rs = sorted(r for r, _ in pts)
            cs = sorted(c for _, c in pts)
            med_r, med_c = rs[len(rs) // 2], cs[len(cs) // 2]
            far_r, far_c = max(pts, key=lambda p: abs(p[0] - med_r)
                               + abs(p[1] - med_c))
            node = (s, far_r, far_c)
            lines.append({"cat": "PRESTAZIONI", "category": "performance", "node": node,
                          "section": "",
                          "text": f"{where_of(node)} — " + tr(
                              lang, "perf_used_area", sheet=s,
                              area=area, n=len(pts)) +
                          f" [{where_of(node)}]"})
    # direct formatting on empty cells (extra from extraction):
    # say where — first cell (clickable) and the largest
    # ranges with their empty counts, not just the total
    # (point 37: "which 316 cells?")
    for s, _fe in sorted(
            ((extra or {}).get("formatting_empty") or {}).items()):
        n, first = _fe[0], _fe[1]
        ranges = _fe[2] if len(_fe) > 2 else []
        select_ranges = _fe[3] if len(_fe) > 3 else []
        if n >= 100:
            found = True
            detail = ""
            if ranges:
                parts = []
                for r1, c1, r2, c2, empty in ranges:
                    rng = (f"{col_name(c1)}{r1 + 1}"
                           if (r1, c1) == (r2, c2) else
                           f"{col_name(c1)}{r1 + 1}:"
                           f"{col_name(c2)}{r2 + 1}")
                    parts.append(f"{rng} ({empty})")
                detail = tr(lang, "perf_formatting_empty_ranges",
                            ranges=", ".join(parts))
            if select_ranges:
                detail += " — " + tr(lang, "fmt_select_hint")
            # point 46 field fix: stays on the Performance tab
            # but the category filter is Formatting, where the
            # user looks for direct formatting
            lines.append({"cat": "PRESTAZIONI", "category": "formatting", "node": first,
                          "section": "",
                          # point 39: click selects every empty
                          # formatted cell, user presses Ctrl+M;
                          # ranges exclude content cells exactly
                          "ranges": list(select_ranges),
                          "select_all": bool(select_ranges),
                          "text": f"{where_of(first)} — " + tr(
                              lang, "perf_formatting_empty", n=n,
                              sheet=s) + detail})
    if whole:
        found = True
        lines.append({"cat": "PRESTAZIONI", "category": "performance", "node": whole_node, "section": "",
                      "text": f"{where_of(whole_node)} — " + tr(
                          lang, "perf_whole_column", n=whole)})
    if not found:
        lines.append({"cat": "INFO", "node": None, "section": "none",
                      "text": tr(lang, "perf_none")})
    return lines


def cond_operator_symbol(operator):
    """Modern ConditionalFormats entry Operator -> symbol or None.

    The sheet-level API (XConditionalFormats entries) exposes
    Operator as com.sun.star.sheet.ConditionFormatOperator, a
    long constant group: EQUAL=0, LESS=1, GREATER=2,
    LESS_EQUAL=3, GREATER_EQUAL=4, NOT_EQUAL=5 (LibreOffice
    26.8 SDK). It is NOT the legacy ConditionOperator enum
    (NONE=0, EQUAL=1, NOT_EQUAL=2, GREATER=3, ...): mapping
    GREATER=2 through that enum reads it as NOT_EQUAL, so
    ">100" became "<>100", unparsable by the conditional
    checks, and sheet 19 reported nothing (point 35).
    """
    ops = {0: "=", 1: "<", 2: ">", 3: "<=", 4: ">=", 5: "<>",
           "EQUAL": "=", "LESS": "<", "GREATER": ">",
           "LESS_EQUAL": "<=", "GREATER_EQUAL": ">=",
           "NOT_EQUAL": "<>"}
    key = str(operator).rsplit(".", 1)[-1].rsplit(":", 1)[-1] \
        .strip().upper()
    if key in ops:
        return ops[key]
    val = getattr(operator, "value", operator)
    if isinstance(val, str) and val.strip().lstrip("-").isdigit():
        val = int(val)
    return ops.get(val)


def rects_overlap(a, b):
    """(x, y, w, h) rectangles overlap with positive area."""
    return (a[0] < b[0] + b[2] and b[0] < a[0] + a[2]
            and a[1] < b[1] + b[3] and b[1] < a[1] + a[3])


def slide_inspector_target(cell, dlg, work, margin=8):
    """Full opposite-edge slide so `cell` is uncovered (0.15.3).

    Smallest-move slides left part of the cell covered on the
    field (B3), and Matteo approved sliding all the way: cell
    on the left half -> Inspector to the right edge, cell on
    the right half -> Inspector to the left edge. Falls back
    to the other edge, then vertical edges, only when the
    preferred edge still overlaps (very wide Inspector).
    """
    if not rects_overlap(cell, dlg):
        return None
    cx, cy, cw, ch = cell
    dx, dy, dw, dh = dlg
    wx, wy, ww, wh = work
    right = max(wx, wx + ww - dw - margin)
    left = wx + margin
    bottom = max(wy, wy + wh - dh - margin)
    top = wy + margin
    if cx + cw / 2 <= wx + ww / 2:
        candidates = [(right, dy), (left, dy),
                      (dx, bottom), (dx, top)]
    else:
        candidates = [(left, dy), (right, dy),
                      (dx, bottom), (dx, top)]
    for x, y in candidates:
        x = min(max(x, wx), max(wx, wx + ww - dw))
        y = min(max(y, wy), max(wy, wy + wh - dh))
        if not rects_overlap(cell, (x, y, dw, dh)):
            return (x, y)
    return None

def choose_first_visible(widths_before, index, need_acc):
    """First visible index putting a cell at a target position.

    widths_before holds the widths (1/100 mm, hidden = 0) of the
    columns/rows immediately before `index`, in order, possibly
    capped: it covers indices index-len(widths_before)..index-1.
    After scrolling to first visible f, the cell's offset from
    the grid edge is acc(f) = sum of widths f..index-1, so the
    f whose acc is closest to need_acc centres the cell best.
    Returns (first, acc, reached_start): reached_start is True
    when the list reaches index 0, i.e. acc is the maximum
    rightward/downward shift scrolling can give (point 34).
    """
    start = index - len(widths_before)
    best_first, best_acc, best_err = index, 0, abs(need_acc)
    acc = 0
    for i in range(len(widths_before) - 1, -1, -1):
        acc += widths_before[i]
        err = abs(acc - need_acc)
        if err < best_err:
            best_first, best_acc, best_err = start + i, acc, err
    return best_first, best_acc, start == 0


def scroll_need_acc(frame_pos, frame_size, total_mm, target_centre,
                    cell_mm):
    """acc (mm) needed to centre a cell on target_centre (px).

    frame_pos/frame_size are the grid frame's position/size in
    the same pixel space as target_centre; total_mm is the
    visible columns'/rows' total size in 1/100 mm, cell_mm the
    cell's own size. Pixel-per-mm scale = frame_size/total_mm;
    cell left after scroll = frame_pos + acc*scale, and its
    centre must equal target_centre.
    """
    if not total_mm or not frame_size:
        return 0
    return (total_mm * (target_centre - frame_pos) / frame_size
            - cell_mm / 2)


def free_strip(frame, dlg):
    """Largest free horizontal strip of frame beside Inspector.

    frame/dlg are (x, y, w, h) in one pixel space. Inspector
    on the right half -> free strip on the left, and vice
    versa (point 21). Returns (x, width) or None when
    Inspector covers (almost) the whole frame width.
    """
    fx, fy, fw, fh = frame
    dx, dy, dw, dh = dlg
    if dx + dw / 2 >= fx + fw / 2:
        strip = (fx, min(dx, fx + fw) - fx)
    else:
        right = max(dx + dw, fx)
        strip = (right, fx + fw - right)
    if strip[1] < 80:
        return None
    return strip


def uncover_plan(cell, frame, dlg, work, margin=8, visible=None):
    """Where Inspector goes when a result row is clicked (0.15.4).

    Matteo's rule, replacing the covered-cell logic of
    0.15.0-0.15.3 (O2 stayed covered on the field): the
    decision depends only on where the cell is in the visible
    sheet, never on whether Inspector happens to cover it or
    on where the user left Inspector (centre and arbitrary
    positions included).

    - Cell visible in the sheet: Inspector slides all the way
      to the opposite edge and the sheet does not move, so
      the cell stays exactly where it is. Cell in the left
      half of the visible sheet -> Inspector to the right
      edge (B3, D3); cell in the right half -> Inspector to
      the left edge (O2).
    - Cell not visible anywhere in the sheet: Inspector
      slides to the right edge and the sheet is scrolled so
      the cell is centred in the visible part between the
      sheet's left edge and Inspector's left edge (the
      returned strip).

    cell/frame/dlg/work are (x, y, w, h) in one pixel space.
    `visible` may be given by the caller from the visible
    range indices (captured before selecting the cell, since
    selecting can itself scroll the view); when None it is
    derived from the cell rectangle being fully inside the
    frame. Returns a dict: placement ("left"/"right"),
    target (x, y) for Inspector, scroll (bool: scroll the
    sheet), strip (x, width) to centre the cell in when
    scrolling, else None.
    """
    fx, fy, fw, fh = frame
    dx, dy, dw, dh = dlg
    wx, wy, ww, wh = work
    left_x = wx + margin
    right_x = max(wx, wx + ww - dw - margin)
    if visible is None:
        visible = (fx - 2 <= cell[0]
                   and cell[0] + cell[2] <= fx + fw + 2
                   and fy - 2 <= cell[1]
                   and cell[1] + cell[3] <= fy + fh + 2)
    if visible:
        if cell[0] + cell[2] / 2 <= fx + fw / 2:
            return {"placement": "right",
                    "target": (right_x, dy),
                    "scroll": False, "strip": None}
        return {"placement": "left",
                "target": (left_x, dy),
                "scroll": False, "strip": None}
    strip_w = min(right_x, fx + fw) - fx
    if strip_w < 80:
        strip_w = max(80, fw // 2)
    return {"placement": "right",
            "target": (right_x, dy),
            "scroll": True, "strip": (fx, strip_w)}
