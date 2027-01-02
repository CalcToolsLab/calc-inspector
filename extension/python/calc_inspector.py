"""UNO component 'Calc Inspector': menu -> window with grouped problems.

Read-only: it extracts cells from the live document, passes them to the
pure core (inspector_core) and shows the rows in a non-modal window with
severity filters, click a row to jump to the cell (the window stays
open to move on to the next problem) and .ods export.
"""
import os
import re
import textwrap
import sys
import time
import traceback

import uno
import unohelper
from com.sun.star.awt import (XActionListener, XCallback, XItemListener,
                                 XMouseListener, XMouseMotionListener,
                              XTopWindowListener, XWindowListener)
from com.sun.star.awt.grid import XGridSelectionListener
from com.sun.star.frame import XDispatch, XDispatchProvider
from com.sun.star.lang import XServiceInfo
from com.sun.star.task import XJob

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import i18n
import inspector_core
from i18n import cat_label, normalize_lang, tr

IMPL_NAME = "org.matteorossi.CalcInspector.ProtocolHandler"
SERVICE = "com.sun.star.frame.ProtocolHandler"
PROTOCOL = "org.matteorossi.calcinspector:"

_open_dialogs = []  # live references: without them the window would be closed by the GC
_welcome = None  # live reference to the welcome window


def _locale_string(value):
    """Locale config value -> 'it-IT' or None.

    It can be a string or a com.sun.star.lang.Locale struct
    with Language/Country fields.
    """
    if not value:
        return None
    if isinstance(value, str):
        return value
    language = getattr(value, "Language", None)
    if language:
        country = getattr(value, "Country", "")
        return f"{language}-{country}" if country else language
    return None


def _ui_lang(ctx):
    """LibreOffice interface language: 'it' or 'en'.

    Reads the UNO configuration: first ooLocale (UI language chosen in
    Tools > Options > Language Settings), then UILocale. If the
    detected locale is not Italian, English is used; if detection
    fails altogether, Italian is kept.
    """
    smgr = ctx.ServiceManager
    try:
        provider = smgr.createInstanceWithContext(
            "com.sun.star.configuration.ConfigurationProvider", ctx)
    except Exception:
        return "it"
    for nodepath, prop_name in (
            ("/org.openoffice.Setup/L10N", "ooLocale"),
            ("/org.openoffice.Office.Linguistic/General", "UILocale")):
        try:
            access = provider.createInstanceWithArguments(
                "com.sun.star.configuration.ConfigurationAccess",
                (_prop("nodepath", nodepath),))
            locale = _locale_string(getattr(access, prop_name, None))
            if locale:
                return normalize_lang(locale)
        except Exception:
            continue
    return "it"


def _positions(sheet, flags):
    """Positions (row, column) of cells with the requested CellFlags."""
    out = set()
    for addr in sheet.queryContentCells(flags).RangeAddresses:
        for r in range(addr.StartRow, addr.EndRow + 1):
            for c in range(addr.StartColumn, addr.EndColumn + 1):
                out.add((r, c))
    return out


# Formatting properties checked for a DIRECT_VALUE state. Only
# properties that exist on a Calc cell: getPropertyStates reports
# DIRECT_VALUE for unknown names too, which would flag every
# collection (CharHidden is such a name in LibreOffice 24.2, so
# hidden-character-only formatting is not detected here).
_FORMAT_PROPS = (
    "CharWeight", "CharPosture", "CharColor", "CharHeight",
    "CharFontName", "CharUnderline", "CharStrikeout",
    "CharContoured", "CharShadowed", "CellBackColor",
    "IsCellBackgroundTransparent", "TableBorder", "NumberFormat",
    "HoriJustify", "VertJustify", "ParaAdjust", "IsTextWrapped",
    "ShrinkToFit", "ParaIndent", "RotateAngle", "ShadowFormat",
    "CellProtection")


def _formatted_ranges(sheet):
    """Ranges with non-default formatting: [(r1, c1, r2, c2), ...].

    queryContentCells(HARDATTR|STYLES|EDITATTR = 32|64|256)
    returns no ranges in LibreOffice (verified headless
    30 Dec 2026: 0 ranges on a sheet with 45 empty formatted
    cells beyond the data, and on a bounded range too), so a
    check built on it never fires. The unique format ranges
    partition the sheet into equal-format collections instead:
    a collection counts as formatted when it uses a named style
    other than Default or any formatting property is set
    directly on it. Range arithmetic only, one batch UNO call
    per collection, no per-cell scan.
    """
    out = []
    try:
        unique = sheet.getUniqueCellFormatRanges()
    except Exception:
        return out
    for i in range(unique.Count):
        try:
            coll = unique.getByIndex(i)
            style = coll.CellStyle
            states = coll.getPropertyStates(_FORMAT_PROPS)
            direct = [prop for prop, state in
                      zip(_FORMAT_PROPS, states)
                      if "DIRECT" in str(state)]
            # direct values equal to the default are not
            # formatting (point 38): transparent background,
            # automatic colours left behind by imports/Ctrl+M
            if direct:
                try:
                    vals = coll.getPropertyValues(tuple(direct))
                    keep = []
                    for prop, val in zip(direct, vals):
                        if prop == "IsCellBackgroundTransparent" and val:
                            continue
                        if prop in ("CharColor", "CellBackColor") \
                                and val in (-1, None):
                            continue
                        keep.append(prop)
                    direct = keep
                except Exception:
                    pass
            if style not in ("Default", "", None):
                kind, detail = "style", str(style)
            elif direct:
                kind, detail = "direct", ",".join(direct[:4])
            else:
                continue
            for j in range(coll.Count):
                addr = coll.getByIndex(j).RangeAddress
                out.append((addr.StartRow, addr.StartColumn,
                            addr.EndRow, addr.EndColumn,
                            kind, detail))
        except Exception:
            continue
    return out


def _coalesce_ranges(ranges):
    """Merge adjacent rectangles (same columns/rows) exactly.

    Vertical pass then horizontal pass, repeated once: the union
    is unchanged, only the rectangle count drops, so a formatted
    block split by content rows stays a handful of ranges to
    select instead of one per row (point 39).
    """
    rects = [(min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2))
             for r1, c1, r2, c2 in ranges if r2 >= r1 and c2 >= c1]
    for _ in range(2):
        by_cols = {}
        for r1, c1, r2, c2 in rects:
            by_cols.setdefault((c1, c2), []).append((r1, r2))
        rects = []
        for (c1, c2), spans in by_cols.items():
            spans.sort()
            cur1, cur2 = spans[0]
            for r1, r2 in spans[1:]:
                if r1 <= cur2 + 1:
                    cur2 = max(cur2, r2)
                else:
                    rects.append((cur1, c1, cur2, c2))
                    cur1, cur2 = r1, r2
            rects.append((cur1, c1, cur2, c2))
        by_rows = {}
        for r1, c1, r2, c2 in rects:
            by_rows.setdefault((r1, r2), []).append((c1, c2))
        rects = []
        for (r1, r2), spans in by_rows.items():
            spans.sort()
            cur1, cur2 = spans[0]
            for c1, c2 in spans[1:]:
                if c1 <= cur2 + 1:
                    cur2 = max(cur2, c2)
                else:
                    rects.append((r1, cur1, r2, cur2))
                    cur1, cur2 = c1, c2
            rects.append((r1, cur1, r2, cur2))
    return sorted(rects)


def _empty_segments(parts, content_pos):
    """Row-segment subtraction, before coalescing (see below)."""
    out = []
    for r1, c1, r2, c2 in parts:
        rows = {}
        for (r, c) in content_pos:
            if r1 <= r <= r2 and c1 <= c <= c2:
                rows.setdefault(r, []).append(c)
        if not rows:
            out.append((r1, c1, r2, c2))
            continue
        prev = r1
        for r in sorted(rows):
            if r > prev:
                out.append((prev, c1, r - 1, c2))
            start = c1
            for c in sorted(set(rows[r])):
                if c > start:
                    out.append((r, start, r, c - 1))
                start = max(start, c + 1)
            if start <= c2:
                out.append((r, start, r, c2))
            prev = r + 1
        if prev <= r2:
            out.append((prev, c1, r2, c2))
    return out


def _empty_ranges(parts, content_pos):
    """Formatted parts minus content cells, as exact rectangles.

    Point 39: clicking the finding selects every empty formatted
    cell together so the user can press Ctrl+M. Near the data a
    formatted range also covers content cells, and selecting it
    whole would strip their formatting too, so content positions
    are subtracted exactly. Both orientations are tried (row
    segments and, transposed, column segments) and the one with
    fewer coalesced rectangles wins: a tall empty column beside
    sparse content stays a handful of ranges, never one per row.
    """
    if parts:  # only content inside the parts' bounding box
        br1 = min(r1 for r1, _, _, _ in parts)
        bc1 = min(c1 for _, c1, _, _ in parts)
        br2 = max(r2 for _, _, r2, _ in parts)
        bc2 = max(c2 for _, _, _, c2 in parts)
        content_pos = {(r, c) for r, c in content_pos
                       if br1 <= r <= br2 and bc1 <= c <= bc2}
    by_row = _coalesce_ranges(_empty_segments(parts, content_pos))
    t_parts = [(c1, r1, c2, r2) for r1, c1, r2, c2 in parts]
    t_content = {(c, r) for r, c in content_pos}
    by_col = [(r1, c1, r2, c2) for c1, r1, c2, r2 in
              _coalesce_ranges(_empty_segments(t_parts, t_content))]
    return sorted(by_col) if len(by_col) < len(by_row) else by_row


def _formatting_counts(franges, content_pos, max_r, max_c):
    """Beyond/near empty-formatted counts by range arithmetic.

    franges are disjoint (unique format ranges partition the
    sheet). Near means row <= max_r + 5 and column <= max_c + 2;
    content cells lie within the data bounds, so none of them is
    beyond and the beyond count is pure formatted area there.
    Returns (beyond, empty_near), each None below its threshold:
    beyond = (count, max_row, max_col, (row, col) first cell,
    origins, selectable ranges) for count >= 20, empty_near =
    (count, (row, col) first cell, [(r1, c1, r2, c2, empty)
    largest ranges], selectable ranges) for count >= 100
    (point 37: say where, not just how many). Selectable ranges
    cover exactly the empty formatted cells (point 39): beyond
    the data there is no content by construction, near the data
    content cells are subtracted, so Ctrl+M after the click can
    never strip formatting from a cell with content.
    No position set is ever expanded:
    a whole formatted column stays O(ranges), not O(cells).
    """
    near_r, near_c = max_r + 5, max_c + 2
    beyond_n = 0
    beyond_max_r = beyond_max_c = -1
    beyond_first = None
    beyond_parts = []
    origins = {}
    near_parts = []
    near_area = 0
    for fr in franges:
        r1, c1, r2, c2 = fr[:4]
        kind = fr[4] if len(fr) > 4 else "direct"
        odetail = fr[5] if len(fr) > 5 else ""
        if r1 <= near_r and c1 <= near_c:
            part = (r1, c1, min(r2, near_r), min(c2, near_c))
            near_parts.append(part)
            near_area += (part[2] - part[0] + 1) * \
                (part[3] - part[1] + 1)
        parts = []
        if r2 > near_r:  # strip below the near zone
            parts.append((max(r1, near_r + 1), c1, r2, c2))
        if c2 > near_c:  # strip right of the near zone
            parts.append((r1, max(c1, near_c + 1),
                          min(r2, near_r), c2))
        for pr1, pc1, pr2, pc2 in parts:
            if pr2 < pr1 or pc2 < pc1:
                continue
            area = (pr2 - pr1 + 1) * (pc2 - pc1 + 1)
            beyond_n += area
            beyond_parts.append((pr1, pc1, pr2, pc2))
            key = (kind, odetail)
            o = origins.setdefault(key, [0, pr1, pc1, pr2, pc2])
            o[0] += area
            o[1] = min(o[1], pr1); o[2] = min(o[2], pc1)
            o[3] = max(o[3], pr2); o[4] = max(o[4], pc2)
            beyond_max_r = max(beyond_max_r, pr2)
            beyond_max_c = max(beyond_max_c, pc2)
            if beyond_first is None or (pr1, pc1) < beyond_first:
                beyond_first = (pr1, pc1)
    beyond = None
    if beyond_n >= 20:
        top = sorted(((k[0], k[1], v[0], v[1], v[2], v[3], v[4])
                      for k, v in origins.items()),
                     key=lambda t: t[2], reverse=True)[:3]
        beyond = (beyond_n, beyond_max_r, beyond_max_c,
                  beyond_first, top,
                  _coalesce_ranges(beyond_parts))
    empty_near = None
    if near_area >= 100:
        # formatted content cells inside the near zone; largest
        # ranges first so the membership test hits early
        ordered = sorted(
            franges,
            key=lambda r: (r[2] - r[0] + 1) * (r[3] - r[1] + 1),
            reverse=True)
        formatted_content = sum(
            1 for (r, c) in content_pos
            if any(r1 <= r <= r2 and c1 <= c <= c2
                   for r1, c1, r2, c2, *_x in ordered))
        # empty count per near range, for the detail (point
        # 37): one pass over the content, ranges are disjoint
        content_in_part = [0] * len(near_parts)
        if len(near_parts) <= 200:
            for (r, c) in content_pos:
                for _pi, (r1, c1, r2, c2) in enumerate(near_parts):
                    if r1 <= r <= r2 and c1 <= c <= c2:
                        content_in_part[_pi] += 1
                        break
        empty_n = near_area - formatted_content
        if empty_n >= 100:
            first = None
            for r1, c1, r2, c2 in sorted(near_parts):
                if first is not None and r1 > first[0]:
                    break
                for r in range(r1, r2 + 1):
                    if first is not None and r > first[0]:
                        break
                    for c in range(c1, c2 + 1):
                        if (r, c) not in content_pos:
                            if first is None or (r, c) < first:
                                first = (r, c)
                            break
            ranges_detail = sorted(
                ((r1, c1, r2, c2,
                  (r2 - r1 + 1) * (c2 - c1 + 1)
                  - content_in_part[_pi])
                 for _pi, (r1, c1, r2, c2)
                 in enumerate(near_parts)),
                key=lambda t: t[4], reverse=True)
            ranges_detail = [t for t in ranges_detail
                             if t[4] > 0][:5]
            empty_near = (empty_n, first, ranges_detail,
                          _empty_ranges(near_parts,
                                        content_pos))
    return beyond, empty_near


def extract(doc, only_sheet=None, progress=None):
    gen = _extract_gen(doc, only_sheet, progress)
    while True:
        try:
            next(gen)
        except StopIteration as done:
            return done.value


def _extract_gen(doc, only_sheet=None, progress=None):
    include_globals = True
    if isinstance(only_sheet, tuple):
        only_sheet, include_globals = only_sheet
    """Live Calc document -> pure-core structures.

    Cell type comes from queryContentCells (FORMULA=16,
    STRING=4), not from cell.Type: in field testing the comparison
    with the enum did not recognise formulas and texts, and the
    analysis lost grouping and suspects.
    """
    cells, hidden = {}, set()
    extra = {"named_local": {}, "hidden_rows": {}, "hidden_cols": {},
             "very_hidden": set(), "cond_formats": [], "validations": [],
             "hidden_inventory": {}, "formatting_beyond": {},
             "cond_rules": [], "unlocked": {}, "invisible": [],
             "formatting_empty": {}, "formats": [],
             "cell_styles": [], "cell_visual": [],
             "format_locales": [],
             "col_widths": {}, "cell_font_heights": {},
             "cell_fonts": [], "text_layout": {},
             "row_heights": {}, "row_optimal": set(),
             "include_globals": include_globals}
    date_formats = {}
    try:
        number_formats = doc.NumberFormats
    except Exception:
        number_formats = None
    _done = [0]
    _total = [0]
    if progress is not None:
        for _name in doc.Sheets.ElementNames:
            if only_sheet and _name not in only_sheet:
                continue
            try:
                _sh = doc.Sheets.getByName(_name)
                for _a in _sh.queryContentCells(1 | 2 | 4 | 16) \
                        .RangeAddresses:
                    _total[0] += (_a.EndRow - _a.StartRow + 1) * \
                        (_a.EndColumn - _a.StartColumn + 1)
            except Exception:
                pass
        progress(0, _total[0])
    yield
    for _hn in doc.Sheets.ElementNames:
        try:
            if not doc.Sheets.getByName(_hn).IsVisible:
                hidden.add(_hn)
        except Exception:
            pass
    for name in doc.Sheets.ElementNames:
        if only_sheet and name not in only_sheet:
            continue
        sheet = doc.Sheets.getByName(name)
        yield
        if not sheet.IsVisible:
            try:
                if sheet.IsVeryHidden:
                    extra["very_hidden"].add(name)
            except Exception:
                pass
        try:
            local = {}
            for n in sheet.NamedRanges.ElementNames:
                local[n] = sheet.NamedRanges.getByName(n).Content
            if local:
                extra["named_local"][name] = local
        except Exception:
            pass
        try:
            for cf in sheet.ConditionalFormats.getConditionalFormats():
                ranges = []
                try:
                    for addr in cf.Range.getRangeAddresses():
                        ranges.append((addr.StartRow, addr.StartColumn,
                                       addr.EndRow, addr.EndColumn))
                except Exception:
                    pass
                if not ranges:
                    # fallback: single RangeAddress / AbsoluteName
                    try:
                        addr = cf.Range.RangeAddress
                        ranges.append((addr.StartRow, addr.StartColumn,
                                       addr.EndRow, addr.EndColumn))
                    except Exception:
                        pass
                if not ranges:
                    try:
                        abs_name = cf.Range.AbsoluteName
                        m_abs = re.search(
                            r"\$?([A-Z]{1,3})\$?(\d+)"
                            r"(?::\$?[A-Z]{0,3}\$?([A-Z]{1,3})"
                            r"\$?(\d+))?$", abs_name or "")
                        if m_abs:
                            c1 = inspector_core.col_index(m_abs.group(1))
                            r1 = int(m_abs.group(2)) - 1
                            c2 = inspector_core.col_index(
                                m_abs.group(3) or m_abs.group(1))
                            r2 = int(m_abs.group(4)
                                     or m_abs.group(2)) - 1
                            ranges.append((r1, c1, r2, c2))
                    except Exception:
                        pass
                try:
                    count = cf.Count
                except Exception:
                    try:
                        count = cf.getCount()
                    except Exception:
                        count = 0
                for i in range(count):
                    try:
                        e = cf.getByIndex(i)
                        formula1 = ""
                        style = ""
                        operator = ""
                        try:
                            operator = e.getPropertyValue("Operator")
                        except Exception:
                            operator = getattr(e, "Operator", "")
                        if operator in ("", None):
                            for _meth in ("getConditionOperator",
                                          "getOperator"):
                                try:
                                    operator = getattr(e, _meth)()
                                    break
                                except Exception:
                                    pass
                        for prop in ("Formula1", "StyleName"):
                            try:
                                val = e.getPropertyValue(prop)
                            except Exception:
                                val = getattr(e, prop, "")
                            if prop == "Formula1":
                                formula1 = val or ""
                            else:
                                style = val or ""
                        # Operator here is ConditionFormatOperator
                        # (long: EQUAL=0, LESS=1, GREATER=2,
                        # LESS_EQUAL=3, GREATER_EQUAL=4,
                        # NOT_EQUAL=5), not the legacy
                        # ConditionOperator enum: see
                        # inspector_core.cond_operator_symbol
                        # (point 35: the enum mapping turned
                        # ">100" into "<>100", zero findings).
                        symbol = inspector_core.cond_operator_symbol(
                            operator)
                        if formula1 and not formula1[0] in "<>=" and \
                                symbol:
                            formula1 = symbol + formula1
                        _m_fi = re.match(
                            r"^\$?[A-Za-z_][\w.]*\$?\d+"
                            r"\s*(>=|<=|<>|>|<|=)\s*(-?[\d.,]+)$",
                            formula1 or "")
                        if _m_fi:
                            formula1 = _m_fi.group(1) + _m_fi.group(2)
                    except Exception:
                        formula1, style = "", ""
                    extra["cond_formats"].append((name, "", formula1, ranges))
                    extra["cond_rules"].append({
                        "sheet": name, "ranges": ranges,
                        "formula": formula1, "style": style})
        except Exception:
            pass
        formula_pos = _positions(sheet, 16)
        text_pos = _positions(sheet, 4)
        date_pos = _positions(sheet, 2)
        # formulas in bulk per range (getFormulaArray), with
        # per-cell fallback if the bulk read does not respond
        bulk_formulas = {}
        try:
            for addr in sheet.queryContentCells(16).RangeAddresses:
                rng = sheet.getCellRangeByPosition(
                    addr.StartColumn, addr.StartRow,
                    addr.EndColumn, addr.EndRow)
                for i, row_vals in enumerate(rng.getFormulaArray()):
                    for j, val in enumerate(row_vals):
                        if val:
                            bulk_formulas[(addr.StartRow + i,
                                           addr.StartColumn + j)] = val
        except Exception:
            bulk_formulas = {}
        try:
            protected = bool(sheet.isProtected())
        except Exception:
            try:
                protected = bool(sheet.IsProtected)
            except Exception:
                protected = False
        fmt_cache = {}
        fmt_locale_cache = {}
        # formatted ranges for formatting beyond/near the data
        # (see _formatted_ranges: queryContentCells with the
        # formatting flags returns no ranges in LibreOffice)
        franges = _formatted_ranges(sheet)

        content_pos = set()
        min_r = min_c = None
        max_r = max_c = -1
        # CellFlags: VALUE=1, DATETIME=2, STRING=4, FORMULA=16
        for (r, c) in _positions(sheet, 1 | 2 | 4 | 16):
            _done[0] += 1
            if _done[0] % 200 == 0:
                if progress is not None and _done[0] % 1000 == 0:
                    progress(_done[0], _total[0])
                yield
            content_pos.add((r, c))
            if min_r is None or r < min_r:
                min_r = r
            if min_c is None or c < min_c:
                min_c = c
            if r > max_r:
                max_r = r
            if c > max_c:
                max_c = c
            cell = sheet.getCellByPosition(c, r)
            # a single UNO call for the basic properties
            try:
                (text, value, error, merged, validation,
                 num_fmt, char_hidden, char_c, back_c,
                 transp, cell_style, table_border,
                 char_height, char_font, text_wrapped,
                 shrink_fit, hori_justify) = \
                    cell.getPropertyValues(
                    ("String", "Value", "Error", "IsMerged",
                     "Validation", "NumberFormat", "CharHidden",
                     "CharColor", "CellBackColor",
                     "IsCellBackgroundTransparent", "CellStyle",
                     "TableBorder", "CharHeight", "CharFontName",
                     "IsTextWrapped", "ShrinkToFit", "HoriJustify"))
            except Exception:
                text, value, error = cell.String, cell.Value, cell.Error
                try:
                    merged = bool(cell.IsMerged)
                except Exception:
                    merged = False
                try:
                    validation = cell.Validation
                except Exception:
                    validation = None
                try:
                    num_fmt = cell.NumberFormat
                except Exception:
                    num_fmt = None
                char_hidden, char_c, back_c, transp = \
                    False, -1, -1, True
                cell_style, table_border, char_height = "", None, None
                char_font, text_wrapped = None, None
                shrink_fit, hori_justify = None, None
            if text is None:
                try: text = cell.String
                except Exception: text = ""
            if value is None or (value == 0 and text and
                                 text.strip() not in ("0", "0,0", "0.0")
                                 and (r, c) not in text_pos):
                try: value = cell.Value
                except Exception: value = value or 0
            if merged is None:
                try: merged = bool(cell.IsMerged)
                except Exception: merged = False
            if num_fmt is None:
                try: num_fmt = cell.NumberFormat
                except Exception: num_fmt = None
            if not error and (r, c) in formula_pos:
                # getPropertyValues can return Error=None even
                # for error cells: re-read the single property
                try:
                    error = cell.Error or 0
                except Exception:
                    error = 0
                if not error and text and (text.startswith("#")
                                           or text.startswith("Err:")):
                    error = 1
            formula = bulk_formulas.get((r, c))
            if not formula and (r, c) in formula_pos:
                try:
                    formula = cell.Formula
                except Exception:
                    formula = None
            if not formula and (text or "").startswith("="):
                try:
                    if cell.Formula.startswith("="):
                        formula = cell.Formula
                except Exception:
                    pass
            try:
                formula_local = cell.FormulaLocal if formula else None
            except Exception:
                formula_local = None
            if formula and len(formula) <= 300 and formula_local \
                    and len(formula_local) > 300:
                try:
                    _full = cell.Formula
                    if _full and len(_full) > len(formula):
                        formula = _full
                except Exception:
                    pass
            is_date = (r, c) in date_pos and not formula
            if number_formats is not None and not formula and \
                    (r, c) not in text_pos and num_fmt is not None:
                try:
                    if num_fmt not in date_formats:
                        _nf = number_formats.getByKey(num_fmt)
                        try:
                            _nf_type = _nf.Type
                        except Exception:
                            _nf_type = None
                        # Type decides (DATE bit); the string
                        # parse ignores [RED] & co. — searching
                        # [YMD] raw flagged red negative amounts
                        # as anomalous dates (point 36).
                        # CellFlags.DATETIME (date_pos) also
                        # covers pure times, so a known format
                        # must replace, not OR with, that flag:
                        # otherwise every HH:MM cell stayed
                        # is_date and was reported as an
                        # anomalous date (sheet 41).
                        date_formats[num_fmt] = \
                            inspector_core.is_date_format(
                                _nf.FormatString, _nf_type)
                    is_date = date_formats[num_fmt]
                except Exception:
                    pass
            try:
                if validation is not None and \
                        _enum_name(validation.Type) not in ("ANY", "0", ""):
                    _vf = getattr(validation, "Formula1", "") or ""
                    _vop = _enum_name(getattr(validation, "Operator", ""))
                    _vops = {"EQUAL": "=", "NOT_EQUAL": "<>",
                             "GREATER": ">", "GREATER_EQUAL": ">=",
                             "LESS": "<", "LESS_EQUAL": "<="}
                    if _vf and _vf[0] not in "<>=" and _vop in _vops:
                        _vf = _vops[_vop] + _vf
                    _vtype = _enum_name(getattr(validation, "Type", ""))
                    _vf2 = getattr(validation, "Formula2", "") or ""
                    extra["validations"].append(
                        (name, f"{inspector_core.col_name(c)}{r + 1}",
                         _vf, [(r, c, r, c)],
                         (_vtype, _vop,
                          getattr(validation, "Formula1", "") or "",
                          _vf2)))
            except Exception:
                pass
            info = {
                "formula": formula or "",
                "formula_local": formula_local,
                "text": text or "",
                "value": value or 0,
                "type": "FORMULA" if formula else
                        "TEXT" if (r, c) in text_pos else "VALUE",
                "error": error or 0,
                "is_date": is_date,
                "merged": bool(merged),
            }
            cells[(name, r, c)] = info
            # 44 sub 12/8/7 weak signals, same pass: cell style
            # name, background/border signature, font height.
            try:
                if cell_style is None:
                    cell_style = cell.CellStyle
                extra["cell_styles"].append(
                    ((name, r, c), str(cell_style or "")))
            except Exception:
                pass
            try:
                if back_c is None:
                    back_c = cell.CellBackColor
                if transp is None:
                    transp = bool(cell.IsCellBackgroundTransparent)
                if table_border is None:
                    try: table_border = cell.TableBorder
                    except Exception: table_border = None
                _bg = -1 if transp else int(back_c)
                _sides = []
                for _side in ("LeftLine", "RightLine", "TopLine",
                              "BottomLine"):
                    _line = getattr(table_border, _side, None) \
                        if table_border is not None else None
                    _sides.append(int(getattr(
                        _line, "LineWidth", 0) or 0)
                        if _line is not None else 0)
                extra["cell_visual"].append(
                    ((name, r, c), (_bg, tuple(_sides))))
            except Exception:
                pass
            try:
                if char_height:
                    extra["cell_font_heights"][(name, r, c)] = \
                        float(char_height)
            except Exception:
                pass
            # 45 sub 9: font family + size, same pass.  A failed
            # or empty CharFontName simply leaves the cell out
            # of the census (silent degradation).
            try:
                if char_font is None:
                    char_font = cell.CharFontName
                if char_font and char_height:
                    extra["cell_fonts"].append(
                        ((name, r, c),
                         (str(char_font), float(char_height))))
            except Exception:
                pass
            # 45 sub 8: text layout of text cells.  Only cells
            # whose three properties were actually read enter
            # text_layout, so a failed extraction silences the
            # truncated-text check instead of guessing.
            if (r, c) in text_pos or formula:
                try:
                    if text_wrapped is None:
                        text_wrapped = bool(cell.IsTextWrapped)
                    if shrink_fit is None:
                        shrink_fit = bool(cell.ShrinkToFit)
                    if hori_justify is None:
                        hori_justify = cell.HoriJustify
                    extra["text_layout"][(name, r, c)] = {
                        "wrapped": bool(text_wrapped),
                        "shrink": bool(shrink_fit),
                        "justify": _enum_name(hori_justify),
                    }
                except Exception:
                    pass
            # unlocked and invisible in the same pass (previously
            # a second full pass over all cells)
            if protected:
                try:
                    locked = bool(cell.CellProtection.IsLocked)
                except Exception:
                    locked = True
                if not locked:
                    unl = extra["unlocked"].setdefault(
                        name, {"cells": [], "formulas": []})
                    unl["formulas" if formula else "cells"].append(
                        (name, r, c))
            # Invisible check on every content cell: the old gate
            # queryContentCells(32|64|256) returns no ranges in
            # LibreOffice (verified headless 30 Dec 2026), so it
            # silently disabled this check. Colour/hidden props
            # ride in the batch call above: no extra UNO call.
            if True:
                reason, fmt = None, ""
                # batch can return None per property (CharHidden
                # verified): re-read only the missing ones
                if char_hidden is None:
                    try: char_hidden = bool(cell.CharHidden)
                    except Exception: char_hidden = False
                if char_c is None:
                    try: char_c = cell.CharColor
                    except Exception: char_c = -1
                if back_c is None:
                    try: back_c = cell.CellBackColor
                    except Exception: back_c = -1
                if transp is None:
                    try:
                        transp = bool(
                            cell.IsCellBackgroundTransparent)
                    except Exception: transp = True
                if char_hidden:
                    reason = "hidden"
                if reason is None:
                    try:
                        char_c, back_c = int(char_c), int(back_c)
                        if char_c >= 0 and (
                                (not transp and char_c == back_c) or
                                (transp and char_c == 0xFFFFFF)):
                            reason = "color"
                    except Exception:
                        pass
                if reason is None and number_formats is not None and \
                        num_fmt is not None:
                    try:
                        if num_fmt not in fmt_cache:
                            fmt_cache[num_fmt] = number_formats.getByKey(
                                num_fmt).FormatString or ""
                        fmt = fmt_cache[num_fmt]
                        sections = [re.sub(
                            r'\[[^\]]*\]|"[^"]*"', "", s).strip()
                            for s in fmt.split(";")]
                        if len(sections) >= 2 and not any(sections):
                            reason = "format"
                    except Exception:
                        pass
                if reason:
                    extra["invisible"].append(
                        ((name, r, c), reason, (text or "")[:40], fmt))
                # 44 sub 1/2/3/4/10/11: number format of numeric
                # content cells (formula results included), same
                # fmt_cache; sub 5 also needs the format of
                # numeric-looking text cells (@ format)
                if not error and ((r, c) not in text_pos or
                        inspector_core.NUMBER_RE.match(
                            (text or "").strip())):
                    try:
                        if number_formats is None or num_fmt is None:
                            raise ValueError("no number format")
                        if num_fmt not in fmt_cache:
                            fmt_cache[num_fmt] = number_formats.getByKey(
                                num_fmt).FormatString or ""
                        # Default-styled cells (no explicit style,
                        # e.g. plain 0.15 in a percent column) can
                        # report an empty FormatString: keep them
                        # as plain "General", otherwise the very
                        # minority cell sub 3/4/10 must flag is
                        # missing from the column census (field
                        # 1 Jan 2027, sheet 30 B7).
                        extra["formats"].append(
                            ((name, r, c),
                             fmt_cache[num_fmt] or "General"))
                        # 44 sub 9: locale is a NumberFormat
                        # property; FormatString has no [$-409]
                        # for plain date/number formats (field
                        # sheet 37 zero). Cache per format key.
                        if num_fmt not in fmt_locale_cache:
                            _loc = ""
                            try:
                                _l = number_formats.getByKey(
                                    num_fmt).Locale
                                _loc = "-".join(x for x in (
                                    getattr(_l, "Language", ""),
                                    getattr(_l, "Country", ""))
                                    if x)
                            except Exception:
                                _loc = ""
                            fmt_locale_cache[num_fmt] = _loc
                        if fmt_locale_cache[num_fmt]:
                            extra["format_locales"].append(
                                ((name, r, c),
                                 fmt_locale_cache[num_fmt]))
                    except Exception:
                        # Default format key lookup can fail:
                        # plain cell, still census it as General
                        extra["formats"].append(
                            ((name, r, c), "General"))
        if min_r is not None:
            # hidden rows/columns: a single pass (previously two)
            try:
                hidden_rows, hidden_cols = set(), set()
                mr = fr = mc = fc = 0
                first = None
                for r in range(min_r, max_r + 1):
                    if r % 500 == 0:
                        yield
                    row = sheet.Rows.getByIndex(r)
                    # 45 sub 8: fixed row height / optimal flag,
                    # same pass; failure leaves the row unknown
                    # and the wrap check silent for it
                    try:
                        extra["row_heights"][(name, r)] = \
                            int(row.Height)
                        if getattr(row, "IsOptimalHeight", False):
                            extra["row_optimal"].add((name, r))
                    except Exception:
                        pass
                    if not row.IsVisible:
                        hidden_rows.add(r)
                        if getattr(row, "IsFiltered", False):
                            fr += 1
                        else:
                            mr += 1
                        if first is None:
                            first = (name, r, min_c)
                for c in range(min_c, max_c + 1):
                    col = sheet.Columns.getByIndex(c)
                    try:
                        extra["col_widths"][(name, c)] = int(col.Width)
                    except Exception:
                        pass
                    if not col.IsVisible:
                        hidden_cols.add(c)
                        if getattr(col, "IsFiltered", False):
                            fc += 1
                        else:
                            mc += 1
                        if first is None:
                            first = (name, min_r, c)
                extra["hidden_rows"][name] = hidden_rows
                extra["hidden_cols"][name] = hidden_cols
                if mr or fr or mc or fc:
                    extra["hidden_inventory"][name] = (
                        mr, fr, mc, fc, first,
                        sorted(hidden_rows), sorted(hidden_cols))
            except Exception:
                pass
            # formatting beyond/near the data: range arithmetic,
            # without expanding millions of positions when
            # whole columns are formatted
            try:
                beyond, empty_near = _formatting_counts(
                    franges, content_pos, max_r, max_c)
                if beyond is not None:
                    extra["formatting_beyond"][name] = (
                        beyond[0], beyond[1], beyond[2],
                        (name, beyond[3][0], beyond[3][1]),
                        beyond[4] if len(beyond) > 4 else [],
                        [(name, r1, c1, r2, c2) for r1, c1, r2, c2
                         in (beyond[5] if len(beyond) > 5
                             else [])])
                if empty_near is not None:
                    extra["formatting_empty"][name] = (
                        empty_near[0],
                        (name, empty_near[1][0], empty_near[1][1]),
                        empty_near[2] if len(empty_near) > 2
                        else [],
                        [(name, r1, c1, r2, c2) for r1, c1, r2, c2
                         in (empty_near[3]
                             if len(empty_near) > 3 else [])])
            except Exception:
                pass
        # empty unlocked inputs inside the used area (protected sheet):
        # scan limited so huge files stay light.
        if protected and min_r is not None:
            try:
                if (max_r - min_r + 1) * (max_c - min_c + 1) <= 200000:
                    for r in range(min_r, max_r + 1):
                        yield
                        for c in range(min_c, max_c + 1):
                            if (r, c) in content_pos:
                                continue
                            try:
                                cell = sheet.getCellByPosition(c, r)
                                if not bool(cell.CellProtection.IsLocked):
                                    unl = extra["unlocked"].setdefault(
                                        name, {"cells": [],
                                               "formulas": []})
                                    unl["cells"].append((name, r, c))
                            except Exception:
                                pass
            except Exception:
                pass
    yield
    named = {}
    try:
        for name in doc.NamedRanges.ElementNames:
            named[name] = doc.NamedRanges.getByName(name).Content
    except Exception:
        pass
    return cells, named, hidden, extra


class _Listener(unohelper.Base, XActionListener):
    """One listener per button, with a fixed command: in field
    testing the Close button did not close, so the event's
        ActionCommand is not relied upon."""

    def __init__(self, handler, command):
        self.handler = handler
        self.command = command

    def actionPerformed(self, event):
        self.handler.on_action(self.command)

    def disposing(self, event):
        pass


class _GridSelection(unohelper.Base, XGridSelectionListener):
    """As soon as the selection lands beyond the first column, bring
        it straight back to the left: no visible centring."""

    def __init__(self, handler):
        self.handler = handler

    def selectionChanged(self, event):
        try:
            grid = self.handler.grid
            if grid.getCurrentColumn() > 0:
                grid.goToCell(0, max(0, grid.getCurrentRow()))
        except Exception:
            pass

    def disposing(self, event):
        pass


class _MouseListener(unohelper.Base, XMouseListener,
                     XMouseMotionListener):
    def __init__(self, handler):
        self.handler = handler

    def mousePressed(self, event):
        self._press = (event.X, event.Y)
        self._pressed_row = None
        try:
            grid = self.handler.grid
            if grid and event.Y >= 28:
                self._pressed_row = grid.getRowAtPoint(event.X, event.Y)
        except Exception:
            pass

    def mouseReleased(self, event):
        press = getattr(self, "_press", None)
        if press and (abs(event.X - press[0]) > 5 or
                      abs(event.Y - press[1]) > 5):
            return  # drag (scrollbar/column), not a click
        # single click on a row with a cell: jump straight to the cell.
        # On release the selection is already updated; clicks on the
        # scrollbar (last ~20 pixels) do not count.
        if event.ClickCount != 1:
            return
        if getattr(self.handler, "grid", None):
            # no jump if the click is on the scrollbars
            try:
                size = self.handler.grid.PosSize
                if event.Y < 28 or event.Y > size.Height - 22 or \
                        event.X > size.Width - 22:
                    return
            except Exception:
                pass
        if not getattr(self.handler, "grid", None):
            try:
                width = self.handler.dialog.getControl("lst").PosSize.Width
                if event.X > width - 20:
                    return
            except Exception:
                pass
        self.handler.on_action("goto")
        try:
            grid = self.handler.grid
            grid.goToCell(0, max(0, grid.getCurrentRow()))
        except Exception:
            pass

    def mouseMoved(self, event):
        try:
            grid = self.handler.grid
            row = grid.getRowAtPoint(event.X, event.Y)
            idx = self.handler._grid_map[row]
            text = self.handler.lines[idx]["text"]
            if grid.Model.HelpText != text:
                grid.Model.HelpText = text
        except Exception:
            pass

    def mouseDragged(self, event):
        pass

    def mouseEntered(self, event):
        pass

    def mouseExited(self, event):
        pass

    def disposing(self, event):
        pass


class _CategoryListener(unohelper.Base, XItemListener):
    def __init__(self, handler):
        self.handler = handler

    def itemStateChanged(self, event):
        self.handler.on_action("category")

    def disposing(self, event):
        pass


class _TopListener(unohelper.Base, XTopWindowListener):
    """The non-modal window's X: closes and releases the reference."""

    def __init__(self, handler):
        self.handler = handler

    def windowClosing(self, event):
        self.handler.close()

    def windowOpened(self, event):
        pass

    def windowClosed(self, event):
        pass

    def windowMinimized(self, event):
        pass

    def windowNormalized(self, event):
        pass

    def windowActivated(self, event):
        pass

    def windowDeactivated(self, event):
        pass

    def disposing(self, event):
        pass


class _WindowListener(unohelper.Base, XWindowListener):
    def __init__(self, handler):
        self.handler = handler

    def windowResized(self, event):
        self.handler.layout(event.Width, event.Height)

    def windowMoved(self, event):
        try:
            self.handler._update_arrows()
            self.handler._place_detective()
        except Exception:
            pass

    def windowShown(self, event):
        pass

    def windowHidden(self, event):
        pass

    def disposing(self, event):
        pass


class _RepaintCallback(unohelper.Base, XCallback):
    """Second full invalidation after a resize settles.

    windowResized fires while the peer is still being resized:
    invalidating only then can leave the grid's old scrollbar /
    row lines painted in the newly exposed area (field 2 Jan
    2027). AsyncCallback runs on the main thread once the
    current event batch drains, so the final size is painted.
    """

    def __init__(self, handler):
        self.handler = handler

    def notify(self, data):
        self.handler._repaint_pending = False
        self.handler._invalidate_all()

    def disposing(self, event):
        pass


def _prop(name, value):
    prop = uno.createUnoStruct("com.sun.star.beans.PropertyValue")
    prop.Name, prop.Value = name, value
    return prop


class _Cancelled(Exception):
    pass


import queue as _queue
_ui_queue = _queue.Queue()
_ui_pump_ref = []


class _UiPump(unohelper.Base, XCallback):
    """Drain the UI queue on the main thread.

    AsyncCallback.addCallback from a non-main thread is a no-op in
    LibreOffice: the pump is started from the main thread and
    reposts itself while the analysis runs. The worker thread
    only puts Python objects on the queue, never AWT calls.
    """

    def __init__(self, ctx, owner):
        self.ctx, self.owner = ctx, owner

    def notify(self, data):
        # Budget per round: never monopolise the main thread,
        # otherwise repaint and input stay queued and the window
        # shows blank. When the queue is empty, wait before reposting:
        # immediate reposting in a tight loop starves drawing.
        try:
            deadline = time.monotonic() + 0.025
            worked = False
            while time.monotonic() < deadline:
                try:
                    fn = _ui_queue.get_nowait()
                except _queue.Empty:
                    break
                worked = True
                try:
                    fn()
                except Exception:
                    pass
            if getattr(self.owner, "_busy", False) or \
                    getattr(self.owner, "_grid_pending", None) or \
                    not _ui_queue.empty():
                if not worked:
                    time.sleep(0.04)
                svc = self.ctx.ServiceManager.createInstanceWithContext(
                    "com.sun.star.awt.AsyncCallback", self.ctx)
                svc.addCallback(self, None)
            else:
                _ui_pump_ref.clear()
        except Exception:
            _ui_pump_ref.clear()

    def disposing(self, event):
        pass


def _start_ui_pump(ctx, owner):
    if _ui_pump_ref:
        _ui_pump_ref[0].owner = owner
        return
    pump = _UiPump(ctx, owner)
    _ui_pump_ref[:] = [pump]
    svc = ctx.ServiceManager.createInstanceWithContext(
        "com.sun.star.awt.AsyncCallback", ctx)
    svc.addCallback(pump, None)


class _Progress:
    """Non-modal progress window, updated from the worker
    thread (like the slide-in: AWT calls from a separate thread
    work as long as the main thread is free in the event
    loop). It only appears if the analysis takes more than ~0.7 s:
    on small files, no flicker.
    """

    def __init__(self, ctx, lang):
        self.ctx, self.lang = ctx, lang
        self.cancelled = False
        self.done_flag = False
        self._shown = False
        self._last = 0.0
        self._t0 = time.time()
        smgr = ctx.ServiceManager
        model = smgr.createInstanceWithContext(
            "com.sun.star.awt.UnoControlDialogModel", ctx)
        model.Width, model.Height = 260, 104
        model.Title = "Calc Inspector"
        for name, y, h, label, size, bold in (
                ("lblHeadTitle", 0, 18, "Calc Inspector", 15, 150),
                ("lblHeadSub", 18, 12, tr(lang, "tagline"), 9.5, 100)):
            head = model.createInstance(
                "com.sun.star.awt.UnoControlFixedTextModel")
            head.PositionX, head.PositionY = 0, y
            head.Width, head.Height = 260, h
            head.Label, head.Align = label, 1
            head.FontHeight, head.FontWeight = size, bold
            head.TextColor, head.BackgroundColor = 0xFFFFFF, 0x2F5496
            model.insertByName(name, head)
        phase = model.createInstance(
            "com.sun.star.awt.UnoControlFixedTextModel")
        phase.PositionX, phase.PositionY = 12, 38
        phase.Width, phase.Height = 236, 14
        phase.Label = tr(lang, "analyzing")
        phase.FontWeight = 150
        model.insertByName("lblPhase", phase)
        bar = model.createInstance(
            "com.sun.star.awt.UnoControlProgressBarModel")
        bar.PositionX, bar.PositionY = 12, 56
        bar.Width, bar.Height = 236, 14
        bar.ProgressValueMin, bar.ProgressValueMax = 0, 100
        bar.ProgressValue = 0
        model.insertByName("bar", bar)
        info = model.createInstance(
            "com.sun.star.awt.UnoControlFixedTextModel")
        info.PositionX, info.PositionY = 12, 74
        info.Width, info.Height = 170, 14
        info.Label = ""
        model.insertByName("lblInfo", info)
        btn = model.createInstance(
            "com.sun.star.awt.UnoControlButtonModel")
        btn.PositionX, btn.PositionY = 196, 82
        btn.Width, btn.Height = 52, 16
        btn.Label = tr(lang, "cancel")
        model.insertByName("btnCancel", btn)
        self.dialog = smgr.createInstanceWithContext(
            "com.sun.star.awt.UnoControlDialog", ctx)
        self.dialog.setModel(model)
        toolkit = smgr.createInstanceWithContext(
            "com.sun.star.awt.Toolkit", ctx)
        self.dialog.createPeer(toolkit, None)
        try:
            area = toolkit.getWorkArea()
            size = self.dialog.PosSize
            self.dialog.setPosSize(
                area.X + (area.Width - size.Width) // 2,
                area.Y + (area.Height - size.Height) // 2, 0, 0, 3)
        except Exception:
            pass
        self.dialog.setVisible(False)
        self._listener = _CancelListener(self)
        self.dialog.getControl("btnCancel").addActionListener(
            self._listener)
        import threading
        threading.Thread(target=self._show_later, daemon=True).start()

    def _show_later(self):
        time.sleep(0.7)
        if not self.done_flag and not self.cancelled:
            def show():
                if not self.done_flag and not self.cancelled:
                    try:
                        self.dialog.setVisible(True)
                        self._shown = True
                    except Exception:
                        pass
            _ui_queue.put(show)

    def update(self, fraction, phase_key, done=None, total=None):
        """fraction 0..1; raises _Cancelled if the user cancels."""
        if self.cancelled:
            raise _Cancelled()
        now = time.time()
        if now - self._last < 0.15 and fraction < 1.0:
            return
        self._last = now
        # Short pause in the worker thread: extract() makes continuous
        # UNO calls that hold the SolarMutex; without yielding, the
        # main thread cannot redraw window and progress bar
        # (blank window). ~15 ms every ~150 ms costs ~10% of the time
        # but keeps the interface alive.
        import threading as _th
        if _th.current_thread() is not _th.main_thread():
            time.sleep(0.015)
        fraction = max(0.0, min(1.0, fraction))
        elapsed = now - self._t0
        eta = ""
        if fraction > 0.02 and elapsed > 1.0:
            left = elapsed * (1.0 - fraction) / fraction
            eta = f"{int(left // 60)}:{int(left % 60):02d}"
        self._pending = (fraction, phase_key, done, total, eta)
        if getattr(self, "_queued", False):
            return
        self._queued = True
        def apply_ui():
            self._queued = False
            fraction, phase_key, done, total, eta = self._pending
            try:
                self.dialog.getControl("bar").Model.ProgressValue = \
                    int(fraction * 100)
                self.dialog.getControl("lblPhase").Model.Label = \
                    tr(self.lang, phase_key)
                parts = [f"{int(fraction * 100)}%"]
                if total:
                    parts.append(tr(self.lang, "progress_cells",
                                    done=f"{done:,}".replace(",", "."),
                                    total=f"{total:,}".replace(",", ".")))
                if eta:
                    parts.append(tr(self.lang, "progress_eta", eta=eta))
                self.dialog.getControl("lblInfo").Model.Label = \
                    " · ".join(parts)
            except Exception:
                pass
        _ui_queue.put(apply_ui)

    def close(self):
        self.done_flag = True
        def do_close():
            try:
                self.dialog.setVisible(False)
                self.dialog.dispose()
            except Exception:
                pass
        _ui_queue.put(do_close)


class _CancelListener(unohelper.Base, XActionListener):
    def __init__(self, progress):
        self.progress = progress

    def actionPerformed(self, event):
        self.progress.cancelled = True

    def disposing(self, event):
        pass


class _DetectiveDialog:
    """40/42 contextual window (field 1 Jan 2027).

    The Detective buttons used to sit permanently in the main
    window: easy to miss, and they acted on whatever line was
    last selected, so Trace error could jump to another sheet
    (28 -> 29) when the stale selection was an invalid-data
    row there. Now they live in this small separate window,
    shown only when an error / invalid-data row is clicked,
    labelled with that cell, acting on that exact snapshot.
    """

    def __init__(self, owner):
        self.owner = owner
        ctx, lang = owner.ctx, owner.lang
        smgr = ctx.ServiceManager
        model = smgr.createInstanceWithContext(
            "com.sun.star.awt.UnoControlDialogModel", ctx)
        model.Width, model.Height = 316, 74
        model.Title = tr(lang, "det_title")
        try:
            model.BackgroundColor = 0xF2F2F2
        except Exception:
            pass
        def add(kind, name, x, y, w, h, **props):
            ctrl = model.createInstance(
                f"com.sun.star.awt.UnoControl{kind}Model")
            ctrl.PositionX, ctrl.PositionY = x, y
            ctrl.Width, ctrl.Height = w, h
            for k, v in props.items():
                try:
                    setattr(ctrl, k, v)
                except Exception:
                    pass
            model.insertByName(name, ctrl)
            return ctrl
        add("FixedText", "lblDetWhere", 0, 0, 316, 18,
            Label="", Align=1, FontHeight=11, FontWeight=150,
            TextColor=0xFFFFFF, BackgroundColor=0x2F5496)
        self.buttons = {}
        for name, key, command in (
                ("btnDetError", "det_error", "detective:error"),
                ("btnDetPrec", "det_prec", "detective:precedents"),
                ("btnDetDep", "det_dep", "detective:dependents"),
                ("btnDetInvalid", "det_invalid", "detective:invalid"),
                ("btnDetClear", "det_clear", "detective:clear"),
                ("btnDetClose", "close", "detective:close")):
            add("Button", name, 8, 26, 96, 18,
                Label=tr(lang, key), ActionCommand=command)
            self.buttons[name] = command
        self.dialog = smgr.createInstanceWithContext(
            "com.sun.star.awt.UnoControlDialog", ctx)
        model.PositionX, model.PositionY = -3000, -3000
        self.dialog.setModel(model)
        toolkit = smgr.createInstanceWithContext(
            "com.sun.star.awt.Toolkit", ctx)
        self.dialog.createPeer(toolkit, None)
        self.dialog.setPosSize(-3000, -3000, 0, 0, 3)
        self.dialog.setVisible(False)
        self.listeners = []
        for name, command in self.buttons.items():
            listener = _Listener(owner, command)
            self.listeners.append(listener)
            self.dialog.getControl(name).addActionListener(listener)
        self.top_listener = _TopListener(self)
        try:
            self.dialog.addTopWindowListener(self.top_listener)
        except Exception:
            pass
        self.visible = False

    def show(self, mode, where):
        # error: trace/precedents/dependents + clear/close;
        # invalid: mark invalid + clear/close. Nothing else.
        names = (("btnDetError", "btnDetPrec", "btnDetDep",
                  "btnDetClear", "btnDetClose")
                 if mode == "error" else
                 ("btnDetInvalid", "btnDetClear", "btnDetClose"))
        try:
            self.dialog.getControl("lblDetWhere").Model.Label = \
                f"{tr(self.owner.lang, 'det_title')}: {where}"
        except Exception:
            pass
        # model units -> pixels via the label's peer size ratio
        try:
            lbl = self.dialog.getControl("lblDetWhere").PosSize
            scale = lbl.Width / 316.0 if lbl.Width else 2.0
        except Exception:
            scale = 2.0
        for name in self.buttons:
            ctrl = self.dialog.getControl(name)
            if name not in names:
                ctrl.setVisible(False)
                continue
            idx = names.index(name)
            x = (8 + (idx % 3) * 102) * scale
            y = (26 + (idx // 3) * 22) * scale
            ctrl.setPosSize(int(x), int(y), int(96 * scale),
                            int(18 * scale), 15)
            ctrl.setVisible(True)
        try:
            size = self.dialog.PosSize
            height = int((74 if mode == "error" else 52) * scale)
            self.dialog.setPosSize(size.X, size.Y, size.Width,
                                   height, 15)
        except Exception:
            pass
        self.visible = True
        self.owner._place_detective()
        self.dialog.setVisible(True)

    def close(self):
        self.owner._hide_detective()

    def hide(self):
        self.visible = False
        try:
            self.dialog.setVisible(False)
        except Exception:
            pass



class _Dialog:
    def __init__(self, ctx, doc, lang="it", scope_sheet=None):
        self.ctx, self.doc, self.lang = ctx, doc, lang
        self.scope_sheet = scope_sheet
        self.lines = []
        smgr = ctx.ServiceManager
        model = smgr.createInstanceWithContext(
            "com.sun.star.awt.UnoControlDialogModel", ctx)
        model.Width, model.Height = 320, 252
        model.Title = tr(lang, "dialog_title")
        try:
            model.BackgroundColor = 0xF2F2F2
        except Exception:
            pass
        try:
            model.Sizeable = True
        except Exception:
            pass

        def add(kind, name, x, y, w, h, **props):
            ctrl = model.createInstance(f"com.sun.star.awt.UnoControl{kind}Model")
            ctrl.PositionX, ctrl.PositionY = x, y
            ctrl.Width, ctrl.Height = w, h
            for k, v in props.items():
                try:
                    setattr(ctrl, k, v)
                except Exception:
                    pass
            model.insertByName(name, ctrl)
            return ctrl

        add("FixedText", "lblHeadTitle", 0, 0, 320, 18,
            Label="Calc Inspector", Align=1,
            FontHeight=15, FontWeight=150,
            TextColor=0xFFFFFF, BackgroundColor=0x2F5496)
        add("FixedText", "lblHeadSub", 0, 18, 320, 12,
            Label=tr(lang, "tagline"), Align=1,
            FontHeight=9.5,
            TextColor=0xFFFFFF, BackgroundColor=0x2F5496)
        add("FixedText", "lblSintesi", 8, 36, 304, 16,
            Label=tr(lang, "analyzing"),
            FontHeight=10, FontWeight=150, TextColor=0x1F3864)
        # tabs: All / Errors / Suspects / Info / Performance
        add("Button", "btnTabTutte", 8, 54, 52, 16,
            Label=tr(lang, "all_tab"))
        add("Button", "btnTabErrori", 60, 54, 62, 16,
            Label=tr(lang, "errors"))
        add("Button", "btnTabSospetti", 122, 54, 72, 16,
            Label=tr(lang, "suspects"))
        add("Button", "btnTabInfo", 194, 54, 50, 16,
            Label=tr(lang, "info"))
        add("Button", "btnTabPerf", 244, 54, 60, 16,
            Label=tr(lang, "performance"))
        add("FixedText", "lblCategoria", 8, 74, 66, 12,
            Label=tr(lang, "filter_category"), FontWeight=150, Align=1)
        add("Button", "btnCategoria", 76, 72, 236, 14,
            Label=tr(lang, "cat_all"))
        add("FixedText", "lblNota", 8, 88, 304, 14,
            Label="\u2192 " + tr(lang, "click_note"),
            FontHeight=9.5, FontWeight=150, TextColor=0x1F3864,
            BackgroundColor=0xDCE6F1)
        add("ListBox", "lst", 8, 105, 304, 107, HScroll=True, Border=1,
            FontName="Consolas", FontHeight=9,
            BackgroundColor=0xFFFFFF, TextColor=0x1A1A1A)
        add("Button", "btnAggiorna", 8, 220, 60, 18,
            Label=tr(lang, "reanalyze"), ActionCommand="refresh")
        add("Button", "btnFogli", 72, 220, 74, 18,
            Label=tr(lang, "sheets_btn"), ActionCommand="sheets")
        add("Button", "btnEsporta", 150, 220, 52, 18,
            Label=tr(lang, "export_btn"), ActionCommand="export")
        add("Button", "btnMeno", 206, 220, 16, 18,
            Label="−", ActionCommand="smaller")
        add("Button", "btnPiu", 224, 220, 16, 18,
            Label="+", ActionCommand="bigger")
        add("Button", "btnSinistra", 242, 220, 16, 18,
            Label="\u2190", ActionCommand="move:left")
        add("Button", "btnDestra", 260, 220, 16, 18,
            Label="\u2192", ActionCommand="move:right")
        add("Button", "btnChiudi", 278, 220, 34, 18,
            Label=tr(lang, "close"), ActionCommand="close")

        self.dialog = smgr.createInstanceWithContext(
            "com.sun.star.awt.UnoControlDialog", ctx)
        model.PositionX, model.PositionY = -3000, -3000  # no flash
        self.dialog.setModel(model)
        toolkit = smgr.createInstanceWithContext("com.sun.star.awt.Toolkit", ctx)
        self.dialog.createPeer(toolkit, None)
        self.dialog.setPosSize(-3000, -3000, 0, 0, 3)
        self.dialog.setVisible(False)  # born hidden, show() centres it
        self._make_grid(ctx)
        self.listeners = []
        for name, command in (("btnAggiorna", "refresh"),
                              ("btnFogli", "sheets"),
                              ("btnEsporta", "export"),
                              ("btnMeno", "smaller"),
                              ("btnPiu", "bigger"),
                              ("btnSinistra", "move:left"),
                              ("btnDestra", "move:right"),
                              ("btnTabTutte", "tab:TUTTE"),
                              ("btnTabPerf", "tab:PRESTAZIONI"),
                              ("btnTabErrori", "tab:ERRORE"),
                              ("btnTabSospetti", "tab:SOSPETTO"),
                              ("btnTabInfo", "tab:INFO"),
                              ("btnChiudi", "close")):
            listener = _Listener(self, command)
            self.listeners.append(listener)
            self.dialog.getControl(name).addActionListener(listener)
        self.categories = ["errors", "formulas", "data", "formatting",
                           "condformat", "names", "links", "structure",
                           "performance"]
        self.category_set = set()
        cat_listener = _Listener(self, "category")
        self.listeners.append(cat_listener)
        self.dialog.getControl("btnCategoria").addActionListener(
            cat_listener)
        self.mouse_listener = _MouseListener(self)
        self.dialog.getControl("lst").addMouseListener(self.mouse_listener)
        self.top_listener = _TopListener(self)
        try:
            self.dialog.addTopWindowListener(self.top_listener)
        except Exception:
            pass
        self.placement = "center"  # then "right" after the first jump
        self.tab = "TUTTE"
        self._update_vista()
        self.window_listener = _WindowListener(self)
        try:
            self.dialog.addWindowListener(self.window_listener)
        except Exception:
            pass
        # Do NOT start the analysis here: the worker would start before
        # show() makes the window visible, and extract()'s UNO calls
        # would saturate the SolarMutex, preventing the main
        # thread from drawing it (blank window on large files).
        # The first analysis starts from show(), right after setVisible.
        self._needs_first_refresh = True

    def layout(self, width, height):
        """Fit list and buttons to the current size (pixels)."""
        try:
            lst = self.dialog.getControl("lst")
            margin = lst.PosSize.X
            btn = self.dialog.getControl("btnChiudi")
            btn_y = height - btn.PosSize.Height - margin
            lst.setPosSize(margin, lst.PosSize.Y,
                           max(120, width - 2 * margin),
                           max(60, btn_y - lst.PosSize.Y - margin // 2), 15)
            if getattr(self, "grid", None):
                self.grid.setPosSize(
                    margin, lst.PosSize.Y,
                    max(120, width - 2 * margin),
                    max(60, btn_y - lst.PosSize.Y - margin // 2), 15)
            for hname in ("lblHeadTitle", "lblHeadSub"):
                head = self.dialog.getControl(hname)
                head.setPosSize(0, head.PosSize.Y, width,
                                head.PosSize.Height, 15)
            for name in ("lblSintesi", "lblNota"):
                ctrl = self.dialog.getControl(name)
                ctrl.setPosSize(ctrl.PosSize.X, ctrl.PosSize.Y,
                                max(120, width - 2 * margin),
                                ctrl.PosSize.Height, 15)
            # buttons in a row without overlaps, even when narrow
            names = ("btnAggiorna", "btnFogli", "btnEsporta",
                     "btnMeno", "btnPiu", "btnSinistra",
                     "btnDestra", "btnChiudi")
            if not hasattr(self, "_btn_widths"):
                self._btn_widths = [
                    self.dialog.getControl(n).PosSize.Width for n in names]
            widths = list(self._btn_widths)
            gap = margin // 2
            total = sum(widths) + gap * (len(names) - 1)
            avail = width - 2 * margin
            if total > avail:  # shrink proportionally
                scale = avail / total
                widths = [max(16 if w <= 16 else 28, int(w * scale))
                          for w in widths]
            tabs = ("btnTabTutte", "btnTabErrori", "btnTabSospetti",
                    "btnTabInfo", "btnTabPerf")
            if not hasattr(self, "_tab_widths"):
                self._tab_widths = [
                    self.dialog.getControl(n).PosSize.Width for n in tabs]
            tw = list(self._tab_widths)
            if sum(tw) > avail:
                s = avail / sum(tw)
                tw = [max(30, int(w * s)) for w in tw]
            x = margin
            for name, w in zip(tabs, tw):
                ctrl = self.dialog.getControl(name)
                ctrl.setPosSize(x, ctrl.PosSize.Y, w,
                                ctrl.PosSize.Height, 15)
                x += w
            cat = self.dialog.getControl("btnCategoria")
            cat.setPosSize(cat.PosSize.X, cat.PosSize.Y,
                           max(80, width - margin - cat.PosSize.X),
                           cat.PosSize.Height, 15)
            x = margin
            for name, w in zip(names, widths):
                ctrl = self.dialog.getControl(name)
                ctrl.setPosSize(x, btn_y, w, ctrl.PosSize.Height, 15)
                x += w + gap
            self._place_detective()
            # Repaint everything: resize artefacts otherwise stay.
            # XWindowPeer.invalidate takes InvalidateStyle flags,
            # NOT a rectangle (that is invalidateRect): passing a
            # Rectangle raised, was swallowed, and nothing was
            # ever invalidated (field artefacts 2 Jan 2027).
            self._invalidate_all()
            self._schedule_repaint()
        except Exception:
            pass

    def _invalidate_all(self):
        """Invalidate dialog + every control peer, grid included.

        CHILDREN=1 (InvalidateStyle): child windows too. No
        NOERASE flag, so the background is erased and stale
        scrollbar/row lines in newly exposed grid area go away.
        Each peer is invalidated separately: one failure must
        not skip the rest (the grid above all).
        """
        try:
            peer = self.dialog.getPeer()
            if peer is not None:
                peer.invalidate(1)  # CHILDREN
        except Exception:
            pass
        try:
            controls = list(self.dialog.getControls())
        except Exception:
            controls = []
        grid = getattr(self, "grid", None)
        if grid is not None and all(c is not grid for c in controls):
            controls.append(grid)
        for ctrl in controls:
            try:
                peer = ctrl.getPeer()
                if peer is not None:
                    peer.invalidate(1)  # CHILDREN
            except Exception:
                pass
        if grid is not None:
            try:
                gpeer = grid.getPeer()
                if gpeer is not None:
                    rect = uno.createUnoStruct(
                        "com.sun.star.awt.Rectangle")
                    rect.X, rect.Y = 0, 0
                    rect.Width = grid.PosSize.Width
                    rect.Height = grid.PosSize.Height
                    gpeer.invalidateRect(rect, 1)  # CHILDREN
            except Exception:
                pass

    def _schedule_repaint(self):
        """Coalesced deferred invalidation (main thread)."""
        if getattr(self, "_repaint_pending", False):
            return
        self._repaint_pending = True
        try:
            if not hasattr(self, "_repaint_cb"):
                self._repaint_cb = _RepaintCallback(self)
            svc = self.ctx.ServiceManager.createInstanceWithContext(
                "com.sun.star.awt.AsyncCallback", self.ctx)
            svc.addCallback(self._repaint_cb, None)
        except Exception:
            self._repaint_pending = False

    def _make_grid(self, ctx):
        """Grid TEST: visually replaces the list."""
        try:
            smgr = ctx.ServiceManager
            grid = smgr.createInstanceWithContext(
                "com.sun.star.awt.grid.UnoControlGrid", ctx)
            model = smgr.createInstanceWithContext(
                "com.sun.star.awt.grid.UnoControlGridModel", ctx)
            model.ShowColumnHeader = True
            model.ShowRowHeader = False
            cols = model.ColumnModel
            saved = _load_column_widths(ctx)
            for title, width in (
                    (tr(self.lang, "grid_severity"), saved[0]),
                    (tr(self.lang, "grid_cell"), saved[1]),
                    (tr(self.lang, "grid_problem"), saved[2])):
                col = cols.createColumn()
                col.Title = title
                col.ColumnWidth = width
                # manually resizable, but Flexibility 0: the grid
                # must not redistribute column widths by itself
                try:
                    col.Resizeable = True
                    col.Flexibility = 0
                except Exception:
                    pass
                cols.addColumn(col)
            data = smgr.createInstanceWithContext(
                "com.sun.star.awt.grid.DefaultGridDataModel", ctx)
            model.GridDataModel = data
            grid.setModel(model)
            self.dialog.addControl("grid", grid)
            lst = self.dialog.getControl("lst")
            grid.setPosSize(lst.PosSize.X, lst.PosSize.Y,
                            lst.PosSize.Width, lst.PosSize.Height, 15)
            lst.setVisible(False)
            self.grid, self.grid_data = grid, data
            listener = _MouseListener(self)
            grid.addMouseListener(listener)
            try:
                grid.addMouseMotionListener(listener)
            except Exception:
                pass
            self._grid_selection = _GridSelection(self)
            try:
                grid.addSelectionListener(self._grid_selection)
            except Exception:
                pass
        except Exception:
            self.grid = None

    GRID_LIMIT = 5000

    def _fill_grid(self):
        if not getattr(self, "grid", None):
            return False
        try:
            data = self.grid_data
            while data.RowCount:
                data.removeRow(0)
            self._grid_map = []
            shown = 0
            total_rows = sum(1 for l in self.lines
                             if l["text"].strip() and l.get("section")
                             not in ("other", "total", "header",
                                     "blank"))
            for idx, line in enumerate(self.lines):
                if not line["text"].strip() or \
                        line.get("section") in ("other", "total",
                                                "header", "blank"):
                    continue
                if shown >= 5000:
                    break
                shown += 1
                self._grid_map.append(idx)
                text = line["text"]
                cat = line.get("cat", "")
                where, _, rest = text.partition(" — ")
                # strip the leading [TAG] in every language
                # ([CAUSA], [CAUSE], [URSACHE], [SUSPECT], ...)
                where = re.sub(r"^\[[^\]]+\]\s*", "", where)
                if not rest:
                    # error rows: "[CAUSE] Sheet!B2 #REF! =formula"
                    clean = where.strip()
                    where = clean
                    parts = clean.split(" ", 1)
                    where = parts[0]
                    rest = parts[1] if len(parts) > 1 else ""
                data.addRow("", (cat_label(self.lang, cat),
                                 line.get("where") or where,
                                 rest or text))
            self._grid_notice = tr(
                self.lang, "grid_truncated", shown=shown,
                total=total_rows) if total_rows > shown else ""
            return True
        except Exception:
            return False


    def _work_area(self):
        """Usable screen area (x, y, width, height).

            Tries the toolkit work area; failing that, uses the
            Calc window as reference.
        """
        try:
            toolkit = self.ctx.ServiceManager.createInstanceWithContext(
                "com.sun.star.awt.Toolkit", self.ctx)
            area = toolkit.getWorkArea()
            if area.Width > 0 and area.Height > 0:
                return area.X, area.Y, area.Width, area.Height
        except Exception:
            pass
        frame = self.doc.CurrentController.Frame.ContainerWindow.PosSize
        return frame.X, frame.Y, frame.Width, frame.Height

    def _place(self, x, y, width, height):
        """Position the window keeping it inside the usable area."""
        try:
            ax, ay, aw, ah = self._work_area()
            x = min(max(x, ax), max(ax, ax + aw - width))
            y = min(max(y, ay), max(ay, ay + ah - height))
        except Exception:
            pass
        self.dialog.setPosSize(int(x), int(y), int(width), int(height), 15)

    def resize_by(self, factor):
        self.placement = self._current_placement()
        size = self.dialog.PosSize
        width = max(420, int(size.Width * factor))
        height = max(320, int(size.Height * factor))
        if self.placement == "left":
            try:
                ax, ay, aw, ah = self._work_area()
                x = ax + 8
            except Exception:
                x = size.X
            y = size.Y + (size.Height - height) // 2
        elif self.placement == "right":
            # Right edge anchored (never off-screen): the window
            # grows to the left, vertical centre unchanged.
            try:
                ax, ay, aw, ah = self._work_area()
                right = min(size.X + size.Width, ax + aw - 8)
            except Exception:
                right = size.X + size.Width
            x = right - width
            y = size.Y + (size.Height - height) // 2
        else:
            # Symmetric expansion around the current centre.
            x = size.X + (size.Width - width) // 2
            y = size.Y + (size.Height - height) // 2
        self._place(x, y, width, height)
        self.layout(width, height)

    def _anchor_x(self, placement, width):
        ax, ay, aw, ah = self._work_area()
        if placement == "left":
            return ax + 8
        if placement == "right":
            return ax + aw - width - 8
        return ax + (aw - width) // 2

    def _current_placement(self):
        try:
            size = self.dialog.PosSize
            ax, ay, aw, ah = self._work_area()
            centre = size.X + size.Width / 2
            if centre < ax + aw / 3:
                return "left"
            if centre > ax + 2 * aw / 3:
                return "right"
            return "center"
        except Exception:
            return getattr(self, "placement", "center")

    def _update_arrows(self):
        placement = self._current_placement()
        self.placement = placement
        try:
            self.dialog.getControl("btnSinistra").setVisible(
                placement != "left")
            self.dialog.getControl("btnDestra").setVisible(
                placement != "right")
        except Exception:
            pass

    def _move_to(self, placement):
        self.placement = placement
        self._animating = True
        try:
            size = self.dialog.PosSize
            x = self._anchor_x(placement, size.Width)
            dx = x - size.X
            if abs(dx) >= 40:
                steps = 14
                for i in range(1, steps + 1):
                    k = i / steps
                    ease = 1 - (1 - k) ** 3
                    self._place(int(size.X + dx * ease), size.Y,
                                size.Width, size.Height)
                    time.sleep(0.011)
            self._place(x, size.Y, size.Width, size.Height)
        except Exception:
            pass
        finally:
            self._animating = False
        self._update_arrows()
        self._place_detective()

    def move_right(self):
        self._move_to("right")

    def _select_line(self, sheet, sheet_name, line):
        """Select node + all cells/ranges of the line (read-only).

        Point 39: empty-formatted findings carry select_all and
        ranges covering exactly those cells; the node (first
        such cell) is inside them and must not be added again
        as an overlapping single-cell range. Selection only:
        removing the formatting stays the user's Ctrl+M.
        """
        ranges = []
        for _s, r1, c1, r2, c2 in (line.get("ranges") or []):
            if _s == sheet_name:
                ranges.append((min(r1, r2), min(c1, c2),
                               max(r1, r2), max(c1, c2)))

        def _inside(rr, cc):
            return any(r1 <= rr <= r2 and c1 <= cc <= c2
                       for r1, c1, r2, c2 in ranges)
        node = line.get("node")
        if node and not _inside(node[1], node[2]):
            ranges.insert(0, (node[1], node[2], node[1], node[2]))
        for _s, rr, cc in (line.get("cells") or []):
            if _s == sheet_name and not _inside(rr, cc):
                ranges.append((rr, cc, rr, cc))
        seen, uniq = set(), []
        for rg in ranges:
            if rg not in seen:
                seen.add(rg)
                uniq.append(rg)
        # select_all findings must stay complete (point 39):
        # a silent truncation would leave cells unselected and
        # Ctrl+M would clean only part of them
        uniq = uniq[:10000 if line.get("select_all") else 1000]
        if not uniq:
            return None
        controller = self.doc.CurrentController
        try:
            if len(uniq) == 1:
                r1, c1, r2, c2 = uniq[0]
                controller.select(sheet.getCellRangeByPosition(
                    c1, r1, c2, r2))
            else:
                container = self.doc.createInstance(
                    "com.sun.star.sheet.SheetCellRanges")
                addrs = tuple(
                    sheet.getCellRangeByPosition(c1, r1, c2, r2)
                    .RangeAddress for r1, c1, r2, c2 in uniq)
                container.addRangeAddresses(addrs, False)
                controller.select(container)
        except Exception:
            r1, c1 = uniq[0][0], uniq[0][1]
            controller.select(sheet.getCellRangeByPosition(
                c1, r1, c1, r1))
        self._last_cell = (sheet_name, uniq[0][0], uniq[0][1])
        return uniq

    def _visible_range(self):
        """(start_row, start_col, end_row, end_col) or None."""
        try:
            vis = self.doc.CurrentController.getVisibleRange()
            return (vis.StartRow, vis.StartColumn,
                    vis.EndRow, vis.EndColumn)
        except Exception:
            return None

    def _uncover_cell(self, sheet, r, c, vis_before=None):
        """Slide Inspector / scroll per Matteo's rule (0.15.4).

        Cell visible in the sheet: Inspector slides all the
        way to the opposite edge (left half -> right edge,
        right half -> left edge), the sheet does not move and
        the cell stays where it is. This holds wherever
        Inspector currently is, centre or arbitrary position
        included; whether it covers the cell is irrelevant,
        which is what made O2 fail in 0.15.0-0.15.3.
        Cell not visible: Inspector to the right edge and the
        sheet scrolled until the cell is centred between the
        sheet's left edge and Inspector's left edge.

        vis_before is the visible range captured before the
        cell was selected: selecting can itself scroll the
        view, and the decision must use where the cell was.
        """
        try:
            controller = self.doc.CurrentController
            cont = controller.Frame.ContainerWindow.PosSize
            comp = controller.Frame.ComponentWindow.PosSize
            # ComponentWindow is relative to ContainerWindow;
            # the dialog is absolute. One space for all rects.
            frame = (cont.X + comp.X, cont.Y + comp.Y,
                     comp.Width, comp.Height)
            dlg_ps = self.dialog.PosSize
            dlg = (dlg_ps.X, dlg_ps.Y, dlg_ps.Width, dlg_ps.Height)
            vis = vis_before or self._visible_range()
            if vis is None:
                return
            sr, sc, er, ec = vis
            in_range = sc <= c <= ec and sr <= r <= er

            def col_w(cc):
                col = sheet.Columns.getByIndex(cc)
                return col.Width if col.IsVisible else 0

            def row_h(rr):
                row = sheet.Rows.getByIndex(rr)
                return row.Height if row.IsVisible else 0

            # Cell rectangle by ratio over the visible columns/
            # rows; index-fraction fallback if widths fail, so
            # the slide decision never depends on them.
            cell = None
            total_w = total_h = 0
            try:
                total_w = sum(col_w(cc) for cc in range(sc, ec + 1))
                total_h = sum(row_h(rr) for rr in range(sr, er + 1))
                if total_w and total_h:
                    if c >= sc:
                        before_w = sum(col_w(cc) for cc in range(
                            sc, min(c, sc + 2000)))
                    else:
                        before_w = -sum(col_w(cc) for cc in range(
                            max(0, c), sc))
                    if r >= sr:
                        before_h = sum(row_h(rr) for rr in range(
                            sr, min(r, sr + 2000)))
                    else:
                        before_h = -sum(row_h(rr) for rr in range(
                            max(0, r), sr))
                    cell_w = col_w(c) or total_w / max(1, ec - sc + 1)
                    cell_h = row_h(r) or total_h / max(1, er - sr + 1)
                    cell = (frame[0] + frame[2] * before_w / total_w,
                            frame[1] + frame[3] * before_h / total_h,
                            max(1, frame[2] * cell_w / total_w),
                            max(1, frame[3] * cell_h / total_h))
            except Exception:
                cell = None
            if cell is None:
                fx_frac = (c - sc + 0.5) / max(1, ec - sc + 1)
                fy_frac = (r - sr + 0.5) / max(1, er - sr + 1)
                cell = (frame[0] + frame[2] * fx_frac - 20,
                        frame[1] + frame[3] * fy_frac - 8, 40, 16)
                total_w = total_h = 0
            # In the visible range but clipped by the frame
            # edge counts as not visible: centre it instead.
            visible = in_range and (
                frame[0] - 2 <= cell[0]
                and cell[0] + cell[2] <= frame[0] + frame[2] + 2
                and frame[1] - 2 <= cell[1]
                and cell[1] + cell[3] <= frame[1] + frame[3] + 2)
            plan = inspector_core.uncover_plan(
                cell, frame, dlg, self._work_area(),
                visible=visible)
            # Slide first: it must happen even if scrolling
            # below were to fail.
            self._move_to(plan["placement"])
            if not plan["scroll"]:
                return
            # Not visible: centre it in the strip between the
            # sheet's left edge and Inspector's left edge,
            # measured after the slide.
            ps = self.dialog.PosSize
            strip_x = frame[0]
            strip_w = min(ps.X, frame[0] + frame[2]) - strip_x
            if strip_w < 80:
                strip_x, strip_w = plan["strip"]
            if total_w:
                need = inspector_core.scroll_need_acc(
                    frame[0], frame[2], total_w,
                    strip_x + strip_w / 2,
                    col_w(c) or total_w / max(1, ec - sc + 1))
                widths = [col_w(cc) for cc in range(
                    max(0, c - 300), c)]
                first_c, _acc, _reached = \
                    inspector_core.choose_first_visible(
                        widths, c, need)
                controller.setFirstVisibleColumn(max(0, first_c))
            else:
                controller.setFirstVisibleColumn(max(0, c))
            if not (sr <= r <= er):
                if total_h:
                    need = inspector_core.scroll_need_acc(
                        frame[1], frame[3], total_h,
                        frame[1] + frame[3] / 2,
                        row_h(r) or total_h / max(1, er - sr + 1))
                    heights = [row_h(rr) for rr in range(
                        max(0, r - 300), r)]
                    first_r, _acc, _reached = \
                        inspector_core.choose_first_visible(
                            heights, r, need)
                    controller.setFirstVisibleRow(max(0, first_r))
                else:
                    controller.setFirstVisibleRow(max(0, r))
        except Exception:
            pass

    def show(self):
        # No slide-in, no timer: the window is born already
        # centred and composed, then the analysis starts at once.
        # In 0.12.10 startup relied on a timer that, after
        # 0.9 s, queued the request on the UI queue; but the pump
        # switched off as soon as the slide-in ended (0.75 s) with an
        # empty queue and _busy still False, so the request stayed
        # queued with nobody to run it: composed window
        # centred and analysis never started.
        # Now refresh() is called directly on the main
        # thread after setVisible: it sets _busy and starts the
        # pump, so the pump stays alive as long as needed.
        # Extraction runs in chunks via the UI queue, yielding
        # to the event loop: the window still gets drawn.
        try:
            size = self.dialog.PosSize
            ax, ay, aw, ah = self._work_area()
            x = self._anchor_x(
                getattr(self, "placement", "center"), size.Width)
            y = ay + (ah - size.Height) // 2
            self._place(x, y, size.Width, size.Height)
        except Exception:
            pass
        self.dialog.setVisible(True)
        self._update_arrows()
        if getattr(self, "_needs_first_refresh", False):
            self._needs_first_refresh = False
            self.refresh()

    def close(self):
        # reuse: hide without destroying, no flash on reopening
        self._hide_detective()
        _save_column_widths(self.ctx, getattr(self, "grid", None))
        try:
            self.dialog.setVisible(False)
        except Exception:
            pass


    def _detective_mode(self, line):
        """'error' / 'invalid' / None for a clicked line."""
        if not line or not line.get("node"):
            return None
        if line.get("kind") == tr(self.lang, "kind_invalid_data"):
            return "invalid"
        if line.get("cat") == "ERRORE":
            return "error"
        return None

    def _show_detective(self, line):
        mode = self._detective_mode(line)
        if mode is None:
            self._hide_detective()
            return
        # snapshot: buttons act on this exact line/cell, never
        # on a stale selection or the grid's current row
        self._det_line = dict(line)
        if getattr(self, "_det_dialog", None) is None:
            self._det_dialog = _DetectiveDialog(self)
        where = line.get("where") or ""
        where = where.replace("→ ", "").strip()
        self._det_dialog.show(mode, where)

    def _hide_detective(self):
        self._det_line = None
        det = getattr(self, "_det_dialog", None)
        if det is not None:
            det.hide()

    def _place_detective(self):
        det = getattr(self, "_det_dialog", None)
        if det is None or not getattr(det, "visible", False):
            return
        try:
            main = self.dialog.PosSize
            size = det.dialog.PosSize
            ax, ay, aw, ah = self._work_area()
            x = min(max(main.X, ax), max(ax, ax + aw - size.Width))
            y = main.Y + main.Height + 6
            if y + size.Height > ay + ah:
                y = main.Y - size.Height - 6
            y = min(max(y, ay), max(ay, ay + ah - size.Height))
            det.dialog.setPosSize(int(x), int(y), 0, 0, 3)
        except Exception:
            pass

    def _wanted(self):
        if self.tab == "TUTTE":
            return {"ERRORE", "SOSPETTO", "INFO"}
        return {self.tab}

    def _update_vista(self):
        for name, cat in (("btnTabTutte", "TUTTE"),
                          ("btnTabErrori", "ERRORE"),
                          ("btnTabSospetti", "SOSPETTO"),
                          ("btnTabInfo", "INFO"),
                          ("btnTabPerf", "PRESTAZIONI")):
            try:
                model = self.dialog.getControl(name).Model
                active = cat == self.tab
                model.FontWeight = 150 if active else 100
                model.BackgroundColor = 0xFFFFFF if active else 0xD9D9D9
                model.TextColor = 0x1F3864 if active else 0x595959
            except Exception:
                pass

    def refresh(self, force=False):
        """Analysis in a separate thread with progress bar: on
            large files the main window and LibreOffice stay
            responsive and it is visible that work is happening.
                Tabs/filter reuse the cache and apply at once, no thread."""
        if getattr(self, "_busy", False):
            return
        if not force and getattr(self, "_core_cache", None):
            self._apply()
            return
        self._busy = True
        progress = _Progress(self.ctx, self.lang)
        self._progress = progress
        try:
            self.dialog.getControl("lblSintesi").Model.Label = \
                tr(self.lang, "analyzing")
        except Exception:
            pass
        _start_ui_pump(self.ctx, self)
        self._extract_slices(progress)

    def _extract_slices(self, progress):
        # The document's UNO objects are not reliably usable
        # from the worker thread (doc.Sheets can come back
        # None): extraction runs on the main thread in short
        # chunks, yielding to the event loop between chunks so
        # window and progress bar redraw. Only the pure-Python
        # core goes to the worker, with no UNO objects.
        total_cells = [0]
        def on_extract(done, total):
            total_cells[0] = total
            frac = 0.70 * done / total if total else 0.0
            progress.update(frac, "progress_extract", done, total)
        gen = _extract_gen(self.doc, getattr(self, "scope_sheet", None),
                           progress=on_extract)
        def slice_():
            try:
                if progress.cancelled:
                    raise _Cancelled()
                deadline = time.monotonic() + 0.025
                while time.monotonic() < deadline:
                    next(gen)
                _ui_queue.put(slice_)
                _start_ui_pump(self.ctx, self)
            except StopIteration as done:
                import threading
                threading.Thread(
                    target=self._compute,
                    args=(progress, done.value, total_cells[0]),
                    daemon=True).start()
            except _Cancelled:
                self._analysis_cancelled(progress)
            except Exception:
                self._analysis_failed(progress,
                                      tr(self.lang, "error_detail_intro") + "\n" + traceback.format_exc(limit=5))
        _ui_queue.put(slice_)
        _start_ui_pump(self.ctx, self)

    def _analysis_cancelled(self, progress):
        progress.close()
        self._busy = False
        try:
            self.dialog.getControl("lblSintesi").Model.Label = \
                tr(self.lang, "progress_cancelled")
        except Exception:
            pass

    def _analysis_failed(self, progress, text):
        progress.close()
        self._busy = False
        _message(self.ctx, tr(self.lang, "error_title"), text)

    def _compute(self, progress, extract_cache, total_done=0):
        # Pure-Python core only: no UNO object in this thread.
        try:
            total_cells = [total_done]
            def phase(lo, hi, key="progress_analyse"):
                def cb(frac):
                    done = int(total_cells[0] * frac)
                    progress.update(lo + (hi - lo) * frac,
                                    key,
                                    done, total_cells[0] or None)
                return cb
            cells, named, hidden, extra = extract_cache
            if not total_cells[0]:
                total_cells[0] = len(cells)
            progress.update(0.70, "progress_analyse")
            rows = inspector_core.structured_rows(
                cells, named, hidden, extra, lang=self.lang,
                progress=phase(0.70, 0.88))
            grouped = inspector_core.grouped_report(
                cells, named, hidden, extra, lang=self.lang,
                progress=phase(0.88, 0.95, "progress_grouped"))
            perf = inspector_core.performance_report(
                cells, named, hidden, extra, lang=self.lang,
                progress=phase(0.95, 1.0, "progress_perf"))
            progress.update(1.0, "progress_analyse")
            self._extract_cache = extract_cache
            self._core_cache = (rows, grouped, perf)
            def finish():
                progress.close()
                self._busy = False
                try:
                    self._apply()
                except Exception:
                    _message(self.ctx, tr(self.lang, "error_title"),
                             tr(self.lang, "error_detail_intro") + "\n" + traceback.format_exc(limit=5))
            _ui_queue.put(finish)
        except _Cancelled:
            _ui_queue.put(lambda: self._analysis_cancelled(progress))
        except Exception:
            text = tr(self.lang, "error_detail_intro") + "\n" + traceback.format_exc(limit=5)
            _ui_queue.put(lambda: self._analysis_failed(progress, text))

    def _apply(self):
        _rows, _all, _perf = self._core_cache
        if self.tab == "PRESTAZIONI":
            self.rows = _rows
            perf = _perf
            self.lines = perf[1:]
            lst = self.dialog.getControl("lst")
            lst.removeItems(0, lst.ItemCount)
            if not getattr(self, "grid", None):
                lst.addItems(tuple(line["text"] for line in self.lines), 0)
            self._fill_grid()
            self.dialog.getControl("lblSintesi").Model.Label = \
                perf[0]["text"] + getattr(self, "_grid_notice", "")
            self.dialog.getControl("btnTabPerf").Model.Label = \
                f"{tr(self.lang, 'performance')} ({sum(1 for l in perf if l.get('section', '') == '')})"
            return
        self.rows = _rows
        all_lines = _all
        # the first row is the summary, already shown bold at the top
        self._all_lines = all_lines
        wanted = self._wanted()
        category = getattr(self, "category_set", None)
        self.lines = [line for line in all_lines[1:]
                      if line["cat"] in wanted
                      and (self.tab == "TUTTE"
                           or line.get("section", "") == "")
                      and (not category
                           or line.get("category") in category)]
        if self.tab == "TUTTE":
            self.lines += [l for l in _perf[1:]
                           if l.get("section", "") == ""
                           and (not category
                                or l.get("category") in category)]
        while self.lines and not self.lines[0]["text"]:
            self.lines.pop(0)
        while self.lines and not self.lines[-1]["text"]:
            self.lines.pop()
        lst = self.dialog.getControl("lst")
        lst.removeItems(0, lst.ItemCount)
        if not getattr(self, "grid", None):
            lst.addItems(tuple(line["text"] for line in self.lines), 0)
        self._fill_grid()
        visible = [l for l in all_lines[1:]
                   if l.get("section", "") == "" and l["text"].strip()
                   and (not category or l.get("category") in category)]
        counts = {cat: sum(1 for l in visible if l["cat"] == cat)
                  for cat in ("ERRORE", "SOSPETTO", "INFO")}
        for name, label, cat in (("btnTabErrori", tr(self.lang, "errors"),
                                  "ERRORE"),
                                 ("btnTabSospetti", tr(self.lang, "suspects"),
                                  "SOSPETTO"),
                                 ("btnTabInfo", tr(self.lang, "info"),
                                  "INFO")):
            self.dialog.getControl(name).Model.Label = \
                f"{label} ({counts[cat]})"
        try:
            perf_n = sum(1 for l in _perf
                         if l.get("section", "") == ""
                         and (not category
                              or l.get("category") in category))
        except Exception:
            perf_n = 0
        self.dialog.getControl("btnTabPerf").Model.Label = \
            f"{tr(self.lang, 'performance')} ({perf_n})"
        total_n = sum(counts.values()) + perf_n
        self.dialog.getControl("btnTabTutte").Model.Label = \
            f"{tr(self.lang, 'all_tab')} ({total_n})"
        header = all_lines[0]["text"] if all_lines \
            else tr(self.lang, "no_problems")
        if all_lines and "error_cells" in all_lines[0]:
            others = max(0, counts["ERRORE"]
                         - all_lines[0]["error_cells"])
            if others:
                header += " " + tr(self.lang, "more_errors", n=others)
        self.dialog.getControl("lblSintesi").Model.Label = \
            header + getattr(self, "_grid_notice", "")

    def export_ods(self):
        if getattr(self, "_busy", False) or \
                not getattr(self, "_core_cache", None):
            return
        scope = _choose_export_scope(self.ctx, self.lang)
        if scope is None:
            return
        smgr = self.ctx.ServiceManager
        picker = smgr.createInstanceWithContext(
            "com.sun.star.ui.dialogs.FilePicker", self.ctx)
        try:
            # TemplateDescription.FILESAVE_AUTOEXTENSION = 2
            picker.initialize((2,))
        except Exception:
            pass
        picker.setMultiSelectionMode(False)
        picker.appendFilter(tr(self.lang, "odf_filter"), "*.ods")
        picker.setCurrentFilter(tr(self.lang, "odf_filter"))
        picker.setDefaultName(tr(self.lang, "export_default_name"))
        if picker.execute() != 1:  # ExecutableDialogResults.OK
            return
        url = picker.getFiles()[0]

        desktop = smgr.createInstanceWithContext(
            "com.sun.star.frame.Desktop", self.ctx)
        out = desktop.loadComponentFromURL(
            "private:factory/scalc", "_blank", 0, (_prop("Hidden", True),))
        try:
            sheet = out.Sheets.getByIndex(0)
            sheet.Name = tr(self.lang, "export_sheet_name")
            headers = (tr(self.lang, "grid_severity"),
                       tr(self.lang, "grid_cell"),
                       tr(self.lang, "grid_problem"))
            widths = (3000, 4200, 24000)
            for c, (h, w) in enumerate(zip(headers, widths)):
                cell = sheet.getCellByPosition(c, 0)
                cell.String = h
                cell.CharWeight = 150  # bold
                cell.CharColor = 0xFFFFFF
                cell.CellBackColor = 0x2F5496
                sheet.Columns.getByIndex(c).Width = w
            source = (self._all_lines[1:] if scope == "all"
                      else self.lines)
            rows = []
            for line in source:
                if not line["text"].strip() or \
                        line.get("section") in ("other", "total",
                                                "header"):
                    continue
                text = line["text"]
                where, _, rest = text.partition(" — ")
                where = re.sub(r"^\[[^\]]+\]\s*", "", where)
                if not rest:
                    clean = where.strip()
                    parts = clean.split(" ", 1)
                    where = parts[0]
                    rest = parts[1] if len(parts) > 1 else ""
                rows.append((cat_label(self.lang, line.get("cat", "")),
                             line.get("where") or where,
                             rest or text, line.get("cat", "")))
            fills = {"ERRORE": 0xFCE4E4, "SOSPETTO": 0xFFF2CC,
                     "INFO": 0xEDEDED, "PRESTAZIONI": 0xE2EFDA}
            for r, row in enumerate(rows, 1):
                for c, value in enumerate(row[:3]):
                    cell = sheet.getCellByPosition(c, r)
                    cell.String = "" if value == "" else str(value)
                    if c == 0:
                        cell.CellBackColor = fills.get(row[3], 0xFFFFFF)
                        cell.CharWeight = 150
                    if c == 2:
                        cell.IsTextWrapped = True
            out.storeAsURL(url, (_prop("FilterName", "calc8"),
                                 _prop("Overwrite", True)))
        finally:
            out.close(True)
        if _confirm_open(self.ctx, self.lang,
                         tr(self.lang, "exported_rows",
                            n=len(rows), url=url)):
            desktop.loadComponentFromURL(url, "_blank", 0, ())

    def _clear_selection(self):
        last = getattr(self, "_last_cell", None)
        if last:
            try:
                sheet_name, r, c = last
                sheet = self.doc.Sheets.getByName(sheet_name)
                self.doc.CurrentController.select(
                    sheet.getCellRangeByPosition(c, r, c, r))
            except Exception:
                pass
            self._last_cell = None

    def _clear_highlight(self):
        for cell, color in getattr(self, "_highlight", []):
            try:
                cell.CellBackColor = color
            except Exception:
                pass
        self._highlight = []

    # 40/42 own traces: native Detective dispatch/auditing
    # from the dialog stayed inert in the field (menu works),
    # so Inspector draws its own arrows/circles as named
    # DrawPage shapes and removes exactly those by name.
    _TRACE_PREFIX = "CalcInspectorTrace"

    def _trace_shapes(self, sheet):
        page = sheet.DrawPage
        out = []
        for i in range(page.Count):
            try:
                shape = page.getByIndex(i)
                if str(shape.Name).startswith(self._TRACE_PREFIX):
                    out.append(shape)
            except Exception:
                pass
        return out

    def _clear_own_traces(self):
        for sheet in self.doc.Sheets:
            try:
                page = sheet.DrawPage
                for shape in self._trace_shapes(sheet):
                    page.remove(shape)
            except Exception:
                pass

    def _cell_center(self, sheet, r, c):
        cell = sheet.getCellByPosition(c, r)
        pos, size = cell.Position, cell.Size
        return (pos.X + size.Width // 2,
                pos.Y + size.Height // 2, pos, size)

    def _add_shape(self, sheet, service, name, anchor=None):
        shape = self.doc.createInstance(service)
        sheet.DrawPage.add(shape)
        shape.Name = name
        if anchor is not None:
            try:
                shape.Anchor = anchor
            except Exception:
                pass
        return shape

    def _draw_arrow(self, sheet, src, dst, color, idx):
        # PolyLineShape fallback (field: ConnectorShape
        # without Start/EndShape rendered nothing).
        # Cell Position/Size are 1/100 mm, same unit as
        # shape Position/Size and Polygon points.
        x1, y1, _p, _s = self._cell_center(sheet, src[1], src[2])
        x2, y2, _p, _s = self._cell_center(sheet, dst[1], dst[2])
        anchor = sheet.getCellByPosition(src[2], src[1])
        shape = self._add_shape(
            sheet, "com.sun.star.drawing.PolyLineShape",
            f"{self._TRACE_PREFIX}Arrow{idx}", anchor)
        pts = []
        for x, y in ((x1, y1), (x2, y2)):
            pt = uno.createUnoStruct("com.sun.star.awt.Point")
            pt.X, pt.Y = int(x), int(y)
            pts.append(pt)
        shape.Polygon = tuple(pts)
        shape.LineColor = color
        shape.LineWidth = 80
        try:
            shape.LineEndName = "Arrow"
            shape.LineEndWidth = 400
            shape.LineEndCenter = True
        except Exception:
            pass
        return shape

    def _draw_dot(self, sheet, node, color, idx):
        x, y, _p, _s = self._cell_center(sheet, node[1], node[2])
        shape = self._add_shape(
            sheet, "com.sun.star.drawing.EllipseShape",
            f"{self._TRACE_PREFIX}Dot{idx}",
            sheet.getCellByPosition(node[2], node[1]))
        pos = uno.createUnoStruct("com.sun.star.awt.Point")
        pos.X, pos.Y = int(x - 110), int(y - 110)
        size = uno.createUnoStruct("com.sun.star.awt.Size")
        size.Width = size.Height = 220
        shape.Position, shape.Size = pos, size
        shape.FillColor = color
        shape.LineColor = color
        return shape

    def _draw_circle(self, sheet, node, idx):
        _x, _y, pos0, size0 = self._cell_center(
            sheet, node[1], node[2])
        shape = self._add_shape(
            sheet, "com.sun.star.drawing.EllipseShape",
            f"{self._TRACE_PREFIX}Circle{idx}",
            sheet.getCellByPosition(node[2], node[1]))
        pos = uno.createUnoStruct("com.sun.star.awt.Point")
        pos.X, pos.Y = int(pos0.X - 120), int(pos0.Y - 120)
        size = uno.createUnoStruct("com.sun.star.awt.Size")
        size.Width = int(size0.Width + 240)
        size.Height = int(size0.Height + 240)
        shape.Position, shape.Size = pos, size
        shape.FillStyle = uno.Enum(
            "com.sun.star.drawing.FillStyle", "NONE")
        shape.LineColor = 0xC00000
        shape.LineWidth = 70
        return shape

    def _detective(self, kind):
        """40/42: own arrows/circles on the DrawPage.

        Field 1 Jan 2027: native Tools > Detective draws,
        Inspector buttons did not -- dispatch from dialog,
        XSheetAuditing and menu-route dispatch all inert.
        So: compute edges in the pure core from the cached
        extraction, draw named shapes (red error chain,
        blue precedents, dependents, red invalid circles),
        Rimuovi tracce removes exactly our shapes by name.
        Shapes would mark the document modified: restore
        the flag when it was clean (read-only philosophy);
        shapes left in a saved file are removable by name
        on the next Rimuovi tracce, even in a new session.
        """
        controller = self.doc.CurrentController
        # Snapshot taken when the contextual window opened:
        # never the stale selection / grid row (28 -> 29 bug).
        line = getattr(self, "_det_line", None)
        node = (line or {}).get("node")
        if kind != "clear" and not node:
            _message(self.ctx, tr(self.lang, "app_name"),
                     tr(self.lang, "det_select"))
            return
        was_modified = False
        try:
            was_modified = bool(self.doc.isModified())
        except Exception:
            pass
        try:
            self._clear_own_traces()
            if kind == "clear":
                return
            cache = getattr(self, "_extract_cache", None)
            if not cache:
                _message(self.ctx, tr(self.lang, "app_name"),
                         tr(self.lang, "det_select"))
                return
            cells, named, hidden, extra = cache
            sheet_name, r, c = node
            sheet = self.doc.Sheets.getByName(sheet_name)
            if kind == "invalid":
                bad = [p[4] for p in inspector_core.analyse(
                    cells, named, hidden, extra,
                    lang=self.lang)
                    if p[2] == tr(self.lang, "kind_invalid_data")
                    and p[4]]
                sheets = {}
                for i, n in enumerate(bad):
                    sh = sheets.setdefault(
                        n[0], self.doc.Sheets.getByName(n[0]))
                    self._draw_circle(sh, n, i)
                # Stay on the clicked cell's sheet: circling
                # invalid cells elsewhere must not switch
                # sheet (28 -> 29 field bug).
                controller.setActiveSheet(sheet)
                controller.select(sheet.getCellRangeByPosition(
                    c, r, c, r))
                self._last_cell = node
                return
            controller.setActiveSheet(sheet)
            controller.select(
                sheet.getCellRangeByPosition(c, r, c, r))
            self._last_cell = node
            edges = inspector_core.trace_edges(
                cells, named, node, kind)
            color = 0xC00000 if kind == "error" else 0x2040C0
            idx = 0
            for src, dst in edges:
                # Draw on the sheet both ends live on; a
                # cross-sheet end gets a dot on this sheet
                # at the local end, arrow omitted.
                if src[0] == sheet_name and dst[0] == sheet_name:
                    self._draw_arrow(sheet, src, dst, color, idx)
                    idx += 1
                    self._draw_dot(sheet, src, color, idx)
                    idx += 1
                elif src[0] == sheet_name:
                    self._draw_dot(sheet, src, color, idx)
                    idx += 1
                elif dst[0] == sheet_name:
                    self._draw_dot(sheet, dst, color, idx)
                    idx += 1
            if not edges:
                self._draw_dot(sheet, node, color, 0)
            # Re-assert clicked sheet/cell after drawing:
            # shape anchoring must not move the user.
            controller.setActiveSheet(sheet)
            controller.select(
                sheet.getCellRangeByPosition(c, r, c, r))
        finally:
            if not was_modified:
                try:
                    if self.doc.isModified():
                        self.doc.clearModifiedFlag()
                except Exception:
                    pass

    def on_action(self, command):
        try:
            if command == "refresh":
                self._hide_detective()
                self._clear_selection()
                self.refresh(force=True)
            elif command in ("move:left", "move:right"):
                current = self._current_placement()
                order = ["left", "center", "right"]
                idx = order.index(current) + \
                    (-1 if command == "move:left" else 1)
                self._move_to(order[max(0, min(2, idx))])
            elif command == "goto":
                self._clear_highlight()
                pos = self.dialog.getControl("lst").SelectedItemPos
                if getattr(self, "grid", None):
                    try:
                        row = self.grid.CurrentRow
                        pos = self._grid_map[row]
                    except Exception:
                        pass
                if 0 <= pos < len(self.lines):
                    line = self.lines[pos]
                    self._selected_line = line
                    node = line.get("node")
                    cells_l = line.get("cells") or []
                    ranges_l = line.get("ranges") or []
                    if node:
                        sheet_name, r, c = node
                    elif cells_l:
                        sheet_name, r, c = cells_l[0]
                    elif ranges_l:
                        sheet_name = ranges_l[0][0]
                        r, c = ranges_l[0][1], ranges_l[0][2]
                    else:
                        sheet_name = None
                    if sheet_name is None:
                        self._hide_detective()
                        if line.get("action"):
                            _open_management(
                                self.ctx, self.doc,
                                line["action"], self.lang)
                    else:
                        sheet = self.doc.Sheets.getByName(sheet_name)
                        try:
                            sheet_visible = bool(sheet.IsVisible)
                        except Exception:
                            sheet_visible = True
                        if not sheet_visible:
                            cell_ref = (
                                f"{sheet_name}!"
                                f"{inspector_core.col_name(c)}{r + 1}")
                            if not _confirm_hidden_sheet(
                                    self.ctx, self.lang, cell_ref,
                                    sheet_name):
                                self._hide_detective()
                                return
                            sheet.IsVisible = True
                        controller = self.doc.CurrentController
                        controller.setActiveSheet(sheet)
                        # Visible range before selecting: the
                        # selection itself can scroll the view,
                        # and the uncover rule (0.15.4) decides
                        # on where the cell was.
                        vis_before = self._visible_range()
                        # select involved cells/ranges first, so
                        # management dialogs act on them (27/29)
                        self._select_line(sheet, sheet_name, line)
                        self._uncover_cell(sheet, r, c, vis_before)
                        if line.get("action") in (
                                "condformat", "validation", "names",
                                "links"):
                            try:
                                controller.Frame.activate()
                                controller.Frame.ContainerWindow.setFocus()
                            except Exception:
                                pass
                            _open_management(
                                self.ctx, self.doc,
                                line["action"], self.lang)
                            # after the modal closes, show the
                            # involved cells again (same plan:
                            # idempotent)
                            self._select_line(sheet, sheet_name, line)
                            self._uncover_cell(
                                sheet, r, c, vis_before)
                        try:
                            self.grid.goToCell(
                                0, max(0, self.grid.getCurrentRow()))
                        except Exception:
                            pass
                        # Inspector has slid to the edge giving
                        # the sheet maximum visibility (0.15.4)
                        try:
                            controller.Frame.activate()
                        except Exception:
                            pass
                        try:
                            controller.Frame.ContainerWindow.setFocus()
                        except Exception:
                            pass
                        # contextual Detective window only for
                        # error / invalid-data rows
                        self._show_detective(line)
            elif command == "detective:close":
                self._hide_detective()
            elif command.startswith("detective:"):
                self._detective(command.split(":", 1)[1])
            elif command == "sheets":
                self._hide_detective()
                scope = _choose_analysis_scope(
                    self.ctx, self.lang, self.doc,
                    getattr(self, "scope_sheet", None))
                if scope is not None:
                    self.scope_sheet = scope
                    self.refresh(force=True)
            elif command == "export":
                self._hide_detective()
                self.export_ods()
            elif command == "category":
                self._hide_detective()
                chosen = _choose_categories(self)
                if chosen is not None:
                    self.category_set = chosen
                    label = (tr(self.lang, "cat_all") if not chosen else
                             ", ".join(tr(self.lang, "cat_" + c)
                                       for c in self.categories
                                       if c in chosen))
                    self.dialog.getControl(
                        "btnCategoria").Model.Label = label
                    self.refresh()
            elif command.startswith("tab:"):
                self._hide_detective()
                self._clear_selection()
                self.tab = command.split(":", 1)[1]
                self._update_vista()
                self.refresh()
            elif command == "bigger":
                self.resize_by(1.18)
            elif command == "smaller":
                self.resize_by(1 / 1.18)
            elif command == "close":
                self._clear_selection()
                self._clear_highlight()
                self.close()
        except Exception:
            _message(self.ctx, tr(self.lang, "app_name"),
                     traceback.format_exc(limit=3))


class _CategorySync(unohelper.Base, XItemListener):
    """All <-> individual: always consistent, as in the pivot filter."""

    def __init__(self, dialog, checks):
        self.dialog, self.checks, self.busy = dialog, checks, False

    def itemStateChanged(self, event):
        if self.busy:
            return
        self.busy = True
        try:
            source = event.Source
            all_box = self.dialog.getControl("chkAll")
            try:
                is_all = source.Model.Label == all_box.Model.Label
            except Exception:
                is_all = False
            if is_all:
                for cat in self.checks:
                    self.dialog.getControl(
                        "chk" + cat).State = all_box.State
            else:
                all_box.State = 1 if all(
                    self.dialog.getControl("chk" + c).State == 1
                    for c in self.checks) else 0
        finally:
            self.busy = False

    def disposing(self, event):
        pass


def _choose_categories(owner):
    """Category filter: same look as the sheet choice."""
    ctx, lang = owner.ctx, owner.lang
    smgr = ctx.ServiceManager
    model = smgr.createInstanceWithContext(
        "com.sun.star.awt.UnoControlDialogModel", ctx)
    model.Width, model.Height = 230, 196
    model.Title = tr(lang, "filter_categories_title")
    for hname, hy, hh, hlabel, hsize in (
            ("lblHeadTitle", 0, 18, "Calc Inspector", 15),
            ("lblHeadSub", 18, 12, tr(lang, "tagline"), 9.5)):
        head = model.createInstance(
            "com.sun.star.awt.UnoControlFixedTextModel")
        head.PositionX, head.PositionY = 0, hy
        head.Width, head.Height = 230, hh
        head.Label = hlabel
        head.Align = 1
        head.FontWeight = 150 if hname == "lblHeadTitle" else 100
        head.FontHeight = hsize
        head.TextColor = 0xFFFFFF
        head.BackgroundColor = 0x2F5496
        model.insertByName(hname, head)
    label = model.createInstance("com.sun.star.awt.UnoControlFixedTextModel")
    label.PositionX, label.PositionY = 12, 36
    label.Width, label.Height = 206, 14
    label.Label = tr(lang, "which_cats")
    label.FontWeight = 150
    model.insertByName("lbl", label)
    allchk = model.createInstance(
        "com.sun.star.awt.UnoControlCheckBoxModel")
    allchk.PositionX, allchk.PositionY = 12, 52
    allchk.Width, allchk.Height = 206, 14
    allchk.Label = tr(lang, "cat_all")
    allchk.FontWeight = 150
    allchk.State = 0 if owner.category_set else 1
    model.insertByName("chkAll", allchk)
    lst = model.createInstance("com.sun.star.awt.UnoControlListBoxModel")
    lst.PositionX, lst.PositionY = 12, 70
    lst.Width, lst.Height = 206, 82
    lst.MultiSelection = True
    lst.Border = 1
    model.insertByName("lstCats", lst)
    warn = model.createInstance("com.sun.star.awt.UnoControlFixedTextModel")
    warn.PositionX, warn.PositionY = 12, 156
    warn.Width, warn.Height = 206, 14
    warn.Label = ""
    warn.TextColor = 0xC00000
    model.insertByName("lblWarn", warn)
    for name, caption, x, kind in (("btnOk", "OK", 118, 1),
                                   ("btnCancel", tr(lang, "cancel"), 170, 2)):
        btn = model.createInstance("com.sun.star.awt.UnoControlButtonModel")
        btn.PositionX, btn.PositionY = x, 172
        btn.Width, btn.Height = 48, 16
        btn.Label = caption
        btn.PushButtonType = kind
        model.insertByName(name, btn)
    dialog = smgr.createInstanceWithContext(
        "com.sun.star.awt.UnoControlDialog", ctx)
    dialog.setModel(model)
    toolkit = smgr.createInstanceWithContext("com.sun.star.awt.Toolkit", ctx)
    dialog.createPeer(toolkit, None)
    box = dialog.getControl("lstCats")
    cats = list(owner.categories)
    box.addItems(tuple(tr(lang, "cat_" + c) for c in cats), 0)
    box.selectItemsPos(tuple(
        i for i, c in enumerate(cats)
        if not owner.category_set or c in owner.category_set), True)
    try:
        btn = owner.dialog.getControl("btnCategoria")
        win = owner.dialog.PosSize
        pos = btn.PosSize
        dw = dialog.PosSize.Width
        dialog.setPosSize(win.X + pos.X + (pos.Width - dw) // 2,
                          win.Y + pos.Y + pos.Height + 30, 0, 0, 3)
    except Exception:
        pass
    busy = {"on": False}
    class _Sync(unohelper.Base, XItemListener):
        def itemStateChanged(self, event):
            if busy["on"]:
                return
            busy["on"] = True
            try:
                if getattr(event.Source.Model, "Label", "") == \
                        tr(lang, "cat_all"):
                    if dialog.getControl("chkAll").State == 1:
                        box.selectItemsPos(tuple(range(len(cats))), True)
                    else:
                        box.selectItemsPos(tuple(range(len(cats))), False)
                else:
                    dialog.getControl("chkAll").State = 1 if \
                        len(box.getSelectedItemsPos()) == len(cats) else 0
            finally:
                busy["on"] = False
        def disposing(self, event):
            pass
    sync = _Sync()
    dialog.getControl("chkAll").addItemListener(sync)
    box.addItemListener(sync)
    while True:
        result = dialog.execute()
        if result != 1:
            dialog.dispose()
            return None
        chosen = {cats[int(i)] for i in box.getSelectedItemsPos()}
        if chosen:
            break
        dialog.getControl("lblWarn").Model.Label = \
            tr(lang, "select_cat")
    dialog.dispose()
    return set() if len(chosen) == len(cats) else chosen


def _choose_analysis_scope(ctx, lang, doc, preselected=None):
    """(sheets, include_global_names); sheets empty=all, None=cancel."""
    pre_sheets, pre_globals = (preselected if isinstance(
        preselected, tuple) else (preselected, None))
    names = list(doc.Sheets.ElementNames)
    if len(names) <= 1:
        return (set(), True)
    smgr = ctx.ServiceManager
    model = smgr.createInstanceWithContext(
        "com.sun.star.awt.UnoControlDialogModel", ctx)
    model.Width, model.Height = 230, 196
    model.Title = "Calc Inspector"
    for hname, hy, hh, hlabel, hsize in (
            ("lblHeadTitle", 0, 18, "Calc Inspector", 15),
            ("lblHeadSub", 18, 12, tr(lang, "tagline"), 9.5)):
        head = model.createInstance(
            "com.sun.star.awt.UnoControlFixedTextModel")
        head.PositionX, head.PositionY = 0, hy
        head.Width, head.Height = 230, hh
        head.Label = hlabel
        head.Align = 1
        head.FontWeight = 150 if hname == "lblHeadTitle" else 100
        head.FontHeight = hsize
        head.TextColor = 0xFFFFFF
        head.BackgroundColor = 0x2F5496
        model.insertByName(hname, head)
    label = model.createInstance("com.sun.star.awt.UnoControlFixedTextModel")
    label.PositionX, label.PositionY = 12, 36
    label.Width, label.Height = 206, 14
    label.Label = tr(lang, "which_sheets")
    label.FontWeight = 150
    model.insertByName("lbl", label)
    allchk = model.createInstance(
        "com.sun.star.awt.UnoControlCheckBoxModel")
    allchk.PositionX, allchk.PositionY = 12, 52
    allchk.Width, allchk.Height = 104, 14
    allchk.Label = tr(lang, "all_sheets")
    allchk.FontWeight = 150
    allchk.State = 1 if not pre_sheets else 0
    model.insertByName("chkAll", allchk)
    nameschk = model.createInstance(
        "com.sun.star.awt.UnoControlCheckBoxModel")
    nameschk.PositionX, nameschk.PositionY = 120, 52
    nameschk.Width, nameschk.Height = 98, 14
    nameschk.Label = tr(lang, "include_global_names")
    nameschk.State = 1 if (pre_globals if pre_globals is not None
                           else not pre_sheets) else 0
    model.insertByName("chkNames", nameschk)
    lst = model.createInstance("com.sun.star.awt.UnoControlListBoxModel")
    lst.PositionX, lst.PositionY = 12, 70
    lst.Width, lst.Height = 206, 82
    lst.MultiSelection = True
    lst.Border = 1
    model.insertByName("lstSheets", lst)
    warn = model.createInstance("com.sun.star.awt.UnoControlFixedTextModel")
    warn.PositionX, warn.PositionY = 12, 156
    warn.Width, warn.Height = 206, 14
    warn.Label = ""
    warn.TextColor = 0xC00000
    model.insertByName("lblWarn", warn)
    for name, caption, x, kind in (("btnOk", tr(lang, "analyze_btn"), 118, 1),
                                   ("btnCancel", tr(lang, "cancel"), 170, 2)):
        btn = model.createInstance("com.sun.star.awt.UnoControlButtonModel")
        btn.PositionX, btn.PositionY = x, 172
        btn.Width, btn.Height = 48, 16
        btn.Label = caption
        btn.PushButtonType = kind
        model.insertByName(name, btn)
    dialog = smgr.createInstanceWithContext(
        "com.sun.star.awt.UnoControlDialog", ctx)
    dialog.setModel(model)
    toolkit = smgr.createInstanceWithContext("com.sun.star.awt.Toolkit", ctx)
    dialog.createPeer(toolkit, None)
    box = dialog.getControl("lstSheets")
    box.addItems(tuple(names), 0)
    selected = tuple(i for i, n in enumerate(names)
                     if not pre_sheets or n in pre_sheets)
    box.selectItemsPos(selected, True)
    try:
        area = toolkit.getWorkArea()
        size = dialog.PosSize
        dialog.setPosSize(area.X + (area.Width - size.Width) // 2,
                          area.Y + (area.Height - size.Height) // 2,
                          0, 0, 3)
    except Exception:
        pass
    busy = {"on": False, "names_touched": pre_globals is not None}
    class _Sync(unohelper.Base, XItemListener):
        def itemStateChanged(self, event):
            if busy["on"]:
                return
            busy["on"] = True
            try:
                label_src = getattr(event.Source.Model, "Label", "")
                if label_src == tr(lang, "include_global_names"):
                    busy["names_touched"] = True
                elif label_src == tr(lang, "all_sheets"):
                    if dialog.getControl("chkAll").State == 1:
                        box.selectItemsPos(tuple(range(len(names))), True)
                    else:
                        box.selectItemsPos(tuple(range(len(names))), False)
                    if not busy["names_touched"]:
                        dialog.getControl("chkNames").State = \
                            dialog.getControl("chkAll").State
                else:
                    dialog.getControl("chkAll").State = 1 if \
                        len(box.getSelectedItemsPos()) == len(names) else 0
                    if not busy["names_touched"]:
                        dialog.getControl("chkNames").State = \
                            dialog.getControl("chkAll").State
            finally:
                busy["on"] = False
        def disposing(self, event):
            pass
    sync = _Sync()
    dialog.getControl("chkAll").addItemListener(sync)
    dialog.getControl("chkNames").addItemListener(sync)
    box.addItemListener(sync)
    while True:
        result = dialog.execute()
        if result != 1:
            dialog.dispose()
            return None
        chosen = {names[int(i)] for i in box.getSelectedItemsPos()}
        if chosen:
            break
        dialog.getControl("lblWarn").Model.Label = \
            tr(lang, "select_sheet")
    include_names = dialog.getControl("chkNames").State == 1
    dialog.dispose()
    return (set() if len(chosen) == len(names) else chosen,
            include_names)


def _choose_export_scope(ctx, lang):
    """Everything or current view? None = cancel."""
    smgr = ctx.ServiceManager
    model = smgr.createInstanceWithContext(
        "com.sun.star.awt.UnoControlDialogModel", ctx)
    model.Width, model.Height = 250, 62
    model.Title = tr(lang, "export_title")
    label = model.createInstance("com.sun.star.awt.UnoControlFixedTextModel")
    label.PositionX, label.PositionY = 10, 8
    label.Width, label.Height = 230, 24
    label.Label = tr(lang, "export_what")
    label.MultiLine = True
    model.insertByName("lbl", label)
    for name, caption, x, kind in (
            ("btnAll", tr(lang, "export_all"), 10, 0),
            ("btnView", tr(lang, "export_current_view"), 78, 0),
            ("btnCancel", tr(lang, "cancel"), 172, 2)):
        btn = model.createInstance("com.sun.star.awt.UnoControlButtonModel")
        btn.PositionX, btn.PositionY = x, 38
        btn.Width, btn.Height = 66, 16
        btn.Label = caption
        btn.PushButtonType = kind
        model.insertByName(name, btn)
    dialog = smgr.createInstanceWithContext(
        "com.sun.star.awt.UnoControlDialog", ctx)
    dialog.setModel(model)
    toolkit = smgr.createInstanceWithContext("com.sun.star.awt.Toolkit", ctx)
    dialog.createPeer(toolkit, None)
    try:
        area = toolkit.getWorkArea()
        size = dialog.PosSize
        dialog.setPosSize(area.X + (area.Width - size.Width) // 2,
                          area.Y + (area.Height - size.Height) // 2,
                          0, 0, 3)
    except Exception:
        pass
    choice = {}
    class _Pick(unohelper.Base, XActionListener):
        def __init__(self, value):
            self.value = value
        def actionPerformed(self, event):
            choice["scope"] = self.value
            dialog.endExecute()
        def disposing(self, event):
            pass
    for name, value in (("btnAll", "all"), ("btnView", "view")):
        dialog.getControl(name).addActionListener(_Pick(value))
    dialog.execute()
    dialog.dispose()
    return choice.get("scope")


def _confirm_open(ctx, lang, text):
    """Export notice with an Open button right away."""
    smgr = ctx.ServiceManager
    model = smgr.createInstanceWithContext(
        "com.sun.star.awt.UnoControlDialogModel", ctx)
    model.Width, model.Height = 260, 66
    model.Title = tr(lang, "app_name")
    label = model.createInstance("com.sun.star.awt.UnoControlFixedTextModel")
    label.PositionX, label.PositionY = 10, 8
    label.Width, label.Height = 240, 32
    label.Label = text
    label.MultiLine = True
    model.insertByName("lbl", label)
    for name, caption, x, kind in (
            ("btnOpen", tr(lang, "open_file"), 118, 1),
            ("btnClose", tr(lang, "close"), 188, 2)):
        btn = model.createInstance("com.sun.star.awt.UnoControlButtonModel")
        btn.PositionX, btn.PositionY = x, 44
        btn.Width, btn.Height = 62, 16
        btn.Label = caption
        btn.PushButtonType = kind
        model.insertByName(name, btn)
    dialog = smgr.createInstanceWithContext(
        "com.sun.star.awt.UnoControlDialog", ctx)
    dialog.setModel(model)
    toolkit = smgr.createInstanceWithContext("com.sun.star.awt.Toolkit", ctx)
    dialog.createPeer(toolkit, None)
    try:  # centred on screen
        area = toolkit.getWorkArea()
        size = dialog.PosSize
        dialog.setPosSize(area.X + (area.Width - size.Width) // 2,
                          area.Y + (area.Height - size.Height) // 2,
                          0, 0, 3)
    except Exception:
        pass
    result = dialog.execute()
    dialog.dispose()
    return result == 1


def _confirm_hidden_sheet(ctx, lang, cell_ref, sheet_name):
    """Cell on a hidden sheet: show it (modifies document) or skip."""
    smgr = ctx.ServiceManager
    model = smgr.createInstanceWithContext(
        "com.sun.star.awt.UnoControlDialogModel", ctx)
    model.Width, model.Height = 260, 66
    model.Title = tr(lang, "app_name")
    label = model.createInstance("com.sun.star.awt.UnoControlFixedTextModel")
    label.PositionX, label.PositionY = 10, 8
    label.Width, label.Height = 240, 32
    label.Label = tr(lang, "hidden_sheet_prompt", cell=cell_ref,
                     sheet=sheet_name)
    label.MultiLine = True
    model.insertByName("lbl", label)
    for name, caption, x, kind in (
            ("btnShow", tr(lang, "show_sheet"), 98, 1),
            ("btnKeep", tr(lang, "keep_hidden"), 178, 2)):
        btn = model.createInstance("com.sun.star.awt.UnoControlButtonModel")
        btn.PositionX, btn.PositionY = x, 44
        btn.Width, btn.Height = 72, 16
        btn.Label = caption
        btn.PushButtonType = kind
        model.insertByName(name, btn)
    dialog = smgr.createInstanceWithContext(
        "com.sun.star.awt.UnoControlDialog", ctx)
    dialog.setModel(model)
    toolkit = smgr.createInstanceWithContext("com.sun.star.awt.Toolkit", ctx)
    dialog.createPeer(toolkit, None)
    try:
        area = toolkit.getWorkArea()
        size = dialog.PosSize
        dialog.setPosSize(area.X + (area.Width - size.Width) // 2,
                          area.Y + (area.Height - size.Height) // 2,
                          0, 0, 3)
    except Exception:
        pass
    result = dialog.execute()
    dialog.dispose()
    return result == 1


def _enum_name(value):
    """pyuno enum -> name. str(uno.Enum) is a repr like
    "<uno.Enum ...>", NOT the value name: field 1 Jan 2027
    sheet 29 gave zero invalid-data findings because Type /
    Operator were read with str() and never matched WHOLE /
    BETWEEN. The name lives in .value."""
    value = getattr(value, "value", value)
    return str(value or "").rsplit(".", 1)[-1].strip().upper()

def _message(ctx, title, text):
    try:
        toolkit = ctx.ServiceManager.createInstanceWithContext(
            "com.sun.star.awt.Toolkit", ctx)
        box = toolkit.createMessageBox(None, "infobox", 1, title, text)
        box.execute()
        box.dispose()
    except Exception:
        print(title, text)




def _dispatch(ctx, doc, command):
    """Run a .uno: command on the document; True if accepted.

    Field 1 Jan 2027 (41): executeDispatch from the Inspector
    window could silently do nothing. Activate the document
    frame first and dispatch through frame.queryDispatch (the
    same route the menu uses); executeDispatch stays as fallback.
    """
    try:
        frame = doc.CurrentController.Frame
    except Exception:
        return False
    try:
        frame.activate()
    except Exception:
        pass
    try:
        url = uno.createUnoStruct("com.sun.star.util.URL")
        url.Complete = command
        transformer = ctx.ServiceManager.createInstanceWithContext(
            "com.sun.star.util.URLTransformer", ctx)
        ok, url = transformer.parseStrict(url)
        disp = frame.queryDispatch(url, "", 0)
        if disp is not None:
            disp.dispatch(url, ())
            return True
    except Exception:
        pass
    try:
        helper = ctx.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.DispatchHelper", ctx)
        result = helper.executeDispatch(frame, command, "", 0, ())
        return result is not None
    except Exception:
        return False


_MGMT_TITLES = {
    "condformat": ("formattazione condizionale", "conditional format",
                   "mise en forme conditionnelle", "formato condicional",
                   "bedingte formatierung"),
    "validation": ("validita", "validity", "validite", "validez",
                   "gültigkeit"),
    "names": ("gestisci nomi", "gestione nomi", "manage names",
              "gérer les noms", "administrar nombres", "namen verwalten"),
    "links": ("collegamenti a file esterni", "links to external files",
              "liens vers des fichiers externes",
              "enlaces a archivos externos", "verknüpfungen zu externen"),
}


def _management_already_open(ctx, action):
    try:
        toolkit = ctx.ServiceManager.createInstanceWithContext(
            "com.sun.star.awt.Toolkit", ctx)
        for i in range(toolkit.getTopWindowCount()):
            win = toolkit.getTopWindow(i)
            title = ""
            try:
                title = win.Title or ""
            except Exception:
                try:
                    title = win.getTitle() or ""
                except Exception:
                    pass
            low = title.lower()
            if any(k in low for k in _MGMT_TITLES.get(action, ())):
                return True
    except Exception:
        pass
    return False


def _open_management(ctx, doc, action, lang):
    """Open the right management window, if not already open."""
    if _management_already_open(ctx, action):
        return
    if action == "condformat":
        _dispatch(ctx, doc, ".uno:ConditionalFormatManagerDialog")
    elif action == "validation":
        _dispatch(ctx, doc, ".uno:DataDataValidity")
    elif action == "links":
        # 41: native Edit > Links to External Files
        _dispatch(ctx, doc, ".uno:EditLinks")
    else:  # names: try the known commands, in order
        for cmd in (".uno:ManageNames", ".uno:DefineName",
                    ".uno:NameDefine", ".uno:DefineNames"):
            if _dispatch(ctx, doc, cmd):
                break



def _open_inspector(ctx):
    """Open (or recall) the analysis window on the Calc document."""
    lang = _ui_lang(ctx)
    try:
        desktop = ctx.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.Desktop", ctx)
        doc = desktop.CurrentComponent
        if doc is None or not hasattr(doc, "Sheets"):
            _message(ctx, tr(lang, "app_name"), tr(lang, "open_calc_first"))
            return
        scope = _choose_analysis_scope(ctx, lang, doc)
        if scope is None:
            return
        for dialog in list(_open_dialogs):
            same = dialog.doc is doc
            if not same:
                try:
                    same = bool(doc.URL) and dialog.doc.URL == doc.URL
                except Exception:
                    same = False
            if same:
                dialog.doc = doc
                dialog.scope_sheet = scope
                if dialog.lang != lang:
                    dialog.close()  # UI language changed: recreate
                    break
                dialog.show()
                dialog.dialog.setFocus()
                dialog.refresh(force=True)
                return
        dialog = _Dialog(ctx, doc, lang=lang, scope_sheet=scope)
        _open_dialogs.append(dialog)
        dialog.show()
    except Exception:
        _message(ctx, tr(lang, "error_title"), tr(self.lang, "error_detail_intro") + "\n" + traceback.format_exc(limit=5))


def _widths_file(ctx):
    try:
        subst = ctx.ServiceManager.createInstanceWithContext(
            "com.sun.star.util.PathSubstitution", ctx)
        user_dir = uno.fileUrlToSystemPath(
            subst.getSubstituteVariableValue("$(user)"))
        return os.path.join(user_dir, "calc-inspector-columns.txt")
    except Exception:
        return None


def _load_column_widths(ctx):
    default = (50, 50, 2400)
    try:
        with open(_widths_file(ctx), encoding="utf-8") as fh:
            vals = tuple(int(x) for x in fh.read().split(","))
        if len(vals) == 3 and all(10 <= v <= 5000 for v in vals):
            return vals
    except Exception:
        pass
    return default


def _save_column_widths(ctx, grid):
    try:
        cols = grid.Model.ColumnModel
        vals = [str(cols.getColumn(i).ColumnWidth) for i in range(3)]
        with open(_widths_file(ctx), "w", encoding="utf-8") as fh:
            fh.write(",".join(vals))
    except Exception:
        pass


def _welcome_flag(ctx):
    """Path of the 'welcome already shown' marker file in the
        user profile, or None if it cannot be determined."""
    try:
        subst = ctx.ServiceManager.createInstanceWithContext(
            "com.sun.star.util.PathSubstitution", ctx)
        user_url = subst.getSubstituteVariableValue("$(user)")
        user_dir = uno.fileUrlToSystemPath(user_url)
        return os.path.join(user_dir, "calc-inspector-welcomed.txt")
    except Exception:
        return None


class _Welcome:
    """Welcome window on first installation: shows where the
    new button and menu entry are. A true overlay above the
    LibreOffice toolbars is not possible via UNO (no button
    coordinates, no drawing over the chrome), so a centred
        window with icon and precise directions is used."""

    def __init__(self, ctx, lang):
        self.ctx, self.lang = ctx, lang
        smgr = ctx.ServiceManager
        model = smgr.createInstanceWithContext(
            "com.sun.star.awt.UnoControlDialogModel", ctx)
        model.Width, model.Height = 320, 240
        model.Title = tr(lang, "app_name")
        try:
            model.BackgroundColor = 0xF2F2F2
        except Exception:
            pass

        def add(kind, name, x, y, w, h, **props):
            ctrl = model.createInstance(
                f"com.sun.star.awt.UnoControl{kind}Model")
            ctrl.PositionX, ctrl.PositionY = x, y
            ctrl.Width, ctrl.Height = w, h
            for k, v in props.items():
                try:
                    setattr(ctrl, k, v)
                except Exception:
                    pass
            model.insertByName(name, ctrl)
            return ctrl

        def wrapped(key, width=108):
            # manual line breaks: FixedText WordBreak is not
            # reliable on all versions
            return "\n".join(textwrap.wrap(tr(lang, key), width))

        # NB insertion order: the first inserted is on top.
        # Icons and texts first, strip backgrounds last.
        icon = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                            "..", "images", "icon.png")
        icon_url = uno.systemPathToFileUrl(os.path.normpath(icon))
        add("ImageControl", "imgIcona", 10, 10, 24, 24,
            ImageURL=icon_url, ScaleMode=1)
        add("FixedText", "lblTitolo", 42, 12, 268, 16,
            Label=tr(lang, "welcome_title"),
            FontHeight=12, FontWeight=150, TextColor=0x1F3864)
        add("FixedText", "lblCosa", 10, 42, 300, 48,
            Label=wrapped("welcome_what") + "\n\n"
                  + wrapped("welcome_control"),
            FontHeight=9.5, TextColor=0x1A1A1A)
        # button strip
        add("ImageControl", "imgPulsante", 16, 104, 16, 16,
            ImageURL=icon_url, ScaleMode=1,
            BackgroundColor=0xDCE6F1)
        add("FixedText", "lblPulsante", 40, 100, 264, 13,
            Label=tr(lang, "welcome_button"), FontHeight=10,
            FontWeight=150, TextColor=0x1F3864,
            BackgroundColor=0xDCE6F1)
        add("FixedText", "lblPulsanteSub", 40, 113, 264, 12,
            Label=tr(lang, "welcome_button_sub"), FontHeight=9,
            TextColor=0x404040, BackgroundColor=0xDCE6F1)
        add("FixedText", "bgPulsante", 10, 97, 300, 30,
            Label="", BackgroundColor=0xDCE6F1)
        # menu strip
        add("FixedText", "lblMenuIcona", 16, 139, 18, 18,
            Label="\u2630", FontHeight=13, FontWeight=150,
            TextColor=0x1F3864, BackgroundColor=0xDCE6F1)
        add("FixedText", "lblMenu", 40, 141, 264, 14,
            Label=tr(lang, "welcome_menu"), FontHeight=10,
            FontWeight=150, TextColor=0x1F3864,
            BackgroundColor=0xDCE6F1)
        add("FixedText", "bgMenu", 10, 133, 300, 30,
            Label="", BackgroundColor=0xDCE6F1)
        # click strip
        add("FixedText", "lblClicIcona", 16, 175, 18, 18,
            Label="\u279c", FontHeight=13, FontWeight=150,
            TextColor=0x1F3864, BackgroundColor=0xE2EFDA)
        add("FixedText", "lblClic", 40, 177, 264, 14,
            Label=tr(lang, "welcome_click"), FontHeight=10,
            FontWeight=150, TextColor=0x1F3864,
            BackgroundColor=0xE2EFDA)
        add("FixedText", "bgClic", 10, 169, 300, 30,
            Label="", BackgroundColor=0xE2EFDA)
        add("Button", "btnProva", 170, 214, 66, 18,
            Label=tr(lang, "welcome_try"))
        add("Button", "btnOk", 244, 214, 66, 18,
            Label=tr(lang, "welcome_ok"))
        self.dialog = smgr.createInstanceWithContext(
            "com.sun.star.awt.UnoControlDialog", ctx)
        self.dialog.setModel(model)
        toolkit = smgr.createInstanceWithContext(
            "com.sun.star.awt.Toolkit", ctx)
        self.dialog.createPeer(toolkit, None)
        self.listeners = []
        for name, command in (("btnProva", "try"), ("btnOk", "ok")):
            listener = _Listener(self, command)
            self.listeners.append(listener)
            self.dialog.getControl(name).addActionListener(listener)
        self.top_listener = _TopListener(self)
        try:
            self.dialog.addTopWindowListener(self.top_listener)
        except Exception:
            pass
        try:
            area = toolkit.getWorkArea()
            size = self.dialog.PosSize
            self.dialog.setPosSize(
                area.X + (area.Width - size.Width) // 2,
                area.Y + (area.Height - size.Height) // 2,
                size.Width, size.Height, 15)
        except Exception:
            pass
        self.dialog.setVisible(True)

    def close(self):
        self.on_action("ok")

    def _clear_selection(self):
        last = getattr(self, "_last_cell", None)
        if last:
            try:
                sheet_name, r, c = last
                sheet = self.doc.Sheets.getByName(sheet_name)
                self.doc.CurrentController.select(
                    sheet.getCellRangeByPosition(c, r, c, r))
            except Exception:
                pass
            self._last_cell = None

    def _clear_highlight(self):
        for cell, color in getattr(self, "_highlight", []):
            try:
                cell.CellBackColor = color
            except Exception:
                pass
        self._highlight = []

    def on_action(self, command):
        global _welcome
        try:
            self.dialog.setVisible(False)
            self.dialog.dispose()
        except Exception:
            pass
        _welcome = None
        if command == "try":
            _open_inspector(self.ctx)


class CalcInspectorFirstRunJob(unohelper.Base, XJob, XServiceInfo):
    """Job onFirstVisibleTask: on the first Calc document opened
        after installation, shows the welcome, once only."""

    IMPL = "org.matteorossi.CalcInspector.FirstRunJob"

    def __init__(self, ctx):
        self.ctx = ctx

    def execute(self, arguments):
        global _welcome
        try:
            flag = _welcome_flag(self.ctx)
            if flag is None or os.path.exists(flag):
                return None
            desktop = self.ctx.ServiceManager.createInstanceWithContext(
                "com.sun.star.frame.Desktop", self.ctx)
            doc = desktop.CurrentComponent
            if doc is None or not hasattr(doc, "Sheets"):
                return None  # not Calc: retry at the next session
            with open(flag, "w", encoding="utf-8") as fh:
                fh.write("shown\n")
            _welcome = _Welcome(self.ctx, _ui_lang(self.ctx))
        except Exception:
            pass  # the welcome must never disturb startup
        return None

    def getImplementationName(self):
        return self.IMPL

    def supportsService(self, name):
        return name == "com.sun.star.task.Job"

    def getSupportedServiceNames(self):
        return ("com.sun.star.task.Job",)


class CalcInspectorHandler(unohelper.Base, XDispatchProvider, XDispatch,
                          XServiceInfo):
    def __init__(self, ctx):
        self.ctx = ctx

    # XDispatchProvider
    def queryDispatch(self, url, target_frame_name, search_flags):
        if url.Protocol == PROTOCOL:
            return self
        return None

    def queryDispatches(self, requests):
        return tuple(self.queryDispatch(r.FeatureURL, r.FrameName,
                                        r.SearchFlags) for r in requests)

    # XDispatch
    def dispatch(self, url, arguments):
        if url.Path == "Analyze":
            _open_inspector(self.ctx)
        elif url.Path == "Welcome":
            global _welcome
            _welcome = _Welcome(self.ctx, _ui_lang(self.ctx))

    def addStatusListener(self, listener, url):
        pass

    def removeStatusListener(self, listener, url):
        pass

    # XServiceInfo
    def getImplementationName(self):
        return IMPL_NAME

    def supportsService(self, name):
        return name == SERVICE

    def getSupportedServiceNames(self):
        return (SERVICE,)


g_ImplementationHelper = unohelper.ImplementationHelper()
g_ImplementationHelper.addImplementation(
    CalcInspectorHandler, IMPL_NAME, (SERVICE,))
g_ImplementationHelper.addImplementation(
    CalcInspectorFirstRunJob, CalcInspectorFirstRunJob.IMPL,
    ("com.sun.star.task.Job",))
