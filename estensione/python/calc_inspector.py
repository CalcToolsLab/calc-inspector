"""Componente UNO 'Calc Inspector': menu -> finestra con problemi raggruppati.

Sola lettura: estrae le celle dal documento vivo, le passa al nucleo
puro (inspector_core) e mostra le righe in una finestra non modale con
filtri per gravita', salto alla cella con un clic sulla riga (la
finestra resta aperta per passare al problema successivo) ed
esportazione .ods.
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

_open_dialogs = []  # riferimenti vivi: senza, la finestra verrebbe chiusa dal GC
_welcome = None  # riferimento vivo alla finestra di benvenuto


def _locale_string(value):
    """Valore di configurazione locale -> 'it-IT' o None.

    Puo' essere una stringa oppure una struct com.sun.star.lang.Locale
    con campi Language/Country.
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
    """Lingua dell'interfaccia di LibreOffice: 'it' o 'en'.

    Legge la configurazione UNO: prima ooLocale (lingua UI scelta in
    Strumenti > Opzioni > Impostazioni lingua), poi UILocale. Se la
    locale rilevata non e' italiana si usa l'inglese; se il
    rilevamento fallisce del tutto si resta in italiano.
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
    """Posizioni (riga, colonna) delle celle con i CellFlags richiesti."""
    out = set()
    for addr in sheet.queryContentCells(flags).RangeAddresses:
        for r in range(addr.StartRow, addr.EndRow + 1):
            for c in range(addr.StartColumn, addr.EndColumn + 1):
                out.add((r, c))
    return out


def extract(doc, only_sheet=None, progress=None):
    gen = _extract_gen(doc, only_sheet, progress)
    while True:
        try:
            next(gen)
        except StopIteration as done:
            return done.value


def _extract_gen(doc, only_sheet=None, progress=None):
    """Documento Calc vivo -> strutture del nucleo puro.

    Il tipo di cella si ricava da queryContentCells (FORMULA=16,
    STRING=4), non da cell.Type: nella prova sul campo il confronto con
    l'enum non riconosceva formule e testi, e l'analisi perdeva
    raggruppamento e sospetti.
    """
    cells, hidden = {}, set()
    extra = {"named_local": {}, "hidden_rows": {}, "hidden_cols": {},
             "very_hidden": set(), "cond_formats": [], "validations": [],
             "hidden_inventory": {}, "formatting_beyond": {},
             "cond_rules": [], "unlocked": {}, "invisible": [],
             "formatting_empty": {}}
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
    for name in doc.Sheets.ElementNames:
        if only_sheet and name not in only_sheet:
            continue
        sheet = doc.Sheets.getByName(name)
        yield
        if not sheet.IsVisible:
            hidden.add(name)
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
                try:
                    count = cf.Count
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
                        for prop in ("Formula1", "StyleName"):
                            try:
                                val = e.getPropertyValue(prop)
                            except Exception:
                                val = getattr(e, prop, "")
                            if prop == "Formula1":
                                formula1 = val or ""
                            else:
                                style = val or ""
                        ops = {0: "=", 1: "<", 2: ">", 3: "<=",
                               4: ">=", 5: "<>",
                               "EQUAL": "=", "NOT_EQUAL": "<>",
                               "GREATER": ">", "GREATER_EQUAL": ">=",
                               "LESS": "<", "LESS_EQUAL": "<="}
                        op_key = getattr(operator, "value", operator)
                        if formula1 and not formula1[0] in "<>=" and \
                                op_key in ops:
                            formula1 = ops[op_key] + formula1
                    except Exception:
                        formula1, style = "", ""
                    extra["cond_formats"].append((name, "", formula1))
                    extra["cond_rules"].append({
                        "sheet": name, "ranges": ranges,
                        "formula": formula1, "style": style})
        except Exception:
            pass
        formula_pos = _positions(sheet, 16)
        text_pos = _positions(sheet, 4)
        # formule in blocco per intervallo (getFormulaArray), con
        # fallback per-cella se il blocco non risponde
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
        # intervalli con formattazione: servono per le celle
        # invisibili (senza formattazione una cella non puo' esserlo,
        # si risparmia una chiamata UNO per ogni cella di testo) e
        # poi per formattazione oltre/vicino ai dati.
        try:
            franges = [(a.StartRow, a.StartColumn, a.EndRow,
                        a.EndColumn)
                       for a in sheet.queryContentCells(
                           32 | 64 | 256).RangeAddresses]
        except Exception:
            franges = []
        fmt_area = sum((r2 - r1 + 1) * (c2 - c1 + 1)
                       for r1, c1, r2, c2 in franges)
        formatted_set = None
        if fmt_area <= 2000000:
            formatted_set = set()
            for r1, c1, r2, c2 in franges:
                for r in range(r1, r2 + 1):
                    for c in range(c1, c2 + 1):
                        formatted_set.add((r, c))

        def _is_formatted(r, c):
            if formatted_set is not None:
                return (r, c) in formatted_set
            return any(r1 <= r <= r2 and c1 <= c <= c2
                       for r1, c1, r2, c2 in franges)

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
            # una sola chiamata UNO per le proprieta' di base
            try:
                (text, value, error, merged, validation,
                 num_fmt) = cell.getPropertyValues(
                    ("String", "Value", "Error", "IsMerged",
                     "Validation", "NumberFormat"))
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
            if not error and (r, c) in formula_pos:
                # getPropertyValues puo' restituire Error=None anche
                # per celle in errore: rileggi la proprieta' singola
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
            is_date = False
            if number_formats is not None and not formula and \
                    (r, c) not in text_pos and num_fmt is not None:
                try:
                    if num_fmt not in date_formats:
                        fmt = number_formats.getByKey(num_fmt).FormatString
                        date_formats[num_fmt] = bool(
                            re.search(r"[YMD]", fmt)) and ":" not in fmt
                    is_date = date_formats[num_fmt]
                except Exception:
                    pass
            try:
                if validation is not None and \
                        str(validation.Type) not in ("ANY", "0"):
                    extra["validations"].append(
                        (name, f"{chr(65 + c) if c < 26 else ''}{r + 1}",
                         getattr(validation, "Formula1", "") or ""))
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
            # sbloccate e invisibili nello stesso passaggio (prima era
            # un secondo giro completo su tutte le celle)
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
            if (text or "").strip() and _is_formatted(r, c):
                reason, fmt = None, ""
                try:
                    (char_hidden, char_c, back_c, transp) = \
                        cell.getPropertyValues(
                            ("CharHidden", "CharColor", "CellBackColor",
                             "IsCellBackgroundTransparent"))
                except Exception:
                    char_hidden, char_c, back_c, transp = \
                        False, -1, -1, True
                    try:
                        char_hidden = bool(cell.CharHidden)
                    except Exception:
                        pass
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
                        sections = [re.sub(r'"[^"]*"', "", s).strip()
                                    for s in fmt.split(";")]
                        if len(sections) >= 2 and not any(sections):
                            reason = "format"
                    except Exception:
                        pass
                if reason:
                    extra["invisible"].append(
                        ((name, r, c), reason, (text or "")[:40], fmt))
        if min_r is not None:
            # righe/colonne nascoste: un solo passaggio (prima due)
            try:
                hidden_rows, hidden_cols = set(), set()
                mr = fr = mc = fc = 0
                first = None
                for r in range(min_r, max_r + 1):
                    if r % 500 == 0:
                        yield
                    row = sheet.Rows.getByIndex(r)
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
                    extra["hidden_inventory"][name] = (mr, fr, mc, fc, first)
            except Exception:
                pass
            # formattazione oltre/vicino ai dati: aritmetica sugli
            # intervalli, senza espandere milioni di posizioni quando
            # intere colonne sono formattate
            try:
                area = fmt_area
                if area <= 2000000:
                    formatted = formatted_set
                    beyond = [(r, c) for (r, c) in formatted - content_pos
                              if r > max_r + 5 or c > max_c + 2]
                    if len(beyond) >= 20:
                        br, bc = min(beyond)
                        extra["formatting_beyond"][name] = (
                            len(beyond), max(r for r, c in beyond),
                            max(c for r, c in beyond), (name, br, bc))
                    empty_fmt = [(r, c) for (r, c) in formatted - content_pos
                                 if r <= max_r + 5 and c <= max_c + 2]
                    if len(empty_fmt) >= 100:
                        er, ec = min(empty_fmt)
                        extra["formatting_empty"][name] = (
                            len(empty_fmt), (name, er, ec))
                else:
                    near_r, near_c = max_r + 5, max_c + 2
                    near_area = 0
                    for r1, c1, r2, c2 in franges:
                        ir = max(0, min(r2, near_r) - r1 + 1)
                        ic = max(0, min(c2, near_c) - c1 + 1)
                        near_area += ir * ic
                    content_near = sum(
                        1 for (r, c) in content_pos
                        if r <= near_r and c <= near_c and
                        any(r1 <= r <= r2 and c1 <= c <= c2
                            for r1, c1, r2, c2 in franges))
                    content_beyond = sum(
                        1 for (r, c) in content_pos
                        if (r > near_r or c > near_c) and
                        any(r1 <= r <= r2 and c1 <= c <= c2
                            for r1, c1, r2, c2 in franges))
                    beyond_n = area - near_area - content_beyond
                    if beyond_n >= 20:
                        br = min(r1 for r1, c1, r2, c2 in franges
                                 if r2 > near_r or c2 > near_c)
                        bc = min(c1 for r1, c1, r2, c2 in franges
                                 if r2 > near_r or c2 > near_c)
                        extra["formatting_beyond"][name] = (
                            beyond_n,
                            max(r2 for r1, c1, r2, c2 in franges),
                            max(c2 for r1, c1, r2, c2 in franges),
                            (name, br, bc))
                    empty_n = near_area - content_near
                    if empty_n >= 100:
                        er = min(r1 for r1, c1, r2, c2 in franges)
                        ec = min(c1 for r1, c1, r2, c2 in franges)
                        extra["formatting_empty"][name] = (
                            empty_n, (name, er, ec))
            except Exception:
                pass
        # input vuoti sbloccati dentro l'area usata (foglio protetto):
        # scansione limitata per non appesantire file enormi.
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
    """Un listener per pulsante, con comando fisso: nella prova sul
    campo il pulsante Chiudi non chiudeva, quindi non ci si affida
    all'ActionCommand dell'evento."""

    def __init__(self, handler, command):
        self.handler = handler
        self.command = command

    def actionPerformed(self, event):
        self.handler.on_action(self.command)

    def disposing(self, event):
        pass


class _GridSelection(unohelper.Base, XGridSelectionListener):
    """Appena la selezione cade oltre la prima colonna, riportala
    subito a sinistra: niente centratura visibile."""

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
            return  # trascinamento (barra/colonna), non un clic
        # clic singolo su una riga con cella: salta subito alla cella.
        # Al rilascio la selezione e' gia' aggiornata; i clic sulla
        # barra di scorrimento (ultimi ~20 pixel) non contano.
        if event.ClickCount != 1:
            return
        if getattr(self.handler, "grid", None):
            # niente salto se il clic e' sulle barre di scorrimento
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
    """La X della finestra non modale: chiude e libera il riferimento."""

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
        pass

    def windowShown(self, event):
        pass

    def windowHidden(self, event):
        pass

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
    """Drena la coda UI sul thread principale.

    AsyncCallback.addCallback da thread non-main e' un no-op in
    LibreOffice: il pump viene avviato dal thread principale e si
    riposta da solo finche' l'analisi e' in corso. Il thread di
    lavoro mette solo oggetti Python in coda, mai chiamate AWT.
    """

    def __init__(self, ctx, owner):
        self.ctx, self.owner = ctx, owner

    def notify(self, data):
        # Budget per giro: mai monopolizzare il thread principale,
        # altrimenti repaint e input restano in coda e la finestra
        # compare bianca. A coda vuota si attende prima di ripostare:
        # il ripostaggio immediato in loop continuo affama il disegno.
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
    """Finestra di avanzamento non modale, aggiornata dal thread di
    lavoro (come la scivolata: le chiamate AWT da thread separato
    funzionano finche' il thread principale e' libero nell'event
    loop). Compare solo se l'analisi dura piu' di ~0,7 s: sui file
    piccoli niente sfarfallio.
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
        """fraction 0..1; solleva _Cancelled se l'utente annulla."""
        if self.cancelled:
            raise _Cancelled()
        now = time.time()
        if now - self._last < 0.15 and fraction < 1.0:
            return
        self._last = now
        # Pausa breve nel thread di lavoro: extract() fa chiamate UNO
        # continue che tengono il SolarMutex; senza cedimenti il
        # thread principale non riesce a ridisegnare finestra e barra
        # (finestra bianca). ~15 ms ogni ~150 ms costano ~10% di tempo
        # ma tengono l'interfaccia viva.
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
        # schede: Tutte / Errori / Sospetti / Info / Prestazioni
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
        add("Button", "btnAggiorna", 8, 220, 64, 18,
            Label=tr(lang, "reanalyze"), ActionCommand="refresh")
        add("Button", "btnFogli", 76, 220, 82, 18,
            Label=tr(lang, "sheets_btn"), ActionCommand="sheets")
        add("Button", "btnEsporta", 162, 220, 56, 18,
            Label=tr(lang, "export_btn"), ActionCommand="export")
        add("Button", "btnMeno", 222, 220, 16, 18,
            Label="−", ActionCommand="smaller")
        add("Button", "btnPiu", 240, 220, 16, 18,
            Label="+", ActionCommand="bigger")
        add("Button", "btnChiudi", 258, 220, 54, 18,
            Label=tr(lang, "close"), ActionCommand="close")

        self.dialog = smgr.createInstanceWithContext(
            "com.sun.star.awt.UnoControlDialog", ctx)
        model.PositionX, model.PositionY = -3000, -3000  # niente flash
        self.dialog.setModel(model)
        toolkit = smgr.createInstanceWithContext("com.sun.star.awt.Toolkit", ctx)
        self.dialog.createPeer(toolkit, None)
        self.dialog.setPosSize(-3000, -3000, 0, 0, 3)
        self.dialog.setVisible(False)  # nasce nascosta, show() la centra
        self._make_grid(ctx)
        self.listeners = []
        for name, command in (("btnAggiorna", "refresh"),
                              ("btnFogli", "sheets"),
                              ("btnEsporta", "export"),
                              ("btnMeno", "smaller"),
                              ("btnPiu", "bigger"),
                              ("btnTabTutte", "tab:TUTTE"),
                              ("btnTabPerf", "tab:PRESTAZIONI"),
                              ("btnTabErrori", "tab:ERRORE"),
                              ("btnTabSospetti", "tab:SOSPETTO"),
                              ("btnTabInfo", "tab:INFO"),
                              ("btnChiudi", "close")):
            listener = _Listener(self, command)
            self.listeners.append(listener)
            self.dialog.getControl(name).addActionListener(listener)
        self.categories = ["condformat", "names", "links",
                           "formulas", "data", "structure", "other"]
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
        self.placement = "center"  # poi "right" dopo il primo salto
        self.tab = "TUTTE"
        self._update_vista()
        self.window_listener = _WindowListener(self)
        try:
            self.dialog.addWindowListener(self.window_listener)
        except Exception:
            pass
        # NON avviare qui l'analisi: il worker partirebbe prima che
        # show() renda visibile la finestra, e le chiamate UNO di
        # extract() saturerebbero il SolarMutex impedendo al thread
        # principale di disegnarla (finestra bianca su file grandi).
        # La prima analisi parte da show(), subito dopo setVisible.
        self._needs_first_refresh = True

    def layout(self, width, height):
        """Adatta elenco e pulsanti alla dimensione corrente (pixel)."""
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
            # pulsanti in fila senza sovrapposizioni, anche da stretta
            names = ("btnAggiorna", "btnFogli", "btnEsporta",
                     "btnMeno", "btnPiu", "btnChiudi")
            if not hasattr(self, "_btn_widths"):
                self._btn_widths = [
                    self.dialog.getControl(n).PosSize.Width for n in names]
            widths = list(self._btn_widths)
            gap = margin // 2
            total = sum(widths) + gap * (len(names) - 1)
            avail = width - 2 * margin
            if total > avail:  # restringi proporzionalmente
                scale = avail / total
                widths = [max(28, int(w * scale)) for w in widths]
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
        except Exception:
            pass

    def _make_grid(self, ctx):
        """TEST griglia: sostituisce visivamente la lista."""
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
                # ridimensionabile a mano, ma Flexibility 0: la griglia
                # non deve ridistribuire le larghezze da sola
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
            for idx, line in enumerate(self.lines):
                if shown >= 5000:
                    break
                shown += 1
                if not line["text"].strip() or \
                        line.get("section") in ("other", "total",
                                                "header"):
                    continue
                self._grid_map.append(idx)
                text = line["text"]
                cat = line.get("cat", "")
                where, _, rest = text.partition(" — ")
                where = where.replace("[SOSPETTO] ", "").replace(
                    "[INFO] ", "").replace("[ERRORE] ", "").replace(
                    "[CAUSA CICLO] ", "").replace("[CAUSA] ", "").replace(
                    "[CAUSA CICLO] ", "").replace("[CAUSA] ", "")
                if not rest:
                    # righe errore: "[CAUSA] Foglio!B2 #RIF! =formula"
                    clean = where.replace("[CAUSA CICLO] ", "").replace(
                        "[CAUSA] ", "").strip()
                    where = clean
                    parts = clean.split(" ", 1)
                    where = parts[0]
                    rest = parts[1] if len(parts) > 1 else ""
                data.addRow("", (cat_label(self.lang, cat), where,
                                 rest or text))
            return True
        except Exception:
            return False


    def _work_area(self):
        """Area utile dello schermo (x, y, larghezza, altezza).

        Prova l'area di lavoro del toolkit; in mancanza usa la
        finestra di Calc come riferimento.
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
        """Posiziona la finestra tenendola dentro l'area utile."""
        try:
            ax, ay, aw, ah = self._work_area()
            x = min(max(x, ax), max(ax, ax + aw - width))
            y = min(max(y, ay), max(ay, ay + ah - height))
        except Exception:
            pass
        self.dialog.setPosSize(int(x), int(y), int(width), int(height), 15)

    def resize_by(self, factor):
        size = self.dialog.PosSize
        width = max(420, int(size.Width * factor))
        height = max(320, int(size.Height * factor))
        if self.placement == "right":
            # Bordo destro ancorato (mai fuori schermo): la finestra
            # cresce verso sinistra, centro verticale invariato.
            try:
                ax, ay, aw, ah = self._work_area()
                right = min(size.X + size.Width, ax + aw - 8)
            except Exception:
                right = size.X + size.Width
            x = right - width
            y = size.Y + (size.Height - height) // 2
        else:
            # Espansione simmetrica intorno al centro attuale.
            x = size.X + (size.Width - width) // 2
            y = size.Y + (size.Height - height) // 2
        self._place(x, y, width, height)
        self.layout(width, height)

    def move_right(self):
        """Dopo il salto alla cella: bordo destro dentro lo schermo,
        con scorrimento fluido invece del salto secco."""
        self.placement = "right"
        try:
            size = self.dialog.PosSize
            ax, ay, aw, ah = self._work_area()
            x = ax + aw - size.Width - 8
            dx = x - size.X
            if abs(dx) < 40:
                self._place(x, size.Y, size.Width, size.Height)
                return
            steps = 14
            for i in range(1, steps + 1):
                k = i / steps
                ease = 1 - (1 - k) ** 3  # parte veloce, arriva dolce
                self._place(int(size.X + dx * ease), size.Y,
                            size.Width, size.Height)
                time.sleep(0.011)
        except Exception:
            pass

    def show(self):
        # Niente scivolata, niente timer: la finestra nasce gia'
        # centrata e composta, poi l'analisi parte subito.
        # In 0.12.10 l'avvio era affidato a un timer che, dopo
        # 0,9 s, metteva la richiesta in coda UI; ma il pump si
        # spegneva appena finita la scivolata (0,75 s) con coda
        # vuota e _busy ancora False, cosi' la richiesta restava
        # in coda senza nessuno a eseguirla: finestra composta
        # al centro e analisi mai partita.
        # Ora refresh() viene chiamato direttamente sul thread
        # principale dopo setVisible: imposta _busy e avvia il
        # pump, quindi il pump resta vivo finche' serve.
        # L'estrazione gira a blocchi via coda UI, cedendo
        # all'event loop: la finestra si disegna comunque.
        try:
            size = self.dialog.PosSize
            ax, ay, aw, ah = self._work_area()
            x = ax + (aw - size.Width) // 2
            y = ay + (ah - size.Height) // 2
            self._place(x, y, size.Width, size.Height)
        except Exception:
            pass
        self.dialog.setVisible(True)
        if getattr(self, "_needs_first_refresh", False):
            self._needs_first_refresh = False
            self.refresh()

    def close(self):
        # riuso: nascondi senza distruggere, niente flash alla riapertura
        _save_column_widths(self.ctx, getattr(self, "grid", None))
        try:
            self.dialog.setVisible(False)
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
        """Analisi in thread separato con barra di avanzamento: su
        file grandi la finestra principale e LibreOffice restano
        reattivi e si vede che sta lavorando. Schede/filtro riusano
        la cache e applicano subito, senza thread."""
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
        # Gli oggetti UNO del documento non sono utilizzabili in modo
        # affidabile dal thread di lavoro (doc.Sheets puo' risultare
        # None): l'estrazione gira sul thread principale a blocchi
        # brevi, cedendo all'event loop tra un blocco e l'altro cosi'
        # finestra e barra si ridisegnano. Nel worker va solo il
        # core puro Python, senza oggetti UNO.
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
                                      traceback.format_exc(limit=5))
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
        # Solo core puro Python: nessun oggetto UNO in questo thread.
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
                             traceback.format_exc(limit=5))
            _ui_queue.put(finish)
        except _Cancelled:
            _ui_queue.put(lambda: self._analysis_cancelled(progress))
        except Exception:
            text = traceback.format_exc(limit=5)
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
        # la prima riga e' la sintesi, gia' mostrata in alto in grassetto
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
                   if l.get("section", "") == ""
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
                cell.CharWeight = 150  # grassetto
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
                where = where.replace("[SOSPETTO] ", "").replace(
                    "[INFO] ", "").replace("[ERRORE] ", "").replace(
                    "[CAUSA CICLO] ", "").replace("[CAUSA] ", "").replace(
                    "[CAUSA CICLO] ", "").replace("[CAUSA] ", "")
                if not rest:
                    clean = where.replace("[CAUSA CICLO] ", "").replace(
                        "[CAUSA] ", "").strip()
                    parts = clean.split(" ", 1)
                    where = parts[0]
                    rest = parts[1] if len(parts) > 1 else ""
                rows.append((cat_label(self.lang, line.get("cat", "")),
                             where, rest or text, line.get("cat", "")))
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

    def on_action(self, command):
        try:
            if command == "refresh":
                self._clear_selection()
                self.refresh(force=True)
            elif command == "goto":
                self._clear_highlight()
                pos = self.dialog.getControl("lst").SelectedItemPos
                if getattr(self, "grid", None):
                    try:
                        row = self.grid.CurrentRow
                        pos = self._grid_map[row]
                    except Exception:
                        pass
                if 0 <= pos < len(self.lines) and \
                        not self.lines[pos]["node"] and \
                        self.lines[pos].get("action"):
                    _open_management(self.ctx, self.doc,
                                     self.lines[pos]["action"], self.lang)
                elif 0 <= pos < len(self.lines) and self.lines[pos]["node"]:
                    line = self.lines[pos]
                    sheet_name, r, c = line["node"]
                    sheet = self.doc.Sheets.getByName(sheet_name)
                    controller = self.doc.CurrentController
                    controller.setActiveSheet(sheet)
                    multi = line.get("cells") or []
                    if len(multi) > 1:
                        # evidenzia tutte le celle (es. duplicati)
                        # selezione multipla vera, senza toccare il
                        # documento: contenitore creato dal documento
                        selected = False
                        try:
                            ranges = self.doc.createInstance(
                                "com.sun.star.sheet.SheetCellRanges")
                            if ranges is not None:
                                addrs = tuple(
                                    sheet.getCellRangeByPosition(
                                        cc, rr, cc, rr).RangeAddress
                                    for _s, rr, cc in multi)
                                ranges.addRangeAddresses(addrs, False)
                                controller.select(ranges)
                                self._last_cell = (sheet_name, r, c)
                                selected = True
                        except Exception:
                            pass
                        if not selected:
                            controller.select(
                                sheet.getCellRangeByPosition(c, r, c, r))
                    else:
                        self._last_cell = None
                        controller.select(
                            sheet.getCellRangeByPosition(c, r, c, r))
                    if line.get("action") in ("condformat", "validation",
                                               "names"):
                        _open_management(self.ctx, self.doc,
                                         line["action"], self.lang)
                    # niente centratura: riporta la griglia a sinistra
                    try:
                        self.grid.goToCell(
                            0, max(0, self.grid.getCurrentRow()))
                    except Exception:
                        pass
                    # Salto alla cella: la finestra si sposta a destra,
                    # bordo destro dentro lo schermo, e resta visibile.
                    self.move_right()
                    try:
                        controller.Frame.activate()
                    except Exception:
                        pass
                    try:
                        controller.Frame.ContainerWindow.setFocus()
                    except Exception:
                        pass
            elif command == "sheets":
                scope = _choose_analysis_scope(
                    self.ctx, self.lang, self.doc,
                    getattr(self, "scope_sheet", None))
                if scope is not None:
                    self.scope_sheet = scope
                    self.refresh(force=True)
            elif command == "export":
                self.export_ods()
            elif command == "category":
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
    """Tutte <-> singole: sempre coerenti, come nel filtro pivot."""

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
    """Filtro categorie: stessa grafica della scelta fogli."""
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
    """Fogli da analizzare: insieme nomi, vuoto=tutti, None=annulla."""
    names = list(doc.Sheets.ElementNames)
    if len(names) <= 1:
        return set()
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
    allchk.Width, allchk.Height = 206, 14
    allchk.Label = tr(lang, "all_sheets")
    allchk.FontWeight = 150
    allchk.State = 1 if not preselected else 0
    model.insertByName("chkAll", allchk)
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
                     if not preselected or n in preselected)
    box.selectItemsPos(selected, True)
    try:
        area = toolkit.getWorkArea()
        size = dialog.PosSize
        dialog.setPosSize(area.X + (area.Width - size.Width) // 2,
                          area.Y + (area.Height - size.Height) // 2,
                          0, 0, 3)
    except Exception:
        pass
    busy = {"on": False}
    class _Sync(unohelper.Base, XItemListener):
        def itemStateChanged(self, event):
            if busy["on"]:
                return
            busy["on"] = True
            try:
                if event.Source is dialog.getControl("chkAll") or \
                        getattr(event.Source.Model, "Label", "") == \
                        tr(lang, "all_sheets"):
                    if dialog.getControl("chkAll").State == 1:
                        box.selectItemsPos(tuple(range(len(names))), True)
                    else:
                        box.selectItemsPos(tuple(range(len(names))), False)
                else:
                    dialog.getControl("chkAll").State = 1 if \
                        len(box.getSelectedItemsPos()) == len(names) else 0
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
        chosen = {names[int(i)] for i in box.getSelectedItemsPos()}
        if chosen:
            break
        dialog.getControl("lblWarn").Model.Label = \
            tr(lang, "select_sheet")
    dialog.dispose()
    return set() if len(chosen) == len(names) else chosen


def _choose_export_scope(ctx, lang):
    """Tutto o vista corrente? None = annulla."""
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
    """Avviso esportazione con pulsante Apri subito."""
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
    try:  # centrata sullo schermo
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
    """Esegue un comando .uno: sul documento; True se accettato."""
    try:
        helper = ctx.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.DispatchHelper", ctx)
        frame = doc.CurrentController.Frame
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
    """Apre la gestione giusta, se non e' gia' aperta."""
    if _management_already_open(ctx, action):
        return
    if action == "condformat":
        _dispatch(ctx, doc, ".uno:ConditionalFormatManagerDialog")
    elif action == "validation":
        _dispatch(ctx, doc, ".uno:DataDataValidity")
    else:  # names: prova i comandi noti, in ordine
        for cmd in (".uno:ManageNames", ".uno:DefineName",
                    ".uno:NameDefine", ".uno:DefineNames"):
            if _dispatch(ctx, doc, cmd):
                break



def _open_inspector(ctx):
    """Apre (o richiama) la finestra di analisi sul documento Calc."""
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
                    dialog.close()  # lingua UI cambiata: ricrea
                    break
                dialog.show()
                dialog.dialog.setFocus()
                dialog.refresh(force=True)
                return
        dialog = _Dialog(ctx, doc, lang=lang, scope_sheet=scope)
        _open_dialogs.append(dialog)
        dialog.show()
    except Exception:
        _message(ctx, tr(lang, "error_title"), traceback.format_exc(limit=5))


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
    """Percorso del file-segnaposto "benvenuto gia' mostrato" nel
    profilo utente, o None se non determinabile."""
    try:
        subst = ctx.ServiceManager.createInstanceWithContext(
            "com.sun.star.util.PathSubstitution", ctx)
        user_url = subst.getSubstituteVariableValue("$(user)")
        user_dir = uno.fileUrlToSystemPath(user_url)
        return os.path.join(user_dir, "calc-inspector-welcomed.txt")
    except Exception:
        return None


class _Welcome:
    """Finestra di benvenuto alla prima installazione: indica dove
    sono il nuovo pulsante e la nuova voce di menu. Un vero overlay
    sopra le barre di LibreOffice non e' possibile via UNO (niente
    coordinate dei pulsanti ne' disegno sopra la chrome), quindi si
    usa una finestra centrata con icona e indicazioni precise."""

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
            # a-capo manuali: il WordBreak dei FixedText non e'
            # affidabile su tutte le versioni
            return "\n".join(textwrap.wrap(tr(lang, key), width))

        # NB ordine di inserimento: il primo inserito sta sopra.
        # Icone e testi prima, sfondi delle strisce per ultimi.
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
        # striscia pulsante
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
        # striscia menu
        add("FixedText", "lblMenuIcona", 16, 139, 18, 18,
            Label="\u2630", FontHeight=13, FontWeight=150,
            TextColor=0x1F3864, BackgroundColor=0xDCE6F1)
        add("FixedText", "lblMenu", 40, 141, 264, 14,
            Label=tr(lang, "welcome_menu"), FontHeight=10,
            FontWeight=150, TextColor=0x1F3864,
            BackgroundColor=0xDCE6F1)
        add("FixedText", "bgMenu", 10, 133, 300, 30,
            Label="", BackgroundColor=0xDCE6F1)
        # striscia clic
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
    """Job onFirstVisibleTask: alla prima apertura di un documento
    Calc dopo l'installazione mostra il benvenuto, una volta sola."""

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
                return None  # non e' Calc: riprova alla prossima sessione
            with open(flag, "w", encoding="utf-8") as fh:
                fh.write("shown\n")
            _welcome = _Welcome(self.ctx, _ui_lang(self.ctx))
        except Exception:
            pass  # il benvenuto non deve mai disturbare l'avvio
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
