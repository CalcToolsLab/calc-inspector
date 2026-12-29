"""Nucleo di analisi di Calc Inspector — Python puro, niente UNO.

Riceve celle gia' estratte dal documento vivo:
    cells: {(foglio, riga0, col0): {"formula", "text", "value", "type", "error"}}
           type in {"FORMULA", "TEXT", "VALUE", "EMPTY"}; error = codice int (0 = ok)
    named: {nome: contenuto}   es. {"AliquotaIVA": "$'Dettaglio.2026'.$B$10"}
    hidden: insieme dei fogli nascosti

Le formule sono quelle inglesi di cell.Formula (separatori ';',
riferimenti Foglio.B2, $Foglio.$B$2:$B$10, 'Foglio.con.punto'.B4).

Restituisce problemi raggruppati per causa radice: le celle in errore che
dipendono da altre celle in errore sono propagate e stanno sotto la
causa; i cicli sono una causa unica.
"""
import bisect
import functools
import re
from collections import Counter, defaultdict

from i18n import cat_label, normalize_lang, tr

NUMBER_RE = re.compile(r"^[+-]?(\d{1,3}([. ]\d{3})+|\d+)(,\d+)?%?$|^[+-]?\d+\.\d+$")
DATE_TEXT_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$|^\d{1,2}/\d{1,2}/\d{4}$")
VOLATILE_RE = re.compile(r"\b(INDIRECT|OFFSET|NOW|TODAY|RAND|RANDBETWEEN)\s*\(")
ERROR_HINT_CODES = {522: "circular_ref"}

# Nomi di funzione come li mostra Calc in italiano: nel report si usa
# sempre la denominazione localizzata (RIF.RIGA, non ROW).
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
    "TRANSPOSE": "MATR.TRASPOSTA",
}


def fn_it(name):
    return FN_IT.get(name.upper(), name.upper())


# Nomi delle funzioni citate nei messaggi, nelle altre lingue UI.
# (La formula visualizzata resta sempre FormulaLocal.)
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
    """Nome funzione come lo mostra Calc nella lingua dell'interfaccia.

    La formula visualizzata resta FormulaLocal; qui si traducono solo
    i nomi citati nei messaggi (in inglese il nome e' gia' quello
    interno, es. ROW; in italiano RIF.RIGA).
    """
    if lang == "it":
        return fn_it(name)
    return FN_LOCAL.get(lang, {}).get(name.upper(), name.upper())


def display_formula(cell):
    """Formula come la vede l'utente nel foglio (localizzata)."""
    return cell.get("formula_local") or cell.get("formula") or ""


_find_calls_re = {}
_find_calls_cache = {}


def find_calls(formula, names):
    """Chiamate di funzione: [(nome, [argomenti], inizio, fine)]."""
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
    """(righe, colonne) se l'argomento e' un singolo intervallo."""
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


@functools.lru_cache(maxsize=100000)
def _strip_strings(formula):
    return re.sub(r'"[^"]*"', '""', formula)


def _endpoint(text, current_sheet):
    m = ENDPOINT_RE.match(text.strip())
    if not m:
        return None
    sheet = m.group(1) or m.group(2)  # None se non esplicito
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
    """Celle che covered deve contenere: errori, unite, totali."""
    entry = _special_cache.get("entry")
    if not entry or entry[0] is not cells:
        # solo errori e unite: i totali SUM sono ovunque nei file
        # reali e gonfierebbero covered per ogni intervallo citato;
        # il controllo doppio conteggio li interroga a parte.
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
    """Prime celle-totali (SUM/SUBTOTAL/AVERAGE) negli intervalli.

    Bastano le prime 4 in ordine per il dettaglio: non si enumerano
    migliaia di totali per ogni formula che cita la colonna.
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
    """Intervalli di una colonna: segment tree sulle righe.

    Query puntuale (riga r): restituisce gli intervalli che coprono r
    non ancora esauriti in questa visita, marcandoli esauriti. Ogni
    intervallo viene restituito una volta sola per visita: il
    downstream di una tabella citata da 50.000 formule costa O(50.000),
    non O(celle x formule).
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
        """uid degli intervalli che coprono (r, c)."""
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
    """Dipendenze senza materializzare gli intervalli.

    Ritorna (deps_err, rev_singles, buckets):
    deps_err nodo->celle in errore citate; rev_singles cella->formule
    che la citano singolarmente; buckets (foglio, colonna)->_RangeBucket
    degli intervalli distinti citati (colonna None = intervalli larghi).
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
    """Formule a valle di starts (escluse le partenze), via intervalli."""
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


class _Downstream:
    """Conteggi e prime celle a valle, per molte interrogazioni.

    Grafo ausiliario: vertici = formule + nodi-intervallo distinti.
    Archi: cella -> intervalli che la coprono, intervallo -> formule
    che lo citano, cella -> formule che la citano singolarmente.
    SCC + DP a bitset sulle componenti: una tabella citata da 50.000
    formule collassa in una componente e ogni conteggio e' immediato,
    invece di una BFS da 50.000 nodi per ogni problema segnalato.
    Se la stima di memoria dei bitset e' eccessiva si ripiega sulla
    BFS per interrogazione (downstream locale nei file enormi).
    """

    def __init__(self, cells, named, progress=None, query_nodes=None):
        self.cells, self.named = cells, named
        _, rev_singles, buckets, range_entries = _graph(cells, named)
        self.rev_singles, self.buckets = rev_singles, buckets
        self.formulas = sorted(n for n, c in cells.items()
                               if c["formula"])
        self.findex = {n: i for i, n in enumerate(self.formulas)}
        # Vertici extra per le celle senza formula che verranno
        # interrogate (problemi su celle valore/testo, regole
        # condizionali...): senza, ognuna lanciava una BFS completa
        # sul grafo a valle (500 problemi = decine di secondi).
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
        # Successori per componente; una componente senza formule
        # proprie e con un solo successore condivide il suo bitset
        # (niente copia): la stima di memoria conta solo le
        # componenti che materializzano davvero un bitset.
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
            # Tarjan emette le SCC dai pozzi in su: i successori di
            # una componente sono gia' stati processati.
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
            # Bitset completi troppo grandi: conteggi esatti a valle
            # per componente con DP a blocchi di indici formula
            # (bitset da 4096 bit, memoria limitata, OR in C).
            # Senza questo, ogni problema segnalato lanciava una BFS
            # sull'intero grafo: quadratico su catene/tabelle grandi
            # (blocco all'87% sul campo).
            n_formulas = len(self.formulas)
            block = 4096
            n_blocks = (n_formulas + block - 1) // block
            if len(comps) * max(1, n_blocks) <= 40_000_000:
                comp_count = [0] * len(comps)
                comp_first = [[] for _ in comps]
                # formule proprie per componente, gia' ordinate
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
                # cella senza formula: dipendenti diretti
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
        """(conteggio a valle, prime `first` celle in ordine)."""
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
    """Riferimenti di una formula.

    Ritorna (singoli, intervalli, celle_coperte):
    singoli = [(foglio, riga, col)], intervalli = [(foglio, r1, c1, r2, c2)]
    con riga None per intera colonna, celle_coperte = nodi esistenti citati.
    """
    body = _strip_strings(formula)
    singles, ranges, covered, spans = [], [], set(), []

    special = _special_index(cells)

    def expand(sheet_, r1, c1, r2, c2):
        # covered serve solo per celle speciali (in errore, unite,
        # totali SUM/SUBTOTAL/AVERAGE): espandere ogni intervallo su
        # tutte le celle esplodeva con tabelle di ricerca citate da
        # migliaia di formule (OOM su file reali). Le dipendenze
        # complete per il downstream le ricostruisce _graph dagli
        # intervalli, senza materializzarle.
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
        # un intervallo vero ha righe in entrambi o in nessuno (intera colonna)
        if (e1[2] is None) != (e2[2] is None):
            continue
        # il secondo estremo eredita il foglio del primo ($Dati.A1:B8)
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

    # Con migliaia di nomi definiti, cercare ognuno in ogni formula
    # e' quadratico: si intersecano i token della formula con
    # l'indice dei nomi (cache sull'identita' di named).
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
    """parse_refs con cache: analyse/grouped/structured/performance
    parsano le stesse formule; la cache vive quanto il documento
    (chiave sull'identita' di cells/named, riferimenti tenuti vivi)."""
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
    # grouped_report e structured_rows chiedono la stessa analisi
    # sugli stessi oggetti: riusala invece di ricalcolarla.
    key = (id(cells), id(named), id(hidden), id(extra), lang, len(cells))
    hit = _analyse_cache.get("entry")
    if hit and hit[0] == key and hit[1] is cells:
        return list(hit[2])
    result = _analyse(cells, named, hidden, extra, lang, progress)
    _analyse_cache["entry"] = (key, cells, result)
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
    """Coppie (i, j), i<j, di regole sullo stesso foglio con intervalli
    sovrapposti (expand=0) o anche adiacenti (expand=1), in ordine
    originale. Con migliaia di regole il confronto a coppie completo
    e' quadratico e blocca l'analisi; qui sweep sulle righe."""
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
    """Elenco piatto: [(gravita, dove, tipo, dettaglio, nodo_o_None)]."""
    problems = []
    sheets = defaultdict(dict)
    for (sheet, r, c), cell in cells.items():
        sheets[sheet][(r, c)] = cell
    all_formulas = []

    _total = max(1, len(cells))
    def _prog(frac):
        if progress is not None:
            progress(max(0.0, min(1.0, frac)))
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
        if not formula and cell["type"] == "TEXT" and NUMBER_RE.match(text.strip()):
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
            # formula senza riferimenti: costante travestita. Escluse le
            # volatili/senza argomenti legittime (OGGI, ADESSO, CASUALE,
            # NON.DISP, RIF.RIGA/COLONNA senza argomento, PI.GRECO...),
            # le celle in errore (gia' segnalate) e i letterali singoli.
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
            for target in singles:
                if target[0] in hidden and target[0] != sheet:
                    problems.append(("INFO", where,
                                     tr(lang, "kind_hidden_sheet_dep"),
                                     where_of(target), node))
                if target[0] in sheets and target not in cells:
                    problems.append(("SOSPETTO", where,
                                     tr(lang, "kind_empty_cell_ref"),
                                     f"{where_of(target)} in {disp}", node))
            # somma/media che esclude una cella numerica adiacente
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
                # gli argomenti di ricerca/indice non sono numeri magici
                for _, _, a, b in sorted(find_calls(
                        body, ["VLOOKUP", "HLOOKUP", "MATCH", "INDEX",
                               "FILTER", "SORTBY", "SEQUENCE", "ROW",
                               "COLUMN"]), reverse=True):
                    body = body[:a] + " " + body[b:]
                body = RANGE_RE.sub("", body)
                body = SINGLE_RE.sub("", body)
                magic = [x for x in re.findall(r"(?<![\w$.])(\d+(?:\.\d+)?)(?![\w(])", body)
                         if float(x) not in (0, 1, 100)]
                if magic:
                    problems.append(("SOSPETTO", where,
                                     tr(lang, "kind_magic_number"),
                                     f"{', '.join(magic)}  in {disp}", node))

            # 1. errore mascherato da SE.ERRORE / SE.NON.DISP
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
            # 2. divisione per cella vuota o zero
            for m in re.finditer(r"/\s*\(?\s*(" + _END + r")\s*\)?",
                                 _strip_strings(formula)):
                ep = _endpoint(m.group(1), sheet)
                if not ep or ep[2] is None:
                    continue
                target = (ep[0], ep[2], ep[1])
                tcell = cells.get(target)
                if tcell is None or (not tcell["error"] and tcell["value"] == 0
                                     and tcell["type"] in ("VALUE", "FORMULA")):
                    problems.append(
                        ("SOSPETTO", where,
                         tr(lang, "kind_division_empty_zero"),
                         tr(lang, "detail_denominator",
                            cell=where_of(target), formula=disp), node))
                    break
            # 3. ricerca approssimata non dichiarata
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
            # 4. intervalli di dimensioni diverse (matriciali e dinamici)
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
            # 4b. INDICE fuori dall'intervallo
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
            # 5. possibile doppio conteggio nei totali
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
            # 6. confronto fragile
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
            # 8. formula che include se stessa nell'intervallo
            for (s2, r1, c1, r2, c2) in ranges:
                if s2 == sheet and r1 is not None and \
                        min(r1, r2) <= r <= max(r1, r2) and \
                        min(c1, c2) <= c <= max(c1, c2):
                    problems.append(
                        ("ERRORE", where, tr(lang, "kind_self_include"),
                         tr(lang, "detail_range_contains", where=where,
                            formula=disp), node))
                    break
            # 9. riferimento a intervallo espanso (#) su cella non dinamica
            for m in re.finditer(
                    r"(?<![\w$.'])(\$?(?:'[^']+'|[A-Za-z_][\w.]*)\.)?"
                    r"\$?([A-Z]{1,3})\$?(\d+)#", _strip_strings(formula)):
                t_sheet = (m.group(1) or "").rstrip(".").strip("$'") or sheet
                target = (t_sheet, int(m.group(3)) - 1, col_index(m.group(2)))
                tcell = cells.get(target)
                dyn = ("FILTER", "SORT", "SORTBY", "UNIQUE", "SEQUENCE",
                       "TAKE", "DROP", "EXPAND", "HSTACK", "VSTACK",
                       "MAP", "SCAN", "BYROW", "BYCOL")
                if not tcell or not tcell["formula"] or not any(
                        re.search(rf"\b{fn}\s*\(", tcell["formula"])
                        for fn in dyn):
                    problems.append(
                        ("SOSPETTO", where, tr(lang, "kind_spill_doubt"),
                         tr(lang, "detail_not_dynamic",
                            cell=where_of(target), formula=disp), node))
                    break

    _prog(0.69)
    # blocchi in colonna: formula incoerente e costante in mezzo alle formule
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
    # ---------- Collegamenti ----------
    named_local = extra.get("named_local") or {}
    for sheet_l, local in named_local.items():
        for name, content in local.items():
            if name in named and (named[name] or "") != (content or ""):
                problems.append(
                    ("SOSPETTO", f"{sheet_l}!{name}",
                     tr(lang, "kind_local_shadows"),
                     tr(lang, "detail_local_global", local=content,
                        global_=named[name]), None))
    all_named = list(named.items()) + [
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
                if node not in cells:
                    problems.append(("SOSPETTO", name,
                                     tr(lang, "kind_named_empty"),
                                     content, None))

    # ---------- Dati ----------
    hidden_rows = extra.get("hidden_rows") or {}
    hidden_cols = extra.get("hidden_cols") or {}
    for _i, node in enumerate(sorted(cells)):
        if _i % 4000 == 0:
            _prog(0.73 + 0.11 * _i / _total)
        sheet, r, c = node
        cell = cells[node]
        if cell.get("is_date") and cell["value"] and \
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
    # duplicati in colonna chiave e valori anomali, per colonna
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
                    for d in dup:  # una voce per valore duplicato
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
    # ---------- Struttura ----------
    for sheet_v in sorted(extra.get("very_hidden") or ()):
        problems.append(("INFO", sheet_v, tr(lang, "kind_very_hidden"),
                         tr(lang, "detail_very_hidden"),
                         None))
    for kind_key, entries in (
            ("cond_format", extra.get("cond_formats") or []),
            ("data_validation", extra.get("validations") or [])):
        for sheet_e, where_e, formula_e in entries:
            if formula_e and ("#REF" in formula_e or "#RIF" in formula_e):
                problems.append(
                    ("ERRORE", f"{sheet_e}!{where_e}",
                     tr(lang, "kind_broken_ref_in",
                        what=tr(lang, kind_key)), formula_e, None))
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
        # profondita' di SE annidati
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
    # riferimenti misti incoerenti in blocchi copiati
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
        content = named[name] or ""
        if "#REF" in content or "#RIF" in content or content.startswith("Err:"):
            problems.append(("ERRORE", name, tr(lang, "kind_named_broken"),
                             content, None))
        elif name not in joined_tokens or \
                not _named_re(name).search(joined):
            problems.append(("INFO", name, tr(lang, "kind_named_unused"),
                             content, None))

    # ---------- Celle sbloccate su foglio protetto ----------
    # extra["unlocked"]: {foglio: {"cells": [nodi], "formulas": [nodi]}}
    # popolato dall'estrazione solo se il foglio e' protetto.
    for sheet_u, unl in sorted((extra.get("unlocked") or {}).items()):
        for key_u, kind_u, detail_u, sev_u in (
                ("formulas", "kind_unlocked_formulas",
                 "detail_unlocked_formulas", "SOSPETTO"),
                ("cells", "kind_unlocked_cells",
                 "detail_unlocked_cells", "INFO")):
            nodes_u = unl.get(key_u) or []
            if nodes_u:
                problems.append(
                    (sev_u, sheet_u, tr(lang, kind_u),
                     tr(lang, detail_u, n=len(nodes_u),
                        cells=", ".join(where_of(n) for n in nodes_u[:6])),
                     nodes_u[0]))
    # ---------- Celle invisibili ----------
    # extra["invisible"]: [(nodo, motivo, testo, fmt)] motivo in
    # {"color", "format", "hidden"}; solo celle con contenuto.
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

    # ---------- Inventario nascosti / formattazione oltre i dati ----------
    for sheet_i, inv in sorted((extra.get("hidden_inventory") or {}).items()):
        mr, fr, mc, fc, first = inv
        if mr or fr or mc or fc:
            problems.append(
                ("INFO", sheet_i, tr(lang, "kind_hidden_inventory"),
                 tr(lang, "detail_hidden_inventory", mr=mr, fr=fr, mc=mc, fc=fc),
                 first))
    for sheet_f, fb in sorted((extra.get("formatting_beyond") or {}).items()):
        n, max_r, max_c, first = fb
        if n:
            problems.append(
                ("SOSPETTO", sheet_f, tr(lang, "kind_formatting_beyond"),
                 tr(lang, "detail_formatting_beyond", n=n,
                    where=f"{col_name(max_c)}{max_r + 1}"), first))
    _prog(0.98)
    # ---------- Analisi regole formattazione condizionale ----------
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
                                    detail=tr(lang, "detail_cond_cells", area=area)), node_r))
            content = _count_in_range(cells, sheet_r, r1, c1, r2, c2)
            if area >= 100 and content < 0.05 * area:
                problems.append(("SOSPETTO", rng, tr(lang, "kind_cond_empty"),
                                 tr(lang, "detail_cond", rng=rng,
                                    detail=tr(lang, "detail_cond_content", content=content, area=area)),
                                 node_r))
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
                                 node_r))
                        elif rel == "disjoint":
                            problems.append(
                                ("INFO", rng,
                                 tr(lang, "kind_cond_complementary_same"),
                                 tr(lang, "detail_cond", rng=rng,
                                    detail=tr(lang, "detail_cond_disjoint")),
                                 node_r))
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
                             node_r))
    # regole mai vere sui dati attuali: solo condizioni numeriche
    # semplici e valori numerici confrontabili, prudente sui falsi
    # positivi (almeno 5 valori, copertura >=80% del contenuto).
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
                        "VALUE", "FORMULA"):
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
                     (rule.get("sheet", ""), min(r1, r2), min(c1, c2))))
    # oscurata da prioritaria / ordine sospetto: l'ordine in lista e'
    # l'ordine di priorita' (prima = prioritaria). Intervalli identici
    # gia' trattati sopra: qui solo sovrapposizioni parziali o contenute.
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
                        continue  # gia' segnalata come sovrapposta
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
                             node_b))
                    else:
                        problems.append(
                            ("SOSPETTO", rng_b,
                             tr(lang, "kind_cond_priority"),
                             tr(lang, "detail_cond_priority",
                                formula=b.get("formula"), rng=rng_b,
                                earlier=a.get("formula")),
                             node_b))
    _prog(1.0)
    return problems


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
    """Condizione numerica semplice -> (lo, lo_incl, hi, hi_incl).

    None per formule complesse o non numeriche: niente falsi positivi.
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
    """True se ogni valore che soddisfa inner soddisfa anche outer."""
    lo_ok = outer[0] < inner[0] or (outer[0] == inner[0] and
                                    (outer[1] or not inner[1]))
    hi_ok = outer[2] > inner[2] or (outer[2] == inner[2] and
                                    (outer[3] or not inner[3]))
    return lo_ok and hi_ok


def _cond_relation(f1, f2):
    """Relazione tra due condizioni numeriche semplici (>100, <100...).

    'shadowed': una include l'altra (la seconda non si applica mai);
    'disjoint': complementari, mai vere insieme; None: non decidibile.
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
    """Segnalazione senza cella -> finestra di gestione da aprire."""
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
    for key in ("kind_named_broken", "kind_named_unused",
                "kind_named_empty", "kind_named_external",
                "kind_local_shadows"):
        try:
            if kind == tr(lang, key):
                return "names"
        except Exception:
            pass
    return None


CATEGORIES = ("condformat", "names", "links", "formulas", "data",
              "structure", "other")

@functools.lru_cache(maxsize=None)
def _category_for(kind, lang):
    action = _action_for(kind, lang)
    if action in ("condformat", "validation"):
        return "condformat"
    if action == "names":
        return "names"
    low = kind.lower()
    for words, cat in ((("collegament", "link", "extern", "esterno"),
                        "links"),
                       (("duplicat", "anomalo", "outlier", "testo",
                         "text", "data ", "date"), "data"),
                       (("nascost", "hidden", "unita", "merged",
                         "formattazione oltre", "formatting beyond",
                         "sbloccate", "unlocked", "déverrouillées",
                         "desbloqueadas", "entsperrte", "invisib",
                         "unsichtbar"),
                        "structure")):
        if any(w in low for w in words):
            return cat
    return "formulas"


def grouped_report(cells, named, hidden, extra=None, lang="it",
                   progress=None):
    """Righe per l'interfaccia: [{cat, text, node, section}] per causa.

    section: 'header' sintesi, 'other' intestazione altri problemi,
    'total' riga finale, '' righe normali (l'interfaccia filtra su
    questo, non sul testo tradotto).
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
        # una BFS per cella propagata, non per (causa x propagata):
        # con migliaia di errori il prodotto era quadratico.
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
        extra = reasons.get(node, [])
        tag = f"  [{'; '.join(extra)}]" if extra else ""
        formula = display_formula(cell)
        if len(formula) > 55:  # la formula intera resta nell'esportazione
            formula = formula[:52] + '…'
        return f"{where_of(node)} {cell['text']}  {formula}{tag}"

    lines = [{"cat": "ERRORE", "node": None, "section": "header",
              "error_cells": len(errors), "roots": len(root_comps),
              "text": tr(lang, "errors_by_cause", errors=len(errors),
                         roots=len(root_comps))}]
    def blank(cat):
        lines.append({"cat": cat, "node": None, "section": "", "text": ""})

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
        # frecce figlie allineate sotto la prima lettera del riferimento
        # di cella della causa (dopo "[CAUSA] "), in ogni lingua
        indent = " " * (len(label) + 4)
        lines.append({"cat": "ERRORE", "node": comp[0], "section": "",
                      "text": f"[{label}] " + " <-> ".join(describe(n) for n in comp)})
        for steps, n in _children.get(i, []):
            lines.append({"cat": "ERRORE", "node": n, "section": "",
                          "text": f"{indent}↳ {tr(lang, 'propagated')} ({steps} "
                                  f"{tr(lang, 'step' if steps == 1 else 'steps')}): "
                                  f"{describe(n)}"})
        n_down, first_down = down_info.count_first(
            set(comp), exclude=errors | propagated)
        if n_down:
            shown = ", ".join(where_of(n) for n in first_down)
            more = tr(lang, "and_more", n=n_down - 6) \
                if n_down > 6 else ""
            lines.append({"cat": "ERRORE", "node": comp[0], "section": "",
                          "text": f"{indent}↳ {tr(lang, 'downstream_no_error')}: "
                                  f"{shown}{more}"})

    for prob in problems:
        sev, where, kind, detail, node = prob[:5]
        if node is None and sev in ("ERRORE", "COLLEGAMENTO"):
            lines.append({"cat": "ERRORE", "node": None, "section": "",
                          "category": _category_for(kind, lang),
                          "action": _action_for(kind, lang),
                          "text": f"[{tr(lang, 'cause')}] {where} — "
                                  f"{kind}: {detail}"})

    others = [p for p in problems
              if p[0] in ("SOSPETTO", "INFO")
              or (p[0] == "ERRORE" and p[4] is not None)]
    if others:
        blank("SOSPETTO")
        lines.append({"cat": "SOSPETTO", "node": None, "section": "other",
                      "text": "─" * 56})
        lines.append({"cat": "SOSPETTO", "node": None, "section": "other",
                      "text": tr(lang, "other_problems")})
        blank("SOSPETTO")
    order = {"ERRORE": 0, "SOSPETTO": 1, "INFO": 2}
    prev_sev = None
    _others_sorted = sorted(others, key=lambda p: (order[p[0]], p[1]))
    for _i, prob in enumerate(_others_sorted):
        if _i % 4000 == 0:
            _prog(0.87 + 0.13 * _i / max(1, len(_others_sorted)))
        sev, where, kind, detail, node = prob[:5]
        prob_cells = prob[5] if len(prob) > 5 else None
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
        lines.append({"cat": sev, "node": node, "section": "",
                      "cells": prob_cells,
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
    """Righe strutturate per l'esportazione .ods.

    Ogni riga: (categoria, ruolo, cella, valore, formula, tipo,
    dettaglio, causa_radice, passi, celle_a_valle)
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

    rows = []
    for _i, prob in enumerate(problems):
        if _i % 4000 == 0:
            _prog(0.86 + 0.14 * _i / max(1, len(problems)))
        sev, where, kind, detail, node = prob[:5]
        cat = "ERRORE" if sev in ("ERRORE", "COLLEGAMENTO") else sev
        # cat resta il codice interno (filtri); ruolo e' gia' tradotto,
        # la categoria viene tradotta in fase di esportazione.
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
    """Vista Prestazioni: righe {cat,text,node,section} con suggerimenti."""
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
    # volatili con cascata
    for node in sorted(cells):
        f = cells[node]["formula"]
        if f:
            for fn in sorted(set(VOLATILE_RE.findall(f))):
                n = downstream(node)
                if n:
                    found = True
                    lines.append({"cat": "PRESTAZIONI", "category": "formulas", "node": node, "section": "",
                                  "text": f"{where_of(node)} — " + tr(
                                      lang, "perf_volatile",
                                      fn=fn_name(fn, lang), n=n)})
    _prog(0.45)
    # sottoespressioni ripetute (chiamate normalizzate)
    expr_count, expr_node = Counter(), {}
    for node in sorted(cells):
        f = cells[node]["formula"]
        if not f:
            continue
        for fn, args, a, b in find_calls(
                f, ["VLOOKUP", "HLOOKUP", "INDEX", "SUMIF", "COUNTIF",
                    "SUMPRODUCT", "IFERROR"]):
            expr = normalize_formula(f[a:b])
            if len(expr) >= 12:
                expr_count[expr] += 1
                expr_node.setdefault(expr, node)
    for expr, n in expr_count.most_common(10):
        if n >= 3:
            found = True
            lines.append({"cat": "PRESTAZIONI", "category": "formulas", "node": expr_node[expr],
                          "section": "",
                          "text": f"{where_of(expr_node[expr])} — " + tr(
                              lang, "perf_repeated_benefit", n=n,
                              expr=expr, saved=n - 1)})
    _prog(0.60)
    # intervalli citati da molte formule / colonne intere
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
            lines.append({"cat": "PRESTAZIONI", "category": "formulas", "node": (s, r1, c1), "section": "",
                          "text": tr(lang, "perf_range_repeated", rng=rng, n=n)})
    _prog(0.72)
    # ricerche esatte lineari su grandi intervalli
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
        lines.append({"cat": "PRESTAZIONI", "category": "formulas", "node": node, "section": "",
                      "text": f"{where_of(node)} — " + tr(
                          lang, "perf_linear_lookup",
                          fn=fn_name(fn, lang), n=n, rows=span)})
    _prog(0.84)
    # MATR.SOMMA.PRODOTTO con molte condizioni su grandi intervalli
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
        lines.append({"cat": "PRESTAZIONI", "category": "formulas", "node": node, "section": "",
                      "text": f"{where_of(node)} — " + tr(
                          lang, "perf_sumproduct",
                          fn=fn_name("SUMPRODUCT", lang), conds=conds,
                          rows=rows_sp, n=n)})
    _prog(0.93)
    # collegamenti esterni numerosi
    ext_nodes = [node for node in sorted(cells)
                 if cells[node]["formula"] and (
                     "[" in cells[node]["formula"] or
                     "file:" in cells[node]["formula"] or
                     re.search(r"\b(DDE|WEBSERVICE)\s*\(",
                               cells[node]["formula"]))]
    if len(ext_nodes) >= 10:
        found = True
        lines.append({"cat": "PRESTAZIONI", "category": "formulas", "node": ext_nodes[0],
                      "section": "",
                      "text": f"{where_of(ext_nodes[0])} — " + tr(
                          lang, "perf_external_many", n=len(ext_nodes))})
    # area usata gonfiata: rettangolo enorme, contenuto rado
    by_sheet = defaultdict(list)
    for (s, r, c) in cells:
        by_sheet[s].append((r, c))
    for s in sorted(by_sheet):
        pts = by_sheet[s]
        area = (max(r for r, _ in pts) - min(r for r, _ in pts) + 1) * \
            (max(c for _, c in pts) - min(c for _, c in pts) + 1)
        if area >= 10000 and area > 20 * len(pts):
            found = True
            node = (s, max(r for r, _ in pts), max(c for _, c in pts))
            lines.append({"cat": "PRESTAZIONI", "category": "formulas", "node": node,
                          "section": "",
                          "text": f"{s} — " + tr(
                              lang, "perf_used_area", sheet=s,
                              area=area, n=len(pts))})
    # formattazione diretta su celle vuote (extra dall'estrazione)
    for s, (n, first) in sorted(
            ((extra or {}).get("formatting_empty") or {}).items()):
        if n >= 100:
            found = True
            lines.append({"cat": "PRESTAZIONI", "category": "formulas", "node": first,
                          "section": "",
                          "text": f"{s} — " + tr(
                              lang, "perf_formatting_empty", n=n,
                              sheet=s)})
    if whole:
        found = True
        lines.append({"cat": "PRESTAZIONI", "category": "formulas", "node": whole_node, "section": "",
                      "text": f"{where_of(whole_node)} — " + tr(
                          lang, "perf_whole_column", n=whole)})
    if not found:
        lines.append({"cat": "INFO", "node": None, "section": "none",
                      "text": tr(lang, "perf_none")})
    return lines
