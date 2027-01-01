# Calc Inspector

Estensione per LibreOffice Calc che individua errori, collegamenti
rotti e formule sospette nel foglio di calcolo e li raggruppa per
**causa radice**: un clic e sei sulla cella da correggere.

Ispirata a Spreadsheet Inquire di Excel, senza esserne affiliata.
Calc Inspector segnala i problemi e lascia a te ogni correzione:
il controllo sui tuoi dati resta tuo. Non modifica mai il documento.

*Read in English: [README.md](README.md)*

## Screenshot

Scegli quali fogli analizzare (Ctrl+clic per più fogli):

![Scelta fogli](screenshots/01-select-sheets.png)

Filtra le segnalazioni per categoria:

![Filtro per categorie](screenshots/02-filter-by-categories.png)

Errori raggruppati per causa radice — un clic e sei sulla cella:

![Barra di avanzamento con stima del tempo sui file grandi](screenshots/03-analyzing.png)

![Errori per causa radice](screenshots/04-errors-by-root-cause.png)

## Cosa controlla

- Celle in errore raggruppate per causa radice, con errori propagati
  e riferimenti circolari sotto la causa
- Riferimenti rotti (`#RIF!`), collegamenti esterni rotti, DDE e
  collegamenti `WEBSERVICE`
- Intervalli denominati rotti, inutilizzati, esterni, vuoti o
  ombreggiati da nomi locali
- Numeri e date memorizzati come testo
- Costanti in formula nelle formule, formule incoerenti in un blocco,
  costanti in mezzo a un blocco di formule
- Intervalli `SOMMA`/`MEDIA` che escludono una cella numerica
  adiacente o includono già un totale (possibile doppio conteggio)
- Riferimenti a celle vuote e a intere colonne
- Funzioni volatili (`OGGI`, `ADESSO`, `CASUALE`, `INDIRETTO`,
  `SCARTO`, …)
- Dipendenze da fogli nascosti
- Errori mascherati da `SE.ERRORE`/`SE.NON.DISP`, divisioni per
  celle vuote o zero
- Ricerche approssimate (`CERCA.VERT`, `CERCA.ORIZZ`, `CONFRONTA`
  senza corrispondenza esatta)
- Intervalli di dimensioni diverse in `MATR.SOMMA.PRODOTTO`,
  `MATR.PRODOTTO`, `FILTRO`, `ORDINA.PER`
- `INDICE` fuori intervallo, confronti fragili, formule che
  includono se stesse, riferimenti a intervallo espanso dubbi (`A1#`)
- Possibili duplicati in colonna chiave, valori numerici anomali,
  date anomale
- Intervalli di formula con righe/colonne nascoste o celle unite
- Riferimenti rotti in formattazione condizionale e validazione dati
- Trappole di formato numerico in colonna: formato che nasconde il
  valore, percentuali sospette (22 mostrato 2200%, o 0,22 senza %),
  valuta mista o senza simbolo, arrotondamento visivo fuorviante,
  numeri come testo fuori dalle somme, seriali data come numeri
  (o importi come date), celle unite nei dati, formato
  scientifico/frazione su importi; segnali deboli Info per stili,
  bordi/sfondi o locale di formato incoerenti in colonna e colonne
  troppo strette per i valori (###)
- Formule molto lunghe, `SE` annidati in profondità, riferimenti
  misti incoerenti in un blocco copiato

Le segnalazioni sono divise in **Errori**, **Sospetti** e
**Informazioni**, con filtri e vista a schede. Il report si esporta
in `.ods`.

## Installazione

1. Scarica `calc-inspector-<versione>.oxt` dalla pagina
   [Releases](../../releases).
2. In LibreOffice: **Strumenti → Estensioni → Aggiungi…** e seleziona
   il file.
3. Riavvia LibreOffice quando lo chiede.

In Calc compare un pulsante in fondo alla barra Standard e un menu
**Calc Inspector** con **Analizza problemi…** e la guida rapida.

Richiede LibreOffice 7.0 o successivo. Lingue dell'interfaccia:
italiano, inglese, francese, spagnolo, tedesco (segue la lingua
dell'interfaccia di LibreOffice).

## Compilazione dai sorgenti

```
python build_oxt.py
```

produce il pacchetto `.oxt`. `python tests/test_inspector_core.py` esegue
i test del nucleo (Python puro, senza LibreOffice); i file
`tests/test_fix_*.py` coprono i singoli fix.

## Il progetto

Calc Inspector è stato sviluppato con assistenza AI e provato
dall'autore su LibreOffice 26.8 per Windows. Le segnalazioni di
falsi positivi sono benvenute: apri una issue, se puoi con un
piccolo file di esempio.

## Licenza

Mozilla Public License 2.0 — vedi [LICENSE](LICENSE).
