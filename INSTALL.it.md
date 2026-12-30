# Calc Inspector 0.15.6 — installazione

Estensione per LibreOffice Calc che individua errori, collegamenti
rotti e formule sospette e li raggruppa per causa radice. Segnala i
problemi e lascia ogni correzione a te: non modifica mai il documento.

Richiede LibreOffice 7.0 o successivo. La lingua dell'interfaccia
segue quella di LibreOffice: italiano, inglese, francese, spagnolo
o tedesco.

## Installazione

1. Scarica `calc-inspector-0.15.6.oxt` dalla pagina Releases del
   repository GitHub.
2. Apri LibreOffice Calc.
3. **Strumenti → Estensioni → Aggiungi…** e seleziona il file `.oxt`.
4. Riavvia LibreOffice quando lo chiede.
5. In Calc compaiono un pulsante in fondo alla barra Standard e il
   menu **Calc Inspector**, con **Analizza problemi…** e la guida
   rapida (solo in Calc, non in Writer).

Se hai già installato una versione precedente con il vecchio nome o
identificatore, rimuovila prima da **Strumenti → Estensioni**, così
non restano due copie.

## Prima prova

Apri un foglio con qualche errore di formula (per esempio una cella
con `=1/0`) e scegli **Calc Inspector → Analizza problemi…**: la
finestra elenca le segnalazioni divise in **Errori**, **Sospetti** e
**Informazioni**, raggruppate per causa radice. Cliccando una riga
vai alla cella interessata; il report si può esportare in `.ods`.

## Aggiornamenti

L'estensione dichiara il proprio indirizzo di aggiornamento
(`update.xml` in questo repository), quindi **Strumenti →
Estensioni → Controlla aggiornamenti** segnala le nuove versioni
pubblicate nelle Releases GitHub.

## Rimozione

**Strumenti → Estensioni → Calc Inspector → Rimuovi**, poi riavvia
LibreOffice se richiesto.
