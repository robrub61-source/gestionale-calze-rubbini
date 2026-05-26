# PRD – Gestionale Clienti Calze Terapeutiche (Ortopedia Rubbini)

## Problema originale
Replica e aggiornamento del gestionale "Calze Terapeutiche Versione 2" di Ortopedia Rubbini:
applicazione PC in **Python + Flask + SQLite**, compilabile in `.exe`, con
selezione operatore da menu a tendina e statistiche rinnovi.

## Architettura
- **Backend Flask** in `/app/gestionale/app.py` (porta locale 5000 da `.exe`).
- **Database SQLite** in `/app/gestionale/data/database.db` con tabelle:
  `clienti`, `rinnovi`, `operatori`.
- **Templates Jinja2 + Bootstrap 5** + Chart.js per le statistiche.
- **Wrapper FastAPI** in `/app/backend/server.py` per servire Flask sotto `/api/`
  nel preview Emergent (l'utente locale userà direttamente l'EXE Flask).
- **Frontend React** ridotto a un redirect verso `/api/`.

## Funzionalità implementate (26/05/2026)
- Anagrafica clienti: inserimento/modifica/eliminazione/ricerca multipla
  (cognome, nome, telefono, CF, città)
- Storico rinnovi multipli con prodotto, tipo, classe compressione, taglia,
  colore, quantità, prezzo, operatore, note
- Calcolo automatico **scadenza +6 mesi** alla creazione rinnovo
- Dashboard scadenze: oggi, prossimi 10 giorni, scaduti + KPI
- **Statistiche rinnovi** con grafici (rinnovi/fatturato per mese, donut stato
  scadenze, classifica operatori, top prodotti, top 10 clienti fedeli)
- **Gestione operatori** con menu a tendina nei rinnovi
  (default: Dott. Rubbini, Sig.ra Maria, Sig. Luca, Sig.ra Anna)
- Report stampabile cliente (HTML con CSS print)
- **Export Excel** (.xlsx) di clienti e rinnovi
- **Backup** database con un click
- Branding completo Ortopedia Rubbini 1832 (logo, colori rosso/azzurro)
- 10 clienti + 30 rinnovi demo precaricati

## Aggiornamento iterazione 2 (26/05/2026)
- **Anagrafica Articoli** (`/articoli`): tabella `articoli` con nome,
  categoria, classe compressione default, prezzo default, note, attivo/disattivo.
  CRUD completo (aggiungi/modifica/disattiva/elimina). 12 articoli demo
  precaricati (Sigvaris, Solidea, Medi, Bauerfeind, ecc.).
- Dropdown articoli **dinamico nel form rinnovo** con **auto-fill JS** di
  categoria/classe/prezzo selezionando il modello.
- **Modulo Promemoria scadenze** (`/promemoria`): tab `tutti / oggi / prossimi
  10gg / scaduti`; per ogni cliente: numero di telefono come `tel:` link
  cliccabile, email `mailto:`, ultimo contatto + esito.
- **Tabella `contatti`** con tracking esiti (Chiamato, Non risponde, Numero
  non valido, Appuntamento fissato, Rimandato, Rinnovato, Non interessato),
  operatore, "richiamare il", note.
- **Modal "Registra contatto"** in scheda cliente + nella pagina Promemoria.
- **Storico contatti** in scheda cliente.
- Riepilogo contatti ultimi 30 giorni nella pagina Promemoria.

## Compilazione `.exe`
```bash
pyinstaller --onefile --name "GestionaleCalze" --icon static/logo.png \
  --add-data "templates;templates" --add-data "static;static" app.py
```
Il file `database.db` viene creato in `./data/` accanto all'EXE per garantire
persistenza e facilità di backup.

## Backlog (upgrade futuri suggeriti)
- P1: WhatsApp automatico per promemoria scadenze (richiede Twilio)
- P2: Login operatori con autenticazione
- P2: Backup automatico programmato
- P2: Gestione magazzino
- P2: Dashboard consegne domicilio

## Test eseguiti
- Dashboard rendering OK (screenshot verificato)
- Statistiche con grafici OK (screenshot verificato)
- Scheda cliente con storico rinnovi OK (screenshot verificato)
- POST nuovo cliente + nuovo rinnovo + eliminazione: tutti 302 (redirect post-form OK)
- Cascade delete rinnovi: verificato
- Export Excel: 200 application/vnd.openxmlformats-officedocument.spreadsheetml.sheet
- Backup database: 200 application/octet-stream
- Report cliente stampabile: 200
