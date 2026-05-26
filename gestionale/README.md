# Gestionale Calze Terapeutiche – Ortopedia Rubbini

Versione 2 · Python + Flask + SQLite

Sistema gestionale per la gestione di clienti, rinnovi periodici di calze terapeutiche, scadenze e fidelizzazione.

---

## 📂 Struttura del progetto

```
gestionale/
├── app.py              # Applicazione Flask principale
├── seed_demo.py        # Script per popolare dati di esempio
├── data/
│   └── database.db     # Database SQLite (creato al primo avvio)
├── templates/          # Template Jinja2 (HTML)
│   ├── base.html
│   ├── dashboard.html
│   ├── clienti_list.html
│   ├── cliente_form.html
│   ├── cliente_dettaglio.html
│   ├── report_cliente.html
│   ├── statistiche.html
│   ├── operatori.html
│   └── error.html
└── static/
    ├── style.css       # Foglio di stile Rubbini
    └── logo.png        # Logo Ortopedia Rubbini 1832
```

---

## 🚀 Avvio in locale (modalità sviluppo)

```bash
cd gestionale
pip install flask openpyxl
python app.py
```

L'applicazione si apre automaticamente sul browser all'indirizzo
`http://127.0.0.1:5000`.

---

## 💾 Funzionalità implementate

- **Anagrafica clienti**: inserimento, modifica, eliminazione, ricerca per
  cognome, nome, telefono, codice fiscale, città.
- **Storico rinnovi multipli** per ogni cliente con prodotto, tipo, classe di
  compressione, taglia, colore, quantità, prezzo, operatore e note.
- **Calcolo automatico scadenza +6 mesi** alla registrazione del rinnovo.
- **Dashboard** con:
  - Scadenze del giorno
  - Prossime scadenze (10 giorni)
  - Clienti con rinnovo scaduto
  - KPI: clienti totali, rinnovi, scadenze imminenti
- **Statistiche rinnovi**: grafico mensile (12 mesi), donut stato scadenze,
  rinnovi per operatore, top prodotti, top 10 clienti più fedeli, fatturato.
- **Gestione operatori**: aggiunta/disattivazione/eliminazione del personale,
  con **menu a tendina** disponibile in fase di registrazione di un rinnovo.
- **Report stampabile** del singolo cliente (HTML pronto per stampante o PDF).
- **Export Excel** completo di clienti e rinnovi (`.xlsx`).
- **Backup** del database con un click (download di `database.db`).

---

## 👤 Operatori (menu a tendina)

In `Gestione Operatori` (menu in alto) puoi aggiungere/disattivare gli
operatori. La lista degli operatori **attivi** appare automaticamente nel menu
a tendina nella sezione "Nuovo rinnovo" della scheda cliente.

Operatori inseriti di default: *Dott. Rubbini, Sig.ra Maria, Sig. Luca,
Sig.ra Anna* (eliminabili/modificabili).

---

## 📦 Backup

Cliccando su **Backup** nella barra in alto, viene scaricato il file
`backup_calze_YYYYMMDD_HHMMSS.db` (copia del database). In alternativa puoi
copiare manualmente il file `data/database.db`.

---

## 🏗️ Compilazione in file `.exe` (Windows)

Dalla cartella `gestionale/`:

```bash
pip install pyinstaller flask openpyxl
pyinstaller --onefile ^
    --name "GestionaleCalze" ^
    --icon static/logo.png ^
    --add-data "templates;templates" ^
    --add-data "static;static" ^
    app.py
```

Il file `dist/GestionaleCalze.exe` sarà autonomo. Al primo avvio creerà
automaticamente la cartella `data/` con `database.db` accanto all'eseguibile,
così il database resta persistente anche aggiornando l'EXE.

> Su Linux / macOS la sintassi è la stessa ma usando il separatore `:`
> al posto di `;` in `--add-data`.

---

## 🌐 Modalità preview Emergent

In questo ambiente Flask viene servito tramite un wrapper FastAPI
(`backend/server.py`) sotto il prefisso `/api/`. L'utente arriva al gestionale
attraverso l'URL pubblico del preview.

In locale (file `.exe`), invece, NON serve alcun wrapper: Flask risponde
direttamente su `http://127.0.0.1:5000` ed apre automaticamente il browser.

---

## 🗄️ Schema database

### Tabella `clienti`
`id, cognome, nome, codice_fiscale, data_nascita, telefono, email,
indirizzo, citta, cap, note, data_creazione`

### Tabella `rinnovi`
`id, cliente_id, data_rinnovo, data_scadenza, prodotto, tipo,
classe_compressione, taglia, colore, quantita, prezzo, operatore, note,
data_creazione`

### Tabella `operatori`
`id, nome, attivo`

---

## 🎨 Branding

Logo e colori basati sull'identità visiva *Ortopedia Rubbini 1832*:
rosso `#c8102e`, azzurro `#4ec6e7`, accento beige `#fdf9f3`.

*Dal 1832 facciamo solo ortopedia.*
