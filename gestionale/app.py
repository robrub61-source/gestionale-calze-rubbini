"""
Gestionale Clienti Calze Terapeutiche - Ortopedia Rubbini
Versione 2 - Python + Flask + SQLite
"""
import os
import sys
import sqlite3
import io
from datetime import datetime, date, timedelta
from flask import (
    Flask, render_template, request, redirect, url_for,
    flash, g, send_file, jsonify, abort
)
from openpyxl import Workbook

# --------------------------------------------------------------------------
# Setup percorsi (compatibile sia con esecuzione diretta sia con PyInstaller)
# --------------------------------------------------------------------------
def resource_path(relative_path: str) -> str:
    """Restituisce il percorso assoluto delle risorse, compatibile con PyInstaller."""
    if hasattr(sys, "_MEIPASS"):
        return os.path.join(sys._MEIPASS, relative_path)
    return os.path.join(os.path.abspath(os.path.dirname(__file__)), relative_path)


BASE_DIR = os.path.abspath(os.path.dirname(__file__))
# In modalità PyInstaller il database va affiancato all'EXE (cartella di lavoro)
# per consentire la persistenza e il backup.
DATA_DIR = os.path.join(os.getcwd(), "data") if hasattr(sys, "_MEIPASS") else os.path.join(BASE_DIR, "data")
os.makedirs(DATA_DIR, exist_ok=True)
DATABASE_PATH = os.path.join(DATA_DIR, "database.db")

app = Flask(
    __name__,
    template_folder=resource_path("templates"),
    static_folder=resource_path("static"),
)
app.secret_key = "rubbini-ortopedia-1832-calze-v2"

# Elenco operatori predefinito (modificabile via menu Operatori)
DEFAULT_OPERATORI = ["Dott. Rubbini", "Sig.ra Maria", "Sig. Luca", "Sig.ra Anna"]
# Durata standard validità calze terapeutiche (mesi)
DURATA_RINNOVO_MESI = 6


# --------------------------------------------------------------------------
# Database helpers
# --------------------------------------------------------------------------
def get_db() -> sqlite3.Connection:
    db = getattr(g, "_database", None)
    if db is None:
        db = g._database = sqlite3.connect(DATABASE_PATH)
        db.row_factory = sqlite3.Row
        db.execute("PRAGMA foreign_keys = ON")
    return db


@app.teardown_appcontext
def close_connection(exception):
    db = getattr(g, "_database", None)
    if db is not None:
        db.close()


def init_db():
    conn = sqlite3.connect(DATABASE_PATH)
    cur = conn.cursor()
    cur.executescript(
        """
        CREATE TABLE IF NOT EXISTS clienti (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            cognome TEXT NOT NULL,
            nome TEXT NOT NULL,
            codice_fiscale TEXT,
            data_nascita TEXT,
            telefono TEXT,
            email TEXT,
            indirizzo TEXT,
            citta TEXT,
            cap TEXT,
            note TEXT,
            data_creazione TEXT NOT NULL DEFAULT (datetime('now','localtime'))
        );

        CREATE TABLE IF NOT EXISTS rinnovi (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            cliente_id INTEGER NOT NULL,
            data_rinnovo TEXT NOT NULL,
            data_scadenza TEXT NOT NULL,
            prodotto TEXT,
            tipo TEXT,
            classe_compressione TEXT,
            taglia TEXT,
            colore TEXT,
            quantita INTEGER DEFAULT 1,
            prezzo REAL DEFAULT 0,
            operatore TEXT,
            note TEXT,
            data_creazione TEXT NOT NULL DEFAULT (datetime('now','localtime')),
            FOREIGN KEY(cliente_id) REFERENCES clienti(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS operatori (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nome TEXT NOT NULL UNIQUE,
            attivo INTEGER NOT NULL DEFAULT 1
        );

        CREATE TABLE IF NOT EXISTS articoli (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nome TEXT NOT NULL UNIQUE,
            categoria TEXT,
            classe_compressione TEXT,
            prezzo_default REAL DEFAULT 0,
            note TEXT,
            attivo INTEGER NOT NULL DEFAULT 1,
            data_creazione TEXT NOT NULL DEFAULT (datetime('now','localtime'))
        );

        CREATE TABLE IF NOT EXISTS contatti (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            cliente_id INTEGER NOT NULL,
            data_contatto TEXT NOT NULL DEFAULT (datetime('now','localtime')),
            operatore TEXT,
            esito TEXT NOT NULL,
            richiamare_il TEXT,
            note TEXT,
            FOREIGN KEY(cliente_id) REFERENCES clienti(id) ON DELETE CASCADE
        );

        CREATE INDEX IF NOT EXISTS idx_rinnovi_cliente ON rinnovi(cliente_id);
        CREATE INDEX IF NOT EXISTS idx_rinnovi_scadenza ON rinnovi(data_scadenza);
        CREATE INDEX IF NOT EXISTS idx_clienti_cognome ON clienti(cognome);
        CREATE INDEX IF NOT EXISTS idx_contatti_cliente ON contatti(cliente_id);
        CREATE INDEX IF NOT EXISTS idx_contatti_data ON contatti(data_contatto);
        """
    )
    # Inserisce operatori di default se la tabella è vuota
    cur.execute("SELECT COUNT(*) FROM operatori")
    if cur.fetchone()[0] == 0:
        for nome in DEFAULT_OPERATORI:
            cur.execute("INSERT OR IGNORE INTO operatori(nome) VALUES (?)", (nome,))
    # Articoli di default
    cur.execute("SELECT COUNT(*) FROM articoli")
    if cur.fetchone()[0] == 0:
        articoli_default = [
            ("Sigvaris Cotton Gambaletto", "Gambaletto", "K2 (23-32 mmHg)", 65.00),
            ("Sigvaris Cotton Monocollant", "Monocollant", "K2 (23-32 mmHg)", 78.50),
            ("Sigvaris Cotton Collant", "Collant", "K2 (23-32 mmHg)", 95.00),
            ("Solidea Marilyn Collant", "Collant", "K1 (18-21 mmHg)", 72.00),
            ("Solidea Catherine Monocollant", "Monocollant", "K2 (23-32 mmHg)", 78.50),
            ("Medi Mediven Plus Gambaletto", "Gambaletto", "K2 (23-32 mmHg)", 85.00),
            ("Medi Mediven Forte Gambaletto", "Gambaletto", "K3 (34-46 mmHg)", 110.00),
            ("Bauerfeind VenoTrain Micro Gambaletto", "Gambaletto", "K2 (23-32 mmHg)", 95.00),
            ("Bauerfeind VenoTrain Soft Collant", "Collant", "K1 (18-21 mmHg)", 88.00),
            ("Calza preventiva (riposante)", "Gambaletto", "Riposante", 32.00),
            ("Bracciale linfatico Medi", "Bracciale", "K2 (23-32 mmHg)", 88.00),
            ("Manicotto compressivo Solidea", "Bracciale", "K1 (18-21 mmHg)", 65.00),
        ]
        for nome, cat, cls, prz in articoli_default:
            cur.execute(
                "INSERT OR IGNORE INTO articoli(nome,categoria,classe_compressione,prezzo_default) VALUES (?,?,?,?)",
                (nome, cat, cls, prz),
            )
    conn.commit()
    conn.close()


# --------------------------------------------------------------------------
# Utility
# --------------------------------------------------------------------------
def aggiungi_mesi(data_str: str, mesi: int = DURATA_RINNOVO_MESI) -> str:
    """Aggiunge N mesi a una data YYYY-MM-DD."""
    d = datetime.strptime(data_str, "%Y-%m-%d").date()
    anno = d.year + (d.month - 1 + mesi) // 12
    mese = (d.month - 1 + mesi) % 12 + 1
    giorno = min(d.day, [31, 29 if anno % 4 == 0 and (anno % 100 != 0 or anno % 400 == 0) else 28,
                         31, 30, 31, 30, 31, 31, 30, 31, 30, 31][mese - 1])
    return date(anno, mese, giorno).isoformat()


def parse_date(value: str):
    if not value:
        return None
    try:
        return datetime.strptime(value, "%Y-%m-%d").date()
    except ValueError:
        return None


def format_date_it(value):
    if not value:
        return ""
    if isinstance(value, str):
        d = parse_date(value)
        if not d:
            return value
    else:
        d = value
    return d.strftime("%d/%m/%Y")


def get_operatori_attivi():
    db = get_db()
    rows = db.execute("SELECT nome FROM operatori WHERE attivo=1 ORDER BY nome").fetchall()
    return [r["nome"] for r in rows]


def get_articoli_attivi():
    db = get_db()
    rows = db.execute(
        "SELECT * FROM articoli WHERE attivo=1 ORDER BY nome"
    ).fetchall()
    return rows


def get_ultimo_rinnovo(db, cliente_id):
    return db.execute(
        "SELECT * FROM rinnovi WHERE cliente_id=? ORDER BY data_scadenza DESC LIMIT 1",
        (cliente_id,),
    ).fetchone()


def stato_scadenza(data_scadenza: str) -> str:
    if not data_scadenza:
        return "nessuno"
    d = parse_date(data_scadenza)
    if not d:
        return "nessuno"
    oggi = date.today()
    if d < oggi:
        return "scaduto"
    if d == oggi:
        return "oggi"
    if (d - oggi).days <= 10:
        return "in_scadenza"
    return "attivo"


app.jinja_env.filters["date_it"] = format_date_it
app.jinja_env.filters["stato"] = stato_scadenza


@app.context_processor
def inject_globals():
    return {
        "app_name": "Gestionale Calze Terapeutiche",
        "app_version": "2.0",
        "azienda": "Ortopedia Rubbini",
        "oggi": date.today(),
    }


# --------------------------------------------------------------------------
# Rotte: Dashboard
# --------------------------------------------------------------------------
@app.route("/")
def dashboard():
    db = get_db()
    oggi = date.today().isoformat()
    limite_10gg = (date.today() + timedelta(days=10)).isoformat()

    # Per ogni cliente prendiamo solo l'ultimo rinnovo (data_scadenza max)
    base_query = """
        SELECT c.id AS cliente_id, c.cognome, c.nome, c.telefono, c.citta,
               r.id AS rinnovo_id, r.data_rinnovo, r.data_scadenza,
               r.prodotto, r.operatore
        FROM clienti c
        JOIN rinnovi r ON r.id = (
            SELECT id FROM rinnovi
            WHERE cliente_id = c.id
            ORDER BY data_scadenza DESC LIMIT 1
        )
    """

    scadenze_oggi = db.execute(
        base_query + " WHERE r.data_scadenza = ? ORDER BY c.cognome", (oggi,)
    ).fetchall()
    prossime_scadenze = db.execute(
        base_query + " WHERE r.data_scadenza > ? AND r.data_scadenza <= ? ORDER BY r.data_scadenza",
        (oggi, limite_10gg),
    ).fetchall()
    scaduti = db.execute(
        base_query + " WHERE r.data_scadenza < ? ORDER BY r.data_scadenza DESC", (oggi,)
    ).fetchall()

    tot_clienti = db.execute("SELECT COUNT(*) AS c FROM clienti").fetchone()["c"]
    tot_rinnovi = db.execute("SELECT COUNT(*) AS c FROM rinnovi").fetchone()["c"]

    return render_template(
        "dashboard.html",
        scadenze_oggi=scadenze_oggi,
        prossime_scadenze=prossime_scadenze,
        scaduti=scaduti,
        tot_clienti=tot_clienti,
        tot_rinnovi=tot_rinnovi,
    )


# --------------------------------------------------------------------------
# Rotte: Clienti
# --------------------------------------------------------------------------
@app.route("/clienti")
def clienti_list():
    db = get_db()
    q = request.args.get("q", "").strip()
    sql = """
        SELECT c.*, r.data_scadenza AS prossima_scadenza, r.data_rinnovo AS ultimo_rinnovo
        FROM clienti c
        LEFT JOIN rinnovi r ON r.id = (
            SELECT id FROM rinnovi WHERE cliente_id = c.id
            ORDER BY data_scadenza DESC LIMIT 1
        )
    """
    params = ()
    if q:
        sql += """ WHERE c.cognome LIKE ? OR c.nome LIKE ?
                   OR c.telefono LIKE ? OR c.codice_fiscale LIKE ?
                   OR c.citta LIKE ?"""
        like = f"%{q}%"
        params = (like, like, like, like, like)
    sql += " ORDER BY c.cognome, c.nome"
    clienti = db.execute(sql, params).fetchall()
    return render_template("clienti_list.html", clienti=clienti, q=q)


@app.route("/clienti/nuovo", methods=["GET", "POST"])
def cliente_nuovo():
    if request.method == "POST":
        f = request.form
        db = get_db()
        cur = db.execute(
            """INSERT INTO clienti
               (cognome, nome, codice_fiscale, data_nascita, telefono, email,
                indirizzo, citta, cap, note)
               VALUES (?,?,?,?,?,?,?,?,?,?)""",
            (
                f.get("cognome", "").strip(),
                f.get("nome", "").strip(),
                f.get("codice_fiscale", "").strip().upper() or None,
                f.get("data_nascita") or None,
                f.get("telefono", "").strip() or None,
                f.get("email", "").strip() or None,
                f.get("indirizzo", "").strip() or None,
                f.get("citta", "").strip() or None,
                f.get("cap", "").strip() or None,
                f.get("note", "").strip() or None,
            ),
        )
        db.commit()
        flash("Cliente inserito correttamente.", "success")
        return redirect(url_for("cliente_dettaglio", cliente_id=cur.lastrowid))
    return render_template("cliente_form.html", cliente=None)


@app.route("/clienti/<int:cliente_id>")
def cliente_dettaglio(cliente_id):
    db = get_db()
    cliente = db.execute("SELECT * FROM clienti WHERE id=?", (cliente_id,)).fetchone()
    if not cliente:
        abort(404)
    rinnovi = db.execute(
        "SELECT * FROM rinnovi WHERE cliente_id=? ORDER BY data_rinnovo DESC, id DESC",
        (cliente_id,),
    ).fetchall()
    ultimo = rinnovi[0] if rinnovi else None
    contatti = db.execute(
        "SELECT * FROM contatti WHERE cliente_id=? ORDER BY data_contatto DESC, id DESC",
        (cliente_id,),
    ).fetchall()
    return render_template(
        "cliente_dettaglio.html",
        cliente=cliente,
        rinnovi=rinnovi,
        ultimo=ultimo,
        contatti=contatti,
        operatori=get_operatori_attivi(),
        articoli=get_articoli_attivi(),
        suggerimento_rinnovo=aggiungi_mesi(date.today().isoformat()),
    )


@app.route("/clienti/<int:cliente_id>/modifica", methods=["GET", "POST"])
def cliente_modifica(cliente_id):
    db = get_db()
    cliente = db.execute("SELECT * FROM clienti WHERE id=?", (cliente_id,)).fetchone()
    if not cliente:
        abort(404)
    if request.method == "POST":
        f = request.form
        db.execute(
            """UPDATE clienti SET cognome=?, nome=?, codice_fiscale=?, data_nascita=?,
                    telefono=?, email=?, indirizzo=?, citta=?, cap=?, note=?
               WHERE id=?""",
            (
                f.get("cognome", "").strip(),
                f.get("nome", "").strip(),
                f.get("codice_fiscale", "").strip().upper() or None,
                f.get("data_nascita") or None,
                f.get("telefono", "").strip() or None,
                f.get("email", "").strip() or None,
                f.get("indirizzo", "").strip() or None,
                f.get("citta", "").strip() or None,
                f.get("cap", "").strip() or None,
                f.get("note", "").strip() or None,
                cliente_id,
            ),
        )
        db.commit()
        flash("Cliente aggiornato.", "success")
        return redirect(url_for("cliente_dettaglio", cliente_id=cliente_id))
    return render_template("cliente_form.html", cliente=cliente)


@app.route("/clienti/<int:cliente_id>/elimina", methods=["POST"])
def cliente_elimina(cliente_id):
    db = get_db()
    db.execute("DELETE FROM clienti WHERE id=?", (cliente_id,))
    db.commit()
    flash("Cliente eliminato.", "warning")
    return redirect(url_for("clienti_list"))


# --------------------------------------------------------------------------
# Rotte: Rinnovi
# --------------------------------------------------------------------------
@app.route("/clienti/<int:cliente_id>/rinnovi/nuovo", methods=["POST"])
def rinnovo_nuovo(cliente_id):
    db = get_db()
    cliente = db.execute("SELECT id FROM clienti WHERE id=?", (cliente_id,)).fetchone()
    if not cliente:
        abort(404)
    f = request.form
    data_rinnovo = f.get("data_rinnovo") or date.today().isoformat()
    data_scadenza = f.get("data_scadenza") or aggiungi_mesi(data_rinnovo)
    db.execute(
        """INSERT INTO rinnovi
           (cliente_id, data_rinnovo, data_scadenza, prodotto, tipo,
            classe_compressione, taglia, colore, quantita, prezzo, operatore, note)
           VALUES (?,?,?,?,?,?,?,?,?,?,?,?)""",
        (
            cliente_id,
            data_rinnovo,
            data_scadenza,
            f.get("prodotto", "").strip() or None,
            f.get("tipo", "").strip() or None,
            f.get("classe_compressione", "").strip() or None,
            f.get("taglia", "").strip() or None,
            f.get("colore", "").strip() or None,
            int(f.get("quantita") or 1),
            float(f.get("prezzo") or 0),
            f.get("operatore", "").strip() or None,
            f.get("note", "").strip() or None,
        ),
    )
    db.commit()
    flash("Rinnovo registrato. Prossima scadenza: " + format_date_it(data_scadenza), "success")
    return redirect(url_for("cliente_dettaglio", cliente_id=cliente_id))


@app.route("/rinnovi/<int:rinnovo_id>/elimina", methods=["POST"])
def rinnovo_elimina(rinnovo_id):
    db = get_db()
    row = db.execute("SELECT cliente_id FROM rinnovi WHERE id=?", (rinnovo_id,)).fetchone()
    if not row:
        abort(404)
    db.execute("DELETE FROM rinnovi WHERE id=?", (rinnovo_id,))
    db.commit()
    flash("Rinnovo eliminato.", "warning")
    return redirect(url_for("cliente_dettaglio", cliente_id=row["cliente_id"]))


# --------------------------------------------------------------------------
# Rotte: Report stampabile
# --------------------------------------------------------------------------
@app.route("/clienti/<int:cliente_id>/report")
def cliente_report(cliente_id):
    db = get_db()
    cliente = db.execute("SELECT * FROM clienti WHERE id=?", (cliente_id,)).fetchone()
    if not cliente:
        abort(404)
    rinnovi = db.execute(
        "SELECT * FROM rinnovi WHERE cliente_id=? ORDER BY data_rinnovo DESC",
        (cliente_id,),
    ).fetchall()
    return render_template("report_cliente.html", cliente=cliente, rinnovi=rinnovi)


# --------------------------------------------------------------------------
# Rotte: Statistiche
# --------------------------------------------------------------------------
@app.route("/statistiche")
def statistiche():
    db = get_db()
    tot_clienti = db.execute("SELECT COUNT(*) AS c FROM clienti").fetchone()["c"]
    tot_rinnovi = db.execute("SELECT COUNT(*) AS c FROM rinnovi").fetchone()["c"]
    valore_totale = db.execute("SELECT COALESCE(SUM(prezzo*quantita),0) AS v FROM rinnovi").fetchone()["v"]

    # Rinnovi per mese ultimi 12 mesi
    oggi = date.today()
    mesi = []
    for i in range(11, -1, -1):
        anno = oggi.year
        mese = oggi.month - i
        while mese <= 0:
            mese += 12
            anno -= 1
        mesi.append((anno, mese))
    rinnovi_per_mese = []
    for anno, mese in mesi:
        chiave = f"{anno:04d}-{mese:02d}"
        row = db.execute(
            "SELECT COUNT(*) AS c, COALESCE(SUM(prezzo*quantita),0) AS v "
            "FROM rinnovi WHERE substr(data_rinnovo,1,7)=?",
            (chiave,),
        ).fetchone()
        rinnovi_per_mese.append({
            "label": f"{mese:02d}/{anno}",
            "count": row["c"],
            "valore": row["v"],
        })

    # Rinnovi per operatore
    per_operatore = db.execute(
        """SELECT COALESCE(operatore,'Non specificato') AS operatore,
                  COUNT(*) AS c, COALESCE(SUM(prezzo*quantita),0) AS v
           FROM rinnovi GROUP BY operatore ORDER BY c DESC"""
    ).fetchall()

    # Rinnovi per prodotto
    per_prodotto = db.execute(
        """SELECT COALESCE(prodotto,'Non specificato') AS prodotto,
                  COUNT(*) AS c
           FROM rinnovi GROUP BY prodotto ORDER BY c DESC LIMIT 10"""
    ).fetchall()

    # Status scadenze
    oggi_iso = oggi.isoformat()
    limite = (oggi + timedelta(days=10)).isoformat()
    sql_status = """
        SELECT
          SUM(CASE WHEN r.data_scadenza < ? THEN 1 ELSE 0 END) AS scaduti,
          SUM(CASE WHEN r.data_scadenza = ? THEN 1 ELSE 0 END) AS oggi,
          SUM(CASE WHEN r.data_scadenza > ? AND r.data_scadenza <= ? THEN 1 ELSE 0 END) AS prossimi,
          SUM(CASE WHEN r.data_scadenza > ? THEN 1 ELSE 0 END) AS attivi
        FROM clienti c
        JOIN rinnovi r ON r.id = (
            SELECT id FROM rinnovi WHERE cliente_id=c.id ORDER BY data_scadenza DESC LIMIT 1
        )
    """
    stato = db.execute(sql_status, (oggi_iso, oggi_iso, oggi_iso, limite, limite)).fetchone()
    stato_dict = {k: (stato[k] or 0) for k in stato.keys()}

    # Top clienti per numero di rinnovi
    top_clienti = db.execute(
        """SELECT c.id, c.cognome, c.nome, COUNT(r.id) AS num_rinnovi,
                  COALESCE(SUM(r.prezzo*r.quantita),0) AS valore
           FROM clienti c JOIN rinnovi r ON r.cliente_id=c.id
           GROUP BY c.id ORDER BY num_rinnovi DESC, valore DESC LIMIT 10"""
    ).fetchall()

    return render_template(
        "statistiche.html",
        tot_clienti=tot_clienti,
        tot_rinnovi=tot_rinnovi,
        valore_totale=valore_totale,
        rinnovi_per_mese=rinnovi_per_mese,
        per_operatore=per_operatore,
        per_prodotto=per_prodotto,
        stato=stato_dict,
        top_clienti=top_clienti,
    )


# --------------------------------------------------------------------------
# Rotte: Operatori
# --------------------------------------------------------------------------
@app.route("/operatori", methods=["GET", "POST"])
def operatori():
    db = get_db()
    if request.method == "POST":
        nome = request.form.get("nome", "").strip()
        if nome:
            try:
                db.execute("INSERT INTO operatori(nome) VALUES (?)", (nome,))
                db.commit()
                flash(f"Operatore '{nome}' aggiunto.", "success")
            except sqlite3.IntegrityError:
                flash("Operatore già presente.", "warning")
        return redirect(url_for("operatori"))
    lista = db.execute("SELECT * FROM operatori ORDER BY attivo DESC, nome").fetchall()
    return render_template("operatori.html", operatori=lista)


@app.route("/operatori/<int:op_id>/toggle", methods=["POST"])
def operatore_toggle(op_id):
    db = get_db()
    row = db.execute("SELECT attivo FROM operatori WHERE id=?", (op_id,)).fetchone()
    if not row:
        abort(404)
    db.execute("UPDATE operatori SET attivo=? WHERE id=?", (0 if row["attivo"] else 1, op_id))
    db.commit()
    return redirect(url_for("operatori"))


@app.route("/operatori/<int:op_id>/elimina", methods=["POST"])
def operatore_elimina(op_id):
    db = get_db()
    db.execute("DELETE FROM operatori WHERE id=?", (op_id,))
    db.commit()
    flash("Operatore eliminato.", "warning")
    return redirect(url_for("operatori"))


# --------------------------------------------------------------------------
# Rotte: Articoli (anagrafica modelli calze)
# --------------------------------------------------------------------------
@app.route("/articoli", methods=["GET", "POST"])
def articoli():
    db = get_db()
    if request.method == "POST":
        f = request.form
        nome = f.get("nome", "").strip()
        if not nome:
            flash("Il nome dell'articolo è obbligatorio.", "danger")
            return redirect(url_for("articoli"))
        try:
            db.execute(
                """INSERT INTO articoli(nome,categoria,classe_compressione,prezzo_default,note)
                   VALUES (?,?,?,?,?)""",
                (
                    nome,
                    f.get("categoria", "").strip() or None,
                    f.get("classe_compressione", "").strip() or None,
                    float(f.get("prezzo_default") or 0),
                    f.get("note", "").strip() or None,
                ),
            )
            db.commit()
            flash(f"Articolo '{nome}' aggiunto.", "success")
        except sqlite3.IntegrityError:
            flash(f"L'articolo '{nome}' esiste già.", "warning")
        return redirect(url_for("articoli"))
    lista = db.execute(
        "SELECT * FROM articoli ORDER BY attivo DESC, categoria, nome"
    ).fetchall()
    return render_template("articoli.html", articoli=lista)


@app.route("/articoli/<int:art_id>/modifica", methods=["GET", "POST"])
def articolo_modifica(art_id):
    db = get_db()
    art = db.execute("SELECT * FROM articoli WHERE id=?", (art_id,)).fetchone()
    if not art:
        abort(404)
    if request.method == "POST":
        f = request.form
        try:
            db.execute(
                """UPDATE articoli SET nome=?, categoria=?, classe_compressione=?,
                                       prezzo_default=?, note=? WHERE id=?""",
                (
                    f.get("nome", "").strip(),
                    f.get("categoria", "").strip() or None,
                    f.get("classe_compressione", "").strip() or None,
                    float(f.get("prezzo_default") or 0),
                    f.get("note", "").strip() or None,
                    art_id,
                ),
            )
            db.commit()
            flash("Articolo aggiornato.", "success")
            return redirect(url_for("articoli"))
        except sqlite3.IntegrityError:
            flash("Nome articolo già esistente.", "danger")
    return render_template("articolo_form.html", articolo=art)


@app.route("/articoli/<int:art_id>/toggle", methods=["POST"])
def articolo_toggle(art_id):
    db = get_db()
    row = db.execute("SELECT attivo FROM articoli WHERE id=?", (art_id,)).fetchone()
    if not row:
        abort(404)
    db.execute("UPDATE articoli SET attivo=? WHERE id=?", (0 if row["attivo"] else 1, art_id))
    db.commit()
    return redirect(url_for("articoli"))


@app.route("/articoli/<int:art_id>/elimina", methods=["POST"])
def articolo_elimina(art_id):
    db = get_db()
    db.execute("DELETE FROM articoli WHERE id=?", (art_id,))
    db.commit()
    flash("Articolo eliminato.", "warning")
    return redirect(url_for("articoli"))


@app.route("/articoli.json")
def articoli_json():
    """Endpoint usato dal form rinnovi per auto-fill classe/prezzo."""
    db = get_db()
    rows = db.execute(
        "SELECT id, nome, categoria, classe_compressione, prezzo_default "
        "FROM articoli WHERE attivo=1 ORDER BY nome"
    ).fetchall()
    return jsonify([dict(r) for r in rows])


# --------------------------------------------------------------------------
# Rotte: Promemoria scadenze e contatti
# --------------------------------------------------------------------------
@app.route("/promemoria")
def promemoria():
    db = get_db()
    oggi = date.today()
    filtro = request.args.get("filtro", "tutti")  # tutti|oggi|prossimi|scaduti

    base_query = """
        SELECT c.id AS cliente_id, c.cognome, c.nome, c.telefono, c.email, c.citta,
               r.data_rinnovo, r.data_scadenza, r.prodotto, r.operatore AS operatore_rinnovo,
               (SELECT data_contatto FROM contatti WHERE cliente_id=c.id ORDER BY data_contatto DESC LIMIT 1) AS ultimo_contatto,
               (SELECT esito FROM contatti WHERE cliente_id=c.id ORDER BY data_contatto DESC LIMIT 1) AS ultimo_esito,
               (SELECT richiamare_il FROM contatti WHERE cliente_id=c.id ORDER BY data_contatto DESC LIMIT 1) AS richiamare_il
        FROM clienti c
        JOIN rinnovi r ON r.id = (
            SELECT id FROM rinnovi WHERE cliente_id=c.id
            ORDER BY data_scadenza DESC LIMIT 1
        )
    """
    oggi_iso = oggi.isoformat()
    limite_10gg = (oggi + timedelta(days=10)).isoformat()

    if filtro == "oggi":
        rows = db.execute(base_query + " WHERE r.data_scadenza = ? ORDER BY c.cognome", (oggi_iso,)).fetchall()
    elif filtro == "prossimi":
        rows = db.execute(
            base_query + " WHERE r.data_scadenza > ? AND r.data_scadenza <= ? ORDER BY r.data_scadenza",
            (oggi_iso, limite_10gg),
        ).fetchall()
    elif filtro == "scaduti":
        rows = db.execute(
            base_query + " WHERE r.data_scadenza < ? ORDER BY r.data_scadenza DESC", (oggi_iso,)
        ).fetchall()
    else:  # tutti = scaduti + oggi + prossimi 30 giorni (da contattare)
        limite_30gg = (oggi + timedelta(days=30)).isoformat()
        rows = db.execute(
            base_query + " WHERE r.data_scadenza <= ? ORDER BY r.data_scadenza", (limite_30gg,)
        ).fetchall()

    # Conteggi per le tab
    counters = {
        "oggi": db.execute(
            "SELECT COUNT(*) AS c FROM clienti c JOIN rinnovi r ON r.id=(SELECT id FROM rinnovi WHERE cliente_id=c.id ORDER BY data_scadenza DESC LIMIT 1) WHERE r.data_scadenza=?",
            (oggi_iso,),
        ).fetchone()["c"],
        "prossimi": db.execute(
            "SELECT COUNT(*) AS c FROM clienti c JOIN rinnovi r ON r.id=(SELECT id FROM rinnovi WHERE cliente_id=c.id ORDER BY data_scadenza DESC LIMIT 1) WHERE r.data_scadenza>? AND r.data_scadenza<=?",
            (oggi_iso, limite_10gg),
        ).fetchone()["c"],
        "scaduti": db.execute(
            "SELECT COUNT(*) AS c FROM clienti c JOIN rinnovi r ON r.id=(SELECT id FROM rinnovi WHERE cliente_id=c.id ORDER BY data_scadenza DESC LIMIT 1) WHERE r.data_scadenza<?",
            (oggi_iso,),
        ).fetchone()["c"],
    }
    # Statistiche contatti ultimi 30 giorni
    da_30gg = (oggi - timedelta(days=30)).isoformat()
    contatti_stat = db.execute(
        """SELECT esito, COUNT(*) AS c FROM contatti
           WHERE data_contatto >= ? GROUP BY esito ORDER BY c DESC""",
        (da_30gg,),
    ).fetchall()

    return render_template(
        "promemoria.html",
        rows=rows,
        filtro=filtro,
        counters=counters,
        operatori=get_operatori_attivi(),
        contatti_stat=contatti_stat,
        oggi=oggi,
    )


@app.route("/clienti/<int:cliente_id>/contatti/nuovo", methods=["POST"])
def contatto_nuovo(cliente_id):
    db = get_db()
    if not db.execute("SELECT id FROM clienti WHERE id=?", (cliente_id,)).fetchone():
        abort(404)
    f = request.form
    esito = f.get("esito", "").strip()
    if not esito:
        flash("Indica l'esito del contatto.", "danger")
        return redirect(request.referrer or url_for("promemoria"))
    db.execute(
        """INSERT INTO contatti(cliente_id, operatore, esito, richiamare_il, note)
           VALUES (?,?,?,?,?)""",
        (
            cliente_id,
            f.get("operatore", "").strip() or None,
            esito,
            f.get("richiamare_il") or None,
            f.get("note", "").strip() or None,
        ),
    )
    db.commit()
    flash(f"Contatto registrato: {esito}.", "success")
    return redirect(request.referrer or url_for("promemoria"))


@app.route("/contatti/<int:contatto_id>/elimina", methods=["POST"])
def contatto_elimina(contatto_id):
    db = get_db()
    row = db.execute("SELECT cliente_id FROM contatti WHERE id=?", (contatto_id,)).fetchone()
    if not row:
        abort(404)
    db.execute("DELETE FROM contatti WHERE id=?", (contatto_id,))
    db.commit()
    flash("Contatto eliminato.", "warning")
    return redirect(request.referrer or url_for("cliente_dettaglio", cliente_id=row["cliente_id"]))


# --------------------------------------------------------------------------
# Rotte: Backup ed Export
# --------------------------------------------------------------------------
@app.route("/backup")
def backup():
    if not os.path.exists(DATABASE_PATH):
        flash("Database non trovato.", "danger")
        return redirect(url_for("dashboard"))
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return send_file(
        DATABASE_PATH,
        as_attachment=True,
        download_name=f"backup_calze_{timestamp}.db",
        mimetype="application/octet-stream",
    )


@app.route("/export/excel")
def export_excel():
    db = get_db()
    wb = Workbook()
    ws1 = wb.active
    ws1.title = "Clienti"
    ws1.append(["ID", "Cognome", "Nome", "C.F.", "Data Nascita", "Telefono",
                "Email", "Indirizzo", "Città", "CAP", "Note", "Data Creazione"])
    for r in db.execute("SELECT * FROM clienti ORDER BY cognome, nome"):
        ws1.append([r["id"], r["cognome"], r["nome"], r["codice_fiscale"],
                    r["data_nascita"], r["telefono"], r["email"], r["indirizzo"],
                    r["citta"], r["cap"], r["note"], r["data_creazione"]])

    ws2 = wb.create_sheet("Rinnovi")
    ws2.append(["ID", "Cliente", "Data Rinnovo", "Data Scadenza", "Prodotto",
                "Tipo", "Classe", "Taglia", "Colore", "Q.tà", "Prezzo",
                "Operatore", "Note"])
    for r in db.execute(
        """SELECT r.*, c.cognome||' '||c.nome AS cliente
           FROM rinnovi r JOIN clienti c ON c.id=r.cliente_id
           ORDER BY r.data_rinnovo DESC"""
    ):
        ws2.append([r["id"], r["cliente"], r["data_rinnovo"], r["data_scadenza"],
                    r["prodotto"], r["tipo"], r["classe_compressione"],
                    r["taglia"], r["colore"], r["quantita"], r["prezzo"],
                    r["operatore"], r["note"]])

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return send_file(
        buf,
        as_attachment=True,
        download_name=f"export_calze_{timestamp}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


# --------------------------------------------------------------------------
# Error handlers
# --------------------------------------------------------------------------
@app.errorhandler(404)
def not_found(e):
    return render_template("error.html", code=404, msg="Pagina non trovata"), 404


# --------------------------------------------------------------------------
# Avvio
# --------------------------------------------------------------------------
# Inizializza il database al primo avvio (anche sotto WSGI)
init_db()


def main():
    """Avvio standalone (uso come .exe / sviluppo locale)."""
    import webbrowser
    import threading

    port = int(os.environ.get("PORT", 5000))
    url = f"http://127.0.0.1:{port}"

    def open_browser():
        webbrowser.open(url)

    if not os.environ.get("WERKZEUG_RUN_MAIN"):
        threading.Timer(1.0, open_browser).start()

    app.run(host="127.0.0.1", port=port, debug=False)


if __name__ == "__main__":
    main()
