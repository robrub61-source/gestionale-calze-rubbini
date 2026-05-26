"""Script di seed dati demo (clienti + rinnovi) per il gestionale."""
import sys
import os
sys.path.insert(0, os.path.dirname(__file__))

import sqlite3
from datetime import date, timedelta
from app import DATABASE_PATH, init_db, aggiungi_mesi

init_db()

CLIENTI_DEMO = [
    ("Bianchi", "Maria", "BNCMRA50A41H501Z", "1950-01-01", "0532-123456", "maria.bianchi@email.it", "Via Roma 12", "Ferrara", "44121", "Cliente storico, classe K2"),
    ("Rossi", "Giuseppe", "RSSGPP45M12F257K", "1945-08-12", "0532-987654", None, "Via Mazzini 4", "Ferrara", "44121", "Allergia al lattice"),
    ("Verdi", "Anna", "VRDNNA62D45H501T", "1962-04-05", "335-1112233", "anna.v@gmail.com", "Corso Giovecca 88", "Ferrara", "44121", None),
    ("Neri", "Carlo", "NRECRL58S20H501P", "1958-11-20", "347-4445566", None, "Via Bologna 22", "Cento", "44042", "Doppia gamba"),
    ("Gialli", "Lucia", "GLLLCU70T55H501R", "1970-12-15", "339-7778899", None, "Via Garibaldi 7", "Ferrara", "44121", None),
    ("Esposito", "Antonio", "SPSNTN52E18F839L", "1952-05-18", "333-2223344", None, "Via Cassoli 10", "Bondeno", "44012", None),
    ("Romano", "Elena", "RMNLNE65H50H501C", "1965-06-10", "340-1112299", "elena.romano@libero.it", "Via Verdi 5", "Ferrara", "44121", "Preferisce colore beige"),
    ("Marini", "Paolo", "MRNPLA48P22H501N", "1948-09-22", "0532-555666", None, "Via Adda 18", "Ferrara", "44124", None),
    ("Conti", "Sofia", "CNTSFO72M65H501W", "1972-08-25", "346-9998877", None, "Via Po 33", "Comacchio", "44022", None),
    ("Ferrari", "Marco", "FRRMRC60B15H501Y", "1960-02-15", "335-6667788", "marco.ferrari@pec.it", "Via Spina 9", "Ferrara", "44121", "Rinnovo annuale"),
]

OPERATORI = ["Dott. Rubbini", "Sig.ra Maria", "Sig. Luca", "Sig.ra Anna"]
PRODOTTI = [
    ("Calza terapeutica Sigvaris", "Gambaletto", "K2 (23-32 mmHg)", "M", "Naturale", 1, 65.00),
    ("Monocollant Solidea", "Monocollant", "K1 (18-21 mmHg)", "L", "Nero", 1, 78.50),
    ("Collant Medi", "Collant", "K2 (23-32 mmHg)", "M", "Bronzo", 1, 95.00),
    ("Gambaletto Bauerfeind", "Gambaletto", "K3 (34-46 mmHg)", "L", "Nero", 2, 145.00),
    ("Calza preventiva", "Gambaletto", "Riposante", "S", "Beige", 1, 32.00),
    ("Bracciale linfatico", "Bracciale", "K2 (23-32 mmHg)", "M", "Beige", 1, 88.00),
]

def main():
    conn = sqlite3.connect(DATABASE_PATH)
    cur = conn.cursor()
    cur.execute("SELECT COUNT(*) FROM clienti")
    if cur.fetchone()[0] > 0:
        print("Database già popolato. Skip seed.")
        conn.close()
        return
    print("Inserimento clienti demo...")
    for c in CLIENTI_DEMO:
        cur.execute(
            """INSERT INTO clienti
               (cognome,nome,codice_fiscale,data_nascita,telefono,email,indirizzo,citta,cap,note)
               VALUES (?,?,?,?,?,?,?,?,?,?)""", c)

    # Per ogni cliente inserisco da 1 a 4 rinnovi con date sparse
    cur.execute("SELECT id FROM clienti")
    cliente_ids = [r[0] for r in cur.fetchall()]
    oggi = date.today()

    # 1 cliente con scadenza oggi
    # 2 clienti con scadenza nei prossimi 10 giorni
    # 2 clienti scaduti
    # altri attivi
    scadenze_target = {
        cliente_ids[0]: oggi.isoformat(),
        cliente_ids[1]: (oggi + timedelta(days=3)).isoformat(),
        cliente_ids[2]: (oggi + timedelta(days=7)).isoformat(),
        cliente_ids[3]: (oggi - timedelta(days=15)).isoformat(),
        cliente_ids[4]: (oggi - timedelta(days=60)).isoformat(),
    }

    import random
    random.seed(42)
    for cid in cliente_ids:
        # rinnovi storici (1-3 negli ultimi 2 anni)
        n_storici = random.randint(1, 3)
        for i in range(n_storici):
            mesi_indietro = (n_storici - i) * 6 + random.randint(0, 2)
            data_rin = (oggi - timedelta(days=mesi_indietro * 30)).isoformat()
            data_sca = aggiungi_mesi(data_rin)
            p = random.choice(PRODOTTI)
            op = random.choice(OPERATORI)
            cur.execute(
                """INSERT INTO rinnovi
                   (cliente_id,data_rinnovo,data_scadenza,prodotto,tipo,classe_compressione,taglia,colore,quantita,prezzo,operatore,note)
                   VALUES (?,?,?,?,?,?,?,?,?,?,?,?)""",
                (cid, data_rin, data_sca, p[0], p[1], p[2], p[3], p[4], p[5], p[6], op, None)
            )

        # ultimo rinnovo: se cliente è "target" forziamo la scadenza
        if cid in scadenze_target:
            data_sca = scadenze_target[cid]
            # ricavo data_rinnovo come scadenza - 6 mesi
            d_sca = date.fromisoformat(data_sca)
            data_rin = (d_sca - timedelta(days=180)).isoformat()
        else:
            # rinnovo recente, attivo
            mesi_fa = random.randint(0, 4)
            data_rin = (oggi - timedelta(days=mesi_fa * 30)).isoformat()
            data_sca = aggiungi_mesi(data_rin)
        p = random.choice(PRODOTTI)
        op = random.choice(OPERATORI)
        cur.execute(
            """INSERT INTO rinnovi
               (cliente_id,data_rinnovo,data_scadenza,prodotto,tipo,classe_compressione,taglia,colore,quantita,prezzo,operatore,note)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?)""",
            (cid, data_rin, data_sca, p[0], p[1], p[2], p[3], p[4], p[5], p[6], op, None)
        )

    conn.commit()
    cur.execute("SELECT COUNT(*) FROM clienti"); n_c = cur.fetchone()[0]
    cur.execute("SELECT COUNT(*) FROM rinnovi"); n_r = cur.fetchone()[0]
    print(f"Seed completato: {n_c} clienti, {n_r} rinnovi.")
    conn.close()


if __name__ == "__main__":
    main()
