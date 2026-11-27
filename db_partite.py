"""
Salvataggio delle partite su PostgreSQL hosted (Neon e simili).

La tabella `partite` è partizionata per anno su data_partita: ogni anno ha la
sua partizione fisica (partite_2026, partite_2027, ...), creata in automatico
alla prima riga di quell'anno, ma per le query resta un'unica tabella. Così lo
storico cresce un anno alla volta senza che una singola tabella diventi enorme,
mentre schema, backup e connessione restano uno solo.

Il salvataggio è agganciato a scrivi_archivio: a ogni aggiornamento
dell'archivio (app o script) le stesse righe vengono riscritte nel database con
un upsert su MatchID + data, quindi i richiami della giornata aggiornano i
risultati invece di duplicare le partite.

Configurazione: la stringa di connessione sta nella variabile d'ambiente
DATABASE_URL, ad esempio
    postgresql://utente:password@ep-xxx.eu-central-1.aws.neon.tech/neondb?sslmode=require

Senza DATABASE_URL il salvataggio è spento: il programma funziona esattamente
come prima e non prova nemmeno a connettersi.
"""

import os
import sys
from datetime import date, datetime

NOME_TABELLA = "partite"

# La stagione sportiva parte a luglio: una partita del 10/09/2026 è 2026/27,
# una del 15/05/2027 è ancora 2026/27.
MESE_INIZIO_STAGIONE = 7

COLONNE = (
    "match_id",
    "stagione",
    "data_partita",
    "ora_partita",
    "country",
    "league",
    "home",
    "away",
    "pos_home",
    "pos_away",
    "score_ht",
    "score_ft",
    "stato",
    "quota_1",
    "quota_x",
    "quota_2",
    "apertura_1",
    "apertura_x",
    "apertura_2",
)

DDL_TABELLA = f"""
CREATE TABLE IF NOT EXISTS {NOME_TABELLA} (
    match_id     text        NOT NULL,
    stagione     text        NOT NULL,
    data_partita date        NOT NULL,
    ora_partita  time,
    country      text,
    league       text,
    home         text,
    away         text,
    pos_home     integer,
    pos_away     integer,
    score_ht     text,
    score_ft     text,
    stato        text,
    -- Quote 1X2 del bookmaker scelto: attuali e di apertura
    quota_1      numeric(7,2),
    quota_x      numeric(7,2),
    quota_2      numeric(7,2),
    apertura_1   numeric(7,2),
    apertura_x   numeric(7,2),
    apertura_2   numeric(7,2),
    aggiornato   timestamptz NOT NULL DEFAULT now(),
    -- La chiave primaria deve contenere la colonna di partizionamento:
    -- MatchID + data identifica la partita anche fra stagioni diverse
    PRIMARY KEY (match_id, data_partita)
) PARTITION BY RANGE (data_partita);
"""

DDL_INDICE = (
    f"CREATE INDEX IF NOT EXISTS {NOME_TABELLA}_campionato_idx "
    f"ON {NOME_TABELLA} (country, league, data_partita);"
)

# Colonne aggiornate quando la partita esiste già: la data non cambia (fa parte
# della chiave), tutto il resto sì (orario, punteggi, stato, posizioni, quote).
AGGIORNABILI = (
    "stagione",
    "ora_partita",
    "country",
    "league",
    "home",
    "away",
    "pos_home",
    "pos_away",
    "score_ht",
    "score_ft",
    "stato",
    "quota_1",
    "quota_x",
    "quota_2",
    "apertura_1",
    "apertura_x",
    "apertura_2",
)

# Le quote mancano negli archivi vecchi e nelle partite senza bookmaker: un NULL
# in arrivo non deve cancellare il valore già salvato, quindi per queste colonne
# COALESCE tiene il nuovo solo quando c'è.
COLONNE_QUOTA = (
    "quota_1",
    "quota_x",
    "quota_2",
    "apertura_1",
    "apertura_x",
    "apertura_2",
)

# Aggiornamento dello schema per i database creati prima delle quote: ADD COLUMN
# IF NOT EXISTS è innocuo se la colonna c'è già, e su una tabella partizionata
# Postgres propaga la colonna a tutte le partizioni esistenti.
AGGIORNAMENTI = tuple(
    f"ALTER TABLE {NOME_TABELLA} ADD COLUMN IF NOT EXISTS {colonna} numeric(7,2)"
    for colonna in COLONNE_QUOTA
)

UPSERT = (
    f"INSERT INTO {NOME_TABELLA} ({', '.join(COLONNE)}, aggiornato) "
    f"VALUES ({', '.join(['%s'] * len(COLONNE))}, now()) "
    "ON CONFLICT (match_id, data_partita) DO UPDATE SET "
    + ", ".join(
        f"{colonna} = EXCLUDED.{colonna}"
        if colonna not in COLONNE_QUOTA
        else f"{colonna} = COALESCE(EXCLUDED.{colonna}, {NOME_TABELLA}.{colonna})"
        for colonna in AGGIORNABILI
    )
    + ", aggiornato = now()"
)

# Evita di ripetere lo stesso avviso a ogni estrazione della giornata
_avviso_mostrato = False


def url_database() -> str:
    """Stringa di connessione da DATABASE_URL (stringa vuota se non impostata)."""
    return os.environ.get("DATABASE_URL", "").strip()


def stagione(data_partita: date) -> str:
    """Stagione sportiva della data, nella forma '2026/27'."""
    inizio = (
        data_partita.year
        if data_partita.month >= MESE_INIZIO_STAGIONE
        else data_partita.year - 1
    )
    return f"{inizio}/{str(inizio + 1)[2:]}"


def _intero(valore):
    """Posizione in classifica: intero, oppure None se manca o non è un numero."""
    try:
        return int(str(valore).strip())
    except (TypeError, ValueError):
        return None


def _data(valore):
    """'27/11/2026' -> date; None se il campo è vuoto o malformato."""
    try:
        return datetime.strptime(str(valore).strip(), "%d/%m/%Y").date()
    except (TypeError, ValueError):
        return None


def _ora(valore):
    """'20:45' -> time; None se il campo è vuoto o malformato."""
    try:
        return datetime.strptime(str(valore).strip(), "%H:%M").time()
    except (TypeError, ValueError):
        return None


def _quota(valore):
    """'2.40' -> 2.4; None se la partita non ha quella quota."""
    testo = str(valore if valore is not None else "").replace(",", ".").strip()
    try:
        return round(float(testo), 2)
    except ValueError:
        return None


def _righe(partite):
    """Trasforma le partite dell'archivio nelle tuple da inserire."""
    righe = []
    for partita in partite or []:
        data_partita = _data(partita.get("Date"))
        match_id = str(partita.get("MatchID") or "").strip()
        # Senza data o senza ID non esiste chiave: la riga non è storicizzabile
        # (capita con partite non ancora programmate o righe di vecchie versioni)
        if not data_partita or not match_id:
            continue

        righe.append(
            (
                match_id,
                stagione(data_partita),
                data_partita,
                _ora(partita.get("Ora")),
                partita.get("Country"),
                partita.get("League"),
                partita.get("Home"),
                partita.get("Away"),
                _intero(partita.get("PosHome")),
                _intero(partita.get("PosAway")),
                partita.get("ScoreHT"),
                partita.get("ScoreFT"),
                partita.get("Status"),
                _quota(partita.get("Quota1")),
                _quota(partita.get("QuotaX")),
                _quota(partita.get("Quota2")),
                _quota(partita.get("Apertura1")),
                _quota(partita.get("AperturaX")),
                _quota(partita.get("Apertura2")),
            )
        )
    return righe


def ddl_partizione(anno: int) -> str:
    """Partizione dell'anno: copre dal 1° gennaio al 31 dicembre."""
    return (
        f"CREATE TABLE IF NOT EXISTS {NOME_TABELLA}_{anno} "
        f"PARTITION OF {NOME_TABELLA} "
        f"FOR VALUES FROM ('{anno}-01-01') TO ('{anno + 1}-01-01');"
    )


def assicura_schema(conn, anni=None):
    """
    Crea tabella, partizioni e indice se mancano.

    Le partizioni dell'anno corrente e di quelli presenti nelle righe vengono
    create qui: l'anno nuovo si aggiunge da solo alla prima estrazione di
    gennaio, senza interventi manuali.
    """
    anni = set(anni or ()) | {date.today().year}
    with conn.cursor() as cur:
        cur.execute(DDL_TABELLA)
        # Un comando per volta: psycopg non manda più istruzioni in un solo execute
        for istruzione in AGGIORNAMENTI:
            cur.execute(istruzione)
        for anno in sorted(anni):
            cur.execute(ddl_partizione(anno))
        cur.execute(DDL_INDICE)
    conn.commit()


def salva(partite, url=None):
    """
    Scrive le partite nel database e restituisce il numero di righe inviate.

    Le eccezioni risalgono al chiamante: la versione tollerante usata dal
    programma è salva_partite.
    """
    url = (url or url_database()).strip()
    if not url:
        return 0

    righe = _righe(partite)
    if not righe:
        return 0

    # Import locale: chi non usa il database non paga il costo del driver
    import psycopg

    with psycopg.connect(url, connect_timeout=10) as conn:
        assicura_schema(conn, anni={riga[2].year for riga in righe})
        with conn.cursor() as cur:
            cur.executemany(UPSERT, righe)
        conn.commit()

    return len(righe)


def salva_partite(partite, url=None):
    """
    Salva le partite senza mai bloccare l'estrazione.

    Un database irraggiungibile o lento non deve far perdere Excel, HTML e
    archivio: l'errore finisce nei log e il resto del programma prosegue.
    Restituisce il numero di righe scritte, oppure None se il salvataggio è
    disattivato o non è riuscito.
    """
    global _avviso_mostrato

    if not (url or url_database()).strip():
        return None

    try:
        return salva(partite, url)
    except Exception as errore:  # noqa: BLE001 - il DB non deve fermare l'estrazione
        print(f"[DB] salvataggio non riuscito: {errore}", file=sys.stderr, flush=True)
        return None


def riepilogo(conn):
    """(righe totali, data minima, data massima, elenco partizioni) della tabella."""
    with conn.cursor() as cur:
        cur.execute(
            f"SELECT count(*), min(data_partita), max(data_partita) FROM {NOME_TABELLA}"
        )
        totale, minima, massima = cur.fetchone()
        cur.execute(
            "SELECT c.relname, pg_get_expr(c.relpartbound, c.oid) "
            "FROM pg_class c JOIN pg_inherits i ON i.inhrelid = c.oid "
            f"WHERE i.inhparent = '{NOME_TABELLA}'::regclass "
            "ORDER BY c.relname"
        )
        partizioni = cur.fetchall()
    return totale, minima, massima, partizioni


def main(argv=None):
    """Crea/verifica lo schema: `python db_partite.py` (legge DATABASE_URL)."""
    argomenti = sys.argv[1:] if argv is None else argv
    url = url_database()
    if not url:
        print(
            "DATABASE_URL non impostata: impossibile creare lo schema.\n"
            "Esempio: set DATABASE_URL=postgresql://utente:password@host/db?sslmode=require"
        )
        return 1

    import psycopg

    with psycopg.connect(url, connect_timeout=10) as conn:
        assicura_schema(conn)
        totale, minima, massima, partizioni = riepilogo(conn)

    print(f"Tabella {NOME_TABELLA} pronta (partizionata per anno).")
    for nome, limite in partizioni:
        print(f"  {nome}: {limite}")
    print(f"Righe: {totale} (dal {minima} al {massima})")
    if "--svuota" in argomenti:
        print("Opzione --svuota non prevista: lo schema resta invariato.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
