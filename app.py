
from concurrent.futures import ThreadPoolExecutor, as_completed
from functools import wraps
from pathlib import Path
import base64
import hmac
import os
import threading

from flask import Flask, jsonify, render_template, request, send_file
import pandas as pd

from metodo_3draws import analizza as analizza_3draws
from flashscore_core import (
    OUTPUT_DIR,
    TEMA_APP,
    ULTIMI_INCONTRI,
    aggiungi_posizioni,
    aggiungi_quote,
    azzera_cache_storico,
    azzera_statistiche,
    carica_archivio,
    estrai_partite,
    fetch_data,
    get_ultimi_6_incontri,
    nome_output,
    ordina_per_orario,
    percorso_archivio,
    scrivi_archivio,
    scrivi_excel,
    statistiche,
    unisci_feed,
    url_feed_giorno,
)

app = Flask(__name__)

# ---------------------------------------------------------------------------
# Accesso protetto
# ---------------------------------------------------------------------------
# Con l'app su un indirizzo pubblico chiunque abbia il link potrebbe far partire
# un'estrazione o scaricare l'Excel: se APP_PASSWORD è impostata, /api/run e
# /download chiedono una password condivisa (HTTP Basic, l'utente non conta).
# Il browser la chiede una volta e la riusa; senza APP_PASSWORD non cambia nulla,
# così l'uso locale e l'EXE restano come prima.
PASSWORD_ACCESSO = os.environ.get("APP_PASSWORD", "")

if not PASSWORD_ACCESSO:
    print(
        "[ACCESSO] APP_PASSWORD non impostata: /api/run e /download sono aperti.",
        flush=True,
    )


def richiede_password(vista):
    """Esegue la vista solo se arriva la password condivisa."""

    @wraps(vista)
    def wrapper(*args, **kwargs):
        if not PASSWORD_ACCESSO:
            return vista(*args, **kwargs)

        password = ""
        intestazione = request.headers.get("Authorization", "")
        if intestazione.startswith("Basic "):
            try:
                # Nel Basic arriva "utente:password" codificato in base64
                credenziali = base64.b64decode(intestazione[6:]).decode("utf-8")
            except (ValueError, UnicodeDecodeError):
                credenziali = ""
            if ":" in credenziali:
                password = credenziali.split(":", 1)[1]
        else:
            # Alternativa per curl e script: stessa password in un header
            password = request.headers.get("X-Access-Token", "")

        # compare_digest confronta in tempo costante: il tempo di risposta non
        # rivela quanti caratteri erano giusti
        if password and hmac.compare_digest(
            password.encode(), PASSWORD_ACCESSO.encode()
        ):
            return vista(*args, **kwargs)

        risposta = jsonify({"success": False, "error": "Accesso richiesto."})
        # WWW-Authenticate fa comparire la richiesta di credenziali del browser
        risposta.headers["WWW-Authenticate"] = (
            'Basic realm="Estrazione Flashscore", charset="UTF-8"'
        )
        return risposta, 401

    return wrapper


# Lucchetto per le estrazioni: ne consente una sola alla volta.
# Due run in parallelo consumerebbero la rete due volte e, senza questo blocco,
# la seconda rischierebbe di leggere dati a metà scrittura da parte della prima.
ESTRAZIONE_LOCK = threading.Lock()

# Whitelist dei campionati consentiti
# Vengono riportati su Excel e HTML SOLO i campionati elencati qui.
ALLOWED_LEAGUES = {
    "ITALY": [
        "Serie A",
        "Serie B",
        "Serie C - Group A",
        "Serie C - Group B",
        "Serie C - Group C",
    ],
    "ENGLAND": [
        "Premier League",
        "Championship",
        "League One",
        "League Two",
        "National League",
        "National League North",
        "National League South",
    ],
    "GERMANY": ["Bundesliga", "2. Bundesliga", "3. Liga"],
    "SPAIN": ["LaLiga", "LaLiga2"],
    "FRANCE": ["Ligue 1", "Ligue 2", "Ligue 3"],
    "NETHERLANDS": ["Eredivisie", "Eerste Divisie", "Tweede Divisie"],
    "PORTUGAL": ["Liga Portugal", "Liga Portugal 2"],
    "TURKEY": ["Super Lig", "1. Lig"],
}

ALLOWED_SET = {
    (c.upper(), l.upper())
    for c, leagues in ALLOWED_LEAGUES.items()
    for l in leagues
}


def aggiungi_ciclo_ultimi_6(df: pd.DataFrame, timezone_offset: int = 1) -> pd.DataFrame:
    """
    Popola in parallelo Ciclo6_Home e Ciclo6_Away con gli ultimi ULTIMI_INCONTRI
    risultati (in casa e fuori casa) delle due squadre, per ogni incontro del
    DataFrame, più i Dettagli6_Home/Dettagli6_Away usati dai tooltip dei badge
    (risultato, squadre e data di ogni incontro). Il download di ogni storico è
    indipendente, quindi uso un pool di thread per non aspettare le partite una
    alla volta.
    """
    if df.empty:
        return df

    with ThreadPoolExecutor(max_workers=8) as executor:
        # Associo ogni richiesta all'indice della riga: così ogni risultato
        # torna sulla partita giusta anche se arriva fuori ordine
        futures = {
            executor.submit(
                get_ultimi_6_incontri,
                row["MatchID"],
                row["Home"],
                row["Away"],
                timezone_offset,
            ): idx
            for idx, row in df.iterrows()
        }
        risultati = {futures[f]: f.result() for f in as_completed(futures)}

    df = df.copy()
    df["Ciclo6_Home"] = [risultati[i][0] for i in df.index]
    df["Ciclo6_Away"] = [risultati[i][1] for i in df.index]
    df["Dettagli6_Home"] = [risultati[i][2] for i in df.index]
    df["Dettagli6_Away"] = [risultati[i][3] for i in df.index]
    return df


def filtra_whitelist(df: pd.DataFrame):
    """
    Tiene solo i campionati di ALLOWED_LEAGUES e restituisce (df filtrato, scartati).

    Gli 'scartati' sono le competizioni di un paese della whitelist il cui nome
    però non è elencato: è il caso tipico del campionato rinominato (es.
    "LaLiga2" -> "LaLiga 2"), che altrimenti scomparirebbe senza lasciare traccia.
    Le nazioni fuori perimetro non vengono segnalate: sono escluse per scelta.
    """
    if df.empty or "Country" not in df.columns or "League" not in df.columns:
        return df, []

    mask = df.apply(
        lambda row: (
            str(row["Country"]).upper().strip(),
            str(row["League"]).upper().strip(),
        )
        in ALLOWED_SET,
        axis=1,
    )

    scartati = []
    escluse = df[~mask]
    if not escluse.empty:
        paesi_noti = set(ALLOWED_LEAGUES)
        sospette = escluse[
            escluse["Country"].astype(str).str.upper().str.strip().isin(paesi_noti)
        ]
        if not sospette.empty:
            conteggi = sospette[["Country", "League"]].fillna("").value_counts()
            scartati = [
                {"Country": str(country), "League": str(league), "count": int(n)}
                for (country, league), n in conteggi.items()
            ]

    return df[mask], scartati


def _con_storico(partite, timezone_offset=1):
    """Aggiunge Ciclo6_Home/Away e Dettagli6_Home/Away a un elenco di partite."""
    if not partite:
        return []
    return aggiungi_ciclo_ultimi_6(
        pd.DataFrame(partite), timezone_offset
    ).to_dict(orient="records")


def get_matches_range(
    start_dayzone, end_dayzone, timezone_offset, sourcer_id=1
):
    """
    Partite dell'intervallo con la cronologia V/P/S, più l'elenco delle
    competizioni scartate dalla whitelist.

    Il feed viene sempre riscaricato: è la parte che cambia durante la giornata
    (punteggi, stato). La cronologia delle squadre invece arriva dall'archivio
    del giorno e si scarica solo per le partite che nell'archivio non ci sono
    ancora, così un richiamo costa una richiesta per giorno invece di una per
    partita.
    """
    # Ogni estrazione parte con cache e contatori puliti: la cache non invecchia
    # fra una run e l'altra e i numeri nel log riguardano solo questa estrazione
    azzera_cache_storico()
    azzera_statistiche()

    partite_feed = []
    for day in range(start_dayzone, end_dayzone + 1):
        raw_data = fetch_data(url_feed_giorno(day, timezone_offset, sourcer_id))
        partite_feed.extend(estrai_partite(raw_data, timezone_offset))

    feed, scartati = filtra_whitelist(pd.DataFrame(partite_feed))
    percorso = percorso_archivio(start_dayzone, end_dayzone, "app")
    archivio, creato = carica_archivio(percorso, timezone_offset, sourcer_id)

    if archivio is None:
        # Nessun archivio di oggi: qui si paga una richiesta per partita
        partite = _con_storico(feed.to_dict(orient="records"), timezone_offset)
    else:
        partite, nuove = unisci_feed(archivio, feed.to_dict(orient="records"))
        if nuove:
            # Partite comparse dopo la creazione dell'archivio: senza il loro
            # storico resterebbero con le colonne H1..H6 vuote
            completate = {
                p["MatchID"]: p for p in _con_storico(nuove, timezone_offset)
            }
            partite = [completate.get(p.get("MatchID"), p) for p in partite]

    # La classifica cambia con i risultati: la rileggo a ogni richiamo invece di
    # riusare le posizioni salvate nell'archivio
    partite = aggiungi_posizioni(partite, sourcer_id)

    # Le quote (apertura e attuali) cambiano di continuo: si richiedono a ogni
    # estrazione, non si leggono dall'archivio
    partite = aggiungi_quote(partite)

    # L'archivio resta allineato all'ultimo aggiornamento, non solo alle 6:00
    scrivi_archivio(percorso, partite, creato, timezone_offset, sourcer_id)

    df = ordina_per_orario(pd.DataFrame(partite))

    st = statistiche()
    print(
        f"[STORICO] richieste={st['richieste']} cache_hit={st['cache_hit']} "
        f"ritentate={st['ritentate']} fallite={st['fallite']} "
        f"classifiche={st['classifiche']}",
        flush=True,
    )

    return df, scartati


@app.route("/")
def index():
    # Il numero mostrato nelle intestazioni "Ult. N Casa / Trasf." arriva dal modulo condiviso
    return render_template("index.html", ultimi_incontri=ULTIMI_INCONTRI)


@app.route("/3draws")
def tredraws():
    """Pagina 3Draws: partite in cui una squadra ha pareggiato le ultime 3 partite di fila."""
    return render_template("tredraws.html", ultimi_incontri=ULTIMI_INCONTRI)


@app.route("/api/3draws", methods=["POST"])
@richiede_password
def api_3draws():
    """Incontri con una squadra a 3 pareggi consecutivi, letti con i requisiti del metodo."""
    # Stesso lucchetto di /api/run: due estrazioni in parallelo si pestano i piedi
    if not ESTRAZIONE_LOCK.acquire(blocking=False):
        return (
            jsonify(
                {
                    "success": False,
                    "error": "Estrazione già in corso: attendi che termini quella avviata.",
                }
            ),
            409,
        )

    try:
        data = request.json or {}
        start_dayzone = int(data.get("start_dayzone", data.get("dayzone", 0)))
        end_dayzone = int(data.get("end_dayzone", start_dayzone))
        timezone_offset = int(data.get("timezone_offset", 1))

        df, scartati = get_matches_range(
            start_dayzone=start_dayzone,
            end_dayzone=end_dayzone,
            timezone_offset=timezone_offset,
            sourcer_id=1,
        )

        partite = df.to_dict(orient="records") if not df.empty else []
        risultato = analizza_3draws(partite)
        return jsonify({"success": True, "scartati": scartati, **risultato})
    except Exception as errore:  # noqa: BLE001 - il messaggio va mostrato in pagina
        print(f"[3DRAWS] errore: {errore}", flush=True)
        return jsonify({"success": False, "error": str(errore)}), 500
    finally:
        ESTRAZIONE_LOCK.release()


@app.route("/come-funziona")
def come_funziona():
    """
    Pagina pubblica che spiega l'applicazione: è la landing del servizio.

    Non espone dati né azioni: l'estrazione e il download restano protetti,
    quindi la si può lasciare aperta a chi arriva dal link.
    """
    return render_template(
        "landing.html",
        ultimi_incontri=ULTIMI_INCONTRI,
        campionati=ALLOWED_LEAGUES,
    )


@app.route("/api/run", methods=["POST"])
@richiede_password
def run_script():
    # Se un'estrazione è già in corso rifiuto subito la seconda richiesta (409):
    # il client mostra un avviso invece di restare in attesa per minuti
    if not ESTRAZIONE_LOCK.acquire(blocking=False):
        return (
            jsonify(
                {
                    "success": False,
                    "error": "Estrazione già in corso: attendi che termini quella avviata.",
                }
            ),
            409,
        )

    try:
        data = request.json or {}
        start_dayzone = int(data.get("start_dayzone", data.get("dayzone", 0)))
        end_dayzone = int(data.get("end_dayzone", start_dayzone))
        timezone_offset = int(data.get("timezone_offset", 1))

        df, scartati = get_matches_range(
            start_dayzone=start_dayzone,
            end_dayzone=end_dayzone,
            timezone_offset=timezone_offset,
            sourcer_id=1,
        )

        # Traccia anche nei log del server le competizioni escluse dalla whitelist
        for voce in scartati:
            print(
                f"[WHITELIST] scartato {voce['Country']} | {voce['League']} "
                f"({voce['count']} partite)",
                flush=True,
            )

        if df.empty:
            return jsonify(
                {"success": True, "count": 0, "matches": [], "scartati": scartati}
            )

        # Il nome del file contiene l'intervallo di date: due run diverse
        # producono due file distinti e nessuna sovrascrive l'altra
        percorso = nome_output("xlsx", start_dayzone, end_dayzone)
        try:
            scrivi_excel(df, percorso, TEMA_APP)
        except PermissionError:
            # Succede quando il file è aperto in Excel: senza questo messaggio
            # la pagina resterebbe muta e sembrerebbe un errore di estrazione
            return (
                jsonify(
                    {
                        "success": False,
                        "error": f"Impossibile scrivere {percorso.name}: "
                        "chiudi il file in Excel e riprova.",
                    }
                ),
                500,
            )
        return jsonify(
            {
                "success": True,
                "count": len(df),
                "file": percorso.name,
                "scartati": scartati,
                "matches": df.to_dict(orient="records"),
            }
        )
    finally:
        # Rilascio il lucchetto anche in caso di errore, altrimenti il server
        # resterebbe bloccato fino al riavvio
        ESTRAZIONE_LOCK.release()


def ultimo_excel() -> Path | None:
    """Restituisce l'Excel più recente della cartella output (None se non ce ne sono)."""
    if not OUTPUT_DIR.exists():
        return None
    files = sorted(
        OUTPUT_DIR.glob("partite_flashscore_*.xlsx"),
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    return files[0] if files else None


@app.route("/download")
@richiede_password
def download():
    # Si scarica sempre l'ultimo file prodotto: nessuno stato da tenere in memoria,
    # quindi l'endpoint funziona anche dopo un riavvio del server
    path = ultimo_excel()
    if path is not None:
        return send_file(path, as_attachment=True)
    return "Nessun file Excel disponibile: avvia un'estrazione.", 404


if __name__ == "__main__":
    app.run(debug=True, port=5000)
