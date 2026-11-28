"""
Logica condivisa tra l'app Flask (app.py) e lo script standalone (modulo1new.py).

Qui vive tutto ciò che altrimenti andrebbe scritto due volte: costanti del feed,
accesso HTTP, parsing del feed delle partite e dello storico squadre, estrazione
degli ultimi N incontri e scrittura del file Excel con i badge V/P/S.

Le due parti che restano nei rispettivi entry point sono solo quelle
volutamente diverse:
    - app.py       : scarica le partite in parallelo (ThreadPoolExecutor) e ha
                     la whitelist dei campionati;
    - modulo1new.py: scarica in sequenza con pausa e stampa i progressi, poi
                     genera anche la pagina HTML statica.
"""

import json
import re
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd
import requests
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from db_partite import archivio_dal_database, archivio_salvato, salva_partite

# ─── Cartelle del progetto ───────────────────────────────────────────────────


def _cartella_base() -> Path:
    """Cartella di lavoro del programma.

    Sia avviato come script sia impacchettato con PyInstaller, i file generati
    devono finire accanto all'applicazione e non nella cartella temporanea in
    cui l'EXE scompatta i moduli.
    """
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


BASE_DIR = _cartella_base()
# Tutti gli output (Excel e HTML) vivono qui, separati da codice e configurazione
OUTPUT_DIR = BASE_DIR / "output"

# ─── Costanti del feed Flashscore ─────────────────────────────────────────────

HEADERS = {
    "X-Fsign": "SW9D1eZo",
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    ),
    "Accept": "*/*",
    "Origin": "https://www.flashscore.com",
    "Referer": "https://www.flashscore.com/",
}

SOURCES = {
    1: ("flashscore.com/", "_en_1_"),
    2: ("soccer24.com/", "_en_1_"),
    3: ("flashfootball.com/", "_en_1_"),
    4: ("flashscorekz.com/", "_en_1_"),
    5: ("livescore.in/ru/", "_ru_1"),
    6: ("livesport.com/ru/", "_ru_1"),
}

# ─── Nomi dei file di output ─────────────────────────────────────────────────


def data_da_dayzone(dayzone: int) -> date:
    """Converte l'offset usato dal feed (0 = oggi, -1 = ieri, +1 = domani) in data."""
    return date.today() + timedelta(days=dayzone)


def _intervallo(start_dayzone: int, end_dayzone=None) -> str:
    """Testo dell'intervallo di date usato nei nomi dei file: "2026-11-23" oppure "2026-11-23_2026-11-26"."""
    inizio = data_da_dayzone(start_dayzone)
    fine = data_da_dayzone(end_dayzone) if end_dayzone is not None else inizio
    if fine < inizio:
        # Intervallo passato al contrario: lo raddrizzo per non avere nomi strani
        inizio, fine = fine, inizio

    return inizio.isoformat() if inizio == fine else f"{inizio}_{fine}"


def nome_output(estensione: str, start_dayzone: int, end_dayzone=None) -> Path:
    """
    Percorso del file di output con l'intervallo di date nel nome, ad esempio
    output/partite_flashscore_2026-11-23.xlsx (un solo giorno) oppure
    output/partite_flashscore_2026-11-23_2026-11-26.xlsx (più giorni).

    Il nome datato evita che due estrazioni diverse si sovrascrivano a vicenda
    e conserva lo storico dei file già prodotti.
    """
    return OUTPUT_DIR / (
        f"partite_flashscore_{_intervallo(start_dayzone, end_dayzone)}"
        f".{estensione.lstrip('.')}"
    )


# ─── Cronologia squadre ──────────────────────────────────────────────────────

# Quanti incontri recenti mostrare per ogni squadra, contando insieme partite
# in casa e fuori casa. Cambiando questo valore si adeguano da soli le colonne
# badge dell'Excel (H1..Hn / A1..An) e la tabella HTML.
ULTIMI_INCONTRI = 6

# Campi delle quote presenti su ogni partita: prima le quote attuali, poi quelle
# di apertura. Restano vuoti quando la partita non ha quote pubblicate.
CAMPI_QUOTE = ("Quota1", "QuotaX", "Quota2", "Apertura1", "AperturaX", "Apertura2")

# Etichette delle colonne quote in Excel, nella tabella dell'app e nell'HTML
ETICHETTE_QUOTE = ("QUOTA 1", "QUOTA X", "QUOTA 2", "APERTURA 1", "APERTURA X", "APERTURA 2")

# Posizioni (1-based) delle colonne Excel: le prime 6 sono COUNTRY..AWAY, poi le
# sei colonne delle quote (attuali e di apertura), i badge della squadra di casa,
# quelli della squadra ospite e infine HT / FT / STATE / MATCH ID.
COL_QUOTE = 7
COL_HOME_BADGES = COL_QUOTE + len(CAMPI_QUOTE)
COL_AWAY_BADGES = COL_HOME_BADGES + ULTIMI_INCONTRI
COL_TAIL = COL_AWAY_BADGES + ULTIMI_INCONTRI

# Tema grafico del file Excel per l'app Flask (colonne larghe, griglia grigia)
TEMA_APP = {
    "larghezze": {
        "COUNTRY": 20,
        "LEAGUE": 35,
        "DATA": 15,
        "ORA": 8,
        "HOME": 28,
        "AWAY": 28,
        "QUOTA 1": 9,
        "QUOTA X": 9,
        "QUOTA 2": 9,
        "APERTURA 1": 11,
        "APERTURA X": 11,
        "APERTURA 2": 11,
        "HT": 12,
        "FT": 12,
        "STATE": 16,
        "MATCH ID": 20,
        "badge": 4.2,
    },
    "bordo": "CCCCCC",
    "alterna": "F2F2F2",
}

# Tema grafico del file Excel per lo script standalone (colonne più strette)
TEMA_CLI = {
    "larghezze": {
        "COUNTRY": 18,
        "LEAGUE": 32,
        "DATA": 13,
        "ORA": 8,
        "HOME": 26,
        "AWAY": 26,
        "QUOTA 1": 8,
        "QUOTA X": 8,
        "QUOTA 2": 8,
        "APERTURA 1": 10,
        "APERTURA X": 10,
        "APERTURA 2": 10,
        "HT": 10,
        "FT": 10,
        "STATE": 15,
        "MATCH ID": 16,
        "badge": 4.2,
    },
    "bordo": "D9D9D9",
    "alterna": "F9FBFD",
}


# ─── Rete: download, cache e tentativi ───────────────────────────────────────

# Quante volte ritentare una richiesta caduta e quanto attendere fra un tentativo
# e l'altro (il ritardo raddoppia ogni volta: 0.4s, 0.8s, ...).
STORICO_TENTATIVI = 3
STORICO_BACKOFF = 0.4

# Storico grezzo già scaricato, indicizzato per match_id: dentro una stessa
# estrazione la stessa partita può comparire in più feed giornalieri e senza
# questa cache verrebbe richiesta più volte. Il dizionario è protetto da un
# lucchetto perché l'app scarica gli storici da 8 thread in parallelo.
_STORICO_CACHE = {}
_STORICO_LOCK = threading.Lock()

# Contatori dell'ultima estrazione (richieste fatte, servite dalla cache, fallite)
_STATISTICHE = {
    "richieste": 0,
    "cache_hit": 0,
    "fallite": 0,
    "ritentate": 0,
    "classifiche": 0,
}
_STAT_LOCK = threading.Lock()


def azzera_cache_storico():
    """
    Svuota la cache degli storici (da chiamare all'inizio di ogni estrazione):
    lo storico di una squadra cambia con il passare dei giorni.
    """
    with _STORICO_LOCK:
        _STORICO_CACHE.clear()


def azzera_statistiche():
    """Azzera i contatori delle richieste di un'estrazione."""
    with _STAT_LOCK:
        for chiave in _STATISTICHE:
            _STATISTICHE[chiave] = 0


def statistiche():
    """Copia dei contatori dell'estrazione in corso: richieste, cache_hit, fallite, ritentate."""
    with _STAT_LOCK:
        return dict(_STATISTICHE)


def _conta(campo, quanto=1):
    with _STAT_LOCK:
        _STATISTICHE[campo] += quanto


def fetch_data(url, silent=True, tentativi=1, backoff=0.0, etichetta="STORICO"):
    """
    Scarica un feed di Flashscore restituendo il testo (stringa vuota in caso di errore).

    Con tentativi > 1 riprova le richieste cadute per rete o per errore del server
    (429 / 5xx), aspettando backoff * 2^n fra un tentativo e l'altro. Gli errori
    definitivi (404, 403...) non vengono ritentati perché non cambierebbero esito.
    'etichetta' compare nel messaggio di errore (STORICO / CLASSIFICA).
    """
    ultimo_errore = ""
    for tentativo in range(1, tentativi + 1):
        _conta("richieste")
        try:
            response = requests.get(url, headers=HEADERS, timeout=10)
            if response.status_code == 200:
                return response.text

            ultimo_errore = f"HTTP {response.status_code}"
            if response.status_code < 500 and response.status_code != 429:
                # Errore definitivo: ritentare non serve
                _conta("fallite")
                if not silent:
                    print(f"[HTTP {response.status_code}] {url}")
                return ""
        except requests.exceptions.RequestException as e:
            ultimo_errore = str(e)

        if tentativo < tentativi:
            _conta("ritentate")
            time.sleep(backoff * (2 ** (tentativo - 1)))

    # Tentativi esauriti: non resta in silenzio, così un buco nei dati si nota
    _conta("fallite")
    print(
        f"[{etichetta}] richiesta fallita dopo {tentativi} tentativi ({ultimo_errore}): {url}",
        flush=True,
    )
    return ""


def _storico_grezzo(match_id, debug=False):
    """
    Feed dello storico di una partita, passando dalla cache.

    La cache è per match_id: lo storico contenuto nel feed dipende dall'incontro
    (contiene gli ultimi risultati delle due squadre *prima* di quella partita),
    quindi non è riusabile fra partite diverse della stessa squadra senza
    restituire dati vecchi. I fallimenti non vengono memorizzati, così una
    richiesta successiva per la stessa partita può ancora riuscire.
    """
    with _STORICO_LOCK:
        if match_id in _STORICO_CACHE:
            _conta("cache_hit")
            return _STORICO_CACHE[match_id]

    # Senza "/ru" il feed restituisce i nomi delle squadre in inglese, come il
    # feed delle partite: così i tooltip dei badge usano gli stessi nomi
    url = f"https://www.livescore.in/x/feed/df_hh_1_{match_id}"
    raw_data = fetch_data(
        url,
        silent=not debug,
        tentativi=STORICO_TENTATIVI,
        backoff=STORICO_BACKOFF,
    )

    if raw_data:
        with _STORICO_LOCK:
            _STORICO_CACHE[match_id] = raw_data
    return raw_data


def slugify_team(name: str) -> str:
    """Normalizza il nome squadra per il confronto con gli slug UE/UG di Flashscore."""
    s = name.lower().strip()
    s = re.sub(r"[^a-z0-9]+", "-", s).strip("-")
    return s


# ─── Quote 1X2: apertura e attuali ──────────────────────────────────────────

# Le quote non stanno nel feed delle partite: arrivano da una query GraphQL
# persistita ("oce") del servizio quote di Flashscore, una richiesta per partita.
# geoIpCode decide quali bookmaker rispondono e va sempre inviato, anche vuoto
# il codice di suddivisione, altrimenti il server risponde 400 invece del JSON.
QUOTE_URL = "https://global.ds.lsapp.eu/odds/pq_graphql"
QUOTE_GEO = "IT"

# Header richiesti dal servizio quote: non usa il token x-fsign del feed
QUOTE_HEADERS = {
    "accept": "*/*",
    "accept-language": "en-US,en;q=0.9",
    "origin": "https://www.flashscore.com",
    "referer": "https://www.flashscore.com/",
    "User-Agent": HEADERS["User-Agent"],
}

# I campi e le etichette delle colonne quote (CAMPI_QUOTE / ETICHETTE_QUOTE)
# sono dichiarati più in alto, perché servono anche a posizionare le colonne
# dell'Excel.


def _quota(valore) -> str:
    """Quota formattata con due decimali (stringa vuota se manca o non è un numero)."""
    try:
        return f"{float(valore):.2f}"
    except (TypeError, ValueError):
        return ""


def quote_1x2(match_id, geo=QUOTE_GEO) -> dict:
    """
    Quote 1X2 di apertura e attuali di una partita.

    Flashscore pubblica le quote per bookmaker; qui se ne sceglie uno solo, per
    avere una coppia apertura/attuale coerente: bet365 quando c'è, altrimenti il
    primo bookmaker disponibile per quel paese.

    Restituisce un dizionario con i CAMPI_QUOTE: i valori mancanti restano
    stringa vuota, così Excel e tabelle mostrano una cella vuota invece di 0.
    """
    vuoto = {campo: "" for campo in CAMPI_QUOTE}
    if not match_id:
        return vuoto

    try:
        risposta = requests.get(
            QUOTE_URL,
            params={
                "_hash": "oce",
                "eventId": match_id,
                "projectId": "2",
                "geoIpCode": geo,
                "geoIpSubdivisionCode": "",
            },
            headers=QUOTE_HEADERS,
            timeout=20,
        )
    except requests.RequestException:
        return vuoto

    if risposta.status_code != 200:
        return vuoto

    try:
        dati = risposta.json()
    except ValueError:
        # Il servizio risponde con una pagina HTML quando rifiuta i parametri
        return vuoto

    evento = (dati.get("data") or {}).get("findOddsByEventId") or {}

    # 1X2 a fine partita: sono le quote mostrate nella scheda "1X2" del sito
    righe = [
        riga
        for riga in evento.get("odds") or []
        if riga.get("bettingType") == "HOME_DRAW_AWAY"
        and riga.get("bettingScope") == "FULL_TIME"
    ]
    if not righe:
        return vuoto

    nomi = {}
    for voce in (evento.get("settings") or {}).get("bookmakers") or []:
        libro = voce.get("bookmaker") or {}
        if libro.get("id") is not None:
            nomi[str(libro["id"])] = str(libro.get("name") or "")

    scelta = next(
        (
            riga
            for riga in righe
            if nomi.get(str(riga.get("bookmakerId")), "").lower().startswith("bet365")
        ),
        righe[0],
    )

    esiti = [esito for esito in scelta.get("odds") or [] if esito.get("value")]
    casa = pareggio = ospiti = None
    senza_pareggio = []
    for esito in esiti:
        if esito.get("eventParticipantId"):
            senza_pareggio.append(esito)
        elif pareggio is None:
            # Il pareggio è l'unico esito senza partecipante associato
            pareggio = esito

    if len(senza_pareggio) >= 2:
        casa, ospiti = senza_pareggio[0], senza_pareggio[1]
    elif len(esiti) == 3:
        # Senza identificativi l'ordine pubblicato è comunque 1, X, 2
        casa, pareggio, ospiti = esiti

    if casa is None or ospiti is None:
        return vuoto

    return {
        "Quota1": _quota(casa.get("value")),
        "QuotaX": _quota((pareggio or {}).get("value")),
        "Quota2": _quota(ospiti.get("value")),
        # Se il bookmaker non pubblica l'apertura vale la quota attuale
        "Apertura1": _quota(casa.get("opening") or casa.get("value")),
        "AperturaX": _quota(
            (pareggio or {}).get("opening") or (pareggio or {}).get("value")
        ),
        "Apertura2": _quota(ospiti.get("opening") or ospiti.get("value")),
    }


def aggiungi_quote(partite, geo=QUOTE_GEO):
    """
    Aggiunge a ogni partita le quote di apertura e attuali.

    Le quote cambiano durante la giornata, quindi non vengono prese
    dall'archivio: si richiedono a ogni estrazione, una richiesta per partita,
    in parallelo come gli storici. Le partite senza quote restano con i campi
    vuoti e non bloccano le altre.
    """
    if not partite:
        return partite

    with ThreadPoolExecutor(max_workers=8) as executor:
        quote = list(
            executor.map(
                lambda partita: quote_1x2(partita.get("MatchID"), geo), partite
            )
        )

    risultato = []
    for partita, valori in zip(partite, quote):
        riga = dict(partita)
        riga.update(valori)
        risultato.append(riga)
    return risultato


# ─── Parsing del feed delle partite ──────────────────────────────────────────

# Etichette degli stati Flashscore mostrate in Excel, nell'app e nell'HTML; i
# codici non elencati restano tali e quali. Le corrispondenze seguono il
# dizionario "eventStageTranslations" che Flashscore pubblica nella pagina del
# match (3 Finished, 6 Extra Time, 7 Penalties, 9 Walkover, 10 After Extra Time,
# 11 After Penalties, 12 1st Half, 13 2nd Half, 36 Interrupted, 37 Abandoned,
# 38 Half Time, 43 Delayed, 45 To finish, 46 Break Time, 54 Awarded),
# verificato sul feed: le partite con 38 hanno gli eventi fermi al 45', quelle
# con 13 al 75', quelle con 10 arrivano al 116'-118' con i supplementari, quella
# con 37 si ferma al 10' (abbandonata) e quelle con 54 sono chiuse senza alcun
# evento in campo. 9 (Walkover, squadra non presentata) e 54 (Awarded, risultato
# deciso a tavolino) restano distinti per non confondere i due casi.
STATUS_TEXT = {
    "1": "Attesa match",
    "3": "Finita",
    "4": "Posticipata",
    "5": "Cancellata",
    "6": "Supplementari",
    "7": "Rigori",
    "9": "Walkover",
    "10": "Dopo supplementari",
    "11": "Dopo rigori",
    "12": "Primo tempo",
    "13": "Secondo tempo",
    "36": "Interrotta",
    "37": "Abbandonata",
    "38": "Intervallo",
    "43": "In ritardo",
    "45": "Da completare",
    "46": "Pausa",
    "54": "A tavolino",
}

# Stati di una partita conclusa: solo qui il punteggio è definitivo
STATUS_FINITI = ("3", "10", "11")

_NOME_CON_PARENTESI = re.compile(r"\s\(...\)")


def _intero(valore):
    """Intero tollerante: i gol arrivano come stringhe e a volte mancano."""
    try:
        return int(valore)
    except (TypeError, ValueError):
        return 0


def estrai_partite(raw_data, timezone_offset):
    """
    Converte il feed di un giorno (f_1_...) nell'elenco delle partite.

    Ogni partita è un dizionario con le chiavi usate da Excel e HTML: Country,
    League, Date, Ora, Home, Away, MatchID, Status, ScoreFT, ScoreHT, più gli
    identificativi che servono alla classifica (TournamentID, StageID, HomeID,
    AwayID). Le righe ZA aprono un campionato ("PAESE: CAMPIONATO"), le righe
    AA sono le partite.
    """
    if not raw_data:
        return []

    partite = []
    tour_name = home_name = away_name = ""
    tournament_id = stage_id = ""

    for row in raw_data.split("¬~"):
        fs_row = row.split("¬")
        if not fs_row or not fs_row[0]:
            continue

        first_tag = fs_row[0].split("÷")[0]

        if first_tag == "ZA":
            # Nuovo campionato: azzero anche i nomi ereditati dal precedente.
            # ZE e ZC identificano torneo e stage: servono per il feed classifica.
            tour_name = home_name = away_name = ""
            tournament_id = stage_id = ""
            for part in fs_row:
                pezzi = part.split("÷")
                if len(pezzi) < 2:
                    continue
                if pezzi[0] == "ZA":
                    tour_name = pezzi[1]
                elif pezzi[0] == "ZE":
                    tournament_id = pezzi[1]
                elif pezzi[0] == "ZC":
                    stage_id = pezzi[1]

        elif first_tag == "AA":
            # Riga partita: i campi sono "CHIAVE÷valore"
            campi = {
                pezzi[0]: pezzi[1]
                for pezzi in (part.split("÷") for part in fs_row)
                if len(pezzi) > 1
            }

            home_name = _NOME_CON_PARENTESI.sub("", campi.get("AE", "")).strip()
            away_name = _NOME_CON_PARENTESI.sub("", campi.get("AF", "")).strip()

            data_match = ora_match = ""
            if "AD" in campi:
                dt = datetime.fromtimestamp(_intero(campi["AD"])) + timedelta(
                    hours=timezone_offset
                )
                data_match = dt.strftime("%d/%m/%Y")
                ora_match = dt.strftime("%H:%M")

            # AT/AU sono i gol totali, BC/BD quelli del secondo tempo:
            # il primo tempo è la differenza fra i due
            gol_casa = _intero(campi.get("AT"))
            gol_ospiti = _intero(campi.get("AU"))
            ht_casa = gol_casa - _intero(campi.get("BC"))
            ht_ospiti = gol_ospiti - _intero(campi.get("BD"))

            status_code = campi.get("AC", "")
            score_ft = score_ht = ""
            if campi.get("AB") == "3" and status_code in STATUS_FINITI:
                score_ft = f"{gol_casa} : {gol_ospiti}"
                score_ht = f"{ht_casa} : {ht_ospiti}"

            if tour_name and home_name:
                paese, _, campionato = tour_name.partition(":")
                partite.append(
                    {
                        "Country": paese.strip(),
                        "League": campionato.strip(),
                        "Date": data_match,
                        "Ora": ora_match,
                        "Home": home_name,
                        "Away": away_name,
                        "MatchID": campi.get("AA", ""),
                        "Status": STATUS_TEXT.get(status_code, status_code),
                        "ScoreFT": score_ft,
                        "ScoreHT": score_ht,
                        # ID usati per agganciare la riga alla classifica
                        "TournamentID": tournament_id,
                        "StageID": stage_id,
                        "HomeID": campi.get("PX", ""),
                        "AwayID": campi.get("PY", ""),
                    }
                )

    return partite


def url_feed_giorno(dayzone, timezone_offset, sourcer_id=1):
    """URL del feed con le partite di un giorno (0 = oggi, 1 = domani, -1 = ieri)."""
    sourcer, _ = SOURCES.get(sourcer_id, ("flashscore.com/", "_en_1_"))
    return f"https://www.{sourcer}x/feed/f_1_{dayzone}_{timezone_offset}_ru_1"


def ordina_per_orario(df: pd.DataFrame) -> pd.DataFrame:
    """Ordina le partite per data e ora, senza lasciare colonne di servizio nel DataFrame."""
    if df.empty or "Date" not in df.columns or "Ora" not in df.columns:
        return df

    df = df.copy()
    df["TempDatetime"] = pd.to_datetime(
        df["Date"] + " " + df["Ora"],
        format="%d/%m/%Y %H:%M",
        errors="coerce",
    )
    return df.sort_values(by="TempDatetime", ascending=True).drop(
        columns=["TempDatetime"]
    )


# ─── Archivio giornaliero delle partite ──────────────────────────────────────

# L'archivio è una copia delle partite dell'intervallo con la cronologia V/P/S
# già calcolata. Costruirlo costa una richiesta per partita, quindi si fa una
# volta al giorno (alle 6:00 o alla prima estrazione); i richiami successivi
# riscaricano solo il feed del giorno, una richiesta per giorno, e aggiornano i
# risultati riga per riga.
ARCHIVIO_VERSIONE = 6

# Campi del feed che possono cambiare durante la giornata: sono gli unici che
# l'aggiornamento sovrascrive nell'archivio.
CAMPI_AGGIORNABILI = (
    "Country",
    "League",
    "Date",
    "Ora",
    "Home",
    "Away",
    "Status",
    "ScoreFT",
    "ScoreHT",
)


def percorso_archivio(start_dayzone, end_dayzone, etichetta="app") -> Path:
    """
    File dell'archivio dell'intervallo, ad esempio
    output/archivio_partite_2026-11-23_app.json.

    L'etichetta tiene separati l'archivio dell'app (solo campionati della
    whitelist) da quello dello script, che contiene tutti i campionati.
    """
    return OUTPUT_DIR / (
        f"archivio_partite_{_intervallo(start_dayzone, end_dayzone)}_{etichetta}.json"
    )


def _archivio_valido(dati, timezone_offset, sourcer_id):
    """
    Restituisce il dizionario dell'archivio se è utilizzabile, altrimenti None.

    Un archivio vale se è della versione corrente, se è stato creato oggi (la
    cronologia di una squadra invecchia con i giorni) e se è stato costruito con
    lo stesso fuso orario e la stessa sorgente: altrimenti le date delle partite
    non corrispondono a quelle richieste.
    """
    if not isinstance(dati, dict):
        return None

    creato = str(dati.get("creato", ""))
    if (
        dati.get("versione") != ARCHIVIO_VERSIONE
        or creato[:10] != date.today().isoformat()
        or dati.get("timezone_offset") != timezone_offset
        or dati.get("sourcer_id") != sourcer_id
    ):
        return None

    return dati


def carica_archivio(percorso, timezone_offset, sourcer_id):
    """
    Restituisce (partite, istante_di_creazione) dell'archivio, oppure (None, None)
    se manca, è illeggibile, è di un'altra versione, è stato costruito con un
    altro fuso o sorgente, oppure non è di oggi.

    Il file locale è la prima scelta. Se non c'è o non è utilizzabile si prova
    il database, dove lo stesso archivio viene salvato a ogni scrittura: sui
    server con disco effimero il file sparisce a ogni riavvio o dopo lo sleep, e
    senza questa copia l'app dovrebbe rifare una richiesta per partita. Quando
    arriva dal database, l'archivio viene riscritto anche in locale, così i
    richiami successivi non tornano a interrogare il DB.
    """
    dati = None
    if percorso.exists():
        try:
            dati = json.loads(percorso.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            dati = None

    dati = _archivio_valido(dati, timezone_offset, sourcer_id)
    if dati is not None:
        return dati.get("partite", []), str(dati.get("creato", ""))

    # Il file non c'è (o non va bene): provo la copia nel database
    dati = _archivio_valido(
        archivio_dal_database(percorso.name), timezone_offset, sourcer_id
    )
    if dati is None:
        return None, None

    print(f"[ARCHIVIO] riletto dal database: {percorso.name}", flush=True)
    try:
        percorso.parent.mkdir(parents=True, exist_ok=True)
        percorso.write_text(
            json.dumps(dati, ensure_ascii=False, indent=1), encoding="utf-8"
        )
    except OSError:
        # Il file resta assente: non è un problema, il DB è ancora la copia buona
        pass

    return dati.get("partite", []), str(dati.get("creato", ""))


def scrivi_archivio(percorso, partite, creato, timezone_offset, sourcer_id):
    """Salva l'archivio: aggiorna l'istante di scrittura ma conserva quello di creazione."""
    adesso = datetime.now().isoformat(timespec="seconds")
    dati = {
        "versione": ARCHIVIO_VERSIONE,
        "creato": creato or adesso,
        "aggiornato": adesso,
        "timezone_offset": timezone_offset,
        "sourcer_id": sourcer_id,
        "partite": partite,
    }
    percorso.parent.mkdir(parents=True, exist_ok=True)
    percorso.write_text(
        json.dumps(dati, ensure_ascii=False, indent=1), encoding="utf-8"
    )

    # Copia persistente su PostgreSQL (se DATABASE_URL è impostata): il JSON
    # viene ricostruito ogni giorno, il database conserva lo storico. Il
    # salvataggio non blocca mai l'estrazione (errori solo nei log).
    salva_partite(partite)

    # Lo stesso archivio va anche nel database: su un host con disco effimero il
    # file sparisce al riavvio e questa copia evita di ricalcolare gli storici.
    archivio_salvato(percorso.name, dati)


def unisci_feed(archivio, feed):
    """
    Aggiorna le righe dell'archivio con i dati del feed e aggiunge le partite
    che nell'archivio non c'erano.

    Restituisce (partite, nuove). Le righe di 'nuove' non hanno ancora la
    cronologia V/P/S: sono partite comparse dopo la creazione dell'archivio
    (oppure campionati appena aggiunti alla whitelist) e vanno completate a parte.
    """
    partite = [dict(p) for p in archivio]
    per_id = {p["MatchID"]: p for p in partite if p.get("MatchID")}

    nuove = []
    for riga in feed:
        match_id = riga.get("MatchID")
        if not match_id:
            continue

        esistente = per_id.get(match_id)
        if esistente is None:
            nuove.append(dict(riga))
            continue

        esistente.update(
            {campo: riga[campo] for campo in CAMPI_AGGIORNABILI if campo in riga}
        )

    return partite + nuove, nuove


# ─── Classifica: posizione delle due squadre ────────────────────────────────

# La classifica arriva dal feed "to_" del campionato: una riga TR per squadra
# (TR posizione, TI id squadra, TN nome). Le partite sono raggruppate per
# torneo/stage, quindi un'estrazione costa una richiesta per campionato invece
# di una per partita.


def estrai_classifica(raw_data):
    """
    Converte il feed della classifica in una mappa (tipo, chiave) -> posizione.

    'tipo' vale "id" per l'identificativo Flashscore della squadra e "nome" per
    il nome normalizzato: la partita usa l'id, il nome serve solo come riserva
    se il feed della classifica non riporta l'id.
    """
    posizioni = {}
    if not raw_data:
        return posizioni

    for row in raw_data.split("¬~"):
        if not row.startswith("TR÷"):
            continue

        campi = {
            pezzi[0]: pezzi[1]
            for pezzi in (part.split("÷") for part in row.split("¬"))
            if len(pezzi) > 1
        }
        posizione = campi.get("TR", "").strip()
        if not posizione.isdigit():
            continue

        team_id = campi.get("TI", "").strip()
        nome = campi.get("TN", "").strip()
        if team_id:
            posizioni[("id", team_id)] = int(posizione)
        if nome:
            posizioni[("nome", slugify_team(nome))] = int(posizione)

    return posizioni


def posizione_squadra(classifica, team_id, nome):
    """Posizione della squadra nella classifica, oppure "" se non c'è."""
    if not classifica:
        return ""
    if team_id and ("id", team_id) in classifica:
        return classifica[("id", team_id)]
    return classifica.get(("nome", slugify_team(nome)), "")


def nome_con_posizione(nome, posizione):
    """
    Nome della squadra con la posizione in classifica fra parentesi quadre, ad
    esempio "Doncaster [21]". Senza classifica resta il solo nome.
    """
    return f"{nome} [{posizione}]" if posizione != "" else nome


def classifica_stage(tournament_id, stage_id, sourcer_id=1):
    """Classifica del campionato/stage: mappa (tipo, chiave) -> posizione."""
    sourcer, _ = SOURCES.get(sourcer_id, ("flashscore.com/", "_en_1_"))
    _conta("classifiche")
    return estrai_classifica(
        fetch_data(
            f"https://www.{sourcer}x/feed/to_{tournament_id}_{stage_id}",
            tentativi=STORICO_TENTATIVI,
            backoff=STORICO_BACKOFF,
            etichetta="CLASSIFICA",
        )
    )


def aggiungi_posizioni(partite, sourcer_id=1):
    """
    Aggiunge PosHome e PosAway (posizione in classifica, "" se non c'è) a ogni
    partita.

    Le partite sono raggruppate per torneo/stage e la classifica si scarica una
    volta per gruppo, in parallelo come gli storici. Se il feed non ha la
    classifica (coppe, play-off) o restituisce quella di un altro campionato, la
    posizione resta vuota e accanto al nome non compare nessuna parentesi.
    """
    if not partite:
        return partite

    gruppi = {}
    for partita in partite:
        stage_id = partita.get("StageID", "")
        if not stage_id:
            continue
        chiave = (partita.get("TournamentID", ""), stage_id)
        squadre = gruppi.setdefault(chiave, set())
        for campo in ("HomeID", "AwayID"):
            if partita.get(campo):
                squadre.add(partita[campo])

    classifiche = {}
    with ThreadPoolExecutor(max_workers=8) as executor:
        futures = {
            executor.submit(classifica_stage, *chiave, sourcer_id): chiave
            for chiave in gruppi
        }
        for future, chiave in futures.items():
            classifica = future.result()
            # Una coppia torneo/stage sbagliata può restituire la tabella di
            # un'altra competizione: se nessuna squadra in partita compare
            # nella classifica, la scarto invece di mostrare posizioni false.
            id_in_tabella = {valore for tipo, valore in classifica if tipo == "id"}
            if gruppi[chiave] and not gruppi[chiave] & id_in_tabella:
                classifica = {}
            classifiche[chiave] = classifica

    for partita in partite:
        classifica = classifiche.get(
            (partita.get("TournamentID", ""), partita.get("StageID", "")), {}
        )
        partita["PosHome"] = posizione_squadra(
            classifica, partita.get("HomeID", ""), partita.get("Home", "")
        )
        partita["PosAway"] = posizione_squadra(
            classifica, partita.get("AwayID", ""), partita.get("Away", "")
        )

    return partite


# ─── Export Excel ────────────────────────────────────────────────────────────


# ─── Storico squadre: ultimi N incontri ──────────────────────────────────────


def get_ultimi_6_incontri(match_id, home_team, away_team, timezone_offset=1, debug=False):
    """
    Restituisce (sequenza_casa, sequenza_ospiti, dettagli_casa, dettagli_ospiti)
    con gli ultimi ULTIMI_INCONTRI esiti di ciascuna squadra, considerando TUTTI
    gli incontri disputati (in casa e fuori casa, senza distinzione).

    Ogni esito è indicato come:
        V = vittoria, P = pareggio, S = sconfitta,
    letti dal punto di vista della squadra considerata.

    I dettagli sono una lista allineata alla sequenza (stesso ordine): per ogni
    incontro riportano risultato, squadre e data, cioè il testo del tooltip dei
    badge V/P/S.

    Il feed "df_hh" contiene due blocchi separati dal tag KB: il primo è lo
    storico della squadra di casa, il secondo quello della squadra ospite.
    """
    raw_data = _storico_grezzo(match_id, debug=debug)

    sezioni = _parse_storico(raw_data, timezone_offset)

    def estrai_sequenza(lista_match, nome_squadra):
        # Tengo solo gli incontri con punteggio finale, escludendo la partita in esame
        storico = [
            m
            for m in lista_match
            if m.get("id") != match_id and "gol_home" in m and "gol_away" in m
        ]
        if not storico:
            return "", []

        # Lo slug più frequente nelle ultime partite identifica la squadra di cui
        # stiamo leggendo lo storico; se il feed non lo fornisce uso il nome normalizzato
        slug_counts = {}
        for m in storico[:15]:
            for s_key in ("slug_home", "slug_away"):
                s_val = m.get(s_key, "")
                if s_val:
                    slug_counts[s_val] = slug_counts.get(s_val, 0) + 1

        target_slug = (
            max(slug_counts, key=slug_counts.get)
            if slug_counts
            else slugify_team(nome_squadra)
        )

        esiti = []
        dettagli = []
        for m in storico:
            sh = m.get("slug_home", "")
            sa = m.get("slug_away", "")

            is_home = sh == target_slug
            is_away = sa == target_slug

            # Conta sia le partite in casa sia quelle fuori casa
            if not is_home and not is_away:
                continue

            gh = m["gol_home"]
            ga = m["gol_away"]

            # Esito letto dal punto di vista della squadra seguita
            if is_home:
                esito = "V" if gh > ga else ("P" if gh == ga else "S")
            else:
                esito = "V" if ga > gh else ("P" if ga == gh else "S")

            esiti.append(esito)
            # Dettaglio per il tooltip del badge, nello stesso ordine degli esiti
            dettagli.append(
                {
                    "Esito": esito,
                    "Risultato": f"{gh}-{ga}",
                    "Casa": m.get("nome_home", ""),
                    "Trasferta": m.get("nome_away", ""),
                    "Data": m.get("data", ""),
                }
            )
            # Lo storico è già ordinato dal più recente: mi fermo appena ho i primi N
            if len(esiti) == ULTIMI_INCONTRI:
                break

        # Sequenza compatta "V-P-S-..." usata sia dall'Excel sia dalla tabella HTML
        return "-".join(esiti), dettagli

    # sezioni[0] = storico squadra di casa, sezioni[1] = storico squadra ospite
    seq_home, det_home = (
        estrai_sequenza(sezioni[0], home_team) if sezioni else ("", [])
    )
    seq_away, det_away = (
        estrai_sequenza(sezioni[1], away_team) if len(sezioni) > 1 else ("", [])
    )

    if debug:
        print(
            f"[DEBUG ULTIMI {ULTIMI_INCONTRI}] {home_team} (Casa): {seq_home} | "
            f"{away_team} (Ospiti): {seq_away}"
        )

    return seq_home, seq_away, det_home, det_away


def testo_badge(dettaglio):
    """
    Testo del tooltip di un badge V/P/S, su due righe come in Flashscore:
    "1-3 (Sparta Praga - Bournemouth)" e sotto "05.11.2026".
    """
    if not dettaglio:
        return ""
    incontro = (
        f"{dettaglio.get('Risultato', '')} "
        f"({dettaglio.get('Casa', '')} - {dettaglio.get('Trasferta', '')})"
    )
    return f"{incontro}\n{dettaglio.get('Data', '')}".strip()


def _parse_storico(raw_data, timezone_offset=1):
    """
    Divide il feed dello storico in sezioni (una per blocco KB) e ne estrae le
    partite: id, slug e nome delle due squadre, gol finali e data dell'incontro.
    """
    if not raw_data:
        return []

    sezioni = []
    sezione_corrente = []

    for row in raw_data.split("¬~"):
        fs_row = row.split("¬")
        if not fs_row or not fs_row[0]:
            continue

        first_tag = fs_row[0].split("÷")[0]

        if first_tag == "KB":
            # Inizio di un nuovo blocco (storico casa / storico ospiti):
            # chiudo la sezione in corso e ne apro una nuova
            if sezione_corrente:
                sezioni.append(sezione_corrente)
            sezione_corrente = []

        elif first_tag == "KC":
            # Una riga KC = una partita dello storico; i campi sono "CHIAVE÷valore"
            campi = {
                pezzi[0]: pezzi[1]
                for pezzi in (part.split("÷") for part in fs_row)
                if len(pezzi) > 1
            }
            # KC è l'orario d'inizio: la data dell'incontro serve al tooltip dei
            # badge, quindi la converto subito nel fuso dell'estrazione
            data_partita = ""
            if campi.get("KC", "").strip().isdigit():
                inizio = datetime.fromtimestamp(
                    int(campi["KC"])
                ) + timedelta(hours=timezone_offset)
                data_partita = inizio.strftime("%d.%m.%Y")

            partita = {
                "id": campi.get("KP", ""),
                "slug_home": campi.get("UE", "").lower().strip(),
                "slug_away": campi.get("UG", "").lower().strip(),
                # FH/FK sono i nomi estesi; KJ/KK a volte hanno un asterisco davanti
                "nome_home": campi.get("FH", "").strip(),
                "nome_away": campi.get("FK", "").strip(),
                "data": data_partita,
            }

            # Punteggio: KL ("2:1") oppure i singoli gol KU / KT
            punteggio = re.search(r"(\d+)\s*:\s*(\d+)", campi.get("KL", ""))
            if punteggio:
                partita["gol_home"] = int(punteggio.group(1))
                partita["gol_away"] = int(punteggio.group(2))
            else:
                # Senza KL uso i gol separati; se manca anche uno dei due,
                # la partita viene scartata dal filtro in estrai_sequenza
                for chiave, nome in (("KU", "gol_home"), ("KT", "gol_away")):
                    valore = campi.get(chiave, "").strip()
                    if valore.isdigit():
                        partita[nome] = int(valore)

            sezione_corrente.append(partita)

    if sezione_corrente:
        sezioni.append(sezione_corrente)

    return sezioni


def applica_stile_badge_excel(cell, esito: str):
    """Applica lo stile badge (sfondo pieno + testo bold) alla cella Excel."""
    esito = str(esito).strip().upper()
    cell.alignment = Alignment(horizontal="center", vertical="center")

    if esito == "V":
        cell.fill = PatternFill(
            start_color="16A34A", end_color="16A34A", fill_type="solid"
        )
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.value = "V"
    elif esito == "P":
        cell.fill = PatternFill(
            start_color="EAB308", end_color="EAB308", fill_type="solid"
        )
        cell.font = Font(bold=True, color="111111", size=10)
        cell.value = "P"
    elif esito == "S":
        cell.fill = PatternFill(
            start_color="DC2626", end_color="DC2626", fill_type="solid"
        )
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.value = "S"
    else:
        cell.font = Font(color="999999", size=10)
        cell.value = "-"


def scrivi_excel(df: pd.DataFrame, filename: str, tema: dict) -> bool:
    """
    Scrive le partite nel file Excel con i badge V/P/S colorati.

    Le colonne badge (H1..Hn / A1..An) e la coda (HT / FT / STATE / MATCH ID)
    si generano da ULTIMI_INCONTRI, così restano sempre allineate; il tema
    decide solo larghezze e colori (app Flask vs script standalone). La posizione
    in classifica sta accanto al nome della squadra, fra parentesi quadre.

    I badge non hanno commenti: i dettagli degli incontri (risultato, squadre,
    data) restano fuori dall'Excel, che altrimenti triplicherebbe di peso, e si
    vedono solo nei tooltip della tabella dell'app e dell'HTML dello script.
    """
    if df.empty:
        return False

    larghezze = tema["larghezze"]

    wb = Workbook()
    ws = wb.active
    ws.title = "Partite"

    # Badge della cronologia: prima la squadra di casa (H1..Hn), poi gli ospiti (A1..An)
    headers = (
        [(nome, larghezze[nome]) for nome in
         ("COUNTRY", "LEAGUE", "DATA", "ORA", "HOME", "AWAY")]
        + [(etichetta, larghezze[etichetta]) for etichetta in ETICHETTE_QUOTE]
        + [(f"H{i}", larghezze["badge"]) for i in range(1, ULTIMI_INCONTRI + 1)]
        + [(f"A{i}", larghezze["badge"]) for i in range(1, ULTIMI_INCONTRI + 1)]
        + [(nome, larghezze[nome]) for nome in ("HT", "FT", "STATE", "MATCH ID")]
    )

    header_font = Font(bold=True, color="FFFFFF", size=10)
    header_fill = PatternFill(
        start_color="2B5797", end_color="2B5797", fill_type="solid"
    )
    header_align = Alignment(horizontal="center", vertical="center")
    thin_border = Border(
        left=Side(style="thin", color=tema["bordo"]),
        right=Side(style="thin", color=tema["bordo"]),
        top=Side(style="thin", color=tema["bordo"]),
        bottom=Side(style="thin", color=tema["bordo"]),
    )
    badge_border = Border(
        left=Side(style="medium", color="FFFFFF"),
        right=Side(style="medium", color="FFFFFF"),
        top=Side(style="medium", color="FFFFFF"),
        bottom=Side(style="medium", color="FFFFFF"),
    )
    alt_fill = PatternFill(
        start_color=tema["alterna"], end_color=tema["alterna"], fill_type="solid"
    )

    for col_idx, (label, width) in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=label)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border
        ws.column_dimensions[cell.column_letter].width = width

    ws.row_dimensions[1].height = 24

    for row_idx, match in enumerate(df.to_dict(orient="records"), 2):
        ws.row_dimensions[row_idx].height = 21

        # Sequenze V/P/S -> liste di ULTIMI_INCONTRI celle: completate con "-"
        # quando lo storico è più corto del previsto
        seq_h = [x for x in str(match.get("Ciclo6_Home", "")).split("-") if x]
        seq_a = [x for x in str(match.get("Ciclo6_Away", "")).split("-") if x]
        seq_h = (seq_h + ["-"] * ULTIMI_INCONTRI)[:ULTIMI_INCONTRI]
        seq_a = (seq_a + ["-"] * ULTIMI_INCONTRI)[:ULTIMI_INCONTRI]

        base_values = [
            match.get("Country", ""),
            match.get("League", ""),
            match.get("Date", ""),
            match.get("Ora", ""),
            nome_con_posizione(match.get("Home", ""), match.get("PosHome", "")),
            nome_con_posizione(match.get("Away", ""), match.get("PosAway", "")),
        ]

        # Colonne 1..6: Country, League, Data, Ora, Home e Away (con la posizione)
        for col_idx, val in enumerate(base_values, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.border = thin_border
            cell.alignment = Alignment(
                horizontal="center" if col_idx in [3, 4] else "left",
                vertical="center",
            )
            if col_idx in [5, 6]:
                cell.font = Font(bold=True, size=10)
            if row_idx % 2 == 0:
                cell.fill = alt_fill

        # Quote 1X2: prima le attuali, poi quelle di apertura (vuote se mancano)
        for offset, campo in enumerate(CAMPI_QUOTE):
            cell = ws.cell(
                row=row_idx, column=COL_QUOTE + offset, value=match.get(campo, "")
            )
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if offset < 3:
                cell.font = Font(bold=True, size=10)
            if row_idx % 2 == 0:
                cell.fill = alt_fill

        # Badge della squadra di casa (H1..Hn)
        for i, esito in enumerate(seq_h):
            cell = ws.cell(row=row_idx, column=COL_HOME_BADGES + i)
            cell.border = badge_border
            applica_stile_badge_excel(cell, esito)

        # Badge della squadra ospite (A1..An)
        for i, esito in enumerate(seq_a):
            cell = ws.cell(row=row_idx, column=COL_AWAY_BADGES + i)
            cell.border = badge_border
            applica_stile_badge_excel(cell, esito)

        # Coda: HT, FT, STATE, MATCH ID
        tail_values = [
            match.get("ScoreHT", ""),
            match.get("ScoreFT", ""),
            match.get("Status", ""),
            match.get("MatchID", ""),
        ]
        for offset, val in enumerate(tail_values):
            cell = ws.cell(row=row_idx, column=COL_TAIL + offset, value=val)
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if offset == 1:
                cell.font = Font(bold=True, size=10)
            if row_idx % 2 == 0:
                cell.fill = alt_fill

    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"

    # Creo la cartella di destinazione se manca (es. output/ al primo avvio)
    destinazione = Path(filename)
    destinazione.parent.mkdir(parents=True, exist_ok=True)
    wb.save(destinazione)
    return True
