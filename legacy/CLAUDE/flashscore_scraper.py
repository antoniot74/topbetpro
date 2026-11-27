"""
Flashscore Feed Scraper
=======================
Chiama il feed Flashscore, parsa i dati delle partite e li salva in Excel.

Requisiti:
    pip install requests openpyxl

Uso:
    python flashscore_scraper.py

Il file "flashscore_data.xlsx" verrà creato nella stessa cartella.
"""

import requests
import re
import sys
from datetime import datetime, timezone
from pathlib import Path

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
except ImportError:
    print("Installa openpyxl: pip install openpyxl")
    sys.exit(1)


# ─── Configurazione ───────────────────────────────────────────────────────────

URL = "https://www.flashscore.com/x/feed/f_1_0_1_ru_1"

HEADERS = {
    "X-Fsign": "SW9D1eZo",
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    ),
    "Accept": "*/*",
    "Accept-Language": "en-US,en;q=0.9",
    "Referer": "https://www.flashscore.com/",
}

OUTPUT_FILE = "flashscore_data.xlsx"


# ─── Codici campo Flashscore ──────────────────────────────────────────────────
# I feed Flashscore usano codici a 2 lettere seguiti da ÷ come separatori.
# Questa mappa traduce i codici più comuni.

FIELD_CODES = {
    "AA": "match_id",
    "AB": "sport_id",
    "AC": "category_id",
    "AD": "timestamp_unix",
    "AE": "home_team",
    "AF": "away_team",
    "AG": "home_score",
    "AH": "away_score",
    "AI": "status_code",
    "AJ": "league_name",
    "AK": "league_id",
    "AL": "round",
    "AM": "country_code",
    "AN": "country_name",
    "AO": "home_score_ht",
    "AP": "away_score_ht",
    "AQ": "is_live",
    "AR": "minute",
    "AS": "home_score_ft",
    "AT": "away_score_ft",
    "AU": "period",
    "AV": "home_red_cards",
    "AW": "away_red_cards",
    "BA": "home_score_p1",
    "BB": "away_score_p1",
    "BC": "home_score_p2",
    "BD": "away_score_p2",
    "BE": "home_score_ot",
    "BF": "away_score_ot",
    "BG": "home_score_pen",
    "BH": "away_score_pen",
    "DA": "match_stage",
    "DC": "start_time_str",
    "DD": "start_date_str",
    "ZA": "league_header",
    "ZB": "league_country",
    "ZC": "league_flag",
    "ZD": "league_url",
    "ZE": "league_sort",
}

# Codici di stato partita
STATUS_MAP = {
    "1": "Non iniziata",
    "2": "In corso",
    "3": "Terminata",
    "4": "Dopo tempi supplementari",
    "5": "Dopo rigori",
    "6": "Sospesa",
    "7": "Interrotta",
    "8": "Cancellata",
    "9": "Rinviata",
    "10": "Abbandonata",
    "11": "Walkover",
    "12": "Da confermare",
    "17": "Primo tempo",
    "18": "Intervallo",
    "19": "Secondo tempo",
    "20": "Primo tempo supplementare",
    "21": "Secondo tempo supplementare",
    "22": "Rigori",
}

STATUS_MAP = {
    "1": "Non iniziata",
    "2": "In corso",
    "3": "Terminata",
    "4": "Posticipata",
    "5": "Cancellata",
    "6": "Sospesa",
    "7": "Interrotta",
    "8": "",
    "9": "Rinviata",
    "10": "Abbandonata",
    "11": "Walkover",
    "12": "Da confermare",
    "13": "Sconosciuto/Altro",
    "17": "Primo tempo",
    "18": "Intervallo",
    "19": "Secondo tempo",
    "20": "Primo tempo supplementare",
    "21": "Secondo tempo supplementare",
    "22": "Rigori",
    "38": "Secondo tempo supplementare / Fase avanzata",
}


# ─── Funzioni di parsing ─────────────────────────────────────────────────────

def fetch_feed():
    """Scarica il feed da Flashscore."""
    print(f"Scaricamento feed da {URL}...")
    try:
        resp = requests.get(URL, headers=HEADERS, timeout=15)
        resp.raise_for_status()
        raw = resp.text
        print(f"Ricevuti {len(raw)} caratteri.")
        return raw
    except requests.RequestException as e:
        print(f"Errore nella richiesta: {e}")
        sys.exit(1)


def parse_feed(raw_text):
    """
    Parsa il feed Flashscore.

    Il formato tipico è:
      - Righe separate da "~" o "¬~"
      - Campi separati da "¬"
      - Ogni campo ha formato: CODICE÷VALORE

    La struttura alterna header di campionato e righe partita.
    """
    matches = []
    current_league = ""
    current_country = ""

    # Flashscore usa ¬~ come separatore di riga, oppure ~
    # Proviamo entrambi i pattern
    lines = re.split(r'[~¬]+~', raw_text)
    if len(lines) <= 1:
        # Fallback: prova a splittare per ~
        lines = raw_text.split("~")
    if len(lines) <= 1:
        # Altro fallback: prova per ¬
        lines = raw_text.split("¬")

    print(f"Trovate {len(lines)} righe nel feed.")

    for line in lines:
        if not line.strip():
            continue

        # Estrai tutti i campi CODICE÷VALORE dalla riga
        fields = {}
        parts = re.findall(r'([A-Z]{2})÷([^¬÷]*)', line)
        for code, value in parts:
            field_name = FIELD_CODES.get(code, code)
            fields[field_name] = value.strip()

        if not fields:
            continue

        # Se è un header di campionato, aggiorna il contesto
        if "league_header" in fields or "league_name" in fields:
            current_league = fields.get("league_header", fields.get("league_name", current_league))
            if ":" in current_league:
                # Fa il divide in 2 parti: [parte_prima_dei_due_punti, parte_dopo_dei_due_punti]
                parti = current_league.split(":", 1)
    
                # Salva la prima parte (es. "AFRICA")
                current_country = parti[0].strip()
    
                # Salva la seconda parte rimuovendo eventuali spazi vuoti iniziali (es. "CAF Champions League Women")
                current_league = parti[1].strip()            
            continue

        # Se è una partita (ha squadre), aggiungila
        if "home_team" in fields or "away_team" in fields:
            # Converti timestamp se presente
            if "timestamp_unix" in fields:
                try:
                    ts = int(fields["timestamp_unix"])
                    dt = datetime.fromtimestamp(ts, tz=timezone.utc)
                    fields["data"] = dt.strftime("%d/%m/%Y")
                    fields["ora"] = dt.strftime("%H:%M")
                except (ValueError, OSError):
                    fields["data"] = fields["timestamp_unix"]
                    fields["ora"] = fields["timestamp_unix"]

            # Unisci home_score e away_score in un'unica colonna (gestendo eventuali campi vuoti)
            h_score = fields.get("home_score_first", "")
            a_score = fields.get("away_score_first", "")
            h_ht = fields.get("home_score_second", "")
            a_ht = fields.get("away_score_second", "")
            new_home_ht = int(h_ht) - int(h_score)
            new_away_ht = int(a_ht) - int(a_score)             
            new_home_ht = int(h_ht) - int(h_score)
            new_away_ht = int(a_ht) - int(a_score)                    
            
            if h_score != "" or a_score != "":
                fields["score"] = f"{h_score} : {a_score}"
            else:
                fields["score"] = ""

            # (Facoltativo) Puoi fare la stessa cosa anche per l'half time (HT)
            h_ht = fields.get("home_score_ht", "")
            a_ht = fields.get("away_score_ht", "")
            if h_ht != "" or a_ht != "":
                fields["score_ht"] = f"{new_home_ht} : {new_away_ht}"
            else:
                fields["score_ht"] = ""

            # Traduci stato
            status_code = fields.get("status_code", "")
            fields["stato"] = STATUS_MAP.get(status_code, status_code)

            fields["_league"] = current_league
            fields["_country"] = current_country

            matches.append(fields)

    print(f"Trovate {len(matches)} partite.")
    return matches


# ─── Esportazione Excel ──────────────────────────────────────────────────────

def export_to_excel(matches, filename):
    """Salva le partite in un file Excel formattato."""
    if not matches:
        print("Nessuna partita trovata. Il file non verrà creato.")
        print("Suggerimenti:")
        print("  - Verifica che il feed sia ancora attivo")
        print("  - Prova a cambiare l'URL (il formato potrebbe essere cambiato)")
        print("  - Controlla che l'header X-Fsign sia ancora valido")

        # Salva comunque il raw per debug
        raw_file = Path(filename).stem + "_raw_debug.txt"
        print(f"  - Controlla il file di debug per vedere i dati grezzi")
        return False

    wb = Workbook()
    ws = wb.active
    ws.title = "Partite"

    # Colonne da esportare (in ordine)
    columns = [
        ("_country", "COUNTRY", 18),
        ("_league", "LEAGUE", 30),
        ("data", "DATA", 18),
        ("ora", "ORA", 18),
        ("home_team", "HOME", 25),
        ("away_team", "AWAY", 25),
        ("score_ht", "HT", 10),     # Eventuale HT unito (es. 1:0)
        ("score", "FT", 12),  # Punteggio finale unito (es. 2:1)
        ("stato", "STATE", 16),        
        ("minute", "MINUTO", 10),
        ("match_id", "MATCH ID", 20),
    ]

    # Stili
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="2B5797", end_color="2B5797", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center")
    thin_border = Border(
        left=Side(style="thin", color="CCCCCC"),
        right=Side(style="thin", color="CCCCCC"),
        top=Side(style="thin", color="CCCCCC"),
        bottom=Side(style="thin", color="CCCCCC"),
    )
    alt_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")

    # Scrivi header
    for col_idx, (key, label, width) in enumerate(columns, 1):
        cell = ws.cell(row=1, column=col_idx, value=label)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border
        ws.column_dimensions[cell.column_letter].width = width

    # Scrivi dati
    for row_idx, match in enumerate(matches, 2):
        for col_idx, (key, label, width) in enumerate(columns, 1):
            value = match.get(key, "")
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="center") if "score" in key or key == "minute" else Alignment()
            if row_idx % 2 == 0:
                cell.fill = alt_fill

    # Filtri automatici
    ws.auto_filter.ref = ws.dimensions

    # Blocca prima riga
    ws.freeze_panes = "A2"

    # Salva
    output_path = Path(filename)
    wb.save(output_path)
    print(f"\nFile salvato: {output_path.resolve()}")
    print(f"Totale partite: {len(matches)}")
    return True


# ─── Salva anche il raw per debug ────────────────────────────────────────────

def save_raw_debug(raw_text, filename="flashscore_raw_debug.txt"):
    """Salva il testo grezzo del feed per analisi/debug."""
    with open(filename, "w", encoding="utf-8") as f:
        f.write(raw_text)
    print(f"Feed grezzo salvato in: {filename}")


# ─── Main ─────────────────────────────────────────────────────────────────────

def main():
    raw = fetch_feed()

    # Salva sempre il raw per debug (utile al primo utilizzo)
    save_raw_debug(raw)

    matches = parse_feed(raw)
    export_to_excel(matches, OUTPUT_FILE)

    if not matches:
        print("\n--- PRIMI 2000 CARATTERI DEL FEED (per debug) ---")
        print(raw[:2000])
        print("--- FINE ---")


if __name__ == "__main__":
    main()
