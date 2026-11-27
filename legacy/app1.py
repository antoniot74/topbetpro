import re
from datetime import datetime, timedelta
from pathlib import Path
from flask import Flask, jsonify, render_template, request, send_file
import pandas as pd
import requests
import sys
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

app = Flask(__name__)

HEADERS = {"X-Fsign": "SW9D1eZo"}
SOURCES = {
    1: ("flashscore.com/", "_en_1_"),
    2: ("soccer24.com/", "_en_1_"),
    3: ("flashfootball.com/", "_en_1_"),
    4: ("flashscorekz.com/", "_en_1_"),
    5: ("livescore.in/ru/", "_ru_1"),
    6: ("livesport.com/ru/", "_ru_1"),
}
OUTPUT_FILE = "partite_flashscore.xlsx"


def get_score_ht(home_ht, away_ht, home_st, away_st):
    """Converte i dati ed esegue la sottrazione tra score complessivo e 2° tempo per ottenere il 1° tempo (HT)."""

    def v_val(val):
        try:
            return (
                float(val) if val is not None and str(val).strip() != "" else 0.0
            )
        except (ValueError, TypeError):
            return 0

    new_home_ht = int(v_val(home_ht) - v_val(home_st))
    new_away_ht = int(v_val(away_ht) - v_val(away_st))

    return new_home_ht, new_away_ht


def fetch_data(url):
  try:
    response = requests.get(url, headers=HEADERS, timeout=10)
    response.raise_for_status()
    return response.text
  except requests.exceptions.RequestException as e:
          print(f"Errore di connessione a {url}: {e}")
          return ""
  
def get_source_url(sourcer_id):
    return SOURCES.get(sourcer_id, ("flashscore.com/", "_en_1_"))

# ─── Parsing Partite e Dati ───────────────────────────────────────────────────

def get_matches(dayzone, timezone_offset, sourcer_id=1):
    """Scarica ed estrae le partite dal feed grezzo di Flashscore."""
    sourcer, suffix = get_source_url(sourcer_id)
    url = f"https://www.{sourcer}x/feed/f_1_{dayzone}_{timezone_offset}_ru_1"
  
    raw_data = fetch_data(url)
    if not raw_data:
        return pd.DataFrame()

    fs_rows = raw_data.split("¬~")
    matches_list = []
    tour_name, home_name, country_id, tour_id = "", "", "", ""

    for row in fs_rows:
        fs_row = row.split("¬")
        if not fs_row or not fs_row[0]:
            continue

        fs_index = fs_row[0].split("÷")
        fs_index_name = fs_index[0] if len(fs_index) > 0 else ""

        if fs_index_name == "ZA":
            tour_name, home_name = "", ""
            for part in fs_row:
                p = part.split("÷")
                if len(p) > 1:
                    if p[0] == "ZA": 
                       tour_name = p[1]
                    elif p[0] == "ZB": 
                       country_id = p[1]
                    elif p[0] == "ZC": 
                       tour_id = p[1]
        elif fs_index_name == "AA":
            match_id, date_match, ora_match, status_game_code = "", "", "", ""
            home_s1, away_s1, home_s2, away_s2 = 0, 0, 0, 0
            status_game = ""

            for part in fs_row:
                 p = part.split("÷")
                 if len(p) > 1: 
                    key, val = p[0], p[1]
                    if key == "AA":
                        match_id = val
                    elif key == "AD":
                        dt = datetime.fromtimestamp(int(val)) + timedelta(
                        hours=timezone_offset)
                        date_match = dt.strftime("%d/%m/%Y")
                        ora_match = dt.strftime("%H:%M")
                    elif key == "AE":
                        home_name = re.sub(r"\s\(...\)", "", val)
                    elif key == "AF":
                        away_name = re.sub(r"\s\(...\)", "", val)
                    elif key == "AB":
                        status_game = val
                    elif key == "AC":
                        status_game_code = val
                    elif key == "AT":
                        home_s1 = int(val)
                    elif key == "AU":
                        away_s1 = int(val)
                    elif key == "BC":
                        home_s2 = int(val)
                    elif key == "BD":
                        away_s2 = int(val)

            home_s1, away_s1 = get_score_ht(home_s1, away_s1, home_s2, away_s2)
            status_text = ""
            score_ft = ""
            score_ht = ""
            status_text = status_game_code
            if status_game_code == "4":
                status_text = "Posticipata"
            elif status_game_code == "5":
                status_text = "Cancellata"
            elif status_game_code == "9":
                status_text = "Rinviata"
            elif status_game_code == "12":
                status_text = "Da confermare"
            elif status_game_code == "13":
                status_text = "Sconosciuto"

            score_ft, score_ht = "", ""
            if status_game == "3" and status_game_code in ["3", "10", "11"]:
                score_ft = (f"{home_s1 + home_s2} : {away_s1 + away_s2}")
                score_ht = f"{home_s1} : {away_s1}"

            if tour_name and home_name:
                parti = tour_name.split(":", 1)
                matches_list.append({
                    "Country": parti[0].strip(),
                    "League": parti[1].strip() if len(parti) > 1 else "",
                    "Date": date_match,
                    "Ora": ora_match,
                    "Home": home_name,
                    "Away": away_name,
                    "MatchID": match_id,
                    "CountryID": country_id,
                    "Status": status_text,
                    "ScoreFT": score_ft,
                    "ScoreHT": score_ht,
                    "TourID": tour_id,
            })

    df = pd.DataFrame(matches_list)
    if not df.empty and "Date" in df.columns and "Ora" in df.columns:
        df["TempDatetime"] = pd.to_datetime(
            df["Date"] + " " + df["Ora"], format="%d/%m/%Y %H:%M", errors="coerce"
        )
        df = df.sort_values(by="TempDatetime", ascending=True).drop(
        columns=["TempDatetime"]
    )
    return df


def export_to_excel(df: pd.DataFrame, filename: str = "partite.xlsx"):
  if df.empty:
    return False
  matches = df.to_dict(orient="records")
  wb = Workbook()
  ws = wb.active
  ws.title = "Partite"
  columns = [
      ("Country", "COUNTRY", 20),
      ("League", "LEAGUE", 35),
      ("Date", "DATA", 15),
      ("Ora", "ORA", 8),
      ("Home", "HOME", 25),
      ("Away", "AWAY", 25),
      ("ScoreHT", "HT", 12),
      ("ScoreFT", "FT", 12),
      ("Status", "STATE", 16),
      ("MatchID", "MATCH ID", 20),
  ]
  header_font = Font(bold=True, color="FFFFFF", size=11)
  header_fill = PatternFill(
      start_color="2B5797", end_color="2B5797", fill_type="solid"
  )
  header_align = Alignment(horizontal="center", vertical="center")
  thin_border = Border(
      left=Side(style="thin", color="CCCCCC"),
      right=Side(style="thin", color="CCCCCC"),
      top=Side(style="thin", color="CCCCCC"),
      bottom=Side(style="thin", color="CCCCCC"),
  )
  alt_fill = PatternFill(
      start_color="F2F2F2", end_color="F2F2F2", fill_type="solid"
  )

  for col_idx, (_, label, width) in enumerate(columns, 1):
    cell = ws.cell(row=1, column=col_idx, value=label)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = header_align
    cell.border = thin_border
    ws.column_dimensions[cell.column_letter].width = width

  for row_idx, match in enumerate(matches, 2):
    for col_idx, (key, _, _) in enumerate(columns, 1):
      cell = ws.cell(row=row_idx, column=col_idx, value=match.get(key, ""))
      cell.border = thin_border
      if key in ["ScoreFT", "ScoreHT", "Date", "Status"]:
        cell.alignment = Alignment(horizontal="center")
      else:
        cell.alignment = Alignment(horizontal="left")
      if row_idx % 2 == 0:
        cell.fill = alt_fill

  ws.auto_filter.ref = ws.dimensions
  ws.freeze_panes = "A2"
  wb.save(filename)
  return True


@app.route("/")
def index():
  return render_template("index.html")


@app.route("/api/run", methods=["POST"])
def run_script():
  data = request.json or {}
  dayzone = int(data.get("dayzone", 0))
  timezone_offset = int(data.get("timezone_offset", 1))

  df = get_matches(dayzone=dayzone, timezone_offset=timezone_offset, sourcer_id=1)
  if not df.empty:
    export_to_excel(df, OUTPUT_FILE)
    matches = df.to_dict(orient="records")
    return jsonify({"success": True, "count": len(matches), "matches": matches})
  return jsonify({"success": True, "count": 0, "matches": []})


@app.route("/download")
def download():
  path = Path(OUTPUT_FILE)
  if path.exists():
    return send_file(path, as_attachment=True)
  return "File non trovato", 404


if __name__ == "__main__":
  app.run(debug=True, port=5000)