import re
from datetime import datetime, timedelta
import requests
import pandas as pd

HEADERS = {"X-Fsign": "SW9D1eZo"}

SOURCES = {
    1: ("flashscore.com/", "_en_1_"),
    2: ("soccer24.com/", "_en_1_"),
    3: ("flashfootball.com/", "_en_1_"),
    4: ("flashscorekz.com/", "_en_1_"),
    5: ("livescore.in/ru/", "_ru_1"),
    6: ("livesport.com/ru/", "_ru_1"),
}

def get_score_ht(home_ht, away_ht, home_st, away_st):
    """
    Converte in float (gestendo eventuali stringhe con decimali come '4.0'),
    esegue la sottrazione e restituisce il risultato come stringa.
    """
    def v_val(val):
        try:
            # Converte prima in float per gestire correttamente '4.0', '2', ecc.
            return float(val) if val is not None and str(val).strip() != "" else 0.0
        except (ValueError, TypeError):
            return 0.0

    # Esegue il calcolo usando i float e riconverte in stringa
    new_home_ht = int(home_ht) - int(home_st)
    new_away_ht = int(away_ht) - int(away_st)
    
    return new_home_ht, new_away_ht

# Esempio di utilizzo:
# home_ht, away_ht = get_score_ht("3", "2", "1", "0")

def fetch_data(url):
  """Effettua la richiesta HTTP con l'header personalizzato."""
  try:
    response = requests.get(url, headers=HEADERS)
    response.raise_for_status()
    return response.text
  except requests.exceptions.RequestException as e:
    print(f"Errore di connessione a {url}: {e}")
    return ""


def get_source_url(sourcer_id):
  return SOURCES.get(sourcer_id, ("flashscore.com/", "_en_1_"))


def get_matches(dayzone, timezone_offset, sourcer_id):
  """Equivalente della logica getMS in VBA per scaricare le partite."""
  sourcer, suffix = get_source_url(sourcer_id)
  url = f"https://www.{sourcer}x/feed/f_1_{dayzone}_{timezone_offset}_ru_1"

  raw_data = fetch_data(url)
  if not raw_data:
    return pd.DataFrame()

  fs_rows = raw_data.split("¬~")
  matches_list = []

  tour_name = ""
  home_name = ""
  country_id = ""
  tour_id = ""

  for row in fs_rows:
    fs_row = row.split("¬")
    if not fs_row:
      continue

    fs_index = fs_row[0].split("÷")
    fs_index_name = fs_index[0] if len(fs_index) >  1 else ""
    fs_index_value = fs_index[1] if len(fs_index) > 1 else ""

    if fs_index_name == "ZA":
      tour_name = ""
      home_name = ""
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
      match_id = ""
      date_match = ""
      status_game = ""
      status_game_code = ""
      home_scored_first = 0
      away_scored_first = 0
      home_scored_second = 0
      away_scored_second = 0

      for part in fs_row:
        p = part.split("÷")
        if len(p) > 1:
          key, val = p[0], p[1]
          if key == "AA":
            match_id = val
          elif key == "AD":
            dt = datetime.fromtimestamp(int(val)) + timedelta(hours=timezone_offset)
            date_match = dt.strftime("%d/%m/%Y %H:%M")
          elif key == "AE":
            home_name = re.sub(r"\s\(...\)", "", val)
          elif key == "AF":
            away_name = re.sub(r"\s\(...\)", "", val)
          elif key == "AB":
            status_game = val
          elif key == "AC":
            status_game_code = val
          elif key == "AT":
            home_scored_first = int(val)
          elif key == "AU":
            away_scored_first = int(val)
          elif key == "BC":
            home_scored_second = int(val)
          elif key == "BD":
            away_scored_second = int(val)

      home_scored_first, away_scored_first = get_score_ht(
        home_scored_first, 
        away_scored_first, 
        home_scored_second, 
        away_scored_second
      )


      status_text = ""
      if status_game_code == "4":
        status_text = "Post."
      elif status_game_code == "5":
        status_text = "Canc."
      elif status_game_code == "9":
        status_text = "Camb."

      score_ft = ""
      score_ht = ""
      if status_game == "3" and status_game_code in ["3", "10", "11"]:
        score_ft = f"{home_scored_first + home_scored_second} : {away_scored_first + away_scored_second}"        
        score_ht = f"{home_scored_first} : {away_scored_first}"

      if tour_name and home_name:
        matches_list.append({
            "Tournament": tour_name,
            "Date": date_match,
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
  if not df.empty and "Date" in df.columns:
    df = df.sort_values(by="Date", ascending=True)
  return df


def get_odds(dayzone, timezone_offset):
  """Equivalente della logica getOdds in Python."""
  url = f"https://www.livescore.in/ru/x/feed/fo_1_{dayzone}_{timezone_offset}_ru_1_0"
  raw_data = fetch_data(url)
  if not raw_data:
    return {}

  odds_data = {}

  # Estrazione quote 1X2 (Bet365)
  match_1x2 = re.search(
      r"block-1x2-ft.*?bookmaker.*?bet365(.*?)odds-wrap.*?alt=\"(.*?)\">(.*?)<\/span>.*?odds-wrap.*?alt=\"(.*?)\">(.*?)<\/span>.*?odds-wrap.*?alt=\"(.*?)\">(.*?)<\/span>",
      raw_data,
      re.DOTALL,
  )
  if match_1x2:
    odds_data["1"] = match_1x2.group(3).strip()
    odds_data["X"] = match_1x2.group(5).strip()
    odds_data["2"] = match_1x2.group(7).strip()

  # Estrazione Over/Under 2.5
  match_ou = re.search(
      r"odds_ou_2.5.*?bookmaker.*?bet365(.*?)odds-wrap.*?alt=\"(.*?)\">(.*?)<\/span>.*?odds-wrap.*?alt=\"(.*?)\">(.*?)<\/span>",
      raw_data,
      re.DOTALL,
  )
  if match_ou:
    odds_data["Over_2.5"] = match_ou.group(3).strip()
    odds_data["Under_2.5"] = match_ou.group(5).strip()

  return odds_data


def get_table(match_id, sourcer_id, table_type="table_overall"):
  """Equivalente della funzione getTable in VBA."""
  table_indices = {
      "table_overall": (1, "0"),
      "table_home": (2, "0"),
      "table_away": (3, "0"),
      "form_overall": (5, "0"),
      "form_home": (8, "0"),
      "form_away": (9, "0"),
  }

  table_index, my_temper = table_indices.get(table_type, (1, "0"))
  sourcer, _ = get_source_url(sourcer_id)
  url = f"https://www.{sourcer}x/feed/df_to_1_{match_id}_{table_index}"

  raw_data = fetch_data(url)
  if not raw_data:
    return []

  fs_rows = raw_data.split("¬~")
  table_results = []
  temper = False

  for row in fs_rows:
    fs_row = row.split("¬")
    fs_index = fs_row[0].split("÷")
    fs_index_name = fs_index[0] if len(fs_index) > 1 else ""
    fs_index_value = fs_index[1] if len(fs_index) > 1 else ""

    if fs_index_name == "ETI":
      temper = fs_index_value == my_temper

    elif fs_index_name == "TR" and temper:
      game_dict = {}
      for part in fs_row:
        p = part.split("÷")
        if len(p) > 1:
          key, val = p[0], p[1]
          if key == "TR":
            game_dict["pos"] = val
          elif key == "TN":
            game_dict["team"] = val
          elif key == "TM":
            game_dict["matches"] = val
          elif key in ["TWR", "OUO"]:
            game_dict["wins"] = val
          elif key in ["TDR", "OUU"]:
            game_dict["draws"] = val
          elif key == "TLR":
            game_dict["losses"] = val
          elif key == "TG":
            gols = val.split(":")
            game_dict["goals_for"] = gols[0]
            game_dict["goals_against"] = gols[1] if len(gols) > 1 else "0"
          elif key == "TP":
            game_dict["points"] = val

      if game_dict:
        table_results.append(game_dict)

  return table_results

if __name__ == "__main__":
    print("Avvio dello script...")
    # Sostituisci i valori con una data valida (es. "20260606")
    risultato = get_matches(dayzone="0", timezone_offset=1, sourcer_id=1)
    print("Finito! Partite trovate:", len(risultato))