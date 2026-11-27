import re
import requests
import pandas as pd

HEADERS = {"X-Fsign": "SW9D1eZo"}


def download_site(site):
  """Equivalente di Download_site: effettua una richiesta HTTP GET."""
  try:
    response = requests.get(site, headers=HEADERS)
    response.raise_for_status()
    return response.text
  except requests.exceptions.RequestException as e:
    print(f"Errore di download da {site}: {e}")
    return ""


def parse_corner_table(html_content, pattern_key):
  """Estrae e formatta i dati della tabella in DataFrame di 12 colonne,

  rispecchiando la logica di parsing di T1, T2 e T3 nel VBA.
  """
  # 1. Trova l'ID del tab/pulsante corrispondente (es. 'T MC', 'COR F', 'COR A')
  button_match = re.search(
      rf"{pattern_key}.*?sheet-button-(.*?)'", html_content
  )
  if not button_match:
    return pd.DataFrame()

  tabless = button_match.group(1)

  # 2. Estrae il blocco della tabella corrispondente all'ID
  table_match = re.search(
      rf'div id="{tabless}"(.*?)</table>', html_content, re.DOTALL
  )
  if not table_match:
    return pd.DataFrame()

  table_html = table_match.group(1)

  # 3. Estrae tutte le celle <td>
  cells = re.findall(r"<td[^>]*>(.*?)<\/td>", table_html, re.DOTALL)
  if len(cells) <= 24:
    return pd.DataFrame()

  # Salta i primi 24 elementi (come nel VBA: For m1 = 24 To cntx2 - 1)
  data_cells = cells[24:]

  rows = []
  current_row = []

  for cell in data_cells:
    clean_cell = cell.strip()
    if clean_cell != "":
      current_row.append(clean_cell)
      if len(current_row) == 12:
        rows.append(current_row)
        current_row = []

  # Se l'ultima riga è incompleta, la riempie o la scarta
  if current_row:
    while len(current_row) < 12:
      current_row.append("")
    rows.append(current_row)

  return pd.DataFrame(rows)


def get_ms_corner(settings_url):
  """Equivalente di getMS_Corner: scarica la pagina principale,

  estrae l'iframe e raccoglie i dati per T1 (Match), T2 (Corner Casa) e T3 (Corner Trasferta).
  """
  # Scarica la pagina principale
  main_html = download_site(settings_url)
  if not main_html:
    return {}, False

  # Trova l'URL dell'iframe dai dati originali
  iframe_match = re.search(r'<iframe\s+.*?data-orig-src="(.*?)"', main_html)
  if not iframe_match:
    return {}, False

  g_table = iframe_match.group(1)

  # Scarica il contenuto dell'iframe
  iframe_html = download_site(g_table)
  if not iframe_html:
    return {}, False

  # Estrazione dei tre dataset corrispondenti a T1, T2, T3
  df_t1 = parse_corner_table(iframe_html, "T MC")
  df_t2 = parse_corner_table(iframe_html, "COR F")
  df_t3 = parse_corner_table(iframe_html, "COR A")

  results = {"T1": df_t1, "T2": df_t2, "T3": df_t3}

  return results, True