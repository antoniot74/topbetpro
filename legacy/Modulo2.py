import pandas as pd


def clear_parsed(sheets_dict):
  """Equivalente di clearParsed: pulisce e re-inizializza i DataFrame/strutture dati

  corrispondenti ai fogli H2H, Home, Away, Table, FORM e base.
  """
  # TotalH2H e H2H (colonne A:F)
  sheets_dict["TotalH2H"] = pd.DataFrame(columns=["A", "B", "C", "D", "E", "F"])
  sheets_dict["H2H"] = pd.DataFrame(columns=["A", "B", "C", "D", "E", "F"])

  # Struttura base per Home, HomeHome, HomeAway, Away, AwayHome, AwayAway (colonne A:I)
  columns_home_away = [
      "Liga",
      "Data/Ora",
      "Home",
      "Away",
      "Home/HT1",
      "Away/HT1",
      "Home/HT2",
      "Away/HT2",
      "Home/Away",
  ]
  for sheet_name in [
      "Home",
      "HomeHome",
      "HomeAway",
      "Away",
      "AwayHome",
      "AwayAway",
  ]:
    df = pd.DataFrame(columns=columns_home_away)
    df.loc[0] = columns_home_away  # Intestazione simile alla riga 1 di Excel
    sheets_dict[sheet_name] = df

  # Table e FORM (colonne A:AC)
  table_columns = [
      "Loc",
      "Echipe",
      "MJ",
      "W",
      "D",
      "L",
      "GM",
      "GP",
      "PCT.",
      "",
      "Loc",
      "Echipe",
      "MJ",
      "W",
      "D",
      "L",
      "GM",
      "GP",
      "PCT.",
      "",
      "Loc",
      "Echipe",
      "MJ",
      "W",
      "D",
      "L",
      "GM",
      "GP",
      "PCT.",
  ]
  for sheet_name in ["Table", "FORM"]:
    df = pd.DataFrame(columns=table_columns)
    df.loc[0] = table_columns
    sheets_dict[sheet_name] = df

  # Base (colonne A:C)
  base_df = pd.DataFrame(
      columns=["Идентификатор", "Стартовый", "Текущий"]
  )
  base_df.loc[0] = ["Идентификатор", "Стартовый", "Текущий"]
  sheets_dict["base"] = base_df

  return sheets_dict


def clear_main(sheets_dict):
  """Equivalente di clearMain: pulisce e re-inizializza il foglio LISTE."""
  liste_columns = [
      "COUNTRY AND LEAGUE",
      "DATA/ORA",
      "HOME",
      "AWAY",
      "Match_ID",
      "Country_ID",
      "home_ID",
      "away_ID",
      "STUDY",
      "FT",
      "HT",
      "1",
      "X",
      "2",
      "1",
      "X",
      "2",
      "1",
      "X",
      "2",
  ]
  df = pd.DataFrame(columns=liste_columns)
  df.loc[0] = liste_columns
  sheets_dict["LISTE"] = df
  return sheets_dict


def insert_prono(sheets_dict):
  """Equivalente di Insert_PRONO: copia i dati da 'lorinzo' ad 'ARSIF'.

  In Python simulammo l'append delle righe usando pandas.
  """
  df_lorinzo = sheets_dict.get("lorinzo")
  df_arsif = sheets_dict.get("ARSIF")

  if df_lorinzo is not None and not df_lorinzo.empty:
    # Prende la riga dei dati (equivalente a DO2:FY2)
    row_data = df_lorinzo.iloc[1:2]  

    if df_arsif is None:
      df_arsif = pd.DataFrame()

    # Appende i dati in fondo al DataFrame ARSIF
    sheets_dict["ARSIF"] = pd.concat(
        [df_arsif, row_data], ignore_index=True
    )

  return sheets_dict


def filtro_p(sheets_dict):
  """Equivalente di FiltroP: esegue l'ordinamento personalizzato (CustomOrder)

  su Paese (colonna B) e Campionato / Lega (colonna C).
  """
  df = sheets_dict.get("ARSIF")
  if df is None or df.empty:
    return sheets_dict

  # Definizione delle liste di ordinamento personalizzato presenti nel VBA
  country_order = [
      "ITALY",
      "ENGLAND",
      "GERMANY",
      "SPAIN",
      "FRANCE",
      "NETHERLANDS",
      "PORTUGAL",
      "SCOTLAND",
      "SWITZERLAND",
      "BELGIUM",
      "AUSTRIA",
      "POLAND",
      "TURKEY",
      "SERBIA",
      "CROATIA",
      "DENMARK",
      "SWEDEN",
      "NORWAY",
      "WALES",
      "CYPRUS",
      "CZECH REPUBLIC",
      "GREECE",
      "SOUTH AFRICA",
      "ROMANIA",
      "MOROCCO",
      "ISRAEL",
      "EUROPE",
  ]

  league_order = [
      "Serie A",
      "Serie B",
      "Serie C - Group A",
      "Serie C - Group B",
      "Serie C - Group C",
      "Premier League",
      "Championship",
      "League One",
      "League Two",
      "National League",
      "National League North",
      "National League South",
      "Bundesliga",
      "2. Bundesliga",
      "3. Liga",
      "LaLiga",
      "LaLiga2",
      "Ligue 1",
      "Ligue 2",
      "Ligue 3",
      "Eredivisie",
      "Eerste Divisie",
      "Tweede Divisie",
      "Liga Portugal",
      "Liga Portugal 2",
      "Premiership",
      "Super League",
      "Challenge League",
      "Jupiler Pro League",
      "Challenger Pro League",
      "2. Liga",
      "Ekstraklasa",
      "Division 1",
      "Division 2",
      "Super Lig",
      "1. Lig",
      "2. Lig Red Group",
      "2. Lig White Group",
      "Super Liga",
      "Prva Liga",
      "HNL",
      "Prva NL",
      "Superliga",
      "1st Division",
      "Allsvenskan",
      "Eliteserien",
      "OBOS-ligaen",
      "Cymru Premier",
      "Cyprus League",
      "Chance Liga",
      "ChNL",
      "Motsepe Foundation Championship",
      "Liga 1",
      "Liga 2",
      "Botola Pro",
      "Botola 2",
      "Ligat ha'Al",
      "Leumit League",
      "Champions League - League phase",
      "Europa League - League phase",
      "Conference League - League phase",
  ]

  # Mappatura categorie per ordinamento personalizzato tramite chiavi categoriche di pandas
  if "B" in df.columns and "C" in df.columns:
    df["B"] = pd.Categorical(df["B"], categories=country_order, ordered=True)
    df["C"] = pd.Categorical(df["C"], categories=league_order, ordered=True)

    # Conversione della colonna data (colonna D) in datetime per ordinamento corretto
    if "D" in df.columns:
      df["D"] = pd.to_datetime(df["D"], format="%d/%m/%Y", errors="coerce")

    # Ordinamento per B, C, D ed E
    sort_cols = [
        c
        for c in ["B", "C", "D", "E"]
        if c in df.columns
    ]
    df = df.sort_values(by=sort_cols, ascending=[True, True, True, True])

  sheets_dict["ARSIF"] = df
  return sheets_dict


def ordina_dati_calcio_finale(sheets_dict, sheet_name="Sheet1"):
  """Equivalente di OrdinaDatiCalcio_Finale: converte le date e ordina il foglio

  attivo per Data (colonna D) e Ora/Altro (colonna E).
  """
  df = sheets_dict.get(sheet_name)
  if df is None or df.empty:
    return sheets_dict

  # Converte la colonna D in formato data italiana
  if "D" in df.columns:
    df["D"] = pd.to_datetime(df["D"], errors="coerce")

  # Ordinamento basato sulle colonne D ed E in ordine ascendente
  sort_cols = [c for c in ["D", "E"] if c in df.columns]
  if sort_cols:
    df = df.sort_values(by=sort_cols, ascending=True)

  sheets_dict[sheet_name] = df
  return sheets_dict