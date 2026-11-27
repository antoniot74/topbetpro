import pandas as pd

# Elenco delle leghe TOP[cite: 3]
TOP_LEAGUES = [
    "ENGLAND: Premier League",
    "ENGLAND: Championship",
    "ENGLAND: League One",
    "ENGLAND: League Two",
    "ENGLAND: National League",
    "ENGLAND: National League North",
    "ENGLAND: National League South",
    "FRANCE: Ligue 1",
    "FRANCE: Ligue 2",
    "FRANCE: Ligue 3",
    "GERMANY: Bundesliga",
    "GERMANY: 2. Bundesliga",
    "GERMANY: 3. Liga",
    "ITALY: Serie A",
    "ITALY: Serie B",
    "ITALY: Serie C - Group A",
    "ITALY: Serie C - Group B",
    "ITALY: Serie C - Group C",
    "NETHERLANDS: Eredivisie",
    "NETHERLANDS: Eerste Divisie",
    "NETHERLANDS: Tweede Divisie",
    "PORTUGAL: Liga Portugal",
    "PORTUGAL: Liga Portugal 2",
    "SPAIN: LaLiga",
    "SPAIN: LaLiga2",
]

# Elenco completo delle leghe[cite: 3]
COMPLETO_LEAGUES = [
    "AUSTRIA: 2. Liga",
    "AUSTRIA: Bundesliga",
    "BELGIUM: Challenger Pro League",
    "BELGIUM: Jupiler Pro League",
    "CROATIA: HNL",
    "CROATIA: Prva NL",
    "CYPRUS: Cyprus League",
    "CZECH REPUBLIC: Chance Liga",
    "DENMARK: 1st Division",
    "DENMARK: Superliga",
    "EGYPT: Premier League",
    "ENGLAND: Championship",
    "ENGLAND: League One",
    "ENGLAND: League Two",
    "ENGLAND: National League",
    "ENGLAND: National League North",
    "ENGLAND: National League South",
    "ENGLAND: Premier League",
    "FRANCE: Ligue 1",
    "FRANCE: Ligue 2",
    "FRANCE: Ligue 3",
    "GERMANY: 2. Bundesliga",
    "GERMANY: 3. Liga",
    "GERMANY: Bundesliga",
    "GREECE: Super League",
    "ISRAEL: Leumit League",
    "ISRAEL: Ligat ha'Al",
    "ITALY: Serie A",
    "ITALY: Serie B",
    "ITALY: Serie C - Group A",
    "ITALY: Serie C - Group B",
    "ITALY: Serie C - Group C",
    "MOROCCO: Botola 2",
    "MOROCCO: Botola Pro",
    "NETHERLANDS: Eerste Divisie",
    "NETHERLANDS: Eredivisie",
    "NETHERLANDS: Tweede Divisie",
    "POLAND: Division 1",
    "POLAND: Division 2",
    "POLAND: Ekstraklasa",
    "PORTUGAL: Liga Portugal",
    "PORTUGAL: Liga Portugal 2",
    "ROMANIA: Liga 2",
    "ROMANIA: Superliga",
    "SCOTLAND: Championship",
    "SCOTLAND: League One",
    "SCOTLAND: League Two",
    "SCOTLAND: Premiership",
    "SERBIA: Prva Liga",
    "SERBIA: Super Liga",
    "SOUTH AFRICA: Motsepe Foundation Championship",
    "SOUTH AFRICA: Premiership",
    "SPAIN: LaLiga",
    "SPAIN: LaLiga2",
    "SWITZERLAND: Challenge League",
    "SWITZERLAND: Super League",
    "TURKEY: 1. Lig",
    "TURKEY: Super Lig",
]


def add_filter_top(df, column_name="COUNTRY AND LEAGUE"):
  """Equivalente di AddFilter_TOP: filtra il DataFrame mantenendo

  solo le leghe principali definite nell'array[cite: 3].
  """
  if column_name in df.columns:
    return df[df[column_name].isin(TOP_LEAGUES)].copy()
  return df


def add_filter_completo(df, column_name="COUNTRY AND LEAGUE"):
  """Equivalente di AddFilter_Completo: filtra il DataFrame mantenendo

  tutte le leghe incluse nell'elenco completo[cite: 3].
  """
  if column_name in df.columns:
    return df[df[column_name].isin(COMPLETO_LEAGUES)].copy()
  return df


def clear_filter(df):
  """Equivalente di ClearFilter: rimuove i filtri restituendo

  l'intero set di dati originario[cite: 3].
  """
  return df.copy()