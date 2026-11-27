"""
Riversa nel database le partite già raccolte negli archivi JSON di output/.

Perché serve: il programma scrive nel database solo le partite che estrae da
oggi in poi, mentre gli archivi su disco contengono anche i giorni passati. Gli
archivi si sovrappongono (uno per giorno, più quelli a intervallo di date),
quindi la stessa partita può comparire in più file con i risultati aggiornati
nel tempo: qui si leggono tutti in ordine di "aggiornato" e si tiene l'ultimo
stato visto per ogni partita (MatchID + data).

La scrittura usa lo stesso upsert del programma, quindi rilanciare l'import è
sicuro: le partite già presenti vengono aggiornate, non duplicate, e le
partizioni degli anni mancanti si creano da sole in base alle date lette.

Uso:
    python importa_archivio.py              # archivi in output/
    python importa_archivio.py altra_cartella
"""

import json
import sys
from collections import Counter
from pathlib import Path

import psycopg

from db_partite import NOME_TABELLA, _righe, salva, url_database

CARTELLA_PREDEFINITA = "output"


def leggi_archivi(cartella: Path):
    """
    Partite degli archivi della cartella, con l'ultimo stato per ogni partita.

    Restituisce (numero di file, righe lette, partite distinte): le righe senza
    MatchID o senza data non sono storicizzabili e vengono scartate più avanti
    dalla stessa conversione usata per il salvataggio.
    """
    percorsi = list(cartella.glob("archivio_partite_*.json"))
    if not percorsi:
        return 0, 0, {}

    # L'ordine conta: l'archivio aggiornato più di recente deve finire per ultimo,
    # così il suo stato sovrascrive quello degli archivi più vecchi.
    caricati = []
    for percorso in percorsi:
        try:
            dati = json.loads(percorso.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as errore:
            print(f"[import] {percorso.name} illeggibile, saltato: {errore}", file=sys.stderr)
            continue
        caricati.append((dati.get("aggiornato") or "", percorso, dati))
    caricati.sort(key=lambda voce: voce[0])

    lette = 0
    partite = {}
    for _, percorso, dati in caricati:
        righe_file = dati.get("partite") or []
        lette += len(righe_file)
        for partita in righe_file:
            chiave = (
                str(partita.get("MatchID") or "").strip(),
                str(partita.get("Date") or "").strip(),
            )
            partite[chiave] = partita

    return len(caricati), lette, partite


def main(argv=None) -> int:
    argomenti = sys.argv[1:] if argv is None else argv
    cartella = Path(argomenti[0] if argomenti else CARTELLA_PREDEFINITA)

    url = url_database()
    if not url:
        print(
            "DATABASE_URL non impostata: nessun database su cui importare.\n"
            "Esempio: setx DATABASE_URL \"postgresql://utente:password@host/db?sslmode=require\""
        )
        return 1

    if not cartella.is_dir():
        print(f"Cartella non trovata: {cartella}")
        return 1

    file_letti, righe_lette, partite = leggi_archivi(cartella)
    if not file_letti:
        print(f"Nessun archivio archivio_partite_*.json in {cartella}")
        return 1

    # Le righe senza ID o senza data vengono scartate da _righe: qui si contano
    # per poterle dichiarare nel riepilogo.
    valide = [p for (match_id, data), p in partite.items() if match_id and data]
    scartate = len(partite) - len(valide)

    try:
        with psycopg.connect(url, connect_timeout=10) as conn:
            with conn.cursor() as cur:
                cur.execute(f"select count(*) from {NOME_TABELLA}")
                prima = cur.fetchone()[0]
                cur.execute(
                    f"select match_id || '|' || data_partita::text from {NOME_TABELLA}"
                )
                esistenti = {riga[0] for riga in cur.fetchall()}
    except psycopg.Error as errore:
        print(f"[import] connessione al database non riuscita: {errore}")
        return 1

    righe = _righe(valide)
    nuove = [riga for riga in righe if f"{riga[0]}|{riga[2].isoformat()}" not in esistenti]

    try:
        scritte = salva(valide, url)
    except psycopg.Error as errore:
        print(f"[import] scrittura non riuscita: {errore}")
        return 1

    with psycopg.connect(url, connect_timeout=10) as conn:
        with conn.cursor() as cur:
            cur.execute(f"select count(*), min(data_partita), max(data_partita) from {NOME_TABELLA}")
            totale, minima, massima = cur.fetchone()
            cur.execute(
                f"select stagione, count(*) from {NOME_TABELLA} group by 1 order by 1"
            )
            per_stagione = cur.fetchall()

    print(f"Archivi letti: {file_letti} da {cartella}")
    print(f"Righe lette: {righe_lette}")
    print(f"Partite distinte: {len(valide)} (scartate senza ID o data: {scartate})")
    print(f"Nuove: {len(nuove)} | aggiornate: {len(righe) - len(nuove)} | inviate: {scritte}")
    print(f"Prima dell'import: {prima} righe -> ora: {totale} (dal {minima} al {massima})")
    print("Nuove righe per stagione:")
    nuove_per_stagione = sorted(Counter(riga[1] for riga in nuove).items())
    if not nuove_per_stagione:
        print("  nessuna: tutte le partite erano già presenti")
    for stagione_nome, quante in nuove_per_stagione:
        print(f"  {stagione_nome}: {quante}")
    print("Totale nel database per stagione:")
    for stagione_nome, quante in per_stagione:
        print(f"  {stagione_nome}: {quante}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
