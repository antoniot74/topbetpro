import html
import sys
import time
import webbrowser
from pathlib import Path

import pandas as pd

from flashscore_core import (
    TEMA_CLI,
    ULTIMI_INCONTRI,
    aggiungi_posizioni,
    aggiungi_quote,
    nome_con_posizione,
    testo_badge,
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

# ─── Configurazione ───────────────────────────────────────────────────────────

# I file generati finiscono in output/ con l'intervallo di date nel nome
# (es. output/partite_flashscore_2026-11-23.xlsx): il nome viene costruito da
# nome_output in flashscore_core, così run diverse non si sovrascrivono.


# ─── Funzioni di Supporto e Network ──────────────────────────────────────────


def get_matches(dayzone, timezone_offset, sourcer_id):
    """Scarica il feed del giorno e lo trasforma in DataFrame ordinato per orario."""
    url = url_feed_giorno(dayzone, timezone_offset, sourcer_id)
    raw_data = fetch_data(url, silent=False)
    return ordina_per_orario(pd.DataFrame(estrai_partite(raw_data, timezone_offset)))


def aggiungi_ciclo_ultimi_6(df: pd.DataFrame, timezone_offset: int = 1) -> pd.DataFrame:
    """
    Popola Ciclo6_Home e Ciclo6_Away con gli ultimi ULTIMI_INCONTRI risultati
    (in casa e fuori casa) delle due squadre, per ogni incontro del DataFrame,
    più i Dettagli6_Home/Dettagli6_Away dei tooltip dei badge. Le richieste sono
    sequenziali, con una piccola pausa per non sovraccaricare il feed.
    """
    if df.empty:
        return df

    cicli = []
    totale = len(df)

    for idx, (_, row) in enumerate(df.iterrows(), 1):
        seq_h, seq_a, det_h, det_a = get_ultimi_6_incontri(
            match_id=row["MatchID"],
            home_team=row["Home"],
            away_team=row["Away"],
            timezone_offset=timezone_offset,
            debug=(idx == 1),
        )
        cicli.append((seq_h, seq_a, det_h, det_a))

        if idx % 25 == 0 or idx == totale:
            print(f"Elaborate {idx}/{totale} partite... (ultimo: {row['Home']} [{seq_h}] vs {row['Away']} [{seq_a}])")

        time.sleep(0.10)

    # Una quadrupla (sequenze + dettagli) per riga, nello stesso ordine del DataFrame
    (
        df["Ciclo6_Home"],
        df["Ciclo6_Away"],
        df["Dettagli6_Home"],
        df["Dettagli6_Away"],
    ) = zip(*cicli)
    return df


def carica_partite(dayzone, timezone_offset, sourcer_id):
    """
    Partite del giorno con la cronologia V/P/S, prese dall'archivio quando c'è.

    Alla prima esecuzione della giornata l'archivio viene costruito (una
    richiesta per partita); alle successive si riscarica solo il feed del giorno
    e si aggiornano i risultati. Le partite che nell'archivio non ci sono ancora
    vengono completate al volo, così non restano senza cronologia.
    """
    percorso = percorso_archivio(dayzone, dayzone, "cli")
    archivio, creato = carica_archivio(percorso, timezone_offset, sourcer_id)
    feed = get_matches(dayzone, timezone_offset, sourcer_id)

    if archivio is None:
        print(
            f"Nessun archivio di oggi: estrazione completa degli ultimi "
            f"{ULTIMI_INCONTRI} incontri per {len(feed)} partite..."
        )
        df = aggiungi_ciclo_ultimi_6(feed, timezone_offset)
        partite = aggiungi_posizioni(df.to_dict(orient="records"), sourcer_id)
        scrivi_archivio(percorso, partite, creato, timezone_offset, sourcer_id)
        return ordina_per_orario(pd.DataFrame(partite))

    partite, nuove = unisci_feed(archivio, feed.to_dict(orient="records"))
    if nuove:
        print(f"{len(nuove)} partite nuove rispetto all'archivio: ne estraggo lo storico...")
        completate = {
            p["MatchID"]: p
            for p in aggiungi_ciclo_ultimi_6(
                pd.DataFrame(nuove), timezone_offset
            ).to_dict(orient="records")
        }
        partite = [completate.get(p.get("MatchID"), p) for p in partite]

    # La classifica cambia con i risultati: la rileggo a ogni richiamo invece
    # di riusare le posizioni salvate nell'archivio
    partite = aggiungi_posizioni(partite, sourcer_id)

    # Le quote (apertura e attuali) cambiano di continuo: si richiedono a ogni
    # estrazione, non si leggono dall'archivio
    print("Lettura delle quote 1X2 (apertura e attuali)...")
    partite = aggiungi_quote(partite)

    # Archivio aggiornato con gli ultimi risultati, non solo con quelli delle 6:00
    scrivi_archivio(percorso, partite, creato, timezone_offset, sourcer_id)
    return ordina_per_orario(pd.DataFrame(partite))


# ─── Esportazione Excel con OpenPyXL ──────────────────────────────────────────


def export_to_excel(df: pd.DataFrame, filename: Path) -> bool:
    """Salva le partite su Excel (logica e colonne condivise in flashscore_core)."""
    if not scrivi_excel(df, filename, TEMA_CLI):
        print("Nessuna partita trovata. Il file Excel non verrà generato.")
        return False

    print(f"\nFile Excel salvato con successo: {Path(filename).resolve()}")
    print(f"Totale partite esportate: {len(df)}")
    return True


CLASSI_BADGE = {"V": "badge-v", "P": "badge-p", "S": "badge-s"}


def formatta_ciclo_html(sequenza: str, dettagli=None) -> str:
    """
    Trasforma la stringa V-P-S in badge HTML colorati (Verde, Giallo, Rosso).

    Ogni badge porta nel 'title' il risultato dell'incontro con le due squadre e
    la data: il browser lo mostra al passaggio del mouse.
    """
    if not sequenza:
        return '<span class="empty">-</span>'

    dettagli = dettagli if isinstance(dettagli, list) else []
    badge_html = []
    for i, esito in enumerate(str(sequenza).split("-")):
        esito = esito.strip()
        titolo = ""
        if i < len(dettagli):
            # &#10; = a capo nel tooltip nativo del browser
            testo = html.escape(testo_badge(dettagli[i]), quote=True).replace(
                "\n", "&#10;"
            )
            titolo = f' title="{testo}"'
        classe = CLASSI_BADGE.get(esito, "")
        badge_html.append(
            f'<span class="badge {classe}"{titolo}>{html.escape(esito)}</span>'
        )

    return "".join(badge_html)


def export_to_html(df: pd.DataFrame, filename: Path):
    """Genera una pagina web HTML interattiva con filtri e badge colorati."""
    if df.empty:
        return False

    righe_html = []
    countries = sorted(df["Country"].dropna().unique().tolist())

    for _, row in df.iterrows():
        country = html.escape(str(row.get("Country", "")))
        league = html.escape(str(row.get("League", "")))
        date_str = html.escape(str(row.get("Date", "")))
        ora_str = html.escape(str(row.get("Ora", "")))
        # La posizione in classifica sta accanto al nome, come in Excel
        home_str = html.escape(
            nome_con_posizione(str(row.get("Home", "")), row.get("PosHome", ""))
        )
        away_str = html.escape(
            nome_con_posizione(str(row.get("Away", "")), row.get("PosAway", ""))
        )
        # Ultimi ULTIMI_INCONTRI esiti: squadra di casa, poi squadra ospite
        ciclo_h = formatta_ciclo_html(
            row.get("Ciclo6_Home", ""), row.get("Dettagli6_Home")
        )
        ciclo_a = formatta_ciclo_html(
            row.get("Ciclo6_Away", ""), row.get("Dettagli6_Away")
        )
        score_ht = html.escape(str(row.get("ScoreHT", "")))
        score_ft = html.escape(str(row.get("ScoreFT", "")))
        status_str = html.escape(str(row.get("Status", "")))
        # Quote 1X2: attuali e di apertura, vuote quando il bookmaker non le ha
        quote_celle = "".join(
            f'<td class="center">{html.escape(str(row.get(campo, "")))}</td>'
            for campo in (
                "Quota1", "QuotaX", "Quota2", "Apertura1", "AperturaX", "Apertura2"
            )
        )

        righe_html.append(f"""
        <tr data-country="{country}">
            <td>{country}</td>
            <td>{league}</td>
            <td class="center">{date_str}</td>
            <td class="center">{ora_str}</td>
            <td class="bold">{home_str}</td>
            <td class="bold">{away_str}</td>
            {quote_celle}
            <td class="center">{ciclo_h}</td>
            <td class="center">{ciclo_a}</td>
            <td class="center">{score_ht}</td>
            <td class="center bold">{score_ft}</td>
            <td class="center">{status_str}</td>
        </tr>
        """)

    options_country = "".join(
        f'<option value="{html.escape(c)}">{html.escape(c)}</option>' for c in countries
    )

    html_content = f"""<!DOCTYPE html>
<html lang="it">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Partite Flashscore - Ultimi {ULTIMI_INCONTRI} Incontri (Casa + Trasferta)</title>
    <style>
        body {{ font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; margin: 20px; background: #f4f6f9; color: #222; }}
        h1 {{ color: #2B5797; margin-bottom: 12px; font-size: 22px; }}
        .controls {{ display: flex; gap: 12px; margin-bottom: 16px; flex-wrap: wrap; align-items: center; }}
        input, select {{ padding: 8px 12px; border: 1px solid #ccc; border-radius: 6px; font-size: 14px; }}
        input {{ width: 280px; }}
        .counter {{ font-size: 14px; color: #555; margin-left: auto; }}
        .table-wrap {{ overflow-x: auto; background: #fff; border-radius: 8px; box-shadow: 0 2px 6px rgba(0,0,0,0.08); }}
        table {{ width: 100%; border-collapse: collapse; font-size: 13px; }}
        th {{ background: #2B5797; color: #fff; padding: 10px 8px; position: sticky; top: 0; text-align: left; }}
        th.center, td.center {{ text-align: center; }}
        td {{ padding: 8px; border-bottom: 1px solid #e6e6e6; white-space: nowrap; }}
        tr:nth-child(even) {{ background: #f9fbfd; }}
        tr:hover {{ background: #eef4fc; }}
        .bold {{ font-weight: 600; }}
        .badge {{ display: inline-block; width: 20px; height: 20px; line-height: 20px; text-align: center; border-radius: 4px; font-weight: 700; font-size: 11px; margin: 0 2px; color: #fff; }}
        .badge-v {{ background-color: #16a34a; }} /* Verde intenso: Vittoria */
        .badge-p {{ background-color: #eab308; color: #111; }} /* Giallo: Pareggio */
        .badge-s {{ background-color: #dc2626; }} /* Rosso intenso: Sconfitta */
        .empty {{ color: #999; }}
    </style>
</head>
<body>
    <h1>Partite Flashscore &mdash; Ultimi {ULTIMI_INCONTRI} Incontri Totali di Ogni Squadra (V-P-S)</h1>
    <div class="controls">
        <input type="text" id="searchInput" placeholder="Cerca squadra o campionato..." onkeyup="filtraTabella()">
        <select id="countryFilter" onchange="filtraTabella()">
            <option value="">Tutti i Paesi</option>
            {options_country}
        </select>
        <span class="counter" id="rowCounter">Partite visibili: {len(df)}</span>
    </div>
    <div class="table-wrap">
        <table id="matchesTable">
            <thead>
                <tr>
                    <th>COUNTRY</th>
                    <th>LEAGUE</th>
                    <th class="center">DATA</th>
                    <th class="center">ORA</th>
                    <th>HOME</th>
                    <th>AWAY</th>
                    <th class="center">QUOTA 1</th>
                    <th class="center">QUOTA X</th>
                    <th class="center">QUOTA 2</th>
                    <th class="center">APERTURA 1</th>
                    <th class="center">APERTURA X</th>
                    <th class="center">APERTURA 2</th>
                    <th class="center">CICLO {ULTIMI_INCONTRI} CASA</th>
                    <th class="center">CICLO {ULTIMI_INCONTRI} TRASF.</th>
                    <th class="center">HT</th>
                    <th class="center">FT</th>
                    <th class="center">STATE</th>
                </tr>
            </thead>
            <tbody>
                {"".join(righe_html)}
            </tbody>
        </table>
    </div>
    <script>
        function filtraTabella() {{
            const query = document.getElementById("searchInput").value.toLowerCase();
            const country = document.getElementById("countryFilter").value;
            const rows = document.querySelectorAll("#matchesTable tbody tr");
            let visibili = 0;

            rows.forEach(row => {{
                const testo = row.innerText.toLowerCase();
                const rowCountry = row.getAttribute("data-country");
                const matchTesto = testo.includes(query);
                const matchCountry = !country || rowCountry === country;

                if (matchTesto && matchCountry) {{
                    row.style.display = "";
                    visibili++;
                }} else {{
                    row.style.display = "none";
                }}
            }});
            document.getElementById("rowCounter").innerText = "Partite visibili: " + visibili;
        }}
    </script>
</body>
</html>"""

    out_path = Path(filename)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(html_content, encoding="utf-8")
    print(f"Pagina web salvata con successo: {out_path.resolve()}")
    return True


# ─── Main Execution ───────────────────────────────────────────────────────────


def main(argv=None):
    # --prepara serve al task del mattino: stesso lavoro, senza aprire il browser
    argomenti = sys.argv[1:] if argv is None else argv
    apri_browser = "--prepara" not in argomenti

    dayzone = 0          # 0 = oggi, 1 = domani, -1 = ieri
    timezone_offset = 1  # Offset fuso orario (es. UTC+1)
    sourcer_id = 1       # 1 = flashscore.com

    # Nomi datati nella cartella output/: Excel e HTML della stessa estrazione
    # condividono l'intervallo, quindi si riconoscono a colpo d'occhio
    excel_path = nome_output("xlsx", dayzone)
    html_path = nome_output("html", dayzone)

    print("Download del feed Flashscore in corso...")
    # Cache e contatori azzerati a ogni avvio dello script
    azzera_cache_storico()
    azzera_statistiche()
    risultato = carica_partite(dayzone, timezone_offset, sourcer_id)

    if not risultato.empty:
        print(
            f"Partite disponibili: {len(risultato)} (cronologia ultimi "
            f"{ULTIMI_INCONTRI} incontri totali)."
        )
        st = statistiche()
        print(
            f"[STORICO] richieste={st['richieste']} cache_hit={st['cache_hit']} "
            f"ritentate={st['ritentate']} fallite={st['fallite']} "
            f"classifiche={st['classifiche']}"
        )
        export_to_excel(risultato, excel_path)
        if export_to_html(risultato, html_path) and apri_browser:
            webbrowser.open(str(html_path.resolve()))
    else:
        print("Nessuna partita scaricata. Verificare la connessione o l'URL.")


if __name__ == "__main__":
    main()