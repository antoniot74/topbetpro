# Flashscore Match Extractor

Estrae le partite del giorno (o di un intervallo di giorni) da Flashscore e per ogni
squadra riporta gli ultimi **6 incontri totali** (casa + trasferta) in forma `V-P-S`,
sia in Excel sia nella pagina HTML.

## Struttura del progetto

```
app.py                  App Flask (interfaccia web, estrazione in parallelo, whitelist)
modulo1new.py           Script standalone: Excel + pagina HTML, apre il browser
flashscore_core.py      Logica condivisa: feed, storico squadre, scrittura Excel
templates/index.html    Pagina dell'app Flask
Modulo1new.spec         Configurazione PyInstaller per l'EXE

output/                 File generati (Excel e HTML) e archivi del giorno (JSON)
logs/                   Log del server Flask (logs/server.log) e del build (logs/build.log)
legacy/                 Versioni storiche e materiale non più usato
                        (app1.py, Modulo1.py, Modulo10.py, Modulo2.py, Modulo4.py,
                        Modulo1new.py.ORIGINAL, vecchio dump del feed, VBA/, CLAUDE/)
```

Cartelle tecniche da non modificare a mano: `.venv/` (ambiente Python), `build/` e
`dist/` (artefatti PyInstaller), `__pycache__/`.

## Avvio

```bash
# app web -> http://127.0.0.1:5000
.venv/Scripts/python.exe app.py

# script standalone (scrive in output/ e apre il browser)
.venv/Scripts/python.exe modulo1new.py
```

## Home, Update Date e Come funziona

Aprendo l'app si parte dalla **Home**, con il video di presentazione (`static/intro.mp4`,
servito su `/static/intro.mp4`): grande quanto la finestra, ma sotto la barra di menu,
così le voci restano sempre raggiungibili. Il menu accanto al marchio ha quattro voci:

- **Home** — il video, riavviabile dall'inizio quando si vuole;
- **Update Date** — la pagina di estrazione (parametri, tabella risultati, download);
- **3Draws** — la pagina `/3draws` (`templates/tredraws.html`) con le squadre che hanno
  pareggiato le ultime 3 partite di fila;
- **Come funziona** — la pagina pubblica `/come-funziona` (`templates/landing.html`) che
  spiega l'app: cosa contiene, come si usa, significato delle colonne, da dove arrivano
  i dati, campionati inclusi, storico PostgreSQL e limiti dell'hosting.

Note sul video:

- il browser concede l'autoplay con audio solo dopo un gesto dell'utente: l'app prova
  prima con l'audio e, se viene bloccato, parte muta mostrando il pulsante "Attiva audio";
- a fine video si passa da soli a **Update Date**, oppure subito con "Salta video";
- si rigenera con `promo/build_video.py`: foto, logo oro, particelle e musica sono
  generati dallo script, poi il montaggio finisce in `static/intro.mp4`;
- la versione servita è **1280×720** (circa 1,3 MB, video ~760 kbit/s e audio 128 kbit/s):
  il master 1080p resta in `promo/master_1080p.mp4`, fuori dal repository.

La landing non espone dati né azioni: `/api/run` e `/download` restano protetti dalla
password condivisa.

## 3Draws: pareggi consecutivi

`/3draws` (motore in `metodo_3draws.py`, JSON su `POST /api/3draws`) estrae la giornata
con `get_matches_range` e tiene solo gli incontri in cui la squadra di casa o quella in
trasferta ha **almeno 3 pareggi consecutivi**, contati dal più recente nella forma
`Ciclo6_*`. Sull'incontro selezionato applica i requisiti del metodo Apocalypse
(lezione 1, pareggi consecutivi):

- **qualità dei pareggi**: poveri (0-0, 1-1) indicano pochi gol e favoriscono l'ospite,
  ricchi (2-2, 3-3) lasciano aperto il pareggio e decidono 1 o 2;
- **posizione in classifica** come secondo filtro, con la squadra meglio piazzata;
- **quote**: con l'1 ad almeno 4,00 scatta la variante «quote invertite» (copertura X e 2,
  mai l'1, lezione 3); con la squadra in serie in trasferta e il 2 fra 2,50 e 5,00 si gioca
  il 2 (lezione 7);
- **segno**: dopo 3 o più pareggi il metodo esclude il pareggio da solo e indica 1 o 2.

La pagina mostra per ogni requisito se è verificabile sui dati (serie, qualità,
classifica, quote) e ha l'interruttore «Solo incontri con i requisiti completi», attivo
per default: un incontro senza quote resta visibile solo disattivandolo. Nessuna
probabilità né resa è calcolata: sono condizioni di selezione, non previsioni.

## File prodotti

I nomi contengono l'intervallo di date dell'estrazione, così due run diverse non si
sovrascrivono:

- `output/partite_flashscore_2026-11-23.xlsx` — un solo giorno
- `output/partite_flashscore_2026-11-23_2026-11-26.xlsx` — più giorni
- `output/partite_flashscore_2026-11-23.html` — pagina HTML dello script standalone

Il pulsante "Scarica .xlsx" dell'app serve sempre l'ultimo file presente in `output/`.

## Quote 1X2: apertura e attuali

Accanto alle squadre ci sono sei colonne: `QUOTA 1`, `QUOTA X`, `QUOTA 2` (quote
attuali) e `APERTURA 1`, `APERTURA X`, `APERTURA 2` (quote di apertura). Le stesse
colonne compaiono nella tabella dell'app (Q. 1 / Q. X / Q. 2 e Ap. 1 / Ap. X / Ap. 2)
e nella pagina HTML dello script.

- Le quote non stanno nel feed delle partite: arrivano da una query GraphQL del
  servizio quote di Flashscore, una richiesta per partita (`quote_1x2` in
  `flashscore_core.py`).
- Di ogni partita si usa un solo bookmaker, per non mescolare aperture e quote attuali
  di operatori diversi: bet365 quando è disponibile, altrimenti il primo bookmaker
  pubblicato per l'Italia (`QUOTE_GEO = "IT"`).
- Cambiando `QUOTE_GEO` rispondono i bookmaker di un altro paese.
- Cambiano di continuo, quindi vengono richieste a **ogni** estrazione e non lette
  dall'archivio; costano una richiesta per partita, in parallelo alle altre.
- Partite senza quote pubblicate (serie minori, squadre giovanili) restano con le sei
  celle vuote e non bloccano l'estrazione.

## Archivio giornaliero e aggiornamento dei risultati

Ogni partita costa una richiesta di storico (`df_hh`), quindi la cronologia non si
riscarica a ogni clic. Il primo avvio della giornata costruisce un archivio in
`output/` (es. `archivio_partite_2026-11-23_app.json`) con le partite dell'intervallo
e i loro ultimi incontri già calcolati; i richiami successivi riscaricano solo il feed
del giorno (una richiesta per giorno dell'intervallo) e aggiornano i risultati riga per
riga tramite il `MatchID`.

- L'archivio vale per il giorno in cui è stato creato: il giorno dopo si ricostruisce.
- Cambiando fuso orario o sorgente del feed cambiano le date delle partite, quindi
  l'archivio viene ricostruito.
- Le partite che compaiono dopo la creazione (recuperi, orari aggiunti, campionati
  appena messi in whitelist) non hanno cronologia: viene scaricata al volo e aggiunta
  all'archivio.
- `app` e `cli` hanno archivi separati: l'app contiene solo i campionati della
  whitelist, lo script tutti.
- Se il file non c'è (riavvio del server, disco effimero, istanza che si è spenta) lo
  stesso archivio viene riletto dal database e riscritto in `output/`: la tabella si
  ricompone subito, senza rifare una richiesta di storico per partita.

Il task del mattino si può lanciare con l'EXE in modalità silenziosa (stesso lavoro,
senza aprire il browser):

```bat
Modulo1new.exe --prepara
```

## Storico su PostgreSQL

Oltre al JSON e all'Excel, ogni aggiornamento dell'archivio salva le partite su un
PostgreSQL hosted (Neon), così i risultati restano anche quando l'archivio del giorno
viene ricostruito.

- La tabella `partite` è partizionata per anno su `data_partita`: ogni anno ha la sua
  partizione (`partite_2026`, `partite_2027`, ...), creata in automatico alla prima
  partita di quell'anno. Per le query resta un'unica tabella, con schema e backup unici.
- La chiave è `match_id` + `data_partita`: i richiami della giornata aggiornano la riga
  (punteggi, stato, posizioni) invece di duplicarla.
- Il salvataggio è agganciato a `scrivi_archivio`, quindi vale sia per l'app sia per lo
  script/EXE, e non blocca mai l'estrazione: se il database non risponde l'errore va nei
  log e JSON/Excel/HTML vengono prodotti lo stesso.
- Accanto alle righe, `scrivi_archivio` salva lo **stesso JSON dell'archivio** nella
  tabella `archivio`: chiave = nome del file (`archivio_partite_<intervallo>_<etichetta>`),
  `payload` di tipo `jsonb` con partite, cronologia, badge e quote. È la copia che
  sopravvive al disco effimero dell'hosting: sui server dove il file sparisce a ogni
  riavvio o dopo lo sleep, altrimenti gli storici andrebbero ricalcolati da Flashscore.
- In lettura l'ordine è **file locale → database**: l'archivio ripreso dal database
  viene riscritto in `output/`, così i richiami successivi non interrogano più il DB.
  Un archivio di un altro giorno, di un'altra versione, di un altro fuso o sorgente
  viene ignorato (stesse regole del file).
- Le righe di `archivio` più vecchie di 7 giorni vengono cancellate a ogni salvataggio:
  la validità è il giorno, quindi non servono e la tabella non cresce all'infinito.
- Senza `DATABASE_URL` il salvataggio è spento: nessuna connessione, comportamento
  identico a prima.
- Le quote sono nello storico: `quota_1`, `quota_x`, `quota_2` (attuali) e `apertura_1`,
  `apertura_x`, `apertura_2` (di apertura), come numeri (`numeric(7,2)`), NULL quando la
  partita non ha quote. Essendo colonne aggiornabili, ogni estrazione sovrascrive le
  quote e le aperture con i valori del momento; le righe salvate prima di questa
  aggiunta restano a NULL finché la partita non viene riletta.
- Lo schema si aggiorna da solo: `assicura_schema` esegue `ALTER TABLE ... ADD COLUMN IF
  NOT EXISTS` per le colonne nuove, quindi un database creato prima delle quote (come
  quello su Neon) non va toccato a mano.

Configurazione (una volta sola, in PowerShell o nel prompt dei comandi):

```bat
setx DATABASE_URL "postgresql://utente:password@ep-xxx.eu-central-1.aws.neon.tech/neondb?sslmode=require"
```

`setx` vale dai programmi avviati dopo (server Flask e task del mattino compresi): riavvia
il server dopo averla impostata. Per creare tabella e partizioni e vedere lo stato:

```bat
.venv\Scripts\python.exe db_partite.py
```

Per riversare nel database le partite già raccolte negli archivi di `output/` (che il
programma non ha salvato perché estratte prima), rilancia quando vuoi:

```bat
.venv\Scripts\python.exe importa_archivio.py
```

Legge tutti gli `archivio_partite_*.json` della cartella tenendo l'ultimo stato per
partita (MatchID + data) e stampa righe lette, nuove/aggiornate e conteggio per stagione;
rilanciarlo è sicuro, aggiorna le righe esistenti senza duplicarle.

Il driver è `psycopg` (già nel virtualenv): `pip install "psycopg[binary]"` su una
macchina nuova. Dopo aver aggiunto il database, ricostruire l'EXE per includere il driver.

## Posizione in classifica

La posizione attuale di ogni squadra nel suo campionato compare accanto al nome,
fra parentesi quadre: `Doncaster [21]` nella colonna `HOME`, `Huddersfield [2]` in
`AWAY`. Lo stesso testo si trova in Excel, nella tabella dell'app e nell'HTML dello
script, senza colonne aggiuntive.

- La classifica arriva dal feed `to_<torneo>_<stage>` di Flashscore, letto con gli ID
  `TournamentID`/`StageID` che il feed del giorno riporta per ogni competizione, e le
  squadre sono abbinate per ID (`PX`/`PY` della partita, `TI` della tabella), non per
  nome.
- Il feed viene scaricato una volta per campionato/stage e riusato per tutte le partite
  dello stesso torneo; le posizioni vengono ricalcolate a ogni richiamo, perché cambiano
  con i risultati.
- Coppe, play-off e tornei senza tabella restano senza parentesi (c'è solo il nome);
  se il feed restituisce una classifica che non contiene nessuna delle due squadre
  viene scartata, per non mostrare posizioni di un altro campionato.

## Tooltip dei badge V/P/S

Passando il mouse su un badge della cronologia compare il dettaglio
dell'incontro, come su Flashscore: risultato, squadre e data.

```
1-3 (Sparta Praga - Bournemouth)
05.11.2026
```

- Nella tabella dell'app il tooltip è un riquadro scuro sopra il badge; nell'HTML
  dello script usa il tooltip nativo del browser.
- L'Excel non ha tooltip: i commenti sulle celle dei badge triplicavano il peso del
  file (84 KB contro 30 KB su 226 partite), quindi i dettagli restano fuori.
- I dettagli arrivano dallo stesso feed `df_hh` della cronologia (`KL` punteggio,
  `FH`/`FK` squadre, `KC` orario) e sono salvati nell'archivio come
  `Dettagli6_Home`/`Dettagli6_Away`, allineati a `Ciclo6_Home`/`Ciclo6_Away`.
- Il feed dello storico è letto senza la parte `/ru` dell'URL per avere i nomi
  delle squadre in inglese, come nel feed delle partite.

## Storici delle squadre: cache e tentativi

Lo storico di ogni partita (`df_hh`) viene chiesto una sola volta per `match_id`: se la
stessa partita compare in più feed giornalieri la seconda volta arriva dalla cache in
memoria (`_STORICO_CACHE` in `flashscore_core.py`), svuotata a ogni estrazione perché
lo storico di una squadra cambia con il passare dei giorni. I fallimenti non vengono
memorizzati.

Ogni richiesta di storico viene ritentata fino a 3 volte con attesa crescente
(0.4s, 0.8s) se la rete cade o il server risponde 429/5xx; un 404 non viene ritentato.
Se i tentativi si esauriscono il log mostra `[STORICO] richiesta fallita ...` invece di
lasciare la riga senza cronologia in silenzio. A fine estrazione app e script stampano
`[STORICO] richieste=... cache_hit=... ritentate=... fallite=...`.

## Comportamento dell'app web

- **Una estrazione alla volta**: se ne è già in corso una, la seconda richiesta viene
  rifiutata con `409` e la pagina mostra un avviso invece di restare in attesa.
- **Whitelist dei campionati** (`ALLOWED_LEAGUES` in `app.py`): solo i campionati
  elencati finiscono in Excel e in tabella. Le competizioni di un paese della
  whitelist che però non compaiono nell'elenco vengono mostrate in un avviso giallo
  sotto i parametri, con il numero di partite escluse: è lì che si nota un campionato
  rinominato (es. "LaLiga2" → "LaLiga 2"), che va aggiunto alla whitelist. Le stesse
  voci finiscono in `logs/server.log` come `[WHITELIST] scartato ...`. Le nazioni
  fuori perimetro (Brasile, coppe europee, ecc.) non vengono segnalate: sono escluse
  per scelta, non per errore.

## Accesso protetto (deploy pubblico)

Su un indirizzo raggiungibile da internet chiunque abbia il link potrebbe avviare
un'estrazione o scaricare l'Excel. Se la variabile `APP_PASSWORD` è impostata,
`/api/run` e `/download` chiedono una password condivisa tramite autenticazione HTTP
Basic: l'utente non conta, conta solo la password. Il resto dell'app (pagina, tabella,
parametri) resta libero.

- La password passa **solo** per variabile d'ambiente, mai nel codice: in locale
  `setx APP_PASSWORD "..."` (vale dalla sessione successiva), su Render
  `Environment -> Add Environment Variable`.
- Il browser chiede le credenziali la prima volta e le riusa per lo stesso sito:
  aprire `/download` una volta basta perché anche `/api/run` funzioni.
- Per gli script c'è l'intestazione `X-Access-Token`, equivalente al Basic:
  `curl -H "X-Access-Token: ..." -H "Content-Type: application/json" -X POST .../api/run -d '{}'`
- Senza `APP_PASSWORD` le due rotte restano aperte come prima (uso locale ed EXE non
  cambiano) e nei log compare `[ACCESSO] APP_PASSWORD non impostata`.
- Il confronto usa `hmac.compare_digest`: il tempo di risposta non rivela quanti
  caratteri erano giusti.
