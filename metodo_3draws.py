"""3Draws — partite della giornata con una squadra reduce da 3 pareggi consecutivi.

Il modulo non fa richieste di rete: riceve le righe prodotte da flashscore_core
(forma ``Ciclo6_Home``/``Ciclo6_Away``, storico ``Dettagli6_Home``/``Dettagli6_Away``,
posizioni e quote) e seleziona gli incontri in cui la squadra di casa o quella in
trasferta ha pareggiato le ultime ``MIN_PAREGGI`` partite di fila.

Sull'incontro selezionato applica i requisiti del metodo Apocalypse (lezione 1 —
pareggi consecutivi), con le varianti che hanno soglie di quota verificabili:

* qualità dei pareggi: poveri (0-0, 1-1) o ricchi (2-2, 3-3);
* posizione in classifica come secondo filtro;
* quote invertite (lezione 3): 1 almeno 4,00 -> copertura X e 2, mai l'1;
* 2 in trasferta (lezione 7): squadra in serie fuori casa con 2 fra 2,50 e 5,00;
* segno: dopo 3+ pareggi il metodo esclude il pareggio e gioca 1 o 2; con pareggi
  poveri favorisce l'ospite (2), con pareggi ricchi lascia aperto 1 o 2.

Non calcola probabilità né garantisce esiti: sono le condizioni del testo.
"""

import math
import re

MIN_PAREGGI = 3

# Soglie del metodo, così restano in un punto solo
QUOTA_UNO_QUOTE_INVERTITE = 4.00  # lezione 3: 1 non inferiore a 4,00
QUOTA_DUE_TRASFERTA_MIN = 2.50  # lezione 7: 2 fra 2,50 e 5,00
QUOTA_DUE_TRASFERTA_MAX = 5.00


def _esiti(partita, lato):
    """Esiti degli ultimi incontri, dal più recente: ['P', 'P', 'V', ...]."""
    grezzo = partita.get("Ciclo6_" + lato) or ""
    return [esito.strip().upper() for esito in str(grezzo).split("-") if esito.strip()]


def _serie_pareggi(esiti):
    """Quanti pareggi consecutivi aprono la forma (0 se l'ultima non è un pari)."""
    conta = 0
    for esito in esiti:
        if esito != "P":
            break
        conta += 1
    return conta


def _nome(partita, lato):
    return partita.get("Home" if lato == "Home" else "Away") or ""


def _posizione(partita, lato):
    try:
        return int(partita.get("Pos" + lato))
    except (TypeError, ValueError):
        return None


def _pulito(nome):
    """Nome confrontabile: spazi normalizzati e maiuscole ignorate."""
    return " ".join(str(nome or "").split()).casefold()


def _numero(valore):
    """Quota come numero (2.05); None se la cella è vuota o non numerica."""
    testo = str(valore if valore is not None else "").strip().replace(",", ".")
    if not testo:
        return None
    try:
        valore = float(testo)
    except ValueError:
        return None
    # Le quote mancanti arrivano da pandas come NaN: non sono una quota
    return valore if math.isfinite(valore) else None


def _risultato(grezzo, invertito):
    """Risultato orientato alla squadra in serie: gol fatti - gol subiti."""
    numeri = re.findall(r"\d+", str(grezzo or ""))
    if len(numeri) < 2:
        return ""
    casa, trasferta = numeri[0], numeri[1]
    return f"{trasferta}-{casa}" if invertito else f"{casa}-{trasferta}"


def _gol(risultato):
    """Gol totali del pareggio (1-1 -> 2, 2-2 -> 4); None se non si legge."""
    numeri = re.findall(r"\d+", str(risultato or ""))
    if len(numeri) < 2:
        return None
    return int(numeri[0]) + int(numeri[1])


def _pareggi(partita, lato, serie):
    """Dettaglio delle ultime ``serie`` partite pareggiate: data, avversario, risultato."""
    squadra = _pulito(_nome(partita, lato))
    righe = []
    for dettaglio in (partita.get("Dettagli6_" + lato) or [])[:serie]:
        casa = str(dettaglio.get("Casa") or "").strip()
        trasferta = str(dettaglio.get("Trasferta") or "").strip()
        if _pulito(casa) == squadra:
            avversario, dove, invertito = trasferta, "in casa", False
        elif _pulito(trasferta) == squadra:
            avversario, dove, invertito = casa, "in trasferta", True
        else:
            avversario, dove, invertito = "", "", False
        risultato = _risultato(dettaglio.get("Risultato"), invertito)
        righe.append(
            {
                "data": str(dettaglio.get("Data") or ""),
                "risultato": risultato,
                "avversario": avversario,
                "dove": dove,
                "gol": _gol(risultato),
            }
        )
    return righe


def _qualita(pareggi):
    """Legge i pareggi come vuole il metodo: poveri (0-0/1-1) o ricchi (2-2/3-3)."""
    gol = [riga["gol"] for riga in pareggi]
    if not gol or any(valore is None for valore in gol):
        return {
            "chiave": "nd",
            "etichetta": "qualità non determinabile",
            "dettaglio": "",
            "poveri": 0,
            "ricchi": 0,
        }

    poveri = sum(1 for valore in gol if valore <= 2)
    ricchi = sum(1 for valore in gol if valore >= 4)
    if ricchi == 0:
        chiave, etichetta = "poveri", "pareggi poveri (0-0, 1-1)"
        dettaglio = "pochi gol: il metodo favorisce la squadra ospite"
    elif poveri == 0:
        chiave, etichetta = "ricchi", "pareggi ricchi (2-2, 3-3)"
        dettaglio = "molti gol: il pareggio resta aperto, decide la classifica"
    else:
        chiave, etichetta = "misti", "pareggi misti (poveri e ricchi)"
        dettaglio = "segnali contrastanti: decide la classifica"

    return {
        "chiave": chiave,
        "etichetta": etichetta,
        "dettaglio": dettaglio,
        "poveri": poveri,
        "ricchi": ricchi,
    }


def _quote(partita):
    return {
        "uno": _numero(partita.get("Quota1")),
        "ics": _numero(partita.get("QuotaX")),
        "due": _numero(partita.get("Quota2")),
    }


def _formatta(quota):
    return f"{quota:.2f}".replace(".", ",")


def _variante(quote, dove):
    """Varianti del metodo con soglie di quota verificate sull'incontro."""
    uno, due = quote["uno"], quote["due"]
    if uno is not None and uno >= QUOTA_UNO_QUOTE_INVERTITE:
        return {
            "chiave": "quote-invertite",
            "etichetta": (
                f"quote invertite: 1 a {_formatta(uno)} (soglia "
                f"{_formatta(QUOTA_UNO_QUOTE_INVERTITE)}) → copertura X e 2, mai l'1"
            ),
        }
    if (
        dove == "in trasferta"
        and due is not None
        and QUOTA_DUE_TRASFERTA_MIN <= due <= QUOTA_DUE_TRASFERTA_MAX
    ):
        return {
            "chiave": "due-trasferta",
            "etichetta": (
                f"2 in trasferta: ospite a {_formatta(due)} (range "
                f"{_formatta(QUOTA_DUE_TRASFERTA_MIN)}–{_formatta(QUOTA_DUE_TRASFERTA_MAX)})"
            ),
        }
    return None


def _segno(qualita, variante, migliore):
    """Segno indicato dal metodo, mai il pareggio da solo."""
    if variante:
        if variante["chiave"] == "quote-invertite":
            return "X e 2", "quote invertite: si coprono X e 2, l'1 resta fuori"
        return "2", "squadra in serie in trasferta con la quota del 2 nel range"

    if qualita["chiave"] == "poveri":
        return "2", "pareggi poveri: pochi gol, il metodo favorisce l'ospite"
    if qualita["chiave"] in ("ricchi", "misti"):
        nota = "pareggi ricchi: il pari resta aperto" if qualita["chiave"] == "ricchi" else "qualità mista"
        if migliore:
            return "1 o 2", f"{nota}; in classifica meglio: {migliore}"
        return "1 o 2", nota
    return "da valutare", "quote o dettagli mancanti: il metodo chiede la verifica"


def _requisiti(serie, qualita, posizione, avversario_posizione, quote):
    """I requisiti del metodo che si possono verificare sui dati disponibili."""
    controlli = {
        "serie": serie >= MIN_PAREGGI,
        "qualita": qualita["chiave"] != "nd",
        "classifica": posizione is not None and avversario_posizione is not None,
        "quote": None not in (quote["uno"], quote["ics"], quote["due"]),
    }
    controlli["completo"] = all(controlli.values())
    return controlli


def _lato(partita, lato, ruolo):
    esiti = _esiti(partita, lato)
    serie = _serie_pareggi(esiti)
    quote = _quote(partita)
    pareggi = _pareggi(partita, lato, serie) if serie >= MIN_PAREGGI else []
    qualita = _qualita(pareggi)

    lato_avversario = "Away" if lato == "Home" else "Home"
    avversario = {
        "nome": _nome(partita, lato_avversario),
        "posizione": _posizione(partita, lato_avversario),
    }
    posizione = _posizione(partita, lato)

    # Dove gioca la squadra in serie nell'incontro da giocare (non nell'ultimo pareggio)
    dove = "in casa" if lato == "Home" else "in trasferta"
    variante = _variante(quote, dove)

    # Migliore in classifica fra le due squadre (numero più basso)
    migliore = ""
    if posizione is not None and avversario["posizione"] is not None:
        migliore = _nome(partita, lato) if posizione < avversario["posizione"] else avversario["nome"]

    segno, nota_segno = _segno(qualita, variante, migliore)

    return {
        "ruolo": ruolo,
        "squadra": _nome(partita, lato),
        "posizione": posizione,
        "avversario": avversario,
        "forma": esiti,
        "serie": serie,
        "tutti_pareggi": bool(esiti) and serie == len(esiti),
        "pareggi": pareggi,
        "qualita": qualita,
        "quote": quote,
        "dove": dove,
        "variante": variante,
        "segno": segno,
        "nota_segno": nota_segno,
        "migliore": migliore,
        "requisiti": _requisiti(
            serie, qualita, posizione, avversario["posizione"], quote
        ),
    }


def analizza(partite):
    """Incontri della giornata con almeno una squadra a 3 pareggi consecutivi."""
    incontri = []
    con_forma = 0
    completi = 0

    for partita in partite:
        casa = _lato(partita, "Home", "Casa")
        trasferta = _lato(partita, "Away", "Trasferta")
        if casa["forma"] or trasferta["forma"]:
            con_forma += 1

        idonei = [lato for lato in (casa, trasferta) if lato["serie"] >= MIN_PAREGGI]
        if not idonei:
            continue

        completo = any(lato["requisiti"]["completo"] for lato in idonei)
        if completo:
            completi += 1

        incontri.append(
            {
                "match_id": partita.get("MatchID", ""),
                "ora": partita.get("Ora", ""),
                "data": partita.get("Date", ""),
                "incontro": f"{casa['squadra']} - {trasferta['squadra']}",
                "campionato": " · ".join(
                    pezzo for pezzo in (partita.get("Country"), partita.get("League")) if pezzo
                ),
                "casa": casa,
                "trasferta": trasferta,
                "lati": idonei,
                "quote": casa["quote"],
                "completo": completo,
            }
        )

    incontri.sort(key=lambda voce: (str(voce["ora"]), voce["incontro"]))

    return {
        "partite": len(partite),
        "con_forma": con_forma,
        "minimo": MIN_PAREGGI,
        "totale": len(incontri),
        "completi": completi,
        "incontri": incontri,
    }
