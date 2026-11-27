"""
Costruisce il video promo di TOP BET PRO.

Sequenza: l'automa IA (foto) con zoom cinematico, flash, poi il logo oro
"TOP BET PRO" che entra con un riflesso metallico su fondo scuro sfocato, con
particelle dorate e musica epica di ingresso sintetizzata qui, senza campioni
esterni (nessun brano da licenziare).

Il montaggio produce un master 1080p in promo/master_1080p.mp4 (fuori dal
repository) e la versione servita dal sito in static/intro.mp4 (1280x720, 12 s,
30 fps), più leggera da scaricare. I frame vengono passati a ffmpeg come flusso
raw per non riempire il disco, l'audio viene generato con numpy e unito allo
stesso file.

Uso:
    .venv\\Scripts\\python.exe promo\\build_video.py
"""

import math
import subprocess
import wave
from pathlib import Path

import numpy as np
from PIL import Image, ImageChops, ImageDraw, ImageFilter, ImageFont

import imageio_ffmpeg

BASE = Path(__file__).resolve().parent
FOTO = BASE / "automa.jpg"
# Il master resta fuori dal repository (1080p, alta qualità); la versione che
# il sito serve è 720p, più leggera da scaricare e da tenere in git.
VIDEO_MASTER = BASE / "master_1080p.mp4"
VIDEO = BASE.parent / "static" / "intro.mp4"
AUDIO = BASE / "colonna_sonora.wav"

# Risoluzione e qualità della versione web
LARG_WEB, ALT_WEB = 1280, 720
CRF_WEB = 23
AUDIO_WEB = "128k"

LARG, ALT, FPS = 1920, 1080, 30
DURATA = 12.0
FRAME_TOTALI = int(DURATA * FPS)

# Momenti chiave della timeline (secondi)
T_FLASH = 3.80      # inizio transizione dalla foto al logo
T_LOGO = 4.00       # ingresso del logo (colpo di musica)
T_RIFLESSO = 4.20   # passaggio del riflesso metallico sul logo
T_SOTTOTITOLO = 4.70
T_FINE = 11.20      # inizio dissolvenza finale

# Palette oro
ORO_CHIARO = (255, 240, 194)
ORO = (231, 179, 60)
ORO_SCURO = (120, 78, 14)
NERO = (8, 7, 5)

FONT_LOGO = "C:/Windows/Fonts/impact.ttf"
FONT_SOTTOTITOLO = "C:/Windows/Fonts/segoeuib.ttf"

SOTTOTITOLO = "SCOMMESSE  ·  ANALISI  ·  QUOTE"


# ─── Utilità di animazione ───────────────────────────────────────────────────


def facile(u: float) -> float:
    """Curva ease-out: parte veloce e rallenta (0..1 -> 0..1)."""
    u = min(max(u, 0.0), 1.0)
    return 1 - (1 - u) ** 3


def rimbalzo(u: float) -> float:
    """Ingresso con leggero rimbalzo: il logo si 'appoggia' senza oscillare."""
    u = min(max(u, 0.0), 1.0)
    c = 1.70158
    return 1 + (c + 1) * (u - 1) ** 3 + c * (u - 1) ** 2


def con_alpha(livello: Image.Image, colore) -> Image.Image:
    """Trasforma una maschera in un livello RGBA del colore indicato."""
    tinta = Image.new("RGBA", livello.size, colore + (255,))
    tinta.putalpha(livello)
    return tinta


# ─── Costruzione del logo ────────────────────────────────────────────────────


def testo_spaziato(disegno, posizione, testo, font, spaziatura, riempimento):
    """Disegna un testo lettera per lettera, con spaziatura personalizzata."""
    x, y = posizione
    for carattere in testo:
        disegno.text((x, y), carattere, font=font, fill=riempimento)
        x += disegno.textlength(carattere, font=font) + spaziatura


def larghezza_spaziata(disegno, testo, font, spaziatura) -> float:
    """Larghezza del testo disegnato con testo_spaziato."""
    if not testo:
        return 0.0
    totale = sum(disegno.textlength(c, font=font) for c in testo)
    return totale + spaziatura * (len(testo) - 1)


def gradiente_oro(larghezza: int, altezza: int) -> Image.Image:
    """
    Sfumatura metallica verticale: bordo scuro in alto, luce al centro, oro
    caldo verso il basso. È il riempimento delle lettere del logo.
    """
    fermate = [
        (0.00, (150, 100, 20)),
        (0.18, (255, 240, 190)),
        (0.34, (215, 158, 44)),
        (0.52, (255, 249, 216)),
        (0.70, (198, 136, 28)),
        (0.88, (255, 226, 150)),
        (1.00, (110, 70, 12)),
    ]
    colonna = np.zeros((altezza, 3), dtype=np.float64)
    for i in range(altezza):
        u = i / max(altezza - 1, 1)
        for (a, ca), (b, cb) in zip(fermate, fermate[1:]):
            if a <= u <= b:
                k = (u - a) / max(b - a, 1e-6)
                colonna[i] = np.array(ca) * (1 - k) + np.array(cb) * k
                break
    riga = np.repeat(colonna[:, None, :], larghezza, axis=1)
    return Image.fromarray(riga.astype(np.uint8), "RGB")


def crea_logo() -> tuple[Image.Image, Image.Image]:
    """
    Costruisce il logo (testo oro + filetto + sottotitolo) e la sua aura.

    Restituisce (logo RGBA, alone RGBA): l'alone è il logo sfocato e colorato,
    riusato a ogni frame per il bagliore pulsante.
    """
    larghezza, altezza = 1600, 520
    tela = Image.new("RGBA", (larghezza, altezza), (0, 0, 0, 0))
    disegno = ImageDraw.Draw(tela)

    # Dimensione scelta perché "TOP BET PRO" occupi quasi tutta la larghezza
    spaziatura = 10
    dimensione = 200
    while dimensione > 40:
        font = ImageFont.truetype(FONT_LOGO, dimensione)
        if larghezza_spaziata(disegno, "TOP BET PRO", font, spaziatura) <= larghezza - 120:
            break
        dimensione -= 4

    font = ImageFont.truetype(FONT_LOGO, dimensione)
    larghezza_testo = larghezza_spaziata(disegno, "TOP BET PRO", font, spaziatura)
    asc, disc = font.getmetrics()
    altezza_testo = asc + disc
    x_testo = (larghezza - larghezza_testo) / 2
    y_testo = 70

    # Maschera delle lettere: serve per riempimento, bordi, ombra e riflesso
    maschera = Image.new("L", (larghezza, altezza), 0)
    disegno_maschera = ImageDraw.Draw(maschera)
    testo_spaziato(
        disegno_maschera, (x_testo, y_testo), "TOP BET PRO", font, spaziatura, 255
    )

    # Ombra morbida sotto le lettere: stacca il logo dal fondo
    ombra = maschera.filter(ImageFilter.GaussianBlur(14)).point(lambda v: int(v * 0.85))
    tela.alpha_composite(
        con_alpha(ombra, (0, 0, 0)).transform(
            tela.size, Image.Transform.AFFINE, (1, 0, 0, 0, 1, 10)
        )
    )

    # Riempimento: gradiente oro ritagliato sulla maschera delle lettere
    oro = gradiente_oro(larghezza, altezza)
    riempimento = Image.new("RGBA", (larghezza, altezza))
    riempimento.paste(oro, (0, 0), maschera)
    tela.alpha_composite(riempimento)

    # Bordo scuro: la differenza fra maschera e maschera erosa
    bordo = ImageChops.subtract(maschera, maschera.filter(ImageFilter.MinFilter(7)))
    tela.alpha_composite(con_alpha(bordo.point(lambda v: int(v * 0.9)), (52, 32, 4)))

    # Riflesso interno: la parte alta del bordo, chiara, dà il taglio metallico
    bordo_alto = ImageChops.subtract(
        maschera.filter(ImageFilter.MaxFilter(5)).transform(
            maschera.size, Image.Transform.AFFINE, (1, 0, 0, 0, 1, -4)
        ),
        maschera,
    )
    tela.alpha_composite(
        con_alpha(bordo_alto.filter(ImageFilter.GaussianBlur(2)).point(lambda v: int(v * 0.7)), ORO_CHIARO)
    )

    # Filetto e sottotitolo
    y_filetto = y_testo + altezza_testo + 26
    disegno.line(
        [(190, y_filetto), (larghezza - 190, y_filetto)], fill=ORO + (200,), width=3
    )

    font_sub = ImageFont.truetype(FONT_SOTTOTITOLO, 34)
    spaziatura_sub = 6
    larghezza_sub = larghezza_spaziata(disegno, SOTTOTITOLO, font_sub, spaziatura_sub)
    testo_spaziato(
        disegno,
        ((larghezza - larghezza_sub) / 2, y_filetto + 26),
        SOTTOTITOLO,
        font_sub,
        spaziatura_sub,
        (255, 243, 214, 235),
    )

    # Ritaglio ai margini reali: così scala e posizione sono esatte
    riquadro = tela.getbbox()
    logo = tela.crop(riquadro)

    alone = logo.filter(ImageFilter.GaussianBlur(26))
    return logo, alone


# ─── Sfondi e livelli statici ────────────────────────────────────────────────


def prepara_foto() -> Image.Image:
    """Foto riscalata una volta sola, con un margine per lo zoom (Ken Burns)."""
    foto = Image.open(FOTO).convert("RGB")
    scala = (LARG * 1.14) / foto.width
    return foto.resize(
        (int(foto.width * scala), int(foto.height * scala)), Image.Resampling.LANCZOS
    )


def finestra_zoom(foto: Image.Image, zoom: float, spostamento: float) -> Image.Image:
    """Ritaglia dalla foto la finestra 16:9 con zoom e spostamento orizzontale."""
    larghezza = int(LARG / zoom)
    altezza = int(larghezza * ALT / LARG)
    larghezza = min(larghezza, foto.width)
    altezza = min(altezza, foto.height)
    x = int((foto.width - larghezza) * (0.5 + spostamento))
    y = int((foto.height - altezza) * 0.5)
    riquadro = foto.crop((x, y, x + larghezza, y + altezza))
    return riquadro.resize((LARG, ALT), Image.Resampling.BILINEAR)


def vignetta() -> Image.Image:
    """Sfondo scuro ai bordi: concentra l'occhio al centro del fotogramma."""
    maschera = Image.new("L", (LARG, ALT), 0)
    disegno = ImageDraw.Draw(maschera)
    disegno.ellipse(
        (-int(LARG * 0.15), -int(ALT * 0.35), int(LARG * 1.15), int(ALT * 1.35)),
        fill=255,
    )
    maschera = maschera.filter(ImageFilter.GaussianBlur(180))
    nera = Image.new("RGB", (LARG, ALT), NERO)
    return Image.composite(Image.new("RGB", (LARG, ALT), (255, 255, 255)), nera, maschera)


def sfondo_logo(foto: Image.Image) -> Image.Image:
    """Fondo della fase logo: foto molto sfocata e scurita."""
    piccola = foto.resize((LARG // 8, ALT // 8), Image.Resampling.BILINEAR)
    sfocata = piccola.filter(ImageFilter.GaussianBlur(9)).resize(
        (LARG, ALT), Image.Resampling.BICUBIC
    )
    return Image.eval(sfocata, lambda v: int(v * 0.30))


def bagliore_centrale() -> Image.Image:
    """Alone dorato al centro, dietro al logo."""
    alone = Image.new("L", (LARG // 4, ALT // 4), 0)
    disegno = ImageDraw.Draw(alone)
    disegno.ellipse(
        (LARG // 8 - 190, ALT // 8 - 150, LARG // 8 + 190, ALT // 8 + 150),
        fill=255,
    )
    alone = alone.filter(ImageFilter.GaussianBlur(70)).resize(
        (LARG, ALT), Image.Resampling.BICUBIC
    )
    return con_alpha(alone, (255, 190, 90))


def sprite_particella() -> Image.Image:
    """Puntino dorato morbido, riusato per tutte le particelle."""
    lato = 64
    sprite = Image.new("L", (lato, lato), 0)
    disegno = ImageDraw.Draw(sprite)
    disegno.ellipse((12, 12, lato - 12, lato - 12), fill=255)
    sprite = sprite.filter(ImageFilter.GaussianBlur(6))
    return con_alpha(sprite, ORO_CHIARO)


class Particella:
    """Particella dorata che sale lentamente e pulsa."""

    def __init__(self, caso: np.random.Generator):
        self.x = caso.uniform(0, LARG)
        self.y = caso.uniform(0, ALT)
        self.velocita = caso.uniform(18, 70)
        self.lato = int(caso.uniform(10, 46))
        self.fase = caso.uniform(0, math.tau)
        self.frequenza = caso.uniform(0.6, 1.8)
        self.opacita = caso.uniform(0.25, 0.8)

    def posizione(self, t: float) -> tuple[int, int]:
        y = (self.y - self.velocita * t) % (ALT + 200) - 100
        x = self.x + 14 * math.sin(self.fase + 0.5 * t)
        return int(x), int(y)

    def alpha(self, t: float) -> int:
        return int(255 * self.opacita * (0.55 + 0.45 * math.sin(self.fase + self.frequenza * t)))


# ─── Audio: fanfara epica sintetizzata ──────────────────────────────────────


def inviluppo(n: int, attacco: float, rilascio: float, sr: int) -> np.ndarray:
    """Inviluppo lineare: salita in attacco, discesa in rilascio a fine nota."""
    a = max(int(attacco * sr), 1)
    r = max(int(rilascio * sr), 1)
    curva = np.ones(n)
    a = min(a, n)
    r = min(r, n)
    curva[:a] = np.linspace(0, 1, a)
    curva[n - r:] *= np.linspace(1, 0, r)
    return curva


def ottone(freq: float, durata: float, sr: int, detune: float = 0.0) -> np.ndarray:
    """Timbro da ottoni: somma di armoniche con decadimento, più due voci stonate."""
    t = np.arange(int(durata * sr)) / sr
    onda = np.zeros_like(t)
    for armonica in range(1, 10):
        ampiezza = 1.0 / (armonica ** 1.6)
        onda += ampiezza * np.sin(2 * np.pi * freq * armonica * t)
        if detune:
            onda += 0.5 * ampiezza * np.sin(
                2 * np.pi * freq * (1 + detune) * armonica * t
            )
    onda *= inviluppo(len(t), 0.02, 0.35, sr)
    return onda / np.max(np.abs(onda))


def pad(freq: float, durata: float, sr: int) -> np.ndarray:
    """Tappeto caldo e lungo sotto gli ottoni."""
    t = np.arange(int(durata * sr)) / sr
    onda = np.sin(2 * np.pi * freq * t) + 0.4 * np.sin(2 * np.pi * freq * 2.005 * t)
    return onda * inviluppo(len(t), 0.3, 0.8, sr)


def cassa(durata: float, sr: int) -> np.ndarray:
    """Grancassa: sinusoide che scende di tono molto in fretta."""
    t = np.arange(int(durata * sr)) / sr
    freq = 120 * np.exp(-t * 16) + 45
    onda = np.sin(2 * np.pi * np.cumsum(freq) / sr)
    return onda * np.exp(-t * 7)


def rullante(durata: float, sr: int, seme: int = 0) -> np.ndarray:
    """Rullante/charlet: rumore filtrato con decadimento rapido."""
    caso = np.random.default_rng(seme)
    n = int(durata * sr)
    rumore = caso.normal(0, 1, n)
    # Media mobile: toglie le frequenze più acute, suona più 'corposo'
    rumore = np.convolve(rumore, np.ones(6) / 6, mode="same")
    return rumore * np.exp(-np.linspace(0, 9, n))


def piatto(durata: float, sr: int, seme: int = 1) -> np.ndarray:
    """Piatto/cymbal aperto: rumore acuto che si spegne lentamente."""
    caso = np.random.default_rng(seme)
    n = int(durata * sr)
    rumore = caso.normal(0, 1, n)
    rumore = rumore - np.convolve(rumore, np.ones(4) / 4, mode="same")
    return rumore * np.exp(-np.linspace(0, 4.5, n))


def risalita(durata: float, sr: int) -> np.ndarray:
    """Rumore in crescendo con tono che sale: introduce il colpo del logo."""
    caso = np.random.default_rng(7)
    n = int(durata * sr)
    t = np.arange(n) / sr
    rumore = caso.normal(0, 1, n)
    rumore = rumore - np.convolve(rumore, np.ones(10) / 10, mode="same")
    tono = np.sin(2 * np.pi * np.cumsum(220 + 900 * (t / durata) ** 2) / sr)
    return (0.7 * rumore + 0.5 * tono) * (t / durata) ** 2


def genera_audio(percorso: Path) -> None:
    """
    Scrive la colonna sonora: bordone iniziale, risalita, colpo all'ingresso del
    logo, progressione di ottoni e coda. Tutto sintetizzato, nessun campione.
    """
    sr = 48000
    n = int(DURATA * sr)
    mix = np.zeros((n, 2))

    def aggiungi(onda: np.ndarray, inizio: float, volume: float, pan: float = 0.0):
        """Somma una traccia al mix con pan -1..1 e guadagno."""
        i = int(inizio * sr)
        if i >= n:
            return
        fine = min(i + len(onda), n)
        pezzo = onda[: fine - i] * volume
        sinistra = math.sqrt((1 - pan) / 2)
        destra = math.sqrt((1 + pan) / 2)
        mix[i:fine, 0] += pezzo * sinistra
        mix[i:fine, 1] += pezzo * destra

    # Bordone grave sotto l'attesa
    t = np.arange(n) / sr
    drone = np.sin(2 * np.pi * 36.7 * t) + 0.5 * np.sin(2 * np.pi * 55 * t)
    drone *= np.clip(t / 2.0, 0, 1) * np.where(t > T_LOGO, 0.35, 1.0)
    aggiungi(drone, 0, 0.30)

    # Rullata che accelera prima del colpo
    for passo in range(14):
        quando = 2.30 + passo * (1.50 / 14) ** 1.0 * (1 - passo / 26)
        aggiungi(rullante(0.16, sr, seme=passo), quando, 0.12 + 0.03 * passo, pan=0.2)

    # Risalita e colpo del logo
    aggiungi(risalita(T_LOGO - 2.40, sr), 2.40, 0.35)
    aggiungi(cassa(0.9, sr), T_LOGO, 0.95)
    aggiungi(piatto(3.0, sr), T_LOGO, 0.30, pan=-0.15)
    aggiungi(piatto(2.2, sr, seme=4), T_LOGO, 0.18, pan=0.25)
    aggiungi(np.sin(2 * np.pi * 43 * t[: int(2.2 * sr)]) * np.exp(-np.linspace(0, 5, int(2.2 * sr))), T_LOGO, 0.55)

    # Progressione epica: Dm - Bb - F - C, ottoni + pad
    accordi = [
        (146.83, (146.83, 174.61, 220.00)),   # Re minore
        (116.54, (116.54, 146.83, 174.61)),   # Si bemolle
        (87.31, (174.61, 220.00, 261.63)),    # Fa
        (130.81, (130.81, 164.81, 196.00)),   # Do
    ]
    for indice, (basso, note) in enumerate(accordi):
        inizio = T_LOGO + indice * 1.55
        for nota in note:
            aggiungi(ottone(nota, 1.9, sr, detune=0.004), inizio, 0.16, pan=-0.2)
            aggiungi(ottone(nota * 1.002, 1.9, sr, detune=-0.003), inizio, 0.13, pan=0.25)
        aggiungi(pad(basso, 2.0, sr), inizio, 0.16)
        aggiungi(ottone(basso * 2, 1.5, sr), inizio, 0.18)
        aggiungi(cassa(0.7, sr), inizio, 0.60)
        aggiungi(rullante(0.12, sr, seme=20 + indice), inizio + 0.78, 0.16, pan=-0.1)
        aggiungi(rullante(0.12, sr, seme=40 + indice), inizio + 1.16, 0.13, pan=0.15)

    # Coda: ultimo colpo e dissolvenza
    aggiungi(cassa(1.2, sr), T_LOGO + 6.2, 0.85)
    aggiungi(piatto(4.0, sr, seme=9), T_LOGO + 6.2, 0.26)

    # Dissolvenza finale e normalizzazione morbida
    uscita = np.clip((DURATA - t) / 1.6, 0, 1)
    mix *= uscita[:, None]
    picco = np.max(np.abs(mix)) or 1.0
    mix = np.tanh(mix / picco * 1.6) * 0.88

    dati = (mix * 32767).astype(np.int16)
    with wave.open(str(percorso), "wb") as file:
        file.setnchannels(2)
        file.setsampwidth(2)
        file.setframerate(sr)
        file.writeframes(dati.tobytes())


# ─── Rendering dei frame ────────────────────────────────────────────────────


def disegna_riflesso(logo: Image.Image, u: float) -> Image.Image:
    """
    Restituisce il logo con una banda chiara che lo attraversa in diagonale.

    u va da 0 (banda fuori a sinistra) a 1 (fuori a destra): il riflesso dà
    l'effetto metallico del logo.
    """
    larghezza, altezza = logo.size
    banda = Image.new("L", (larghezza, altezza), 0)
    disegno = ImageDraw.Draw(banda)
    centro = -0.35 * larghezza + u * (1.7 * larghezza)
    larghezza_banda = larghezza * 0.13
    disegno.polygon(
        [
            (centro, altezza),
            (centro + larghezza_banda, altezza),
            (centro + larghezza_banda + altezza * 0.45, 0),
            (centro + altezza * 0.45, 0),
        ],
        fill=255,
    )
    banda = banda.filter(ImageFilter.GaussianBlur(18))
    # Il riflesso esiste solo dove ci sono le lettere
    maschera = ImageChops.multiply(banda, logo.getchannel("A"))
    riflesso = con_alpha(maschera, (255, 255, 255))
    risultato = logo.copy()
    risultato.alpha_composite(riflesso)
    return risultato


def costruisci_frame(
    indice: int,
    foto: Image.Image,
    logo: Image.Image,
    alone: Image.Image,
    fondale: Image.Image,
    bagliore: Image.Image,
    vignetta_img: Image.Image,
    sprite: Image.Image,
    particelle: list[Particella],
) -> Image.Image:
    """Compone il fotogramma corrispondente all'istante indice / FPS."""
    t = indice / FPS

    # Fase 1: foto con zoom lento e leggero spostamento verso il centro
    zoom = 1.0 + 0.10 * facile(t / 4.2)
    spostamento = -0.02 + 0.03 * facile(t / 4.2)
    fotogramma = finestra_zoom(foto, zoom, spostamento)
    fotogramma = ImageChops.multiply(fotogramma, vignetta_img)
    fotogramma = Image.blend(fotogramma, Image.new("RGB", (LARG, ALT), NERO), 0.18)

    # Fase 2: fondo scuro sfocato con alone dorato pulsante
    k = facile((t - T_FLASH) / 0.55)
    if k > 0:
        scena = fondale.copy()
        impulso = 0.42 + 0.16 * math.sin(2 * math.pi * 0.55 * t)
        scena = Image.alpha_composite(
            scena.convert("RGBA"), con_alpha(bagliore.getchannel("A").point(lambda v: int(v * impulso)), (255, 190, 90))
        ).convert("RGB")
        # Stessa vignettatura della foto: il logo resta al centro della luce
        scena = ImageChops.multiply(scena, vignetta_img)
        fotogramma = Image.blend(fotogramma, scena, k)

    # Flash bianco-dorato nel momento del colpo
    lampo = math.exp(-((t - T_LOGO + 0.10) ** 2) / 0.02)
    if lampo > 0.01:
        fotogramma = Image.blend(
            fotogramma,
            Image.new("RGB", (LARG, ALT), (255, 244, 216)),
            min(lampo * 0.75, 0.60),
        )

    # Fase 3: particelle dorate
    if t > T_FLASH:
        strato = Image.new("RGBA", (LARG, ALT), (0, 0, 0, 0))
        for particella in particelle:
            opacita = particella.alpha(t)
            if opacita <= 4:
                continue
            x, y = particella.posizione(t)
            ritaglio = sprite.resize((particella.lato, particella.lato), Image.Resampling.BILINEAR)
            ritaglio.putalpha(ritaglio.getchannel("A").point(lambda v: int(v * opacita / 255)))
            # paste ritaglia da sé quello che esce dal fotogramma (alpha_composite no)
            strato.paste(ritaglio, (x, y), ritaglio)
        fotogramma = Image.alpha_composite(fotogramma.convert("RGBA"), strato).convert("RGB")

    # Fase 4: logo oro con riflesso metallico
    if t > T_FLASH:
        u = min(max((t - T_FLASH) / 0.7, 0), 1)
        scala = 0.84 + 0.16 * rimbalzo(u)
        opacita_logo = min(max((t - T_FLASH) / 0.35, 0), 1)

        corrente = logo
        if T_RIFLESSO - 0.1 < t < T_RIFLESSO + 1.25:
            corrente = disegna_riflesso(
                logo, (t - (T_RIFLESSO - 0.1)) / 1.35
            )

        misura = (
            max(int(corrente.width * scala), 1),
            max(int(corrente.height * scala), 1),
        )
        corrente = corrente.resize(misura, Image.Resampling.BILINEAR)
        alone_scalato = alone.resize(misura, Image.Resampling.BILINEAR)
        alone_scalato.putalpha(
            alone_scalato.getchannel("A").point(
                lambda v: int(v * opacita_logo * (0.55 + 0.25 * math.sin(2 * math.pi * 0.7 * t)))
            )
        )

        x = (LARG - misura[0]) // 2
        y = int(ALT * 0.5 - misura[1] * 0.56)
        strato = Image.new("RGBA", (LARG, ALT), (0, 0, 0, 0))
        strato.paste(alone_scalato, (x, y), alone_scalato)
        corrente.putalpha(corrente.getchannel("A").point(lambda v: int(v * opacita_logo)))
        strato.paste(corrente, (x, y), corrente)
        fotogramma = Image.alpha_composite(fotogramma.convert("RGBA"), strato).convert("RGB")

    # Dissolvenza finale
    if t > T_FINE:
        fotogramma = Image.blend(
            fotogramma, Image.new("RGB", (LARG, ALT), NERO), facile((t - T_FINE) / (DURATA - T_FINE))
        )

    return fotogramma


def main() -> None:
    """Genera audio, frame e infine il file.mp4 con ffmpeg."""
    print("Generazione della colonna sonora...")
    genera_audio(AUDIO)

    print("Preparazione del logo e dei livelli...")
    foto = prepara_foto()
    logo, alone = crea_logo()
    fondale = sfondo_logo(foto)
    bagliore = bagliore_centrale()
    vignetta_img = vignetta()
    sprite = sprite_particella()
    caso = np.random.default_rng(2026)
    particelle = [Particella(caso) for _ in range(70)]

    ffmpeg = imageio_ffmpeg.get_ffmpeg_exe()
    comando = [
        ffmpeg,
        "-y",
        "-f", "rawvideo",
        "-pix_fmt", "rgb24",
        "-s", f"{LARG}x{ALT}",
        "-r", str(FPS),
        "-i", "pipe:0",
        "-i", str(AUDIO),
        "-c:v", "libx264",
        "-preset", "medium",
        "-crf", "18",
        "-pix_fmt", "yuv420p",
        "-c:a", "aac",
        "-b:a", "192k",
        "-shortest",
        "-movflags", "+faststart",
        str(VIDEO_MASTER),
    ]

    print(f"Rendering di {FRAME_TOTALI} frame ({LARG}x{ALT}, {FPS} fps, {DURATA:.0f} s)...")
    processo = subprocess.Popen(
        comando, stdin=subprocess.PIPE, stdout=subprocess.DEVNULL, stderr=subprocess.PIPE
    )

    for indice in range(FRAME_TOTALI):
        frame = costruisci_frame(
            indice, foto, logo, alone, fondale, bagliore, vignetta_img, sprite, particelle
        )
        processo.stdin.write(frame.tobytes())
        if indice % 60 == 0:
            print(f"  {indice}/{FRAME_TOTALI} frame")
    processo.stdin.close()

    uscita = processo.stderr.read().decode("utf-8", "replace")
    codice = processo.wait()
    if codice != 0:
        print(uscita[-3000:])
        raise SystemExit(f"ffmpeg è uscito con codice {codice}")

    print(f"Master pronto: {VIDEO_MASTER} ({VIDEO_MASTER.stat().st_size / 1024 / 1024:.1f} MB)")
    comprimi_per_web(ffmpeg)


def comprimi_per_web(ffmpeg: str) -> None:
    """
    Ricava dal master la versione 720p servita dal sito.

    Il ridimensionamento usa Lanczos (testo e bordi del logo restano netti), il
    bitrate scende con CRF 23 e l'audio passa a 128 kbit/s: la musica è la stessa,
    ma il file scende sotto i 2 MB. faststart sposta l'indice all'inizio, così il
    video parte mentre si scarica.
    """
    print(f"Compressione per il web ({LARG_WEB}x{ALT_WEB})...")
    VIDEO.parent.mkdir(parents=True, exist_ok=True)
    comando = [
        ffmpeg,
        "-y",
        "-i", str(VIDEO_MASTER),
        "-vf", f"scale={LARG_WEB}:{ALT_WEB}:flags=lanczos",
        "-c:v", "libx264",
        "-preset", "slow",
        "-crf", str(CRF_WEB),
        "-profile:v", "high",
        "-pix_fmt", "yuv420p",
        "-c:a", "aac",
        "-b:a", AUDIO_WEB,
        "-movflags", "+faststart",
        str(VIDEO),
    ]
    esito = subprocess.run(comando, capture_output=True, text=True)
    if esito.returncode != 0:
        print(esito.stderr[-2000:])
        raise SystemExit(f"ffmpeg è uscito con codice {esito.returncode}")

    master = VIDEO_MASTER.stat().st_size / 1024 / 1024
    web = VIDEO.stat().st_size / 1024 / 1024
    print(f"Video pronto: {VIDEO} ({web:.1f} MB, da un master di {master:.1f} MB)")


if __name__ == "__main__":
    main()
