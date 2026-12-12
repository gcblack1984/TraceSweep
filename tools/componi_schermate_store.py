"""Immagini per la scheda del Microsoft Store (schermate 1920x1080, poster, box art). Richiede le catture in RAW."""
import json
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter, ImageFont

import sys
sys.path.insert(0, "/home/claude/tracesweep/tools")
from genera_icona import icona  # noqa: E402

RAW = Path("/home/claude/shots/raw_store")
OUT = Path("/home/claude/tracesweep/store/scheda")
OUT.mkdir(parents=True, exist_ok=True)
F = "/usr/share/fonts/opentype/inter/"
geo = json.loads((RAW / "geometrie.json").read_text())

NAVY = (20, 32, 46)
NAVY2 = (28, 46, 68)
BIANCO = (255, 255, 255)
GRIGIO = (169, 190, 212)
BLU = (47, 128, 237)


def font(peso, dim):
    return ImageFont.truetype(F + f"Inter-{peso}.otf", dim)


def sfondo(w, h):
    img = Image.new("RGB", (w, h), NAVY)
    d = ImageDraw.Draw(img)
    for y in range(h):
        t = y / h
        d.line([(0, y), (w, y)], fill=tuple(round(NAVY[i] + (NAVY2[i] - NAVY[i]) * t) for i in range(3)))
    return img


def finestra(nome):
    x, y, w, h = geo[nome]
    win = Image.open(RAW / f"{nome}.png").convert("RGB").crop((x, y, x + w, y + h))
    barra = 36
    tela = Image.new("RGB", (w, h + barra), (255, 255, 255))
    d = ImageDraw.Draw(tela)
    ic = icona(20)
    tela.paste(ic, (12, 8), ic)
    d.text((42, 9), "TraceSweep 1.3.0", font=font("Regular", 15), fill=(40, 40, 40))
    cx = w - 26
    d.line([(cx - 6, 12), (cx + 6, 24)], fill=(60, 60, 60))
    d.line([(cx - 6, 24), (cx + 6, 12)], fill=(60, 60, 60))
    d.rectangle([cx - 52, 12, cx - 40, 24], outline=(60, 60, 60))
    d.line([(cx - 98, 18), (cx - 86, 18)], fill=(60, 60, 60))
    tela.paste(win, (0, barra))
    return tela


def screenshot(nome, titolo, sotto, file):
    W, H = 1920, 1080
    img = sfondo(W, H)
    d = ImageDraw.Draw(img)
    d.text((120, 70), titolo, font=font("SemiBold", 52), fill=BIANCO)
    d.text((120, 146), sotto, font=font("Regular", 27), fill=GRIGIO)
    win = finestra(nome)
    k = 1560 / win.width
    win = win.resize((1560, round(win.height * k)), Image.LANCZOS)
    x, y = (W - win.width) // 2, 230
    ombra = Image.new("L", (W, H), 0)
    ImageDraw.Draw(ombra).rectangle([x, y + 10, x + win.width, y + win.height + 10], fill=160)
    ombra = ombra.filter(ImageFilter.GaussianBlur(22))
    img = Image.composite(Image.new("RGB", (W, H), (5, 10, 18)), img, ombra)
    img.paste(win, (x, y))
    img.save(OUT / file)
    print(file, img.size)


def poster(w, h, file, lato_icona, dim_nome, dim_sotto):
    img = sfondo(w, h)
    d = ImageDraw.Draw(img)
    ic = icona(lato_icona)
    yi = round(h * 0.30) - lato_icona // 2
    img.paste(ic, ((w - lato_icona) // 2, yi), ic)
    def centro(testo, f, y, colore):
        b = d.textbbox((0, 0), testo, font=f)
        d.text(((w - (b[2] - b[0])) / 2 - b[0], y), testo, font=f, fill=colore)
    y = yi + lato_icona + round(h * 0.06)
    centro("TraceSweep", font("SemiBold", dim_nome), y, BIANCO)
    y += round(dim_nome * 1.45)
    for riga in ("Metadati, testo nascosto", "e firme AI nei documenti"):
        centro(riga, font("Regular", dim_sotto), y, GRIGIO)
        y += round(dim_sotto * 1.35)
    img.save(OUT / file)
    print(file, img.size)


schermate = [
    ("04_ricerca", "Trova quello che nei documenti non si vede",
     "Testo nascosto, bianco su bianco, revisioni eliminate e commenti in Word, Excel e PowerPoint",
     "01_ricerca.png"),
    ("07_firme_ai", "Riconosce le firme dei contenuti generati da AI",
     "Content Credentials C2PA, metadati IPTC e parametri di generazione nelle immagini",
     "02_firme_ai.png"),
    ("05_unicode", "Mostra le istruzioni nascoste per gli assistenti AI",
     "I caratteri Unicode invisibili vengono decodificati e riportati in chiaro",
     "03_unicode.png"),
    ("06_excel", "Fogli molto nascosti, righe e celle invisibili",
     "Per ogni elemento trovato indica la posizione e il contenuto",
     "04_excel.png"),
    ("08_pulizia", "Toglie autore, società, percorsi e date",
     "Crea una copia pulita e un report con impronta SHA-256, senza toccare l'originale",
     "05_pulizia.png"),
    ("03_trascina", "Trascina file e cartelle e scegli cosa fare",
     "Lavora senza Internet: i documenti restano sul tuo computer",
     "06_trascinamento.png"),
]
for args in schermate:
    screenshot(*args)

poster(1440, 2160, "poster_2x3_1440x2160.png", 620, 150, 64)
poster(2160, 2160, "box_1x1_2160x2160.png", 760, 170, 72)
icona(300).save(OUT / "icona_1x1_300x300.png")
print("icona_1x1_300x300.png")
