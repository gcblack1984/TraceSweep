"""
Crea le immagini del pacchetto MSIX (store/Assets) a partire dal disegno dell'icona.
Richiede Pillow. Avvio: python tools/genera_asset_store.py
"""
from pathlib import Path

from PIL import Image

from genera_icona import icona

RADICE = Path(__file__).resolve().parent.parent
ASSETS = RADICE / "store" / "Assets"
SCALE = (100, 125, 150, 200, 400)
SFONDO = (20, 32, 46, 255)


def su_tela(larghezza, altezza, lato_icona, sfondo=(0, 0, 0, 0)):
    tela = Image.new("RGBA", (larghezza, altezza), sfondo)
    ic = icona(max(lato_icona, 16))
    tela.alpha_composite(ic, ((larghezza - ic.width) // 2, (altezza - ic.height) // 2))
    return tela


def salva(img, nome):
    img.save(ASSETS / nome)


def main():
    ASSETS.mkdir(parents=True, exist_ok=True)
    for f in ASSETS.glob("*.png"):
        f.unlink()

    for s in SCALE:
        k = s / 100
        # icona della barra delle applicazioni e del menu Start
        lato = round(44 * k)
        salva(icona(lato), f"Square44x44Logo.scale-{s}.png")
        # riquadri del menu Start: icona al 66% su fondo trasparente
        lato = round(150 * k)
        salva(su_tela(lato, lato, round(lato * 0.66)), f"Square150x150Logo.scale-{s}.png")
        lato = round(71 * k)
        salva(su_tela(lato, lato, round(lato * 0.7)), f"SmallTile.scale-{s}.png")
        lato = round(310 * k)
        salva(su_tela(lato, lato, round(lato * 0.55)), f"LargeTile.scale-{s}.png")
        w, h = round(310 * k), round(150 * k)
        salva(su_tela(w, h, round(h * 0.66)), f"Wide310x150Logo.scale-{s}.png")
        lato = round(50 * k)
        salva(icona(lato), f"StoreLogo.scale-{s}.png")
        w, h = round(620 * k), round(300 * k)
        salva(su_tela(w, h, round(h * 0.6), SFONDO), f"SplashScreen.scale-{s}.png")

    # versioni a dimensione fissa per barra delle applicazioni ed Esplora risorse
    for t in (16, 20, 24, 30, 32, 36, 40, 48, 60, 64, 72, 80, 96, 256):
        ic = icona(t)
        salva(ic, f"Square44x44Logo.targetsize-{t}.png")
        salva(ic, f"Square44x44Logo.targetsize-{t}_altform-unplated.png")
        salva(ic, f"Square44x44Logo.targetsize-{t}_altform-lightunplated.png")

    print(f"{len(list(ASSETS.glob('*.png')))} immagini in {ASSETS}")


if __name__ == "__main__":
    main()
