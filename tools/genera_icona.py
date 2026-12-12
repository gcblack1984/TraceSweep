"""Disegna l'icona di TraceSweep (assets/icona.png e icona.ico). Richiede Pillow."""
from pathlib import Path
from PIL import Image, ImageDraw

RADICE = Path(__file__).resolve().parent.parent


def icona(n):
    S = 4 * n
    im = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    u = S / 256
    d.rounded_rectangle([8 * u, 8 * u, 248 * u, 248 * u], radius=52 * u, fill=(20, 32, 46, 255))
    x0, y0, x1, y1 = 58 * u, 40 * u, 168 * u, 200 * u
    d.polygon([(x0, y0), (x1 - 34 * u, y0), (x1, y0 + 34 * u), (x1, y1), (x0, y1)], fill=(238, 243, 248, 255))
    d.polygon([(x1 - 34 * u, y0), (x1 - 34 * u, y0 + 34 * u), (x1, y0 + 34 * u)], fill=(185, 199, 214, 255))
    for i in range(5):
        yy = y0 + (62 + i * 22) * u
        d.line([(x0 + 18 * u, yy), (x1 - (18 + (i % 2) * 30) * u, yy)], fill=(159, 179, 200, 255), width=int(9 * u))
    cx, cy, r = 168 * u, 170 * u, 40 * u
    d.line([(cx + 28 * u, cy + 28 * u), (cx + 66 * u, cy + 66 * u)], fill=(47, 128, 237, 255), width=int(22 * u))
    d.ellipse([cx - r, cy - r, cx + r, cy + r], outline=(47, 128, 237, 255), width=int(14 * u))
    return im.resize((n, n), Image.LANCZOS)


if __name__ == "__main__":
    (RADICE / "assets").mkdir(exist_ok=True)
    icona(256).save(RADICE / "assets" / "icona.png")
    icona(512).save(RADICE / "assets" / "icona_512.png")
    icona(256).save(RADICE / "icona.ico",
                    sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
    print("Icona creata")
