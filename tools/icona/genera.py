"""Ridisegna l'icona di New-BitmapIcona (originale/diario-rev31.ps1) e la salva come .ico multi-misura."""
import sys
from PIL import Image, ImageDraw

ARANCIO = (233, 78, 27, 255)


def disegna(lato: int) -> Image.Image:
    # si disegna a 4x e si riduce: è l'equivalente dell'antialias di GDI+
    k = 4
    L = lato * k
    img = Image.new("RGBA", (L, L), (0, 0, 0, 0))
    g = ImageDraw.Draw(img)
    g.rounded_rectangle([0, 0, L - 1, L - 1], radius=int(lato * 0.2) * k, fill=ARANCIO)
    w = max(1.5, lato * 0.075) * k
    bianco = (255, 255, 255, 255)
    # foglio con righe (attività)
    x0, y0 = lato * 0.16 * k, lato * 0.22 * k
    for i in range(3):
        y = y0 + i * lato * 0.18 * k
        g.line([x0, y, x0 + lato * 0.3 * k, y], fill=bianco, width=round(w))
        for x in (x0, x0 + lato * 0.3 * k):  # estremi arrotondati
            g.ellipse([x - w / 2, y - w / 2, x + w / 2, y + w / 2], fill=bianco)
    # orologio (tempo)
    m, dc = lato * 0.42 * k, lato * 0.44 * k
    top = lato * 0.4 * k
    g.ellipse([m, top, m + dc, top + dc], outline=bianco, width=round(w))
    c, cy = m + dc / 2, top + dc / 2
    for x2, y2 in ((c, cy - dc * 0.3), (c + dc * 0.25, cy)):
        g.line([c, cy, x2, y2], fill=bianco, width=round(w))
        g.ellipse([x2 - w / 2, y2 - w / 2, x2 + w / 2, y2 + w / 2], fill=bianco)
    g.ellipse([c - w / 2, cy - w / 2, c + w / 2, cy + w / 2], fill=bianco)
    return img.resize((lato, lato), Image.LANCZOS)


if __name__ == "__main__":
    out = sys.argv[1]
    grande = disegna(256)
    grande.save(out, format="ICO", sizes=[(16, 16), (32, 32), (48, 48), (256, 256)],
                append_images=[disegna(s) for s in (16, 32, 48)])
    grande.save(out.rsplit(".", 1)[0] + "-anteprima.png")
