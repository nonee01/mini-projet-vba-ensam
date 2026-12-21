"""Header banner of the Notes PDF (Exporter): ENSAM logo and title in spaced capitals.

Excel puts it in the centre header (&G) of the Notes sheet, see ameliorer_classeur_recu.py.
Same look as the report: TeX Gyre Heros, ink and greys.

    uv run --with pillow python -I src/bandeau_pdf.py
"""
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

ICI = Path(__file__).resolve().parent
OUT = ICI / "bandeau_notes.png"
W_PT, H_PT = 509, 44          # printable width of A4 with 0.6 in margins, banner height
DPI = 300
S = DPI / 72                  # pixels per point
INK, GREY = (17, 17, 17), (110, 110, 110)
HEROS = "/usr/share/texmf-dist/fonts/opentype/public/tex-gyre/texgyreheros-{}.otf"


def spaced(d, xy, text, font, fill, track, anchor_right=False):
    """Letter-spaced text (like \\textls in the report); track in points."""
    widths = [d.textlength(ch, font=font) for ch in text]
    total = sum(widths) + track * S * (len(text) - 1)
    x, y = xy
    if anchor_right:
        x -= total
    for ch, w in zip(text, widths):
        d.text((x, y), ch, font=font, fill=fill)
        x += w + track * S
    return total


def main():
    W, H = round(W_PT * S), round(H_PT * S)
    img = Image.new("RGBA", (W, H), (255, 255, 255, 0))
    d = ImageDraw.Draw(img)

    logo = Image.open(ICI / "LOGO_ENSAM.png").convert("RGBA")
    lh = round(28 * S)
    logo = logo.resize((round(logo.width * lh / logo.height), lh), Image.LANCZOS)
    img.alpha_composite(logo, (0, round(4 * S)))

    title = ImageFont.truetype(HEROS.format("bold"), round(11 * S))
    sub = ImageFont.truetype(HEROS.format("regular"), round(8 * S))
    spaced(d, (W, round(6 * S)), "NOTES DES ÉTUDIANTS", title, INK, 1.6, anchor_right=True)
    spaced(d, (W, round(22 * S)), "Mini-projet VBA, module Excel avancé", sub, GREY, 0, anchor_right=True)

    img.save(OUT)
    print(f"wrote {OUT.name}: {W}x{H} px = {W_PT}x{H_PT} pt")


if __name__ == "__main__":
    main()
