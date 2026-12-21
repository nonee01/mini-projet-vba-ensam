"""Draw frmEtudiants, frmNotes and the « email sans @ » message as they look in Excel after Planche.

These are drawings, not screenshots: LibreOffice cannot run the forms (no ListBox.ColumnCount,
no UserForm.BackColor) and no Windows PC was at hand on 2026-12-19. Replace them with real
Excel captures when someone can take them.

Layout (positions and sizes in HIMETRIC, captions, font) was read from xl/vbaProject.bin of the
final workbook (streams frmEtudiants/f, /o and frmNotes/f, /o) with a patched oletools oleform.
Data comes from ameliorer_classeur_recu.py, styling from Planche in the paste-in code file.

    uv run --with pillow python -I src/captures_formulaires.py
"""
import sys
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

ICI = Path(__file__).resolve().parent
sys.path.insert(0, str(ICI))
from ameliorer_classeur_recu import ETUDIANTS, email  # noqa: E402

OUT = ICI.parent / "rapport" / "captures"
CODE = ICI.parent / "livrable" / "Code_VBA_commente.txt"   # the paste-in code, shipped as is
K = 2                       # drawn at 2x (192 dpi) for print
PX = 96 / 2540 * K          # HIMETRIC -> pixels
FONT_PT = 8.25              # TextProps FontHeight 165 twips, kept by Planche

INK, GREY, LIGHT, BTN, WHITE = (17, 17, 17), (85, 85, 85), (196, 196, 196), (242, 242, 242), (255, 255, 255)
SEL = (0, 120, 215)         # Windows selection colour
FONTS = "/usr/share/fonts/liberation/LiberationSans-{}.ttf"  # metric clone of Arial


def font(pt, bold=False):
    return ImageFont.truetype(FONTS.format("Bold" if bold else "Regular"), round(pt * 96 / 72 * K))


F = font(FONT_PT)

# name: (kind, left, top, width, height, caption), read from the workbook
FRM_ETUDIANTS = dict(size=(22357, 15505), caption="Gestion des étudiants", controls={
    "Label1": ("label", 212, 847, 3598, 846, "Code :"),
    "Label2": ("label", 212, 2752, 3598, 846, "Nom :"),
    "Label3": ("label", 212, 4657, 3598, 846, "Prénom :"),
    "Label4": ("label", 212, 6562, 3598, 846, "Email  :"),
    "Label5": ("label", 212, 8467, 3598, 846, "Filière :"),
    "txtCode": ("text", 4022, 635, 6562, 1270, ""),
    "txtNom": ("text", 4022, 2540, 6562, 1270, ""),
    "txtPrenom": ("text", 4022, 4445, 6562, 1270, ""),
    "txtEmail": ("text", 4022, 6350, 6562, 1270, ""),
    "cboFiliere": ("combo", 4022, 8255, 6561, 1270, ""),
    "btnAjouter": ("button", 13970, 847, 6350, 846, "Ajouter"),
    "btnModifier": ("button", 13970, 2752, 6350, 846, "Modifier"),
    "btnSupprimer": ("button", 13970, 4657, 6350, 846, "Supprimer"),
    "btnRechercher": ("button", 13970, 6562, 6350, 846, "Rechercher"),
    "lstEtudiants": ("list", 423, 9764, 21512, 4206, ""),
    "btnAfficher": ("button", 423, 14393, 6350, 846, "Afficher"),
    "btnVider": ("button", 7832, 14393, 6773, 846, "Vider"),
    "btnFermer": ("button", 15663, 14393, 6350, 846, "Fermer"),
})
FRM_NOTES = dict(size=(15346, 10557), caption="Gestion de Notes", controls={
    "Label1": ("label", 635, 847, 4445, 1270, "Code :"),
    "Label2": ("label", 635, 3387, 4445, 1270, "Note 1 :"),
    "Label3": ("label", 635, 5927, 4445, 1270, "Note 2 :"),
    "cboCode": ("combo", 5503, 635, 9313, 1693, ""),
    "txtNote1": ("text", 5503, 3175, 9313, 1588, ""),
    "txtNote2": ("text", 5503, 5715, 9313, 1588, ""),
    "btnEnregistrer": ("button", 4022, 8467, 7197, 1482, "Enregistrer"),
})
TITLE_H, FRAME = 31 * K, 1 * K


def mise_en_page(spec, code):
    """Apply a form's MiseEnPage (Place calls, inside size, ColumnWidths) from its section of the paste-in code."""
    import re
    corps = code.split("Private Sub MiseEnPage()")[1].split("End Sub")[0]
    pt = lambda v: round(float(v) * 2540 / 72)       # points -> HIMETRIC
    spec["size"] = (pt(re.search(r"InsideWidth \+ (\d+)", corps)[1]), pt(re.search(r"InsideHeight \+ (\d+)", corps)[1]))
    places = re.findall(r"Place (\w+), ([\d.]+), ([\d.]+), ([\d.]+), ([\d.]+)", corps)
    assert {n for n, *_ in places} == set(spec["controls"]), "MiseEnPage must place every control"
    for n, l, t, w, h in places:
        kind, *_, cap = spec["controls"][n]
        spec["controls"][n] = (kind, pt(l), pt(t), pt(w), pt(h), cap)
    if "ColumnWidths" in corps:
        spec["colw"] = [pt(v) for v in re.findall(r"([\d.]+) pt", re.search(r'ColumnWidths = "([^"]+)"', corps)[1])]


LOGO = ICI / "LOGO_ENSAM.png"
BANDE = 44                                           # pt, LogoFormulaire in Module1


def avec_logo(spec, code):
    """Shift every control down by the logo band, as LogoFormulaire does when the form opens."""
    assert f"c.Top = c.Top + {BANDE}" in code and f"frm.Height = frm.Height + {BANDE}" in code
    pt = 2540 / 72
    spec["controls"] = {n: (k, x, y + round(BANDE * pt), w, h, cap) for n, (k, x, y, w, h, cap) in spec["controls"].items()}
    spec["size"] = (spec["size"][0], spec["size"][1] + round(BANDE * pt))
    spec["logo"] = True


def box(c):
    _, x, y, w, h, _ = c
    return round(x * PX), round(y * PX), round((x + w) * PX), round((y + h) * PX)


def text_mid_y(d, top, bottom, s, f=F):
    a, b = d.textbbox((0, 0), "Hg", font=f)[1::2]
    return top + (bottom - top - (b - a)) // 2 - a


def bevel(d, x0, y0, x1, y1):
    """MSForms command button: classic 3D edge, face in BackColor."""
    d.rectangle((x0, y0, x1, y1), fill=BTN)
    d.line((x0, y0, x1, y0), fill=WHITE, width=K)
    d.line((x0, y0, x0, y1), fill=WHITE, width=K)
    d.line((x0, y1, x1, y1), fill=(105, 105, 105), width=K)
    d.line((x1, y0, x1, y1), fill=(105, 105, 105), width=K)
    d.line((x0 + K, y1 - K, x1 - K, y1 - K), fill=(160, 160, 160), width=K)
    d.line((x1 - K, y0 + K, x1 - K, y1 - K), fill=(160, 160, 160), width=K)


def triangle(d, cx, cy, s=3 * K):
    d.polygon([(cx - s, cy - s // 2), (cx + s, cy - s // 2), (cx, cy + s // 2 + 1)], fill=INK)


def draw_form(spec, values, list_rows=(), selected=None):
    w, h = round(spec["size"][0] * PX), round(spec["size"][1] * PX)
    img = Image.new("RGB", (w + 2 * FRAME, h + TITLE_H + FRAME), WHITE)
    d = ImageDraw.Draw(img)
    # Windows 11 frame: white title bar with the form caption, close button
    d.rectangle((0, 0, img.width - 1, img.height - 1), outline=(150, 150, 150), width=FRAME)
    ft = font(9)
    d.text((12 * K, text_mid_y(d, 0, TITLE_H, "Hg", ft)), spec["caption"], font=ft, fill=(90, 90, 90))
    cx = img.width - 23 * K
    for dx in (-5 * K, 5 * K):
        d.line((cx - 5 * K, TITLE_H // 2 - dx, cx + 5 * K, TITLE_H // 2 + dx), fill=INK, width=K)
    ox, oy = FRAME, TITLE_H
    if spec.get("logo"):
        lg = Image.open(LOGO).convert("RGBA")
        pt = PX * 2540 / 72                          # one point in pixels
        lg = lg.resize((round(144 * pt), round(30 * pt)), Image.LANCZOS)
        img.paste(lg, (ox + round(12 * pt), oy + round(8 * pt)), lg)
    for name, c in spec["controls"].items():
        x0, y0, x1, y1 = box(c)
        x0, x1, y0, y1 = x0 + ox, x1 + ox, y0 + oy, y1 + oy
        kind, cap = c[0], c[5]
        if kind == "label":
            d.text((x0, y0), cap, font=F, fill=GREY)
        elif kind == "button":
            bevel(d, x0, y0, x1, y1)
            tw = d.textlength(cap, font=F)
            d.text((x0 + (x1 - x0 - tw) / 2, text_mid_y(d, y0, y1, cap)), cap, font=F, fill=INK)
        elif kind in ("text", "combo"):
            d.rectangle((x0, y0, x1, y1), fill=WHITE, outline=LIGHT, width=K)
            d.text((x0 + 3 * K, y0 + 3 * K), values.get(name, ""), font=F, fill=INK)  # MSForms: top-aligned
            if kind == "combo":  # flat border, classic drop button
                bx0 = x1 - 13 * K
                bevel(d, bx0, y0 + K, x1 - K, y1 - K)
                triangle(d, (bx0 + x1) // 2, (y0 + y1) // 2)
        elif kind == "list":
            d.rectangle((x0, y0, x1, y1), fill=WHITE, outline=LIGHT, width=K)
            row_h = round(13 * K * FONT_PT / 8.25)
            cols = [v * PX for v in spec["colw"]] if "colw" in spec else [(x1 - x0 - 2 * K) / 5] * 5  # unset: equal
            y = y0 + K
            for i, row in enumerate(list_rows):
                if y + row_h > y1 - K:
                    break
                if i == selected:
                    d.rectangle((x0 + K, y, x1 - K, y + row_h - 1), fill=SEL)
                for j, cell in enumerate(row):
                    cx0, col_w = x0 + K + sum(cols[:j]) + 2 * K, cols[j]
                    cell = str(cell)
                    while d.textlength(cell, font=F) > col_w - 4 * K:  # cells are clipped to their column
                        cell = cell[:-1]
                    d.text((cx0, y + K), cell, font=F, fill=WHITE if i == selected else INK)
                y += row_h
    return img, (ox, oy)


def msgbox(img, text):
    """Excel MsgBox, vbOKOnly without icon, centred on the form."""
    fm = font(9)
    d0 = ImageDraw.Draw(img)
    tw = d0.textlength(text, font=fm)
    w, h = int(tw + 2 * 40 * K), 150 * K
    x0, y0 = (img.width - w) // 2, (img.height - h) // 2
    shadow = Image.new("RGB", img.size, (0, 0, 0))
    mask = Image.new("L", img.size, 0)
    ImageDraw.Draw(mask).rectangle((x0 + 3 * K, y0 + 5 * K, x0 + w + 3 * K, y0 + h + 5 * K), fill=40)
    img.paste(shadow, (0, 0), mask)
    d = ImageDraw.Draw(img)
    d.rectangle((x0, y0, x0 + w, y0 + h), fill=WHITE, outline=(150, 150, 150), width=K)
    d.text((x0 + 12 * K, y0 + 9 * K), "Microsoft Excel", font=fm, fill=INK)
    cx = x0 + w - 23 * K
    for dx in (-5 * K, 5 * K):
        d.line((cx - 5 * K, y0 + 16 * K - dx, cx + 5 * K, y0 + 16 * K + dx), fill=INK, width=K)
    d.text((x0 + 24 * K, y0 + 52 * K), text, font=fm, fill=INK)
    band = y0 + h - 50 * K
    d.rectangle((x0 + K, band, x0 + w - K, y0 + h - K), fill=(240, 240, 240))
    bw, bh = 88 * K, 26 * K
    bx, by = x0 + w - bw - 12 * K, band + (50 * K - bh) // 2
    d.rounded_rectangle((bx, by, bx + bw, by + bh), radius=4 * K, fill=(253, 253, 253), outline=SEL, width=2 * K)
    ok_w = d.textlength("OK", font=fm)
    d.text((bx + (bw - ok_w) / 2, text_mid_y(d, by, by + bh, "OK", fm)), "OK", font=fm, fill=INK)
    return img


def dropdown(img, origin, combo, items, hover):
    """Open list of cboCode: ListRows 8, vertical scroll bar when there are more items."""
    d = ImageDraw.Draw(img)
    x0, _, x1, y1 = box(combo)
    x0, x1, y1 = x0 + origin[0], x1 + origin[0], y1 + origin[1]
    row_h, rows = round(13 * K * FONT_PT / 8.25), min(8, len(items))
    y_end = y1 + rows * row_h + 2 * K
    d.rectangle((x0, y1, x1, y_end), fill=WHITE, outline=(100, 100, 100), width=K)
    sb = x1 - 17 * K if len(items) > rows else x1
    for i, it in enumerate(items[:rows]):
        y = y1 + K + i * row_h
        if i == hover:
            d.rectangle((x0 + K, y, sb - 1, y + row_h - 1), fill=SEL)
        d.text((x0 + 3 * K, y + K), it, font=F, fill=WHITE if i == hover else INK)
    if sb != x1:
        d.rectangle((sb, y1 + K, x1 - K, y_end - K), fill=(240, 240, 240))
        bevel(d, sb, y1 + K, x1 - K, y1 + 17 * K)
        bevel(d, sb, y_end - 17 * K, x1 - K, y_end - K)
        triangle(d, (sb + x1) // 2, y_end - 9 * K)
        tx = (sb + x1) // 2
        d.polygon([(tx - 3 * K, y1 + 11 * K), (tx + 3 * K, y1 + 11 * K), (tx, y1 + 7 * K)], fill=INK)
        bevel(d, sb, y1 + 18 * K, x1 - K, y1 + 18 * K + (y_end - y1 - 36 * K) * rows // len(items))
    return img


FR = lambda v: f"{v:g}".replace(".", ",")         # French Excel prints decimals with a comma


def fiche(etu, notes, saisie=None):
    """frmNotes with a code chosen: the card built in UserForm_Initialize, filled by cboCode_Change.
    notes None = no row in Notes yet; saisie = what is typed in the two note boxes."""
    PT = 2540 / 72                                   # points -> HIMETRIC
    spec = FRM_NOTES
    ctl = spec["controls"]
    _, cx, cy, cw, chh, _ = ctl["cboCode"]
    lx = ctl["Label1"][1]
    shifted = ctl
    code, nom, pre, fil = etu
    vals = dict(cboCode=code)
    if saisie:
        vals.update(txtNote1=FR(saisie[0]), txtNote2=FR(saisie[1]))
    img, (ox, oy) = draw_form(spec, vals)
    d = ImageDraw.Draw(img)
    X = lambda h: ox + round(h * PX)
    Y = lambda h: oy + round(h * PX)
    haut = cy + chh + 12 * PT
    f7, f9, f8 = font(7, True), font(9), font(8, True)
    if notes:
        moy = (notes[0] + notes[1]) / 2
        dec = "Admis" if moy >= 10 else "Ajourné"
        txt = f"{FR(notes[0])} et {FR(notes[1])}, moyenne {moy:.2f}".replace(".", ",")
    else:
        dec, txt = "", "pas encore de notes"
    lignes = [("NOM", f"{nom} {pre}"), ("FILIÈRE", fil), ("EMAIL", email(nom, pre)), ("NOTES", txt)]
    for k, (titre, val) in enumerate(lignes):        # LigneFiche
        t = haut + 14 * PT * k
        d.text((X(lx), Y(t + PT)), titre, font=f7, fill=(141, 141, 141))
        d.text((X(cx), Y(t)), val, font=f9, fill=INK)
    t = haut + 42 * PT
    d.text((X(cx + cw) - d.textlength(dec, font=f8), Y(t)), dec, font=f8, fill=(214, 39, 40) if dec == "Ajourné" else INK)
    assert haut + 58 * PT < shifted["txtNote1"][2], "card must end above Note 1"
    return img


def feuilles(e013):
    """Steps 1, 7 and 8: LibreOffice renders of the real workbook, then of a scratch copy with E013 added."""
    import subprocess, tempfile
    import ameliorer_classeur_recu as A
    from PIL import ImageChops
    tmp = Path(tempfile.mkdtemp(prefix="etapes-"))

    def pages(xlsm, dpi):
        subprocess.run(["soffice", f"-env:UserInstallation=file://{tmp}/lo", "--headless", "--convert-to", "pdf",
                        "--outdir", str(tmp), str(xlsm)], check=True, capture_output=True, timeout=180)
        pdf = tmp / (xlsm.stem + ".pdf")
        subprocess.run(["pdftoppm", "-r", str(dpi), "-png", str(pdf), str(tmp / xlsm.stem)], check=True)
        return sorted(tmp.glob(xlsm.stem + "-*.png"))

    def rogne(path):
        im = Image.open(path).convert("RGB")
        box = ImageChops.difference(im, Image.new("RGB", im.size, WHITE)).getbbox()
        im = im.crop(box)
        out = Image.new("RGB", (im.width + 32, im.height + 32), WHITE)
        out.paste(im, (16, 16))
        return out

    rogne(pages(A.OUT, 170)[0]).save(OUT / "accueil.png")                         # 1 ouverture
    A.ETUDIANTS.append(e013)                          # scratch copy only: the real workbook is not touched
    A.N = len(A.ETUDIANTS)
    A.OUT = tmp / "avec_E013.xlsm"
    A.main()
    p1, _, p3 = pages(A.OUT, 170)
    acc = rogne(p1)
    acc = acc.resize((round(acc.width * 1.3), round(acc.height * 1.3)), Image.LANCZOS)  # MsgBox at screen scale
    msgbox(acc, "PDF créé : D:\\Mini-projet VBA\\Notes.pdf").save(OUT / "etape7.png")

    page = Image.open(p3).convert("RGB")              # 8 Notes.pdf: LibreOffice ignores &G, so the banner goes on here
    dpi = page.width / 8.27
    band = Image.open(ICI / "bandeau_notes.png")
    band = band.resize((round(509 / 72 * dpi), round(44 / 72 * dpi)), Image.LANCZOS)
    page.paste(band, ((page.width - band.width) // 2, round(0.35 * dpi)), band)
    haut = page.crop((0, 0, page.width, round(4.9 * dpi)))
    bas = page.crop((0, page.height - round(0.7 * dpi), page.width, page.height))
    pdf = Image.new("RGB", (page.width, haut.height + bas.height), WHITE)
    pdf.paste(haut, (0, 0)); pdf.paste(bas, (0, haut.height))
    pdf.save(OUT / "etape8.png")


def main():
    code_vba = CODE.read_text(encoding="utf8")
    mise_en_page(FRM_ETUDIANTS, code_vba)
    mise_en_page(FRM_NOTES, code_vba.split("-----\nfrmNotes\n")[1])
    avec_logo(FRM_ETUDIANTS, code_vba)
    avec_logo(FRM_NOTES, code_vba)
    rows = [(c, n, p, f, email(n, p)) for c, n, p, f, *_ in ETUDIANTS]
    sel = 4  # E005
    c, n, p, f, e = rows[sel]
    img, _ = draw_form(FRM_ETUDIANTS, dict(txtCode=c, txtNom=n, txtPrenom=p, txtEmail=e, cboFiliere=f), rows, sel)
    img.save(OUT / "frmEtudiants.png")

    # test « Email abc.edu.umi.ac.ma » of the report's table 2, on a new code E013
    img, _ = draw_form(FRM_ETUDIANTS, dict(txtCode="E013", txtNom="NACIRI", txtPrenom="Rim",
                                           txtEmail="abc.edu.umi.ac.ma", cboFiliere="Génie Civil"), rows)
    msgbox(img, "Email invalide : il doit contenir @ et un point après.").save(OUT / "erreur.png")

    fiche(ETUDIANTS[2][:4], ETUDIANTS[2][4:]).save(OUT / "frmNotes.png")

    # ---- walkthrough of the report (section 4): one new student, E013, from the form to the PDF
    E013 = ("E013", "NACIRI", "Rim", "Génie Civil", 12.5, 8)
    img, _ = draw_form(FRM_ETUDIANTS, {}, rows)                                   # 2 Gérer les étudiants
    img.save(OUT / "etape2.png")
    rows13 = rows + [(*E013[:4], email(*E013[1:3]))]
    img, _ = draw_form(FRM_ETUDIANTS, {}, rows13)                                 # 4 email corrigé, Ajouter
    msgbox(img, "Étudiant ajouté.").save(OUT / "etape4.png")
    fiche(E013[:4], None, saisie=E013[4:]).save(OUT / "etape5.png")              # 5 Saisir les notes
    fiche(E013[:4], E013[4:], saisie=E013[4:]).save(OUT / "etape6.png")          # 6 Enregistrer, fiche à jour
    feuilles(E013)                                                                # 1, 7, 8 from LibreOffice

    # self-checks: every control inside its form, message text is the one in the VBA
    for spec in (FRM_ETUDIANTS, FRM_NOTES):
        for name, (_, x, y, w, h, _) in spec["controls"].items():
            assert x + w <= spec["size"][0] and y + h <= spec["size"][1], name
    d0 = ImageDraw.Draw(Image.new("RGB", (1, 1)))
    for j, w in enumerate(FRM_ETUDIANTS["colw"]):
        assert max(d0.textlength(str(r[j]), font=F) for r in rows13) <= w * PX - 4 * K, f"column {j} too narrow"
    code = CODE.read_text(encoding="utf8")
    for m in ('MsgBox "Email invalide : il doit contenir @ et un point après."', 'MsgBox "Étudiant ajouté."',
              'MsgBox "PDF créé : " & chemin', 'vNotes.Caption = "pas encore de notes"'):
        assert m in code, m
    print("wrote", ", ".join(p.name for p in sorted(OUT.glob("*.png"))))


if __name__ == "__main__":
    main()
