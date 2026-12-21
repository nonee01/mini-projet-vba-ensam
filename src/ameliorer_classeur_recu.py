"""Build the improved workbook from the classmate's TP_VBA.xlsm without touching its VBA.

Only sheet, table and style XML change. vbaProject.bin, the UserForms, the buttons
(ctrlProps, vml) are copied byte for byte, because Linux tools cannot rewrite them.

    python3 -I src/ameliorer_classeur_recu.py

Reads  Reçu/TP_VBA - original reçu sur WhatsApp (2026-12-18).xlsm (never written)
Writes livrable/MiniProjet_VBA_ELAIDOUS_KIRM_MEHLABI.xlsm
"""
import io
import re
import sys
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

GITHUB = "https://github.com/nonee01/mini-projet-vba-ensam"
COPYRIGHT = "© 2026 Yassine El Aidous (nonee01). Tous droits réservés."

ICI = Path(__file__).resolve().parent.parent
SRC = ICI / "Reçu" / "TP_VBA - original reçu sur WhatsApp (2026-12-18).xlsm"
OUT = ICI / "livrable" / "MiniProjet_VBA_ELAIDOUS_KIRM_MEHLABI.xlsm"

FILIERES = ["Génie Mécanique", "Génie Industriel", "Génie Civil", "Intelligence Artificielle"]
GM, GI, GC, IA = FILIERES
# Code, Nom, Prénom, Filière, Note 1, Note 2. E001-E004 are the classmate's students.
ETUDIANTS = [
    ("E001", "ALAOUI", "Sara", GI, 12.5, 11),
    ("E002", "BENNANI", "Youssef", GM, 14, 15.5),
    ("E003", "IDRISSI", "Omar", GI, 9, 8),
    ("E004", "HAJJI", "Karim", GC, 8.5, 7),
    ("E005", "EL AMRANI", "Salma", IA, 16, 17.5),
    ("E006", "TAZI", "Mehdi", GC, 8, 9.5),
    ("E007", "BERRADA", "Imane", GM, 10.5, 12),
    ("E008", "CHRAIBI", "Adam", IA, 13, 14.5),
    ("E009", "OUAZZANI", "Hiba", GI, 15, 13.5),
    ("E010", "FASSI", "Rayan", GC, 10, 10),
    ("E011", "KETTANI", "Nada", IA, 11, 12.5),
    ("E012", "SEFRIOUI", "Ilyas", GM, 9.5, 9),
]
N = len(ETUDIANTS)
LAST = N + 1  # last data row


def email(nom, prenom):
    return f"{prenom.lower()}.{nom.lower().replace(' ', '')}@edu.umi.ac.ma"


def decision(m):
    return "Admis" if m >= 10 else "Ajourné"  # same rule as frmNotes.btnEnregistrer_Click


# ---------------------------------------------------------------- cells
def col(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def c_str(ref, text, s=0):
    return f'<c r="{ref}" s="{s}" t="inlineStr"><is><t xml:space="preserve">{escape(text)}</t></is></c>'


def c_num(ref, v, s=0):
    return f'<c r="{ref}" s="{s}"><v>{v}</v></c>'


def c_f(ref, formula, cached, s=0):
    if isinstance(cached, str):
        return f'<c r="{ref}" s="{s}" t="str"><f>{escape(formula)}</f><v>{escape(cached)}</v></c>'
    return f'<c r="{ref}" s="{s}"><f>{escape(formula)}</f><v>{cached}</v></c>'


def row(r, cells, ht=None):
    h = f' ht="{ht}" customHeight="1"' if ht else ""
    return f'<row r="{r}"{h}>{"".join(cells)}</row>'


# ---------------------------------------------------------------- styles
# planche technique, like rapport_final.tex: ink, greys, red only for Ajourné, no fills
INK, GREY, MID, LIGHT, RED = "FF111111", "FF555555", "FF8D8D8D", "FFC4C4C4", "FFD62728"
FONTS = [
    f'<font><b/><sz val="16"/><color rgb="{INK}"/><name val="Arial"/><family val="2"/></font>',    # 3 title
    f'<font><sz val="10"/><color rgb="{GREY}"/><name val="Arial"/><family val="2"/></font>',       # 4 subtitle
    f'<font><b/><sz val="9"/><color rgb="{MID}"/><name val="Arial"/><family val="2"/></font>',     # 5 small grey capitals
    f'<font><b/><sz val="11"/><color rgb="{INK}"/><name val="Arial"/><family val="2"/></font>',    # 6 kpi value
    f'<font><sz val="10"/><color rgb="{GREY}"/><name val="Arial"/><family val="2"/></font>',       # 7 label
    f'<font><b/><sz val="10"/><color rgb="{INK}"/><name val="Arial"/><family val="2"/></font>',    # 8 bold
    f'<font><sz val="10"/><color rgb="{INK}"/><name val="Arial"/><family val="2"/></font>',        # 9 body
]
FILLS = []
RULE = '<{0} style="{1}"><color rgb="{2}"/></{0}>'
BORDERS = [  # hairline rules only, no boxes (booktabs, as in the report)
    "<border><left/><right/><top/>" + RULE.format("bottom", "hair", LIGHT) + "<diagonal/></border>",                       # 1 row
    "<border><left/><right/>" + RULE.format("top", "thin", INK) + RULE.format("bottom", "thin", INK) + "<diagonal/></border>",  # 2 header
    "<border><left/><right/>" + RULE.format("top", "thin", INK) + RULE.format("bottom", "thin", INK) + "<diagonal/></border>",  # 3 total
]
CENTER = '<alignment horizontal="center" vertical="center"/>'
VC = '<alignment vertical="center"/>'
XF = '<xf numFmtId="{n}" fontId="{f}" fillId="{fi}" borderId="{b}" xfId="0"{a}>{al}</xf>'


def xf(n=0, f=0, fi=0, b=0, al=""):
    a = (' applyNumberFormat="1"' if n else "") + (' applyFont="1"' if f else "") + \
        (' applyFill="1"' if fi else "") + (' applyBorder="1"' if b else "") + (' applyAlignment="1"' if al else "")
    return XF.format(n=n, f=f, fi=fi, b=b, a=a, al=al)


S = {}  # style name -> cellXfs index
XFS = []
for name, kw in [
    ("title", dict(f=3, al=VC)), ("subtitle", dict(f=4, al=VC)), ("band", dict(f=5, al=VC)),
    ("label", dict(f=7, b=1, al=VC)), ("kpi", dict(f=6, b=1, al=CENTER)),
    ("kpi_pct", dict(n=9, f=6, b=1, al=CENTER)), ("kpi_dec", dict(n=2, f=6, b=1, al=CENTER)),
    ("th", dict(f=8, b=2, al=CENTER)), ("td", dict(f=9, b=1, al=VC)), ("td_int", dict(f=9, b=1, al=CENTER)),
    ("td_dec", dict(n=2, f=9, b=1, al=CENTER)), ("tot", dict(f=8, b=3, al=VC)),
    ("tot_int", dict(f=8, b=3, al=CENTER)), ("tot_dec", dict(n=2, f=8, b=3, al=CENTER)),
    ("dec", dict(n=2, al=CENTER)), ("center", dict(al=CENTER)), ("step", dict(f=9, al=VC)),
]:
    S[name] = 1 + len(XFS)
    XFS.append(xf(**kw))

DXFS = [f'<dxf><font><color rgb="{RED}"/></font></dxf>']  # 0 Ajourné


def add_to(xml, tag, items):
    m = re.search(rf'<{tag} count="(\d+)"([^>]*)>', xml)
    assert m, tag
    n = int(m.group(1))
    xml = xml.replace(m.group(0), f'<{tag} count="{n + len(items)}"{m.group(2)}>', 1)
    return xml.replace(f"</{tag}>", "".join(items) + f"</{tag}>", 1), n


def styles(xml):
    xml, nf = add_to(xml, "fonts", FONTS)
    xml = xml.replace('<name val="Aptos Narrow"/><family val="2"/><scheme val="minor"/>', '<name val="Arial"/><family val="2"/>')
    xml = xml.replace('<name val="Aptos Narrow"/>', '<name val="Arial"/>')
    nfi = int(re.search(r'<fills count="(\d+)"', xml).group(1))
    xml, nb = add_to(xml, "borders", BORDERS)
    xml, nx = add_to(xml, "cellXfs", XFS)
    assert (nf, nfi, nb, nx) == (3, 2, 1, 1), "styles.xml changed: indices above assume the original"
    return xml.replace('<dxfs count="0"/>', f'<dxfs count="{len(DXFS)}">{"".join(DXFS)}</dxfs>', 1)


# ---------------------------------------------------------------- sheets
def put_sheetdata(xml, rows, dim):
    xml = re.sub(r"<sheetData>.*</sheetData>|<sheetData/>", "<sheetData>" + "".join(rows) + "</sheetData>", xml, flags=re.S)
    return re.sub(r'<dimension ref="[^"]*"/>', f'<dimension ref="{dim}"/>', xml)


def before(xml, tag, text):
    assert tag in xml, tag
    return xml.replace(tag, text + tag, 1)


def etudiants(xml):
    rows = [row(1, [c_str(f"{c}1", t) for c, t in zip("ABCDE", ["Code", "Nom", "Prénom", "Filière", "Email"])])]
    for i, (code, nom, pre, fil, *_ ) in enumerate(ETUDIANTS, start=2):
        rows.append(row(i, [c_str(f"A{i}", code), c_str(f"B{i}", nom), c_str(f"C{i}", pre),
                            c_str(f"D{i}", fil), c_str(f"E{i}", email(nom, pre))]))
    xml = put_sheetdata(xml, rows, f"A1:E{LAST}")
    xml = re.sub(r"<cols>.*?</cols>", '<cols><col min="1" max="1" width="10" customWidth="1"/>'
                 '<col min="2" max="3" width="18" customWidth="1"/><col min="4" max="4" width="26" customWidth="1"/>'
                 '<col min="5" max="5" width="34" customWidth="1"/></cols>', xml, flags=re.S)
    xml = xml.replace('<sheetView tabSelected="1" zoomScale="95" workbookViewId="0"><selection activeCell="J9" sqref="J9"/></sheetView>',
                      '<sheetView showGridLines="0" zoomScale="110" zoomScaleNormal="110" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
                      '<selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView>')
    assert 'state="frozen"' in xml
    liste = ",".join(FILIERES)
    dv = (f'<dataValidations count="1"><dataValidation type="list" allowBlank="1" showErrorMessage="1" '
          f'errorTitle="Filière" error="Choisissez une des 4 filières." sqref="D2:D500"><formula1>"{escape(liste)}"</formula1>'
          f'</dataValidation></dataValidations>')
    xml = before(xml, "<pageMargins", dv)
    xml = xml.replace('header="0.3" footer="0.3"/>', 'header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="portrait" fitToHeight="0"/>', 1)
    assert "<pageSetup " in xml
    return xml.replace('<sheetPr codeName="Etudiants"/>', '<sheetPr codeName="Etudiants">'
                       '<pageSetUpPr fitToPage="1"/></sheetPr>')


def notes(xml):
    # headers sit over their data: centred for the centred columns, left for Nom
    rows = [row(1, [c_str(f"{c}1", t, 0 if c == "B" else S["center"])
                    for c, t in zip("ABCDEF", ["Code", "Nom", "Note 1", "Note 2", "Moyenne", "Décision"])])]
    for i, (code, nom, _, _, n1, n2) in enumerate(ETUDIANTS, start=2):
        m = (n1 + n2) / 2
        rows.append(row(i, [c_str(f"A{i}", code, S["center"]), c_str(f"B{i}", nom), c_num(f"C{i}", n1, S["dec"]),
                            c_num(f"D{i}", n2, S["dec"]), c_num(f"E{i}", m, S["dec"]), c_str(f"F{i}", decision(m), S["center"])]))
    xml = put_sheetdata(xml, rows, f"A1:F{LAST}")
    # wide enough (97 units, about 509 pt) for the table to span the PDF banner
    xml = re.sub(r"<cols>.*?</cols>", '<cols><col min="1" max="1" width="12" customWidth="1"/>'
                 '<col min="2" max="2" width="24" customWidth="1"/><col min="3" max="5" width="15" customWidth="1"/>'
                 '<col min="6" max="6" width="16" customWidth="1"/></cols>', xml, flags=re.S)
    xml = xml.replace('<sheetView workbookViewId="0"><selection activeCell="F12" sqref="F12"/></sheetView>',
                      '<sheetView showGridLines="0" zoomScale="110" zoomScaleNormal="110" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
                      '<selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView>')
    assert 'state="frozen"' in xml
    cf = ('<conditionalFormatting sqref="F2:F500">'
          '<cfRule type="cellIs" dxfId="0" priority="1" operator="equal"><formula>"Ajourné"</formula></cfRule></conditionalFormatting>')
    dv = ('<dataValidations count="1"><dataValidation type="decimal" allowBlank="1" showErrorMessage="1" '
          'errorTitle="Note" error="Une note est un nombre entre 0 et 20." sqref="C2:D500">'
          '<formula1>0</formula1><formula2>20</formula2></dataValidation></dataValidations>')
    xml = before(xml, "<pageMargins", cf + dv)
    # Exporter prints this sheet: one page wide, the banner of bandeau_pdf.py on top (&G, see LOGO_HF),
    # our names, page number and date at the bottom. Taller top margin so the logo clears the table.
    A = '&amp;"Arial,Normal"&amp;8'
    xml = xml.replace('<pageSetup orientation="portrait" r:id="rId1"/>',
                      '<pageSetup paperSize="9" orientation="portrait" fitToHeight="0" r:id="rId1"/>'
                      f'<headerFooter><oddHeader>&amp;C&amp;G</oddHeader>'
                      f'<oddFooter>&amp;L{A}Yassine El Aidous, Anas Kirm, Mohamed Mehlabi&amp;C{A}Page &amp;P sur &amp;N&amp;R{A}Édité le &amp;D</oddFooter></headerFooter>')
    assert "<headerFooter>" in xml
    xml = before(xml, "<pageMargins", '<printOptions horizontalCentered="1"/>')
    xml, k = re.subn(r'<pageMargins [^>]*/>', '<pageMargins left="0.6" right="0.6" top="1.15" bottom="0.8" header="0.35" footer="0.35"/>', xml)
    assert k == 1
    xml = xml.replace('<legacyDrawing r:id="rId3"/>', '<legacyDrawing r:id="rId3"/><legacyDrawingHF r:id="rIdHF1"/>', 1)
    assert "legacyDrawingHF" in xml
    return xml.replace('<sheetPr codeName="Notes"/>',
                       '<sheetPr codeName="Notes"><pageSetUpPr fitToPage="1"/></sheetPr>')


def stats():
    """Values of the Accueil formulas, computed here for the cached <v> and the self-check."""
    moy = {e[0]: (e[4] + e[5]) / 2 for e in ETUDIANTS}
    par = []
    for fil in FILIERES:
        codes = [e[0] for e in ETUDIANTS if e[3] == fil]
        adm = sum(moy[c] >= 10 for c in codes)
        aj = len(codes) - adm
        par.append((fil, len(codes), adm, aj, sum(moy[c] for c in codes) / len(codes)))
    adm = sum(m >= 10 for m in moy.values())
    return dict(inscrits=N, notes=N, admis=adm, ajournes=N - adm, taux=adm / N,
                moyenne=sum(moy.values()) / N, max=max(moy.values()), par=par)


MODE_EMPLOI = [
    ("00", "À l'ouverture, cliquer sur « Activer le contenu » dans le bandeau jaune pour autoriser les macros."),
    ("01", "Gérer les étudiants : remplir le code, le nom, le prénom, la filière et l'email, puis Ajouter. "
           "Un clic sur une ligne de la liste remplit les zones pour Modifier ou Supprimer (ses notes partent avec lui)."),
    ("", "Rechercher retrouve un étudiant à partir de son code. Afficher recharge la liste, Vider efface les zones."),
    ("02", "Saisir les notes : choisir le code, la fiche de l'étudiant s'affiche, taper les deux notes (de 0 à 20) puis Enregistrer. "
           "Une nouvelle saisie remplace les anciennes notes."),
    ("03", "Les statistiques et le graphique de cette page se mettent à jour tout seuls."),
    ("04", "Exporter les notes en PDF : Notes.pdf est créé dans le dossier du classeur et s'ouvre. "
           "Le classeur doit être enregistré sur l'ordinateur, pas dans OneDrive."),
]


def accueil(xml):
    st = stats()
    E, Nn = "Etudiants!$A$2:$A$500", "Notes!$A$2:$A$500"
    rows = [row(1, [c_str("B1", "GESTION DES ÉTUDIANTS", S["title"])], ht=30),
            row(2, [c_str("B2", "Mini-projet VBA, module Excel avancé. Yassine El Aidous, Anas Kirm, Mohamed Mehlabi", S["subtitle"])], ht=18),
            row(3, [c_str("B3", "ACTIONS", S["band"]), c_str("G3", "STATISTIQUES", S["band"]),
                    c_str("M3", "RÉSULTATS PAR FILIÈRE", S["band"])], ht=24)]
    kpis = [
        ("Étudiants inscrits", f"COUNTA({E})", st["inscrits"], "kpi"),
        ("Étudiants notés", f"COUNTA({Nn})", st["notes"], "kpi"),
        ("Admis", 'COUNTIF(Notes!$F$2:$F$500,"Admis")', st["admis"], "kpi"),
        ("Ajournés", 'COUNTIF(Notes!$F$2:$F$500,"Ajourné")', st["ajournes"], "kpi"),
        ("Taux de réussite", "IF(H5=0,0,H6/H5)", st["taux"], "kpi_pct"),
        ("Moyenne de la promotion", 'IF(H5=0,"",AVERAGE(Notes!$E$2:$E$500))', st["moyenne"], "kpi_dec"),
        ("Meilleure moyenne", 'IF(H5=0,"",MAX(Notes!$E$2:$E$500))', st["max"], "kpi_dec"),
    ]
    for r, (lab, f, v, s) in enumerate(kpis, start=4):
        rows.append(row(r, [c_str(f"G{r}", lab, S["label"]), c_f(f"H{r}", f, v, S[s])]))
    rows.append(row(12, [c_str(f"{c}12", t, S["th"]) for c, t in zip("GHIJK", ["Filière", "Inscrits", "Admis", "Ajournés", "Moyenne"])]))
    for r, (fil, ins, adm, aj, moy) in enumerate(st["par"], start=13):
        a = (f'SUMPRODUCT((Etudiants!$D$2:$D$500=$G{r})*(COUNTIFS({Nn},{E},Notes!$F$2:$F$500,"{{}}")>0))')
        rows.append(row(r, [
            c_str(f"G{r}", fil, S["td"]),
            c_f(f"H{r}", f"COUNTIF(Etudiants!$D$2:$D$500,$G{r})", ins, S["td_int"]),
            c_f(f"I{r}", a.format("Admis"), adm, S["td_int"]),
            c_f(f"J{r}", a.format("Ajourné"), aj, S["td_int"]),
            c_f(f"K{r}", f'IF(I{r}+J{r}=0,"",SUMPRODUCT((Etudiants!$D$2:$D$500=$G{r})*SUMIF({Nn},{E},Notes!$E$2:$E$500))/(I{r}+J{r}))',
                moy, S["td_dec"]),
        ]))
    rows.append(row(17, [c_str("G17", "Total", S["tot"]), c_f("H17", "SUM(H13:H16)", st["inscrits"], S["tot_int"]),
                         c_f("I17", "SUM(I13:I16)", st["admis"], S["tot_int"]), c_f("J17", "SUM(J13:J16)", st["ajournes"], S["tot_int"]),
                         c_f("K17", "H9", st["moyenne"], S["tot_dec"])]))
    # mode d'emploi for whoever opens the file first (the teacher): one line per action, overflowing to the right
    rows.append(row(20, [c_str("B20", "MODE D'EMPLOI", S["band"])], ht=24))
    for r, (n, t) in enumerate(MODE_EMPLOI, start=21):
        rows.append(row(r, [c_str(f"B{r}", n, S["band"]), c_str(f"C{r}", t, S["step"])], ht=17))
    rows.append(row(28, [c_str("B28", COPYRIGHT, S["step"])], ht=17))
    rows.append(row(29, [c_str("B29", "Code source : " + GITHUB, S["step"])], ht=17))
    last = 29
    xml = put_sheetdata(xml, rows, f"A1:S{last}")
    xml = before(xml, "<sheetData>", '<cols><col min="1" max="1" width="2.5" customWidth="1"/>'
                 '<col min="2" max="5" width="9" customWidth="1"/><col min="6" max="6" width="3" customWidth="1"/><col min="7" max="7" width="27" customWidth="1"/>'
                 '<col min="8" max="11" width="11" customWidth="1"/><col min="12" max="12" width="3" customWidth="1"/></cols>')
    # the grey form-control buttons are replaced by shapes (see BOUTONS), so drop their legacy parts
    xml, n = re.subn(r'<legacyDrawing r:id="rId2"/>', "", xml)
    xml, m = re.subn(r'<mc:AlternateContent xmlns:mc="[^"]+"><mc:Choice Requires="x14"><controls>.*?</controls></mc:Choice></mc:AlternateContent>', "", xml, flags=re.S)
    assert n == m == 1, (n, m)
    xml = xml.replace('<sheetView workbookViewId="0"><selection activeCell="I13" sqref="I13"/></sheetView>',
                      '<sheetView showGridLines="0" tabSelected="1" workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView>')
    assert 'tabSelected="1"' in xml
    xml = xml.replace('<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>',
                      '<hyperlinks><hyperlink ref="B29" r:id="rIdGit"/></hyperlinks>'
                      '<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/>'
                      '<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="1"/>')
    assert 'orientation="landscape"' in xml
    return xml.replace('<sheetPr codeName="Accueil"/>', '<sheetPr codeName="Accueil">'
                       '<pageSetUpPr fitToPage="1"/></sheetPr>'), st


def table(xml, last):
    xml = re.sub(r'ref="A1:([A-Z])\d+"', lambda m: f'ref="A1:{m.group(1)}{last}"', xml)
    xml = xml.replace('name="TableStyleMedium2"', 'name="TableStyleLight1"').replace('showRowStripes="1"', 'showRowStripes="0"')
    assert 'TableStyleLight1' in xml and 'showRowStripes="0"' in xml
    return xml.replace('name="Prénom "', 'name="Prénom"')


# ---------------------------------------------------------------- header logo of the Notes PDF
LOGO = ICI / "src" / "LOGO_ENSAM.png"        # 1136 x 236 px, same file as the report cover
BANDEAU = ICI / "src" / "bandeau_notes.png"   # from bandeau_pdf.py: logo and title
BANDEAU_PT = (509, 44)                        # printable width of A4 with 0.6 in margins
LOGO_HF = ('<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
           'xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="9"/></o:shapelayout>'
           '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f">'
           '<v:stroke joinstyle="miter"/><v:formulas><v:f eqn="if lineDrawn pixelLineWidth 0"/><v:f eqn="sum @0 1 0"/><v:f eqn="sum 0 0 @1"/>'
           '<v:f eqn="prod @2 1 2"/><v:f eqn="prod @3 21600 pixelWidth"/><v:f eqn="prod @3 21600 pixelHeight"/><v:f eqn="sum @0 0 1"/>'
           '<v:f eqn="prod @6 1 2"/><v:f eqn="prod @7 21600 pixelWidth"/><v:f eqn="sum @8 21600 0"/><v:f eqn="prod @7 21600 pixelHeight"/>'
           '<v:f eqn="sum @10 21600 0"/></v:formulas><v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>'
           '<o:lock v:ext="edit" aspectratio="t"/></v:shapetype>'
           '<v:shape id="CH" o:spid="_x0000_s9217" type="#_x0000_t75" style="position:absolute;margin-left:0;margin-top:0;'
           'width:{w:.1f}pt;height:{h:.1f}pt;z-index:1"><v:imagedata o:relid="rId1" o:title="ENSAM"/><o:lock v:ext="edit" rotation="t"/></v:shape></xml>')


def logo_parts(parts):
    """Header picture of sheet3 (Notes): VML part, its rel to the PNG, the sheet rel and the png content type."""
    parts["xl/media/logo_ensam.png"] = LOGO.read_bytes()
    parts["xl/media/bandeau_notes.png"] = BANDEAU.read_bytes()
    parts["xl/drawings/vmlDrawingHF1.vml"] = LOGO_HF.format(w=BANDEAU_PT[0], h=BANDEAU_PT[1]).encode()
    parts["xl/drawings/_rels/vmlDrawingHF1.vml.rels"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/bandeau_notes.png"/>'
        '</Relationships>').encode()
    r3 = "xl/worksheets/_rels/sheet3.xml.rels"
    parts[r3] = parts[r3].decode().replace("</Relationships>", '<Relationship Id="rIdHF1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawingHF1.vml"/></Relationships>').encode()
    ct = parts["[Content_Types].xml"].decode()
    if 'Extension="png"' not in ct:
        ct = ct.replace("<Default ", '<Default Extension="png" ContentType="image/png"/><Default ', 1)
    parts["[Content_Types].xml"] = ct.encode()


# ENSAM logo at the top right of Accueil, right edge on column T where the chart ends
_LH = 28 * 12700                                   # 28 pt in EMU
_LW = round(_LH * 1136 / 236)
LOGO_ACCUEIL = ('<xdr:oneCellAnchor><xdr:from><xdr:col>16</xdr:col>'
                f'<xdr:colOff>{3 * 609600 - _LW}</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>63500</xdr:rowOff></xdr:from>'
                f'<xdr:ext cx="{_LW}" cy="{_LH}"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="9200" name="Logo ENSAM"/>'
                '<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>'
                '<xdr:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rIdLogo1"/>'
                '<a:stretch><a:fillRect/></a:stretch></xdr:blipFill>'
                f'<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{_LW}" cy="{_LH}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>'
                '</xdr:pic><xdr:clientData/></xdr:oneCellAnchor>')
assert 3 * 609600 > _LW  # 3 default columns (Q, R, S) are wider than the logo


# ---------------------------------------------------------------- buttons
BOUTONS = [("01", "Gérer les étudiants", "Ouvrir", 3), ("02", "Saisir les notes", "OuvrirNotes", 6),
           ("03", "Exporter les notes en PDF", "Exporter", 9)]  # number, text, macro, 0-based row
BOUTON = ('<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'
          '<xdr:ext cx="2466000" cy="381000"/><xdr:sp macro="[0]!{macro}" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{id}" name="Bouton {num}"/><xdr:cNvSpPr/></xdr:nvSpPr>'
          '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2466000" cy="381000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
          '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="111111"/></a:solidFill></a:ln></xdr:spPr>'
          '<xdr:txBody><a:bodyPr lIns="108000" rIns="72000" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="l"/>'
          '<a:r><a:rPr lang="fr-FR" sz="900" b="1"><a:solidFill><a:srgbClr val="8D8D8D"/></a:solidFill><a:latin typeface="Arial"/><a:cs typeface="Arial"/></a:rPr><a:t>{num}   </a:t></a:r>'
          '<a:r><a:rPr lang="fr-FR" sz="1000" b="1"><a:solidFill><a:srgbClr val="111111"/></a:solidFill><a:latin typeface="Arial"/><a:cs typeface="Arial"/></a:rPr><a:t>{text}</a:t></a:r>'
          '</a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:oneCellAnchor>')


def boutons():
    return "".join(BOUTON.format(row=r, macro=m, id=9100 + i, num=n, text=escape(t)) for i, (n, t, m, r) in enumerate(BOUTONS))


# ---------------------------------------------------------------- chart
def chart_parts():
    """Stacked Admis / Ajournés bars per filière, drawn by openpyxl in a scratch book, then transplanted."""
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, Reference
    wb = Workbook()
    ws = wb.active
    ws.title = "Accueil"
    for r in range(12, 18):
        for c in range(7, 12):
            ws.cell(r, c, 1)
    ch = BarChart()
    ch.type, ch.grouping, ch.overlap = "col", "stacked", 100
    ch.title = None
    ch.y_axis.title = None
    ch.y_axis.majorUnit = 1
    ch.y_axis.delete = False
    ch.x_axis.delete = False
    ch.add_data(Reference(ws, min_col=9, max_col=10, min_row=12, max_row=16), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=7, min_row=13, max_row=16))
    ch.y_axis.majorGridlines = None
    ch.gapWidth = 80
    for s, color in zip(ch.series, ("111111", "D62728")):  # Admis ink, Ajourné red, both hollow
        s.graphicalProperties.noFill = True
        s.graphicalProperties.line.solidFill = color
        s.graphicalProperties.line.width = 12700  # 1 pt
    ch.legend.position = "b"
    from openpyxl.chart.shapes import GraphicalProperties
    from openpyxl.chart.text import RichText
    from openpyxl.drawing.line import LineProperties
    from openpyxl.drawing.text import CharacterProperties, Font, Paragraph, ParagraphProperties
    cp = CharacterProperties(latin=Font(typeface="Arial"), sz=900, solidFill="555555")
    for part in (ch.x_axis, ch.y_axis, ch.legend):
        part.txPr = RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])
    for ax in (ch.x_axis, ch.y_axis):
        ax.graphicalProperties = GraphicalProperties(ln=LineProperties(solidFill="8D8D8D", w=6350))
    ch.graphical_properties = GraphicalProperties(ln=LineProperties(noFill=True))
    ch.width, ch.height = 12, 7.5
    ws.add_chart(ch, "M4")
    buf = io.BytesIO()
    wb.save(buf)
    z = zipfile.ZipFile(buf)
    chart = z.read("xl/charts/chart1.xml")
    anchor = re.search(rb"<(\w+:)?(oneCellAnchor|twoCellAnchor).*</\1?\2>", z.read("xl/drawings/drawing1.xml"), re.S).group(0)
    return chart, anchor


def main():
    zin = zipfile.ZipFile(SRC)
    names = zin.namelist()
    parts = {n: zin.read(n) for n in names}
    gone = {"xl/ctrlProps/ctrlProp1.xml", "xl/ctrlProps/ctrlProp2.xml", "xl/ctrlProps/ctrlProp3.xml", "xl/drawings/vmlDrawing1.vml"}
    keep = {n: parts[n] for n in names if n.startswith(("xl/vbaProject", "xl/ctrlProps", "xl/drawings/vml")) and n not in gone}
    assert "xl/vbaProject.bin" in keep and len(keep) >= 5
    for n in gone:
        del parts[n]
    names = [n for n in names if n not in gone]
    r1 = "xl/worksheets/_rels/sheet1.xml.rels"
    rels1, k = re.subn(r'<Relationship Id="rId[2-5]" Type="[^"]+/(?:ctrlProp|vmlDrawing)" Target="[^"]+"/>', "", parts[r1].decode())
    assert k == 4, k
    rels1 = rels1.replace("</Relationships>", '<Relationship Id="rIdGit" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
                          f'Target="{GITHUB}" TargetMode="External"/></Relationships>')
    parts[r1] = rels1.encode()
    ct = parts["[Content_Types].xml"].decode()
    for i in (1, 2, 3):
        ct, k = re.subn(rf'<Override PartName="/xl/ctrlProps/ctrlProp{i}.xml"[^>]*/>', "", ct)
        assert k == 1
    parts["[Content_Types].xml"] = ct.encode()

    parts["xl/styles.xml"] = styles(parts["xl/styles.xml"].decode()).encode()
    parts["xl/worksheets/sheet2.xml"] = etudiants(parts["xl/worksheets/sheet2.xml"].decode()).encode()
    parts["xl/worksheets/sheet3.xml"] = notes(parts["xl/worksheets/sheet3.xml"].decode()).encode()
    acc, st = accueil(parts["xl/worksheets/sheet1.xml"].decode())
    parts["xl/worksheets/sheet1.xml"] = acc.encode()
    # tab colours in the plate palette: ink for Accueil, mid grey for the two data sheets
    for i, (nom, rgb) in enumerate([("Accueil", "111111"), ("Etudiants", "8C8C8C"), ("Notes", "8C8C8C")], start=1):
        n = f"xl/worksheets/sheet{i}.xml"
        x, k = re.subn(rf'<sheetPr codeName="{nom}">', rf'<sheetPr codeName="{nom}"><tabColor rgb="FF{rgb}"/>', parts[n].decode())
        assert k == 1, nom
        parts[n] = x.encode()
    parts["xl/tables/table1.xml"] = table(parts["xl/tables/table1.xml"].decode(), LAST).encode()
    parts["xl/tables/table2.xml"] = table(parts["xl/tables/table2.xml"].decode(), LAST).encode()
    wbx = parts["xl/workbook.xml"].decode()
    wbx = re.sub(r'activeTab="\d+"', 'activeTab="0"', wbx) if "activeTab=" in wbx else wbx.replace("<workbookView ", '<workbookView activeTab="0" ', 1)
    parts["xl/workbook.xml"] = wbx.encode()

    # chart on Accueil, right of the dashboard
    chart, anchor = chart_parts()
    anchor = anchor.decode()
    if not anchor.startswith("<xdr:"):
        anchor = re.sub(r"<(/?)(?!xdr:|a:|c:|r:)(\w+)", r"<\1xdr:\2", anchor)
    anchor = anchor.replace('r:id="rId1"', 'r:id="rIdChart1"')
    anchor = re.sub(r'cNvPr id="\d+"', 'cNvPr id="9001"', anchor)  # unique among the button shapes, or Excel repairs the file
    d1, k = re.subn(r"<mc:AlternateContent .*?</mc:AlternateContent>", "", parts["xl/drawings/drawing1.xml"].decode(), flags=re.S)
    assert k == 3 and "<xdr:sp" not in d1, k  # only the 3 form-control twins were there
    d1 = d1.replace("</xdr:wsDr>", boutons() + LOGO_ACCUEIL + "</xdr:wsDr>")
    if 'xmlns:c="' not in d1.split(">", 2)[1] and 'xmlns:c="' not in anchor.split("<c:chart ", 1)[1].split(">", 1)[0]:
        anchor = anchor.replace("<c:chart ", '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ', 1)
    if 'xmlns:r="' not in d1.split(">", 2)[1] and 'xmlns:r="' not in anchor.split("<c:chart ", 1)[1].split(">", 1)[0]:
        anchor = anchor.replace("<c:chart ", '<c:chart xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ', 1)
    parts["xl/drawings/drawing1.xml"] = d1.replace("</xdr:wsDr>", anchor + "</xdr:wsDr>").encode()
    parts["xl/charts/chart1.xml"] = chart
    rels = "xl/drawings/_rels/drawing1.xml.rels"
    rel = ('<Relationship Id="rIdChart1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" '
           'Target="../charts/chart1.xml"/>')
    if rels in parts:
        parts[rels] = parts[rels].decode().replace("</Relationships>", rel + "</Relationships>").encode()
    else:
        parts[rels] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships '
                       f'xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{rel}</Relationships>').encode()
    parts[rels] = parts[rels].decode().replace("</Relationships>", '<Relationship Id="rIdLogo1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/logo_ensam.png"/></Relationships>').encode()
    ct = parts["[Content_Types].xml"].decode()
    parts["[Content_Types].xml"] = ct.replace("</Types>", '<Override PartName="/xl/charts/chart1.xml" '
                                              'ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>').encode()

    logo_parts(parts)

    # self-checks
    assert all(parts[n] == b for n, b in keep.items()), "VBA, controls or buttons changed"
    assert len({e[3] for e in ETUDIANTS}) == 4 and N >= 10, "subject: >= 10 students on 4 filières"
    assert st["admis"] == sum(p[2] for p in st["par"]) and st["inscrits"] == sum(p[1] for p in st["par"])
    assert all(decision(m) == ("Admis" if m >= 10 else "Ajourné") for m in (9.99, 10, 10.01))
    for n, b in parts.items():
        if n.endswith((".xml", ".rels")):
            __import__("xml.dom.minidom").dom.minidom.parseString(b)  # well-formed

    assert not OUT.exists() or "--force" in sys.argv, f"{OUT.name} exists, pass --force"
    with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as zout:
        for n in names + [x for x in parts if x not in names]:
            zout.writestr(zin.getinfo(n) if n in names else n, parts[n])
    print(f"wrote {OUT.name}: {N} étudiants, {st['admis']} admis, {st['ajournes']} ajournés, "
          f"moyenne {st['moyenne']:.2f}, {len(keep)} parts VBA/contrôles identiques")


if __name__ == "__main__":
    main()
