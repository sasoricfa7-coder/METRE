# dessin.py
# Dessine des schémas directement en formes Word natives (modifiables à la main :
# clic sur une forme pour la déplacer, double-clic sur une cote pour changer le texte).
from docx.oxml import parse_xml

EMU = 360000  # 1 cm
NS = (
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
    'xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"'
)

BLEU = "1F4E79"
NOIR = "000000"
_compteur = [100]


def _emu(cm):
    return int(round(cm * EMU))


def _id():
    _compteur[0] += 1
    return _compteur[0]


class Toile:
    def __init__(self, largeur_cm, hauteur_cm):
        self.w = largeur_cm
        self.h = hauteur_cm
        self.formes = []

    # --- formes de base -------------------------------------------------
    def _forme(self, x, y, w, h, geom, fond=None, trait=NOIR, epaisseur=1.0,
               texte=None, flip_v=False, fleche=False, nom="Forme"):
        i = _id()
        if isinstance(fond, tuple):  # hachures : ("hach", motif, couleur_trait, couleur_fond)
            _, motif, fg, bg = fond
            fill = (f'<a:pattFill prst="{motif}"><a:fgClr><a:srgbClr val="{fg}"/></a:fgClr>'
                    f'<a:bgClr><a:srgbClr val="{bg}"/></a:bgClr></a:pattFill>')
        elif fond:
            fill = f'<a:solidFill><a:srgbClr val="{fond}"/></a:solidFill>'
        else:
            fill = "<a:noFill/>"
        if trait:
            if fleche == "deux":
                fin = ('<a:headEnd type="triangle" w="med" len="med"/>'
                       '<a:tailEnd type="triangle" w="med" len="med"/>')
            elif fleche:
                fin = '<a:tailEnd type="triangle" w="med" len="med"/>'
            else:
                fin = ""
            ln = (f'<a:ln w="{int(epaisseur * 12700)}" cap="rnd"><a:solidFill>'
                  f'<a:srgbClr val="{trait}"/></a:solidFill><a:round/>{fin}</a:ln>')
        else:
            ln = "<a:ln><a:noFill/></a:ln>"
        flip = ' flipV="1"' if flip_v else ""
        txbx = ""
        cnv = "<wps:cNvSpPr/>"
        if texte is not None:
            cnv = '<wps:cNvSpPr txBox="1"/>'
            txbx = f"<wps:txbx><w:txbxContent>{texte}</w:txbxContent></wps:txbx>"
        body = ('<wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" wrap="none" anchor="ctr">'
                "<a:noAutofit/></wps:bodyPr>")
        self.formes.append(
            f'<wps:wsp><wps:cNvPr id="{i}" name="{nom} {i}"/>{cnv}'
            f'<wps:spPr><a:xfrm{flip}><a:off x="{_emu(x)}" y="{_emu(y)}"/>'
            f'<a:ext cx="{_emu(w)}" cy="{_emu(h)}"/></a:xfrm>{geom}{fill}{ln}</wps:spPr>'
            f"{txbx}{body}</wps:wsp>"
        )

    def rect(self, x, y, w, h, fond=None, trait=NOIR, epaisseur=1.0):
        geom = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        self._forme(x, y, w, h, geom, fond, trait, epaisseur, nom="Rectangle")

    def ligne(self, x1, y1, x2, y2, trait=NOIR, epaisseur=1.0, fleche=False):
        x, y = min(x1, x2), min(y1, y2)
        w, h = abs(x2 - x1), abs(y2 - y1)
        # flipV si la ligne monte (de gauche à droite)
        monte = (x2 - x1) * (y2 - y1) < 0
        geom = '<a:prstGeom prst="line"><a:avLst/></a:prstGeom>'
        if (x2 < x1) and fleche:  # garde le sens de la flèche
            geom = '<a:prstGeom prst="line"><a:avLst/></a:prstGeom>'
        self._forme(x, y, w, h, geom, None, trait, epaisseur, flip_v=monte,
                    fleche=fleche, nom="Ligne")

    def polygone(self, pts, fond=None, trait=NOIR, epaisseur=1.0):
        """Polygone fermé ; pts = [(x, y), ...] en cm absolus dans la toile."""
        xs, ys = [p[0] for p in pts], [p[1] for p in pts]
        x0, y0 = min(xs), min(ys)
        w, h = max(xs) - x0, max(ys) - y0
        W, H = _emu(w), _emu(h)
        chemin = ""
        for k, (x, y) in enumerate(pts):
            balise = "moveTo" if k == 0 else "lnTo"
            chemin += f'<a:{balise}><a:pt x="{_emu(x - x0)}" y="{_emu(y - y0)}"/></a:{balise}>'
        geom = ('<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>'
                f'<a:pathLst><a:path w="{W}" h="{H}">{chemin}<a:close/></a:path></a:pathLst></a:custGeom>')
        self._forme(x0, y0, w, h, geom, fond, trait, epaisseur, nom="Polygone")

    def quart(self, xc, yc, r, quadrant="hd", trait=NOIR, epaisseur=1.0):
        """Quart de cercle : quadrant = 'bd', 'bg', 'hg' ou 'hd' (haut-droit)."""
        ang = {"bd": (0, 5400000), "bg": (5400000, 10800000),
               "hg": (10800000, 16200000), "hd": (16200000, 0)}[quadrant]
        geom = ('<a:prstGeom prst="arc"><a:avLst>'
                f'<a:gd name="adj1" fmla="val {ang[0]}"/><a:gd name="adj2" fmla="val {ang[1]}"/>'
                '</a:avLst></a:prstGeom>')
        self._forme(xc - r, yc - r, 2 * r, 2 * r, geom, None, trait, epaisseur, nom="Arc")

    def quart_bas_droit(self, xc, yc, r, trait=NOIR, epaisseur=1.0):
        """Quart de cercle (bas-droit) de centre (xc, yc) et de rayon r."""
        geom = ('<a:prstGeom prst="arc"><a:avLst><a:gd name="adj1" fmla="val 0"/>'
                '<a:gd name="adj2" fmla="val 5400000"/></a:avLst></a:prstGeom>')
        self._forme(xc - r, yc - r, 2 * r, 2 * r, geom, None, trait, epaisseur, nom="Arc")

    def contour_coin_arrondi(self, x, y, w, h, r, fond=None, trait=NOIR, epaisseur=1.0):
        """Rectangle dont le coin bas-droit est arrondi (rayon r)."""
        W, H, R = _emu(w), _emu(h), _emu(r)
        geom = (
            '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>'
            '<a:rect l="0" t="0" r="r" b="b"/><a:pathLst>'
            f'<a:path w="{W}" h="{H}">'
            '<a:moveTo><a:pt x="0" y="0"/></a:moveTo>'
            f'<a:lnTo><a:pt x="{W}" y="0"/></a:lnTo>'
            f'<a:lnTo><a:pt x="{W}" y="{H - R}"/></a:lnTo>'
            f'<a:arcTo wR="{R}" hR="{R}" stAng="0" swAng="5400000"/>'
            f'<a:lnTo><a:pt x="0" y="{H}"/></a:lnTo>'
            "<a:close/></a:path></a:pathLst></a:custGeom>"
        )
        self._forme(x, y, w, h, geom, fond, trait, epaisseur, nom="Contour")

    def texte(self, cx, cy, contenu, couleur=BLEU, taille=8, largeur=1.6, hauteur=0.5,
              gras=False):
        """Zone de texte centrée sur (cx, cy)."""
        b = "<w:b/>" if gras else ""
        p = (
            '<w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/>'
            '<w:jc w:val="center"/></w:pPr><w:r><w:rPr>'
            f'{b}<w:color w:val="{couleur}"/><w:sz w:val="{int(taille * 2)}"/>'
            f"</w:rPr><w:t xml:space=\"preserve\">{contenu}</w:t></w:r></w:p>"
        )
        geom = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        self._forme(cx - largeur / 2, cy - hauteur / 2, largeur, hauteur, geom,
                    None, None, texte=p, nom="Cote")

    # --- cotation --------------------------------------------------------
    def fond_carte(self, couleur="F8FAFC", bord="CBD5E1"):
        """Carte arrondie qui sert de fond au schéma."""
        geom = '<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 4000"/></a:avLst></a:prstGeom>'
        self._forme(0.03, 0.03, self.w - 0.06, self.h - 0.06, geom, couleur, bord, 0.75,
                    nom="Carte")

    def cote_h(self, x1, x2, y, libelle, dessus=True, couleur=BLEU):
        # traits d'attache légers puis ligne de cote avec flèches aux deux bouts
        self.ligne(x1, y, x2, y, couleur, 0.9, fleche="deux")
        dy = -0.34 if dessus else 0.34
        self.texte((x1 + x2) / 2, y + dy, libelle, couleur=couleur, gras=True, taille=8)

    def cote_v(self, y1, y2, x, libelle, gauche=True, couleur=BLEU):
        self.ligne(x, y1, x, y2, couleur, 0.9, fleche="deux")
        dx = -0.5 if gauche else 0.5
        self.texte(x + dx, (y1 + y2) / 2, libelle, largeur=0.75, couleur=couleur,
                   gras=True, taille=8)

    # --- export ------------------------------------------------------------
    def vers_xml(self, nom="Schéma"):
        W, H = _emu(self.w), _emu(self.h)
        i = _id()
        xml = (
            f"<w:r {NS}><w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\">"
            f'<wp:extent cx="{W}" cy="{H}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>'
            f'<wp:docPr id="{i}" name="{nom} {i}"/><wp:cNvGraphicFramePr/>'
            '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">'
            "<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr>"
            f'<a:xfrm><a:off x="0" y="0"/><a:ext cx="{W}" cy="{H}"/>'
            f'<a:chOff x="0" y="0"/><a:chExt cx="{W}" cy="{H}"/></a:xfrm></wpg:grpSpPr>'
            + "".join(self.formes)
            + "</wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
        )
        return parse_xml(xml)

    def inserer(self, doc, nom="Schéma"):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p._p.append(self.vers_xml(nom))
        p.paragraph_format.space_after = 0
        legende = getattr(self, "legende", "")
        if legende:
            from docx.shared import Pt, RGBColor
            q = doc.add_paragraph()
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = q.add_run(legende)
            r.italic = True
            r.font.size = Pt(9)
            r.font.color.rgb = RGBColor(0x64, 0x74, 0x8B)
        return p


# ======================================================================
# Page 004 : Application 2, forme congé (plan coté)
# ======================================================================
ENCRE = "1E293B"      # traits des murs
HACH = ("hach", "ltUpDiag", "64748B", "E2E8F0")   # murs hachurés
ORANGE = "C2410C"     # annotations et ouvertures
VERRE = "BFDBFE"      # fenêtres
SOL = "FFFDF5"        # intérieur des pièces


def plan_004():
    s = 1.5               # 1 m = 1,5 cm
    ox, oy = 1.7, 1.2     # origine du bâtiment dans la toile (marges pour les cotes)
    toile = Toile(ox + 5 * s + 1.7, oy + 3 * s + 2.5)
    toile.fond_carte()

    def X(m):
        return ox + m * s

    def Y(m):
        return oy + m * s

    # murs hachurés, sol clair
    toile.contour_coin_arrondi(X(0), Y(0), 5 * s, 3 * s, 1.0 * s, fond=HACH,
                               trait=ENCRE, epaisseur=1.5)
    toile.contour_coin_arrondi(X(0.15), Y(0.15), 4.7 * s, 2.7 * s, 0.85 * s, fond=SOL,
                               trait=ENCRE, epaisseur=1.0)

    # fenêtre dans le mur du haut
    toile.rect(X(1.8), Y(0), 1.2 * s, 0.15 * s, fond=VERRE, trait=ENCRE, epaisseur=1.0)
    toile.ligne(X(1.8), Y(0.075), X(3.0), Y(0.075), "2563EB", 0.75)

    # porte dans le mur du bas + battant et arc de débattement
    toile.rect(X(1.8), Y(2.84), 0.9 * s, 0.17 * s, fond=SOL, trait=None)
    toile.ligne(X(1.8), Y(2.85), X(1.8), Y(3.0), ENCRE, 1.25)
    toile.ligne(X(2.7), Y(2.85), X(2.7), Y(3.0), ENCRE, 1.25)
    toile.ligne(X(1.8), Y(3.0), X(1.8), Y(3.9), ORANGE, 1.5)
    toile.quart_bas_droit(X(1.8), Y(3.0), 0.9 * s, ORANGE, 0.9)

    # annotation du congé
    toile.texte(X(3.1), Y(1.55), "R = 85 cm", largeur=2.0, taille=9, couleur=ORANGE,
                gras=True)
    toile.ligne(X(3.95), Y(1.8), X(4.55), Y(2.45), ORANGE, 1.0, fleche=True)

    # cotes du haut
    yh = Y(0) - 0.45
    for a, b, t in [(0, 0.15, "15"), (0.15, 4.85, "4.70"), (4.85, 5.0, "15")]:
        toile.cote_h(X(a), X(b), yh, t, dessus=True)
    # cotes de gauche
    xg = X(0) - 0.45
    for a, b, t in [(0, 0.15, "15"), (0.15, 2.85, "2.70"), (2.85, 3.0, "15")]:
        toile.cote_v(Y(a), Y(b), xg, t, gauche=True)
    # cotes de droite
    xd = X(5.0) + 0.45
    for a, b, t in [(0, 0.15, "15"), (0.15, 2.0, "1.85"), (2.0, 2.85, "85"), (2.85, 3.0, "15")]:
        toile.cote_v(Y(a), Y(b), xd, t, gauche=False)
    # cotes du bas
    yb = Y(3.0) + 1.75
    for a, b, t in [(0, 0.15, "15"), (0.15, 4.0, "3.85"), (4.0, 4.85, "85"), (4.85, 5.0, "15")]:
        toile.cote_h(X(a), X(b), yb, t, dessus=False)

    toile.legende = "Plan coté : bâtiment avec angle arrondi (congé). Dimensions en m, épaisseurs en cm."
    return toile


def _cotes_plan(toile, X, Y, W, H, e, haut, gauche, droite=None, bas=None, dist=0.45):
    """Chaînes de cotes autour d'un plan. Chaque liste : [(début_m, fin_m, libellé), ...]."""
    for a, b, t in haut or []:
        toile.cote_h(X(a), X(b), Y(0) - dist, t, dessus=True)
    for a, b, t in gauche or []:
        toile.cote_v(Y(a), Y(b), X(0) - dist, t, gauche=True)
    for a, b, t in droite or []:
        toile.cote_v(Y(a), Y(b), X(W) + dist, t, gauche=False)
    for a, b, t in bas or []:
        toile.cote_h(X(a), X(b), Y(H) + 1.75, t, dessus=False)


def plan_002():
    """Page 2, Application 1 : plan 6,00 x 5,00 (murs de 15 cm), fenêtre à droite, porte en bas."""
    s = 1.35
    W, H, e = 6.30, 5.30, 0.15
    ox, oy = 1.7, 1.2
    toile = Toile(ox + W * s + 1.7, oy + H * s + 2.5)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s

    toile.rect(X(0), Y(0), W * s, H * s, fond=HACH, trait=ENCRE, epaisseur=1.5)
    toile.rect(X(e), Y(e), (W - 2 * e) * s, (H - 2 * e) * s, fond=SOL, trait=ENCRE, epaisseur=1.0)

    # fenêtre dans le mur de droite
    toile.rect(X(W - e), Y(2.1), e * s, 1.1 * s, fond=VERRE, trait=ENCRE, epaisseur=1.0)
    toile.ligne(X(W - e / 2), Y(2.1), X(W - e / 2), Y(3.2), "2563EB", 0.75)

    # porte dans le mur du bas
    toile.rect(X(2.35), Y(H - e - 0.01), 0.9 * s, (e + 0.02) * s, fond=SOL, trait=None)
    toile.ligne(X(2.35), Y(H - e), X(2.35), Y(H), ENCRE, 1.25)
    toile.ligne(X(3.25), Y(H - e), X(3.25), Y(H), ENCRE, 1.25)
    toile.ligne(X(2.35), Y(H), X(2.35), Y(H + 0.9), ORANGE, 1.5)
    toile.quart_bas_droit(X(2.35), Y(H), 0.9 * s, ORANGE, 0.9)

    _cotes_plan(toile, X, Y, W, H, e,
                haut=[(0, e, "15"), (e, W - e, "6.00"), (W - e, W, "15")],
                gauche=[(0, e, "15"), (e, H - e, "5.00"), (H - e, H, "15")])
    toile.legende = "Plan coté : emprise du bâtiment, murs de 15 cm. Cotes intérieures en m."
    return toile


ROUGE = "DC2626"
HACH_ROUGE = ("hach", "wdUpDiag", "F87171", "FEF2F2")


def plan_003():
    """Page 3, Résolution : emprise de décapage 9.80 x 8.80 autour du bâtiment 6.30 x 5.30."""
    s = 0.78
    W, H, d = 9.80, 8.80, 1.75
    ox, oy = 2.2, 2.0
    toile = Toile(ox + W * s + 1.0, oy + H * s + 0.9)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s

    toile.rect(X(0), Y(0), W * s, H * s, fond=HACH_ROUGE, trait=ROUGE, epaisseur=1.5)
    toile.rect(X(d), Y(d), (W - 2 * d) * s, (H - 2 * d) * s, fond=SOL, trait=ENCRE, epaisseur=1.5)
    toile.texte(X(W / 2), Y(H / 2), "Bâtiment", couleur=ENCRE, taille=10, largeur=3, gras=True)

    # chaîne de cotes du haut : 1.75 | 6.30 | 1.75, puis la cote totale en rouge
    for a, b, t in [(0, d, "1.75"), (d, W - d, "6.30"), (W - d, W, "1.75")]:
        toile.cote_h(X(a), X(b), Y(0) - 0.45, t, dessus=True)
    toile.cote_h(X(0), X(W), Y(0) - 1.25, "9.80", dessus=True, couleur=ROUGE)
    # chaîne de cotes de gauche : 1.75 | 5.30 | 1.75, puis la cote totale en rouge
    for a, b, t in [(0, d, "1.75"), (d, H - d, "5.30"), (H - d, H, "1.75")]:
        toile.cote_v(Y(a), Y(b), X(0) - 0.45, t, gauche=True)
    toile.cote_v(Y(0), Y(H), X(0) - 1.35, "8.80", gauche=True, couleur=ROUGE)

    toile.legende = ("Emprise du décapage (hachures rouges) : bâtiment 6.30 x 5.30 m "
                     "avec un débordement de 1,75 m de chaque côté.")
    return toile


def plan_004b():
    """Page 4, Solution : emprise de décapage 9 x 7 autour du bâtiment 5 x 3 avec congé."""
    s = 0.8
    W, H, d = 9.0, 7.0, 2.0
    ox, oy = 2.2, 2.0
    toile = Toile(ox + W * s + 1.0, oy + H * s + 1.5)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s

    # emprise (coin arrondi R = 3 m) puis bâtiment (coin arrondi R = 1 m)
    toile.contour_coin_arrondi(X(0), Y(0), W * s, H * s, 3.0 * s, fond=HACH_ROUGE,
                               trait=ROUGE, epaisseur=1.5)
    toile.contour_coin_arrondi(X(d), Y(d), 5 * s, 3 * s, 1.0 * s, fond=SOL,
                               trait=ENCRE, epaisseur=1.5)
    toile.texte(X(d + 2.2), Y(d + 1.2), "Bâtiment", couleur=ENCRE, taille=10, largeur=3, gras=True)

    # annotation du congé du bâtiment
    toile.texte(X(d + 3.6), Y(d + 0.55), "R = 1 m", largeur=1.8, taille=9, couleur=ORANGE, gras=True)
    toile.ligne(X(d + 4.0), Y(d + 0.9), X(d + 4.55), Y(d + 2.25), ORANGE, 1.0, fleche=True)

    # cotes du haut : 2 | 5 | 2, puis total 9
    for a, b, t in [(0, d, "2"), (d, d + 5, "5"), (d + 5, W, "2")]:
        toile.cote_h(X(a), X(b), Y(0) - 0.45, t, dessus=True)
    toile.cote_h(X(0), X(W), Y(0) - 1.25, "9", dessus=True, couleur=ROUGE)
    # cotes de gauche : 2 | 3 | 2, puis total 7
    for a, b, t in [(0, d, "2"), (d, d + 3, "3"), (d + 3, H, "2")]:
        toile.cote_v(Y(a), Y(b), X(0) - 0.45, t, gauche=True)
    toile.cote_v(Y(0), Y(H), X(0) - 1.35, "7", gauche=True, couleur=ROUGE)
    # cotes du bas : 2 | 4 | 3
    for a, b, t in [(0, 2, "2"), (2, 6, "4"), (6, W, "3")]:
        toile.cote_h(X(a), X(b), Y(H) + 0.5, t, dessus=False)

    toile.legende = ("Emprise du décapage (hachures rouges) : débordement de 2 m autour du bâtiment 5 x 3 m. "
                     "Les cotes sont en m.")
    return toile


def plan_005():
    """Page 5, Application 3 : bâtiment en L, murs de 20 cm."""
    s = 1.6
    W, H, e = 4.45, 3.55, 0.20
    he = 2.4              # hauteur extérieure de la partie droite
    ox, oy = 2.0, 1.4
    toile = Toile(ox + W * s + 1.8, oy + H * s + 1.3)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s

    ext = [(0, 0), (W, 0), (W, he), (2.75, he), (2.75, H), (0, H)]
    inte = [(e, e), (W - e, e), (W - e, he - e), (2.55, he - e), (2.55, H - e), (e, H - e)]
    toile.polygone([(X(x), Y(y)) for x, y in ext], fond=HACH, trait=ENCRE, epaisseur=1.5)
    toile.polygone([(X(x), Y(y)) for x, y in inte], fond=SOL, trait=ENCRE, epaisseur=1.0)

    # fenêtres : haut, gauche, droite
    toile.rect(X(1.4), Y(0), 0.7 * s, e * s, fond=VERRE, trait=ENCRE)
    toile.rect(X(0), Y(1.1), e * s, 1.1 * s, fond=VERRE, trait=ENCRE)
    toile.rect(X(W - e), Y(0.55), e * s, 1.3 * s, fond=VERRE, trait=ENCRE)
    # porte dans le mur bas de la partie droite
    toile.rect(X(3.0), Y(he - e - 0.01), 0.9 * s, (e + 0.02) * s, fond=SOL, trait=None)
    toile.ligne(X(3.0), Y(he - e), X(3.0), Y(he), ENCRE, 1.25)
    toile.ligne(X(3.9), Y(he - e), X(3.9), Y(he), ENCRE, 1.25)
    toile.ligne(X(3.0), Y(he), X(3.0), Y(he + 0.9), ORANGE, 1.5)
    toile.quart_bas_droit(X(3.0), Y(he), 0.9 * s, ORANGE, 0.9)

    # cotes
    for a, b, t in [(0, e, "20"), (e, W - e, "4.05"), (W - e, W, "20")]:
        toile.cote_h(X(a), X(b), Y(0) - 0.45, t, dessus=True)
    for a, b, t in [(0, e, "20"), (e, H - e, "3.15"), (H - e, H, "20")]:
        toile.cote_v(Y(a), Y(b), X(0) - 0.45, t, gauche=True)
    for a, b, t in [(0, e, "20"), (e, he - e, "2.00"), (he - e, he, "20")]:
        toile.cote_v(Y(a), Y(b), X(W) + 0.45, t, gauche=False)
    for a, b, t in [(0, e, "20"), (e, 2.55, "2.35"), (2.55, 2.75, "20"), (2.75, W - e, "1.50"), (W - e, W, "20")]:
        toile.cote_h(X(a), X(b), Y(H) + 0.5, t, dessus=False)

    toile.legende = "Plan coté : bâtiment en L, murs de 20 cm. Cotes en m (épaisseurs en cm)."
    return toile


def plan_006():
    """Page 6, Solution : emprise 7.45 x 6.45 autour du bâtiment en L, zone SH hachurée."""
    s = 0.8
    W, H, d = 7.45, 6.45, 1.5
    bw, bh = 4.45, 3.45           # bâtiment
    ox, oy = 2.2, 2.0
    toile = Toile(ox + W * s + 1.2, oy + H * s + 1.0)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s

    toile.rect(X(0), Y(0), W * s, H * s, fond=HACH_ROUGE, trait=ROUGE, epaisseur=1.5)
    # bâtiment en L (la partie manquante en bas à droite est la zone SH)
    L = [(d, d), (d + bw, d), (d + bw, d + 2.4), (d + 2.75, d + 2.4), (d + 2.75, d + bh), (d, d + bh)]
    toile.polygone([(X(x), Y(y)) for x, y in L], fond=SOL, trait=ENCRE, epaisseur=1.5)
    toile.texte(X(d + 2.0), Y(d + 1.4), "Bâtiment", couleur=ENCRE, taille=10, largeur=3, gras=True)
    # zone SH
    x0, y0 = d + 2.75, d + 2.4
    toile.rect(X(x0), Y(y0), 1.70 * s, 1.05 * s, fond=HACH, trait=ENCRE, epaisseur=1.0)
    toile.texte(X(x0 + 0.85), Y(y0 + 0.52), "SH", couleur=ENCRE, taille=10, largeur=1.0, gras=True)
    toile.cote_h(X(x0), X(x0 + 1.70), Y(y0 + 1.05) + 0.45, "1.70", dessus=False)
    toile.cote_v(Y(y0), Y(y0 + 1.05), X(x0 + 1.70) + 0.35, "1.05", gauche=False)

    for a, b, t in [(0, d, "1.50"), (d, d + bw, "4.45"), (d + bw, W, "1.50")]:
        toile.cote_h(X(a), X(b), Y(0) - 0.45, t, dessus=True)
    toile.cote_h(X(0), X(W), Y(0) - 1.25, "7.45", dessus=True, couleur=ROUGE)
    for a, b, t in [(0, d, "1.50"), (d, d + bh, "3.45"), (d + bh, H, "1.50")]:
        toile.cote_v(Y(a), Y(b), X(0) - 0.45, t, gauche=True)
    toile.cote_v(Y(0), Y(H), X(0) - 1.35, "6.45", gauche=True, couleur=ROUGE)

    toile.legende = ("Emprise du décapage 7.45 x 6.45 m (hachures rouges) ; "
                     "la zone SH (1.70 x 1.05 m) est à déduire.")
    return toile


def _batiment_chanfrein(toile, X, Y, dx=0.0, dy=0.0):
    """Bâtiment 4.30 x 3.30 avec pan coupé en bas à droite (murs de 15 cm). Retourne rien."""
    ext = [(0, 0), (4.30, 0), (4.30, 2.36), (3.36, 3.30), (0, 3.30)]
    inte = [(0.15, 0.15), (4.15, 0.15), (4.15, 2.30), (3.30, 3.15), (0.15, 3.15)]
    toile.polygone([(X(x + dx), Y(y + dy)) for x, y in ext], fond=HACH, trait=ENCRE, epaisseur=1.5)
    toile.polygone([(X(x + dx), Y(y + dy)) for x, y in inte], fond=SOL, trait=ENCRE, epaisseur=1.0)


def plan_007a():
    """Page 7, Application 4 : bâtiment 4.00 x 3.00 avec pan coupé."""
    s = 1.45
    ox, oy = 2.0, 1.4
    toile = Toile(ox + 4.3 * s + 1.8, oy + 3.3 * s + 1.3)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s
    _batiment_chanfrein(toile, X, Y)

    toile.rect(X(1.45), Y(0), 0.7 * s, 0.15 * s, fond=VERRE, trait=ENCRE)          # fenêtre haut
    toile.rect(X(0), Y(1.2), 0.15 * s, 0.9 * s, fond=VERRE, trait=ENCRE)           # fenêtre gauche
    # porte dans le mur du bas, battant ouvert vers l'intérieur
    toile.rect(X(0.75), Y(3.14), 0.9 * s, 0.17 * s, fond=SOL, trait=None)
    toile.ligne(X(0.75), Y(3.15), X(0.75), Y(3.30), ENCRE, 1.25)
    toile.ligne(X(1.65), Y(3.15), X(1.65), Y(3.30), ENCRE, 1.25)
    toile.ligne(X(0.75), Y(3.15), X(0.75), Y(2.25), ORANGE, 1.5)
    toile.quart(X(0.75), Y(3.15), 0.9 * s, "hd", ORANGE, 0.9)

    for a, b, t in [(0, 0.15, "15"), (0.15, 4.15, "4.00"), (4.15, 4.30, "15")]:
        toile.cote_h(X(a), X(b), Y(0) - 0.45, t, dessus=True)
    toile.cote_v(Y(0), Y(3.30), X(0) - 0.45, "3.30", gauche=True)
    for a, b, t in [(0, 0.15, "15"), (0.15, 2.30, "2.15"), (2.30, 3.15, "85"), (3.15, 3.30, "15")]:
        toile.cote_v(Y(a), Y(b), X(4.30) + 0.45, t, gauche=False)
    for a, b, t in [(0, 0.15, "15"), (0.15, 3.30, "3.15"), (3.30, 4.15, "85"), (4.15, 4.30, "15")]:
        toile.cote_h(X(a), X(b), Y(3.30) + 0.5, t, dessus=False)
    toile.legende = "Plan coté : bâtiment avec pan coupé (chanfrein) à l'angle inférieur droit. Cotes en m (épaisseurs en cm)."
    return toile


def plan_007b():
    """Page 7, Solution : emprise 8.30 x 7.30, triangle SH dans l'angle bas droit."""
    s = 0.72
    W, H = 8.30, 7.30
    ox, oy = 2.2, 2.0
    toile = Toile(ox + W * s + 1.2, oy + H * s + 1.0)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s

    toile.rect(X(0), Y(0), W * s, H * s, fond=HACH_ROUGE, trait=ROUGE, epaisseur=1.5)
    # triangle SH (angle bas droit de l'emprise) : à déduire
    toile.polygone([(X(W - 3), Y(H)), (X(W), Y(H)), (X(W), Y(H - 3))], fond=("hach", "wdDnDiag", "334155", "F1F5F9"),
                   trait=ENCRE, epaisseur=1.0)
    toile.texte(X(W - 1.0), Y(H - 1.0), "SH", couleur=ENCRE, taille=10, largeur=1.0, gras=True)
    _batiment_chanfrein(toile, X, Y, 2.0, 2.0)
    toile.texte(X(2 + 1.9), Y(2 + 1.4), "Bâtiment", couleur=ENCRE, taille=10, largeur=3, gras=True)

    for a, b, t in [(0, 2, "2"), (2, 6.30, "4.30"), (6.30, W, "2")]:
        toile.cote_h(X(a), X(b), Y(0) - 0.45, t, dessus=True)
    toile.cote_h(X(0), X(W), Y(0) - 1.25, "8.30", dessus=True, couleur=ROUGE)
    for a, b, t in [(0, 2, "2"), (2, 5.30, "3.30"), (5.30, H, "2")]:
        toile.cote_v(Y(a), Y(b), X(0) - 0.45, t, gauche=True)
    toile.cote_v(Y(0), Y(H), X(0) - 1.35, "7.30", gauche=True, couleur=ROUGE)
    toile.cote_h(X(W - 3), X(W), Y(H) + 0.45, "3", dessus=False)
    toile.cote_v(Y(H - 3), Y(H), X(W) + 0.45, "3", gauche=False)

    toile.legende = ("Emprise du décapage 8.30 x 7.30 m (hachures rouges) ; "
                     "le triangle SH (3 x 3 / 2) est à déduire.")
    return toile


import math


def arc_points(cx, cy, r, a0, a1, n=14):
    """Points d'un arc (angles en degrés, y vers le bas) ; 180 -> 270 = quart haut-gauche."""
    return [(cx + r * math.cos(math.radians(a0 + (a1 - a0) * k / n)),
             cy + r * math.sin(math.radians(a0 + (a1 - a0) * k / n))) for k in range(n + 1)]


def plan_008():
    """Page 8, Solution : bâtiment 4.30 x 3.30, congé en haut à gauche, pan coupé en bas à droite."""
    s = 1.45
    ox, oy = 2.0, 1.4
    toile = Toile(ox + 4.3 * s + 1.8, oy + 3.3 * s + 1.3)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s

    ext = arc_points(0.85, 0.85, 0.85, 180, 270) + [(4.30, 0), (4.30, 2.36), (3.36, 3.30), (0, 3.30)]
    inte = arc_points(0.85, 0.85, 0.70, 180, 270) + [(4.15, 0.15), (4.15, 2.30), (3.30, 3.15), (0.15, 3.15)]
    toile.polygone([(X(x), Y(y)) for x, y in ext], fond=HACH, trait=ENCRE, epaisseur=1.5)
    toile.polygone([(X(x), Y(y)) for x, y in inte], fond=SOL, trait=ENCRE, epaisseur=1.0)

    toile.rect(X(1.6), Y(0), 0.75 * s, 0.15 * s, fond=VERRE, trait=ENCRE)           # fenêtre haut
    toile.rect(X(0), Y(1.3), 0.15 * s, 0.9 * s, fond=VERRE, trait=ENCRE)            # fenêtre gauche
    # porte en bas à gauche, battant vers l'intérieur
    toile.rect(X(0.8), Y(3.14), 0.7 * s, 0.17 * s, fond=SOL, trait=None)
    toile.ligne(X(0.8), Y(3.15), X(0.8), Y(3.30), ENCRE, 1.25)
    toile.ligne(X(1.5), Y(3.15), X(1.5), Y(3.30), ENCRE, 1.25)
    toile.ligne(X(0.8), Y(3.15), X(0.8), Y(2.45), ORANGE, 1.5)
    toile.quart(X(0.8), Y(3.15), 0.7 * s, "hd", ORANGE, 0.9)

    toile.texte(X(2.0), Y(0.95), "R = 85", largeur=1.6, taille=9, couleur=ORANGE, gras=True)
    toile.ligne(X(1.45), Y(0.8), X(0.55), Y(0.4), ORANGE, 1.0, fleche=True)

    for a, b, t in [(0, 0.15, "15"), (0.15, 1.0, "85"), (1.0, 4.15, "3.15"), (4.15, 4.30, "15")]:
        toile.cote_h(X(a), X(b), Y(0) - 0.45, t, dessus=True)
    for a, b, t in [(0, 0.15, "15"), (0.85, 3.15, "2.30"), (3.15, 3.30, "15")]:
        toile.cote_v(Y(a), Y(b), X(0) - 0.45, t, gauche=True)
    for a, b, t in [(0, 0.15, "15"), (0.15, 2.30, "2.15"), (2.30, 3.15, "85"), (3.15, 3.30, "15")]:
        toile.cote_v(Y(a), Y(b), X(4.30) + 0.45, t, gauche=False)
    for a, b, t in [(0, 0.15, "15"), (0.15, 3.30, "3.15"), (3.30, 4.15, "85"), (4.15, 4.30, "15")]:
        toile.cote_h(X(a), X(b), Y(3.30) + 0.5, t, dessus=False)
    toile.legende = ("Plan coté : angle supérieur gauche arrondi (R = 85 cm) et pan coupé à l'angle "
                     "inférieur droit. Cotes en m (épaisseurs en cm).")
    return toile


GRIS_HACH = ("hach", "wdDnDiag", "334155", "F1F5F9")


def plan_009():
    """Page 9 : emprise 6.30 x 5.30, bâtiment 4.30 x 3.30 (congé en haut à gauche, pan coupé en bas à droite)."""
    s = 0.95
    W, H, d = 6.30, 5.30, 1.0
    ox, oy = 2.2, 2.0
    toile = Toile(ox + W * s + 1.2, oy + H * s + 1.0)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s

    toile.rect(X(0), Y(0), W * s, H * s, fond=HACH_ROUGE, trait=ROUGE, epaisseur=1.5)
    # SH1 : angle haut gauche de l'emprise (carré 2 x 2 moins le quart de cercle R = 2)
    coin = [(0, 0), (2, 0)] + arc_points(2, 2, 2, 270, 180) + [(0, 0)]
    toile.polygone([(X(x), Y(y)) for x, y in coin], fond=GRIS_HACH, trait=ENCRE, epaisseur=1.0)
    toile.texte(X(0.55), Y(0.55), "SH1", couleur=ENCRE, taille=8, largeur=0.9, gras=True)
    # SH2 : triangle dans l'angle bas droit
    toile.polygone([(X(W - 2), Y(H)), (X(W), Y(H)), (X(W), Y(H - 2))], fond=GRIS_HACH,
                   trait=ENCRE, epaisseur=1.0)
    toile.texte(X(W - 0.7), Y(H - 0.7), "SH2", couleur=ENCRE, taille=8, largeur=0.9, gras=True)
    # bâtiment
    ext = arc_points(d + 1.0, d + 1.0, 1.0, 180, 270) + [(d + 4.30, d), (d + 4.30, d + 2.36),
                                                         (d + 3.36, d + 3.30), (d, d + 3.30)]
    toile.polygone([(X(x), Y(y)) for x, y in ext], fond=SOL, trait=ENCRE, epaisseur=1.5)
    toile.texte(X(d + 2.1), Y(d + 1.6), "Bâtiment", couleur=ENCRE, taille=10, largeur=3, gras=True)

    for a, b, t in [(0, d, "1"), (d, d + 4.30, "4.30"), (d + 4.30, W, "1")]:
        toile.cote_h(X(a), X(b), Y(0) - 0.45, t, dessus=True)
    toile.cote_h(X(0), X(W), Y(0) - 1.25, "6.30", dessus=True, couleur=ROUGE)
    for a, b, t in [(0, d, "1"), (d, d + 3.30, "3.30"), (d + 3.30, H, "1")]:
        toile.cote_v(Y(a), Y(b), X(0) - 0.45, t, gauche=True)
    toile.cote_v(Y(0), Y(H), X(0) - 1.35, "5.30", gauche=True, couleur=ROUGE)
    toile.cote_h(X(W - 2), X(W), Y(H) + 0.45, "2", dessus=False)
    toile.cote_v(Y(H - 2), Y(H), X(W) + 0.45, "2", gauche=False)

    toile.legende = ("Emprise du décapage 6.30 x 5.30 m, profondeur h = 30 cm ; "
                     "les zones SH1 et SH2 sont à déduire.")
    return toile


def plan_011a():
    """Page 11, Application 1 (fouilles) : plan 6.00 x 5.00, fenêtre en haut, porte en bas."""
    s = 1.35
    W, H, e = 6.30, 5.30, 0.15
    ox, oy = 1.7, 1.2
    toile = Toile(ox + W * s + 1.7, oy + H * s + 2.5)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s

    toile.rect(X(0), Y(0), W * s, H * s, fond=HACH, trait=ENCRE, epaisseur=1.5)
    toile.rect(X(e), Y(e), (W - 2 * e) * s, (H - 2 * e) * s, fond=SOL, trait=ENCRE, epaisseur=1.0)
    # fenêtre dans le mur du haut
    toile.rect(X(2.0), Y(0), 0.8 * s, e * s, fond=VERRE, trait=ENCRE)
    # porte dans le mur du bas
    toile.rect(X(1.3), Y(H - e - 0.01), 0.8 * s, (e + 0.02) * s, fond=SOL, trait=None)
    toile.ligne(X(1.3), Y(H - e), X(1.3), Y(H), ENCRE, 1.25)
    toile.ligne(X(2.1), Y(H - e), X(2.1), Y(H), ENCRE, 1.25)
    toile.ligne(X(1.3), Y(H), X(1.3), Y(H + 0.8), ORANGE, 1.5)
    toile.quart_bas_droit(X(1.3), Y(H), 0.8 * s, ORANGE, 0.9)

    _cotes_plan(toile, X, Y, W, H, e,
                haut=[(0, e, "15"), (e, W - e, "6.00"), (W - e, W, "15")],
                gauche=[(0, e, "15"), (e, H - e, "5.00"), (H - e, H, "15")])
    toile.legende = "Plan coté : bâtiment de 6.00 x 5.00 m, murs de 15 cm."
    return toile


def plan_011b():
    """Page 11, Solution : contour 6.30 x 3.30 (schéma commencé en bas de page)."""
    s = 1.2
    W, H, e = 6.30, 3.30, 0.15
    ox, oy = 1.7, 1.2
    toile = Toile(ox + W * s + 1.2, oy + H * s + 0.9)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s
    toile.rect(X(0), Y(0), W * s, H * s, fond=HACH, trait=ENCRE, epaisseur=1.5)
    toile.rect(X(e), Y(e), (W - 2 * e) * s, (H - 2 * e) * s, fond=SOL, trait=ENCRE, epaisseur=1.0)
    _cotes_plan(toile, X, Y, W, H, e,
                haut=[(0, e, "15"), (e, W - e, "6.30"), (W - e, W, "15")],
                gauche=[(0, e, "15"), (e, H - e, "3.30"), (H - e, H, "15")])
    toile.legende = "Plan des fouilles en rigoles : contour 6.30 x 3.30 m, murs de 15 cm."
    return toile


def plan_012():
    """Page 12 : emprise 8.30 x 7.30, rigoles de fouille de 40 cm autour du bâtiment."""
    s = 1.0
    W, H, d = 8.30, 7.30, 1.00
    ox, oy = 2.4, 1.4
    toile = Toile(ox + W * s + 1.7, oy + H * s + 1.6)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s
    toile.rect(X(0), Y(0), W * s, H * s, fond=HACH_ROUGE, trait=ROUGE, epaisseur=1.5)
    o, i = d - 0.125, d + 0.275
    toile.rect(X(o), Y(o), (W - 2 * o) * s, (H - 2 * o) * s, fond=GRIS_HACH, trait=ENCRE, epaisseur=1.25)
    toile.rect(X(i), Y(i), (W - 2 * i) * s, (H - 2 * i) * s, fond=SOL, trait=ENCRE, epaisseur=1.0)
    # cotes : intérieur 6.00 x 5.00, emprise totale en rouge
    toile.cote_h(X(i + 0.6), X(W - i), Y(H - i - 0.8), "6.00", dessus=True)
    toile.cote_v(Y(i), Y(H - i), X(i + 0.4), "5.00", gauche=False)
    toile.cote_h(X(0), X(W), Y(0) - 0.9, "8.30", dessus=True, couleur=ROUGE)
    toile.cote_v(Y(0), Y(H), X(0) - 0.9, "7.30", gauche=True, couleur=ROUGE)
    toile.legende = "Emprise 8.30 x 7.30 m et rigoles de fondation (largeur 40 cm) autour du bâtiment."
    return toile


def plan_013():
    """Page 13, Application 2 : plan en L (largeur 4.80), encoche en bas à gauche, porte en bas à droite."""
    s = 1.5
    W, H, e = 4.80, 3.20, 0.15
    xn, yn = 3.00, 2.30          # encoche : x >= 0 .. xn, y >= yn retiré
    ox, oy = 2.2, 1.3
    toile = Toile(ox + W * s + 1.5, oy + H * s + 1.9)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s
    ext = [(0, 0), (W, 0), (W, H), (xn, H), (xn, yn), (0, yn)]
    inte = [(e, e), (W - e, e), (W - e, H - e), (xn + e, H - e), (xn + e, yn - e), (e, yn - e)]
    toile.polygone([(X(x), Y(y)) for x, y in ext], fond=HACH, trait=ENCRE, epaisseur=1.5)
    toile.polygone([(X(x), Y(y)) for x, y in inte], fond=SOL, trait=ENCRE, epaisseur=1.0)
    # porte dans le mur du bas (partie droite)
    toile.rect(X(3.55), Y(H - e - 0.01), 0.8 * s, (e + 0.02) * s, fond=SOL, trait=None)
    toile.ligne(X(3.55), Y(H - e), X(3.55), Y(H), ENCRE, 1.25)
    toile.ligne(X(4.35), Y(H - e), X(4.35), Y(H), ENCRE, 1.25)
    toile.ligne(X(3.55), Y(H), X(3.55), Y(H + 0.8), ORANGE, 1.5)
    toile.quart_bas_droit(X(3.55), Y(H), 0.8 * s, ORANGE, 0.9)
    # cotes
    toile.cote_h(X(0), X(W), Y(0) - 0.2, "4.80", dessus=True, couleur=ROUGE)
    yb = Y(H) + 1.0
    for a, b, lib in [(0, e, "15"), (e, xn, "2.85"), (xn, xn + e, "15"), (xn + e, W - e, "1.50"), (W - e, W, "15")]:
        toile.cote_h(X(a), X(b), yb, lib, dessus=False)
    xg = X(0) - 0.7
    for a, b, lib in [(0, e, "15"), (e, yn - e, "2.00"), (yn - e, yn, "15")]:
        toile.cote_v(Y(a), Y(b), xg, lib, gauche=True)
    toile.legende = "Plan en L : largeur totale 4.80 m, murs de 15 cm, porte sur le retour droit."
    return toile


def plan_014():
    """Page 14, Application 3 : rectangle 4.70 x 2.70, coin bas-droit arrondi R = 85 cm."""
    s = 1.45
    W, H, e, R = 5.00, 3.00, 0.15, 0.85
    ox, oy = 2.2, 1.4
    toile = Toile(ox + W * s + 2.2, oy + H * s + 1.5)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s
    toile.contour_coin_arrondi(X(0), Y(0), W * s, H * s, (R + e) * s, fond=HACH, trait=ENCRE, epaisseur=1.5)
    toile.contour_coin_arrondi(X(e), Y(e), (W - 2 * e) * s, (H - 2 * e) * s, R * s, fond=SOL, trait=ENCRE, epaisseur=1.0)
    toile.cote_h(X(0), X(e), Y(0) - 0.55, "15")
    toile.cote_h(X(e), X(W - e), Y(0) - 0.55, "4.70")
    toile.cote_h(X(W - e), X(W), Y(0) - 0.55, "15")
    for a, b, lib in [(0, e, "15"), (e, H - e, "2.70"), (H - e, H, "15")]:
        toile.cote_v(Y(a), Y(b), X(0) - 0.7, lib, gauche=True)
    for a, b, lib in [(0, e, "15"), (e, H - e - R, "1.85"), (H - e, H, "15")]:
        toile.cote_v(Y(a), Y(b), X(W) + 0.7, lib, gauche=False)
    # rayon
    toile.ligne(X(W - 1.9), Y(H - 1.0), X(W - e - 0.38), Y(H - e - 0.38), ORANGE, 1.25, fleche=True)
    toile.texte(X(W - 2.3), Y(H - 1.05), "R = 85 cm", couleur=ORANGE, taille=9, largeur=2.2, gras=True)
    toile.legende = "Plan 4.70 x 2.70 m, murs de 15 cm, angle arrondi de rayon 85 cm."
    return toile


def plan_016():
    """Page 16, Exercice 1 : deux fouilles carrées de 80 cm (semelles isolées) avec poteau au centre."""
    s = 3.6  # cm par mètre
    c = 0.80
    ox, oy = 1.9, 1.0
    ecart = 3.2
    toile = Toile(ox + 2 * c * s + ecart + 0.8, oy + c * s + 2.0)
    toile.fond_carte()
    for k in range(2):
        x0 = ox + k * (c * s + ecart)
        toile.rect(x0, oy, c * s, c * s, fond=GRIS_HACH, trait=ENCRE, epaisseur=1.5)
        toile.rect(x0 + c * s * 0.5 - 0.3, oy + c * s * 0.5 - 0.2, 0.6, 0.4, fond=SOL, trait=ENCRE, epaisseur=1.25)
        toile.cote_h(x0, x0 + c * s, oy + c * s + 0.7, "80 cm", dessus=False)
        toile.cote_v(oy, oy + c * s, x0 - 0.7, "80 cm", gauche=True)
    toile.legende = "Fouilles isolées : deux fouilles carrées de 80 x 80 cm, avec le poteau au centre."
    return toile


def plan_017():
    """Page 17 : fondation mixte, 4 semelles isolées 1x1 aux angles reliées par des semelles filantes de 40 cm."""
    s = 1.25
    F, gh, gv, b, p = 1.00, 3.00, 2.40, 0.40, 0.20
    Wt, Ht = 2 * F + gh, 2 * F + gv
    ox, oy = 2.6, 2.3
    toile = Toile(ox + Wt * s + 2.0, oy + Ht * s + 1.0)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s
    # semelles filantes (bandes de 40 cm centrées sur l'axe des semelles isolées)
    cy_h, cy_b = F / 2, Ht - F / 2
    cx_g, cx_d = F / 2, Wt - F / 2
    for cy in (cy_h, cy_b):
        toile.rect(X(F), Y(cy - b / 2), gh * s, b * s, fond=GRIS_HACH, trait=ENCRE, epaisseur=1.25)
    for cx in (cx_g, cx_d):
        toile.rect(X(cx - b / 2), Y(F), b * s, gv * s, fond=GRIS_HACH, trait=ENCRE, epaisseur=1.25)
    # semelles isolées + poteaux
    for x0, y0 in [(0, 0), (Wt - F, 0), (0, Ht - F), (Wt - F, Ht - F)]:
        toile.rect(X(x0), Y(y0), F * s, F * s, fond=HACH_ROUGE, trait=ROUGE, epaisseur=1.5)
        toile.rect(X(x0 + F / 2 - p / 2), Y(y0 + F / 2 - p / 2), p * s, p * s, fond="475569", trait=ENCRE, epaisseur=1.0)
    # cotes
    toile.cote_h(X(0), X(F), Y(0) - 0.5, "1.00")
    toile.cote_h(X(F), X(Wt - F), Y(0) - 0.5, "3.00")
    toile.cote_h(X(F / 2), X(Wt - F / 2), Y(0) - 1.2, "2.80", couleur=ROUGE)
    toile.cote_v(Y(F), Y(Ht - F), X(0) - 0.6, "2.40")
    toile.cote_v(Y(F / 2), Y(Ht - F / 2), X(0) - 1.4, "2.65", couleur=ROUGE)
    toile.cote_h(X(cx_g - b / 2), X(cx_g + b / 2), Y(Ht) + 0.5, "40", dessus=False)
    toile.cote_h(X(cx_d - p / 2), X(cx_d + p / 2), Y(Ht) + 0.5 + 0.55, "20", dessus=False)
    toile.legende = "Fondation mixte : 4 semelles isolées 1.00 x 1.00 m (poteaux 20 x 20 cm) reliées par des semelles filantes de 40 cm."
    return toile


def plan_019():
    """Page 19, Exercice 3 : même fondation mixte que l'exercice 2 (énoncé identique)."""
    toile = plan_017()
    toile.legende = "Même fondation mixte que l'exercice 2 : 4 semelles isolées 1.00 x 1.00 m, semelles filantes de 40 cm."
    return toile


def plan_021():
    """Page 21, Exercice d'application : pièce 4.00 x 3.00, murs de 20 cm, porte en bas."""
    s = 1.45
    L, l, e = 4.00, 3.00, 0.20
    W, H = L + 2 * e, l + 2 * e
    ox, oy = 1.8, 1.5
    toile = Toile(ox + W * s + 2.0, oy + H * s + 2.6)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s
    toile.rect(X(0), Y(0), W * s, H * s, fond=HACH, trait=ENCRE, epaisseur=1.5)
    toile.rect(X(e), Y(e), L * s, l * s, fond=SOL, trait=ENCRE, epaisseur=1.0)
    # porte dans le mur du bas
    toile.rect(X(1.5), Y(H - e - 0.01), 0.9 * s, (e + 0.02) * s, fond=SOL, trait=None)
    toile.ligne(X(1.5), Y(H - e), X(1.5), Y(H), ENCRE, 1.25)
    toile.ligne(X(2.4), Y(H - e), X(2.4), Y(H), ENCRE, 1.25)
    toile.ligne(X(1.5), Y(H), X(1.5), Y(H + 0.9), ORANGE, 1.5)
    toile.quart_bas_droit(X(1.5), Y(H), 0.9 * s, ORANGE, 0.9)
    toile.cote_h(X(0), X(e), Y(0) - 0.55, "20")
    toile.cote_h(X(e), X(W - e), Y(0) - 0.55, "4.00")
    toile.cote_h(X(W - e), X(W), Y(0) - 0.55, "20")
    for a, b, lib in [(0, e, "20"), (e, H - e, "3.00"), (H - e, H, "20")]:
        toile.cote_v(Y(a), Y(b), X(W) + 0.7, lib, gauche=False)
    toile.legende = "Pièce de 4.00 x 3.00 m (dimensions intérieures), murs de 20 cm."
    return toile


def plan_022():
    """Page 22, Application : Salon 5.00 x 4.00 + Chambre 3.00 x 4.00, murs de 15 cm."""
    s = 1.1
    e = 0.15
    Ls, Lc, l = 5.00, 3.00, 4.00
    W, H = e + Ls + e + Lc + e, l + 2 * e
    ox, oy = 1.4, 1.5
    toile = Toile(ox + W * s + 2.0, oy + H * s + 1.9)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s
    xp = e + Ls  # x de la cloison
    toile.rect(X(0), Y(0), W * s, H * s, fond=HACH, trait=ENCRE, epaisseur=1.5)
    toile.rect(X(e), Y(e), Ls * s, l * s, fond=SOL, trait=ENCRE, epaisseur=1.0)
    toile.rect(X(xp + e), Y(e), Lc * s, l * s, fond=SOL, trait=ENCRE, epaisseur=1.0)
    # porte dans la cloison (vers la chambre)
    toile.rect(X(xp - 0.01), Y(0.45), (e + 0.02) * s, 0.8 * s, fond=SOL, trait=None)
    toile.ligne(X(xp), Y(0.45), X(xp + e), Y(0.45), ENCRE, 1.25)
    toile.ligne(X(xp), Y(1.25), X(xp + e), Y(1.25), ENCRE, 1.25)
    toile.ligne(X(xp + e), Y(1.25), X(xp + e + 0.8), Y(1.25), ORANGE, 1.5)
    toile.quart(X(xp + e), Y(1.25), 0.8 * s, 'hd', ORANGE, 0.9)
    # porte d'entrée dans le mur du bas (salon)
    toile.rect(X(3.6), Y(H - e - 0.01), 0.9 * s, (e + 0.02) * s, fond=SOL, trait=None)
    toile.ligne(X(3.6), Y(H - e), X(3.6), Y(H), ENCRE, 1.25)
    toile.ligne(X(4.5), Y(H - e), X(4.5), Y(H), ENCRE, 1.25)
    toile.ligne(X(3.6), Y(H), X(3.6), Y(H + 0.8), ORANGE, 1.5)
    toile.quart_bas_droit(X(3.6), Y(H), 0.8 * s, ORANGE, 0.9)
    # noms des pièces
    toile.texte(X(e + Ls / 2), Y(H / 2 - 0.4), "Salon", couleur=ENCRE, taille=11, largeur=2.4, hauteur=0.7, gras=True)
    toile.texte(X(xp + e + Lc / 2), Y(H / 2 - 0.4), "Chambre", couleur=ENCRE, taille=11, largeur=2.6, hauteur=0.7, gras=True)
    # repères de coupe A et B
    for xr, nom in [(e + 0.55, "B"), (xp - 0.45, "A")]:
        toile.ligne(X(xr), Y(H - 0.45), X(xr), Y(H - 1.45), ROUGE, 1.75, fleche=True)
        toile.texte(X(xr + 0.35), Y(H - 1.0), nom, couleur=ROUGE, taille=10, largeur=0.6, hauteur=0.5, gras=True)
    # cotes
    chaine = [(0, e, "15"), (e, e + Ls, "5.00"), (e + Ls, xp + e, "15"), (xp + e, xp + e + Lc, "3.00"), (W - e, W, "15")]
    for a, b, lib in chaine:
        toile.cote_h(X(a), X(b), Y(0) - 0.55, lib)
    for a, b, lib in [(0, e, "15"), (e, H - e, "4.00"), (H - e, H, "15")]:
        toile.cote_v(Y(a), Y(b), X(W) + 0.7, lib, gauche=False)
    toile.legende = "Vue en plan : Salon (5.00 x 4.00 m) et Chambre (3.00 x 4.00 m), murs de 15 cm."
    return toile


def coupe_023():
    """Page 23, Résolution : COUPE A-A, murs de soubassement + remblai intérieur surligné en jaune."""
    bw, ww, wh, bh, span = 1.7, 1.2, 4.0, 2.0, 8.0   # cm de dessin (schéma non à l'échelle)
    ox, oy = 2.0, 1.6
    toile = Toile(ox + 2 * bw + span + 2.0, oy + wh + bh + 2.6)
    toile.fond_carte()
    JAUNE = "FDE047"
    yb = oy + wh                       # haut des blocs
    for x0 in (ox, ox + bw + span):
        # bloc de soubassement
        toile.rect(x0, yb, bw, bh, fond=GRIS_HACH, trait=ENCRE, epaisseur=1.5)
        # mur en élévation (15 cm, centré)
        toile.rect(x0 + (bw - ww) / 2, oy, ww, wh, fond=HACH, trait=ENCRE, epaisseur=1.5)
    # remblai intérieur surligné
    toile.rect(ox + bw, yb, span, bh, fond=JAUNE, trait=ENCRE, epaisseur=1.25)
    # cotes
    toile.cote_h(ox + (bw - ww) / 2, ox + (bw + ww) / 2, oy - 0.6, "15")
    toile.cote_h(ox + bw + span + (bw - ww) / 2, ox + bw + span + (bw + ww) / 2, oy - 0.6, "15")
    toile.cote_h(ox + bw - (bw - ww) / 2 + (bw - ww) / 2 - 0.0, ox + bw + span, oy + 1.4, "5.00") if False else None
    toile.cote_h(ox + (bw + ww) / 2, ox + bw + span + (bw - ww) / 2, oy + 1.2, "5.00")
    toile.cote_h(ox + bw, ox + bw + span, yb - 0.45, "4.55")
    toile.cote_h(ox, ox + (bw - ww) / 2, yb - 0.45, "2.5", dessus=True)
    toile.cote_h(ox + (bw + ww) / 2, ox + bw, yb - 0.45, "2.5", dessus=True)
    toile.cote_h(ox + bw + span, ox + bw + span + (bw - ww) / 2, yb - 0.45, "2.5", dessus=True)
    toile.cote_h(ox + bw + span + (bw + ww) / 2, ox + 2 * bw + span, yb - 0.45, "2.5", dessus=True)
    toile.cote_v(yb, yb + bh, ox - 0.7, "60", gauche=True)
    toile.cote_h(ox, ox + bw, yb + bh + 0.5, "20", dessus=False)
    toile.cote_h(ox + bw + span, ox + 2 * bw + span, yb + bh + 0.5, "20", dessus=False)
    toile.texte(ox + bw + span / 2, yb + bh + 1.45, "COUPE A-A", couleur=ENCRE, taille=10, largeur=3.0, hauteur=0.6, gras=True)
    toile.legende = "Coupe A-A : soubassement en brique pleine de 20 cm, remblai intérieur surligné en jaune (schéma non à l'échelle)."
    return toile


def plan_024():
    """Page 24, Exercice de maison : deux pièces accolées (5.00 et 2.00), coin droit arrondi R = 1.00."""
    s = 1.0
    e, A, B, l, R = 0.15, 5.00, 2.00, 3.00, 1.00
    W, H = e + A + e + B + e, l + 2 * e
    xp = e + A
    ox, oy = 1.4, 1.5
    toile = Toile(ox + W * s + 2.0, oy + H * s + 1.9)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s
    toile.rect(X(0), Y(0), (xp + e) * s, H * s, fond=HACH, trait=ENCRE, epaisseur=1.5)
    toile.contour_coin_arrondi(X(xp), Y(0), (W - xp) * s, H * s, (R + e) * s, fond=HACH, trait=ENCRE, epaisseur=1.5)
    toile.rect(X(e), Y(e), A * s, l * s, fond=SOL, trait=ENCRE, epaisseur=1.0)
    toile.contour_coin_arrondi(X(xp + e), Y(e), B * s, l * s, R * s, fond=SOL, trait=ENCRE, epaisseur=1.0)
    toile.ligne(X(W - 2.0), Y(H - 1.15), X(W - e - 0.35), Y(H - e - 0.35), ORANGE, 1.25, fleche=True)
    toile.texte(X(W - 2.5), Y(H - 1.2), "R = 1.00", couleur=ORANGE, taille=9, largeur=2.0, gras=True)
    for a, b, lib in [(0, e, "15"), (e, e + A, "5.00"), (xp, xp + e, "15"), (xp + e, xp + e + B, "2.00"), (W - e, W, "15")]:
        toile.cote_h(X(a), X(b), Y(0) - 0.55, lib)
    for a, b, lib in [(0, e, "15"), (e, H - e, "3.00"), (H - e, H, "15")]:
        toile.cote_v(Y(a), Y(b), X(W) + 0.7, lib, gauche=False)
    toile.legende = "Plan de deux pièces accolées (5.00 x 3.00 m et 2.00 x 3.00 m), murs de 15 cm, angle arrondi R = 1.00 m."
    return toile


def plan_025():
    """Page 25, Exercice d'application : deux pièces 5.00 et 3.00 (hauteur 3.00), coin arrondi R = 1.00, 2 portes."""
    s = 0.95
    e, A, B, l, R = 0.15, 5.00, 3.00, 3.00, 1.00
    W, H = e + A + e + B + e, l + 2 * e
    xp = e + A
    ox, oy = 1.4, 1.5
    toile = Toile(ox + W * s + 2.0, oy + H * s + 2.7)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s
    toile.rect(X(0), Y(0), (xp + e) * s, H * s, fond=HACH, trait=ENCRE, epaisseur=1.5)
    toile.contour_coin_arrondi(X(xp), Y(0), (W - xp) * s, H * s, (R + e) * s, fond=HACH, trait=ENCRE, epaisseur=1.5)
    toile.rect(X(e), Y(e), A * s, l * s, fond=SOL, trait=ENCRE, epaisseur=1.0)
    toile.contour_coin_arrondi(X(xp + e), Y(e), B * s, l * s, R * s, fond=SOL, trait=ENCRE, epaisseur=1.0)
    # porte dans la cloison, battant vers la chambre
    toile.rect(X(xp - 0.01), Y(1.55), (e + 0.02) * s, 0.9 * s, fond=SOL, trait=None)
    toile.ligne(X(xp), Y(1.55), X(xp + e), Y(1.55), ENCRE, 1.25)
    toile.ligne(X(xp), Y(2.45), X(xp + e), Y(2.45), ENCRE, 1.25)
    toile.ligne(X(xp + e), Y(2.45), X(xp + e + 0.9), Y(2.45), ORANGE, 1.5)
    toile.quart(X(xp + e), Y(2.45), 0.9 * s, 'hd', ORANGE, 0.9)
    # porte dans le mur du bas (petite pièce)
    toile.rect(X(xp + 0.9), Y(H - e - 0.01), 0.9 * s, (e + 0.02) * s, fond=SOL, trait=None)
    toile.ligne(X(xp + 0.9), Y(H - e), X(xp + 0.9), Y(H), ENCRE, 1.25)
    toile.ligne(X(xp + 1.8), Y(H - e), X(xp + 1.8), Y(H), ENCRE, 1.25)
    toile.ligne(X(xp + 0.9), Y(H), X(xp + 0.9), Y(H + 0.9), ORANGE, 1.5)
    toile.quart_bas_droit(X(xp + 0.9), Y(H), 0.9 * s, ORANGE, 0.9)
    toile.ligne(X(W - 2.1), Y(H - 1.1), X(W - e - 0.35), Y(H - e - 0.35), ORANGE, 1.25, fleche=True)
    toile.texte(X(W - 2.6), Y(H - 1.15), "R = 1.00", couleur=ORANGE, taille=9, largeur=2.0, gras=True)
    for a, b, lib in [(0, e, "15"), (e, e + A, "5.00"), (xp, xp + e, "15"), (xp + e, xp + e + B, "3.00"), (W - e, W, "15")]:
        toile.cote_h(X(a), X(b), Y(0) - 0.55, lib)
    for a, b, lib in [(0, e, "15"), (e, H - e, "3.00"), (H - e, H, "15")]:
        toile.cote_v(Y(a), Y(b), X(W) + 0.7, lib, gauche=False)
    toile.legende = "Plan : pièces de 5.00 x 3.00 m et 3.00 x 3.00 m, murs de 15 cm, angle arrondi R = 1.00 m, deux portes."
    return toile


def coupe_026():
    """Page 26, Solution : coupe de fondation (béton de propreté, semelle filante, mur de soubassement)."""
    k = 0.12                      # cm de dessin par cm réel
    ox, oy = 3.0, 1.2
    larg, sf, bp = 40, 20, 5
    haut_mur = 70
    toile = Toile(ox + larg * k + 5.8, oy + (bp + sf + haut_mur) * k + 2.2)
    toile.fond_carte()
    yb = oy + (bp + sf + haut_mur) * k          # bas du dessin
    Yc = lambda h: yb - h * k                    # h = hauteur réelle depuis le bas (cm)
    Xc = lambda x: ox + x * k                    # x en cm réels
    # terrain
    toile.rect(Xc(-30), Yc(45), (larg + 60) * k, 45 * k, fond=GRIS_HACH, trait=None)
    # béton de propreté
    toile.rect(Xc(0), Yc(bp), larg * k, bp * k, fond="CBD5E1", trait=ENCRE, epaisseur=1.25)
    # semelle filante
    toile.rect(Xc(0), Yc(bp + sf), larg * k, sf * k, fond="E2E8F0", trait=ENCRE, epaisseur=1.5)
    # fouille (vide à remblayer de chaque côté)
    # mur de soubassement 15 cm, centré
    toile.rect(Xc(12.5), Yc(bp + sf + haut_mur), 15 * k, haut_mur * k, fond=HACH, trait=ENCRE, epaisseur=1.5)
    toile.ligne(Xc(-30), Yc(45), Xc(0), Yc(45), ORANGE, 1.5)
    toile.ligne(Xc(40), Yc(45), Xc(70), Yc(45), ORANGE, 1.5)
    toile.texte(Xc(88), Yc(45), "+45", couleur=ORANGE, taille=9, largeur=1.2, hauteur=0.5, gras=True)
    # cotes
    toile.cote_h(Xc(0), Xc(40), yb + 0.45, "10", dessus=False) if False else None
    toile.cote_h(Xc(0), Xc(10), yb + 0.4, "10", dessus=False)
    toile.cote_h(Xc(10), Xc(30), yb + 0.4, "20", dessus=False)
    toile.cote_h(Xc(30), Xc(40), yb + 0.4, "10", dessus=False)
    toile.cote_h(Xc(0), Xc(12.5), yb + 1.0, "12.5", dessus=False)
    toile.cote_h(Xc(12.5), Xc(27.5), yb + 1.0, "15", dessus=False)
    toile.cote_h(Xc(27.5), Xc(40), yb + 1.0, "12.5", dessus=False)
    toile.cote_v(Yc(bp), yb, Xc(0) - 0.6, "5", gauche=True)
    toile.cote_v(Yc(bp + sf), Yc(bp), Xc(0) - 0.6, "20", gauche=True)
    toile.cote_v(Yc(45), yb, Xc(0) - 1.5, "40", gauche=True, couleur=ROUGE)
    toile.texte(Xc(52), Yc(bp / 2 + 1), "béton de propreté", couleur=ENCRE, taille=8, largeur=3.2, hauteur=0.5)
    toile.texte(Xc(52), Yc(bp + sf / 2), "semelle filante", couleur=ENCRE, taille=8, largeur=3.2, hauteur=0.5)
    toile.texte(Xc(52), Yc(bp + sf + 25), "mur de soubassement", couleur=ENCRE, taille=8, largeur=3.6, hauteur=0.5)
    toile.legende = "Coupe de la semelle filante : béton de propreté 5 cm, semelle 40 x 20 cm, mur de soubassement de 15 cm (schéma non à l'échelle)."
    return toile


def plan_027():
    """Page 27 : tracé des fouilles en rigoles (même ouvrage que page 25), avec refend et angle arrondi."""
    s = 0.95
    e, A, B, l, R = 0.15, 5.00, 3.00, 3.00, 1.00
    W, H = e + A + e + B + e, l + 2 * e
    xp = e + A
    d = 0.125                      # débord de la rigole de part et d'autre du mur
    ox, oy = 1.5, 1.1
    toile = Toile(ox + W * s + 1.5, oy + H * s + 1.1)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s
    # rigole périphérique (bande de 40 cm centrée sur le mur de 15 cm)
    toile.rect(X(-d), Y(-d), (xp + e + 2 * d) * s, (H + 2 * d) * s, fond=GRIS_HACH, trait=ENCRE, epaisseur=1.25)
    toile.contour_coin_arrondi(X(xp - d), Y(-d), (W - xp + 2 * d) * s, (H + 2 * d) * s, (R + e + d) * s, fond=GRIS_HACH, trait=ENCRE, epaisseur=1.25)
    # intérieur des pièces
    toile.rect(X(e + d + 0.05), Y(e + d + 0.05), (A - d - 0.1) * s, (l - 2 * d - 0.1) * s, fond=SOL, trait=ENCRE, epaisseur=1.0)
    toile.contour_coin_arrondi(X(xp + e + d + 0.05), Y(e + d + 0.05), (B - d - 0.1 - 0.0) * s, (l - 2 * d - 0.1) * s, (R - d) * s, fond=SOL, trait=ENCRE, epaisseur=1.0)
    toile.ligne(X(xp - d), Y(-d), X(xp - d), Y(H + d), ENCRE, 1.0)
    toile.ligne(X(xp + e + d), Y(-d), X(xp + e + d), Y(H + d), ENCRE, 1.0)
    toile.legende = "Tracé des fouilles en rigoles (largeur 40 cm) : murs périphériques, refend et angle arrondi."
    return toile


def plan_028():
    """Page 28, Solution : plan de la semelle isolée 1 x 1 m, poteau 20 x 20 centré, trait de coupe A-A."""
    s = 4.4  # cm par mètre
    ox, oy = 2.8, 1.6
    toile = Toile(ox + s + 2.8, oy + s + 2.2)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s
    toile.rect(X(0), Y(0), s, s, fond=GRIS_HACH, trait=ENCRE, epaisseur=1.75)
    toile.rect(X(0.4), Y(0.4), 0.2 * s, 0.2 * s, fond="475569", trait=ENCRE, epaisseur=1.25)
    # trait de coupe A-A horizontal, débordant de chaque côté, avec repères A
    toile.ligne(X(-0.3), Y(0.5), X(1.3), Y(0.5), ROUGE, 1.25)
    for xr in (-0.12, 1.12):
        toile.ligne(X(xr), Y(0.5), X(xr), Y(0.15), ROUGE, 2.0, fleche=True)
        toile.texte(X(xr) + (0.35 if xr < 0 else 0.35), Y(0.28), "A", couleur=ROUGE, taille=11, largeur=0.6, hauteur=0.5, gras=True)
    # cotes
    toile.cote_h(X(0), X(0.4), Y(0) - 0.6, "40")
    toile.cote_h(X(0.4), X(0.6), Y(0) - 0.6, "20")
    toile.cote_h(X(0.6), X(1), Y(0) - 0.6, "40")
    toile.cote_v(Y(0), Y(0.4), X(0) - 1.0, "40", gauche=True)
    toile.cote_v(Y(0.4), Y(0.6), X(0) - 1.0, "20", gauche=True)
    toile.cote_v(Y(0.6), Y(1), X(0) - 1.0, "40", gauche=True)
    toile.cote_h(X(0), X(1), Y(1) + 0.6, "1 m", dessus=False)
    toile.legende = "Plan de la semelle isolée 1 x 1 m : poteau 20 x 20 cm au centre, trait de coupe A-A."
    return toile


def coupe_029():
    """Page 29 (haut) : coupe A-A de la semelle isolée, potelet h = 1,15 m, remblai de 0,70 m."""
    k = 0.04                       # cm de dessin par cm réel
    ox, oy = 3.4, 1.2
    haut_tot = 145                 # hauteur réelle du dessin (cm)
    toile = Toile(ox + 100 * k + 6.2, oy + haut_tot * k + 1.9)
    toile.fond_carte()
    yb = oy + haut_tot * k
    Yc = lambda h: yb - h * k
    Xc = lambda x: ox + x * k
    # terrain autour de la fouille
    toile.rect(Xc(-40), Yc(100), 40 * k, 100 * k, fond=GRIS_HACH, trait=None)
    toile.rect(Xc(100), Yc(100), 40 * k, 100 * k, fond=GRIS_HACH, trait=None)
    toile.ligne(Xc(-40), Yc(100), Xc(0), Yc(100), ORANGE, 1.5)
    toile.ligne(Xc(100), Yc(100), Xc(140), Yc(100), ORANGE, 1.5)
    # remblai (jaune) autour du potelet, de 30 à 100
    toile.rect(Xc(0), Yc(100), 100 * k, 70 * k, fond="FEF9C3", trait=ENCRE, epaisseur=1.0)
    # béton de propreté et semelle
    toile.rect(Xc(0), Yc(5), 100 * k, 5 * k, fond="CBD5E1", trait=ENCRE, epaisseur=1.25)
    toile.rect(Xc(0), Yc(30), 100 * k, 25 * k, fond="E2E8F0", trait=ENCRE, epaisseur=1.5)
    # poteau / potelet (20 cm) de 30 à 145
    toile.rect(Xc(40), Yc(145), 20 * k, 115 * k, fond=HACH, trait=ENCRE, epaisseur=1.5)
    toile.ligne(Xc(70), Yc(140), Xc(62), Yc(125), ENCRE, 1.0, fleche=True)
    toile.texte(Xc(122), Yc(147), "potelet h = 1,15 m", couleur=ENCRE, taille=9, largeur=4.2, hauteur=0.5, gras=True)
    toile.texte(Xc(50) + 2.2, Yc(66), "remblai 0,70 m", couleur=ENCRE, taille=8, largeur=3.0, hauteur=0.5) if False else None
    # cotes
    toile.cote_h(Xc(0), Xc(100), yb + 0.55, "1 m", dessus=False)
    toile.cote_v(Yc(100), yb, Xc(100) + 1.0, "1 m", gauche=False)
    toile.cote_v(Yc(100), Yc(30), Xc(0) - 0.7, "0.70", gauche=True)
    toile.cote_v(Yc(30), Yc(5), Xc(0) - 1.6, "0.25", gauche=True)
    toile.cote_v(Yc(5), yb, Xc(0) - 1.6, "0.05", gauche=True)
    toile.legende = "Coupe A-A de la semelle isolée : béton de propreté 5 cm, semelle 1 x 1 m de 25 cm, potelet 20 x 20 cm, remblai de 0,70 m."
    return toile


def plan_029():
    """Page 29, Exercice de synthèse : 3 semelles isolées S1 (80 x 80 x 25) reliées par des semelles filantes SF (45 x 20)."""
    s = 1.0
    gh1, gh2, Ht, F, b = 4.45, 3.45, 3.80, 0.80, 0.45
    Wt = gh1 + gh2
    ox, oy = 1.9, 2.0
    toile = Toile(ox + Wt * s + 2.0, oy + Ht * s + 2.6)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s
    # semelles filantes (bandes centrées sur les axes)
    toile.rect(X(0), Y(-b / 2), Wt * s, b * s, fond=GRIS_HACH, trait=ENCRE, epaisseur=1.25)
    toile.rect(X(0), Y(Ht - b / 2), Wt * s, b * s, fond=GRIS_HACH, trait=ENCRE, epaisseur=1.25)
    for x in (0, gh1, Wt):
        toile.rect(X(x - b / 2), Y(0), b * s, Ht * s, fond=GRIS_HACH, trait=ENCRE, epaisseur=1.25)
    # semelles isolées S1
    for x, y, nom, dx in [(gh1, 0, "S1", 0.75), (0, Ht, "S1", -0.75), (Wt, Ht, "S1", 0.75)]:
        toile.rect(X(x - F / 2), Y(y - F / 2), F * s, F * s, fond=HACH_ROUGE, trait=ROUGE, epaisseur=1.5)
        toile.texte(X(x + dx), Y(y + (F / 2 + 0.25 if y else -F / 2 - 0.2)), nom, couleur=ROUGE, taille=10, largeur=0.8, hauteur=0.5, gras=True)
    toile.texte(X(gh1 / 2), Y(Ht / 2), "SF", couleur=ENCRE, taille=10, largeur=1.0, hauteur=0.5, gras=True) if False else None
    # cotes
    toile.cote_h(X(0), X(gh1), Y(0) - 1.2, "4.45")
    toile.cote_h(X(gh1), X(Wt), Y(0) - 1.2, "3.45")
    toile.cote_h(X(b / 2), X(gh1 - b / 2), Y(Ht) + 0.9, "4.25", dessus=False, couleur=ROUGE)
    toile.cote_h(X(gh1 + b / 2), X(Wt - b / 2), Y(Ht) + 0.9, "3.25", dessus=False, couleur=ROUGE)
    toile.cote_v(Y(0), Y(Ht), X(0) - 1.0, "3.80", gauche=True)
    toile.cote_h(X(-b / 2), X(b / 2), Y(Ht) + 1.6, "40", dessus=False) if False else None
    toile.legende = "Plan de synthèse : semelles isolées S1 (80 x 80 x 25 cm) et semelles filantes SF (45 x 20 cm)."
    return toile


def _coupe_fondation(larg, h_sem, h_bp, larg_mur, h_mur, h_sol_sem, h_dalle, cotes_gauche, cotes_bas, cotes_droite, nom, legende):
    """Coupe générique : semelle + mur/potelet, terrain à gauche/droite, dalle à droite. Unités : cm réels."""
    k = 0.055
    ox, oy = 3.4, 1.1
    haut = h_bp + h_sem + h_mur
    toile = Toile(ox + (larg + 60) * k + 3.4, oy + haut * k + 2.6)
    toile.fond_carte()
    yb = oy + haut * k
    Yc = lambda h: yb - h * k
    Xc = lambda x: ox + x * k
    sol = h_bp + h_sem + h_sol_sem          # hauteur du terrain
    marge = 30
    # terrain (hachuré) autour de la fouille
    toile.rect(Xc(-marge), Yc(sol), marge * k, sol * k, fond=GRIS_HACH, trait=None)
    toile.rect(Xc(larg), Yc(sol), (marge + 30) * k, sol * k, fond=GRIS_HACH, trait=None)
    toile.ligne(Xc(-marge), Yc(sol), Xc(0), Yc(sol), ORANGE, 1.5)
    toile.ligne(Xc(larg), Yc(sol), Xc(larg + marge + 30), Yc(sol), ORANGE, 1.5)
    # béton de propreté et semelle
    if h_bp:
        toile.rect(Xc(0), Yc(h_bp), larg * k, h_bp * k, fond="CBD5E1", trait=ENCRE, epaisseur=1.25)
    toile.rect(Xc(0), Yc(h_bp + h_sem), larg * k, h_sem * k, fond="E2E8F0", trait=ENCRE, epaisseur=1.5)
    # mur / potelet
    x0 = (larg - larg_mur) / 2
    toile.rect(Xc(x0), Yc(h_bp + h_sem + h_mur), larg_mur * k, h_mur * k, fond=HACH, trait=ENCRE, epaisseur=1.5)
    # dalle à droite du mur
    toile.rect(Xc(x0 + larg_mur), Yc(h_bp + h_sem + h_mur), (larg / 2 + 30) * k, h_dalle * k, fond="CBD5E1", trait=ENCRE, epaisseur=1.25)
    # cotes
    xg = Xc(0) - 0.7
    h = 0
    for val, lib in cotes_gauche:
        toile.cote_v(Yc(h + val), Yc(h), xg, lib, gauche=True)
        h += val
    xb = 0
    for val, lib in cotes_bas[0]:
        toile.cote_h(Xc(xb), Xc(xb + val), yb + 0.4, lib, dessus=False)
        xb += val
    toile.cote_h(Xc(0), Xc(larg), yb + 1.05, cotes_bas[1], dessus=False, couleur=ROUGE)
    xr = Xc(larg + marge + 30) + 0.2
    for (h1, h2, lib) in cotes_droite:
        toile.cote_v(Yc(h2), Yc(h1), xr, lib, gauche=False)
    toile.texte(Xc(larg / 2), yb + 1.9, nom, couleur=ENCRE, taille=10, largeur=2.0, hauteur=0.5, gras=True)
    toile.legende = legende
    return toile


def coupe_030a():
    """Page 30 (haut) : coupe de la semelle filante SF sous un mur de soubassement."""
    sol_g = 20                       # terrain à 20 cm au-dessus de la semelle
    t = _coupe_fondation(
        larg=45, h_sem=20, h_bp=5, larg_mur=20, h_mur=60, h_sol_sem=sol_g, h_dalle=10,
        cotes_gauche=[(5, "5"), (20, "20"), (20, "20"), (20, "20"), (20, "20")],
        cotes_bas=([(12.5, "12.5"), (20, "20"), (12.5, "12.5")], "45"),
        cotes_droite=[(45, 85, "40"), (75, 85, "10")],
        nom="SF",
        legende="Coupe de la semelle filante SF : béton de propreté 5 cm, semelle 45 x 20 cm, mur de 20 cm, dalle de 10 cm (+40 au-dessus du terrain).")
    return t


def coupe_030b():
    """Page 30 (bas) : coupe de la semelle isolée SI (80 cm) avec potelet de 20 cm."""
    t = _coupe_fondation(
        larg=80, h_sem=25, h_bp=0, larg_mur=20, h_mur=100, h_sol_sem=60, h_dalle=10,
        cotes_gauche=[(25, "25"), (60, "60"), (15, "15")],
        cotes_bas=([(30, "30"), (20, "20"), (30, "30")], "80"),
        cotes_droite=[(85, 125, "40"), (115, 125, "10")],
        nom="SI",
        legende="Coupe de la semelle isolée SI : semelle 80 cm de large, potelet de 20 cm, terrain à 60 cm au-dessus de la semelle.")
    return t


def _deux_pieces(cotes):
    """Deux pièces accolées 3.00 x 4.10 et 2.80 x 4.10, murs de 15 cm (page 33, cas 1)."""
    s = 1.15
    e, A, B, l = 0.15, 3.00, 2.80, 4.10
    W, H = e + A + e + B + e, l + 2 * e
    xp = e + A
    ox, oy = 1.9, 1.5
    toile = Toile(ox + W * s + 1.8, oy + H * s + 1.0)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s
    fond, trait = (HACH, ENCRE) if cotes else (HACH_ROUGE, ROUGE)
    toile.rect(X(0), Y(0), W * s, H * s, fond=fond, trait=trait, epaisseur=1.5)
    toile.rect(X(e), Y(e), A * s, l * s, fond=SOL, trait=ENCRE, epaisseur=1.0)
    toile.rect(X(xp + e), Y(e), B * s, l * s, fond=SOL, trait=ENCRE, epaisseur=1.0)
    if cotes:
        for a, b, lib in [(0, e, "15"), (e, e + A, "3.00"), (xp, xp + e, "15"), (xp + e, xp + e + B, "2.80"), (W - e, W, "15")]:
            toile.cote_h(X(a), X(b), Y(0) - 0.55, lib)
        for a, b, lib in [(0, e, "15"), (e, H - e, "4.10"), (H - e, H, "15")]:
            toile.cote_v(Y(a), Y(b), X(0) - 0.7, lib, gauche=True)
    return toile


def plan_033a():
    t = _deux_pieces(True)
    t.legende = "Cas 1 : plan de deux pièces accolées (3.00 x 4.10 m et 2.80 x 4.10 m), murs de 15 cm."
    return t


def plan_033b():
    t = _deux_pieces(False)
    t.legende = "Solution : les murs en élévation (en rouge hachuré) dont on calcule la longueur développée."
    return t


def _deux_pieces_arrondi(cotes):
    """Deux pièces 3.00 et 2.30 x 4.10, murs de 15 cm, angle bas-droit arrondi R = 1.00 (page 34, cas 2)."""
    s = 1.2
    e, A, B, l, R = 0.15, 3.00, 2.30, 4.10, 1.00
    W, H = e + A + e + B + e, l + 2 * e
    xp = e + A
    ox, oy = 1.9, 1.5
    toile = Toile(ox + W * s + 2.0, oy + H * s + 1.0)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s
    fond, trait = (HACH, ENCRE) if cotes else (HACH_ROUGE, ROUGE)
    toile.rect(X(0), Y(0), (xp + e) * s, H * s, fond=fond, trait=trait, epaisseur=1.5)
    toile.contour_coin_arrondi(X(xp), Y(0), (W - xp) * s, H * s, (R + e) * s, fond=fond, trait=trait, epaisseur=1.5)
    toile.rect(X(e), Y(e), A * s, l * s, fond=SOL, trait=ENCRE, epaisseur=1.0)
    toile.contour_coin_arrondi(X(xp + e), Y(e), B * s, l * s, R * s, fond=SOL, trait=ENCRE, epaisseur=1.0)
    if cotes:
        toile.ligne(X(W - 2.0), Y(H - 1.2), X(W - e - 0.35), Y(H - e - 0.35), ORANGE, 1.25, fleche=True)
        toile.texte(X(W - 2.6), Y(H - 1.25), "R = 1.00", couleur=ORANGE, taille=9, largeur=2.0, gras=True)
        for a, b, lib in [(0, e, "15"), (e, e + A, "3.00"), (xp, xp + e, "15"), (xp + e, xp + e + B, "2.30"), (W - e, W, "15")]:
            toile.cote_h(X(a), X(b), Y(0) - 0.55, lib)
        for a, b, lib in [(0, e, "15"), (e, H - e, "4.10"), (H - e, H, "15")]:
            toile.cote_v(Y(a), Y(b), X(0) - 0.7, lib, gauche=True)
        for a, b, lib in [(0, e, "15"), (e, H - e - R, "3.10"), (H - e - R, H - e, "1.00"), (H - e, H, "15")]:
            toile.cote_v(Y(a), Y(b), X(W) + 0.7, lib, gauche=False)
    else:
        toile.texte(X(W - 1.4), Y(H - 1.9), "R = 1.075", couleur=ROUGE, taille=9, largeur=2.2, hauteur=0.5, gras=True)
    return toile


def plan_034a():
    t = _deux_pieces_arrondi(True)
    t.legende = "Cas 2 : deux pièces (3.00 et 2.30 m de large, 4.10 m de long), angle arrondi R = 1.00 m."
    return t


def plan_034b():
    t = _deux_pieces_arrondi(False)
    t.legende = "Résolution : murs en élévation (hachurés), rayon de l'arc sur l'axe du mur R = 1.075 m."
    return t


def _plan_poteaux(cotes=True):
    """Murs de 20 cm avec poteaux carrés 20 x 20 aux angles et intersections (pages 35-36)."""
    s = 1.15
    p, A, B, v1, v2 = 0.20, 3.00, 2.30, 2.15, 1.75
    W, H = 3 * p + A + B, 3 * p + v1 + v2
    ox, oy = 2.4, 1.5
    toile = Toile(ox + W * s + 1.6, oy + H * s + 1.0)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s
    xp1, xp2 = p + A, 2 * p + A + B          # débuts des poteaux 2 et 3
    ym = p + v1                              # début du poteau intermédiaire
    # murs (bandes de 20 cm)
    for (x, y, w, h) in [(0, 0, W, p), (0, H - p, W, p), (0, 0, p, H), (xp1, 0, p, H), (xp2, 0, p, H), (xp1, ym, B + 2 * p, p)]:
        toile.rect(X(x), Y(y), w * s, h * s, fond=HACH, trait=ENCRE, epaisseur=1.25)
    toile.rect(X(p), Y(p), A * s, (H - 2 * p) * s, fond=SOL, trait=None)
    toile.rect(X(xp1 + p), Y(p), B * s, v1 * s, fond=SOL, trait=None)
    toile.rect(X(xp1 + p), Y(ym + p), B * s, v2 * s, fond=SOL, trait=None)
    # poteaux 20 x 20
    for x, y in [(0, 0), (xp1, 0), (xp2, 0), (0, H - p), (xp1, H - p), (xp2, H - p), (xp2, ym), (xp1, ym)]:
        toile.rect(X(x), Y(y), p * s, p * s, fond="475569", trait=ENCRE, epaisseur=1.0)
    if cotes:
        for a, b, lib in [(0, p, "20"), (p, p + A, "3.00"), (xp1, xp1 + p, "20"), (xp1 + p, xp1 + p + B, "2.30"), (xp2, xp2 + p, "20")]:
            toile.cote_h(X(a), X(b), Y(0) - 0.55, lib)
        for a, b, lib in [(0, p, "20"), (p, p + v1, "2.15"), (ym, ym + p, "20"), (ym + p, ym + p + v2, "1.75"), (H - p, H, "20")]:
            toile.cote_v(Y(a), Y(b), X(0) - 0.7, lib, gauche=True)
    else:
        # tronçons de mur entre poteaux (à mesurer) surlignés
        for (x, y, w, h) in [(p, 0, A, p), (p, H - p, A, p), (xp1 + p, 0, B, p), (xp1 + p, H - p, B, p), (xp1 + p, ym, B, p),
                             (0, p, p, H - 2 * p), (xp1, p, p, v1), (xp1, ym + p, p, v2), (xp2, p, p, v1), (xp2, ym + p, p, v2)]:
            toile.rect(X(x), Y(y), w * s, h * s, fond=HACH_ROUGE, trait=ROUGE, epaisseur=1.25)
        for x, y in [(0, 0), (xp1, 0), (xp2, 0), (0, H - p), (xp1, H - p), (xp2, H - p), (xp2, ym), (xp1, ym)]:
            toile.rect(X(x), Y(y), p * s, p * s, fond="475569", trait=ENCRE, epaisseur=1.0)
    return toile


def plan_035():
    t = _plan_poteaux(True)
    t.legende = "Cas 1 : plan avec poteaux carrés de 20 x 20 cm aux angles et aux intersections des murs."
    return t


def plan_036():
    t = _plan_poteaux(False)
    t.legende = "Résolution : tronçons de mur entre poteaux (surlignés en rouge) dont on mesure la longueur."
    return t


def plan_037():
    """Page 37, Cas 2 : poteaux 15 x 15, pièce de 1.50 et pièce de 3.00, refend horizontal à gauche."""
    s = 1.5
    p, A, B, v1, v2 = 0.15, 1.50, 3.00, 1.50, 1.20
    W, H = 3 * p + A + B, 3 * p + v1 + v2
    ox, oy = 2.4, 1.5
    toile = Toile(ox + W * s + 1.6, oy + H * s + 1.3)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s
    xp1, xp2 = p + A, 2 * p + A + B
    ym = p + v1
    for (x, y, w, h) in [(0, 0, W, p), (0, H - p, W, p), (0, 0, p, H), (xp1, 0, p, H), (xp2, 0, p, H), (0, ym, xp1 + p, p)]:
        toile.rect(X(x), Y(y), w * s, h * s, fond=HACH, trait=ENCRE, epaisseur=1.25)
    toile.rect(X(p), Y(p), A * s, v1 * s, fond=SOL, trait=None)
    toile.rect(X(p), Y(ym + p), A * s, v2 * s, fond=SOL, trait=None)
    toile.rect(X(xp1 + p), Y(p), B * s, (H - 2 * p) * s, fond=SOL, trait=None)
    for x, y in [(0, 0), (xp1, 0), (xp2, 0), (0, H - p), (xp1, H - p), (xp2, H - p), (0, ym), (xp1, ym)]:
        toile.rect(X(x), Y(y), p * s, p * s, fond="475569", trait=ENCRE, epaisseur=1.0)
    for a, b, lib in [(0, p, "15"), (p, p + A, "1.50"), (xp1, xp1 + p, "15"), (xp1 + p, xp1 + p + B, "3.00"), (xp2, xp2 + p, "15")]:
        toile.cote_h(X(a), X(b), Y(H) + 0.55, lib, dessus=False)
    for a, b, lib in [(0, p, "15"), (p, p + v1, "1.50"), (ym, ym + p, "15"), (ym + p, ym + p + v2, "1.20"), (H - p, H, "15")]:
        toile.cote_v(Y(a), Y(b), X(0) - 0.7, lib, gauche=True)
    toile.legende = "Cas 2 : poteaux de 15 x 15 cm, pièces de 1.50 m et 3.00 m de large."
    return toile


def plan_038():
    """Page 38, Cas 3 : pièces de 1.50 et 3.00, refend horizontal à gauche, angle bas-droit arrondi R = 1.00."""
    s = 1.35
    e, A, B, v, R = 0.15, 1.50, 3.00, 1.30, 1.00
    l = 2 * v + e
    W, H = e + A + e + B + e, l + 2 * e
    xp = e + A
    ym = e + v
    ox, oy = 2.4, 1.5
    toile = Toile(ox + W * s + 2.2, oy + H * s + 1.5)
    toile.fond_carte()
    X = lambda m: ox + m * s
    Y = lambda m: oy + m * s
    toile.rect(X(0), Y(0), (xp + e) * s, H * s, fond=HACH, trait=ENCRE, epaisseur=1.5)
    toile.contour_coin_arrondi(X(xp), Y(0), (W - xp) * s, H * s, (R + e) * s, fond=HACH, trait=ENCRE, epaisseur=1.5)
    toile.rect(X(e), Y(e), A * s, v * s, fond=SOL, trait=ENCRE, epaisseur=1.0)
    toile.rect(X(e), Y(ym + e), A * s, v * s, fond=SOL, trait=ENCRE, epaisseur=1.0)
    toile.contour_coin_arrondi(X(xp + e), Y(e), B * s, l * s, R * s, fond=SOL, trait=ENCRE, epaisseur=1.0)
    toile.ligne(X(W - 2.1), Y(H - 1.2), X(W - e - 0.35), Y(H - e - 0.35), ORANGE, 1.25, fleche=True)
    toile.texte(X(W - 2.7), Y(H - 1.25), "R = 1.00", couleur=ORANGE, taille=9, largeur=2.0, gras=True)
    for a, b, lib in [(0, e, "15"), (e, e + A, "1.50"), (xp, xp + e, "15"), (xp + e, xp + e + B, "3.00"), (W - e, W, "15")]:
        toile.cote_h(X(a), X(b), Y(0) - 0.55, lib)
    for a, b, lib in [(0, e, "15"), (e, e + v, "1.30"), (ym, ym + e, "15"), (ym + e, ym + e + v, "1.30"), (H - e, H, "15")]:
        toile.cote_v(Y(a), Y(b), X(0) - 0.7, lib, gauche=True)
    for a, b, lib in [(0, e, "15"), (e, H - e - R, "1.60"), (H - e - R, H - e, "1.00"), (H - e, H, "15")]:
        toile.cote_v(Y(a), Y(b), X(W) + 0.7, lib, gauche=False)
    toile.legende = "Cas 3 : pièces de 1.50 m et 3.00 m de large, refend dans la petite pièce, angle arrondi R = 1.00 m."
    return toile


# (numéro de page, rang du schéma sur la page, en partant de 0) -> fonction de dessin
DESSINS = {
    (2, 0): plan_002,
    (3, 0): plan_003,
    (4, 0): plan_004,
    (4, 1): plan_004b,
    (5, 0): plan_005,
    (6, 0): plan_006,
    (7, 0): plan_007a,
    (7, 1): plan_007b,
    (8, 0): plan_008,
    (9, 0): plan_009,
    (11, 0): plan_011a,
    (11, 1): plan_011b,
    (12, 0): plan_012,
    (13, 0): plan_013,
    (14, 0): plan_014,
    (16, 0): plan_016,
    (17, 0): plan_017,
    (19, 0): plan_019,
    (21, 0): plan_021,
    (22, 0): plan_022,
    (23, 0): coupe_023,
    (24, 0): plan_024,
    (25, 0): plan_025,
    (26, 0): coupe_026,
    (27, 0): plan_027,
    (28, 0): plan_028,
    (29, 0): coupe_029,
    (29, 1): plan_029,
    (30, 0): coupe_030a,
    (30, 1): coupe_030b,
    (33, 0): plan_033a,
    (33, 1): plan_033b,
    (34, 0): plan_034a,
    (34, 1): plan_034b,
    (35, 0): plan_035,
    (36, 0): plan_036,
    (37, 0): plan_037,
    (38, 0): plan_038,
}


# À faire confirmer sur le cahier (cotes difficiles à lire) :
#   page 005 : cote du haut 4.05 (le modèle disait 4.55) ; cotes de droite hors 20 et 2.00
#   page 006 : débordement 1.50 et cotes de l'emprise déduits de ST = 7,45 x 6,45 (cotes du schéma illisibles)
#   page 007 : mot « Chanfrein » coupé en haut à gauche ; repères « 1 m » du schéma Solution non repris
#   page 008 : cotes de gauche (2.30) et position de la porte/fenêtre approximatives
#   page 009 : débordement 1 m et cotes SH1/SH2 déduites des calculs (cotes du schéma peu lisibles)
#   page 011 : 2e schéma coupé en bas de page (contour seul) ; positions porte/fenêtre approximatives
#   page 013 : hauteur de la partie basse (0.90) et position de la porte approximatives ; largeur de l'encoche 3.00 déduite
#   page 017 : cotes 2.80 / 2.65 / 2.40 reportées telles quelles, entre-axes à confirmer ; 'dessin schématique' pas à l'échelle du cahier
#   page 021 : schéma coupé en bas de page (position de la porte approximative) ; page 022 : cote 3.00 (ou 3.20 ?), repères A/B et portes à confirmer
#   page 023 : cotes 4.55 (ou 4.35 ?), hauteur 60 / remblai 40 ou 50 ? à confirmer ; schéma non à l'échelle
#   page 024 : cotes du bas (5.00 / 2.00 / 1.00) et 1.15 à droite à confirmer
#   page 025 : positions des portes, cote 1.00/1.15 à droite à confirmer
#   page 026 : coupe simplifiée, hauteurs 40/20/5, +45 et 12.5/15/12.5 reportées, autres cotes (25, 35, 10...) à confirmer ; page 027 : tracé sans cotes sur le scan\n#   page 029 : coupe simplifiée (cotes 0.70/0.25/0.05/1 m) ; plan de synthèse : emplacement des S1 et cotes 4.45/3.45/4.25/3.25/3.80 à confirmer, 20 et 40 non reportés\n#   page 030 : coupes SF/SI simplifiées, plusieurs cotes (surtout SI : 15, 25, 60, 80, +40) à confirmer\n#   page 033 : largeur 2.80 de la 2e pièce, cote 4.10 à confirmer ; schéma solution reproduit sans cotes\n#   page 034 : cotes 3.10/1.00 à droite et 4.45 en bas à confirmer ; arc jaune de la résolution non surligné\n#   page 035 : poteaux intermédiaires et cotes verticales (2.15 / 1.75 / 20) à confirmer\n#   page 037 : cotes verticales 1.50 / 1.20 et position du refend à confirmer\n#   page 038 : cotes verticales gauches (1.30 x 2) et droites (1.60 / 1.00) déduites de Ldv = 2,6 + 2,6 + 2,8, à confirmer\n