# assembler.py
# Assemble resultats/*.json en un document Word : cours_metre.docx
# Utilisation : python3 assembler.py
import glob
import json
import re
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from docx.enum.text import WD_COLOR_INDEX

from dessin import DESSINS

POINTS_A_CONFIRMER = [
    (5, "cotes du schéma : 4.05 en haut (ou 4.55) et cotes de droite autres que 20 et 2.00."),
    (6, "débordement de 1.50 déduit de ST = 7,45 x 6,45."),
    (7, "mot « Chanfrein » coupé en marge ; repères « 1 m » du 2e schéma non reportés."),
    (8, "cote de gauche 2.30 et positions de la porte et de la fenêtre approximatives."),
    (9, "débordement de 1 m et cotes des zones SH1/SH2 déduits."),
    (11, "2e schéma coupé en bas de page ; positions de la porte et de la fenêtre approximatives."),
    (13, "hauteur de la partie basse (0.90) et position de la porte."),
    (17, "entre-axes 2.80 / 2.65 / 2.40 (reportés tels quels)."),
    (19, "LdH = 2,8 + 2,9 ou 2,9 + 2,9 ?"),
    (22, "cote 3.00 ou 3.20 ; repères de coupe A et B."),
    (23, "cote 4.55 ou 4.35 ; hauteur 60 ou 50 ; schéma simplifié."),
    (24, "le calcul ((4,95 x 3,95) + (3,95 x 2,95)) x 0,5 donne 15,6025 m³ alors que le cahier écrit 25,379 m³ : "
         "erreur du cahier à vérifier ; cotes du bas (5.00 / 2.00 / 1.00) et 1.15."),
    (26, "coupe simplifiée : cotes 25, 35, 10 à confirmer."),
    (28, "puce de la première ligne : b1), b2) ou ba) ?"),
    (29, "emplacement des semelles S1 et cotes 4.45 / 3.45 / 4.25 / 3.25 / 3.80."),
    (30, "coupe SI : cotes 15, 25, 60, 80 et +40."),
    (34, "cotes 3.10 / 1.00 à droite et 4.45 en bas."),
    (35, "cotes verticales 2.15 / 1.75 et poteaux intermédiaires."),
    (37, "cotes verticales 1.50 / 1.20 et position du refend."),
    (38, "cotes du schéma (Cas 3) partiellement illisibles, déduites de LdV = 2,6 + 2,6 + 2,8."),
    (40, "titre de la 1re section : « I - » ou « D - » ?"),
]

# Surlignages jaunes du cahier : (page, type de bloc) -> passages surlignés
SURLIGNAGES = {
    (20, "paragraphe"): ["terre est réutilisable si"],
    (32, "paragraphe"): ["périmètre", "dérouler l'élément", "sans les poteaux"],
    (40, "paragraphe"): ["d'abord", "ensuite", "enfin"],
    (40, "titre"): ["Calcul de la surface brute"],
}


def _motif(phrases):
    return re.compile("(" + "|".join(re.escape(p).replace("'", "['’]") for p in phrases) + ")", re.I)


def ecrire_texte(paragraphe, texte, phrases=None):
    """Ajoute le texte au paragraphe, avec surlignage jaune des passages listés."""
    if not phrases:
        paragraphe.add_run(texte)
        return
    for morceau in _motif(phrases).split(texte):
        if not morceau:
            continue
        run = paragraphe.add_run(morceau)
        if _motif(phrases).fullmatch(morceau):
            run.font.highlight_color = WD_COLOR_INDEX.YELLOW

DOSSIER = "resultats"
SORTIE = "cours_metre.docx"

BRUIT = re.compile(r"^\s*(\d{1,2}\s*/\s*\d{1,2}\s*/\s*\d{2,4}|\d{1,3})\s*$")


def est_bruit(texte):
    return bool(BRUIT.match(texte))


def style_document(doc):
    section = doc.sections[0]
    section.left_margin = section.right_margin = Cm(2.3)
    section.top_margin = Cm(2.2)
    section.bottom_margin = Cm(2.0)
    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(11)
    normal.font.color.rgb = RGBColor(0x1F, 0x29, 0x37)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.15
    for nom, taille, couleur, avant, apres in [
        ("Heading 1", 20, "1E293B", 18, 8),
        ("Heading 2", 15, "0F766E", 14, 6),
        ("Heading 3", 12, "B45309", 10, 4),
    ]:
        st = doc.styles[nom]
        st.font.name = "Arial"
        st.font.size = Pt(taille)
        st.font.bold = True
        st.font.color.rgb = RGBColor.from_string(couleur)
        st.paragraph_format.space_before = Pt(avant)
        st.paragraph_format.space_after = Pt(apres)
        st.paragraph_format.keep_with_next = True
    # police simple et universelle partout, langue française pour le correcteur
    for st in doc.styles:
        rpr = st.element.find(qn("w:rPr"))
        if rpr is None:
            continue
        rf = rpr.find(qn("w:rFonts"))
        if rf is not None:
            for att in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
                key = qn("w:" + att)
                if key in rf.attrib:
                    del rf.attrib[key]
            if st.name.startswith("Heading") or st.name in ("Normal", "Title"):
                for att in ("ascii", "hAnsi", "eastAsia", "cs"):
                    rf.set(qn("w:" + att), "Arial")
    npr = normal.element.get_or_add_rPr()
    lang = OxmlElement("w:lang")
    lang.set(qn("w:val"), "fr-FR")
    lang.set(qn("w:eastAsia"), "fr-FR")
    npr.append(lang)
    pied_de_page(doc)


def pied_de_page(doc):
    p = doc.sections[0].footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("Cours de Métré BEP  ·  page ")
    r.font.size = Pt(9)
    r.font.color.rgb = RGBColor(0x64, 0x74, 0x8B)
    run = p.add_run()
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(0x64, 0x74, 0x8B)
    for type_, texte in (("begin", None), (None, " PAGE "), ("end", None)):
        if type_:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), type_)
        else:
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = texte
        run._r.append(el)


def page_de_garde(doc):
    for _ in range(5):
        doc.add_paragraph()
    t = doc.add_paragraph()
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = t.add_run("COURS DE MÉTRÉ")
    r.bold = True
    r.font.size = Pt(34)
    r.font.color.rgb = RGBColor(0x1E, 0x29, 0x3B)
    liseré = doc.add_paragraph()
    liseré.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = liseré.add_run("━━━━━━━━━━━━━━━━")
    r.font.size = Pt(16)
    r.font.color.rgb = RGBColor(0x0F, 0x76, 0x6E)
    s1 = doc.add_paragraph()
    s1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = s1.add_run("Terrassements · Fondations · Maçonneries")
    r.font.size = Pt(15)
    r.font.color.rgb = RGBColor(0x0F, 0x76, 0x6E)
    s2 = doc.add_paragraph()
    s2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = s2.add_run("BEP · Bâtiment")
    r.font.size = Pt(13)
    r.font.color.rgb = RGBColor(0xB4, 0x53, 0x09)
    for _ in range(12):
        doc.add_paragraph()
    n = doc.add_paragraph()
    n.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = n.add_run("Cours rédigé à partir du cahier de notes, orthographe corrigée,\nschémas redessinés")
    r.italic = True
    r.font.size = Pt(10)
    r.font.color.rgb = RGBColor(0x64, 0x74, 0x8B)
    doc.add_page_break()


def fond_gris(paragraphe, couleur="F2F2F2"):
    ppr = paragraphe._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), couleur)
    ppr.append(shd)


def bordure(paragraphe, couleur="999999"):
    ppr = paragraphe._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    for cote in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{cote}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "6")
        el.set(qn("w:space"), "4")
        el.set(qn("w:color"), couleur)
        borders.append(el)
    ppr.append(borders)


def niveau_titre(texte):
    t = texte.strip()
    if re.match(r"^(chapitre|programme)", t, re.I):
        return 1
    if re.match(r"^(I{1,3}|IV|V|VI)\s*-", t) or re.match(r"^Application\b", t, re.I) \
            or re.match(r"^Exercice", t, re.I):
        return 2
    return 3


def barre_gauche(paragraphe, couleur="0F766E"):
    ppr = paragraphe._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    el = OxmlElement("w:left")
    el.set(qn("w:val"), "single")
    el.set(qn("w:sz"), "24")
    el.set(qn("w:space"), "8")
    el.set(qn("w:color"), couleur)
    borders.append(el)
    ppr.append(borders)


def ajouter_calcul(doc, lignes):
    for i, ligne in enumerate(lignes):
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.left_indent = Cm(0.6)
        p.paragraph_format.line_spacing = 1.2
        p.paragraph_format.keep_together = True
        if i < len(lignes) - 1:
            p.paragraph_format.keep_with_next = True
        run = p.add_run(ligne)
        run.font.name = "Courier New"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "Courier New")
        run.font.size = Pt(10.5)
        if i == len(lignes) - 1 and "=" in ligne:
            run.bold = True
            run.font.color.rgb = RGBColor(0x0F, 0x76, 0x6E)
        fond_gris(p, "F1F5F9")
        barre_gauche(p)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def ajouter_schema(doc, bloc, page, rang=0):
    if (page, rang) in DESSINS:
        DESSINS[(page, rang)]().inserer(doc)
        doc.add_paragraph().paragraph_format.space_after = Pt(2)
        return
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.5)
    p.paragraph_format.right_indent = Cm(0.5)
    r = p.add_run(f"[Schéma à redessiner : voir page {page} du cahier]")
    r.bold = True
    r.font.color.rgb = RGBColor(0xB4, 0x53, 0x09)
    fond_gris(p, "FEF3C7")
    bordure(p, "B45309")

    desc = bloc.get("description", "").strip()
    if desc:
        q = doc.add_paragraph()
        q.paragraph_format.left_indent = Cm(0.5)
        q.add_run(desc).italic = True
        fond_gris(q, "FEF3C7")

    cotes = [c.get("valeur", "") for c in bloc.get("cotes", []) if c.get("valeur")]
    if cotes:
        q = doc.add_paragraph()
        q.paragraph_format.left_indent = Cm(0.5)
        r = q.add_run("Cotes lues : " + " ; ".join(cotes))
        r.font.size = Pt(9)
        r.font.color.rgb = RGBColor(0x59, 0x59, 0x59)
        fond_gris(q, "FEF3C7")
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def main():
    fichiers = sorted(glob.glob(f"{DOSSIER}/*.json"))
    if not fichiers:
        sys.exit(f"Aucun JSON dans {DOSSIER}/")

    doc = Document()
    style_document(doc)

    page_de_garde(doc)

    points_a_verifier = []
    nb_schemas = 0
    nb_dessines = 0

    for chemin in fichiers:
        page = int(re.search(r"(\d+)\.json$", chemin).group(1))
        with open(chemin, encoding="utf-8") as f:
            data = json.load(f)

        rang = 0
        for bloc in data["contenu"]:
            genre = bloc["type"]
            if genre == "titre":
                texte = bloc["texte"].strip()
                if not texte or est_bruit(texte):
                    continue
                h = doc.add_heading("", level=niveau_titre(texte))
                ecrire_texte(h, texte, SURLIGNAGES.get((page, "titre")))
            elif genre == "paragraphe":
                texte = bloc["texte"].strip()
                if not texte or est_bruit(texte):
                    continue
                for ligne in texte.split("\n"):
                    if ligne.strip():
                        q = doc.add_paragraph()
                        ecrire_texte(q, ligne.strip(), SURLIGNAGES.get((page, "paragraphe")))
            elif genre == "calcul":
                ajouter_calcul(doc, bloc["lignes"])
            elif genre == "schema":
                ajouter_schema(doc, bloc, page, rang)
                if (page, rang) in DESSINS:
                    nb_dessines += 1
                rang += 1
                nb_schemas += 1

        for alerte in data.get("alertes", []):
            points_a_verifier.append((page, alerte))

    doc.add_page_break()
    doc.add_heading("Points à confirmer avec le professeur", level=1)
    doc.add_paragraph("À supprimer une fois la revue finale faite. Les autres remarques de la transcription "
                      "(dates en marge, numéros de page, ratures, fautes d'accord) ont été traitées dans le texte.")
    for page, point in POINTS_A_CONFIRMER:
        doc.add_paragraph(f"Page {page} : {point}", style="List Bullet")

    doc.save(SORTIE)
    print(f"{SORTIE} créé : {len(fichiers)} pages, {nb_schemas} schémas ({nb_dessines} redessinés), "
          f"{len(points_a_verifier)} points signalés.")


if __name__ == "__main__":
    main()
