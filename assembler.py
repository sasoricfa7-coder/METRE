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

DOSSIER = "resultats"
SORTIE = "cours_metre.docx"

BRUIT = re.compile(r"^\s*(\d{1,2}\s*/\s*\d{1,2}\s*/\s*\d{2,4}|\d{1,3})\s*$")


def est_bruit(texte):
    return bool(BRUIT.match(texte))


def style_document(doc):
    section = doc.sections[0]
    section.left_margin = section.right_margin = Cm(2.2)
    section.top_margin = section.bottom_margin = Cm(2)
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(11)
    normal.paragraph_format.space_after = Pt(6)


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


def ajouter_calcul(doc, lignes):
    for ligne in lignes:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.left_indent = Cm(0.5)
        run = p.add_run(ligne)
        run.font.name = "Consolas"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "Consolas")
        run.font.size = Pt(10.5)
        fond_gris(p)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def ajouter_schema(doc, bloc, page):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.5)
    p.paragraph_format.right_indent = Cm(0.5)
    r = p.add_run(f"[Schéma à redessiner : voir page {page} du cahier]")
    r.bold = True
    r.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)
    fond_gris(p, "EAF1FB")
    bordure(p, "1F4E79")

    desc = bloc.get("description", "").strip()
    if desc:
        q = doc.add_paragraph()
        q.paragraph_format.left_indent = Cm(0.5)
        q.add_run(desc).italic = True
        fond_gris(q, "EAF1FB")

    cotes = [c.get("valeur", "") for c in bloc.get("cotes", []) if c.get("valeur")]
    if cotes:
        q = doc.add_paragraph()
        q.paragraph_format.left_indent = Cm(0.5)
        r = q.add_run("Cotes lues : " + " ; ".join(cotes))
        r.font.size = Pt(9)
        r.font.color.rgb = RGBColor(0x59, 0x59, 0x59)
        fond_gris(q, "EAF1FB")
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def main():
    fichiers = sorted(glob.glob(f"{DOSSIER}/*.json"))
    if not fichiers:
        sys.exit(f"Aucun JSON dans {DOSSIER}/")

    doc = Document()
    style_document(doc)

    titre = doc.add_paragraph()
    titre.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = titre.add_run("Cours de Métré BEP")
    r.bold = True
    r.font.size = Pt(24)
    sous = doc.add_paragraph()
    sous.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sous.add_run("Version transcrite et corrigée du cahier").italic = True

    points_a_verifier = []
    nb_schemas = 0

    for chemin in fichiers:
        page = int(re.search(r"(\d+)\.json$", chemin).group(1))
        with open(chemin, encoding="utf-8") as f:
            data = json.load(f)

        for bloc in data["contenu"]:
            genre = bloc["type"]
            if genre == "titre":
                texte = bloc["texte"].strip()
                if not texte or est_bruit(texte):
                    continue
                doc.add_heading(texte, level=niveau_titre(texte))
            elif genre == "paragraphe":
                texte = bloc["texte"].strip()
                if not texte or est_bruit(texte):
                    continue
                for ligne in texte.split("\n"):
                    if ligne.strip():
                        doc.add_paragraph(ligne.strip())
            elif genre == "calcul":
                ajouter_calcul(doc, bloc["lignes"])
            elif genre == "schema":
                ajouter_schema(doc, bloc, page)
                nb_schemas += 1

        for alerte in data.get("alertes", []):
            points_a_verifier.append((page, alerte))

    if points_a_verifier:
        doc.add_page_break()
        doc.add_heading("Annexe : points signalés pendant la transcription", level=1)
        doc.add_paragraph("À supprimer avant la version finale.")
        for page, alerte in points_a_verifier:
            doc.add_paragraph(f"Page {page} : {alerte}", style="List Bullet")

    doc.save(SORTIE)
    print(f"{SORTIE} créé : {len(fichiers)} pages, {nb_schemas} schémas à redessiner, "
          f"{len(points_a_verifier)} points signalés.")


if __name__ == "__main__":
    main()
