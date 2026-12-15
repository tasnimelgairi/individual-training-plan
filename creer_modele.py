"""
ÉTAPE 1 — À lancer UNE seule fois :   python creer_modele.py
Crée modele_plan_individuel.pptx (design Capgemini) et les logos transparents.
Chaque élément variable reçoit un NOM ; generer_ppt.py remplit ces noms.
Pour modifier le design, ouvrez le modèle dans PowerPoint : les noms restent.
"""
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt
from generer_ppt import (
    AMBER,
    BLUE,
    GREEN,
    INK,
    LINE,
    MODELE,
    MUTED,
    NAVY,
    SKY,
    TINT,
    WHITE,
    ecrire_cellule,
    LARGEUR_PISTE,
    LARGEUR_PISTE_COMPLETION
)
DOSSIER = Path(__file__).parent
LOGO_SOURCE = DOSSIER / "static" / "logo" / "logo_capgemini.png"


def preparer_logos():
    """Rend le fond gris du logo transparent (version bleue et version blanche)."""
    img = Image.open(LOGO_SOURCE).convert("RGB")
    largeur, hauteur = img.size
    fond = img.getpixel((0, 0))
    px = img.load()
    bleu = Image.new("RGBA", img.size)
    blanc = Image.new("RGBA", img.size)
    pb, pw = bleu.load(), blanc.load()
    for y in range(hauteur):
        for x in range(largeur):
            r, g, b = px[x, y]
            ecart = max(abs(r - fond[0]), abs(g - fond[1]), abs(b - fond[2]))
            alpha = 0 if ecart < 14 else min(255, (ecart - 14) * 3)
            pb[x, y] = (r, g, b, alpha)
            pw[x, y] = (255, 255, 255, alpha)
    for image, nom in ((bleu, "logo_bleu.png"), (blanc, "logo_blanc.png")):
        cadre = image.split()[3].getbbox()
        image.crop(cadre).save(DOSSIER / nom)


def nommer(forme, nom):
    if nom:
        forme._element.find(".//" + qn("p:cNvPr")).set("name", nom)
    return forme


def texte(s, nom, x, y, w, h, contenu, taille, gras=False, couleur=INK, align=None):
    zone = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = zone.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    if align:
        p.alignment = align
    r = p.add_run()
    r.text = contenu
    r.font.size = Pt(taille)
    r.font.bold = gras
    r.font.color.rgb = couleur
    r.font.name = "Arial"
    return nommer(zone, nom)


def bloc(s, x, y, w, h, fond, arrondi=True, contour=None, nom=None):
    geo = MSO_SHAPE.ROUNDED_RECTANGLE if arrondi else MSO_SHAPE.RECTANGLE
    forme = s.shapes.add_shape(geo, Inches(x), Inches(y), Inches(w), Inches(h))
    if arrondi:
        forme.adjustments[0] = 0.08
    forme.fill.solid()
    forme.fill.fore_color.rgb = fond
    if contour is None:
        forme.line.fill.background()
    else:
        forme.line.color.rgb = contour
        forme.line.width = Pt(0.75)
    forme.shadow.inherit = False
    return nommer(forme, nom)


def pastille(s, x, y, w, libelle, fond, nom):
    forme = bloc(s, x, y, w, 0.42, fond, nom=nom)
    tf = forme.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = libelle
    r.font.size = Pt(13)
    r.font.bold = True
    r.font.color.rgb = WHITE
    r.font.name = "Arial"


def champ(s, x, y, w, libelle, nom, valeur, taille=18, couleur=INK):
    texte(s, None, x, y, w, 0.25, libelle.upper(), 10, True, MUTED)
    texte(s, nom, x, y + 0.3, w, 0.5, valeur, taille, True, couleur)


def entete(s, titre, logo, couleur_titre):
    nommer(s.shapes.add_picture(str(DOSSIER / logo), Inches(0.6), Inches(0.45),
                                height=Inches(0.42)), "logo")
    texte(s, "titre", 0.6, 1.0, 12, 0.8, titre, 34, True, couleur_titre)


def pied(s, couleur):
    texte(s, "pied", 0.6, 6.85, 9, 0.3, "Individual Training Plan  ·  GGID 0000000", 10, False, couleur)
    texte(s, "numero_page", 12.0, 6.85, 0.73, 0.3, "1", 10, False, couleur, align=PP_ALIGN.RIGHT)


def tableau(s):

    colonnes = [4.2, 4.5, 1.6, 1.83]

    entetes = [
        "Training",
        "Target",
        "Duration",
        "Status"
    ]

    gf = s.shapes.add_table(
        2,
        4,
        Inches(0.6),
        Inches(2.0),
        Inches(sum(colonnes)),
        Inches(1.05)
    )

    nommer(gf, "tableau")

    tbl = gf.table
    tbl.horz_banding = False

    for i, w in enumerate(colonnes):
        tbl.columns[i].width = Inches(w)

    tbl.rows[0].height = Inches(0.5)
    tbl.rows[1].height = Inches(0.55)

    for i, libelle in enumerate(entetes):

        ecrire_cellule(
            tbl.cell(0, i),
            libelle,
            fond=NAVY,
            gras=True,
            couleur=WHITE
        )
    for i in range(4):

        ecrire_cellule(
            tbl.cell(1, i),
            "—",
            fond=TINT,
            couleur=MUTED
        )

def construire():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    vide = prs.slide_layouts[6]

    # 1. Informations personnelles (fond sombre)
    s = prs.slides.add_slide(vide)
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = NAVY
    nommer(s.shapes.add_picture(str(DOSSIER / "logo_blanc.png"), Inches(0.6), Inches(0.45),
                                height=Inches(0.42)), "logo")
    texte(s, "titre", 0.6, 1.0, 7, 0.8, "Personal Information", 34, True, WHITE)
    texte(s, "nom_complet", 0.6, 2.6, 7.2, 1.1, "Prénom NOM", 54, True, WHITE)
    pastille(s, 0.6, 4.8, 1.8, "Grade X", BLUE, "grade")
    bloc(s, 8.3, 1.9, 4.4, 4.4, WHITE)
    champ(s, 8.8, 2.2, 3.6, "First name", "prenom", "Prénom")
    champ(s, 8.8, 3.3, 3.6, "Last name", "nom", "NOM")
    champ(s, 8.8, 4.4, 3.6, "GGID", "ggid", "0000000")
    champ(s, 8.8, 5.5, 3.6, "Email", "email", "email@capgemini.com", 16, BLUE)
    pied(s, SKY)

    # 2. Informations professionnelles
    s = prs.slides.add_slide(vide)
    entete(s, "Professional Information", "logo_bleu.png", NAVY)
    bloc(s, 0.6, 2.0, 5.4, 4.3, TINT)
    champ(s, 1.0, 2.4, 4.6, "Job title", "poste", "Poste", 20)
    champ(s, 1.0, 3.9, 4.6, "Practice", "practice", "Practice", 20)
    texte(s, None, 6.5, 2.0, 6.2, 0.25, "ACLH PERFORMANCE", 10, True, MUTED)
    bloc(s, 6.5, 2.4, 2.9, 1.5, WHITE, contour=LINE)
    texte(s, None, 6.8, 2.6, 2.5, 0.25, "ACLH Target", 12, False, MUTED)
    texte(s, "aclh_cible", 6.8, 2.95, 2.5, 0.7, "—", 36, True, NAVY)
    bloc(s, 9.7, 2.4, 3.0, 1.5, BLUE)
    texte(s, None, 10.0, 2.6, 2.5, 0.25, "ACLH Actual", 12, False, WHITE)
    texte(s, "aclh_reel", 10.0, 2.95, 2.5, 0.7, "—", 36, True, WHITE)
    texte(s, None, 6.5, 4.3, 3, 0.25, "Target", 12, False, MUTED)
    bloc(s, 6.5, 4.65, LARGEUR_PISTE, 0.32, TINT, arrondi=False, nom="piste_cible")
    bloc(s, 6.5, 4.65, LARGEUR_PISTE, 0.32, NAVY, arrondi=False, nom="barre_cible")
    texte(s, None, 6.5, 5.1, 3, 0.25, "Actual", 12, False, MUTED)
    bloc(s, 6.5, 5.45, LARGEUR_PISTE, 0.32, TINT, arrondi=False, nom="piste_reel")
    bloc(s, 6.5, 5.45, LARGEUR_PISTE, 0.32, BLUE, arrondi=False, nom="barre_reel")
    texte(s, "aclh_progression", 6.5, 5.95, 6.2, 0.3, "—", 14, True, BLUE)
    pied(s, MUTED)

    # 3. All Trainings
    s = prs.slides.add_slide(vide)

    entete(
        s,
        "All Trainings",
        "logo_bleu.png",
        NAVY
    )

    tableau(s)
    pied(s, MUTED)


    # 4. Expertise & Development (tableau)
    s = prs.slides.add_slide(vide)
    entete(s, "Expertise & Development", "logo_bleu.png", NAVY)
    tableau(s)
    pied(s, MUTED)

    # 5. Training Overview
    s = prs.slides.add_slide(vide)
    entete(s, "Training Overview", "logo_bleu.png", NAVY)
    kpis = [("total", "Total trainings", NAVY), ("termine", "Completed", GREEN),
            ("assigne", "Assigned", AMBER), ("pct_terminee", "Overall completion", BLUE),
            ("pct_aclh", "ACLH progress", BLUE)]
    largeur_carte = (12.13 - 0.8) / 5
    for i, (nom, libelle, couleur) in enumerate(kpis):
        x = 0.6 + i * (largeur_carte + 0.2)
        bloc(s, x, 2.0, largeur_carte, 1.8, TINT if i >= 3 else WHITE, contour=LINE)
        texte(s, nom, x + 0.25, 2.3, largeur_carte - 0.5, 0.8, "0", 30, True, couleur)
        texte(s, None, x + 0.25, 3.2, largeur_carte - 0.5, 0.4, libelle, 13, False, MUTED)
    texte(s, None, 0.6, 4.5, 6, 0.35, "Completion progress", 16, True, INK)
    bloc(s, 0.6, 4.95, LARGEUR_PISTE_COMPLETION, 0.36, TINT, arrondi=False, nom="piste_completion")
    bloc(s, 0.6, 4.95, LARGEUR_PISTE_COMPLETION, 0.36, BLUE, arrondi=False, nom="barre_completion")
    texte(s, "legende_completion", 0.6, 5.45, 8, 0.3, "0 of 0 trainings completed", 13, False, MUTED)
    pied(s, MUTED)

    prs.save(MODELE)
    print("Modèle créé :", MODELE)


if __name__ == "__main__":
    preparer_logos()
    construire()
