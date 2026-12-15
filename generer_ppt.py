"""
Génération du PowerPoint Individual Training Plan.

Le design est chargé depuis :
static/modele/modele_plan_individuel.pptx

Structure :
1. Personal Information
2. Professional Information
3. Training Overview
4. All Trainings
5. Expertise & Development
"""

import copy
from io import BytesIO
from pathlib import Path

from lxml.etree import QName

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt


# =====================================
# CONFIGURATION
# =====================================

DOSSIER = Path(__file__).parent

MODELE = (
    DOSSIER
    / "static"
    / "modele"
    / "modele_plan_individuel.pptx"
)

LIGNES_PAR_PAGE = 6

LARGEUR_PISTE = 6.2
LARGEUR_PISTE_COMPLETION = 12.13


# =====================================
# COULEURS CAPGEMINI
# =====================================

NAVY = RGBColor.from_string("0B1F3A")
BLUE = RGBColor.from_string("0070AD")
SKY = RGBColor.from_string("7FC8F8")

INK = RGBColor.from_string("1F2A37")
MUTED = RGBColor.from_string("5B6B7C")

TINT = RGBColor.from_string("EEF5FA")
LINE = RGBColor.from_string("C9DCEA")

WHITE = RGBColor.from_string("FFFFFF")
GREEN = RGBColor.from_string("2E7D4F")
AMBER = RGBColor.from_string("B45F06")


# =====================================
# UTILITAIRES
# =====================================

def nombre(valeur):

    try:
        return float(
            str(valeur).replace(",", ".")
        )

    except (TypeError, ValueError):
        return None


def aclh_texte(valeur):

    n = nombre(valeur)

    return f"{n:.1f}" if n is not None else "-"


def trouver(slide, nom):

    for forme in slide.shapes:

        if forme.name == nom:
            return forme

    raise KeyError(
        f"Élément '{nom}' absent du modèle PowerPoint"
    )


def definir(slide, nom, valeur, couleur=None):

    """
    Remplace le texte d'un élément nommé
    en conservant sa mise en forme.
    """

    forme = trouver(slide, nom)

    p = forme.text_frame.paragraphs[0]

    if p.runs:

        r = p.runs[0]

        r.text = str(valeur)

        for extra in p.runs[1:]:
            extra._r.getparent().remove(extra._r)

    else:

        r = p.add_run()
        r.text = str(valeur)

    if couleur is not None:
        r.font.color.rgb = couleur

    return forme


def largeur(slide, nom, pouces):

    trouver(slide, nom).width = Inches(
        max(0.0, pouces)
    )


# =====================================
# CELLULES DES TABLEAUX
# =====================================

def ecrire_cellule(
    cell,
    valeur,
    fond=None,
    gras=False,
    couleur=INK,
    souligne=False,
    lien=None
):

    cell.text_frame.clear()

    cell.text_frame.word_wrap = True

    p = cell.text_frame.paragraphs[0]

    r = p.add_run()

    r.text = str(valeur)

    f = r.font

    f.size = Pt(12)
    f.bold = gras
    f.name = "Arial"
    f.color.rgb = couleur
    f.underline = souligne

    if lien:
        r.hyperlink.address = lien

    if fond is not None:

        cell.fill.solid()
        cell.fill.fore_color.rgb = fond

    cell.vertical_anchor = MSO_ANCHOR.MIDDLE

    cell.margin_left = Inches(0.1)
    cell.margin_right = Inches(0.1)


# =====================================
# DUPLICATION DES SLIDES
# =====================================

def dupliquer_slide(prs, source):

    """
    Duplique une slide avec ses formes,
    tableaux, images et relations.
    """

    nouvelle = prs.slides.add_slide(
        source.slide_layout
    )

    for forme in list(nouvelle.shapes):

        forme._element.getparent().remove(
            forme._element
        )

    for el in list(source.shapes._spTree):

        if QName(el).localname not in (
            "sp",
            "graphicFrame",
            "pic",
            "grpSp",
            "cxnSp"
        ):
            continue

        copie = copy.deepcopy(el)

        for noeud in copie.iter():

            for attribut in (
                qn("r:id"),
                qn("r:embed")
            ):

                rid = noeud.get(attribut)

                if rid is None:
                    continue

                rel = source.part.rels[rid]

                if rel.is_external:

                    nouveau = nouvelle.part.relate_to(
                        rel.target_ref,
                        rel.reltype,
                        is_external=True
                    )

                else:

                    nouveau = nouvelle.part.relate_to(
                        rel.target_part,
                        rel.reltype
                    )

                noeud.set(attribut, nouveau)

        nouvelle.shapes._spTree.append(copie)

    return nouvelle


# =====================================
# ORDRE DES SLIDES
# =====================================

def reordonner(prs, ordre):

    lst = prs.slides._sldIdLst

    elements = list(lst)

    par_id = {
        s.slide_id: el
        for s, el in zip(prs.slides, elements)
    }

    ids_ordre = [
        s.slide_id
        for s in ordre
    ]

    for el in elements:
        lst.remove(el)

    for sid in ids_ordre:
        lst.append(par_id[sid])


# =====================================
# FORMATION : DONNÉES DU TABLEAU
# =====================================

def ligne_formation(f, index):

    statut = str(
        f.get("Status") or "NA"
    ).strip()

    statut_maj = statut.upper()

    return {

        "valeurs": [
            f.get("Training") or "-",
            f.get("Target") or "-",
            str(f.get("Duration") or "-"),
            statut
        ],

        "statut_couleur": (
            GREEN
            if statut_maj == "DONE"
            else AMBER
            if statut_maj == "ASSIGNED"
            else MUTED
        ),

        "fond": (
            TINT if index % 2 == 0 else WHITE
        )
    }


# =====================================
# REMPLIR TABLEAU
# =====================================

def remplir_tableau(gf, lignes):

    tbl = gf.table._tbl

    # Le modèle contient :
    # 1 ligne d'en-tête
    # 1 ligne modèle

    modele_tr = tbl.tr_lst[1]

    # Supprimer la ligne modèle
    tbl.remove(modele_tr)

    # Ajouter les formations
    for ligne in lignes:

        nouvelle_ligne = copy.deepcopy(
            modele_tr
        )

        tbl.append(nouvelle_ligne)

    # Remplir les cellules
    for ligne, row in zip(
        lignes,
        list(gf.table.rows)[1:]
    ):

        styles = [

            dict(
                gras=True,
                couleur=INK
            ),

            dict(
                couleur=MUTED
            ),

            dict(
                couleur=INK
            ),

            dict(
                gras=True,
                couleur=ligne["statut_couleur"]
            )
        ]

        for cell, valeur, style in zip(
            row.cells,
            ligne["valeurs"],
            styles
        ):

            ecrire_cellule(
                cell,
                valeur,
                fond=ligne["fond"],
                **style
            )


# =====================================
# PLUSIEURS SLIDES SI NÉCESSAIRE
# =====================================

def remplir_pages(
    prs,
    modele,
    formations,
    titre
):

    morceaux = [

        formations[i:i + LIGNES_PAR_PAGE]

        for i in range(
            0,
            len(formations),
            LIGNES_PAR_PAGE
        )

    ] or [[]]

    # Dupliquer les slides avant de remplir
    slides = [modele] + [

        dupliquer_slide(prs, modele)

        for _ in morceaux[1:]

    ]

    for numero, (slide, morceau) in enumerate(
        zip(slides, morceaux),
        start=1
    ):

        titre_slide = (
            titre
            if numero == 1
            else f"{titre} (suite)"
        )

        definir(
            slide,
            "titre",
            titre_slide
        )

        lignes = [

            ligne_formation(f, i)

            for i, f in enumerate(morceau)

        ]

        remplir_tableau(
            trouver(slide, "tableau"),
            lignes
        )

    return slides


# =====================================
# GÉNÉRATION POWERPOINT
# =====================================

def generer_ppt(employe: dict) -> BytesIO:

    if not MODELE.exists():

        raise FileNotFoundError(
            f"Modèle PowerPoint introuvable : {MODELE}"
        )

    prs = Presentation(MODELE)

    if len(prs.slides) != 5:

        raise ValueError(
            "Le modèle PowerPoint doit contenir "
            "exactement 5 slides."
        )

    s_cover, s_pro, s_all, s_exp, s_over = list(
        prs.slides
    )

    ggid = str(
        employe.get("ggid") or ""
    ).strip()

    formations = employe.get(
        "formations",
        []
    )

    # =====================================
    # 1. REGROUPER LES FORMATIONS
    # =====================================

    all_trainings = []
    expertise = []

    for f in formations:

        dimension = str(
            f.get("Skills Dimension") or ""
        ).strip().lower()

        if dimension == "expertise & development":

            expertise.append(f)

        else:

            all_trainings.append(f)

    # =====================================
    # 2. STATISTIQUES
    # =====================================

    done = sum(
        1
        for f in formations
        if str(
            f.get("Status") or ""
        ).strip().upper() == "DONE"
    )

    assigned = sum(
        1
        for f in formations
        if str(
            f.get("Status") or ""
        ).strip().upper() == "ASSIGNED"
    )

    # Total = Done + Assigned
    # NA est exclu des statistiques

    total = done + assigned

    pct = round(
        done * 100 / total
    ) if total > 0 else 0

    # =====================================
    # 3. ACLH
    # =====================================

    aclh_cible = nombre(
        employe.get("aclh_target_export")
    )

    aclh_reel = nombre(
        employe.get("aclh_actual")
    )

    aclh_pct = None

    if (
        aclh_cible is not None
        and aclh_reel is not None
        and aclh_cible > 0
    ):

        aclh_pct = round(
            aclh_reel / aclh_cible * 100,
            1
        )

    # =====================================
    # 4. PERSONAL INFORMATION
    # =====================================

    prenom = str(
        employe.get("first_name") or ""
    )

    nom = str(
        employe.get("last_name") or ""
    )

    definir(
        s_cover,
        "nom_complet",
        f"{prenom} {nom}"
    )

    definir(
        s_cover,
        "grade",
        f"Grade {employe.get('grade') or '-'}"
    )

    definir(
        s_cover,
        "prenom",
        prenom
    )

    definir(
        s_cover,
        "nom",
        nom
    )

    definir(
        s_cover,
        "ggid",
        ggid
    )

    definir(
        s_cover,
        "email",
        employe.get("email") or "-"
    )

    # =====================================
    # 5. PROFESSIONAL INFORMATION
    # =====================================

    definir(
        s_pro,
        "poste",
        employe.get("job_title") or "-"
    )

    definir(
        s_pro,
        "practice",
        employe.get("practice") or "-"
    )

    definir(
        s_pro,
        "aclh_cible",
        aclh_texte(
            employe.get("aclh_target_export")
        )
    )

    definir(
        s_pro,
        "aclh_reel",
        aclh_texte(
            employe.get("aclh_actual")
        )
    )

    definir(
        s_pro,
        "aclh_progression",
        (
            f"{aclh_pct}% of ACLH target"
            if aclh_pct is not None
            else "-"
        )
    )

    # Barres ACLH

    if (
        aclh_cible is not None
        and aclh_reel is not None
        and max(aclh_cible, aclh_reel) > 0
    ):

        echelle = max(
            aclh_cible,
            aclh_reel
        )

        largeur(
            s_pro,
            "barre_cible",
            LARGEUR_PISTE
            * max(0, aclh_cible)
            / echelle
        )

        largeur(
            s_pro,
            "barre_reel",
            LARGEUR_PISTE
            * max(0, aclh_reel)
            / echelle
        )

    else:

        largeur(
            s_pro,
            "barre_cible",
            0
        )

        largeur(
            s_pro,
            "barre_reel",
            0
        )

    # =====================================
    # 6. ALL TRAININGS
    # =====================================

    slides_all = remplir_pages(
        prs,
        s_all,
        all_trainings,
        "All Trainings"
    )

    # =====================================
    # 7. EXPERTISE & DEVELOPMENT
    # =====================================

    slides_expertise = remplir_pages(
        prs,
        s_exp,
        expertise,
        "Expertise & Development"
    )

    # =====================================
    # 8. TRAINING OVERVIEW
    # =====================================

    definir(
        s_over,
        "total",
        total
    )

    definir(
        s_over,
        "termine",
        done
    )

    definir(
        s_over,
        "assigne",
        assigned
    )

    definir(
        s_over,
        "pct_terminee",
        f"{pct}%"
    )

    definir(
        s_over,
        "pct_aclh",
        (
            f"{aclh_pct}%"
            if aclh_pct is not None
            else "-"
        )
    )

    largeur(
        s_over,
        "barre_completion",
        LARGEUR_PISTE_COMPLETION
        * min(max(pct, 0), 100)
        / 100
    )

    definir(
        s_over,
        "legende_completion",
        f"{done} of {total} trainings completed"
    )

    # =====================================
    # 9. ORDRE DES SLIDES
    # =====================================

    ordre = [
        s_cover,
        s_pro,
        s_over,
        *slides_all,
        *slides_expertise
    ]

    reordonner(
        prs,
        ordre
    )

    # =====================================
    # 10. NUMÉROTATION
    # =====================================

    for numero, slide in enumerate(
        ordre,
        start=1
    ):

        definir(
            slide,
            "pied",
            f"Individual Training Plan · GGID {ggid}"
        )

        definir(
            slide,
            "numero_page",
            str(numero)
        )

    # =====================================
    # 11. EXPORT POWERPOINT
    # =====================================

    sortie = BytesIO()

    prs.save(sortie)

    sortie.seek(0)

    return sortie