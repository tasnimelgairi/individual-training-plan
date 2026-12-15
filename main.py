import re
import sys
import unicodedata
from generer_ppt import generer_ppt

from flask import Flask, render_template, request
from flask import jsonify
import shutil
from datetime import date
from datetime import datetime
from pathlib import Path
from openpyxl import load_workbook

from flask import send_file, abort
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from io import BytesIO

import tempfile
import pythoncom
import win32com.client

import hashlib
import json
import threading

app = Flask(__name__)

SHAREPOINT_FOLDER = Path(
    r"C:\Users\taelgair\Capgemini\Individual Training Plan - Individual training plan"
)

FICHIER = SHAREPOINT_FOLDER / "Individual Training Plan.xlsm"
FICHIER_DURATION = SHAREPOINT_FOLDER / "Training Duration.xlsx"
FICHIER_ACLH = SHAREPOINT_FOLDER / "Extract ACLH Indiv.xlsx"
FICHIER_EXPERTISE = SHAREPOINT_FOLDER / "Expertise & Development.xlsx"

DOSSIER_CACHE_PDF = Path(__file__).parent / "cache_pdf"

DOSSIER_CACHE_PDF.mkdir(
    parents=True,
    exist_ok=True
)

PDF_LOCK = threading.Lock()

EMAIL_RE = re.compile(r"^[^\s@]+@[^\s@]+\.[^\s@]+$")

FEUILLE_BASE = "Data Base 1"

NOM_COLONNE_EMAIL = "email"

@app.route("/", methods=["GET", "POST"])
def index():

    employee = None
    total = 0
    done = 0
    assigned = 0
    na = 0
    pct = 0
    aclh_pct = 0
    done_pct = 0
    mandatory_total = 0
    mandatory_done = 0

    if request.method == "POST":

        email = request.form["email"].strip().lower()

        TRAINING_INFO.update(
            charger_expertise_info()
        )

        enregistrements = charger(FICHIER)
        
        employee = next(
            (
                e
                for e in enregistrements
                if e["email"] == email
            ),
            None,
        )

        if employee:

            # 1. Nombre de formations Done
            done = sum(
                1
                for f in employee["formations"]
                if f["Status"].strip().upper() == "DONE"
            )

            # 2. Nombre de formations Assigned
            assigned = sum(
                1
                for f in employee["formations"]
                if f["Status"].strip().upper() == "ASSIGNED"
            )

            # 3. Nombre de formations NA
            na = sum(
                1
                for f in employee["formations"]
                if f["Status"].strip().upper() == "NA"
            )

            # 4. Total Trainings Items = Done + Assigned
            # Les formations NA sont exclues
            total = done + assigned

            # 5. Progression globale
            pct = pourcentage(done, total)

            # 6. Mandatory Training
            compliance_formations = [
                f for f in employee["formations"]
                if normaliser(f["Skills Dimension"])
                == normaliser("Personal Effectiveness - Compliance Trainings")
            ]
            mandatory_total = len(compliance_formations)
            mandatory_done = sum(
                1
                for f in compliance_formations
                if texte(f["Status"]).strip().upper() == "DONE"
            )
            done_pct = round(
                (mandatory_done / mandatory_total) * 100,
                1
            ) if mandatory_total > 0 else 0

            # 7. ACLH Progression
            aclh_actual = nombre(employee["aclh_actual"])
            aclh_target = nombre(employee["aclh_target_export"])

            if (
                aclh_actual is not None
                and aclh_target is not None
                and aclh_target > 0
            ):
                aclh_pct = round(
                    (aclh_actual / aclh_target) * 100,
                    1
                )
            else:
                aclh_pct = 0

    return render_template(
        "index.html",
        employee=employee,
        total=total,
        done=done,
        assigned=assigned,
        na=na,
        pct=pct,
        aclh_pct=aclh_pct,
        done_pct=done_pct,
        mandatory_total=mandatory_total,
        mandatory_done=mandatory_done
    )

def charger_durations():
    wb = load_workbook(FICHIER_DURATION, data_only=True)
    ws = wb.active

    training_info = {}

    for row in ws.iter_rows(min_row=2, values_only=True):

        training = texte(row[0]).strip()
        link = row[1]
        duration = row[2]

        if training:

            training_info[normaliser(training)] = {
                "duration": duration if duration else "-",
                "link": link if link else "NA"
            }

    wb.close()

    return training_info



def texte(valeur) -> str:
    """Convertit une valeur Excel en texte propre."""
    return str(valeur).strip() if valeur is not None else ""


def normaliser(valeur) -> str:
    """
    Normalise le texte pour comparer les noms des formations.

    Exemple :
    ' ETHICS@CAPGEMINI ' et 'ETHICS@CAPGEMINI'
    seront considérés comme identiques.
    """
    valeur = texte(valeur).lower()

    valeur = unicodedata.normalize("NFD", valeur)

    valeur = "".join(
        caractere
        for caractere in valeur
        if unicodedata.category(caractere) != "Mn"
    )

    valeur = re.sub(r"[^a-z0-9]+", " ", valeur)

    return " ".join(valeur.split())


def formater(valeur) -> str:
    """Formate les dates et les valeurs vides."""
    if valeur is None or texte(valeur) == "":
        return "NA"

    if isinstance(valeur, datetime):
        return valeur.strftime("%d/%m/%Y")

    return str(valeur)


def trouver_ligne_entete(feuille, nom_colonne: str):
    """Cherche la ligne contenant une colonne donnée."""
    colonne_recherchee = normaliser(nom_colonne)

    for numero_ligne, ligne in enumerate(
        feuille.iter_rows(values_only=True),
        start=1,
    ):
        for valeur in ligne:
            if normaliser(valeur) == colonne_recherchee:
                return numero_ligne

    return None


def est_na(statut) -> bool:
    """Indique si un statut correspond à NA."""
    statut_normalise = normaliser(statut)

    return statut_normalise in {
        "",
        "na",
        "n a",
        "non applicable",
        "not applicable",
    }

def charger_aclh():

    wb = load_workbook(
        FICHIER_ACLH,
        data_only=True
    )

    ws = wb.active

    aclh = {}

    for row in ws.iter_rows(
        min_row=2,
        values_only=True
    ):

        ggid = str(row[0]).strip() if row[0] else ""

        aclh_target = row[3]   # colonne D
        aclh_actual = row[4]   # colonne E

        if ggid:

            aclh[ggid] = {
                "target": aclh_target,
                "actual": aclh_actual
            }

    wb.close()

    return aclh



def get_skills_dimension(training):

    compliance = {
        "CYBERSECURITY MODULE",
        "DATA PROTECTION",
        "ETHICS@CAPGEMINI",
        "ANTI-CORRUPTION",
        "COMPETITION-LAW",
        "SOCIAL MEDIA CODE OF CONDUCT",
        "INTELLECTUAL PROPERTY",
        "SUSTAINABILITY GLOBE: AWARENESS MODULE"
    }

    sustainability = {
        "SUSTAINABILITY ERD ESSENTIALS",
        "SUSTAINABILITY FOR MANUFACTURING & OPERATIONS ENGINEERS",
        "SUSTAINABILITY FOR PRODUCTS & SYSTEMS ENGINEERS"
    }

    ai_augmented = {
        "GENAI BASICS",
        "GENAI GUIDELINES & ETHICS",
        "INTRODUCTION TO AUG. ENG",
        "GEN AI PORTFOLIO & OFFERS",
        "UNDERSTANDING AGENTIC AI"
    }

    eng_academy = {
        "INVEST 20% OF ACLH TARGET ON THE GENAI CAMPUS",
        "ENG ACADEMY PATHWAY 1",
        "ENG ACADEMY PATHWAY 2",
        "ENG ACADEMY PATHWAY 3"
    }

    leadership = {
        "CONNECTED MANAGER",
        "EMERGING LEADER",
        "LEADERSHIP CAMPUS - 1 PATHWAY IN LEADERSHIP CAMPUS",
        "LEADERSHIP CAMPUS - CLIENT VALUE CREATORS: 2 BEG. PATH.",
        "LEADERSHIP CAMPUS - CLIENT VALUE CREATORS: 2 PRACT. PATH."
    }

    intelligent_industry = {
        "INTELLIGENT INDUSTRY AWARENESS MODULE"
    }

    industry_campus = {
        "CERTIF L1",
        "CERTIF L2"
    }

    business_methods = {
        "ARCHITECTS CERTIFS.",
        "EM CERTIFS."
    }

    training = training.upper().strip()

    if training in compliance:
        return "Personal Effectiveness - Compliance Trainings"

    if training in sustainability:
        return "Personal Effectiveness - Sustainability"

    if training in ai_augmented:
        return "Technology - AI | Augmented Eng"

    if training in eng_academy:
        return "Technology - Eng Academy"

    if training in leadership:
        return "Leadership"

    if training in intelligent_industry:
        return "Industry - Intelligent Industry"

    if training in industry_campus:
        return "Industry - Industry Campus"

    if training in business_methods:
        return "Business & Methods"

    return SKILLS_INFO.get(normaliser(training), "-")
    

def charger(chemin: Path) -> list[dict]:

    if not chemin.exists():
        raise FileNotFoundError(
            f"Fichier introuvable : {chemin.resolve()}"
        )

    wb = load_workbook(
        chemin,
        data_only=True,
        read_only=True,
        keep_vba=True,
    )

    try:

        if FEUILLE_BASE not in wb.sheetnames:
            raise ValueError(
                f"La feuille '{FEUILLE_BASE}' est introuvable."
            )

        feuille = wb[FEUILLE_BASE]

        ligne_entete = trouver_ligne_entete(
            feuille,
            NOM_COLONNE_EMAIL,
        )

        if ligne_entete is None:
            raise ValueError(
                f"La colonne Email est introuvable "
                f"dans la feuille '{FEUILLE_BASE}'."
            )

        entetes = [
            texte(cellule.value)
            for cellule in feuille[ligne_entete]
        ]

        COLONNES_A_EXCLURE = {
            "GGID",
            "FIRST NAME",
            "LAST NAME",
            "EMAIL",
            "JOB TITLE",
            "PRACTICE",
            "SKILLSET",
            "GRADE",
            "TARGET ACLH",
            "PM",
            "DIRECTION",
        }

        col_email = next(
            (
                index
                for index, entete in enumerate(entetes)
                if normaliser(entete) == "email"
            ),
            None,
        )

        if col_email is None:
            raise ValueError(
                "Impossible de trouver la colonne Email."
            )

        enregistrements = []

        for ligne in feuille.iter_rows(
            min_row=ligne_entete + 1,
            values_only=True,
        ):

            email = texte(ligne[col_email]).lower()

            if not email:
                continue

            formations = []

            for index, entete in enumerate(entetes):

                if not entete:
                    continue

                if entete.upper().strip() in COLONNES_A_EXCLURE:
                    continue

                training_name = entete

                statut = (
                    ligne[index]
                    if index < len(ligne)
                    else None
                )

                skills_dimension = get_skills_dimension(training_name)

                if normaliser(skills_dimension) == normaliser("Expertise & Development"):

                    if not texte(statut):
                        continue

                info = TRAINING_INFO.get(
                    normaliser(training_name),
                    {
                        "duration": "-",
                        "link": "NA",
                    },
                )

                target = calculer_target(
                    training_name,
                    statut,
                )

                formations.append({
                    "Skills Dimension": skills_dimension,
                    "Training": training_name,
                    "Target": target,
                    "Link if Digital": info["link"],
                    "Duration": info["duration"],
                    "Status": (
                        texte(statut)
                        if texte(statut)
                        else "NA"
                    ),
                })

            ggid = str(ligne[0]).strip()

            aclh_info = ACLH_INFO.get(
                ggid,
                {
                    "target": "-",
                    "actual": "-"
                }
            )

            enregistrements.append({
                "feuille": feuille.title,
                "email": email,

                "ggid": ligne[0],
                "first_name": ligne[1],
                "last_name": ligne[2],
                "job_title": ligne[4],
                "practice": ligne[5],
                "grade": ligne[7],
                "target_aclh": ligne[8],

                "initiation_date": datetime.today().strftime("%d/%m/%Y"),
                "review_date": datetime.today().strftime("%d/%m/%Y"),

                "formations": formations,
                "aclh_target_export": aclh_info["target"],
                "aclh_actual": aclh_info["actual"],
            })

        return enregistrements

    finally:
        wb.close()


def calculer_target(training, status):

    status = texte(status).strip().upper()
    training_upper = training.upper().strip()

    if status == "NA":
        return "NA"

    certification = {
        "CONNECTED MANAGER",
        "EMERGING LEADER",
        "ARCHITECTS CERTIFS.",
        "EM CERTIFS."
    }

    if training_upper in certification:
        return f"Be Certified {training}"

    mandatory = {
        "CYBERSECURITY MODULE",
        "DATA PROTECTION",
        "ETHICS@CAPGEMINI",
        "ANTI-CORRUPTION",
        "COMPETITION-LAW",
        "SOCIAL MEDIA CODE OF CONDUCT",
        "INTELLECTUAL PROPERTY",
        "SUSTAINABILITY GLOBE: AWARENESS MODULE"
    }

    if status == "DONE" and training_upper in mandatory:
        return "Be compliant on mandatory trainings"

    return "Complete the assigned pathways"


def afficher(enreg: dict) -> None:

    print(f"\nFeuille : {enreg['feuille']}")
    print(f"Email   : {enreg['email']}")

    print("\n" + "=" * 120)

    for formation in enreg["formations"]:

        print(f"Training         : {formation['Training']}")
        print(f"Target           : {formation['Target']}")
        print(f"Link if Digital  : {formation['Link if Digital']}")
        print(f"Duration         : {formation['Duration']}")
        print(f"Status           : {formation['Status']}")
        print("-" * 120)


def main() -> None:
    print("=== Recherche de formation individuelle ===")
    print(f"Fichier : {FICHIER.resolve()}")

    try:
        enregistrements = charger(FICHIER)

    except FileNotFoundError as erreur:
        print(f"Erreur : {erreur}")
        return

    except PermissionError:
        print(
            "Erreur : fichier ouvert ailleurs. "
            "Fermez-le dans Excel puis relancez."
        )
        return

    except ValueError as erreur:
        print(f"Erreur dans le fichier Excel : {erreur}")
        return

    except Exception as erreur:
        print(f"Erreur inattendue : {erreur}")
        return

    print(
        f"{len(enregistrements)} enregistrement(s) chargé(s).\n"
    )

    try:
        while True:
            saisie = input(
                "Email (ou 'q' pour quitter) : "
            ).strip().lower()

            if saisie in {"q", "quit", "exit"}:
                break

            if not EMAIL_RE.match(saisie):
                print("Adresse email invalide.\n")
                continue

            trouves = [
                enregistrement
                for enregistrement in enregistrements
                if enregistrement["email"] == saisie
            ]

            if not trouves:
                print(
                    "Aucune donnée trouvée "
                    "pour cette adresse.\n"
                )
                continue

            for enregistrement in trouves:
                print(enregistrement.keys())
                afficher(enregistrement)

    except KeyboardInterrupt:
        print()

    print("Au revoir.")

@app.route("/add-item", methods=["POST"])
def add_item():
    from copy import copy
    from openpyxl.utils import get_column_letter

    data = request.get_json(silent=True) or request.form
    
    email = texte(data.get("email")).lower()
    training = texte(data.get("training"))
    skills_dimension = "Expertise & Development"
    duration = texte(data.get("duration"))
    link = texte(data.get("link"))
    status = texte(data.get("status", "Assigned")).upper()

    statuts = {
        "DONE": "Done",
        "ASSIGNED": "Assigned",
        "NA": "NA"
    }

    if status not in statuts:
        return jsonify(success=False, message="Statut invalide"), 400

    status = statuts[status]

    if not EMAIL_RE.fullmatch(email):
        return jsonify(success=False, message="Email invalide"), 400

    if not training or not skills_dimension:
        return jsonify(
            success=False,
            message="Training et Skills Dimension sont obligatoires"
        ), 400

    if not FICHIER.is_file() or not FICHIER_EXPERTISE.is_file():
        return jsonify(
            success=False,
            message="Un fichier Excel est introuvable"
        ), 404

    wb_plan = None
    wb_expertise = None

    try:
        # =====================================
        # 1. INDIVIDUAL TRAINING PLAN
        # =====================================

        wb_plan = load_workbook(FICHIER, keep_vba=True)
        ws = wb_plan[FEUILLE_BASE]

        ligne_entete = trouver_ligne_entete(ws, NOM_COLONNE_EMAIL)

        if ligne_entete is None:
            raise ValueError("Colonne Email introuvable")

        col_email = next(
            (
                col
                for col in range(1, ws.max_column + 1)
                if normaliser(ws.cell(ligne_entete, col).value) == "email"
            ),
            None
        )

        if col_email is None:
            raise ValueError("Colonne Email introuvable")

        ligne_consultant = next(
            (
                row
                for row in range(max(ligne_entete + 1, 3), ws.max_row + 1)
                if texte(ws.cell(row, col_email).value).lower() == email
            ),
            None
        )

        if ligne_consultant is None:
            return jsonify(
                success=False,
                message="Consultant introuvable"
            ), 404

        # =====================================
        # 2. CHERCHER OU CRÉER LA FORMATION
        # =====================================

        LIGNE_FORMATIONS = 2
        COLONNE_EXPERTISE = 42  # AP

        col_training = next(
            (
                col
                for col in range(1, ws.max_column + 1)
                if normaliser(ws.cell(2, col).value) == normaliser(training)
            ),
            None
        )

        if col_training is None:
            col_training = COLONNE_EXPERTISE

            while texte(ws.cell(2, col_training).value):
                col_training += 1

            cellule = ws.cell(2, col_training, training)
            modele = ws.cell(2, 41)  

            if modele.has_style:
                cellule._style = copy(modele._style)

            lettre = get_column_letter(col_training)
            ws.column_dimensions[lettre].width = 25

        ws.cell(ligne_consultant, col_training, status)

        wb_expertise = load_workbook(FICHIER_EXPERTISE)
        ws_exp = wb_expertise.active

        training_existe = any(
            normaliser(ws_exp.cell(row, 2).value) == normaliser(training)
            for row in range(2, ws_exp.max_row + 1)
        )

        if not training_existe:
            nouvelle_ligne = 2

            while any(
                texte(ws_exp.cell(nouvelle_ligne, col).value)
                for col in range(1, 5)
            ):
                nouvelle_ligne += 1

            valeurs = [
                skills_dimension,
                training,
                link,
                duration
            ]

            for col, valeur in enumerate(valeurs, start=1):
                ws_exp.cell(nouvelle_ligne, col, valeur)

        wb_expertise.save(FICHIER_EXPERTISE)
        wb_plan.save(FICHIER)
        print("========== VÉRIFICATION ==========", flush=True)
        print("Fichier modifié :", FICHIER.resolve(), flush=True)
        print("Existe :", FICHIER.exists(), flush=True)
        print("Dernière modification :", datetime.fromtimestamp(
            FICHIER.stat().st_mtime
        ), flush=True)

        wb_expertise.close()
        wb_expertise = None

        wb_plan.close()
        wb_plan = None

        verification = load_workbook(
            FICHIER,
            read_only=True,
            data_only=True
        )

        try:
            feuille = verification[FEUILLE_BASE]

            formation_ok = (
                normaliser(feuille.cell(2, col_training).value)
                == normaliser(training)
            )

            statut_ok = (
                texte(feuille.cell(ligne_consultant, col_training).value)
                == status
            )

            if not (formation_ok and statut_ok):
                raise ValueError("Échec de vérification Excel")

        finally:
            verification.close()

        TRAINING_INFO[normaliser(training)] = {
            "duration": duration or "-",
            "link": link or "NA"
        }
        SKILLS_INFO[normaliser(training)] = skills_dimension

        print(
            f"Formation enregistrée : {training} | "
            f"Colonne : {get_column_letter(col_training)} | "
            f"Statut : {status}",
            flush=True
        )

        return jsonify(
            success=True,
            message="Formation ajoutée avec succès",
            training=training,
            status=status,
            column=get_column_letter(col_training)
        )

    except PermissionError:
        return jsonify(
            success=False,
            message="Impossible de modifier les fichiers Excel. Fermez-les."
        ), 423

    except Exception:
        app.logger.exception("Erreur Add Item")

        return jsonify(
            success=False,
            message="Erreur lors de l'enregistrement"
        ), 500

    finally:
        if wb_plan is not None:
            wb_plan.close()

        if wb_expertise is not None:
            wb_expertise.close()


def charger_skills_dimension() -> dict:
    wb = load_workbook(FICHIER_EXPERTISE, data_only=True, read_only=True)
    ws = wb.active

    dimensions = {}

    for row in ws.iter_rows(min_row=2, values_only=True):
        dimension = texte(row[0]).strip()
        training = texte(row[1]).strip()

        if training and dimension:
            dimensions[normaliser(training)] = dimension

    wb.close()
    return dimensions




def charger_expertise_info():

    expertise_info = {}

    wb = load_workbook(
        FICHIER_EXPERTISE,
        data_only=True,
        read_only=True
    )

    try:
        ws = wb.active

        for row in ws.iter_rows(
            min_row=2,
            values_only=True
        ):

            # A : Skills Dimension
            # B : Training
            # C : Link
            # D : Duration

            training = texte(row[1])
            link = row[2]
            duration = row[3]

            if training:

                expertise_info[normaliser(training)] = {
                    "duration": (
                        duration
                        if duration is not None and duration != ""
                        else "-"
                    ),
                    "link": link if link else "NA"
                }

        return expertise_info

    finally:
        wb.close()

# Charger les formations standards
TRAINING_INFO = charger_durations()

# Charger les formations Expertise & Development
EXPERTISE_INFO = charger_expertise_info()

# Fusionner Duration et Link
TRAINING_INFO.update(EXPERTISE_INFO)

# Charger les données ACLH
ACLH_INFO = charger_aclh()

# Charger les Skills Dimensions
SKILLS_INFO = charger_skills_dimension()

def pourcentage(partie, total) -> int:
    """Renvoie partie / total en pourcentage arrondi, 0 si total est nul."""
    if not total:
        return 0
    return round(partie * 100 / total)


def nombre(valeur):
    """Convertit une valeur ACLH en nombre, ou None si ce n'est pas possible."""
    try:
        return float(str(valeur).replace(",", "."))
    except (TypeError, ValueError):
        return None


DOSSIER_HISTORIQUE = SHAREPOINT_FOLDER / "Historique Mensuel"

def sauvegarde_mensuelle():

    aujourd_hui = date.today()

    if aujourd_hui.day != 1:
        return

    mois = [
        "Janvier", "Fevrier", "Mars",
        "Avril", "Mai", "Juin",
        "Juillet", "Aout", "Septembre",
        "Octobre", "Novembre", "Decembre"
    ]

    nom_mois = mois[aujourd_hui.month - 1]

    nom_fichier = (
        f"Individual Training Plan_"
        f"{nom_mois}_{aujourd_hui.year}.xlsm"
    )

    destination = DOSSIER_HISTORIQUE / nom_fichier

    try:

        DOSSIER_HISTORIQUE.mkdir(
            parents=True,
            exist_ok=True
        )

        if destination.exists():
            return

        shutil.copy2(FICHIER, destination)

        print(
            f"Sauvegarde mensuelle créée : {nom_fichier}",
            flush=True
        )

    except Exception:
        app.logger.exception(
            "Erreur lors de la sauvegarde mensuelle"
        )

@app.route("/download-ppt")
def download_ppt():
    email = request.args.get("email", "").strip().lower()

    if not EMAIL_RE.fullmatch(email):
        abort(400)

    enregistrements = charger(FICHIER)
    employee = next((e for e in enregistrements if e["email"] == email), None)

    if employee is None:
        abort(404)

    fichier = generer_ppt(employee)
    return send_file(
        fichier,
        as_attachment=True,
        download_name=f"Individual_Training_Plan_{employee['ggid']}.pptx",
        mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation",
    )

def convertir_ppt_pdf(fichier_ppt):

    pythoncom.CoInitialize()

    powerpoint = None
    presentation = None

    try:
        with tempfile.TemporaryDirectory() as dossier:

            chemin_ppt = Path(dossier) / "training_plan.pptx"
            chemin_pdf = Path(dossier) / "training_plan.pdf"

            # Enregistrer le PPT temporairement
            chemin_ppt.write_bytes(fichier_ppt.getvalue())

            # Démarrer PowerPoint
            powerpoint = win32com.client.DispatchEx(
                "PowerPoint.Application"
            )

            # Ouvrir le PowerPoint
            presentation = powerpoint.Presentations.Open(
                str(chemin_ppt.resolve()),
                ReadOnly=True,
                Untitled=False,
                WithWindow=False
            )

            # Convertir en PDF
            # 32 = format PDF
            presentation.SaveAs(
                str(chemin_pdf.resolve()),
                32
            )

            # Vérifier le résultat
            if not chemin_pdf.exists():
                raise RuntimeError(
                    "Le fichier PDF n'a pas été généré."
                )

            return BytesIO(chemin_pdf.read_bytes())

    finally:

        try:
            if presentation is not None:
                presentation.Close()
        finally:
            try:
                if powerpoint is not None:
                    powerpoint.Quit()
            finally:
                pythoncom.CoUninitialize()
@app.route("/download-pdf")
def download_pdf():

    email = request.args.get("email", "").strip().lower()

    if not EMAIL_RE.fullmatch(email):
        abort(400)

    # Récupérer les données du consultant
    enregistrements = charger(FICHIER)

    employee = next(
        (
            e for e in enregistrements
            if e["email"] == email
        ),
        None
    )

    if employee is None:
        abort(404)

    # Générer le PowerPoint
    fichier_ppt = generer_ppt(employee)

    # Convertir en PDF
    fichier_pdf = convertir_ppt_pdf(fichier_ppt)

    # Télécharger le PDF
    return send_file(
        fichier_pdf,
        as_attachment=True,
        download_name=f"Individual_Training_Plan_{employee['ggid']}.pdf",
        mimetype="application/pdf"
    )

if __name__ == "__main__":
    sauvegarde_mensuelle()
    
    app.run(
        host="0.0.0.0",
        port=5000,
        debug=True
    )