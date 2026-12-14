import re
import sys
import unicodedata

from flask import Flask, render_template, request
from flask import jsonify

from datetime import datetime
from pathlib import Path
from openpyxl import load_workbook

app = Flask(__name__)

SHAREPOINT_FOLDER = Path(
    r"C:\Users\taelgair\OneDrive - Capgemini\Matrices des Compétences - PWT - Plan Individuel de Formation"
)

FICHIER = SHAREPOINT_FOLDER / "Individual Training Plan V2.xlsm"
FICHIER_DURATION = SHAREPOINT_FOLDER / "Training Duration.xlsx"
FICHIER_ACLH = SHAREPOINT_FOLDER / "Extract ACLH Indiv.xlsx"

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

    if request.method == "POST":

        email = request.form["email"].strip().lower()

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

            total = len(employee["formations"])

            done = sum(
                1
                for f in employee["formations"]
                if f["Status"].capitalize() == "Done"
            )

            assigned = sum(
                1
                for f in employee["formations"]
                if f["Status"].capitalize() == "Assigned"
            )

            na = sum(
                1
                for f in employee["formations"]
                if f["Status"].capitalize() == "NA"
            )

    return render_template(
        "index.html",
        employee=employee,
        total=total,
        done=done,
        assigned=assigned,
        na=na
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

TRAINING_INFO = charger_durations()
ACLH_INFO = charger_aclh()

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

    return "-"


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
                    else "NA"
                )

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
                    "Skills Dimension": get_skills_dimension(
                        training_name
                    ),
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

            # AJOUT DU COLLABORATEUR UNE SEULE FOIS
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

    # 1. Status = NA
    if status == "NA":
        return "NA"

    # 2. Be Certified
    certification = {
        "CONNECTED MANAGER",
        "EMERGING LEADER",
        "ARCHITECTS CERTIFS.",
        "EM CERTIFS."
    }

    if training_upper in certification:
        return f"Be Certified {training}"

    # 3. Mandatory trainings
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

    # 4. Toutes les autres formations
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


if __name__ == "__main__":
    app.run(
        host="0.0.0.0",
        port=5000,
        debug=True
    )