from pathlib import Path
from openpyxl import load_workbook
from collections import Counter
from functools import lru_cache

SHAREPOINT_FOLDER = Path(
    r"C:\Users\taelgair\Capgemini\Individual Training Plan - Individual training plan"
)

FICHIER_MAPPING = (
    SHAREPOINT_FOLDER / "Mapping Effectif Total CAP.xlsx"
)

FEUILLE_MAPPING = "Effectif Total"

@lru_cache(maxsize=2)
def charger_mapping_cache(modification):

    wb = load_workbook(
        FICHIER_MAPPING,
        data_only=True,
        read_only=True
    )

    try:
        ws = wb[FEUILLE_MAPPING]

        mapping = {}

        for row in ws.iter_rows(
            min_row=2,
            values_only=True
        ):

            manager_email = str(
                row[7] or ""
            ).strip().lower()

            if not manager_email:
                continue

            consultant = {
                "ggid": row[0],
                "email": row[1],
                "grade": row[2],
                "name": row[4],
                "job_title": row[5],
                "people_manager": row[6],
                "department": row[8]
            }

            mapping.setdefault(
                manager_email, []
            ).append(consultant)

        return mapping

    finally:
        wb.close()


def chercher_consultants_manager(email_manager):

    email_manager = str(
        email_manager
    ).strip().lower()

    if not FICHIER_MAPPING.exists():
        print(
            "Fichier Mapping introuvable :",
            FICHIER_MAPPING
        )
        return []

    modification = FICHIER_MAPPING.stat().st_mtime_ns

    mapping = charger_mapping_cache(modification)

    return mapping.get(email_manager, [])


def est_people_manager(email):

    email = str(email).strip().lower()

    if not email:
        return False

    consultants = chercher_consultants_manager(email)

    return len(consultants) > 0


def chercher_dans_training_plan(consultants):

    fichier_plan = (
        SHAREPOINT_FOLDER / "Individual Training Plan.xlsm"
    )

    if not fichier_plan.exists():
        print("Fichier Individual Training Plan introuvable")
        return []

    wb = load_workbook(
        fichier_plan,
        data_only=True,
        read_only=True
    )

    resultats = []

    try:
        ws = wb["Data Base 1"]

        ligne_entete = None
        col_email = None

        for numero, row in enumerate(
            ws.iter_rows(values_only=True),
            start=1
        ):
            for index, valeur in enumerate(row):
                if str(valeur or "").strip().lower() == "email":
                    ligne_entete = numero
                    col_email = index
                    break

            if ligne_entete is not None:
                break

        if ligne_entete is None:
            print("Colonne Email introuvable")
            return []

        entetes = [
            str(cell.value or "").strip()
            for cell in ws[ligne_entete]
        ]

        emails_consultants = {
            str(c["email"]).strip().lower(): c
            for c in consultants
            if c.get("email")
        }

        for row in ws.iter_rows(
            min_row=ligne_entete + 1,
            values_only=True
        ):

            email = str(
                row[col_email] or ""
            ).strip().lower()

            if email not in emails_consultants:
                continue

            consultant_mapping = emails_consultants[email]

            colonnes_exclues = {
                "ggid",
                "first name",
                "last name",
                "email",
                "job title",
                "practice",
                "skillset",
                "grade",
                "target aclh",
                "pm",
                "direction"
            }

            formations = []

            for index, entete in enumerate(entetes):

                if not entete:
                    continue

                if entete.strip().lower() in colonnes_exclues:
                    continue

                statut = str(
                    row[index]
                    if index < len(row) and row[index] is not None
                    else "NA"
                ).strip().upper()

                if statut in {"DONE", "ASSIGNED"}:

                    formations.append({
                        "training": entete,
                        "status": statut
                    })

            compte = Counter(
                f["status"]
                for f in formations
            )

            done = compte["DONE"]
            assigned = compte["ASSIGNED"]

            total = done + assigned

            progression = (
                round(done / total * 100, 1)
                if total > 0
                else 0
            )

            resultats.append({
                "name": consultant_mapping["name"],
                "email": email,
                "ggid": consultant_mapping["ggid"],
                "job_title": consultant_mapping["job_title"],
                "total": total,
                "done": done,
                "assigned": assigned,
                "progression": progression,
                "formations": formations
            })

        return resultats

    finally:
        wb.close()

def afficher_resultats(resultats):

    print("\n========== INDIVIDUAL TRAINING PLAN ==========")

    if not resultats:
        print("Aucun consultant trouvé dans Individual Training Plan.")
        return

    for i, consultant in enumerate(resultats, start=1):

        print(f"\n{'=' * 70}")

        print(f"CONSULTANT {i}")

        print(f"Name : {consultant['name']}")
        print(f"GGID : {consultant['ggid']}")
        print(f"Email : {consultant['email']}")
        print(f"Job Title : {consultant['job_title']}")

        print("\nTRAINING STATISTICS")

        print(f"Total Trainings : {consultant['total']}")
        print(f"Done : {consultant['done']}")
        print(f"Assigned : {consultant['assigned']}")
        print(f"Overall Progress : {consultant['progression']}%")

        print("\nTRAININGS")

        for formation in consultant["formations"]:

            print(
                f" - {formation['training']} "
                f"| {formation['status']}"
            )

    print(f"\n{'=' * 70}")
    print(f"Total consultants trouvés : {len(resultats)}")


if __name__ == "__main__":

    email_manager = input(
        "\nEntrer l'email du People Manager : "
    ).strip().lower()

    consultants = chercher_consultants_manager(email_manager)

    print("\n========== PEOPLE MANAGER ==========")
    print("Email :", email_manager)
    print("Consultants rattachés :", len(consultants))

    if consultants:

        resultats = chercher_dans_training_plan(consultants)

        afficher_resultats(resultats)

        emails_trouves = {
            c["email"].lower()
            for c in resultats
        }

        absents = [
            c for c in consultants
            if str(c.get("email") or "").strip().lower()
            not in emails_trouves
        ]

        if absents:

            print("\nCONSULTANTS ABSENTS DU TRAINING PLAN")

            for consultant in absents:

                print(
                    consultant["name"],
                    "|",
                    consultant["email"]
                )

    else:

        print("Aucun consultant rattaché à cet email.")

