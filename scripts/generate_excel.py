# -*- coding: utf-8 -*-
"""
Génération des 7 fichiers Excel de départ (données fictives avec bruit réaliste)
Projet ERP ENSIASD Taroudant — Étape 1
À exécuter depuis la racine du projet avec : python scripts\\generate_excel.py
Dépendances : pip install openpyxl
"""
import random
from datetime import datetime, timedelta
from pathlib import Path

from openpyxl import Workbook

random.seed(42)  # reproductibilité

OUTPUT_DIR = Path(__file__).resolve().parents[1] / "data_excel"

# ---------------------------------------------------------------------------
# Listes de noms marocains fictifs
# ---------------------------------------------------------------------------
PRENOMS = ["Yassine", "Salma", "Omar", "Khadija", "Mehdi", "Zineb", "Anas", "Fatima",
           "Hamza", "Sara", "Ayoub", "Imane", "Rachid", "Nisrine", "Khalid", "Meriem",
           "Adil", "Hiba", "Bilal", "Chaimae", "Soufiane", "Aya", "Reda", "Kawtar",
           "Youssef", "Rania", "Ismail", "Ikram", "Amine", "Meryem", "Hicham", "Dounia"]
NOMS = ["El Amrani", "Bennani", "Tazi", "Alaoui", "Chraibi", "Berrada", "El Fassi",
        "Idrissi", "Squalli", "Benjelloun", "Tahiri", "Zerouali", "Moussaoui",
        "Lahlou", "Guessous", "Sbai", "Ait Lahcen", "Belkadi", "Raji", "El Mansouri",
        "Bouziane", "Daoudi", "Sabri", "El Ghazi", "Amzil", "Ouazzani", "Lakhal"]

FILIERES = ["Génie Informatique", "Génie Civil"]
MODULES = {
    "Génie Informatique": ["Programmation Python", "Bases de données", "Réseaux",
                           "Systèmes d'exploitation", "Développement Web"],
    "Génie Civil": ["Résistance des matériaux", "Béton armé", "Topographie",
                    "Géotechnique", "Hydraulique"],
}


# ---------------------------------------------------------------------------
# BRUIT : fonctions d'altération réaliste
# ---------------------------------------------------------------------------
def fmt_date_bruitee(d):
    """Mélange 3 formats de dates incohérents."""
    r = random.random()
    if r < 0.4:
        return d.strftime("%d/%m/%Y")
    elif r < 0.75:
        return d.strftime("%Y-%m-%d")
    return d.strftime("%d %b %Y")


def phone_bruite(tel):
    """Mélange de formats de téléphone."""
    r = random.random()
    if r < 0.4:
        return tel
    if r < 0.7:
        return tel.replace(" ", "")
    return "+212 " + tel[1:]


def add_noise(rows, missing_cols, prob_missing=0.08, prob_dup=0.05):
    """Ajoute des valeurs manquantes et des doublons."""
    rows = [dict(row) for row in rows]
    if rows and missing_cols:
        missing_count = int(len(rows) * prob_missing + 0.5)
        missing_indices = random.Random(1).sample(range(len(rows)), missing_count)
        for col in missing_cols:
            for idx in missing_indices:
                rows[idx][col] = None
    if rows and prob_dup > 0:
        n_dup = max(1, int(len(rows) * prob_dup))
        duplicate_indices = random.Random(2).sample(range(len(rows)), n_dup)
        rows.extend(dict(rows[idx]) for idx in duplicate_indices)
    return rows


def write_excel(filename, rows):
    """Écrit une liste de lignes dans le dossier data_excel."""
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.append(list(rows[0]))
    for row in rows:
        worksheet.append([row.get(column) for column in rows[0]])
    workbook.save(OUTPUT_DIR / filename)
    workbook.close()


def missing_value_count(rows):
    return sum(value is None for row in rows for value in row.values())


# ---------------------------------------------------------------------------
# 1. Etudiants.xlsx
# ---------------------------------------------------------------------------
etu = []
for i in range(1, 36):  # 35 étudiants (au moins 30)
    filiere = random.choice(FILIERES)
    nom = random.choice(NOMS)
    prenom = random.choice(PRENOMS)
    etu.append({
        "ID": i,
        "Nom": nom,
        "Prénom": prenom,
        "CNE": f"{random.randint(10**9, 10**10 - 1)}",
        "Email": f"{prenom.lower()}.{nom.lower().replace(' ', '')}@etu.ensiasd.ma",
        "Téléphone": phone_bruite(f"0{random.choice(['6','7'])}{random.randint(10**7, 10**8 - 1)}"),
        "Filière": filiere,
        "Semestre": random.choice(["S1", "S2", "S3", "S4"]),
        "Date_naissance": fmt_date_bruitee(datetime(
            random.randint(2000, 2005), random.randint(1, 12), random.randint(1, 28)
        )),
    })
etudiants = add_noise(etu, ["Email", "Téléphone", "Date_naissance"])

# ---------------------------------------------------------------------------
# 2. Professeurs.xlsx
# ---------------------------------------------------------------------------
prof = []
for i in range(1, 9):  # 8 professeurs
    nom = random.choice(NOMS)
    prenom = random.choice(PRENOMS)
    filiere = FILIERES[(i - 1) % 2]
    ens = random.sample(MODULES[filiere], k=random.randint(1, 2))
    prof.append({
        "ID_Prof": f"P{i:03d}",
        "Nom": nom,
        "Prénom": prenom,
        "Email": f"{prenom.lower()}.{nom.lower().replace(' ', '')}@ensiasd.ma",
        "Téléphone": phone_bruite(
            f"0{random.choice(['6','7','5'])}{random.randint(10**7, 10**8 - 1)}"
        ),
        "Filière": filiere,
        "Modules_enseignés": "; ".join(ens),
    })
professeurs = add_noise(prof, ["Téléphone"], prob_dup=0.12)  # 1 doublon garanti

# ---------------------------------------------------------------------------
# 3. Modules.xlsx
# ---------------------------------------------------------------------------
mod = []
for filiere, modules in MODULES.items():
    for j, module in enumerate(modules, 1):
        mod.append({
            "Code_module": f"{filiere[:2].upper().replace('É','E')}{j}",
            "Intitulé": module,
            "Filière": filiere,
            "Semestre": random.choice(["S1", "S2"]),
            "Volume_horaire": random.choice([42, 56, 60, "TBD", "???"]),
            "Responsable": random.choice([
                f"{p['Nom']} {p['Prénom']}" for p in professeurs
            ]),
        })
modules = add_noise(mod, ["Volume_horaire"], prob_missing=0.1, prob_dup=0.08)

# ---------------------------------------------------------------------------
# 4. Horaires_enseignement.xlsx (emploi du temps des profs)
# ---------------------------------------------------------------------------
jours = ["Lundi", "Mardi", "Mercredi", "Jeudi", "Vendredi"]
creneaux = ["08:30-10:30", "10:45-12:45", "14:00-16:00", "16:15-18:15"]
hor = []
professeurs_uniques = []
ids_professeurs = set()
for professeur in professeurs:
    if professeur["ID_Prof"] not in ids_professeurs:
        ids_professeurs.add(professeur["ID_Prof"])
        professeurs_uniques.append(professeur)
for p in professeurs_uniques:
    for _ in range(random.randint(2, 4)):
        module = random.choice(MODULES[p["Filière"]])
        heure = random.choice(creneaux)
        if random.random() < 0.3:
            heure = heure.replace(":", "h")
        hor.append({
            "ID_Prof": p["ID_Prof"],
            "Professeur": p["Nom"] + " " + p["Prénom"],
            "Filière": p["Filière"],
            "Module": module,
            "Jour": random.choice(jours),
            "Heure": heure,
            "Salle": f"S{random.randint(1, 20)}",
        })
horaires = add_noise(hor, ["Salle", "Heure"], prob_dup=0.03)

# ---------------------------------------------------------------------------
# 5. Calendrier_controles.xlsx
# ---------------------------------------------------------------------------
ctrl = []
for filiere, modules_filiere in MODULES.items():
    for module in modules_filiere:
        surveillants = random.sample(
            [f"{p['Nom']} {p['Prénom']}" for p in professeurs if p["Filière"] == filiere],
            k=2,
        )
        date = datetime(2026, 3, 1) + timedelta(days=random.randint(0, 60))
        ctrl.append({
            "Filière": filiere,
            "Module": module,
            "Type": random.choice(["Contrôle continu", "TP", "TD"]),
            "Date": fmt_date_bruitee(date),
            "Heure": random.choice(creneaux),
            "Surveillant_1": surveillants[0],
            "Surveillant_2": surveillants[1],
        })
controles = add_noise(ctrl, ["Surveillant_2"], prob_dup=0.05)

# ---------------------------------------------------------------------------
# 6. Calendrier_examens.xlsx
# ---------------------------------------------------------------------------
exam = []
for filiere, modules_filiere in MODULES.items():
    for module in modules_filiere:
        surveillants = random.sample(
            [f"{p['Nom']} {p['Prénom']}" for p in professeurs if p["Filière"] == filiere],
            k=2,
        )
        date = datetime(2026, 6, 1) + timedelta(days=random.randint(0, 20))
        exam.append({
            "Filière": filiere,
            "Module": module,
            "Session": random.choice(["Normale", "Rattrapage"]),
            "Date": fmt_date_bruitee(date),
            "Heure": random.choice(creneaux),
            "Surveillant_1": surveillants[0],
            "Surveillant_2": surveillants[1],
            "Salle": f"Amphi {random.choice(['A','B','C'])}",
        })
examens = add_noise(exam, ["Salle"], prob_dup=0.05)

# ---------------------------------------------------------------------------
# 7. Filieres.xlsx
# ---------------------------------------------------------------------------
filieres = [
    {"Filière": "Génie Informatique", "Code": "GI", "Responsable": None, "Effectif": 18},
    {"Filière": "Génie Civil", "Code": "GC", "Responsable": "Pr. " + random.choice(NOMS), "Effectif": 17},
    {"Filière": "Génie Civil", "Code": "GC", "Responsable": "Pr. " + random.choice(NOMS), "Effectif": 17},
]

datasets = [
    ("Etudiants.xlsx", etudiants),
    ("Professeurs.xlsx", professeurs),
    ("Modules.xlsx", modules),
    ("Horaires_enseignement.xlsx", horaires),
    ("Calendrier_controles.xlsx", controles),
    ("Calendrier_examens.xlsx", examens),
    ("Filieres.xlsx", filieres),
]

for filename, rows in datasets:
    write_excel(filename, rows)

print("7 fichiers générés dans data_excel :")
for filename, rows in datasets:
    print(f"  {filename} : {len(rows)} lignes, {missing_value_count(rows)} valeurs manquantes")
