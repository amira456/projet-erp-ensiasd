# -*- coding: utf-8 -*-

import random
import csv
import unicodedata
import zipfile
from datetime import date, timedelta
from pathlib import Path
from xml.etree import ElementTree as ET

random.seed(42)  # reproductibilité
OUT = Path(__file__).resolve().parent.parent / "data_excel"
OUT.mkdir(parents=True, exist_ok=True)
RNG = random.Random(2026)   # tirages SUPPLÉMENTAIRES (n'altèrent pas la séquence d'origine)
ANOMALIES = []              # journal des imperfections ajoutées par cette version


def ecrire_excel(chemin, lignes, nom_feuille):
    """Ecrit un classeur XLSX simple avec la bibliothèque standard de Python."""
    namespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    package_relations = "http://schemas.openxmlformats.org/package/2006/relationships"
    content_types = "http://schemas.openxmlformats.org/package/2006/content-types"
    ET.register_namespace("", namespace)
    ET.register_namespace("r", relations)

    def lettre_colonne(numero):
        resultat = ""
        while numero:
            numero, reste = divmod(numero - 1, 26)
            resultat = chr(65 + reste) + resultat
        return resultat

    racine = ET.Element("{" + namespace + "}worksheet")
    donnees = ET.SubElement(racine, "{" + namespace + "}sheetData")
    colonnes = list(lignes[0].keys()) if lignes else []
    toutes_lignes = [colonnes] + [[ligne.get(colonne) for colonne in colonnes] for ligne in lignes]

    for numero_ligne, valeurs in enumerate(toutes_lignes, 1):
        ligne_xml = ET.SubElement(donnees, "{" + namespace + "}row", {"r": str(numero_ligne)})
        for numero_colonne, valeur in enumerate(valeurs, 1):
            if valeur is None:
                continue
            cellule = ET.SubElement(
                ligne_xml,
                "{" + namespace + "}c",
                {"r": lettre_colonne(numero_colonne) + str(numero_ligne)},
            )
            if isinstance(valeur, (int, float)) and not isinstance(valeur, bool):
                ET.SubElement(cellule, "{" + namespace + "}v").text = str(valeur)
            else:
                cellule.set("t", "inlineStr")
                contenu = ET.SubElement(cellule, "{" + namespace + "}is")
                texte = ET.SubElement(contenu, "{" + namespace + "}t")
                texte.text = str(valeur)
                if texte.text != texte.text.strip():
                    texte.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")

    classeur = ET.Element("{" + namespace + "}workbook")
    feuille = ET.SubElement(classeur, "{" + namespace + "}sheets")
    ET.SubElement(feuille, "{" + namespace + "}sheet", {
        "name": nom_feuille,
        "sheetId": "1",
        "{" + relations + "}id": "rId1",
    })

    rels_racine = ET.Element("{" + package_relations + "}Relationships")
    ET.SubElement(rels_racine, "{" + package_relations + "}Relationship", {
        "Id": "rId1",
        "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
        "Target": "xl/workbook.xml",
    })
    rels_classeur = ET.Element("{" + package_relations + "}Relationships")
    ET.SubElement(rels_classeur, "{" + package_relations + "}Relationship", {
        "Id": "rId1",
        "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
        "Target": "worksheets/sheet1.xml",
    })
    types = ET.Element("{" + content_types + "}Types")
    ET.SubElement(types, "{" + content_types + "}Default", {
        "Extension": "rels",
        "ContentType": "application/vnd.openxmlformats-package.relationships+xml",
    })
    ET.SubElement(types, "{" + content_types + "}Default", {
        "Extension": "xml",
        "ContentType": "application/xml",
    })
    ET.SubElement(types, "{" + content_types + "}Override", {
        "PartName": "/xl/workbook.xml",
        "ContentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
    })
    ET.SubElement(types, "{" + content_types + "}Override", {
        "PartName": "/xl/worksheets/sheet1.xml",
        "ContentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
    })

    with zipfile.ZipFile(chemin, "w", zipfile.ZIP_DEFLATED) as classeur_zip:
        classeur_zip.writestr("[Content_Types].xml", ET.tostring(types, encoding="utf-8", xml_declaration=True))
        classeur_zip.writestr("_rels/.rels", ET.tostring(rels_racine, encoding="utf-8", xml_declaration=True))
        classeur_zip.writestr("xl/workbook.xml", ET.tostring(classeur, encoding="utf-8", xml_declaration=True))
        classeur_zip.writestr("xl/_rels/workbook.xml.rels", ET.tostring(rels_classeur, encoding="utf-8", xml_declaration=True))
        classeur_zip.writestr("xl/worksheets/sheet1.xml", ET.tostring(racine, encoding="utf-8", xml_declaration=True))


def sans_accent(s):
    return "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")


def bruit(lignes, fichier, i, col, nouvelle, type_):
    """Altère une cellule et consigne la modification."""
    if i >= len(lignes):
        return
    avant = lignes[i][col]
    if avant is None and nouvelle is None or avant == nouvelle:
        return
    lignes[i][col] = nouvelle
    ANOMALIES.append(dict(fichier=fichier, ligne_excel=i + 2, type=type_, champ=col,
                          avant="" if avant is None else avant, apres="" if nouvelle is None else nouvelle))


def doublon_variante(lignes, fichier, i, modif, type_="doublon variante"):
    """Copie la ligne i en modifiant quelques champs (même personne, autre ID / autre casse)."""
    r = lignes[i].copy()
    r.update(modif)
    lignes.append(r)
    ANOMALIES.append(dict(fichier=fichier, ligne_excel=len(lignes) + 1, type=type_, champ="ligne",
                          avant=f"ligne {i + 2}", apres=f"copie modifiée {modif}"))


def variante_filiere(val, k):
    """Abréviation ou faute de frappe de la filière réelle (ne change jamais la filière)."""
    gi = ["GI", "genie informatique", "Génie Informatiqe", "Genie Informatique"]
    idd = ["ID", "Ingenierie des donnees", "Ing. des Données", "Ingénierie des Donnees"]
    return (gi if val == "Génie Informatique" else idd)[k % 4]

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

FILIERES = ["Génie Informatique", "Ingénierie des Données"]
CODE_FIL = {"Génie Informatique": "GI", "Ingénierie des Données": "ID"}
MODULES = {
    "Génie Informatique": ["Programmation Python", "Bases de données", "Réseaux",
                           "Systèmes d'exploitation", "Développement Web"],
    "Ingénierie des Données": ["Statistiques et probabilités", "Entrepôts de données",
                               "Machine Learning", "Big Data et Spark", "Visualisation de données"],
}
TOUS_MODULES = [m for mods in MODULES.values() for m in mods]


def lignes_uniques(lignes, colonne):
    vues = set()
    resultat = []
    for ligne in lignes:
        valeur = ligne[colonne]
        if valeur not in vues:
            vues.add(valeur)
            resultat.append(ligne)
    return resultat


# ---------------------------------------------------------------------------
# BRUIT : fonctions d'altération réaliste
# ---------------------------------------------------------------------------
def fmt_date_bruitee(d):
    """Mélange 3 formats de dates incohérents."""
    r = random.random()
    if r < 0.4:
        return d.strftime("%d/%m/%Y")        # 12/03/2026
    elif r < 0.75:
        return d.strftime("%Y-%m-%d")        # 2026-03-12
    return d.strftime("%d %b %Y")            # 12 Mar 2026

def phone_bruite(tel):
    """Mélange de formats de téléphone."""
    r = random.random()
    if r < 0.4:  return tel
    if r < 0.7:  return tel.replace(" ", "")           # 0612345678
    return "+212 " + tel[1:]                          # +212 612345678

def add_noise(lignes, missing_cols, prob_missing=0.08, prob_dup=0.05):
    """Ajoute des valeurs manquantes et des doublons de façon reproductible."""
    lignes = [ligne.copy() for ligne in lignes]
    for col in missing_cols:
        nombre = int(round(len(lignes) * prob_missing))
        idx = random.Random(1).sample(range(len(lignes)), nombre)
        for i in idx:
            lignes[i][col] = None
    if prob_dup > 0:
        n_dup = max(1, int(len(lignes) * prob_dup))
        dups = random.Random(2).sample(lignes, n_dup)
        lignes.extend(ligne.copy() for ligne in dups)
    return lignes

# ---------------------------------------------------------------------------
# 1. Etudiants.csv
# ---------------------------------------------------------------------------
etu = []
for i in range(1, 36):  # 35 étudiants (au moins 30)
    filiere = random.choice(FILIERES)
    nom = random.choice(NOMS); prenom = random.choice(PRENOMS)
    etu.append({
        "ID": i,
        "Nom": nom,
        "Prénom": prenom,
        "CNE": f"{random.randint(10**9, 10**10 - 1)}",
        "Email": f"{prenom.lower()}.{nom.lower().replace(' ', '')}@etu.ensiasd.ma",
        "Téléphone": phone_bruite(f"0{random.choice(['6','7'])}{random.randint(10**7, 10**8 - 1)}"),
        "Filière": filiere,
        "Semestre": random.choice(["S1", "S2", "S3", "S4"]),
        "Date_naissance": fmt_date_bruitee(date(random.randint(2000, 2005),
                                                random.randint(1, 12), random.randint(1, 28))),
    })
df_etu = add_noise(etu, ["Email", "Téléphone", "Date_naissance"])
F = "Etudiants"
for k, i in enumerate((3, 9, 14, 21, 27, 31)):                       # abréviations / fautes de filière
    bruit(df_etu, F, i, "Filière", variante_filiere(df_etu[i]["Filière"], k), "faute / abréviation de filière")
for i in (3, 14, 27):
    n = df_etu[i]["Nom"]
    bruit(df_etu, F, i, "Nom", n.upper() if i % 2 else n.lower(), "casse")
for i in (5, 17):
    bruit(df_etu, F, i, "Prénom", "  " + df_etu[i]["Prénom"].upper() + " ", "casse et espaces")
if isinstance(df_etu[12]["Email"], str):
    bruit(df_etu, F, 12, "Email", df_etu[12]["Email"].replace("@", "#"), "email invalide")
bruit(df_etu, F, 11, "Filière", None, "valeur manquante")             # sera rejeté (filière inconnue)
doublon_variante(df_etu, F, 7, {"ID": 101, "Nom": str(df_etu[7]["Nom"]).upper()})
doublon_variante(df_etu, F, 23, {"ID": 102, "Prénom": str(df_etu[23]["Prénom"]).lower()})
ecrire_excel(OUT / "Etudiants.xlsx", df_etu, "Etudiants")

# ---------------------------------------------------------------------------
# 2. Professeurs.xlsx
# ---------------------------------------------------------------------------
prof = []
for i in range(1, 9):  # 8 professeurs
    nom = random.choice(NOMS); prenom = random.choice(PRENOMS)
    filiere = FILIERES[(i - 1) % 2]
    ens = random.sample(MODULES[filiere], k=random.randint(1, 2))
    prof.append({
        "ID_Prof": f"P{i:03d}",
        "Nom": nom,
        "Prénom": prenom,
        "Email": f"{prenom.lower()}.{nom.lower().replace(' ', '')}@ensiasd.ma",
        "Téléphone": phone_bruite(f"0{random.choice(['6','7','5'])}{random.randint(10**7, 10**8 - 1)}"),
        "Filière": filiere,
        "Modules_enseignés": "; ".join(ens),
    })
df_prof = add_noise(prof, ["Téléphone"], prob_dup=0.12)  # 1 doublon garanti
F = "Professeurs"
bruit(df_prof, F, 1, "Nom", str(df_prof[1]["Nom"]).upper(), "casse")
bruit(df_prof, F, 5, "Nom", str(df_prof[5]["Nom"]).lower(), "casse")
bruit(df_prof, F, 2, "Modules_enseignés", sans_accent(str(df_prof[2]["Modules_enseignés"])), "accents oubliés")
bruit(df_prof, F, 3, "Modules_enseignés", str(df_prof[3]["Modules_enseignés"]).replace("; ", ","), "séparateur différent")
ecrire_excel(OUT / "Professeurs.xlsx", df_prof, "Professeurs")

# ---------------------------------------------------------------------------
# 3. Modules.xlsx
# ---------------------------------------------------------------------------
def responsable_module(filiere, module, _tirage_origine):
    """Professeur de la même filière : celui qui enseigne le module, sinon un professeur de la filière.
    (_tirage_origine : tirage de la version d'origine, ignoré mais conservé pour la reproductibilité)."""
    p = [professeur for professeur in lignes_uniques(df_prof, "ID_Prof")
         if professeur["Filière"] == filiere]
    if module == "Programmation Python":      # responsable déjà utilisé dans les captures d'écran
        return "Lahlou Youssef"
    for r in p:
        if module in str(r["Modules_enseignés"]):
            return r["Nom"] + " " + r["Prénom"]
    k = MODULES[filiere].index(module) % len(p)
    return p[k]["Nom"] + " " + p[k]["Prénom"]


mod = []
for filiere, modules in MODULES.items():
    for j, m in enumerate(modules, 1):
        mod.append({
            "Code_module": f"{CODE_FIL[filiere]}{j}",   # GI1..GI5, ID1..ID5 (uniques)
            "Intitulé": m,
            "Filière": filiere,
            "Semestre": random.choice(["S1", "S2"]),
            "Volume_horaire": random.choice([42, 56, 60, "TBD", "???"]),  # bruit
            "Responsable": responsable_module(filiere, m,
                                              random.choice([p["Nom"] + " " + p["Prénom"] for p in df_prof])),
        })
df_mod = add_noise(mod, ["Volume_horaire"], prob_missing=0.1, prob_dup=0.08)
F = "Modules"
for k, i in enumerate((2, 4, 6, 8)):
    bruit(df_mod, F, i, "Filière", variante_filiere(df_mod[i]["Filière"], k), "faute / abréviation de filière")
bruit(df_mod, F, 1, "Intitulé", sans_accent(str(df_mod[1]["Intitulé"])), "accents oubliés")
bruit(df_mod, F, 7, "Intitulé", str(df_mod[7]["Intitulé"]).lower(), "casse")
bruit(df_mod, F, 6, "Responsable", str(df_mod[6]["Responsable"]).lower(), "casse")
bruit(df_mod, F, 3, "Code_module", str(df_mod[3]["Code_module"]).lower(), "casse")
ecrire_excel(OUT / "Modules.xlsx", df_mod, "Modules")

# ---------------------------------------------------------------------------
# 4. Horaires_enseignement.xlsx (emploi du temps des profs)
# ---------------------------------------------------------------------------
jours = ["Lundi", "Mardi", "Mercredi", "Jeudi", "Vendredi"]
creneaux = ["08:30-10:30", "10:45-12:45", "14:00-16:00", "16:15-18:15"]
hor = []
for p in lignes_uniques(df_prof, "ID_Prof"):
    for _ in range(random.randint(2, 4)):
        m = random.choice(MODULES[p["Filière"]])
        h = random.choice(creneaux)
        # bruit de format d'heure
        if random.random() < 0.3:
            h = h.replace(":", "h")
        hor.append({
            "ID_Prof": p["ID_Prof"],
            "Professeur": p["Nom"] + " " + p["Prénom"],
            "Filière": p["Filière"],
            "Module": m,
            "Jour": random.choice(jours),
            "Heure": h,
            "Salle": f"S{random.randint(1, 20)}",
        })
df_hor = add_noise(hor, ["Salle", "Heure"], prob_dup=0.03)
F = "Horaires_enseignement"
bruit(df_hor, F, 3, "Jour", str(df_hor[3]["Jour"]).lower(), "casse")
bruit(df_hor, F, 9, "Jour", str(df_hor[9]["Jour"])[:3] + ".", "abréviation")
for i in (4, 12):
    bruit(df_hor, F, i, "Module", sans_accent(str(df_hor[i]["Module"])), "accents oubliés")
bruit(df_hor, F, 14, "Module", str(df_hor[14]["Module"])[:-1], "faute de frappe")
bruit(df_hor, F, 7, "Professeur", "Pr. " + str(df_hor[7]["Professeur"]), "format du nom")
bruit(df_hor, F, 11, "Professeur", str(df_hor[11]["Professeur"]).upper(), "casse")
bruit(df_hor, F, 5, "ID_Prof", str(df_hor[5]["ID_Prof"]).lower() + " ", "casse et espaces")
bruit(df_hor, F, 18, "ID_Prof", None, "valeur manquante")
ecrire_excel(OUT / "Horaires_enseignement.xlsx", df_hor, "Horaires")

# ---------------------------------------------------------------------------
# 5. Calendrier_controles.xlsx
# ---------------------------------------------------------------------------
ctrl = []
for filiere, modules in MODULES.items():
    for m in modules:
        surveillants = random.sample(
            [p["Nom"] + " " + p["Prénom"] for p in df_prof
             if p["Filière"] == filiere], k=2)
        d = date(2026, 3, 1) + timedelta(days=random.randint(0, 60))
        ctrl.append({
            "Filière": filiere,
            "Module": m,
            "Type": random.choice(["Contrôle continu", "TP", "TD"]),
            "Date": fmt_date_bruitee(d),
            "Heure": random.choice(creneaux),
            "Surveillant_1": surveillants[0],
            "Surveillant_2": surveillants[1],
        })
df_ctrl = add_noise(ctrl, ["Surveillant_2"], prob_dup=0.05)
F = "Calendrier_controles"
for i in (2, 7):
    bruit(df_ctrl, F, i, "Module", sans_accent(str(df_ctrl[i]["Module"])), "accents oubliés")
for k, i in enumerate((1, 9)):
    bruit(df_ctrl, F, i, "Filière", variante_filiere(df_ctrl[i]["Filière"], k), "faute / abréviation de filière")
bruit(df_ctrl, F, 6, "Surveillant_1", "Pr. " + str(df_ctrl[6]["Surveillant_1"]), "format du nom")
bruit(df_ctrl, F, 3, "Surveillant_2", str(df_ctrl[3]["Surveillant_2"]).upper(), "casse")
bruit(df_ctrl, F, 8, "Type", str(df_ctrl[8]["Type"]).lower(), "casse")
ecrire_excel(OUT / "Calendrier_controles.xlsx", df_ctrl, "Calendrier_controles")

# ---------------------------------------------------------------------------
# 6. Calendrier_examens.xlsx
# ---------------------------------------------------------------------------
exam = []
for filiere, modules in MODULES.items():
    for m in modules:
        surveillants = random.sample(
            [p["Nom"] + " " + p["Prénom"] for p in df_prof
             if p["Filière"] == filiere], k=2)
        d = date(2026, 6, 1) + timedelta(days=random.randint(0, 20))
        exam.append({
            "Filière": filiere,
            "Module": m,
            "Session": random.choice(["Normale", "Rattrapage"]),
            "Date": fmt_date_bruitee(d),
            "Heure": random.choice(creneaux),
            "Surveillant_1": surveillants[0],
            "Surveillant_2": surveillants[1],
            "Salle": f"Amphi {random.choice(['A','B','C'])}",
        })
df_exam = add_noise(exam, ["Salle"], prob_dup=0.05)
F = "Calendrier_examens"
for i in (2, 7):
    bruit(df_exam, F, i, "Module", sans_accent(str(df_exam[i]["Module"])), "accents oubliés")
for k, i in enumerate((1, 9)):
    bruit(df_exam, F, i, "Filière", variante_filiere(df_exam[i]["Filière"], k), "faute / abréviation de filière")
bruit(df_exam, F, 6, "Surveillant_1", "Pr. " + str(df_exam[6]["Surveillant_1"]), "format du nom")
bruit(df_exam, F, 3, "Surveillant_2", str(df_exam[3]["Surveillant_2"]).upper(), "casse")
bruit(df_exam, F, 8, "Session", str(df_exam[8]["Session"]).lower(), "casse")
ecrire_excel(OUT / "Calendrier_examens.xlsx", df_exam, "Calendrier_examens")

# ---------------------------------------------------------------------------
# 7. Notes.xlsx  (contrôle, examen, note finale = 40 % + 60 %)
# ---------------------------------------------------------------------------
def une_note():
    return round(RNG.uniform(6, 19) * 2) / 2


CODE_DU_MODULE = {m: f"{CODE_FIL[f]}{j}" for f, ms in MODULES.items() for j, m in enumerate(ms, 1)}
notes = []
for e in etu:  # étudiants d'origine : chacun a une note dans chaque module de sa filière
    for m in MODULES[e["Filière"]]:
        nc, ne = une_note(), une_note()
        notes.append({"ID_Etudiant": e["ID"], "Code_module": CODE_DU_MODULE[m],
                      "Note_controle": nc, "Note_examen": ne, "Note_finale": round(0.4 * nc + 0.6 * ne, 2)})
df_not = notes
F = "Notes"
for i in range(3, len(df_not), 19):
    bruit(df_not, F, i, "Note_controle", str(df_not[i]["Note_controle"]).replace(".", ","), "virgule décimale")
for i in (10, 55, 120):
    bruit(df_not, F, i, "Note_examen", None, "valeur manquante")
for i in (33, 99):
    bruit(df_not, F, i, "Note_finale", None, "valeur manquante")
for i, v in ((70, 21.5), (140, -3), (160, 150)):
    bruit(df_not, F, i, "Note_examen", v, "note hors plage")
bruit(df_not, F, 45, "Note_finale", 20, "note finale incohérente")
for i in (5, 80):
    bruit(df_not, F, i, "Code_module", str(df_not[i]["Code_module"]).lower() + " ", "casse et espaces")
bruit(df_not, F, 90, "Code_module", "GI9", "clé inexistante")
bruit(df_not, F, 100, "ID_Etudiant", 99, "clé inexistante")
for i in (15, 60):
    doublon_variante(df_not, F, i, {}, "doublon exact")
ecrire_excel(OUT / "Notes.xlsx", df_not, "Notes")

with (OUT / "anomalies_injectees.csv").open("w", newline="", encoding="utf-8-sig") as fichier_csv:
    colonnes_anomalies = ["fichier", "ligne_excel", "type", "champ", "avant", "apres"]
    redacteur = csv.DictWriter(fichier_csv, fieldnames=colonnes_anomalies)
    redacteur.writeheader()
    redacteur.writerows(ANOMALIES)

print("✅ 7 fichiers générés :")
for f in ["Etudiants", "Professeurs", "Modules", "Horaires_enseignement",
          "Calendrier_controles", "Calendrier_examens", "Notes"]:
    lignes = {
        "Etudiants": df_etu,
        "Professeurs": df_prof,
        "Modules": df_mod,
        "Horaires_enseignement": df_hor,
        "Calendrier_controles": df_ctrl,
        "Calendrier_examens": df_exam,
        "Notes": df_not,
    }[f]
    manquantes = sum(valeur is None for ligne in lignes for valeur in ligne.values())
    print(f"  • {f}.xlsx : {len(lignes)} lignes, {manquantes} valeurs manquantes")
print(f"  • {len(ANOMALIES)} anomalies supplémentaires journalisées (anomalies_injectees.csv)")
