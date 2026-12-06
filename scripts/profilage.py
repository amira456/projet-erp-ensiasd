#!/usr/bin/env python3
"""
profilage.py - Profilage des 7 fichiers Excel AVANT nettoyage.
(Aucune bibliothèque externe : Python seul, pas besoin de pandas.)

Pour chaque fichier : nombre de lignes, valeurs manquantes, doublons exacts,
espaces parasites, casse incohérente, formats mixtes (dates, téléphones,
notes), valeurs hors plage.
Résultat : affichage dans le terminal + data_excel/clean/profilage.csv

Utilisation (depuis la racine du projet) :
    python scripts/profilage.py
"""
import csv
import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

RACINE = Path(__file__).resolve().parent.parent
SRC = RACINE / "data_excel"
OUT = SRC / "clean"
OUT.mkdir(parents=True, exist_ok=True)

FICHIERS = ["Etudiants", "Professeurs", "Modules", "Horaires_enseignement",
            "Calendrier_controles", "Calendrier_examens", "Notes"]
CLES = {  # colonnes qui identifient une ligne
    "Etudiants": ["CNE"], "Professeurs": ["ID_Prof"], "Modules": ["Code_module"],
    "Notes": ["ID_Etudiant", "Code_module"],
}
COL_DATE = {"Etudiants": ["Date_naissance"], "Calendrier_controles": ["Date"],
            "Calendrier_examens": ["Date"]}
COL_TEL = {"Etudiants": ["Téléphone"], "Professeurs": ["Téléphone"]}
COL_NOTES = ["Note_controle", "Note_examen", "Note_finale"]
COL_CASSE = ["Nom", "Prénom", "Filière", "Professeur", "Surveillant_1",
             "Surveillant_2", "Jour"]

# ======================================================================
# LECTURE D'UN FICHIER .xlsx SANS BIBLIOTHÈQUE EXTERNE (zipfile + XML)
# ======================================================================
NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def _indice_colonne(ref):
    n = 0
    for ch in re.match(r"[A-Z]+", ref).group():
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def lire_xlsx(chemin):
    """Retourne (en-têtes, lignes) ; lignes = liste de (n° ligne Excel, dict)."""
    with zipfile.ZipFile(chemin) as z:
        partages = []
        if "xl/sharedStrings.xml" in z.namelist():
            racine = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in racine.findall(NS + "si"):
                partages.append("".join(t.text or "" for t in si.iter(NS + "t")))
        feuille = sorted(n for n in z.namelist()
                         if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n))[0]
        racine = ET.fromstring(z.read(feuille))
    tableau = []
    for row in racine.iter(NS + "row"):
        cellules = {}
        for c in row.findall(NS + "c"):
            t, v = c.get("t"), c.find(NS + "v")
            if t == "s" and v is not None:
                val = partages[int(v.text)]
            elif t == "inlineStr":
                val = "".join(x.text or "" for x in c.iter(NS + "t"))
            elif v is not None and v.text is not None:
                val = v.text
            else:
                val = ""
            cellules[_indice_colonne(c.get("r"))] = val
        if cellules:
            tableau.append((int(row.get("r")),
                            [cellules.get(i, "") for i in range(max(cellules) + 1)]))
    entetes = [h.strip() for h in tableau[0][1]]
    lignes = []
    for n, valeurs in tableau[1:]:
        valeurs = valeurs + [""] * (len(entetes) - len(valeurs))
        lignes.append((n, dict(zip(entetes, valeurs))))
    return entetes, lignes


rapport = []


def ajouter(fichier, indicateur, valeur):
    rapport.append({"fichier": fichier, "indicateur": indicateur,
                    "valeur": valeur})
    print(f"   {indicateur:<48} {valeur}")


def format_date(s):
    s = s.strip()
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}.*", s):
        return "AAAA-MM-JJ"
    if re.fullmatch(r"\d{1,2}/\d{1,2}/\d{4}", s):
        return "JJ/MM/AAAA"
    if re.fullmatch(r"\d{1,2} [A-Za-z]+ \d{4}", s):
        return "JJ Mois AAAA"
    return "autre"


def format_tel(s):
    s = s.strip()
    if re.fullmatch(r"0\d{9}", s):
        return "0XXXXXXXXX"
    if re.fullmatch(r"\+212 ?\d{9}", s):
        return "+212 XXXXXXXXX"
    return "autre"


def compter(valeurs):
    c = {}
    for v in valeurs:
        c[v] = c.get(v, 0) + 1
    return c


def en_nombre(s):
    try:
        return float(s.strip().replace(",", "."))
    except ValueError:
        return None


for nom in FICHIERS:
    entetes, lignes = lire_xlsx(SRC / f"{nom}.xlsx")
    lignes = [r for _, r in lignes]
    print(f"\n=== {nom}.xlsx")
    ajouter(nom, "lignes", len(lignes))
    ajouter(nom, "colonnes", len(entetes))

    # valeurs manquantes
    for col in entetes:
        n = sum(1 for r in lignes if r[col].strip() == "")
        if n:
            ajouter(nom, f"valeurs manquantes : {col}", n)

    # doublons exacts et doublons sur la clé
    exacts = [tuple(r.values()) for r in lignes]
    ajouter(nom, "doublons exacts (lignes identiques)",
            len(exacts) - len(set(exacts)))
    if nom in CLES:
        cles = [tuple(r[c].strip().upper() for c in CLES[nom]) for r in lignes]
        ajouter(nom, f"doublons sur la clé {CLES[nom]}",
                len(cles) - len(set(cles)))

    # espaces parasites en début/fin de cellule
    ajouter(nom, "cellules avec espaces parasites",
            sum(1 for r in lignes for v in r.values() if v != v.strip()))

    # casse incohérente (tout en majuscules ou tout en minuscules)
    for col in COL_CASSE:
        if col in entetes:
            n = 0
            for r in lignes:
                v = r[col].strip()
                if re.search(r"[A-Za-z]{3}", v) and (v == v.upper() or v == v.lower()):
                    n += 1
            if n:
                ajouter(nom, f"casse incohérente : {col}", n)

    # variantes d'écriture de la filière
    if "Filière" in entetes:
        ajouter(nom, "écritures différentes de la filière",
                len({r["Filière"].strip() or "(vide)" for r in lignes}))

    # formats de dates
    for col in COL_DATE.get(nom, []):
        formats = compter(format_date(r[col]) for r in lignes if r[col].strip())
        for fmt_, n in formats.items():
            ajouter(nom, f"format de date {col} : {fmt_}", n)

    # formats de téléphones
    for col in COL_TEL.get(nom, []):
        formats = compter(format_tel(r[col]) for r in lignes if r[col].strip())
        for fmt_, n in formats.items():
            ajouter(nom, f"format de téléphone : {fmt_}", n)

    # e-mails invalides
    if "Email" in entetes:
        ajouter(nom, "e-mails invalides", sum(
            1 for r in lignes if r["Email"].strip()
            and not re.fullmatch(r"[^@\s]+@[^@\s]+\.[a-z]+", r["Email"].strip())))

    # notes : virgule décimale, hors plage
    if nom == "Notes":
        for col in COL_NOTES:
            ajouter(nom, f"{col} : virgule décimale",
                    sum(1 for r in lignes if "," in r[col]))
            hors = 0
            for r in lignes:
                x = en_nombre(r[col])
                if x is not None and (x < 0 or x > 20):
                    hors += 1
            ajouter(nom, f"{col} : hors plage 0-20", hors)

with open(OUT / "profilage.csv", "w", newline="", encoding="utf-8-sig") as fh:
    w = csv.DictWriter(fh, fieldnames=["fichier", "indicateur", "valeur"])
    w.writeheader()
    w.writerows(rapport)
print(f"\nRésultat enregistré dans {OUT / 'profilage.csv'}")