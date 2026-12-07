#!/usr/bin/env python3
"""
clean.py - Nettoyage et préparation de la migration des 7 fichiers Excel.
(Aucune bibliothèque externe : Python seul, pas besoin de pandas.)

Entrée  : data_excel/*.xlsx
Sortie  : data_excel/clean/
  - import_1_modules_elearning.csv ... import_6_examens.csv : fichiers prêts pour
    l'outil d'import d'Odoo (colonnes = champs Odoo, identifiants externes)
  - propre_*.csv              : les tables nettoyées (contrôle visuel)
  - corrections.csv           : chaque valeur corrigée (avant / après / règle)
  - rejets.csv                : lignes non importées + motif
  - doublons.csv              : doublons supprimés
  - avertissements.csv        : anomalies non bloquantes à vérifier
  - rapport_qualite.csv       : lues / doublons / rejetées / conservées
  - comparaison_journal.csv   : anomalies injectées détectées ou non

Utilisation (depuis la racine du projet) :
    python scripts/clean.py
"""
import csv
import difflib
import re
import unicodedata
import zipfile
from datetime import date
from pathlib import Path
from xml.etree import ElementTree as ET

RACINE = Path(__file__).resolve().parent.parent
SRC = RACINE / "data_excel"
OUT = SRC / "clean"
OUT.mkdir(parents=True, exist_ok=True)

# ======================================================================
# PARAMÈTRES MODIFIABLES
# ======================================================================
POIDS_CONTROLE, POIDS_EXAMEN = 0.4, 0.6      # note finale = 40 % + 60 %
TOLERANCE_FINALE = 0.06                      # arrondi à 1 décimale dans Excel
RECONSTITUER_NOTES = True    # True : une note manquante/hors plage est
                             # reconstituée à partir de la note finale ;
                             # False : la ligne est simplement rejetée
# Comptes déjà créés à la main dans Odoo : ils ne sont pas réimportés
# (sinon on obtiendrait des doublons). Mettre set() pour tout importer.
COMPTES_TEST = {"hiba.elamrani@etu.ensiasd.ma", "youssef.lahlou@ensiasd.ma"}

TAG_ETUDIANT = "Étudiant"
TAG_FILIERE = "Filière - {code}"             # étiquettes à créer dans Contacts
FILIERES = {"GI": "Génie Informatique", "ID": "Ingénierie des Données"}
FILIERE_ALIAS = {"gi": "GI", "id": "ID", "ing des donnees": "ID",
                 "ing donnees": "ID"}
# Référentiel des modules (table de correspondance code -> intitulé officiel)
MODULES_REF = {
    "GI1": "Programmation Python", "GI2": "Bases de données", "GI3": "Réseaux",
    "GI4": "Systèmes d'exploitation", "GI5": "Développement Web",
    "ID1": "Statistiques et probabilités", "ID2": "Entrepôts de données",
    "ID3": "Machine Learning", "ID4": "Big Data et Spark",
    "ID5": "Visualisation de données",
}
JOURS = {"lun": "Lundi", "mar": "Mardi", "mer": "Mercredi", "jeu": "Jeudi",
         "ven": "Vendredi", "sam": "Samedi", "dim": "Dimanche"}
MOIS = {"jan": 1, "feb": 2, "fev": 2, "mar": 3, "apr": 4, "avr": 4, "may": 5,
        "mai": 5, "jun": 6, "juin": 6, "jul": 7, "juil": 7, "aug": 8,
        "aou": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12}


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


# ======================================================================
# JOURNAL (ce qui sera cité dans le rapport)
# ======================================================================
class Journal:
    def __init__(self):
        self.corrections, self.rejets = [], []
        self.doublons, self.avertissements = [], []
        self.lues = {}

    def corr(self, f, n, champ, avant, apres, regle, statut="corrigé"):
        if str(avant) != str(apres):
            self.corrections.append(dict(
                fichier=f, ligne_excel=n, champ=champ, avant=avant,
                apres=apres, regle=regle, statut=statut))

    def rejet(self, f, n, motif, ligne):
        self.rejets.append(dict(fichier=f, ligne_excel=n, motif=motif,
                                contenu=" | ".join(str(v) for v in ligne.values())))

    def doublon(self, f, n, detail):
        self.doublons.append(dict(fichier=f, ligne_excel=n, detail=detail))

    def avert(self, f, n, message):
        self.avertissements.append(dict(fichier=f, ligne_excel=n,
                                        message=message))


J = Journal()


# ======================================================================
# OUTILS DE NORMALISATION
# ======================================================================
def lire(nom):
    _, lignes = lire_xlsx(SRC / f"{nom}.xlsx")
    J.lues[nom] = len(lignes)
    return lignes


def nettoyer(s):
    return re.sub(r"\s+", " ", str(s)).strip()


def sans_accents(s):
    return "".join(c for c in unicodedata.normalize("NFKD", s)
                   if not unicodedata.combining(c))


def norm(s):
    s = sans_accents(str(s)).lower()
    return re.sub(r"[^a-z0-9]+", " ", s).strip()


def nom_propre(s):
    s = re.sub(r"^(pr|prof|dr)\.?\s+", "", nettoyer(s), flags=re.I)
    return s.title()


def cle_nom(s):  # insensible à l'ordre "Nom Prénom" / "Prénom Nom"
    return " ".join(sorted(norm(nom_propre(s)).split()))


def fmt(x):
    """Nombre sans zéros inutiles : 16.0 -> 16, 12.90 -> 12.9"""
    return f"{x:.2f}".rstrip("0").rstrip(".")


def telephone(v):
    """Retourne '+212 6 12 34 56 78', '' si vide, None si invalide."""
    s = re.sub(r"[^\d+]", "", nettoyer(v))
    if not s:
        return ""
    for prefixe in ("+212", "00212", "0"):
        if s.startswith(prefixe):
            s = s[len(prefixe):]
            break
    if not re.fullmatch(r"[5-7]\d{8}", s):
        return None
    return f"+212 {s[0]} {s[1:3]} {s[3:5]} {s[5:7]} {s[7:9]}"


def courriel(v):
    """Retourne (valeur, état) ; état : ok, corrigé, manquant, invalide."""
    s = nettoyer(v).lower()
    if not s:
        return "", "manquant"
    etat = "ok"
    if "@" not in s and "#" in s:
        s, etat = s.replace("#", "@"), "corrigé"
    if not re.fullmatch(r"[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}", s):
        return "", "invalide"
    return s, etat


def date_iso(v):
    s = nettoyer(v)
    if not s:
        return None
    try:
        m = re.fullmatch(r"(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T].*)?", s)
        if m:
            y, mo, d = map(int, m.groups())
            return date(y, mo, d).isoformat()
        m = re.fullmatch(r"(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})", s)
        if m:
            d, mo, y = map(int, m.groups())
            return date(y, mo, d).isoformat()
        m = re.fullmatch(r"(\d{1,2})\s+([A-Za-zéûèôî.]+)\s+(\d{4})", s)
        if m:
            d, mot, y = int(m.group(1)), norm(m.group(2)), int(m.group(3))
            mo = MOIS.get(mot) or MOIS.get(mot[:3])
            if mo:
                return date(y, mo, d).isoformat()
    except ValueError:
        return None
    return None


def creneau(v):
    """'10h45-12h45' ou '10:45-12:45' -> ('10:45', '12:45') ou None."""
    t = re.findall(r"(\d{1,2})\s*[:hH]\s*(\d{2})", nettoyer(v))
    if len(t) != 2:
        return None
    return tuple(f"{int(h):02d}:{m}" for h, m in t)


def note(v):
    """Retourne (valeur ou None, état) ; état : ok, virgule, manquante, invalide."""
    s = nettoyer(v)
    if not s:
        return None, "manquante"
    try:
        x = float(s.replace(",", "."))
    except ValueError:
        return None, "invalide"
    return x, ("virgule" if "," in s else "ok")


def code_filiere(v):
    s = norm(v)
    if not s:
        return None
    if s in FILIERE_ALIAS:
        return FILIERE_ALIAS[s]
    noms = {norm(n): c for c, n in FILIERES.items()}
    if s in noms:
        return noms[s]
    proche = difflib.get_close_matches(s, list(noms), n=1, cutoff=0.8)
    return noms[proche[0]] if proche else None


def code_module(v):
    s = norm(v)
    if not s:
        return None
    noms = {norm(n): c for c, n in MODULES_REF.items()}
    if s in noms:
        return noms[s]
    proche = difflib.get_close_matches(s, list(noms), n=1, cutoff=0.85)
    return noms[proche[0]] if proche else None


def code_jour(v):
    return JOURS.get(norm(v)[:3])


PROF_NOM = {}      # ID_Prof -> "Nom Prénom"
PROF_PAR_NOM = {}  # clé de nom -> ID_Prof


def prof_depuis_nom(v):
    cle = cle_nom(v)
    if cle in PROF_PAR_NOM:
        return PROF_PAR_NOM[cle]
    proche = difflib.get_close_matches(cle, list(PROF_PAR_NOM), n=1, cutoff=0.85)
    return PROF_PAR_NOM[proche[0]] if proche else None


def maj(f, n, champ, avant, apres, regle):
    J.corr(f, n, champ, avant, apres, regle)
    return apres


def grouper(lignes, cle):
    groupes = {}
    for x in lignes:
        groupes.setdefault(cle(x), []).append(x)
    return groupes


# ======================================================================
# 1. PROFESSEURS
# ======================================================================
def traiter_professeurs():
    f, vus, sortie = "Professeurs", {}, []
    for n, r in lire(f):
        pid = maj(f, n, "ID_Prof", r["ID_Prof"], nettoyer(r["ID_Prof"]).upper(),
                  "espaces et casse")
        if not pid:
            J.rejet(f, n, "ID professeur manquant", r)
            continue
        if pid in vus:
            J.doublon(f, n, f"doublon de la ligne {vus[pid]} (ID {pid})")
            continue
        vus[pid] = n
        nom = maj(f, n, "Nom", r["Nom"], nom_propre(r["Nom"]), "casse normalisée")
        pre = maj(f, n, "Prénom", r["Prénom"], nom_propre(r["Prénom"]),
                  "casse normalisée")
        mail, etat = courriel(r["Email"])
        manques = []
        if etat == "manquant":
            manques.append("e-mail")
        elif etat == "invalide":
            J.avert(f, n, f"e-mail invalide laissé vide : {r['Email']}")
        else:
            maj(f, n, "Email", r["Email"], mail, "e-mail normalisé")
        tel = telephone(r["Téléphone"])
        if tel is None:
            J.avert(f, n, f"téléphone invalide laissé vide : {r['Téléphone']}")
            tel = ""
        elif tel == "":
            manques.append("téléphone")
        else:
            maj(f, n, "Téléphone", r["Téléphone"], tel, "format +212 X XX XX XX XX")
        fil = code_filiere(r["Filière"])
        if fil is None:
            manques.append("filière")
        else:
            maj(f, n, "Filière", r["Filière"], FILIERES[fil], "filière normalisée")
        mods = []
        for m in str(r["Modules_enseignés"]).split(";"):
            if not nettoyer(m):
                continue
            c = code_module(m)
            if c:
                mods.append(MODULES_REF[c])
            else:
                J.avert(f, n, f"module inconnu dans Modules_enseignés : {m.strip()}")
        maj(f, n, "Modules_enseignés", r["Modules_enseignés"], "; ".join(mods),
            "intitulés de modules normalisés")
        if manques:
            J.avert(f, n, "valeur(s) manquante(s) : " + ", ".join(manques))
        PROF_NOM[pid] = f"{nom} {pre}"
        PROF_PAR_NOM[cle_nom(f"{nom} {pre}")] = pid
        sortie.append(dict(id_prof=pid, nom=nom, prenom=pre, email=mail,
                           telephone=tel, filiere=fil or "",
                           modules="; ".join(mods)))
    return sortie


# ======================================================================
# 2. MODULES
# ======================================================================
def traiter_modules():
    f, vus, sortie = "Modules", {}, []
    for n, r in lire(f):
        code = maj(f, n, "Code_module", r["Code_module"],
                   nettoyer(r["Code_module"]).upper(), "espaces et casse")
        if not code:
            J.rejet(f, n, "code module manquant", r)
            continue
        if code in vus:
            J.doublon(f, n, f"doublon de la ligne {vus[code]} (code {code})")
            continue
        vus[code] = n
        if code in MODULES_REF:
            titre = maj(f, n, "Intitulé", r["Intitulé"], MODULES_REF[code],
                        "intitulé du référentiel")
            if code_module(r["Intitulé"]) != code:
                J.avert(f, n, f"intitulé « {r['Intitulé']} » différent du "
                              f"référentiel pour {code}")
        else:
            titre = nettoyer(r["Intitulé"])
            J.avert(f, n, f"code {code} absent du référentiel des modules")
        fil = code_filiere(r["Filière"])
        if fil is None:
            J.rejet(f, n, "filière illisible", r)
            continue
        maj(f, n, "Filière", r["Filière"], FILIERES[fil], "filière normalisée")
        if not code.startswith(fil):
            J.avert(f, n, f"le code {code} ne correspond pas à la filière {fil}")
        sem = maj(f, n, "Semestre", r["Semestre"],
                  nettoyer(r["Semestre"]).upper(), "espaces et casse")
        vol = nettoyer(r["Volume_horaire"])
        if not vol.isdigit():
            if vol:
                J.corr(f, n, "Volume_horaire", r["Volume_horaire"], "",
                       "valeur non numérique supprimée", "à compléter")
            J.avert(f, n, "volume horaire manquant ou illisible")
            vol = ""
        resp = prof_depuis_nom(r["Responsable"])
        if resp:
            maj(f, n, "Responsable", r["Responsable"], PROF_NOM[resp],
                "nom du professeur normalisé")
        sortie.append(dict(code=code, intitule=titre, filiere=fil, semestre=sem,
                           volume_horaire=vol,
                           responsable=PROF_NOM.get(resp, "")))
    return sortie


# ======================================================================
# 3. ÉTUDIANTS
# ======================================================================
def traiter_etudiants():
    f = "Etudiants"
    par_cne, id_remplace, sortie = {}, {}, []
    for n, r in lire(f):
        eid = nettoyer(r["ID"])
        cne = re.sub(r"\D", "", r["CNE"])
        if not eid or len(cne) != 10:
            J.rejet(f, n, "ID ou CNE manquant/invalide", r)
            continue
        if cne in par_cne:
            premier = par_cne[cne]
            id_remplace[eid] = premier["id"]
            if eid == premier["id"]:
                detail = (f"même ID {eid} et même CNE que la ligne "
                          f"{premier['ligne']}")
            else:
                detail = (f"même CNE {cne} que la ligne {premier['ligne']} "
                          f"(ID {eid} remplacé par ID {premier['id']})")
            J.doublon(f, n, detail)
            continue
        nom = maj(f, n, "Nom", r["Nom"], nom_propre(r["Nom"]), "casse normalisée")
        pre = maj(f, n, "Prénom", r["Prénom"], nom_propre(r["Prénom"]),
                  "casse et espaces normalisés")
        mail, etat = courriel(r["Email"])
        manques = []
        if etat == "manquant":
            manques.append("e-mail")
        elif etat == "invalide":
            J.avert(f, n, f"e-mail invalide laissé vide : {r['Email']}")
            manques.append("e-mail")
        else:
            maj(f, n, "Email", r["Email"], mail,
                "« # » remplacé par « @ »" if etat == "corrigé"
                else "e-mail normalisé")
        tel = telephone(r["Téléphone"])
        if tel is None:
            J.avert(f, n, f"téléphone invalide laissé vide : {r['Téléphone']}")
            tel = ""
        elif tel == "":
            manques.append("téléphone")
        else:
            maj(f, n, "Téléphone", r["Téléphone"], tel, "format +212 X XX XX XX XX")
        fil = code_filiere(r["Filière"])
        if fil is None:
            manques.append("filière")
        else:
            maj(f, n, "Filière", r["Filière"], FILIERES[fil],
                "filière normalisée")
        sem = maj(f, n, "Semestre", r["Semestre"],
                  nettoyer(r["Semestre"]).upper(), "espaces et casse")
        naissance = date_iso(r["Date_naissance"])
        if naissance is None:
            manques.append("date de naissance")
            naissance = ""
        else:
            maj(f, n, "Date_naissance", r["Date_naissance"], naissance,
                "date convertie en AAAA-MM-JJ")
        if manques:
            J.avert(f, n, "valeur(s) manquante(s) : " + ", ".join(manques))
        ligne = dict(id=eid, ligne=n, cne=cne, nom=nom, prenom=pre, email=mail,
                     telephone=tel, filiere=fil or "", semestre=sem,
                     date_naissance=naissance)
        par_cne[cne] = ligne
        sortie.append(ligne)
    # homonymes / e-mails partagés
    for mail, groupe in grouper([s for s in sortie if s["email"]],
                                lambda s: s["email"]).items():
        if len(groupe) > 1:
            ids = ", ".join(f"ID {g['id']} (ligne {g['ligne']})" for g in groupe)
            for g in groupe[1:]:
                J.avert(f, g["ligne"], f"même e-mail que d'autres étudiants "
                                       f"(CNE différents) : {ids}")
    return sortie, id_remplace


# ======================================================================
# 4. NOTES
# ======================================================================
def traiter_notes(etudiants, id_remplace, modules):
    f = "Notes"
    ids_ok = {e["id"] for e in etudiants}
    codes_ok = {m["code"] for m in modules}
    vus, sortie = {}, []
    for n, r in lire(f):
        eid = nettoyer(r["ID_Etudiant"])
        eid = id_remplace.get(eid, eid)
        code = nettoyer(r["Code_module"]).upper()
        maj(f, n, "Code_module", r["Code_module"], code, "espaces et casse")
        if eid not in ids_ok:
            J.rejet(f, n, f"étudiant inconnu (ID {r['ID_Etudiant']})", r)
            continue
        if code not in codes_ok:
            J.rejet(f, n, f"module inconnu ({code})", r)
            continue
        vals = {}
        for champ in ("Note_controle", "Note_examen", "Note_finale"):
            x, etat = note(r[champ])
            if etat == "virgule":
                J.corr(f, n, champ, r[champ], fmt(x), "virgule décimale -> point")
            if x is not None and not (0 <= x <= 20):
                etat, x = "hors plage", None
            vals[champ] = (x, etat)
        c, e, fin = (vals[k][0] for k in ("Note_controle", "Note_examen",
                                          "Note_finale"))
        c_etat, e_etat = vals["Note_controle"][1], vals["Note_examen"][1]
        if c is not None and e is not None:
            calc = round(POIDS_CONTROLE * c + POIDS_EXAMEN * e, 2)
            if fin is None:
                J.corr(f, n, "Note_finale", r["Note_finale"], fmt(calc),
                       "note finale recalculée (40 % contrôle + 60 % examen)")
            elif abs(fin - calc) > TOLERANCE_FINALE:
                J.corr(f, n, "Note_finale", r["Note_finale"], fmt(calc),
                       "note finale incohérente recalculée", "à vérifier")
        elif (c is None) != (e is None) and fin is not None and RECONSTITUER_NOTES:
            # une seule des deux notes est inutilisable : on la déduit
            if e is None:
                brute = (fin - POIDS_CONTROLE * c) / POIDS_EXAMEN
                champ, etat, avant = "Note_examen", e_etat, r["Note_examen"]
            else:
                brute = (fin - POIDS_EXAMEN * e) / POIDS_CONTROLE
                champ, etat, avant = "Note_controle", c_etat, r["Note_controle"]
            arrondie = round(brute * 2) / 2          # notes au demi-point
            if abs(brute - arrondie) <= 0.1 and 0 <= arrondie <= 20:
                if e is None:
                    e = arrondie
                else:
                    c = arrondie
                J.corr(f, n, champ, avant, fmt(arrondie),
                       f"note {etat} reconstituée à partir de la note finale",
                       "à vérifier")
                calc = round(POIDS_CONTROLE * c + POIDS_EXAMEN * e, 2)
            else:
                J.rejet(f, n, f"{champ} {etat}, non reconstituable sûrement", r)
                continue
        else:
            J.rejet(f, n, "note(s) manquante(s) ou hors plage 0-20", r)
            continue
        cle = (eid, code)
        ligne = dict(id_etudiant=eid, code_module=code, note_controle=c,
                     note_examen=e, note_finale=calc)
        if cle in vus:
            ancien = vus[cle]
            if (ancien["note_controle"], ancien["note_examen"]) == (c, e):
                J.doublon(f, n, f"doublon de la ligne {ancien['ligne']} "
                                f"(étudiant {eid}, module {code})")
            else:
                J.rejet(f, n, f"conflit : même étudiant et module que la ligne "
                              f"{ancien['ligne']} mais notes différentes", r)
            continue
        ligne["ligne"] = n
        vus[cle] = ligne
        sortie.append(ligne)
    return sortie


def completer_filieres(etudiants, notes):
    """Filière manquante : déduite des modules notés si elle est unique."""
    for s in etudiants:
        if s["filiere"]:
            continue
        fils = {x["code_module"][:2] for x in notes if x["id_etudiant"] == s["id"]}
        if len(fils) == 1:
            fil = fils.pop()
            s["filiere"] = fil
            J.corr("Etudiants", s["ligne"], "Filière", "", FILIERES[fil],
                   "filière déduite des modules notés", "à vérifier")
    return etudiants


# ======================================================================
# 5. HORAIRES
# ======================================================================
def traiter_horaires():
    f, vus, sortie = "Horaires_enseignement", {}, []
    for n, r in lire(f):
        pid = nettoyer(r["ID_Prof"]).upper()
        par_nom = prof_depuis_nom(r["Professeur"])
        if not pid:
            pid = par_nom or ""
            if pid:
                J.corr(f, n, "ID_Prof", r["ID_Prof"], pid,
                       "ID déduit du nom du professeur")
        else:
            maj(f, n, "ID_Prof", r["ID_Prof"], pid, "espaces et casse")
            if par_nom and par_nom != pid:
                J.avert(f, n, f"ID {pid} incompatible avec le nom "
                              f"« {r['Professeur']} » ({par_nom})")
        if pid not in PROF_NOM:
            J.rejet(f, n, "professeur inconnu", r)
            continue
        maj(f, n, "Professeur", r["Professeur"], PROF_NOM[pid],
            "nom du professeur normalisé")
        fil = code_filiere(r["Filière"])
        if fil:
            maj(f, n, "Filière", r["Filière"], FILIERES[fil], "filière normalisée")
        mod = code_module(r["Module"])
        if not mod:
            J.rejet(f, n, f"module inconnu ({r['Module']})", r)
            continue
        maj(f, n, "Module", r["Module"], MODULES_REF[mod], "intitulé normalisé")
        jour = code_jour(r["Jour"])
        if not jour:
            J.rejet(f, n, f"jour illisible ({r['Jour']})", r)
            continue
        maj(f, n, "Jour", r["Jour"], jour, "jour normalisé")
        cr = creneau(r["Heure"])
        salle = nettoyer(r["Salle"]).upper()
        if not cr or not salle:
            J.rejet(f, n, "horaire ou salle manquant (à compléter)", r)
            continue
        maj(f, n, "Heure", r["Heure"], f"{cr[0]}-{cr[1]}", "format HH:MM-HH:MM")
        maj(f, n, "Salle", r["Salle"], salle, "espaces et casse")
        cle = (pid, mod, jour, cr, salle)
        if cle in vus:
            J.doublon(f, n, f"doublon de la ligne {vus[cle]}")
            continue
        vus[cle] = n
        sortie.append(dict(ligne=n, id_prof=pid, professeur=PROF_NOM[pid],
                           filiere=fil or "", code_module=mod, jour=jour,
                           debut=cr[0], fin=cr[1], salle=salle))
    # conflits d'horaires (impossibles à voir dans Excel)
    for champ, libelle in (("id_prof", "le professeur"), ("salle", "la salle")):
        for g in grouper(sortie, lambda x: (x[champ], x["jour"], x["debut"],
                                            x["fin"])).values():
            if len(g) > 1:
                lignes = ", ".join(str(x["ligne"]) for x in g)
                for x in g[1:]:
                    J.avert(f, x["ligne"], f"conflit : {libelle} est déjà "
                                           f"occupé(e) au même créneau "
                                           f"(lignes {lignes})")
    return sortie


# ======================================================================
# 6. CALENDRIERS (contrôles et examens)
# ======================================================================
def traiter_calendrier(nom_fichier, genre):
    f = nom_fichier
    col_type = "Type" if genre == "Contrôle" else "Session"
    types = {"tp": "TP", "td": "TD", "controle continu": "Contrôle continu",
             "normale": "Normale", "rattrapage": "Rattrapage"}
    vus, sortie = {}, []
    for n, r in lire(f):
        fil = code_filiere(r["Filière"])
        mod = code_module(r["Module"])
        if not fil or not mod:
            J.rejet(f, n, "filière ou module illisible", r)
            continue
        maj(f, n, "Filière", r["Filière"], FILIERES[fil], "filière normalisée")
        maj(f, n, "Module", r["Module"], MODULES_REF[mod], "intitulé normalisé")
        if not mod.startswith(fil):
            J.avert(f, n, f"le module {mod} n'appartient pas à la filière {fil}")
        t = types.get(norm(r[col_type]), nettoyer(r[col_type]))
        maj(f, n, col_type, r[col_type], t, "libellé normalisé")
        d = date_iso(r["Date"])
        cr = creneau(r["Heure"])
        if not d or not cr:
            J.rejet(f, n, "date ou heure illisible", r)
            continue
        maj(f, n, "Date", r["Date"], d, "date convertie en AAAA-MM-JJ")
        maj(f, n, "Heure", r["Heure"], f"{cr[0]}-{cr[1]}", "format HH:MM-HH:MM")
        surv = []
        for champ in ("Surveillant_1", "Surveillant_2"):
            pid = prof_depuis_nom(r[champ]) if nettoyer(r[champ]) else None
            if pid:
                maj(f, n, champ, r[champ], PROF_NOM[pid],
                    "nom du professeur normalisé")
                if pid in surv:
                    J.avert(f, n, f"{PROF_NOM[pid]} est indiqué deux fois comme "
                                  f"surveillant (un seul conservé)")
                else:
                    surv.append(pid)
            elif nettoyer(r[champ]):
                J.avert(f, n, f"{champ} inconnu : {r[champ]}")
            else:
                J.avert(f, n, f"{champ} manquant")
        salle = nettoyer(r.get("Salle", ""))
        if "Salle" in r and not salle:
            J.avert(f, n, "salle manquante")
        cle = (fil, mod, d, cr[0], t)
        if cle in vus:
            J.doublon(f, n, f"doublon de la ligne {vus[cle]}")
            continue
        vus[cle] = n
        sortie.append(dict(ligne=n, filiere=fil, code_module=mod, type=t, date=d,
                           debut=cr[0], fin=cr[1], salle=salle,
                           surveillants=", ".join(PROF_NOM[p] for p in surv),
                           ids_surveillants=surv))
    # conflits : même filière, ou même surveillant, au même créneau
    for g in grouper(sortie, lambda x: (x["filiere"], x["date"],
                                        x["debut"])).values():
        for x in g[1:]:
            J.avert(f, x["ligne"], "conflit : la filière a déjà une épreuve "
                                   "au même créneau")
    for g in grouper(sortie, lambda x: (x["date"], x["debut"])).values():
        compte = {}
        for x in g:
            for p in x["ids_surveillants"]:
                compte.setdefault(p, []).append(x["ligne"])
        for p, lignes in compte.items():
            for ligne in lignes[1:]:
                J.avert(f, ligne, f"conflit : {PROF_NOM[p]} surveille deux "
                                  f"épreuves au même créneau (lignes {lignes})")
    return sortie


# ======================================================================
# SORTIES CSV
# ======================================================================
def ecrire_csv(nom, champs, lignes, encodage="utf-8", afficher=True):
    with open(OUT / nom, "w", newline="", encoding=encodage) as fh:
        w = csv.DictWriter(fh, fieldnames=champs, extrasaction="ignore")
        w.writeheader()
        w.writerows(lignes)
    if afficher:
        print(f"   {nom:<38} {len(lignes):>4} lignes")


def exporter(profs, modules, etudiants, notes, controles, examens):
    print("\nFichiers d'import Odoo :")
    # modules -> cours de l'application e-Learning (slide.channel)
    ecrire_csv("import_1_modules_elearning.csv",
               ["id", "name", "description", "is_published"],
               [{"id": f"mod_{m['code']}",
                 "name": f"{m['intitule']} - {m['filiere']}",
                 "description": f"Module {m['code']} - {FILIERES[m['filiere']]}"
                                f" - Semestre {m['semestre']}",
                 "is_published": "1"} for m in modules])
    # étudiants (res.partner) : les comptes de test existent déjà dans Odoo
    emails_test = {m.lower() for m in COMPTES_TEST}
    importables = [s for s in etudiants if s["email"] not in emails_test]
    ecrire_csv("import_2_etudiants.csv",
               ["id", "name", "email", "phone", "ref", "category_id"],
               [dict(id=f"etu_{int(s['id']):03d}",
                     name=f"{s['nom']} {s['prenom']}", email=s["email"],
                     phone=s["telephone"], ref=s["cne"],
                     category_id=",".join([TAG_ETUDIANT] + (
                         [TAG_FILIERE.format(code=s["filiere"])]
                         if s["filiere"] else [])))
                for s in importables])
    # professeurs (hr.employee)
    ecrire_csv("import_3_professeurs.csv",
               ["id", "name", "work_email", "work_phone", "job_title"],
               [dict(id=f"prof_{p['id_prof']}", name=f"{p['nom']} {p['prenom']}",
                     work_email=p["email"], work_phone=p["telephone"],
                     job_title="Professeur")
                for p in profs if p["email"] not in emails_test])
    # notes (ensiasd.note) ; comptes test : étudiant désigné par son nom
    nom_etu = {s["id"]: f"{s['nom']} {s['prenom']}" for s in etudiants}
    test_ids = {s["id"] for s in etudiants if s["email"] in emails_test}
    ecrire_csv("import_4_notes.csv",
               ["id", "student_id/id", "module_id/id", "note_controle",
                "note_examen"],
               [{"id": f"note_{int(x['id_etudiant']):03d}_{x['code_module']}",
                 "student_id/id": f"etu_{int(x['id_etudiant']):03d}",
                 "module_id/id": f"mod_{x['code_module']}",
                 "note_controle": fmt(x["note_controle"]),
                 "note_examen": fmt(x["note_examen"])}
                for x in notes if x["id_etudiant"] not in test_ids])
    notes_test = [x for x in notes if x["id_etudiant"] in test_ids]
    if notes_test:
        ecrire_csv("import_4b_notes_comptes_test.csv",
                   ["student_id", "module_id/id", "note_controle", "note_examen"],
                   [{"student_id": nom_etu[x["id_etudiant"]],
                     "module_id/id": f"mod_{x['code_module']}",
                     "note_controle": fmt(x["note_controle"]),
                     "note_examen": fmt(x["note_examen"])} for x in notes_test])
    # calendrier (calendar.event)
    for liste, genre, nom in ((controles, "Contrôle", "import_5_controles.csv"),
                              (examens, "Examen", "import_6_examens.csv")):
        lignes = []
        for x in liste:
            intitule = MODULES_REF[x["code_module"]]
            titre = (f"{x['type']} - {intitule} ({x['filiere']})"
                     if x["type"].startswith(genre)
                     else f"{genre} {x['type']} - {intitule} ({x['filiere']})")
            lignes.append(dict(
                name=titre, start=f"{x['date']} {x['debut']}:00",
                stop=f"{x['date']} {x['fin']}:00", categ_ids=genre,
                location=x["salle"],
                description=f"Surveillants : {x['surveillants']}"))
        ecrire_csv(nom, ["name", "start", "stop", "categ_ids", "location",
                         "description"], lignes)


def tables_propres(profs, modules, etudiants, horaires, controles, examens, notes):
    def plat(lignes):  # listes -> texte pour le CSV
        return [{k: (",".join(v) if isinstance(v, list) else v)
                 for k, v in x.items()} for x in lignes]
    for nom, lignes in (("etudiants", etudiants), ("professeurs", profs),
                        ("modules", modules), ("horaires", horaires),
                        ("controles", controles), ("examens", examens),
                        ("notes", notes)):
        if lignes:
            ecrire_csv(f"propre_{nom}.csv", list(lignes[0].keys()), plat(lignes),
                       encodage="utf-8-sig", afficher=False)


# ======================================================================
# RAPPORTS
# ======================================================================
def rapports(conservees):
    ecrire_csv("corrections.csv", ["fichier", "ligne_excel", "champ", "avant",
                                   "apres", "regle", "statut"],
               J.corrections, "utf-8-sig", False)
    ecrire_csv("rejets.csv", ["fichier", "ligne_excel", "motif", "contenu"],
               J.rejets, "utf-8-sig", False)
    ecrire_csv("doublons.csv", ["fichier", "ligne_excel", "detail"],
               J.doublons, "utf-8-sig", False)
    ecrire_csv("avertissements.csv", ["fichier", "ligne_excel", "message"],
               J.avertissements, "utf-8-sig", False)
    champs = ["fichier", "lues", "doublons_supprimes", "rejetees",
              "lignes_conservees", "lignes_corrigees", "corrections",
              "avertissements"]
    q = []
    for nom, lues in J.lues.items():
        def nb(liste):
            return sum(1 for x in liste if x["fichier"] == nom)
        corrigees = {x["ligne_excel"] for x in J.corrections if x["fichier"] == nom}
        q.append(dict(fichier=nom, lues=lues, doublons_supprimes=nb(J.doublons),
                      rejetees=nb(J.rejets), lignes_conservees=conservees[nom],
                      lignes_corrigees=len(corrigees),
                      corrections=nb(J.corrections),
                      avertissements=nb(J.avertissements)))
    ecrire_csv("rapport_qualite.csv", champs, q, "utf-8-sig", False)
    print("\nCONTRÔLE QUALITÉ")
    largeurs = [max(len(str(x[c])) for x in q + [{c: c}]) for c in champs]
    print("  ".join(c.ljust(w) for c, w in zip(champs, largeurs)))
    for x in q:
        print("  ".join(str(x[c]).ljust(w) for c, w in zip(champs, largeurs)))
    # comparaison avec le journal des anomalies injectées
    chemin = SRC / "anomalies_injectees.csv"
    if chemin.exists():
        with open(chemin, encoding="utf-8-sig", newline="") as fh:
            inj = list(csv.DictReader(fh))
        traitees = {(x["fichier"], str(x["ligne_excel"]))
                    for L in (J.corrections, J.rejets, J.doublons,
                              J.avertissements) for x in L}
        for x in inj:
            x["detectee"] = ("oui" if (x["fichier"], str(x["ligne_excel"]))
                             in traitees else "non")
        ecrire_csv("comparaison_journal.csv", list(inj[0].keys()), inj,
                   "utf-8-sig", False)
        oui = sum(1 for x in inj if x["detectee"] == "oui")
        print(f"\nANOMALIES INJECTÉES DÉTECTÉES : {oui} / {len(inj)} "
              f"({100 * oui / len(inj):.0f} %)")
        for x in inj:
            if x["detectee"] == "non":
                print("   non détectée :", x["fichier"], x["ligne_excel"],
                      x["type"], x["champ"])


# ======================================================================
# PROGRAMME PRINCIPAL
# ======================================================================
if __name__ == "__main__":
    profs = traiter_professeurs()
    modules = traiter_modules()
    etudiants, id_remplace = traiter_etudiants()
    notes = traiter_notes(etudiants, id_remplace, modules)
    etudiants = completer_filieres(etudiants, notes)
    horaires = traiter_horaires()
    controles = traiter_calendrier("Calendrier_controles", "Contrôle")
    examens = traiter_calendrier("Calendrier_examens", "Examen")

    exporter(profs, modules, etudiants, notes, controles, examens)
    tables_propres(profs, modules, etudiants, horaires, controles, examens, notes)
    rapports({"Etudiants": len(etudiants), "Professeurs": len(profs),
              "Modules": len(modules), "Horaires_enseignement": len(horaires),
              "Calendrier_controles": len(controles),
              "Calendrier_examens": len(examens), "Notes": len(notes)})
    print(f"\nTous les fichiers sont dans : {OUT}")
