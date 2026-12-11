"""Dossier de mission : arborescence des documents, inventaire de ce qui est fourni et de ce qui manque."""
from __future__ import annotations

import datetime as dt
import os
import shutil

from openpyxl import Workbook

from . import lecture as L

FICHE = "Fiche du dossier.txt"
LISEZMOI = "LISEZ-MOI.txt"
TRAVAUX = "9 Travaux"
ARCHIVES = os.path.join(TRAVAUX, "Versions précédentes")
EXT_TABLEAU = (".xlsx", ".xlsm", ".xls", ".csv", ".txt")

# dossier, contenu attendu, à quoi il sert, indispensable ?
STRUCTURE = [
    ("1 Balance", "Balance générale de l'exercice : comptes, soldes d'ouverture, mouvements et soldes de clôture (Excel ou CSV).",
     "États de synthèse, contrôles de la balance, liasse fiscale.", True),
    ("2 Grand livre", "Grand livre de l'exercice, toutes écritures, y compris les à-nouveaux (Excel ou CSV).",
     "Contrôle des écritures, TVA, paie, balance âgée, parties liées, immobilisations, tableau de financement.", True),
    ("3 Exercice précédent", "Balance de l'exercice précédent ; si possible, son grand livre.",
     "Comparatif des états, continuité des soldes, comparaison des comptes d'une année sur l'autre.", False),
    ("4 Banque", "Relevés bancaires de l'exercice et du mois suivant la clôture, un fichier par compte (Excel ou CSV).",
     "Rapprochement bancaire.", False),
    ("5 Fiscal", "Déclarations de TVA (modèle « Déclarations TVA » à remplir), liasse fiscale remplie de l'exercice et de "
                 "l'exercice précédent (Excel), modèle de liasse DGI vide à remplir (.xlsm).",
     "Rapprochement des déclarations de TVA, rapprochement et lecture de la liasse, remplissage de la liasse.", False),
    ("6 Social", "Journal de paie annuel, bordereaux CNSS, déclaration annuelle des salaires (PDF acceptés).",
     "Pièces justificatives de la paie (classées, non lues par l'outil).", False),
    ("7 Juridique", "Statuts, procès-verbaux d'assemblée et du conseil, registre des conventions, rapport du commissaire aux comptes.",
     "Conventions avec les associés, affectation du résultat, dividendes (classés, non lus par l'outil).", False),
    ("8 Immobilisations et tiers", "Tableau des immobilisations, contrats de crédit-bail, baux, actes d'acquisition.",
     "Pièces justificatives (classées, non lues par l'outil).", False),
    (TRAVAUX, "Classeurs et notes établis par la revue. Les réponses et statuts saisis y sont repris à chaque mise à jour.",
     "", False),
]

FICHE_MODELE = """# Fiche du dossier. Complétez ce qui est connu ; le reste peut rester vide.
societe = {societe}
exercice = {exercice}
# secteur : vide = déduit du grand livre ; sinon general, immobilier, agricole, association
secteur = {secteur}
# forme juridique : SA, SARL, SARL AU, SNC, SCS, association, coopérative…
forme =
# compte de banque à rapprocher quand il y en a plusieurs (ex. 51410001) ; vide = choisi d'après le relevé
compte_banque =
"""


def lire_fiche(racine: str) -> dict:
    out = {}
    p = os.path.join(racine, FICHE)
    if os.path.exists(p):
        with open(p, encoding="utf-8") as f:
            for ligne in f:
                ligne = ligne.split("#", 1)[0].strip()
                if "=" in ligne:
                    k, v = (x.strip() for x in ligne.split("=", 1))
                    out[k] = v
    return out


def _modele_tva(chemin: str, exercice: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Déclarations TVA"
    ws.append(["Période", "Chiffre d'affaires HT", "TVA facturée", "TVA déductible", "TVA due", "Crédit", "Versement"])
    annee = int(exercice[-4:]) if exercice[-4:].isdigit() else dt.date.today().year - 1
    for m in range(1, 13):
        ws.append([f"{m:02d}/{annee}"])
    for col, w in zip("ABCDEFG", (12, 22, 16, 16, 14, 12, 14)):
        ws.column_dimensions[col].width = w
    ws["I1"] = "Une ligne par déclaration déposée (par trimestre : MM/AAAA du dernier mois). Montants tels que déclarés."
    wb.save(chemin)


def type_fichier(chemin: str) -> str:
    """balance, grand livre, relevé, déclarations TVA, liasse (remplie), modèle de liasse, document (PDF, image…), autre."""
    nom = os.path.basename(chemin).lower()
    ext = os.path.splitext(nom)[1]
    if nom.startswith(("~$", ".")):
        return "ignoré"
    if ext in (".xlsm", ".xlsx"):
        from .liasse_lecture import nature
        n = nature(chemin)
        if n == "liasse":
            return "liasse"
        if n == "modèle" or ext == ".xlsm":
            return "modèle de liasse"
    if ext not in EXT_TABLEAU:
        return "document"
    try:
        lignes, _, _ = L.lire_tableau(chemin)
    except BaseException:
        return "illisible"
    tete = [[str(c or "").strip().lower() for c in l] for l in lignes[:15]]
    if any(c.startswith("période") or c.startswith("periode") for l in tete for c in l[:2]):
        return "déclarations TVA"
    from .revue import entete_releve
    if entete_releve(lignes) >= 0 and not any(L._role(c) == "journal" for l in lignes[:40] for c in l):
        return "relevé bancaire"
    h = L.trouver_entete(lignes)
    roles = [L._role(c) for c in (lignes[h] if h >= 0 else [])]
    if "date" in roles or "journal" in roles or L.aplatir_blocs(lignes) or (h < 0 and L.deviner_colonnes_gl(lignes) is not None):
        return "grand livre"
    if h >= 0 and "compte" in roles:
        return "balance"
    return "autre"


def creer(racine: str, societe: str = "", exercice: str = "", secteur: str = "") -> dict:
    """Crée l'arborescence dans le dossier (qui peut déjà contenir des fichiers : ils sont classés)."""
    os.makedirs(racine, exist_ok=True)
    crees = []
    for nom, *_ in STRUCTURE:
        p = os.path.join(racine, nom)
        if not os.path.isdir(p):
            os.makedirs(p)
            crees.append(nom)
    if not os.path.exists(os.path.join(racine, FICHE)):
        with open(os.path.join(racine, FICHE), "w", encoding="utf-8") as f:
            f.write(FICHE_MODELE.format(societe=societe, exercice=exercice, secteur=secteur))
    fiche = lire_fiche(racine)
    tva = os.path.join(racine, "5 Fiscal", "Déclarations TVA.xlsx")
    if not os.path.exists(tva):
        _modele_tva(tva, fiche.get("exercice") or exercice)
    with open(os.path.join(racine, LISEZMOI), "w", encoding="utf-8") as f:
        f.write("Dossier de revue des comptes\n\nDéposez chaque document dans son dossier, puis demandez la mise à jour de la revue.\n"
                "Les documents en Excel ou CSV sont lus ; les PDF sont seulement classés.\n\n")
        for nom, contenu, usage, indisp in STRUCTURE:
            f.write(f"{nom}{'  (indispensable)' if indisp else ''}\n    {contenu}\n" + (f"    Sert à : {usage}\n" if usage else "") + "\n")
        f.write(f"{FICHE} : société, exercice, secteur, forme juridique, compte de banque.\n")
    # classement des fichiers posés à la racine
    deplaces = []
    for nom in sorted(os.listdir(racine)):
        src = os.path.join(racine, nom)
        if not os.path.isfile(src) or nom in (FICHE, LISEZMOI):
            continue
        t = type_fichier(src)
        bas = nom.lower()
        dest = {"balance": "3 Exercice précédent" if any(k in bas for k in ("n-1", "n_1", "precedent", "précédent")) else "1 Balance",
                "grand livre": "3 Exercice précédent" if any(k in bas for k in ("n-1", "n_1", "precedent", "précédent")) else "2 Grand livre",
                "relevé bancaire": "4 Banque", "déclarations TVA": "5 Fiscal", "modèle de liasse": "5 Fiscal",
                "liasse": "5 Fiscal"}.get(t)
        if dest is None and t == "document":
            dest = ("6 Social" if any(k in bas for k in ("paie", "cnss", "salaire", "bds")) else
                    "7 Juridique" if any(k in bas for k in ("statut", "pv", "proces", "procès", "assemblee", "assemblée", "convention")) else
                    "4 Banque" if any(k in bas for k in ("releve", "relevé", "banque")) else None)
        if dest:
            cible = os.path.join(racine, dest, nom)
            if not os.path.exists(cible):
                shutil.move(src, cible)
                deplaces.append({"fichier": nom, "vers": dest, "type": t})
    return {"dossier": os.path.abspath(racine), "dossiers_crees": crees, "fichiers_classes": deplaces, "inventaire": etat(racine)}


def _fichiers(racine: str, sous: str) -> list[str]:
    p = os.path.join(racine, sous)
    if not os.path.isdir(p):
        return []
    return [os.path.join(p, n) for n in sorted(os.listdir(p)) if os.path.isfile(os.path.join(p, n)) and not n.startswith(("~$", "."))]


def _tva_remplie(chemin: str) -> bool:
    lignes, _, _ = L.lire_tableau(chemin)
    return any(any(c not in (None, "") for c in l[1:7]) for l in lignes[1:])


def etat(racine: str) -> dict:
    """Ce qui est fourni, ce qui manque, et ce que la revue pourra faire."""
    if not os.path.isdir(os.path.join(racine, "1 Balance")):
        raise SystemExit(f"{racine} : ce n'est pas un dossier de revue (créez d'abord l'arborescence).")
    fiche = lire_fiche(racine)
    trouve = {"balance": [], "grand livre": [], "balance N-1": [], "grand livre N-1": [], "relevés": [], "déclarations TVA": [],
              "modèle de liasse": [], "liasse": [], "documents": [], "à vérifier": []}
    for sous, *_ in STRUCTURE:
        if sous == TRAVAUX:
            continue
        for ch in _fichiers(racine, sous):
            t = type_fichier(ch)
            if t == "ignoré":
                continue
            if sous == "1 Balance" and t == "balance":
                trouve["balance"].append(ch)
            elif sous == "2 Grand livre" and t == "grand livre":
                trouve["grand livre"].append(ch)
            elif sous == "3 Exercice précédent" and t in ("balance", "grand livre"):
                trouve["balance N-1" if t == "balance" else "grand livre N-1"].append(ch)
            elif sous == "4 Banque" and t == "relevé bancaire":
                trouve["relevés"].append(ch)
            elif sous == "5 Fiscal" and t == "déclarations TVA":
                if _tva_remplie(ch):
                    trouve["déclarations TVA"].append(ch)
            elif sous == "5 Fiscal" and t == "modèle de liasse":
                trouve["modèle de liasse"].append(ch)
            elif sous in ("5 Fiscal", "3 Exercice précédent") and t == "liasse":
                trouve["liasse"].append(ch)
            elif t == "document" or sous in ("6 Social", "7 Juridique", "8 Immobilisations et tiers"):
                trouve["documents"].append(ch)
            else:
                trouve["à vérifier"].append(f"{sous}/{os.path.basename(ch)} : lu comme « {t} », ce qui ne correspond pas au dossier")
    manque, possible, impossible = [], [], []
    for cle, msg in (("balance", "Balance de l'exercice (1 Balance)"), ("grand livre", "Grand livre de l'exercice (2 Grand livre)")):
        if not trouve[cle]:
            manque.append({"document": msg, "indispensable": True})
        elif len(trouve[cle]) > 1:
            trouve["à vérifier"].append(f"Plusieurs fichiers de type {cle} : seul le premier sera lu ({os.path.basename(trouve[cle][0])})")
    if not trouve["balance"] and not trouve["grand livre"]:
        impossible.append("Toute la revue : il faut au moins la balance ou le grand livre.")
    else:
        possible.append("États de synthèse et contrôles de la balance")
    if trouve["grand livre"]:
        possible += ["Contrôle des écritures", "TVA, paie, balance âgée, parties liées et immobilisations"]
    else:
        impossible.append("Contrôle des écritures, TVA, paie, balance âgée, parties liées, immobilisations et rapprochement bancaire "
                          "(grand livre manquant)")
    if trouve["balance N-1"] or trouve["grand livre N-1"]:
        possible.append("Comparatif avec l'exercice précédent")
    else:
        manque.append({"document": "Balance de l'exercice précédent (3 Exercice précédent)", "indispensable": False})
        impossible.append("Comparatif complet avec l'exercice précédent (seuls les soldes d'ouverture servent)")
    if not trouve["grand livre N-1"]:
        manque.append({"document": "Grand livre de l'exercice précédent (3 Exercice précédent), pour comparer les comptes d'une "
                                   "année sur l'autre", "indispensable": False})
    if trouve["relevés"]:
        possible.append(f"Rapprochement bancaire ({len(trouve['relevés'])} relevé(s))")
    else:
        manque.append({"document": "Relevés bancaires en Excel ou CSV (4 Banque)", "indispensable": False})
    if trouve["déclarations TVA"]:
        possible.append("Rapprochement des déclarations de TVA")
    else:
        manque.append({"document": "Déclarations de TVA : remplir « 5 Fiscal/Déclarations TVA.xlsx »", "indispensable": False})
    if trouve["modèle de liasse"]:
        possible.append("Remplissage de la liasse fiscale")
    if trouve["liasse"]:
        possible.append(f"Rapprochement de la liasse fiscale avec la comptabilité ({len(trouve['liasse'])} liasse(s))")
    else:
        manque.append({"document": "Liasse fiscale remplie de l'exercice, et celle de l'exercice précédent, en Excel (5 Fiscal)",
                       "indispensable": False})
    for sous, msg in (("6 Social", "Journal de paie et bordereaux CNSS (6 Social)"),
                      ("7 Juridique", "Statuts, PV et registre des conventions (7 Juridique)")):
        if not _fichiers(racine, sous):
            manque.append({"document": msg, "indispensable": False})
    for k in ("societe", "exercice"):
        if not fiche.get(k):
            manque.append({"document": f"« {k} » dans {FICHE} (sinon déduit du grand livre)", "indispensable": False})
    return {"dossier": os.path.abspath(racine), "fiche": fiche,
            "fournis": {k: [os.path.relpath(x, racine) for x in v] if k != "à vérifier" else v for k, v in trouve.items() if v},
            "manquants": manque, "revue_possible": possible, "revue_impossible": impossible,
            "pret": bool(trouve["balance"] or trouve["grand livre"]), "_chemins": trouve}


def archiver(racine: str, noms: list[str]) -> list[str]:
    """Copie les classeurs de la revue précédente dans « Versions précédentes » avant de les remplacer."""
    out = []
    horodatage = dt.datetime.now().strftime("%Y-%m-%d %Hh%M")
    for n in noms:
        src = os.path.join(racine, TRAVAUX, n)
        if os.path.exists(src):
            dest_dir = os.path.join(racine, ARCHIVES, horodatage)
            os.makedirs(dest_dir, exist_ok=True)
            shutil.copy2(src, os.path.join(dest_dir, n))
            out.append(os.path.join(ARCHIVES, horodatage, n))
    return out
