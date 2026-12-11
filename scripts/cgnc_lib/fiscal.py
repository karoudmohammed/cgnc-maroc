"""Lecture fiscale d'une balance au regard du Code général des impôts (édition 2026).

- risques fiscaux par compte : un compte ne reçoit un risque que si le fait comptable qui le déclenche
  s'est produit (compte débité, crédité, solde débiteur ou créditeur), d'après le fonctionnement du compte ;
  risque, déclarations ou versements liés et articles du CGI viennent de data/fiscalite_cgi.txt ;
- contrôles fiscaux chiffrés : cotisation minimale, impôt sur les sociétés, contribution sociale
  de solidarité, acomptes, dons, TVA, paiements en espèces (grand livre) ;
- échéancier des déclarations de l'exercice suivant la clôture.
Les montants calculés sont des ordres de grandeur à confirmer sur la liasse fiscale.
"""
from __future__ import annotations

import os
from datetime import date

from .lecture import Balance, GrandLivre
from .plan import _DATA, chiffres, exercices_anterieurs, rattacher

ORDRE_IMPOTS = ["IS", "TVA", "IR salaires", "Retenues à la source", "Contribution sociale de solidarité",
                "Enregistrement", "Contrôle fiscal", "Droit des sociétés", "Droit commercial", "Droit social"]
DOMAINES_JURIDIQUES = {"Droit des sociétés", "Droit commercial", "Droit social"}


def fr(x: float) -> str:
    return f"{x:,.2f}".replace(",", " ").replace(".", ",")


CONDITIONS = {"toujours": "solde ou mouvement", "mvt": "compte mouvementé", "md": "compte débité",
              "mc": "compte crédité", "sd": "solde débiteur", "sc": "solde créditeur",
              "dist": "compte débité et sortie de fonds des capitaux propres"}


def charger_fiscalite() -> list[dict]:
    regles = []
    with open(os.path.join(_DATA, "fiscalite_cgi.txt"), encoding="utf-8") as f:
        for no, ligne in enumerate(f, 1):
            ligne = ligne.strip()
            if not ligne or ligne.startswith("#"):
                continue
            p = [x.strip() for x in ligne.split("|")]
            if len(p) != 7 or p[2] not in CONDITIONS:
                raise ValueError(f"fiscalite_cgi.txt, ligne {no} : 7 champs attendus et une condition parmi "
                                 f"{', '.join(CONDITIONS)}")
            regles.append({"prefixes": [x.strip() for x in p[0].split(",") if x.strip()], "impot": p[1],
                           "condition": p[2], "fait": p[3], "risque": p[4], "declarations": p[5], "articles": p[6]})
    return regles


def contexte(bal: Balance) -> dict:
    """Faits de la balance entière dont dépendent certaines règles.
    sortie_cp : des fonds sont-ils sortis des capitaux propres (rubrique 11) ? Une affectation interne
    (perte imputée sur le report à nouveau, mise en réserve) débite et crédite la rubrique 11 du même montant."""
    cp = [c for c in bal if chiffres(c.numero).startswith("11")]
    sortie = sum(c.md for c in cp) - sum(c.mc for c in cp) > 0.005
    capital = any(c.mc > 0.005 for c in cp if chiffres(c.numero).startswith(("111", "112")))
    return {"sortie_cp": sortie or capital}


def condition_remplie(condition: str, md: float, mc: float, net: float, ctx: dict | None = None) -> bool:
    """Le fait comptable qui déclenche le risque s'est-il produit sur le compte ?"""
    if condition == "dist":
        return md > 0.005 and (ctx is None or ctx.get("sortie_cp", True))
    return {"toujours": True, "mvt": md > 0.005 or mc > 0.005, "md": md > 0.005, "mc": mc > 0.005,
            "sd": net > 0.005, "sc": net < -0.005}[condition]


def regles_du_compte(numero: str, regles: list[dict] | None = None, compte=None, ctx: dict | None = None) -> list[dict]:
    """Règles fiscales d'un compte. Avec `compte` (mouvements et solde), seules les règles dont le fait
    comptable s'est produit sont retenues ; sans lui, toutes les règles possibles du compte.
    Pour chaque impôt, le préfixe le plus long l'emporte."""
    n = chiffres(numero)
    par_impot: dict[str, list[tuple[int, dict]]] = {}
    for r in regles if regles is not None else charger_fiscalite():
        if compte is not None and not condition_remplie(r["condition"], compte.md, compte.mc, compte.net, ctx):
            continue
        longueur = max((len(p) for p in r["prefixes"] if n.startswith(p)), default=0)
        if longueur:
            par_impot.setdefault(r["impot"], []).append((longueur, r))
    rang = {k: i for i, k in enumerate(ORDRE_IMPOTS)}
    out = []
    for impot in sorted(par_impot, key=lambda k: rang.get(k, 99)):
        m = max(l for l, _ in par_impot[impot])
        out += [r for l, r in par_impot[impot] if l == m]
    return out


def risques_fiscaux(bal: Balance) -> list[dict]:
    """Un risque par compte et par impôt, seulement si le compte le porte réellement."""
    regles, ctx = charger_fiscalite(), contexte(bal)
    out = []
    for c in bal:
        n = chiffres(c.numero)
        if n[:1] not in ("1", "2", "3", "4", "5", "6", "7") or not (abs(c.net) >= 0.005 or c.md or c.mc):
            continue
        for r in regles_du_compte(n, regles, c, ctx):
            out.append({"compte": c.numero, "libelle": c.libelle or rattacher(n)[1], "md": c.md, "mc": c.mc,
                        "solde": c.net, "impot": r["impot"], "fait": r["fait"], "risque": r["risque"],
                        "declarations": r["declarations"], "articles": r["articles"]})
    return out


def _annee(exercice: str) -> int | None:
    digits = "".join(ch if ch.isdigit() else " " for ch in str(exercice)).split()
    ans = [int(d) for d in digits if len(d) == 4 and 1990 <= int(d) <= 2100]
    return ans[-1] if ans else None


def controles_fiscaux(bal: Balance, exercice: str = "", gl: GrandLivre | None = None,
                      bal_n1: Balance | None = None) -> list[dict]:
    """Contrôles chiffrés. Chaque ligne : thème, constat, montant, base de calcul, articles, gravité."""
    K: list[dict] = []

    def ajout(theme, constat, montant=None, calcul="", articles="", gravite="information"):
        K.append({"theme": theme, "constat": constat, "montant": montant, "calcul": calcul,
                  "articles": articles, "gravite": gravite})

    cr = lambda *p: -bal.somme(p)  # produits (crédit +)
    db = lambda *p: bal.somme(p)   # charges (débit +)
    ca = cr("711", "712")
    is_compta = db("670")
    rai = -bal.somme(("6", "7")) + is_compta  # résultat avant impôts
    rn = rai - is_compta

    # --- Cotisation minimale
    base_cm = cr("711", "712", "718", "732", "733", "738", "716", "756", "7586")
    cm = max(round(base_cm * 0.0025, 2), 3000.0)
    ajout("Cotisation minimale", f"Cotisation minimale estimée à 0,25 % de {fr(base_cm)} (minimum 3 000 DH)", cm,
          "Base : comptes 711, 712, 718, 732, 733, 738, 716, 756, 7586 (taux de 0,15 % pour certains produits non appliqué ; "
          "exonération des 36 premiers mois d'exploitation non vérifiée)", "Art. 144-I")

    # --- Impôt sur les sociétés
    penalites = db("6583")
    is_calc = round(max(rai + penalites, 0) * 0.20, 2)
    du = max(is_calc, cm)
    ecart = round(is_compta - du, 2)
    grav = "information" if abs(ecart) <= max(0.05 * du, 1000) else "attention"
    if is_compta + 0.01 < cm:
        grav = "anomalie"
    ajout("Impôt sur les sociétés",
          f"Impôt comptabilisé {fr(is_compta)} ; 20 % du résultat avant impôts augmenté des pénalités : {fr(is_calc)} ; "
          f"impôt dû estimé (le plus élevé avec la cotisation minimale) : {fr(du)}", ecart,
          "Écart = impôt comptabilisé - impôt dû estimé. Un écart s'explique par les autres réintégrations et déductions "
          "de la liasse, ou par un taux de 35 % / 40 %.", "Art. 10-I-C, 11-I, 19-I, 144", grav)
    if is_compta + 0.01 < cm:
        ajout("Impôt sur les sociétés", "Impôt comptabilisé inférieur à la cotisation minimale estimée", cm - is_compta,
              "", "Art. 144-I", "anomalie")

    # --- Réintégrations certaines ou probables
    if penalites:
        ajout("Réintégrations", "Pénalités et amendes fiscales ou pénales (6583) : non déductibles", penalites,
              "À réintégrer en totalité", "Art. 11-I", "attention")
    dons = db("6146", "6586")
    if dons:
        plafond = round(ca * 0.002, 2)
        ajout("Réintégrations", f"Cotisations et dons (6146, 6586) : {fr(dons)} ; plafond de 2 pour mille du chiffre "
              f"d'affaires pour certains bénéficiaires : {fr(plafond)}", dons,
              "Vérifier chaque bénéficiaire : seuls les organismes listés ouvrent droit à déduction",
              "Art. 10-I-B-2°, 11-IV", "attention" if dons > plafond else "information")
    rec = db("6143")
    if rec:
        ajout("Réintégrations", "Déplacements, missions et réceptions (6143) : TVA non déductible, intérêt de l'exploitation "
              "à justifier", rec, "", "Art. 106-I-6°, 11-IV")
    anter = sum(c.net for c in bal if chiffres(c.numero)[:1] == "6" and exercices_anterieurs(c.numero))
    if abs(anter) >= 0.005:
        ajout("Réintégrations", "Charges des exercices antérieurs : déductibles seulement si l'exercice d'origine n'est pas "
              "prescrit et si elles n'y ont pas été déduites", anter, "Comptes 6xx8", "Art. 8-I, 232-I", "attention")

    # --- Contribution sociale de solidarité
    if rn >= 1_000_000:
        taux = 0.015 if rn < 5e6 else 0.025 if rn < 10e6 else 0.035 if rn < 40e6 else 0.05
        ajout("Contribution sociale de solidarité", f"Bénéfice net comptable de {fr(rn)} : contribution due au taux de "
              f"{taux * 100:.1f} %".replace(".", ","), round(rn * taux, 2),
              "Base retenue : résultat net comptable, à confirmer avec la base légale", "Art. 269, 270, 271", "attention")
    else:
        ajout("Contribution sociale de solidarité", f"Bénéfice net comptable de {fr(rn)}, inférieur à 1 000 000 DH : "
              "contribution non due (à confirmer sur la base légale)", None, "", "Art. 269")

    # --- Acomptes
    if bal_n1 is not None:
        is_n1 = bal_n1.somme("670")
        verses = bal.somme("3453", "md")
        grav = "attention" if verses + 0.01 < is_n1 else "information"
        ajout("Acomptes", f"Impôt de l'exercice précédent {fr(is_n1)} : 4 acomptes de 25 % attendus, soit {fr(is_n1)} ; "
              f"débits du compte 3453 dans l'exercice : {fr(verses)}", round(verses - is_n1, 2),
              "Les débits du 3453 peuvent inclure d'autres imputations ; rapprocher avec les bordereaux-avis",
              "Art. 170-I", grav)

    # --- TVA
    tva_fact = bal.somme("4455", "mc")
    if ca:
        taux_app = tva_fact / ca if ca else 0
        ajout("TVA", f"TVA facturée dans l'exercice (crédits du 4455) : {fr(tva_fact)}, soit "
              f"{taux_app * 100:.1f} % du chiffre d'affaires hors taxe".replace(".", ","), tva_fact,
              "Un taux apparent éloigné des taux applicables appelle un rapprochement avec les déclarations (opérations "
              "exonérées, encaissements, avances)", "Art. 108, 110, 111")
    ajout("TVA", "Régime de déclaration : " + ("mensuel (chiffre d'affaires taxable d'au moins 1 000 000 DH)"
                                                if ca >= 1_000_000 else "trimestriel possible (chiffre d'affaires < 1 000 000 DH)"),
          ca, "Sur le chiffre d'affaires comptable de l'exercice", "Art. 108")
    if bal.somme("3456") > 0.005 and bal.somme("4456") < -0.005:
        ajout("TVA", "Crédit de TVA et TVA due coexistent à la clôture", None, "3456, 4456", "Art. 101-2°", "attention")

    # --- Véhicules
    vt = sum(c.net for c in bal if chiffres(c.numero).startswith("2340"))
    if vt > 0.005:
        ajout("Amortissements", f"Matériel de transport brut {fr(vt)} : identifier les véhicules de transport de personnes "
              "(plafond de 400 000 DH TTC par véhicule, TVA non déductible)", vt, "",
              "Art. 10-I-F-1°-b, 106-I-3°", "attention")

    # --- Espèces (grand livre)
    if gl is not None:
        an = gl.a_nouveaux()
        caisse = [l for l in gl.lignes if chiffres(l.compte).startswith("516") and l.journal not in an]
        sorties = [l for l in caisse if l.credit > 5000]
        if sorties:
            ex = "; ".join(f"{l.date} {l.libelle[:30]} {fr(l.credit)}" for l in sorties[:6])
            ajout("Paiements en espèces", f"{len(sorties)} décaissements de caisse de plus de 5 000 DH (ex. : {ex})",
                  round(sum(l.credit for l in sorties), 2),
                  "Au-delà de 5 000 DH par jour et par fournisseur : charge et TVA non déductibles", "Art. 11-II, 106-II",
                  "attention")
        entrees = [l for l in caisse if l.debit >= 20000 and not chiffres(l.contrepartie).startswith(("51", "55"))]
        if entrees:
            ajout("Encaissements en espèces", f"{len(entrees)} encaissements en caisse d'au moins 20 000 DH",
                  round(sum(l.debit for l in entrees), 2), "Ventes réglées en espèces : amende de 6 %", "Art. 193",
                  "attention")
        if not sorties and not entrees:
            ajout("Espèces", "Aucun décaissement de caisse de plus de 5 000 DH ni encaissement d'au moins 20 000 DH",
                  None, "", "Art. 11-II, 193")

    # --- Prescription
    an_ = _annee(exercice)
    if an_:
        ajout("Prescription", f"Exercice {an_} : rectification possible jusqu'au 31/12/{an_ + 4} (exercice clos le 31/12)",
              None, "", "Art. 232-I")
    return K


def echeancier(exercice: str, ca: float = 0.0) -> list[tuple[str, str, str, str]]:
    """(déclaration ou versement, échéance, comptes concernés, article) pour un exercice clos le 31/12."""
    a = _annee(exercice)
    s = (lambda j, m, d=0: date(a + d, m, j).strftime("%d/%m/%Y")) if a else (lambda j, m, d=0: "")
    suiv = "année suivant la clôture"
    return [
        ("Déclaration du résultat fiscal et état des ventes par client", f"avant le {s(31, 3, 1)}" if a else "3 mois après la clôture",
         "Classes 6 et 7, 119", "Art. 20-I"),
        ("Liquidation et versement du reliquat d'impôt sur les sociétés", f"avant le {s(31, 3, 1)}" if a else "3 mois après la clôture",
         "4453, 3453, 670", "Art. 170-IV"),
        ("Contribution sociale de solidarité (si bénéfice ≥ 1 MDH)", f"avant le {s(31, 3, 1)}" if a else "3 mois après la clôture",
         "119", "Art. 270, 271"),
        ("Déclaration des honoraires, commissions, rabais accordés après facturation et loyers soumis à retenue",
         "avec la déclaration du résultat fiscal", "6136, 6131, 7119, 7129, 4427", "Art. 151"),
        ("Déclaration des rémunérations versées à des non-résidents", "avec la déclaration du résultat fiscal",
         "6126, 6135 à 6137, 6141, 6142, 631", "Art. 154"),
        ("Déclaration des traitements et salaires", f"avant le {s(1, 3, 1)}" if a else f"avant le 1er mars de l'{suiv}",
         "617, 443, 4452", "Art. 79"),
        ("Déclaration des produits des actions distribués et des produits de placement à revenu fixe",
         f"avant le {s(1, 4, 1)}" if a else f"avant le 1er avril de l'{suiv}", "4465, 4463, 631", "Art. 152, 153"),
        ("Acomptes d'impôt sur les sociétés de l'exercice suivant (25 % chacun)",
         f"{s(31, 3, 1)}, {s(30, 6, 1)}, {s(30, 9, 1)}, {s(31, 12, 1)}" if a else "fin des 3e, 6e, 9e et 12e mois",
         "3453", "Art. 170-I"),
        ("Minimum de cotisation minimale (3 000 DH) de l'exercice suivant, en un seul versement", f"avant le {s(31, 3, 1)}" if a else
         "avant la fin du 3e mois de l'exercice", "6705, 3453", "Art. 170-I"),
        ("Déclaration et versement de la TVA", "avant le 20 de chaque mois (fin du mois en télédéclaration)"
         if ca >= 1_000_000 else "avant le 20 du mois suivant chaque trimestre", "4455, 4456, 3455, 3456", "Art. 108, 110, 111"),
        ("Versement des retenues à la source (salaires, honoraires, non-résidents, dividendes, intérêts, TVA retenue)",
         "dans le mois suivant chaque paiement", "4452, 443, 4465", "Art. 117, 174"),
        ("Déclaration du prorata de TVA (si opérations taxables et exonérées)", f"avant le {s(1, 3, 1)}" if a else
         "avant le 1er mars", "3455", "Art. 113"),
    ]
