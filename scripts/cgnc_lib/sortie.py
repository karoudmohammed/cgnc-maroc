"""Écriture des états de synthèse et du rapport d'audit dans un classeur Excel."""
from __future__ import annotations

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .etats import ACTIF, CPC, PASSIF, cpc_total
from .plan import intitule

NUM = '#,##0.00;[Red]-#,##0.00;""'
GRAS = Font(bold=True)
TITRE = Font(bold=True, size=13)
FOND_TOTAL = PatternFill("solid", fgColor="D9E1F2")
FOND_RUB = PatternFill("solid", fgColor="F2F2F2")
FOND_ENTETE = PatternFill("solid", fgColor="1F3864")
BLANC = Font(bold=True, color="FFFFFF")
FIN = Side(style="thin", color="BFBFBF")
BORD = Border(left=FIN, right=FIN, top=FIN, bottom=FIN)


class Feuille:
    def __init__(self, wb: Workbook, nom: str, titre: str, sous_titre: str, entetes: list[str], largeurs: list[int]):
        self.ws = wb.create_sheet(nom)
        self.ws["A1"], self.ws["A2"] = titre, sous_titre
        self.ws["A1"].font = TITRE
        self.r = 4
        for i, (h, w) in enumerate(zip(entetes, largeurs), start=1):
            c = self.ws.cell(self.r, i, h)
            c.font, c.fill, c.border = BLANC, FOND_ENTETE, BORD
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            self.ws.column_dimensions[get_column_letter(i)].width = w
        self.n = len(entetes)
        self.ws.freeze_panes = self.ws.cell(self.r + 1, 2)
        self.r += 1

    def ligne(self, valeurs: list, style: str = "", retrait: int = 0):
        for i in range(self.n):
            v = valeurs[i] if i < len(valeurs) else None
            c = self.ws.cell(self.r, i + 1, v)
            c.border = BORD
            if isinstance(v, (int, float)):
                c.number_format = NUM
            if style in ("total", "rubrique"):
                c.font = GRAS
                c.fill = FOND_TOTAL if style == "total" else FOND_RUB
            if i == 0:
                c.alignment = Alignment(indent=retrait, wrap_text=True, vertical="top")
        self.r += 1


def _v(x):
    return None if x is None else round(x, 2)


def ecrire_etats(chemin: str, societe: str, exercice: str, e: dict, e_prec: dict | None, cpc_prec: bool,
                 es: dict, es_prec: dict | None, tf: dict | None, controles: list[tuple], bal, notes: list[str]) -> None:
    wb = Workbook()
    wb.remove(wb.active)
    sous = f"{societe} — Exercice {exercice} — modèle normal (CGNC) — montants en dirhams"

    # ---------------- Bilan actif
    f = Feuille(wb, "Bilan Actif", "BILAN (ACTIF)", sous,
                ["ACTIF", "Brut", "Amortissements et provisions", "Net", "Net exercice précédent"], [58, 18, 18, 18, 18])
    tg = [0.0, 0.0, 0.0, 0.0]
    for (masse, rubriques), nom_total in zip(ACTIF, ("TOTAL I (A+B+C+D+E)", "TOTAL II (F+G+H+I)", "TOTAL III")):
        tm = [0.0, 0.0, 0.0, 0.0]
        for rub, lignes in rubriques:
            vals = []
            for k, lib in lignes:
                a = e["actif"].get(k, {"brut": 0, "amort": 0})
                ap = (e_prec or {}).get("actif", {}).get(k, {"brut": 0, "amort": 0})
                vals.append((lib, a["brut"], a["amort"], a["brut"] - a["amort"], ap["brut"] - ap["amort"]))
            sr = [sum(v[i] for v in vals) for i in range(1, 5)]
            f.ligne([rub] + [_v(x) for x in sr], "rubrique")
            for v in vals:
                f.ligne([v[0]] + [_v(x) for x in v[1:]], retrait=2)
            tm = [a + b for a, b in zip(tm, sr)]
        f.ligne([nom_total] + [_v(x) for x in tm], "total")
        tg = [a + b for a, b in zip(tg, tm)]
    f.ligne(["TOTAL GÉNÉRAL I+II+III"] + [_v(x) for x in tg], "total")

    # ---------------- Bilan passif
    f = Feuille(wb, "Bilan Passif", "BILAN (PASSIF)", sous, ["PASSIF", "Exercice", "Exercice précédent"], [62, 20, 20])
    tg = [0.0, 0.0]
    for (masse, rubriques), nom_total in zip(PASSIF, ("TOTAL I (A+B+C+D+E)", "TOTAL II (F+G+H)", "TOTAL III")):
        tm = [0.0, 0.0]
        for rub, lignes in rubriques:
            vals = [(lib, e["passif"].get(k, 0.0), (e_prec or {}).get("passif", {}).get(k, 0.0)) for k, lib in lignes]
            sr = [sum(v[1] for v in vals), sum(v[2] for v in vals)]
            if rub.startswith("COMPTES DE LIAISON") and not any(sr):
                continue
            f.ligne([rub, _v(sr[0]), _v(sr[1])], "rubrique")
            for v in vals:
                f.ligne([v[0], _v(v[1]), _v(v[2])], retrait=2)
            tm = [a + b for a, b in zip(tm, sr)]
        f.ligne([nom_total, _v(tm[0]), _v(tm[1])], "total")
        tg = [a + b for a, b in zip(tg, tm)]
    f.ligne(["TOTAL GÉNÉRAL I+II+III", _v(tg[0]), _v(tg[1])], "total")
    f.ligne(["(1) Capital personnel débiteur.  (2) Bénéficiaire (+), déficitaire (-)."])

    # ---------------- CPC
    f = Feuille(wb, "CPC", "COMPTE DE PRODUITS ET CHARGES (hors taxes)", sous,
                ["NATURE", "Propres à l'exercice (1)", "Concernant les exercices précédents (2)",
                 "Totaux de l'exercice (3 = 1 + 2)", "Totaux de l'exercice précédent (4)"], [62, 18, 18, 18, 18])
    s, sp = e["soldes"], (e_prec["soldes"] if (e_prec and cpc_prec) else None)
    apres = {"II": [("III", "RÉSULTAT D'EXPLOITATION (I - II)")],
             "V": [("VI", "RÉSULTAT FINANCIER (IV - V)"), ("VII", "RÉSULTAT COURANT (III + VI)")],
             "IX": [("X", "RÉSULTAT NON COURANT (VIII - IX)"), ("XI", "RÉSULTAT AVANT IMPÔTS (VII ± X)")],
             "XII": [("XIII", "RÉSULTAT NET (XI - XII)"), ("XIV", "TOTAL DES PRODUITS (I + IV + VIII)"),
                     ("XV", "TOTAL DES CHARGES (II + V + IX + XII)"), ("XVI", "RÉSULTAT NET (total des produits - total des charges)")]}
    for code, titre, _, lignes in CPC:
        pr = sum(e["cpc"].get(k, {}).get("propre", 0) for k, _ in lignes)
        an = sum(e["cpc"].get(k, {}).get("anterieur", 0) for k, _ in lignes)
        if code != "XII":
            f.ligne([f"{code}  {titre}", _v(pr), _v(an), _v(s[code]), _v(sp[code]) if sp else None], "rubrique")
        for k, lib in lignes:
            v = e["cpc"].get(k, {"propre": 0, "anterieur": 0})
            ligne = [lib if code != "XII" else f"{code}  {titre}", _v(v["propre"]), _v(v["anterieur"]),
                     _v(v["propre"] + v["anterieur"]), _v(cpc_total(e_prec, k)) if sp else None]
            f.ligne(ligne, "rubrique" if code == "XII" else "", retrait=0 if code == "XII" else 2)
            if k == "712":
                f.ligne(["Chiffre d'affaires", None, None, _v(s["CA"]), _v(sp["CA"]) if sp else None], retrait=4)
        for c2, lib in apres.get(code, []):
            cle = "XIII" if c2 == "XVI" else c2
            f.ligne([f"{c2}  {lib}", None, None, _v(s[cle]), _v(sp[cle]) if sp else None], "total")

    # ---------------- ESG
    f = Feuille(wb, "ESG", "ÉTAT DES SOLDES DE GESTION (E.S.G.)", sous, ["", "Exercice", "Exercice précédent"], [66, 20, 20])
    p = es_prec if cpc_prec else None
    g = lambda k: (_v(es[k]), _v(p[k]) if p else None)
    f.ligne(["I. TABLEAU DE FORMATION DES RÉSULTATS (T.F.R.)"], "rubrique")
    tfr = [("1  Ventes de marchandises (en l'état)", "ventes_march", ""), ("2  - Achats revendus de marchandises", "achats_revendus", ""),
           ("I  = MARGE BRUTE SUR VENTES EN L'ÉTAT", "marge_brute", "total"),
           ("II  + PRODUCTION DE L'EXERCICE (3 + 4 + 5)", "production", "total"),
           ("3  Ventes de biens et services produits", "ventes_bs", ""), ("4  Variation de stocks de produits", "var_stocks", ""),
           ("5  Immobilisations produites par l'entreprise pour elle-même", "immo_produites", ""),
           ("III  - CONSOMMATION DE L'EXERCICE (6 + 7)", "consommation", "total"),
           ("6  Achats consommés de matières et fournitures", "achats_consommes", ""), ("7  Autres charges externes", "autres_ch_ext", ""),
           ("IV  = VALEUR AJOUTÉE (I + II - III)", "valeur_ajoutee", "total"),
           ("8  + Subventions d'exploitation", "subv_exp", ""), ("9  - Impôts et taxes", "impots_taxes", ""),
           ("10  - Charges de personnel", "personnel", ""),
           ("V  = EXCÉDENT BRUT D'EXPLOITATION (E.B.E.) ou INSUFFISANCE BRUTE D'EXPLOITATION (I.B.E.)", "ebe", "total"),
           ("11  + Autres produits d'exploitation", "autres_prod", ""), ("12  - Autres charges d'exploitation", "autres_ch", ""),
           ("13  + Reprises d'exploitation ; transferts de charges", "reprises_exp", ""),
           ("14  - Dotations d'exploitation", "dotations_exp", ""),
           ("VI  = RÉSULTAT D'EXPLOITATION (+ ou -)", "res_exploitation", "total"),
           ("VII  ± RÉSULTAT FINANCIER", "res_financier", "total"), ("VIII  = RÉSULTAT COURANT (+ ou -)", "res_courant", "total"),
           ("IX  ± RÉSULTAT NON COURANT", "res_non_courant", "total"), ("15  - Impôts sur les résultats", "impots", ""),
           ("X  = RÉSULTAT NET DE L'EXERCICE (+ ou -)", "res_net", "total")]
    for lib, k, st in tfr:
        f.ligne([lib, *g(k)], st, retrait=0 if st else 2)
    f.ligne([])
    f.ligne(["II. CAPACITÉ D'AUTOFINANCEMENT (C.A.F.) - AUTOFINANCEMENT"], "rubrique")
    d, dp = es["caf_detail"], (p["caf_detail"] if p else None)
    f.ligne(["1  Résultat net de l'exercice : bénéfice (+), perte (-)", *g("res_net")], retrait=2)
    for i, (lib, k) in enumerate([("+ Dotations d'exploitation (1)", "dot_exp"), ("+ Dotations financières (1)", "dot_fin"),
                                  ("+ Dotations non courantes (1)", "dot_nc"), ("- Reprises d'exploitation (2)", "rep_exp"),
                                  ("- Reprises financières (2)", "rep_fin"), ("- Reprises non courantes (2) (3)", "rep_nc")], start=2):
        f.ligne([f"{i}  {lib}", _v(d[k]), _v(dp[k]) if dp else None], retrait=2)
    f.ligne(["8  - Produits des cessions d'immobilisations", *g("pc_immo")], retrait=2)
    f.ligne(["9  + Valeurs nettes d'amortissements des immobilisations cédées", *g("vna_immo")], retrait=2)
    f.ligne(["I  CAPACITÉ D'AUTOFINANCEMENT (C.A.F.)", *g("caf")], "total")
    f.ligne(["10  - Distributions de bénéfices", *g("distributions")], retrait=2)
    f.ligne(["II  AUTOFINANCEMENT", *g("autofinancement")], "total")
    f.ligne(["(1) À l'exclusion des dotations relatives aux actifs et passifs circulants et à la trésorerie."])
    f.ligne(["(2) À l'exclusion des reprises relatives aux actifs et passifs circulants et à la trésorerie."])
    f.ligne(["(3) Y compris reprises sur subventions d'investissement."])

    # ---------------- Tableau de financement
    if tf:
        f = Feuille(wb, "TF", "TABLEAU DE FINANCEMENT DE L'EXERCICE", sous,
                    ["I. SYNTHÈSE DES MASSES DU BILAN", "Exercice (a)", "Exercice précédent (b)",
                     "Variation a - b : emplois (c)", "Variation a - b : ressources (d)"], [62, 18, 18, 18, 18])
        for i, (lib, a, b) in enumerate(tf["synthese"]):
            # ligne de ressources (financement permanent, passif circulant) : hausse = ressource
            ressource = i in (0, 2, 4)  # BFG et trésorerie nette : hausse = emploi
            var = a - b
            emploi = (-var if ressource else var)
            f.ligne([f"{i + 1}  {lib}", _v(a), _v(b), _v(emploi) if emploi > 0 else None,
                     _v(-emploi) if emploi < 0 else None], "total" if i in (2, 5, 6) else "")
        f.ligne([])
        f.ligne(["II. EMPLOIS ET RESSOURCES", "Emplois", "Ressources"], "rubrique")
        R = lambda lib, k, st="", ret=2: f.ligne([lib, None, _v(tf[k])], st, retrait=ret)
        E = lambda lib, k, st="", ret=2: f.ligne([lib, _v(tf[k]), None], st, retrait=ret)
        f.ligne(["I. RESSOURCES STABLES DE L'EXERCICE (FLUX)"], "rubrique")
        R("AUTOFINANCEMENT (A)", "autofinancement", "rubrique", 0)
        R("Capacité d'autofinancement", "caf", ret=4)
        f.ligne(["- Distributions de bénéfices", None, _v(-tf["distributions"])], retrait=4)
        R("CESSIONS ET RÉDUCTIONS D'IMMOBILISATIONS (B)", "cessions", "rubrique", 0)
        R("Cessions d'immobilisations incorporelles", "cess_incorp", ret=4)
        R("Cessions d'immobilisations corporelles", "cess_corp", ret=4)
        R("Cessions d'immobilisations financières", "cess_fin", ret=4)
        R("Récupérations sur créances immobilisées", "recup_creances", ret=4)
        R("AUGMENTATION DES CAPITAUX PROPRES ET ASSIMILÉS (C)", "aug_cp", "rubrique", 0)
        R("Augmentations de capital, apports", "aug_capital", ret=4)
        R("Subventions d'investissement", "subv_invest", ret=4)
        R("AUGMENTATION DES DETTES DE FINANCEMENT (D) (nettes de primes de remboursement)", "aug_dettes", "rubrique", 0)
        R("TOTAL I. RESSOURCES STABLES (A+B+C+D)", "ressources_stables", "total", 0)
        f.ligne(["II. EMPLOIS STABLES DE L'EXERCICE (FLUX)"], "rubrique")
        E("ACQUISITIONS ET AUGMENTATIONS D'IMMOBILISATIONS (E)", "acquisitions", "rubrique", 0)
        E("Acquisitions d'immobilisations incorporelles", "acq_incorp", ret=4)
        E("Acquisitions d'immobilisations corporelles", "acq_corp", ret=4)
        E("Acquisitions d'immobilisations financières", "acq_fin", ret=4)
        E("Augmentation des créances immobilisées", "aug_creances", ret=4)
        E("REMBOURSEMENT DES CAPITAUX PROPRES (F)", "remb_capitaux", "rubrique", 0)
        E("REMBOURSEMENT DES DETTES DE FINANCEMENT (G)", "remb_dettes", "rubrique", 0)
        E("EMPLOIS EN NON-VALEURS (H)", "non_valeurs", "rubrique", 0)
        E("TOTAL II. EMPLOIS STABLES (E+F+G+H)", "emplois_stables", "total", 0)
        vb, vt = tf["var_bfg"], tf["var_tresorerie"]
        f.ligne(["III. VARIATION DU BESOIN DE FINANCEMENT GLOBAL (B.F.G.)", _v(vb) if vb > 0 else None,
                 _v(-vb) if vb < 0 else None], "rubrique")
        f.ligne(["IV. VARIATION DE LA TRÉSORERIE", _v(vt) if vt > 0 else None, _v(-vt) if vt < 0 else None], "rubrique")
        te = tf["emplois_stables"] + max(vb, 0) + max(vt, 0)
        tr = tf["ressources_stables"] + max(-vb, 0) + max(-vt, 0)
        f.ligne(["TOTAL GÉNÉRAL", _v(te), _v(tr)], "total")
        f.ligne([f"Écart emplois - ressources à analyser : {te - tr:,.2f}" if abs(te - tr) > 0.01
                 else "Emplois = ressources."])
        f.ligne([f"Flux de la partie II calculés d'après : {tf['source']}."])

    # ---------------- Contrôles
    f = Feuille(wb, "Contrôles", "CONTRÔLES DE COHÉRENCE DES ÉTATS", sous,
                ["Contrôle", "Valeur 1", "Valeur 2", "Écart", "Résultat"], [62, 18, 18, 16, 12])
    for lib, a, b in controles:
        ec = round(a - b, 2)
        f.ligne([lib, _v(a), _v(b), ec if ec else 0, "OK" if abs(ec) <= 0.01 else "ÉCART"],
                "" if abs(ec) <= 0.01 else "total")
    for n in notes:
        f.ligne([n])

    # ---------------- Affectation des comptes
    f = Feuille(wb, "Affectation", "AFFECTATION DE CHAQUE COMPTE", sous,
                ["Compte", "Intitulé (balance)", "État", "Poste", "Ligne de l'état", "Colonne", "Montant"],
                [16, 38, 14, 8, 46, 26, 18])
    libs = {k: l for _, rub in ACTIF + PASSIF for _, ls in rub for k, l in ls}
    libs.update({k: l for *_, ls in CPC for k, l in ls})
    for num, lib, etat, ligne, col, montant in e["trace"]:
        f.ligne([num, lib, etat, ligne, libs.get(ligne, intitule(ligne)), col, _v(montant)])

    f = Feuille(wb, "Reclassements", "COMPTES RECLASSÉS OU CLASSÉS PAR DÉFAUT", sous,
                ["Compte", "Intitulé", "Solde (débit +)", "Ligne retenue", "Motif"], [16, 40, 18, 46, 50])
    for num, lib, net, ligne in e["reclassements"]:
        f.ligne([num, lib, _v(net), libs.get(ligne, ligne), "Solde inverse du sens normal : présenté de l'autre côté du bilan"])
    for num, lib, net, ligne in e["defauts"]:
        f.ligne([num, lib, _v(net), libs.get(ligne, ligne), "Poste absent du modèle normal : classé par défaut, à vérifier"])
    for num, lib, net in e["hors_bilan"]:
        f.ligne([num, lib, _v(net), "(aucune)", "Compte hors classes 1 à 7 : non repris dans les états"])

    # ---------------- Balances au format de la liasse (8 colonnes)
    for nom, b in (("Balance N", bal),):
        ws = wb.create_sheet(nom)
        ws.append(["N° compte", "Libellé du compte", "Débit N-1", "Crédit N-1", "Débit N", "Crédit N",
                   "Solde Débit N", "Solde Crédit N"])
        for c in b:
            ws.append([c.numero, c.libelle, c.od or None, c.oc or None, c.md or None, c.mc or None,
                       c.sd or None, c.sc or None])
        for col, w in zip("ABCDEFGH", (16, 40, 16, 16, 16, 16, 16, 16)):
            ws.column_dimensions[col].width = w
    wb.save(chemin)


def ecrire_audit(chemin: str, societe: str, exercice: str, constats: list[dict], risques: list[dict],
                 journaux: dict | None) -> None:
    wb = Workbook()
    wb.remove(wb.active)
    sous = f"{societe} — Exercice {exercice}"
    ordre = {"anomalie": 0, "attention": 1, "information": 2}
    f = Feuille(wb, "Synthèse", "AUDIT DE COHÉRENCE CGNC — SYNTHÈSE", sous, ["Rubrique", "Nombre"], [60, 14])
    for g in ("anomalie", "attention", "information"):
        f.ligne([f"Incohérences — {g}", sum(1 for c in constats if c["gravite"] == g)])
    for niv in ("élevé", "moyen", "faible"):
        f.ligne([f"Comptes à risque par nature — risque {niv}", sum(1 for r in risques if r["niveau"] == niv)])
    f.ligne(["Les risques sont signalés selon la nature du compte, quel que soit son montant."])

    f = Feuille(wb, "Incohérences", "INCOHÉRENCES RELEVÉES", sous,
                ["Réf.", "Gravité", "Constat", "Comptes ou écritures concernés", "Montant", "À vérifier dans Houjja"],
                [8, 13, 60, 50, 16, 46])
    for c in sorted(constats, key=lambda c: (ordre[c["gravite"]], c["ref"])):
        f.ligne([c["ref"], c["gravite"], c["constat"], c.get("comptes", ""), _v(c.get("montant")), c.get("houjja", "")],
                "total" if c["gravite"] == "anomalie" else "")
    f = Feuille(wb, "Risques par nature", "COMPTES À RISQUE PAR NATURE", sous,
                ["Niveau", "Compte", "Intitulé", "Solde (débit +)", "Mouvements débit", "Mouvements crédit",
                 "Nature du risque", "Diligence proposée", "À vérifier dans Houjja"],
                [9, 15, 34, 16, 16, 16, 52, 52, 44])
    niv = {"élevé": 0, "moyen": 1, "faible": 2}
    for r in sorted(risques, key=lambda r: (niv[r["niveau"]], r["compte"])):
        f.ligne([r["niveau"], r["compte"], r["libelle"], _v(r["solde"]), _v(r["md"]), _v(r["mc"]), r["risque"],
                 r["diligence"], r["houjja"]], "total" if r["niveau"] == "élevé" else "")
    if journaux:
        f = Feuille(wb, "Journaux", "JOURNAUX — RÔLE DÉDUIT DU CONTENU", sous,
                    ["Journal", "Rôle déduit", "Lignes", "Du", "Au", "Débit", "Crédit"], [14, 24, 10, 14, 14, 18, 18])
        for j, p in sorted(journaux.items()):
            f.ligne([j, p["role"], p["lignes"], str(p["du"] or ""), str(p["au"] or ""), p["debit"], p["credit"]])
        f.ligne(["Le rôle vient des comptes mouvementés, pas du code du journal. Corrigez-le si besoin (--journal-an)."])
    wb.save(chemin)
