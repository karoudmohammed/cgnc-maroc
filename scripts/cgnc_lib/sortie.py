"""Écriture des états de synthèse et du rapport d'audit dans des classeurs Excel lisibles."""
from __future__ import annotations

import re
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from . import analytique as AN
from .etats import ACTIF, CPC, PASSIF, cpc_total
from .plan import intitule

NUM = '#,##0.00;[Red]-#,##0.00;"–"'
NUM0 = '#,##0.00;[Red]-#,##0.00;0.00'
PCT = '0.0%;[Red]-0.0%;"–"'
JOURS = '0" j";[Red]-0" j";"–"'
FOIS = '0.00" x";[Red]-0.00" x";"–"'

BLEU = "1F3864"
POLICE = "Calibri"
TITRE = Font(name=POLICE, bold=True, size=15, color=BLEU)
SOUS = Font(name=POLICE, italic=True, size=10, color="595959")
TEXTE = Font(name=POLICE, size=10)
GRAS = Font(name=POLICE, size=10, bold=True)
BLANC = Font(name=POLICE, size=10, bold=True, color="FFFFFF")
NOTE = Font(name=POLICE, size=9, italic=True, color="595959")
LIEN = Font(name=POLICE, size=10, color="0563C1", underline="single")
FOND = {"entete": PatternFill("solid", fgColor=BLEU), "total": PatternFill("solid", fgColor="D9E1F2"),
        "rubrique": PatternFill("solid", fgColor="F2F2F2"), "section": PatternFill("solid", fgColor="DDEBF7"),
        "rouge": PatternFill("solid", fgColor="F8CBAD"), "orange": PatternFill("solid", fgColor="FFE699"),
        "vert": PatternFill("solid", fgColor="E2EFDA"), "bleu": PatternFill("solid", fgColor="DDEBF7")}
FIN = Side(style="thin", color="BFBFBF")
BORD = Border(left=FIN, right=FIN, top=FIN, bottom=FIN)

GRAVITE = {"anomalie": ("Anomalie", "rouge"), "attention": ("À vérifier", "orange"), "information": ("Information", "bleu")}
NIVEAU = {"élevé": ("Élevé", "rouge"), "moyen": ("Moyen", "orange"), "faible": ("Faible", "vert")}
SIGNAL = {"À expliquer": "orange", "Nouveau": "bleu", "Disparu": "bleu", "Sens inversé": "rouge"}


def _v(x):
    return None if x is None else round(x, 2)


class Feuille:
    """Feuille avec titre, sous-titre, texte d'introduction et tableau à en-tête figé."""

    def __init__(self, wb: Workbook, nom: str, titre: str, sous_titre: str, entetes: list[str], largeurs: list[int],
                 intro: str = "", filtre: bool = False, enroule: tuple[int, ...] = ()):
        self.ws = wb.create_sheet(nom)
        self.ws.sheet_view.showGridLines = False
        self.n = len(entetes)
        self.enroule = set(enroule)
        self.filtre = filtre
        self.ws["A1"], self.ws["A2"] = titre, sous_titre
        self.ws["A1"].font, self.ws["A2"].font = TITRE, SOUS
        self.r = 3
        if intro:
            self._fusion(self.r, intro, NOTE, hauteur=15 * max(1, len(intro) // 150 + 1))
            self.r += 1
        self.r += 1
        self.entete = self.r
        for i, (h, w) in enumerate(zip(entetes, largeurs), start=1):
            c = self.ws.cell(self.r, i, h)
            c.font, c.fill, c.border = BLANC, FOND["entete"], BORD
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            self.ws.column_dimensions[get_column_letter(i)].width = w
        self.ws.row_dimensions[self.r].height = 30
        self.ws.freeze_panes = self.ws.cell(self.r + 1, 2)
        self.r += 1
        ps = self.ws.page_setup
        ps.orientation, ps.fitToWidth, ps.fitToHeight = "landscape", 1, 0
        self.ws.sheet_properties.pageSetUpPr.fitToPage = True
        self.ws.print_title_rows = f"{self.entete}:{self.entete}"

    def _fusion(self, r, texte, police, fond=None, hauteur=None):
        c = self.ws.cell(r, 1, texte)
        c.font = police
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if fond:
            for i in range(1, self.n + 1):
                self.ws.cell(r, i).fill = fond
        self.ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=max(self.n, 1))
        if hauteur:
            self.ws.row_dimensions[r].height = hauteur

    def ligne(self, valeurs: list, style: str = "", retrait: int = 0, formats: dict | None = None,
              fonds: dict | None = None):
        for i in range(self.n):
            v = valeurs[i] if i < len(valeurs) else None
            c = self.ws.cell(self.r, i + 1, v)
            c.border, c.font = BORD, TEXTE
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                c.number_format = (formats or {}).get(i, NUM)
            if style in ("total", "rubrique"):
                c.font = GRAS
                c.fill = FOND[style]
            if fonds and i in fonds and fonds[i]:
                c.fill = FOND[fonds[i]]
            if i == 0:
                c.alignment = Alignment(indent=retrait, wrap_text=True, vertical="top")
            elif i in self.enroule:
                c.alignment = Alignment(wrap_text=True, vertical="top")
            else:
                c.alignment = Alignment(vertical="top")
        self.r += 1

    def section(self, texte: str):
        self._fusion(self.r, texte, GRAS, FOND["section"])
        self.r += 1

    def note(self, texte: str):
        self._fusion(self.r, texte, NOTE, hauteur=15 * max(1, len(texte) // 160 + 1))
        self.r += 1

    def vide(self):
        self.r += 1

    def fin(self):
        if self.filtre and self.r - 1 > self.entete:
            self.ws.auto_filter.ref = f"A{self.entete}:{get_column_letter(self.n)}{self.r - 1}"


def _sommaire(wb: Workbook, titre: str, societe: str, exercice: str, chiffres: list[tuple], feuilles: list[tuple],
              messages: list[str], lecture: list[str]):
    ws = wb.create_sheet("Sommaire", 0)
    ws.sheet_view.showGridLines = False
    for col, w in zip("ABCDE", (58, 20, 20, 18, 12)):
        ws.column_dimensions[col].width = w
    ws["A1"] = titre
    ws["A1"].font = TITRE
    ws["A2"] = f"{societe} — exercice {exercice}"
    ws["A2"].font = Font(name=POLICE, size=12, bold=True)
    ws["A3"] = f"Établi le {datetime.now():%d/%m/%Y}. Montants en dirhams."
    ws["A3"].font = SOUS
    r = 5
    if chiffres:
        for i, h in enumerate(["Chiffres clés", "Exercice", "Exercice précédent", "Variation", "Variation %"], start=1):
            c = ws.cell(r, i, h)
            c.font, c.fill, c.border = BLANC, FOND["entete"], BORD
            c.alignment = Alignment(horizontal="center")
        r += 1
        for lib, a, b in chiffres:
            v, rel, _ = AN.variation(a, b)
            for i, x in enumerate([lib, _v(a), _v(b), _v(v), rel], start=1):
                c = ws.cell(r, i, x)
                c.border, c.font = BORD, TEXTE
                if i in (2, 3, 4):
                    c.number_format = NUM
                if i == 5:
                    c.number_format = PCT
            r += 1
        r += 1
    if messages:
        ws.cell(r, 1, "À retenir").font = Font(name=POLICE, size=12, bold=True, color=BLEU)
        r += 1
        for m in messages:
            ws.cell(r, 1, "•  " + m).font = TEXTE
            ws.cell(r, 1).alignment = Alignment(wrap_text=True, vertical="top")
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
            ws.row_dimensions[r].height = 15 * max(1, len(m) // 120 + 1)
            r += 1
        r += 1
    ws.cell(r, 1, "Contenu du classeur").font = Font(name=POLICE, size=12, bold=True, color=BLEU)
    r += 1
    for nom, desc in feuilles:
        c = ws.cell(r, 1, nom)
        c.hyperlink, c.font = f"#'{nom}'!A1", LIEN
        c.alignment = Alignment(vertical="top")
        ws.cell(r, 2, desc).font = TEXTE
        ws.cell(r, 2).alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
        ws.row_dimensions[r].height = 15 * max(1, len(desc) // 88 + 1)
        r += 1
    r += 1
    ws.cell(r, 1, "Comment lire ce classeur").font = Font(name=POLICE, size=12, bold=True, color=BLEU)
    r += 1
    for m in lecture:
        ws.cell(r, 1, "•  " + m).font = TEXTE
        ws.cell(r, 1).alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
        ws.row_dimensions[r].height = 15 * max(1, len(m) // 120 + 1)
        r += 1


# ====================================================================== ÉTATS DE SYNTHÈSE
def ecrire_etats(chemin: str, societe: str, exercice: str, e: dict, e_prec: dict | None, cpc_prec: bool,
                 es: dict, es_prec: dict | None, tf: dict | None, controles: list[tuple], bal, notes: list[str],
                 bal_n1=None, ratios: dict | None = None) -> None:
    wb = Workbook()
    wb.remove(wb.active)
    sous = f"{societe} — exercice {exercice} — modèle normal du CGNC — montants en dirhams"

    # ---------------- Bilan actif
    f = Feuille(wb, "Bilan Actif", "Bilan — actif", sous,
                ["Actif", "Brut", "Amortissements et provisions", "Net", "Net exercice précédent"], [58, 18, 18, 18, 18])
    tg = [0.0, 0.0, 0.0, 0.0]
    for (masse, rubriques), nom_total in zip(ACTIF, ("TOTAL I (A+B+C+D+E)", "TOTAL II (F+G+H+I)", "TOTAL III")):
        tm = [0.0, 0.0, 0.0, 0.0]
        f.section(masse)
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
    f.ligne(["TOTAL GÉNÉRAL I + II + III"] + [_v(x) for x in tg], "total")
    if not e_prec:
        f.note("Pas de comparatif : ni balance N-1 ni soldes d'ouverture.")

    # ---------------- Bilan passif
    f = Feuille(wb, "Bilan Passif", "Bilan — passif", sous, ["Passif", "Exercice", "Exercice précédent"], [62, 20, 20])
    tg = [0.0, 0.0]
    for (masse, rubriques), nom_total in zip(PASSIF, ("TOTAL I (A+B+C+D+E)", "TOTAL II (F+G+H)", "TOTAL III")):
        tm = [0.0, 0.0]
        f.section(masse)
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
    f.ligne(["TOTAL GÉNÉRAL I + II + III", _v(tg[0]), _v(tg[1])], "total")
    f.note("(1) Capital personnel débiteur.  (2) Bénéficiaire (+), déficitaire (-).")

    # ---------------- CPC
    f = Feuille(wb, "CPC", "Compte de produits et charges (hors taxes)", sous,
                ["Nature", "Propres à l'exercice (1)", "Concernant les exercices précédents (2)",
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
                f.ligne(["dont chiffre d'affaires", None, None, _v(s["CA"]), _v(sp["CA"]) if sp else None], retrait=4)
        for c2, lib in apres.get(code, []):
            cle = "XIII" if c2 == "XVI" else c2
            f.ligne([f"{c2}  {lib}", None, None, _v(s[cle]), _v(sp[cle]) if sp else None], "total")
    if not sp:
        f.note("Colonne de l'exercice précédent vide : fournissez la balance N-1 pour la remplir.")

    # ---------------- ESG
    f = Feuille(wb, "ESG", "État des soldes de gestion", sous, ["", "Exercice", "Exercice précédent"], [70, 20, 20])
    p = es_prec if cpc_prec else None
    g = lambda k: (_v(es[k]), _v(p[k]) if p else None)
    f.section("I. TABLEAU DE FORMATION DES RÉSULTATS (T.F.R.)")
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
    f.vide()
    f.section("II. CAPACITÉ D'AUTOFINANCEMENT (C.A.F.) — AUTOFINANCEMENT")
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
    f.note("(1) À l'exclusion des dotations relatives aux actifs et passifs circulants et à la trésorerie.  "
           "(2) À l'exclusion des reprises relatives aux actifs et passifs circulants et à la trésorerie.  "
           "(3) Y compris reprises sur subventions d'investissement.")

    # ---------------- Tableau de financement
    if tf:
        f = Feuille(wb, "Tableau de financement", "Tableau de financement de l'exercice", sous,
                    ["I. Synthèse des masses du bilan", "Exercice (a)", "Exercice précédent (b)",
                     "Variation a - b : emplois (c)", "Variation a - b : ressources (d)"], [62, 18, 18, 18, 18])
        for i, (lib, a, b) in enumerate(tf["synthese"]):
            ressource = i in (0, 2, 4)
            var = a - b
            emploi = (-var if ressource else var)
            f.ligne([f"{i + 1}  {lib}", _v(a), _v(b), _v(emploi) if emploi > 0 else None,
                     _v(-emploi) if emploi < 0 else None], "total" if i in (2, 5, 6) else "")
        f.vide()
        f.ligne(["II. Emplois et ressources", "Emplois", "Ressources"], "rubrique")
        R = lambda lib, k, st="", ret=2: f.ligne([lib, None, _v(tf[k])], st, retrait=ret)
        E = lambda lib, k, st="", ret=2: f.ligne([lib, _v(tf[k]), None], st, retrait=ret)
        f.section("I. RESSOURCES STABLES DE L'EXERCICE (FLUX)")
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
        f.section("II. EMPLOIS STABLES DE L'EXERCICE (FLUX)")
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
        f.note(f"Écart emplois - ressources à analyser : {te - tr:,.2f}" if abs(te - tr) > 0.01 else "Emplois = ressources.")
        f.note(f"Flux de la partie II calculés d'après : {tf['source']}.")

    # ---------------- Revue analytique
    cpc_n1 = bool(e_prec and cpc_prec)
    f = Feuille(wb, "Revue analytique", "Revue analytique — variations entre exercices", sous,
                ["Poste", "Exercice", "Exercice précédent", "Variation", "Variation %", "Signal", "Explication obtenue"],
                [58, 17, 17, 17, 11, 13, 44],
                intro="Signal « À expliquer » : variation d'au moins 20 % ; « Nouveau » / « Disparu » : poste sans solde "
                      "sur l'un des deux exercices ; « Sens inversé » : le solde change de signe. Le seuil est relatif, "
                      "jamais un montant. Complétez la dernière colonne avec l'explication obtenue de l'entreprise.",
                enroule=(6,))
    rv = lambda lib, a, b, st="", ret=0: _ligne_var(f, lib, a, b, st, ret)
    for titre, lignes in AN.lignes_etats(e, e_prec, cpc_prec):
        f.section(titre)
        for lib, a, b, st in lignes:
            rv(lib, a, b, st, 0 if st else 2)
        f.vide()
    f.section("SOLDES DE GESTION ET AUTOFINANCEMENT")
    for lib, a, b, st in AN.lignes_esg(es, es_prec if cpc_prec else None, s["CA"], sp["CA"] if sp else None):
        rv(lib, a, b, st, 0 if st else 2)
    f.vide()
    f.note("Les ratios, avec les comptes qui les fondent et leur lecture, sont dans l'onglet « Ratios ».")
    f.fin()
    if ratios:
        from . import ratios as RA
        RA.feuille(wb, sous, ratios)

    f = Feuille(wb, "Variations par compte", "Revue analytique — variations par compte", sous,
                ["Compte", "Intitulé", "Solde exercice (débit +)", "Solde exercice précédent (débit +)", "Variation",
                 "Variation %", "Signal", "Explication obtenue"], [15, 40, 18, 18, 17, 11, 13, 40],
                intro=("Exercice précédent : " + ("solde de clôture de la balance N-1." if bal_n1 is not None else
                       "solde d'ouverture de la balance (classes 1 à 5 seulement ; classes 6 et 7 sans comparatif).")
                       + " Les soldes sont signés : débiteur positif, créditeur négatif."), filtre=True, enroule=(7,))
    for num, lib, a, b in AN.lignes_comptes(bal, bal_n1):
        v, rel, sig = AN.variation(a, b)
        f.ligne([num, lib, _v(a), _v(b), _v(v), rel, sig, ""], formats={5: PCT}, fonds={6: SIGNAL.get(sig)})
    f.fin()

    # ---------------- Contrôles
    f = Feuille(wb, "Contrôles", "Contrôles de cohérence des états", sous,
                ["Contrôle", "Valeur 1", "Valeur 2", "Écart", "Résultat"], [62, 18, 18, 16, 14])
    for lib, a, b in controles:
        ec = round(a - b, 2)
        ok = abs(ec) <= 0.01
        f.ligne([lib, _v(a), _v(b), ec if ec else 0, "Conforme" if ok else "Écart"], formats={3: NUM0},
                fonds={4: "vert" if ok else "rouge"})
    if notes:
        f.vide()
        f.section("Remarques")
        for n in notes:
            f.note(n)

    # ---------------- Affectation des comptes
    f = Feuille(wb, "Affectation des comptes", "Ligne des états retenue pour chaque compte", sous,
                ["Compte", "Intitulé (balance)", "État", "Poste", "Ligne de l'état", "Colonne", "Montant"],
                [16, 38, 14, 8, 46, 26, 18], filtre=True)
    libs = {k: l for _, rub in ACTIF + PASSIF for _, ls in rub for k, l in ls}
    libs.update({k: l for *_, ls in CPC for k, l in ls})
    for num, lib, etat, ligne, col, montant in e["trace"]:
        f.ligne([num, lib, etat, ligne, libs.get(ligne, intitule(ligne)), col, _v(montant)])
    f.fin()

    f = Feuille(wb, "Reclassements", "Comptes reclassés ou classés par défaut", sous,
                ["Compte", "Intitulé", "Solde (débit +)", "Ligne retenue", "Motif"], [16, 40, 18, 46, 50], enroule=(4,))
    for num, lib, net, ligne in e["reclassements"]:
        f.ligne([num, lib, _v(net), libs.get(ligne, ligne), "Solde inverse du sens normal : présenté de l'autre côté du bilan"])
    for num, lib, net, ligne in e["defauts"]:
        f.ligne([num, lib, _v(net), libs.get(ligne, ligne), "Poste absent du modèle normal : classé par défaut, à vérifier"])
    for num, lib, net in e["hors_bilan"]:
        f.ligne([num, lib, _v(net), "(aucune)", "Compte hors classes 1 à 7 : non repris dans les états"])
    if not (e["reclassements"] or e["defauts"] or e["hors_bilan"]):
        f.note("Aucun compte reclassé ni classé par défaut : chaque compte a trouvé sa ligne naturelle.")

    # ---------------- Balances au format de la liasse (8 colonnes)
    for nom, b in (("Balance N", bal),) + ((("Balance N-1", bal_n1),) if bal_n1 is not None else ()):
        ws = wb.create_sheet(nom)
        ws.append(["N° compte", "Libellé du compte", "Débit N-1", "Crédit N-1", "Débit N", "Crédit N",
                   "Solde Débit N", "Solde Crédit N"])
        for c in b:
            ws.append([c.numero, c.libelle, c.od or None, c.oc or None, c.md or None, c.mc or None,
                       c.sd or None, c.sc or None])
        for col, w in zip("ABCDEFGH", (16, 40, 16, 16, 16, 16, 16, 16)):
            ws.column_dimensions[col].width = w
        for cell in ws[1]:
            cell.font, cell.fill = BLANC, FOND["entete"]
        for row in ws.iter_rows(min_row=2, min_col=3, max_col=8):
            for cell in row:
                cell.number_format = NUM
        ws.freeze_panes = "C2"

    # ---------------- Sommaire
    m, m1 = e["masses"], (e_prec or {}).get("masses")
    s1 = sp
    chiffres = [("Total du bilan", m["total_actif"], m1["total_actif"] if m1 else None),
                ("Capitaux propres", m["capitaux_propres"], m1["capitaux_propres"] if m1 else None),
                ("Chiffre d'affaires", s["CA"], s1["CA"] if s1 else None),
                ("Valeur ajoutée", es["valeur_ajoutee"], es_prec["valeur_ajoutee"] if (es_prec and cpc_prec) else None),
                ("Excédent brut d'exploitation", es["ebe"], es_prec["ebe"] if (es_prec and cpc_prec) else None),
                ("Résultat d'exploitation", s["III"], s1["III"] if s1 else None),
                ("Résultat net", s["XIII"], s1["XIII"] if s1 else None),
                ("Capacité d'autofinancement", es["caf"], es_prec["caf"] if (es_prec and cpc_prec) else None)]
    ko = [lib for lib, a, b in controles if abs(a - b) > 0.01]
    messages = [f"{len(controles) - len(ko)} contrôles de cohérence sur {len(controles)} sont conformes."
                + (" Écarts : " + " ; ".join(ko) + "." if ko else "")]
    nb_sig = sum(1 for _, _, a, b in AN.lignes_comptes(bal, bal_n1) if AN.variation(a, b)[2])
    if bal_n1 is not None or bal.ouverture_connue:
        messages.append(f"{nb_sig} comptes présentent une variation à expliquer (voir « Variations par compte »).")
    messages += notes[:4]
    feuilles = [("Bilan Actif", "Actif au format du modèle normal, brut, amortissements et provisions, net, net N-1."),
                ("Bilan Passif", "Passif au format du modèle normal, exercice et exercice précédent."),
                ("CPC", "Compte de produits et charges, avec la colonne des opérations des exercices précédents."),
                ("ESG", "Soldes de gestion et capacité d'autofinancement.")]
    if tf:
        feuilles.append(("Tableau de financement", "Synthèse des masses du bilan, emplois et ressources de l'exercice."))
    feuilles += [("Revue analytique", "Variations N / N-1 des postes du bilan et du CPC et des soldes de gestion."),
                 ("Ratios", "Structure, liquidité, rotations, rentabilité et fiscalité, exercice et exercice précédent, avec "
                            "les comptes retenus et la lecture de chaque ratio."),
                 ("Variations par compte", "Variation de chaque compte entre les deux exercices, avec filtre sur le signal."),
                 ("Contrôles", "Concordances entre les états (actif = passif, résultat du bilan = résultat du CPC, etc.)."),
                 ("Affectation des comptes", "Pour chaque compte, la ligne et la colonne des états où il est repris."),
                 ("Reclassements", "Comptes présentés de l'autre côté du bilan ou classés sur une ligne par défaut."),
                 ("Balance N", "Balance au format des feuilles « Balance N » de la liasse fiscale (8 colonnes).")]
    if bal_n1 is not None:
        feuilles.append(("Balance N-1", "Balance de l'exercice précédent, au même format."))
    _sommaire(wb, "États de synthèse", societe, exercice, chiffres, feuilles, messages,
              ["Les montants sont en dirhams ; un tiret signale un montant nul ; les montants négatifs sont en rouge.",
               "Lignes grisées : rubriques ; lignes bleutées : totaux.",
               "Les états sont calculés à partir de la balance : modifiez la balance, pas les états, puis relancez l'outil."])
    wb.save(chemin)


def _ligne_var(f: Feuille, lib, a, b, st="", ret=0):
    v, rel, sig = AN.variation(a, b)
    f.ligne([lib, _v(a), _v(b), _v(v), rel, sig, ""], st, retrait=ret, formats={4: PCT},
            fonds={5: SIGNAL.get(sig)} if not st else None)


# ====================================================================== AUDIT
def ecrire_audit(chemin: str, societe: str, exercice: str, constats: list[dict], risques: list[dict],
                 journaux: dict | None, fiscaux: list[dict] | None = None, ctl_fiscaux: list[dict] | None = None,
                 echeances: list[tuple] | None = None, bal=None, bal_n1=None, profil_gl: dict | None = None,
                 anomalies_gl: dict | None = None, trace: dict | None = None, revue: dict | None = None,
                 suivi: dict | None = None, notes_secteur: list[str] | None = None, limites: list[str] | None = None,
                 liasse: dict | None = None, ratios: dict | None = None) -> dict:
    """Classeur de revue. Rend la liste unifiée des points et le total des écritures proposées (pour la note de synthèse)."""
    from . import classeur as K
    wb = Workbook()
    wb.remove(wb.active)
    sous = f"{societe} — exercice {exercice}".strip(" —")
    suivi = suivi or {"points": {}, "propositions": {}}
    liens = {}
    if anomalies_gl is not None:
        K.feuille_inhabituelles(wb, sous, anomalies_gl, liens)
        K.feuille_statistiques(wb, sous, profil_gl, anomalies_gl, liens)
    for extra in (liasse, ratios):
        if extra:
            revue = dict(revue or {})
            revue["constats"] = list(revue.get("constats", [])) + extra["constats"]
            revue["demandes"] = list(revue.get("demandes", [])) + [d for d in extra["demandes"] if not any(
                d["piece"] == x["piece"] for x in revue.get("demandes", []))]
    pts = K.points_unifies(constats, anomalies_gl, ctl_fiscaux, revue, liens)
    demandes = (revue or {}).get("demandes", [])
    props = (revue or {}).get("propositions", [])

    K.feuille_points(wb, sous, pts, suivi["points"])
    K.feuille_demandes(wb, sous, demandes)
    total_prop = K.feuille_propositions(wb, sous, props, suivi["propositions"])
    if revue:
        K.feuille_banque(wb, sous, revue.get("rapprochements", []))
        K.feuille_tva(wb, sous, revue.get("tva", []))
        K.feuille_paie(wb, sous, revue.get("paie", []))
        K.feuille_agee(wb, sous, revue.get("balance_agee", []))
        K.feuille_liees(wb, sous, revue.get("parties_liees"))
        K.feuille_immos(wb, sous, revue.get("immobilisations", []))
    K.feuille_liasse(wb, sous, liasse)
    from . import ratios as RA
    RA.feuille(wb, sous, ratios)

    niv = {"élevé": 0, "moyen": 1, "faible": 2}
    f = Feuille(wb, "Comptes sensibles", "Comptes sensibles par nature", sous,
                ["Niveau", "Compte", "Intitulé", "Solde d'ouverture (débit +)", "Mouvements débit", "Mouvements crédit",
                 "Solde de clôture (débit +)", "Solde N-1", "Part du solde venant de N-1", "Origine du solde",
                 "Pourquoi ce compte est sensible", "Travail à faire"],
                [9, 14, 32, 16, 16, 16, 16, 16, 14, 34, 50, 50], filtre=True, enroule=(2, 9, 10, 11),
                intro="Le niveau tient à la nature du compte, pas à son montant : un petit solde sur un compte d'attente reste "
                      "sensible. La part venant de N-1 suppose que les mouvements qui réduisent le solde apurent d'abord "
                      "l'ancien solde.")
    for r in sorted(risques, key=lambda r: (niv[r["niveau"]], r["compte"])):
        lib, fond = NIVEAU[r["niveau"]]
        lien = r.get("lien_n1", "")
        f.ligne([lib, r["compte"], r["libelle"], _v(r.get("ouverture")), _v(r["md"]), _v(r["mc"]), _v(r["solde"]),
                 _v(r.get("solde_n1")), _v(r.get("part_n1")), lien, r["risque"], r["diligence"]],
                fonds={0: fond, 9: "orange" if lien.startswith(("Oui", "En partie", "Anomalie")) else None}, formats={8: PCT})
    f.fin()

    if fiscaux:
        f = Feuille(wb, "Fiscal et juridique par compte", "Incidences fiscales et juridiques par compte", sous,
                    ["Compte", "Intitulé", "Mouvements débit", "Mouvements crédit", "Solde de clôture (débit +)", "Impôt ou domaine",
                     "Ce que le compte a enregistré", "Risque", "Déclarations et formalités", "Textes"],
                    [12, 28, 15, 15, 15, 16, 40, 58, 46, 22], filtre=True, enroule=(1, 5, 6, 7, 8, 9),
                    intro="Un compte n'est repris que si l'opération qui crée le risque s'est produite (compte débité, crédité, "
                          "solde débiteur ou créditeur). Quand la loi interdit une opération, la règle de droit l'emporte sur "
                          "le traitement fiscal. Textes : Code général des impôts, édition 2026 ; lois sur les sociétés.")
        for r in fiscaux:
            f.ligne([r["compte"], r["libelle"], _v(r["md"]), _v(r["mc"]), _v(r["solde"]), r["impot"], r["fait"],
                     r["risque"], r["declarations"], r["articles"]])
        f.fin()

    if echeances:
        f = Feuille(wb, "Échéancier fiscal", "Déclarations et versements liés à l'exercice", sous,
                    ["Déclaration ou versement", "Échéance", "Comptes concernés", "Textes"],
                    [70, 34, 34, 18], enroule=(0, 1, 2),
                    intro="Échéances pour un exercice clos le 31 décembre ; décalez-les si la clôture est différente.")
        for d in echeances:
            f.ligne(list(d))

    if bal is not None:
        from .audit import lien_exercice_precedent, _ouverture
        from .fiscal import charger_fiscalite, contexte, regles_du_compte
        regles, ctx = charger_fiscalite(), contexte(bal)
        par_compte = {}
        for r in risques:
            par_compte.setdefault(r["compte"], []).append(NIVEAU[r["niveau"]][0])
        entetes = ["Compte", "Intitulé", "Solde d'ouverture (débit +)", "Mouvements débit", "Mouvements crédit",
                   "Solde de clôture (débit +)"]
        larg = [14, 34, 16, 16, 16, 16]
        if bal_n1 is not None:
            entetes.append("Solde N-1")
            larg.append(16)
        entetes += ["Part du solde venant de N-1", "Origine du solde", "Sensibilité", "Impôts concernés"]
        larg += [14, 34, 12, 34]
        f = Feuille(wb, "Balance", "Balance", sous, entetes, larg, filtre=True, enroule=(len(entetes) - 3, len(entetes) - 1))
        for c in bal:
            ouv = _ouverture(c, bal, bal_n1)
            part, lien = lien_exercice_precedent(c.numero, ouv, c.md, c.mc, c.net)
            ligne = [c.numero, c.libelle, _v(ouv), _v(c.md), _v(c.mc), _v(c.net)]
            if bal_n1 is not None:
                x = bal_n1.comptes.get(c.numero)
                ligne.append(_v(x.net if x else 0.0))
            niveaux = par_compte.get(c.numero, [])
            ligne += [_v(part), lien, niveaux[0] if niveaux else "",
                      ", ".join(dict.fromkeys(r["impot"] for r in regles_du_compte(c.numero, regles, c, ctx)))]
            f.ligne(ligne, fonds={len(ligne) - 2: NIVEAU[niveaux[0].lower()][1] if niveaux else None},
                    formats={len(ligne) - 4: PCT})
        f.fin()

    if journaux:
        f = Feuille(wb, "Journaux", "Journaux", sous,
                    ["Journal", "Contenu", "Lignes", "Du", "Au", "Débit", "Crédit"], [14, 24, 10, 14, 14, 18, 18],
                    intro="Le contenu de chaque journal est lu à partir des comptes qu'il mouvemente, quel que soit son code.")
        roles = {"a_nouveau": "À-nouveaux", "banque": "Banque", "caisse": "Caisse", "paie": "Paie",
                 "dotations": "Dotations", "achats": "Achats", "ventes": "Ventes", "operations_diverses": "Opérations diverses"}
        for j, p in sorted(journaux.items()):
            f.ligne([j, roles.get(p["role"], p["role"]), p["lignes"], K.fr_texte(str(p["du"] or "")), K.fr_texte(str(p["au"] or "")),
                     p["debit"], p["credit"]], formats={2: "0"})

    if anomalies_gl is not None:
        _feuilles_grand_livre(wb, sous, profil_gl, anomalies_gl)
    if trace:
        _feuille_tracabilite(wb, sous, trace)

    chiffres_cles = []
    if bal is not None:
        from . import etats as E
        e = E.calculer(bal)
        e1 = E.calculer(bal_n1) if bal_n1 is not None else (E.calculer(bal, ouverture=True) if bal.ouverture_connue else None)
        m, s_ = e["masses"], e["soldes"]
        m1 = e1["masses"] if e1 else None
        cpc1 = e1["soldes"] if e1 and bal_n1 is not None else None
        chiffres_cles = [("Chiffre d'affaires", s_["CA"], cpc1["CA"] if cpc1 else None),
                         ("Résultat net", s_["XIII"], cpc1["XIII"] if cpc1 else None),
                         ("Capitaux propres", m["capitaux_propres"], m1["capitaux_propres"] if m1 else None),
                         ("Trésorerie nette", m["tresorerie_actif"] - m["tresorerie_passif"],
                          (m1["tresorerie_actif"] - m1["tresorerie_passif"]) if m1 else None),
                         ("Total du bilan", m["total_actif"], m1["total_actif"] if m1 else None)]
    lim = list(limites or [])
    if trace and trace.get("alerte_edition"):
        lim.insert(0, trace["alerte_edition"])
    K.feuille_synthese(wb, societe, exercice, (trace or {}).get("periode", ""), pts, demandes, total_prop, len(props),
                       chiffres_cles, notes_secteur or [], lim, K.PLAN, suivi["points"])
    K.ordonner(wb)
    wb.save(chemin)
    return {"points": pts, "total_propositions": total_prop, "chiffres_cles": chiffres_cles, "demandes": demandes}


# ------------------------------------------------------------------ grand livre : statistiques et anomalies
GROUPES_GL = {"F": "Comparaison N-1", "A": "Intégrité", "B": "Inhabituelle", "C": "Statistique", "D": "Séparation", "E": "Tiers"}


NOMS_REGLES = {"plan_cgnc.txt": "Plan de comptes", "risques_nature.txt": "Comptes sensibles par nature",
               "fiscalite_cgi.txt": "Incidences fiscales et juridiques", "comportement_comptes.txt": "Fonctionnement des comptes",
               "paires_suspectes.txt": "Associations de comptes inhabituelles", "secteurs.txt": "Règles par secteur",
               "seuils.txt": "Seuils des contrôles", "jours_feries.txt": "Jours fériés", "referentiel.txt": "Éditions des textes"}
NOMS_REF = {"cgi_edition": "Code général des impôts, édition", "cgi_source": "Code général des impôts, source",
            "cgnc_source": "Code général de normalisation comptable, source", "societes_source": "Lois sur les sociétés, source",
            "feries_jusqu_a": "Jours fériés connus jusqu'en"}


def _feuille_tracabilite(wb: Workbook, sous: str, t: dict) -> None:
    f = Feuille(wb, "Traçabilité", "Traçabilité", sous, ["Élément", "Valeur", "Détail"], [38, 60, 70], enroule=(1, 2),
                intro="De quoi refaire la même revue plus tard : les fichiers lus (l'empreinte change si un fichier change), "
                      "les réglages et les éditions des textes.")
    f.section("Revue")
    f.ligne(["Date", t["date"], ""])
    f.ligne(["Version de l'outil de revue", t["version"], ""])
    if t.get("periode"):
        f.ligne(["Exercice retenu", t["periode"], "D'après les mois mouvementés du grand livre"])
    if t.get("secteur"):
        f.ligne(["Secteur", t["secteur"], ""])
    f.section("Fichiers lus")
    for x in t.get("fichiers", []):
        f.ligne([x["role"], x["nom"], f"{x['taille']:,} octets ; empreinte SHA-256 {x['sha256']}".replace(",", " ")])
    for n in t.get("lecture", []):
        n = re.sub(r"\s*,?\s*ou (précisez|imposez|indiquez)[^.)]*--[\w-]+", "", n)
        n = re.sub(r"\s*\(fournissez la balance\)", " (la balance donne les soldes d'ouverture)", n)
        f.ligne(["Lecture du fichier", n, ""])
    f.section("Seuils des contrôles")
    if t.get("seuils_modifies"):
        for k, v in t["seuils_modifies"].items():
            f.ligne([k, f"{v['valeur_de_la_mission']:g}", f"valeur habituelle : {v['valeur_du_plugin']:g}"], fonds={1: "orange"})
    else:
        f.ligne(["Seuils", "Valeurs habituelles, sans modification pour cette mission", ""])
    f.section("Textes et règles")
    if t.get("alerte_edition"):
        f.ligne(["Attention", t["alerte_edition"], ""], fonds={0: "orange"})
    for k, v in t.get("referentiel", {}).items():
        f.ligne([NOMS_REF.get(k, k), re.sub(r"\s*(\((?:bibliothèque )?Houjja[^)]*\)|,?\s*lues? dans Houjja)", "", v, flags=re.I), ""])
    for n, h in t.get("empreintes_des_regles", {}).items():
        f.ligne([NOMS_REGLES.get(n, n), h, "empreinte du fichier de règles"])
    f.fin()


def _feuilles_grand_livre(wb: Workbook, sous: str, P: dict | None, A: dict) -> None:
    from . import classeur as K
    from openpyxl.chart import BarChart, Reference

    f = Feuille(wb, "Écritures à examiner", "Écritures à examiner, par priorité", sous,
                ["Score", "Journal", "Pièce", "Date", "Libellé", "Comptes débités", "Comptes crédités", "Montant",
                 "Constats", "Pourquoi", "Décision du réviseur"],
                [7, 9, 12, 11, 36, 22, 22, 15, 10, 80, 40], filtre=True, enroule=(4, 5, 6, 9, 10),
                intro="Une ligne par écriture inhabituelle. Score : gravité du constat le plus fort (3, 2 ou 1), plus la "
                      "sensibilité des comptes touchés (2 ou 1), plus 1 par constat supplémentaire. Le montant départage "
                      "seulement deux écritures de même score. Commencez par les scores de 5 et plus et notez votre "
                      "conclusion dans la dernière colonne : elle sera reprise à la prochaine mise à jour, et l'écriture "
                      "passera en fin de liste.")
    for e in A["ecritures"]:
        f.ligne([e["score"], e["journal"], e["piece"], K.fr_texte(str(e["date"] or "")), e["libelle"], e["debits"], e["credits"],
                 _v(e["montant"]), e["tests"], K.fr_texte(e["detail"]), e.get("revue", "")],
                fonds={0: None if e.get("revue") else "rouge" if e["score"] >= 5 else "orange" if e["score"] >= 3 else None},
                formats={0: "0"})
    if not A["ecritures"]:
        f.note("Aucune écriture signalée.")
    f.fin()

    if P is None:
        return
    f = Feuille(wb, "Profil du grand livre", "Profil du grand livre", sous,
                ["Mois", "Lignes", "Mouvements débit", "Ventes (711-712)", "Achats (611-612)", "Charges externes (613-614)",
                 "Personnel (617)", "Opérations diverses", "Sorties de caisse"],
                [22, 10, 18, 18, 18, 18, 18, 18, 18],
                intro="Statistiques descriptives : elles ne portent pas de jugement, elles montrent comment le grand livre "
                      "est construit. Les à-nouveaux sont exclus.")
    v = P["volume"]
    f.section("Volume")
    for lib, val in (("Lignes d'écritures", v["lignes"]), ("Écritures", v["ecritures"]), ("Journaux", v["journaux"]),
                     ("Comptes mouvementés", v["comptes"]), ("Total des mouvements débit", _v(v["debit"])),
                     ("Période", K.fr_texte(f"du {v['du']} au {v['au']}")), ("Lignes d'à-nouveaux exclues", v["lignes_a_nouveaux"]),
                     ("Regroupement des écritures", P["mode_ecritures"])):
        f.ligne([lib, val], formats={1: "#,##0" if isinstance(val, int) else NUM})
    f.section("Opérations diverses et fin d'exercice")
    od = P["od"]
    f.ligne(["Journaux d'opérations diverses", ", ".join(od["journaux"]) or "aucun"])
    f.ligne(["Part des opérations diverses (montant)", od["part_montant"]], formats={1: PCT})
    f.ligne(["Part des opérations diverses (lignes)", od["part_lignes"]], formats={1: PCT})
    if "fin_exercice" in P:
        fe = P["fin_exercice"]
        f.ligne(["Lignes des 5 derniers jours", fe["lignes_5_derniers_jours"]], formats={1: "#,##0"})
        f.ligne(["Part du montant des 5 derniers jours", fe["part_montant_5_derniers_jours"]], formats={1: PCT})
        f.ligne(["Lignes datées après la clôture", fe["lignes_apres_cloture"]], formats={1: "#,##0"})
    st = P["structure"]
    f.section("Structure des écritures")
    f.ligne(["Lignes par écriture (moyenne)", round(st["lignes_par_ecriture_moy"], 1)], formats={1: "0.0"})
    f.ligne(["Lignes par écriture (maximum)", st["lignes_par_ecriture_max"]], formats={1: "0"})
    f.ligne(["Montants ronds (multiples de 1 000, parmi les montants d'au moins 1 000)", st["taux_montants_ronds"]], formats={1: PCT})
    f.ligne(["Lignes sans libellé", st["sans_libelle"]], formats={1: "#,##0"})
    f.ligne(["Libellés les plus fréquents", "; ".join(f"{l} ({n})" for l, n in st["libelles_frequents"])])
    for lib, c in (("Clients", P["tiers"]["clients"]), ("Fournisseurs", P["tiers"]["fournisseurs"])):
        if not c["nombre"]:
            continue
        f.section(f"{lib} : {c['nombre']} comptes, les 10 premiers font {c['part_top10'] * 100:.1f} % du total")
        for compte, nom, val, part in c["top"]:
            f.ligne([f"{compte} {nom}".strip(), None, _v(val), None, None, None, None, None, None])
    f.section("Mois par mois")
    debut = f.r
    for m in P["mois"]:
        f.ligne([m["mois"], int(m.get("lignes", 0)), _v(m.get("debit", 0)), _v(m.get("ventes", 0)), _v(m.get("achats", 0)),
                 _v(m.get("externes", 0)), _v(m.get("personnel", 0)), _v(m.get("od", 0)), _v(m.get("caisse_sorties", 0))],
                formats={1: "#,##0"})
    if P["mois"]:
        ch = BarChart()
        ch.title, ch.y_axis.title, ch.height, ch.width = "Ventes et achats par mois", "DH", 8, 22
        ch.add_data(Reference(f.ws, min_col=4, max_col=5, min_row=debut, max_row=f.r - 1), titles_from_data=False)
        ch.set_categories(Reference(f.ws, min_col=1, min_row=debut, max_row=f.r - 1))
        from openpyxl.chart.series import SeriesLabel
        ch.series[0].tx = SeriesLabel(v="Ventes")
        if len(ch.series) > 1:
            ch.series[1].tx = SeriesLabel(v="Achats")
        f.ws.add_chart(ch, f"K{f.entete}")

    b = P["benford"]
    f = Feuille(wb, "Benford", "Loi de Benford : premier chiffre des montants", sous,
                ["Premier chiffre", "Fréquence observée", "Fréquence attendue", "Écart", "Score z"],
                [16, 18, 18, 14, 12],
                intro="Dans beaucoup de populations de montants naturels, le chiffre 1 apparaît en tête environ 30 % des fois et "
                      "le 9 moins de 5 %. Un écart marqué peut venir de montants inventés, de seuils d'autorisation contournés "
                      "ou simplement d'une activité à prix fixes. Seuils d'écart moyen (Nigrini) : 0,006 / 0,012 / 0,015 pour le "
                      "premier chiffre. Un score z supérieur à 1,96 signale un écart significatif pour ce chiffre.")
    f.section(f"Ensemble du grand livre ({b['n']} montants d'au moins 10) : {b['conclusion']}")
    if "premier" in b:
        debut = f.r
        for d, o, a, z in b["premier"]:
            f.ligne([d, o, a, o - a, round(z, 2)], formats={0: "0", 1: PCT, 2: PCT, 3: PCT, 4: "0.00"},
                    fonds={4: "orange" if z > 1.96 else None})
        ch = BarChart()
        ch.title, ch.height, ch.width = "Observé et attendu", 8, 16
        ch.add_data(Reference(f.ws, min_col=2, max_col=3, min_row=debut, max_row=f.r - 1), titles_from_data=False)
        ch.set_categories(Reference(f.ws, min_col=1, min_row=debut, max_row=f.r - 1))
        from openpyxl.chart.series import SeriesLabel
        ch.series[0].tx, ch.series[1].tx = SeriesLabel(v="Observé"), SeriesLabel(v="Benford")
        f.ws.add_chart(ch, f"G{f.entete}")
        if b.get("pics2"):
            f.section("Deux premiers chiffres les plus surreprésentés (score z supérieur à 3)")
            for d, nb, o, a, z in b["pics2"]:
                f.ligne([d, o, a, o - a, round(z, 2)], formats={0: "0", 1: PCT, 2: PCT, 3: PCT, 4: "0.00"})
    f.section("Par journal")
    for j, bj in P["benford_journaux"].items():
        f.ligne([j or "(sans code)", bj["conclusion"]])
