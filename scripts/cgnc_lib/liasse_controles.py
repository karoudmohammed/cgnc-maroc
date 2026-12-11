"""Rapprochement de la liasse fiscale avec la comptabilité et lecture de chaque tableau sous trois angles.

Chaque tableau est d'abord rapproché de la balance (montants), puis lu pour ce qu'il change dans la position :
qui sont les associés, les bailleurs, les prêteurs et les sociétés détenues, ce qui a été distribué, ce qui a été
réintégré ou déduit. Les règles appliquées viennent du Code général des impôts (édition 2026), de la loi 17-95 sur les
sociétés anonymes, de la loi 5-96 sur les SARL et du Dahir des obligations et contrats.
"""
from __future__ import annotations

import os
import re

from . import etats as E
from .grand_livre import fr
from .lecture import norm
from .liasse_lecture import t6
from .plan import chiffres
from .revue import Revue

TOL = 1.5
CYCLE = "Liasse fiscale"


def _pct(x: float) -> str:
    return f"{x * 100:.2f} %".replace(".", ",").replace(",00 %", " %")


def forme_juridique(forme: str, raison_sociale: str) -> str:
    f = norm(forme)
    if not f:
        f = norm(raison_sociale)
    mots = f.split()
    if "sarl" in mots or "sarlau" in mots or "s a r l" in f:
        return "SARL"
    if "snc" in mots:
        return "SNC"
    if "sa" in mots or "s a" in f or "anonyme" in f:
        return "SA"
    return ""


def type_tiers(d: dict) -> tuple[str, str]:
    """(code, libellé) : pp = personne physique résidente, pe = personne physique étrangère, sm = société marocaine,
    se = société sans identifiant fiscal marocain, ? = inconnu."""
    if d.get("cni"):
        return "pp", "personne physique (CNI)"
    if d.get("carte_etranger"):
        return "pe", "personne physique étrangère (carte d'étranger)"
    if d.get("raison_sociale") and d.get("if"):
        return "sm", "société (identifiant fiscal marocain)"
    if d.get("raison_sociale"):
        return "se", "société sans identifiant fiscal marocain"
    if d.get("nom") and d.get("if"):
        return "pp", "personne physique (identifiant fiscal, sans CNI indiquée)"
    if d.get("nom"):
        return "?", "personne physique (pièce d'identité non indiquée)"
    return "?", "non identifié"


def nom_tiers(d: dict) -> str:
    return (d.get("raison_sociale") or d.get("nom") or "").strip()


def _mots(nom: str) -> set[str]:
    vides = {"sarl", "sa", "ste", "societe", "ets", "mr", "mme", "m", "au", "de", "du", "la", "le", "les", "et", "des",
             "group", "groupe", "maroc", "morocco", "company", "sarlau", "holding"}
    return {m for m in norm(nom).split() if len(m) >= 4 and m not in vides}


def taux_is(annee: int | None, bnf: float) -> float | None:
    """Taux de l'IS (art. 19-I et 247-XXXVII-A) ; None quand le taux n'est pas déterminé avec certitude."""
    if annee is None:
        return None
    if annee >= 2026:
        return 0.35 if bnf >= 100e6 else 0.20
    if annee == 2025:
        return 0.34 if bnf >= 100e6 else 0.2275 if bnf > 1e6 else None
    return None


def taux_dividendes(annee: int | None) -> float | None:
    """Retenue sur les produits des actions distribués (art. 247-XXXVII-C)."""
    if annee is None:
        return None
    return 0.125 if annee == 2025 else 0.1125 if annee == 2026 else 0.10 if annee >= 2027 else None


class Controle:
    def __init__(self, L, L1, bal, b1, gl, forme, exercice, ctl_f=None, fournisseurs=None):
        self.L, self.L1, self.bal, self.b1, self.gl = L, L1, bal, b1, gl
        self.e = E.calculer(bal)
        self.e_ouv = E.calculer(bal, ouverture=True) if bal.ouverture_connue else None
        self.rv = Revue()
        self.rappro: list[dict] = []
        self.sections: dict[str, list] = {k: [] for k in ("t3", "associes", "dividendes", "bailleurs", "prets",
                                                          "participations", "methodes")}
        ident = L["identification"]
        self.forme = forme_juridique(forme, ident.get("raison_sociale", ""))
        self.annee = L.get("annee") or (int(exercice[-4:]) if exercice and exercice[-4:].isdigit() else None)
        self.ctl_f = ctl_f or []
        self.fournisseurs = fournisseurs
        ca_l = L["cpc"]["lignes"].get("CA", {}).get("total", 0.0)
        self.ca = ca_l if ca_l > TOL else self.e["soldes"]["CA"]
        self.exercice_revue = int(exercice[-4:]) if exercice and exercice[-4:].isdigit() else None
        self.autre_exercice = bool(self.exercice_revue and self.annee and self.annee != self.exercice_revue)

    # ------------------------------------------------------------------ outils
    def pt(self, section, cycle, ref, gravite, titre, constat, comptable="", fiscal="", juridique="", diligence="",
           montant=None):
        self.rv.constat(cycle, ref, gravite, titre, constat, comptable, fiscal, juridique, diligence, montant)
        self.rv.constats[-1]["section"] = section

    def dem(self, cycle, piece, motif, priorite=2, montant=None):
        if not any(d["piece"] == piece for d in self.rv.demandes):
            self.rv.demande(cycle, piece, "", None, montant, motif, priorite)

    def rap(self, tableau, ligne, liasse, compta, base, section="rappro"):
        if abs(liasse or 0) < 0.005 and abs(compta or 0) < 0.005:
            return None
        ec = round((liasse or 0) - (compta or 0), 2)
        self.rappro.append({"tableau": tableau, "ligne": ligne, "liasse": liasse, "compta": compta, "ecart": ec,
                            "base": base, "section": section})
        return ec

    def s(self, *p, attr="net") -> float:
        return self.bal.somme(p, attr)

    def ecarts(self, tableau, depuis: int) -> list[dict]:
        return [x for x in self.rappro[depuis:] if x["tableau"] == tableau and abs(x["ecart"]) > TOL]

    def resume_ecarts(self, tableau, depuis, ref, titre, cycle=CYCLE, fiscal="", juridique=""):
        ec = self.ecarts(tableau, depuis)
        if not ec or self.autre_exercice:
            return
        ex = "; ".join(f"{x['ligne']} : liasse {fr(x['liasse'])}, comptabilité {fr(x['compta'])}" for x in
                       sorted(ec, key=lambda x: -abs(x["ecart"]))[:4])
        self.pt("rappro", cycle, ref, "anomalie", titre,
                f"{len(ec)} ligne(s) du tableau {tableau} ne concordent pas avec la balance (ex. : {ex})",
                "La liasse déposée doit reprendre les états de synthèse tirés de la comptabilité.", fiscal, juridique,
                "Rapprocher ligne à ligne ; corriger la liasse ou la comptabilité et, si la liasse est déposée, envisager "
                "une déclaration rectificative", max(abs(x["ecart"]) for x in ec))

    # ------------------------------------------------------------------ identification
    def identification(self):
        i = self.L["identification"]
        manque = []
        if norm(i.get("raison_sociale")) in ("", "nom societe"):
            manque.append("raison sociale")
        if not re.fullmatch(r"\d{15}", re.sub(r"\s", "", i.get("ice") or "")):
            manque.append("ICE (15 chiffres)")
        if not re.fullmatch(r"\d{6,10}", re.sub(r"\s", "", i.get("if") or "")) or i.get("if") == "12345678":
            manque.append("identifiant fiscal")
        if manque:
            self.pt("identite", CYCLE, "L01", "attention", "Identification de la liasse incomplète",
                    "Non renseigné ou laissé au modèle : " + ", ".join(manque),
                    "", "Une déclaration du résultat fiscal incomplète peut être rejetée ou sanctionnée.", "",
                    "Compléter l'identification avant le dépôt")
        du, au = i.get("du"), i.get("au")
        if du and au:
            mois = (au.year - du.year) * 12 + au.month - du.month + 1
            if mois != 12:
                self.pt("identite", CYCLE, "L01", "information", "Exercice d'une durée autre que 12 mois",
                        f"Exercice du {du:%d/%m/%Y} au {au:%d/%m/%Y} ({mois} mois)",
                        "Les comparaisons avec l'exercice précédent doivent en tenir compte.",
                        "Les acomptes et la cotisation minimale se calculent sur la durée réelle de l'exercice.", "", "")
        if self.autre_exercice:
            self.pt("identite", CYCLE, "L01", "anomalie", "Liasse d'un autre exercice que celui revu",
                    f"La liasse porte sur l'exercice clos en {self.L['annee']}, la revue sur {self.exercice_revue} : seuls "
                    "les contrôles internes à la liasse sont faits ; les écarts avec la balance sont seulement listés dans "
                    "l'onglet de la liasse",
                    "", "", "", "Obtenir la liasse de l'exercice revu, ou corriger les dates de la liasse")
        if not self.forme:
            self.pt("identite", "Capitaux propres", "L01", "information", "Forme juridique non connue",
                    "La forme juridique n'est ni indiquée dans la fiche du dossier ni lisible dans la raison sociale : "
                    "la règle de réserve légale n'a pas été appliquée",
                    "", "", "SA : 5 % du bénéfice jusqu'au dixième du capital (loi 17-95) ; SARL : un vingtième jusqu'au "
                    "cinquième du capital (Dahir des obligations et contrats).", "Indiquer la forme juridique")

    # ------------------------------------------------------------------ bilan et CPC
    def bilan_cpc(self):
        L, e = self.L, self.e
        d0 = len(self.rappro)
        for code, v in L["actif"]["lignes"].items():
            x = e["actif"].get(code, {"brut": 0.0, "amort": 0.0})
            self.rap("Bilan actif", f"{v['libelle']} (brut)", v["brut"], x["brut"], f"Comptes {code}")
            self.rap("Bilan actif", f"{v['libelle']} (amortissements et provisions)", v["amort"], x["amort"],
                     f"Amortissements et provisions du poste {code}")
        m = e["masses"]
        for k, cle in (("immobilise", "actif_immobilise"), ("circulant", "actif_circulant"),
                       ("tresorerie", "tresorerie_actif"), ("total", "total_actif")):
            if k in L["actif"]["totaux"]:
                self.rap("Bilan actif", {"immobilise": "Total actif immobilisé (net)", "circulant": "Total actif circulant (net)",
                                         "tresorerie": "Trésorerie actif", "total": "Total de l'actif (net)"}[k],
                         L["actif"]["totaux"][k]["net"], m[cle], "États de synthèse établis sur la balance")
        self.resume_ecarts("Bilan actif", d0, "L02", "Bilan actif de la liasse différent de la balance")
        d0 = len(self.rappro)
        for code, v in L["passif"]["lignes"].items():
            ours = e["passif"].get(code, 0.0)
            liasse = v["n"]
            if code == "1119":
                ours, liasse = abs(ours), abs(liasse)
            self.rap("Bilan passif", v["libelle"], liasse, ours, f"Comptes {code}")
        for k, cle in (("capitaux_propres", "capitaux_propres"), ("financement_permanent", "financement_permanent"),
                       ("passif_circulant", "passif_circulant"), ("tresorerie", "tresorerie_passif"), ("total", "total_passif")):
            if k in L["passif"]["totaux"]:
                self.rap("Bilan passif", {"capitaux_propres": "Total des capitaux propres",
                                          "financement_permanent": "Total financement permanent",
                                          "passif_circulant": "Total passif circulant", "tresorerie": "Trésorerie passif",
                                          "total": "Total du passif"}[k], L["passif"]["totaux"][k]["n"], m[cle],
                         "États de synthèse établis sur la balance")
        self.resume_ecarts("Bilan passif", d0, "L02", "Bilan passif de la liasse différent de la balance")
        d0 = len(self.rappro)
        for code, v in L["cpc"]["lignes"].items():
            ours = e["soldes"]["CA"] if code == "CA" else E.cpc_total(e, code)
            self.rap("CPC", v["libelle"], v["total"], ours, "Chiffre d'affaires (711, 712)" if code == "CA" else f"Comptes {code}")
        for code in ("III", "VI", "VII", "X", "XI", "XII", "XIII"):
            if code in L["cpc"]["soldes"]:
                self.rap("CPC", {"III": "Résultat d'exploitation", "VI": "Résultat financier", "VII": "Résultat courant",
                                 "X": "Résultat non courant", "XI": "Résultat avant impôts", "XII": "Impôts sur les résultats",
                                 "XIII": "Résultat net"}[code], L["cpc"]["soldes"][code]["total"], e["soldes"][code],
                         "États de synthèse établis sur la balance")
        self.resume_ecarts("CPC", d0, "L02", "Compte de produits et charges de la liasse différent de la balance")
        # cohérence interne
        ta, tp = L["actif"]["totaux"].get("total", {}).get("net", 0.0), L["passif"]["totaux"].get("total", {}).get("n", 0.0)
        rn_cpc = L["cpc"]["soldes"].get("XIII", {}).get("total", 0.0)
        rn_bilan = L["passif"]["lignes"].get("119", {}).get("n", 0.0)
        rn_t3 = (L["t3"] or {}).get("benefice", 0.0) - (L["t3"] or {}).get("perte", 0.0)
        incoh = []
        if abs(ta - tp) > TOL:
            incoh.append(f"total de l'actif {fr(ta)} et du passif {fr(tp)}")
        if abs(rn_cpc - rn_bilan) > TOL:
            incoh.append(f"résultat net du CPC {fr(rn_cpc)} et du bilan {fr(rn_bilan)}")
        if L["t3"] and abs(rn_cpc - rn_t3) > TOL:
            incoh.append(f"résultat net du CPC {fr(rn_cpc)} et du tableau 3 {fr(abs(rn_t3))}")
        if incoh:
            self.pt("rappro", CYCLE, "L02", "anomalie", "Liasse incohérente entre ses propres tableaux",
                    "Écart entre " + " ; ".join(incoh), "Les tableaux d'une même liasse doivent concorder.",
                    "Le résultat fiscal part du résultat net comptable (art. 8-I).", "", "Corriger la liasse avant le dépôt")

    # ------------------------------------------------------------------ tableau 3 : passage au résultat fiscal
    def _t3_porte(self, sens, *mots) -> float:
        lignes = (self.L["t3"] or {}).get(sens, [])
        return round(sum(x["montant"] for x in lignes if any(m in norm(x["libelle"]) for m in mots)), 2)

    def _regle(self, regle, articles, attendu, porte, sens, mots, gravite_si_manque, lecture, certain=True):
        ec = round(porte - attendu, 2)
        self.sections["t3"].append({"regle": regle, "articles": articles, "attendu": attendu, "porte": porte,
                                    "ecart": ec, "sens": sens, "lecture": lecture})
        if attendu > TOL and porte + TOL < attendu:
            self.pt("t3", "Impôts et taxes", "L03", gravite_si_manque,
                    f"{'Réintégration' if sens == 'reintegrations' else 'Déduction'} absente ou insuffisante : {regle}",
                    f"Montant attendu {fr(attendu)}, porté au tableau 3 : {fr(porte)}",
                    "", f"{lecture} ({articles}).", "",
                    "Vérifier le tableau 3 ; à défaut, corriger la déclaration du résultat fiscal" if certain else
                    "Vérifier les conditions et le traitement retenu", attendu - porte)

    def t3(self):
        L, T = self.L, self.L["t3"]
        if not T:
            return
        s = self.s
        rn = L["cpc"]["soldes"].get("XIII", {}).get("total", self.e["soldes"]["XIII"])
        reint = sum(x["montant"] for x in T["reintegrations"])
        ded = sum(x["montant"] for x in T["deductions"])
        brut = T["benefice_brut"] - T["deficit_brut"]
        if abs(rn + reint - ded - brut) > TOL:
            self.pt("t3", "Impôts et taxes", "L03", "anomalie", "Tableau 3 : résultat brut fiscal mal calculé",
                    f"Résultat net {fr(rn)} + réintégrations {fr(reint)} - déductions {fr(ded)} = {fr(rn + reint - ded)}, "
                    f"le tableau indique {fr(brut)}", "", "Art. 8-I.", "", "Corriger le tableau 3", rn + reint - ded - brut)
        # impôt sur les sociétés
        is_ = L["cpc"]["soldes"].get("XII", {}).get("total") or s("670")
        self._regle("impôt sur les sociétés et cotisation minimale comptabilisés (670)", "art. 10-I-C", is_,
                    self._t3_porte("reintegrations", "impot sur les", "impots sur les", "i s ", "is ", "cotisation minimale"),
                    "reintegrations", (), "anomalie", "L'impôt sur les sociétés n'est pas une charge déductible")
        # amendes et pénalités
        pen = max(s("6583"), t6(L, "penalites et amendes"))
        self._regle("pénalités et amendes fiscales ou pénales (6583)", "art. 11-I", pen,
                    self._t3_porte("reintegrations", "amende", "penalit", "majoration"), "reintegrations", (), "anomalie",
                    "Les amendes, pénalités et majorations ne sont pas déductibles (les indemnités de retard de la loi 32-10 le restent)")
        # libéralités
        lib_ = s("65862")
        self._regle("libéralités (65862)", "art. 11-IV", lib_, self._t3_porte("reintegrations", "liberalit"),
                    "reintegrations", (), "anomalie", "Les achats et prestations à caractère de libéralité ne sont pas déductibles")
        dons = s("6146", "6586") - lib_
        if dons > TOL:
            porte = self._t3_porte("reintegrations", "don", "cotisation")
            self.sections["t3"].append({"regle": "dons et cotisations (6146, 6586)", "articles": "art. 10-I-B-2°",
                                        "attendu": None, "porte": porte, "ecart": None, "sens": "reintegrations",
                                        "lecture": f"{fr(dons)} comptabilisés : déductibles seulement au profit des organismes "
                                                   "listés, certains dans la limite de 2 ‰ du chiffre d'affaires "
                                                   f"({fr(self.ca * 0.002)})"})
            self.dem("Impôts et taxes", "Liste des dons de l'exercice avec le nom de chaque bénéficiaire et sa qualité "
                                        "(reconnaissance d'utilité publique, convention avec l'État)",
                     "Déductibilité des dons (art. 10-I-B-2°)")
        cad = s("61447")
        if cad > TOL:
            self.sections["t3"].append({"regle": "cadeaux à la clientèle (61447)", "articles": "art. 10-I-B-1°",
                                        "attendu": None, "porte": self._t3_porte("reintegrations", "cadeau"), "ecart": None,
                                        "sens": "reintegrations",
                                        "lecture": f"{fr(cad)} : déductibles seulement jusqu'à 100 DH l'unité et s'ils portent "
                                                   "le nom, le sigle ou la marque de la société ; le surplus est à réintégrer"})
            self.dem("Impôts et taxes", "Factures des cadeaux à la clientèle (valeur unitaire et marquage)",
                     "Plafond de 100 DH par cadeau (art. 10-I-B-1°)")
        # paiements en espèces
        esp = next((c["montant"] for c in self.ctl_f if c.get("theme") == "Paiements en espèces" and c.get("montant")), 0.0)
        if esp:
            self.sections["t3"].append({"regle": "paiements en espèces de plus de 5 000 DH par jour et par fournisseur",
                                        "articles": "art. 11-II", "attendu": None,
                                        "porte": self._t3_porte("reintegrations", "espece", "caisse", "numeraire"),
                                        "ecart": None, "sens": "reintegrations",
                                        "lecture": f"Décaissements de caisse de plus de 5 000 DH relevés : {fr(esp)}. Au-delà de "
                                                   "5 000 DH par jour et 50 000 DH par mois et par fournisseur, la charge et "
                                                   "l'amortissement du bien acquis ne sont pas déductibles"})
        # écarts de conversion passif
        gains = -s("47") - s("17")
        self._regle("écarts de conversion passif (gains de change latents)", "art. 9-I-B-2°", gains,
                    self._t3_porte("reintegrations", "ecart", "conversion", "change"), "reintegrations", (), "anomalie",
                    "Les écarts de conversion passif sont imposables au titre de l'exercice de leur constatation")
        gains_ouv = -s("47", attr="net_ouv") - s("17", attr="net_ouv")
        if gains_ouv > TOL:
            self._regle("écarts de conversion passif de l'exercice précédent, imposés l'an dernier", "art. 9-I-B-2°",
                        gains_ouv, self._t3_porte("deductions", "ecart", "conversion", "change"), "deductions", (),
                        "attention", "Imposés l'exercice précédent, ils ne doivent pas l'être une seconde fois quand le gain "
                                     "se réalise", certain=False)
        pertes = s("6393")
        if pertes > TOL and self._t3_porte("reintegrations", "perte de change", "pertes de change", "provision pour perte") > TOL:
            self.pt("t3", "Impôts et taxes", "L03", "information", "Provision pour perte de change réintégrée",
                    f"Dotation de l'exercice {fr(pertes)} réintégrée au tableau 3",
                    "", "Les écarts de conversion actif sont déductibles de l'exercice de leur constatation (art. 10-II-B) : "
                        "la réintégration n'est pas exigée.", "", "Vérifier le motif de la réintégration")
        # produits des participations
        div = max(-s("7321"), sum(x.get("produits") or 0 for x in L["t11"]))
        self._regle("dividendes reçus de sociétés marocaines soumises à l'IS", "art. 6-I-C-1°", div,
                    self._t3_porte("deductions", "dividende", "produits des titres", "participation", "abattement"),
                    "deductions", (), "attention", "Abattement de 100 % sur les dividendes des sociétés soumises à l'IS, "
                                                  "avec l'attestation de propriété des titres", certain=False)
        # créances douteuses
        dot_cd = s("6196")
        if dot_cd > TOL:
            self.sections["t3"].append({"regle": "provisions pour créances douteuses (6196)", "articles": "art. 10-I-F-2°",
                                        "attendu": None, "porte": self._t3_porte("reintegrations", "provision", "creance"),
                                        "ecart": None, "sens": "reintegrations",
                                        "lecture": f"Dotation {fr(dot_cd)} : déductible seulement si un recours judiciaire est "
                                                   "introduit dans les 12 mois suivant sa constitution ; à défaut, à réintégrer"})
            self.dem("Clients et ventes", "Pour chaque créance provisionnée : preuve du recours judiciaire (requête, "
                                          "assignation) et sa date", "Provision pour créances douteuses (art. 10-I-F-2°)", 1)
        # factures irrégulières
        if self.fournisseurs and self.fournisseurs.get("sans_ice"):
            n = len(self.fournisseurs["sans_ice"])
            self.sections["t3"].append({"regle": "achats sans facture régulière", "articles": "art. 11-III",
                                        "attendu": None, "porte": self._t3_porte("reintegrations", "facture", "justif"),
                                        "ecart": None, "sens": "reintegrations",
                                        "lecture": f"{n} fournisseur(s) sans ICE relevé(s) dans le grand livre : les achats "
                                                   "non justifiés par une facture conforme ne sont pas déductibles"})
        self._is_calcule()
        self._deficits()

    def _is_calcule(self):
        T = self.L["t3"]
        bnf = T["benefice_net_fiscal"]
        is_ = self.L["cpc"]["soldes"].get("XII", {}).get("total") or self.s("670")
        cm = next((c["montant"] for c in self.ctl_f if c.get("theme") == "Cotisation minimale"), 0.0) or 0.0
        t = taux_is(self.annee, bnf)
        if t is None or bnf <= 0:
            self.sections["t3"].append({"regle": "impôt sur le bénéfice net fiscal", "articles": "art. 19-I, 247-XXXVII-A",
                                        "attendu": None, "porte": is_, "ecart": None, "sens": "",
                                        "lecture": "Taux non appliqué automatiquement pour cet exercice et ce niveau de "
                                                   "bénéfice : comparer avec le calcul de la déclaration"})
            return
        du = max(round(bnf * t, 2), cm)
        self.sections["t3"].append({"regle": f"impôt sur le bénéfice net fiscal au taux de {_pct(t)}",
                                    "articles": "art. 19-I, 144, 247-XXXVII-A", "attendu": du, "porte": is_,
                                    "ecart": round(is_ - du, 2), "sens": "",
                                    "lecture": f"Bénéfice net fiscal {fr(bnf)} ; impôt dû = le plus élevé de l'impôt au taux et "
                                               f"de la cotisation minimale estimée ({fr(cm)})"})
        if is_ + TOL < du:
            self.pt("t3", "Impôts et taxes", "L03", "anomalie", "Impôt comptabilisé inférieur à l'impôt dû sur le résultat fiscal",
                    f"Impôt comptabilisé {fr(is_)} ; impôt sur le bénéfice net fiscal de la liasse {fr(du)}",
                    "Charge d'impôt et dette envers l'État sous-évaluées.", "Art. 19-I, 144.", "",
                    "Rapprocher le calcul de l'impôt de la déclaration et compléter la provision", du - is_)

    def _deficits(self):
        T, T1 = self.L["t3"], (self.L1 or {}).get("t3")
        imputes = sum(T["reports"].values())
        if imputes <= TOL:
            if T1 and T1["deficits_restants"] > TOL and T["benefice_brut"] > TOL:
                self.pt("t3", "Impôts et taxes", "L03", "attention", "Déficits antérieurs non imputés",
                        f"La liasse précédente reporte {fr(T1['deficits_restants'])} de déficits et l'exercice dégage un "
                        f"bénéfice brut fiscal de {fr(T['benefice_brut'])}, sans imputation",
                        "", "Le déficit est imputable sur les quatre exercices suivants ; la part liée aux amortissements "
                            "sans limite de temps (art. 12).", "", "Vérifier la ligne V du tableau 3")
            return
        if T["benefice_brut"] > TOL and imputes > T["benefice_brut"] + TOL:
            self.pt("t3", "Impôts et taxes", "L03", "anomalie", "Déficits imputés au-delà du bénéfice brut",
                    f"Déficits imputés {fr(imputes)} pour un bénéfice brut fiscal de {fr(T['benefice_brut'])}",
                    "", "Art. 12.", "", "Corriger la ligne V du tableau 3", imputes - T["benefice_brut"])
        if T1 is None:
            self.dem(CYCLE, "Liasse fiscale de l'exercice précédent (fichier Excel)",
                     "Vérifier les déficits reportés imputés (art. 12) et les acomptes (art. 170)", 1)
            return
        dispo = T1["deficits_restants"] + T1["amortissements_differes"]
        if imputes > dispo + TOL:
            self.pt("t3", "Impôts et taxes", "L03", "anomalie", "Déficits imputés supérieurs aux déficits reportables",
                    f"Imputés {fr(imputes)} ; reportables selon la liasse précédente {fr(dispo)} "
                    f"(déficits {fr(T1['deficits_restants'])}, amortissements différés {fr(T1['amortissements_differes'])})",
                    "", "Un déficit n'est reportable que sur les quatre exercices suivants, sauf la part liée aux "
                        "amortissements (art. 12).", "", "Justifier l'origine et l'année de chaque déficit imputé",
                    imputes - dispo)

    # ------------------------------------------------------------------ immobilisations, amortissements, provisions
    def immobilisations(self):
        L, s = self.L, self.s
        d0 = len(self.rappro)
        T4, T8 = L["t4"], L["t8"]
        lib_g = {"21": "Immobilisations en non-valeurs", "22": "Immobilisations incorporelles", "23": "Immobilisations corporelles"}
        if T4:
            for g, x in T4["groupes"].items():
                if g in lib_g:
                    self.rap("T4", f"{lib_g[g]} : brut à la clôture", x["fin"], s(g), f"Comptes {g}")
                    ouv = (self.L1["t4"]["groupes"].get(g, {}).get("fin") if self.L1 and self.L1.get("t4") else None)
                    self.rap("T4", f"{lib_g[g]} : brut à l'ouverture", x["debut"], ouv if ouv is not None else s(g, attr="net_ouv"),
                             "Tableau 4 de la liasse précédente" if ouv is not None else f"Soldes d'ouverture des comptes {g}")
            for g, x in T4["groupes"].items():
                bad = round(x["debut"] + x["acquisition"] + x["production"] + x["virement_plus"] - x["cession"] - x["retrait"]
                            - x["virement_moins"] - x["fin"], 2)
                if abs(bad) > TOL:
                    self.pt("rappro", CYCLE, "L04", "anomalie", "Tableau 4 : mouvements incohérents",
                            f"{lib_g.get(g, 'Total')} : début + augmentations - diminutions ne donne pas le brut de fin "
                            f"(écart {fr(bad)})", "", "", "", "Corriger le tableau 4", bad)
        if T8:
            for g, cpt, dot in (("21", "281", ("6191",)), ("22", "282", ("6192",)), ("23", "283", ("6193",))):
                x = T8["groupes"].get(g)
                if x:
                    self.rap("T8", f"{lib_g[g]} : cumul des amortissements", x["fin"], -s(cpt), f"Comptes {cpt}")
                    self.rap("T8", f"{lib_g[g]} : dotations de l'exercice", x["dotation"], s(*dot) + (s("6591") if g == "23" else 0),
                             f"Comptes {', '.join(dot)}" + (" et 6591" if g == "23" else ""))
            self._non_valeurs()
            self._non_amortis()
        if L["t16"]:
            tot = sum(x["dotation"] for x in L["t16"] if isinstance(x["dotation"], (int, float)))
            if T8:
                self.rap("T16", "Dotations du tableau 16 (incorporelles et corporelles)", tot,
                         T8["groupes"].get("22", {}).get("dotation", 0) + T8["groupes"].get("23", {}).get("dotation", 0),
                         "Tableau 8")
        self._vehicules()
        # TVA sur immobilisations
        acq = (T4 or {}).get("groupes", {}).get("23", {}).get("acquisition", 0.0) if T4 else 0.0
        tva_immo = L["t12"].get("sur_immobilisations", {}).get("operations", 0.0)
        if acq > TOL and abs(tva_immo) <= TOL and (L["t12"].get("facturee", {}).get("operations", 0.0) > TOL or
                                                   L["t12"].get("recuperable", {}).get("operations", 0.0) > TOL):
            self.pt("immos", "TVA", "L04", "information", "Acquisitions d'immobilisations sans TVA récupérée",
                    f"Acquisitions corporelles {fr(acq)} au tableau 4, aucune TVA récupérable sur immobilisations au tableau 12",
                    "Une TVA non récupérée alors qu'elle était déductible majore à tort la valeur d'origine.",
                    "Le droit à déduction s'exerce dans l'année (art. 101-3°) ; l'amortissement se calcule hors TVA "
                    "déductible (art. 10-I-F-1°-b).", "", "Vérifier les factures d'acquisition (fournisseurs assujettis ou non)")
        # crédit-bail
        red = sum(x["redevances"] for x in L["t7"] if isinstance(x["redevances"], (int, float)))
        self.rap("T7", "Redevances de crédit-bail de l'exercice", red, s("6132"), "Comptes 6132")
        if s("6132") > TOL and not L["t7"]:
            self.pt("immos", "Immobilisations", "L04", "anomalie", "Tableau des biens en crédit-bail vide",
                    f"Redevances de crédit-bail comptabilisées : {fr(s('6132'))}",
                    "Les engagements de crédit-bail sont à présenter dans l'état des informations complémentaires.",
                    "La part des redevances d'un véhicule de tourisme au-delà de 400 000 DH n'est pas déductible "
                    "(art. 10-I-F-1°-b).", "", "Obtenir les contrats et compléter le tableau 7")
            self.dem("Immobilisations", "Contrats de crédit-bail en cours (bien, valeur, durée, redevances)",
                     "Tableau 7 et plafond des véhicules")
        # cessions
        prod, vna = -s("751"), s("651")
        self.rap("T10", "Produits de cession", sum(x["produit"] for x in L["t10"] if isinstance(x["produit"], (int, float))),
                 prod, "Comptes 751")
        self.rap("T10", "Valeurs nettes des immobilisations cédées", sum(x["vna"] for x in L["t10"] if isinstance(x["vna"], (int, float))),
                 vna, "Comptes 651")
        if prod > TOL and not L["t10"]:
            self.pt("immos", "Immobilisations", "L04", "anomalie", "Cessions d'immobilisations absentes du tableau 10",
                    f"Produits de cession comptabilisés : {fr(prod)}", "", "La plus-value est imposable (art. 9-I-C-1°).",
                    "", "Compléter le tableau 10")
        if L["t10"]:
            self.pt("immos", "TVA", "L04", "information", "Immobilisations cédées : régularisation de TVA",
                    f"{len(L['t10'])} cession(s) ou retrait(s) au tableau 10",
                    "", "Un bien cédé moins de 5 ans après son acquisition (10 ans pour un immeuble) entraîne le reversement "
                        "de la TVA déduite, diminuée d'un soixantième par mois écoulé (art. 104-II-2°).",
                    "Une cession à un associé ou à une société liée doit se faire au prix du marché.",
                    "Vérifier la date d'acquisition de chaque bien et la régularisation sur la déclaration du mois de cession")
        self.resume_ecarts("T4", d0, "L04", "Tableau des immobilisations différent de la balance", "Immobilisations")
        self.resume_ecarts("T8", d0, "L04", "Tableau des amortissements différent de la balance", "Immobilisations")
        self.resume_ecarts("T7", d0, "L04", "Tableau du crédit-bail différent de la balance", "Immobilisations")
        self.resume_ecarts("T10", d0, "L04", "Tableau des cessions différent de la balance", "Immobilisations")
        self.resume_ecarts("T16", d0, "L04", "Tableau des dotations (16) différent du tableau des amortissements", "Immobilisations")

    def _non_valeurs(self):
        T4, T8 = self.L["t4"], self.L["t8"]
        l4 = {norm(x["libelle"])[:18]: x for x in T4["lignes"] if x["groupe"] == "21"} if T4 else {}
        for x in T8["lignes"]:
            if x["groupe"] != "21" or x["dotation"] <= TOL:
                continue
            b = l4.get(norm(x["libelle"])[:18])
            if not b or b["fin"] <= TOL:
                continue
            attendu = min(round(b["fin"] * 0.20, 2), round(b["fin"] - x["debut"], 2))
            if abs(x["dotation"] - attendu) > max(TOL, 0.02 * b["fin"]):
                self.pt("immos", "Immobilisations", "L04", "attention", "Non-valeurs : amortissement différent de 20 % par an",
                        f"{x['libelle']} : brut {fr(b['fin'])}, dotation {fr(x['dotation'])}, attendu {fr(attendu)}",
                        "", "Les immobilisations en non-valeurs s'amortissent à taux constant sur 5 ans à partir du premier "
                            "exercice (art. 10-I-F-1°-a) ; l'excédent est à réintégrer.", "",
                        "Vérifier le plan d'amortissement des non-valeurs", x["dotation"] - attendu)

    def _non_amortis(self):
        T4, T8 = self.L["t4"], self.L["t8"]
        if not T4:
            return
        l8 = {norm(x["libelle"])[:18]: x for x in T8["lignes"]}
        for b in T4["lignes"]:
            n = norm(b["libelle"])
            if b["groupe"] != "23" or b["fin"] <= TOL or n.startswith(("terrain", "immobilisations corporelles en cours")):
                continue
            a = l8.get(n[:18])
            if a and a["dotation"] <= TOL and a["fin"] + TOL < b["fin"]:
                self.pt("immos", "Immobilisations", "L04", "attention", "Bien amortissable sans dotation de l'exercice",
                        f"{b['libelle']} : brut {fr(b['fin'])}, amortissements cumulés {fr(a['fin'])}, aucune dotation",
                        "Un bien qui se déprécie doit être amorti chaque exercice.",
                        "La dotation non comptabilisée d'un exercice est définitivement perdue (art. 10-I-F-1°-b).", "",
                        "Vérifier le plan d'amortissement")

    def _vehicules(self):
        L = self.L
        mots = ("vehicule", "voiture", "automobile", "tourisme", " vp")
        attendu, lignes = 0.0, []
        for x in L["t16"]:
            n = " " + norm(x["immobilisation"])
            prix = x["prix"] if isinstance(x["prix"], (int, float)) else 0.0
            dot = x["dotation"] if isinstance(x["dotation"], (int, float)) else 0.0
            if any(m in n for m in mots) and prix > 400000 and dot > 0:
                part = round(dot * (prix - 400000) / prix, 2)
                attendu += part
                lignes.append(f"{x['immobilisation']} ({fr(prix)})")
        for x in L["t7"]:
            n = " " + norm(x["rubrique"])
            val = x["valeur"] if isinstance(x["valeur"], (int, float)) else 0.0
            if any(m in n for m in mots) and val > 400000:
                attendu += round((val - 400000) * 0.20, 2)
                lignes.append(f"{x['rubrique']} en crédit-bail ({fr(val)})")
        for x in L["t19"]:
            if any(m in " " + norm(x["nature"]) for m in mots):
                self.dem("Immobilisations", f"Contrat de location du véhicule « {x['nature']} » (durée, prix du véhicule)",
                         "Plafond de 400 000 DH pour les locations de plus de 3 mois (art. 10-I-F-1°-b)")
        if attendu:
            self._regle("véhicules de tourisme au-delà de 400 000 DH TTC", "art. 10-I-F-1°-b", attendu,
                        self._t3_porte("reintegrations", "vehicule", "voiture", "400", "tourisme"), "reintegrations", (),
                        "anomalie", "Amortissement ou redevance correspondant à la part du prix au-delà de 400 000 DH par "
                                    "véhicule non déductible : " + ", ".join(lignes))
        elif self.s("2340") > 400000 and not L["t16"]:
            self.dem("Immobilisations", "Liste des véhicules (genre, date et prix d'acquisition TTC)",
                     "Plafond de 400 000 DH par véhicule de transport de personnes (art. 10-I-F-1°-b)")

    def provisions(self):
        T9, s = self.L["t9"], self.s
        if not T9:
            return
        d0 = len(self.rappro)
        for k, p, lib_ in (("29", "29", "Dépréciation de l'actif immobilisé"), ("135", "135", "Provisions réglementées"),
                           ("15", "15", "Provisions durables pour risques et charges"),
                           ("39", "39", "Dépréciation de l'actif circulant"), ("45", "45", "Autres provisions pour risques et charges"),
                           ("59", "59", "Dépréciation des comptes de trésorerie")):
            if k in T9:
                self.rap("T9", f"{lib_} : fin d'exercice", T9[k]["fin"], -s(p), f"Comptes {p}")
        t = T9.get("total")
        if t:
            self.rap("T9", "Dotations d'exploitation", t["dot_exp"], s("6194", "6195", "6196"), "Comptes 6194, 6195, 6196")
            self.rap("T9", "Dotations financières", t["dot_fin"], s("6392", "6393", "6394", "6396"), "Comptes 6392 à 6396")
            self.rap("T9", "Dotations non courantes", t["dot_nc"], s("6594", "6595", "6596"), "Comptes 6594, 6595, 6596")
            self.rap("T9", "Reprises d'exploitation", t["rep_exp"], -s("7194", "7195", "7196"), "Comptes 7194, 7195, 7196")
            self.rap("T9", "Reprises financières", t["rep_fin"], -s("7392", "7393", "7394", "7396"), "Comptes 7392 à 7396")
            self.rap("T9", "Reprises non courantes", t["rep_nc"], -s("7594", "7595", "7596"), "Comptes 7594, 7595, 7596")
        if t:
            cpc = self.L["cpc"]["lignes"]
            for k, code, lib_ in (("dot_fin", "639", "dotations financières"), ("rep_fin", "739", "reprises financières"),
                                  ("dot_nc", "659", "dotations non courantes"), ("rep_nc", "759", "reprises non courantes")):
                v = cpc.get(code, {}).get("total")
                if v is not None and t[k] > v + TOL:
                    self.pt("rappro", CYCLE, "L05", "anomalie", "Tableau des provisions incohérent avec le CPC de la liasse",
                            f"{lib_.capitalize()} : tableau 9 {fr(t[k])}, CPC {fr(v)}",
                            "Les dotations et reprises de provisions du tableau 9 ne peuvent pas dépasser celles du CPC.",
                            "", "", "Corriger le tableau 9 avant le dépôt", t[k] - v)
        self.resume_ecarts("T9", d0, "L05", "Tableau des provisions différent de la balance", "Clôture",
                           "Une provision doit être nettement précisée et probable pour être déductible ; une provision devenue "
                           "sans objet est rapportée au résultat (art. 10-I-F-2°).")
        if t and (t["dot_exp"] + t["dot_fin"] + t["dot_nc"]) > TOL:
            self.dem("Clôture", "Justification de chaque provision constituée dans l'exercice (nature, calcul, événement)",
                     "Déductibilité des provisions (art. 10-I-F-2°)")

    def stocks(self):
        T20, s = self.L["t20"], self.s
        if not T20:
            return
        d0 = len(self.rappro)
        self.rap("T20", "Stock final brut", T20["brut_fin"], s("31"), "Comptes 31")
        self.rap("T20", "Provisions sur stocks à la clôture", T20["prov_fin"], -s("391"), "Comptes 391")
        ini = self.L1["t20"].get("brut_fin") if self.L1 and self.L1.get("t20") else None
        self.rap("T20", "Stock initial brut", T20["brut_ini"], ini if ini is not None else s("31", attr="net_ouv"),
                 "Tableau 20 de la liasse précédente" if ini is not None else "Soldes d'ouverture des comptes 31")
        self.resume_ecarts("T20", d0, "L06", "État des stocks différent de la balance", "Stocks",
                           "Les stocks sont évalués au prix de revient ou au cours du jour s'il est inférieur (art. 8-I).")
        if T20["prov_fin"] > TOL:
            self.dem("Stocks", "Calcul de la provision pour dépréciation des stocks (articles, valeur, motif)",
                     "Provision déductible si la dépréciation est probable et chiffrée (art. 10-I-F-2°)")

    # ------------------------------------------------------------------ TVA
    def tva(self):
        T, s = self.L["t12"], self.s
        if not T:
            return
        d0 = len(self.rappro)
        self.rap("T12", "TVA facturée : solde de fin", T.get("facturee", {}).get("fin", 0.0), -s("4455"), "Comptes 4455")
        self.rap("T12", "TVA récupérable sur charges : solde de fin", T.get("sur_charges", {}).get("fin", 0.0), s("34552"),
                 "Comptes 34552")
        self.rap("T12", "TVA récupérable sur immobilisations : solde de fin", T.get("sur_immobilisations", {}).get("fin", 0.0),
                 s("34551"), "Comptes 34551")
        if self.L1 and self.L1.get("t12"):
            for k, lib_ in (("facturee", "TVA facturée"), ("sur_charges", "TVA récupérable sur charges"),
                            ("sur_immobilisations", "TVA récupérable sur immobilisations")):
                if k in T and k in self.L1["t12"]:
                    self.rap("T12", f"{lib_} : solde de début", T[k]["debut"], self.L1["t12"][k]["fin"],
                             "Solde de fin du tableau 12 de la liasse précédente")
        self.resume_ecarts("T12", d0, "L07", "Tableau de la TVA différent de la balance", "TVA")
        export = (t6(self.L, "ventes de marchandises a l etranger") + t6(self.L, "ventes de biens a l etranger") +
                  t6(self.L, "ventes de services a l etranger"))
        devises = (self.L["c4"].get("produits") or {}).get("entree", 0.0)
        export = max(export, devises)
        facturee = T.get("facturee", {}).get("operations", 0.0)
        if self.ca > TOL and facturee <= TOL:
            if export >= 0.95 * self.ca:
                self.pt("tva", "TVA", "L07", "information", "Chiffre d'affaires à l'export sans TVA facturée",
                        f"Chiffre d'affaires {fr(self.ca)}, dont ventes à l'étranger {fr(export)} ; aucune TVA facturée",
                        "", "Exonération avec droit à déduction des ventes et services à l'export, à condition de justifier "
                            "l'exportation : documents douaniers pour les produits ; facture au client étranger et preuve du "
                            "paiement en devises pour les services (art. 92-I-1°).", "",
                        "Obtenir les justificatifs d'export pour l'échantillon des factures")
                self.dem("TVA", "Justificatifs d'export : documents douaniers, ou factures aux clients étrangers et avis de "
                                "rapatriement des devises", "Exonération de TVA à l'export (art. 92-I-1°)", 1)
            else:
                self.pt("tva", "TVA", "L07", "anomalie", "Chiffre d'affaires sans TVA facturée",
                        f"Chiffre d'affaires {fr(self.ca)} ; ventes à l'étranger {fr(export)} ; aucune TVA facturée au tableau 12",
                        "", "Hors exportation justifiée (art. 92-I-1°) ou exonération prévue par la loi, la TVA est due sur "
                            "le chiffre d'affaires.", "", "Identifier le régime de chaque vente",
                        self.ca - export)
        elif export > TOL:
            self.dem("TVA", "Justificatifs d'export : documents douaniers, ou factures aux clients étrangers et avis de "
                            "rapatriement des devises", "Exonération de TVA à l'export (art. 92-I-1°)")
        due = T.get("due", {}).get("fin", 0.0)
        due1 = ((self.L1 or {}).get("t12") or {}).get("due", {}).get("fin")
        if due < -TOL:
            persist = due1 is not None and due1 < -TOL
            self.pt("tva", "TVA", "L07", "attention" if persist else "information",
                    "Crédit de TVA " + ("persistant" if persist else "à la clôture"),
                    f"Crédit de TVA {fr(-due)} à la clôture" + (f", {fr(-due1)} à la clôture précédente" if persist else ""),
                    "Un crédit qui dure peut cacher une TVA récupérable non justifiée.",
                    "Le crédit n'est remboursable que dans les cas prévus, notamment pour les opérations à l'export ou en "
                    "suspension (art. 103) ; le droit à déduction s'exerce dans l'année, sous peine d'une amende de 15 % "
                    "(art. 101-3°, 204 bis)." + (" Les ventes à l'export ouvrent droit au remboursement, sur demande "
                                                  "trimestrielle." if export > TOL else ""), "",
                    "Rapprocher le crédit des déclarations et, à l'export, vérifier les demandes de remboursement", -due)

    # ------------------------------------------------------------------ capital, associés, affectation
    def capital(self):
        T13, s = self.L["t13"], self.s
        cap_bal = -s("1111")
        cap = T13.get("capital") or self.L["passif"]["lignes"].get("111", {}).get("n", 0.0)
        d0 = len(self.rappro)
        self.rap("T13", "Montant du capital", cap, cap_bal, "Comptes 1111")
        tot = T13.get("totaux") or {}
        ass = T13["associes"]
        if ass:
            souscrit = sum(a["souscrit"] for a in ass) or tot.get("souscrit", 0.0)
            self.rap("T13", "Capital souscrit (total des associés)", souscrit, cap_bal, "Comptes 1111")
            titres = sum(a["titres_n"] for a in ass)
            nominal = next((a["nominal"] for a in ass if a["nominal"]), 0.0)
            if titres and nominal and abs(titres * nominal - cap) > TOL:
                self.pt("associes", "Capital et associés" if False else "Capitaux propres", "L08", "anomalie",
                        "Répartition du capital incohérente",
                        f"{titres:,.0f} titres × {fr(nominal)} = {fr(titres * nominal)}, capital {fr(cap)}".replace(",", " "),
                        "", "", "Le capital doit correspondre au nombre de titres multiplié par la valeur nominale.",
                        "Corriger le tableau 13", titres * nominal - cap)
        self.resume_ecarts("T13", d0, "L08", "Capital de la liasse différent de la balance", "Capitaux propres")
        if cap > TOL and not ass:
            self.pt("associes", "Capitaux propres", "L08", "attention", "Répartition du capital non renseignée",
                    "Le tableau 13 ne liste aucun associé",
                    "", "Le type de chaque associé (personne physique, société marocaine, non-résident) détermine la retenue "
                        "à la source sur les dividendes et les intérêts.", "Les associés et leurs titres doivent être identifiés.",
                    "Obtenir la liste des associés et compléter le tableau 13")
            self.dem("Capitaux propres", "Liste des associés : nom ou raison sociale, CNI ou identifiant fiscal, nombre de "
                                         "titres au début et à la fin de l'exercice", "Tableau 13", 1)
        # libération
        libere = sum(a["libere"] for a in ass) if ass else tot.get("libere", 0.0)
        souscrit = sum(a["souscrit"] for a in ass) if ass else tot.get("souscrit", 0.0)
        non_libere = max(round(souscrit - libere, 2), 0.0) if souscrit else max(s("1119", "3461"), 0.0)
        self.capital_non_libere = non_libere
        if non_libere > TOL:
            self.pt("associes", "Capitaux propres", "L08", "attention", "Capital non entièrement libéré",
                    f"Capital souscrit non libéré : {fr(non_libere)}",
                    "Le capital non appelé vient en déduction des capitaux propres.",
                    "Tant que le capital n'est pas entièrement libéré, les intérêts des comptes courants d'associés ne sont "
                    "pas déductibles (art. 10-II-A-2°).",
                    "La libération du solde doit intervenir dans le délai prévu par la loi et les statuts.",
                    "Obtenir l'état de libération et l'appel de fonds", non_libere)
        # associés : type et changements
        tot_titres = sum(a["titres_n"] for a in ass) or 1.0
        avant = {norm(nom_tiers(a)): a for a in ((self.L1 or {}).get("t13", {}) or {}).get("associes", [])}
        changements = []
        for a in ass:
            code, libelle = type_tiers(a)
            part = a["titres_n"] / tot_titres if tot_titres else 0.0
            self.sections["associes"].append({"nom": nom_tiers(a), "type": libelle, "code": code, "part": part,
                                              "titres_n1": a["titres_n1"], "titres_n": a["titres_n"]})
            ref_n1 = avant.get(norm(nom_tiers(a)), {}).get("titres_n", a["titres_n1"])
            if abs((ref_n1 or 0) - a["titres_n"]) > 0.5:
                changements.append(f"{nom_tiers(a)} : {ref_n1:,.0f} → {a['titres_n']:,.0f}".replace(",", " "))
        for k, a in avant.items():
            if k and k not in {norm(nom_tiers(x)) for x in ass} and a["titres_n"]:
                changements.append(f"{nom_tiers(a)} : sorti ({a['titres_n']:,.0f} titres)".replace(",", " "))
        if changements:
            self.pt("associes", "Capitaux propres", "L08", "attention", "Mouvements de titres entre associés",
                    "; ".join(changements[:6]),
                    "",
                    "La cession de parts ou d'actions d'une société non cotée doit être enregistrée dans les 30 jours "
                    "(art. 127-I-A-1°-c, 128-I). Elle est exonérée de droits avec l'attestation que la société n'est pas "
                    "immobilière (art. 129-IV-25°) ; les titres d'une société immobilière ou à prépondérance immobilière "
                    "supportent 5 % (art. 133-I-G-4°), et les titres reçus pour un apport en nature cédés dans les 4 ans "
                    "supportent les droits de mutation du bien apporté.",
                    "La cession de parts sociales d'une SARL à un tiers suppose l'agrément des associés prévu par la loi et "
                    "les statuts ; elle doit être constatée par écrit et rendue opposable à la société.",
                    "Obtenir les actes de cession, leur enregistrement et le procès-verbal d'agrément")
            self.dem("Capitaux propres", "Actes de cession de titres de l'exercice, preuve de leur enregistrement et "
                                         "procès-verbal d'agrément", "Mouvements de titres au tableau 13", 1)

    def affectation(self):
        T14, L, s = self.L["t14"], self.L, self.s
        o, a = T14.get("origine", {}), T14.get("affectation", {})
        if not o and not a:
            return
        d0 = len(self.rappro)
        rn1 = (self.L1["cpc"]["soldes"].get("XIII", {}).get("total") if self.L1 else
               L["passif"]["lignes"].get("119", {}).get("n1"))
        self.rap("T14", "Résultat à affecter", o.get("resultat", 0.0), rn1 or 0.0,
                 "Résultat net de la liasse précédente" if self.L1 else "Colonne « exercice précédent » du bilan")
        self.rap("T14", "Report à nouveau d'origine", o.get("report_a_nouveau", 0.0),
                 L["passif"]["lignes"].get("116", {}).get("n1", 0.0), "Colonne « exercice précédent » du bilan")
        self.rap("T14", "Affecté à la réserve légale", a.get("reserve_legale", 0.0), s("1140", attr="mc"),
                 "Mouvements créditeurs du compte 1140")
        self.rap("T14", "Affecté aux autres réserves", a.get("autres_reserves", 0.0), s("115", attr="mc"),
                 "Mouvements créditeurs des comptes 115")
        self.rap("T14", "Dividendes", a.get("dividendes", 0.0), s("4465", attr="mc"), "Mouvements créditeurs du compte 4465")
        self.rap("T14", "Report à nouveau après affectation", a.get("report_a_nouveau", 0.0),
                 L["passif"]["lignes"].get("116", {}).get("n", 0.0), "Report à nouveau du bilan de clôture")
        if abs(o.get("total", 0.0) - a.get("total", 0.0)) > TOL:
            self.pt("affectation", "Capitaux propres", "L09", "anomalie", "Tableau 14 déséquilibré",
                    f"Total A {fr(o.get('total', 0.0))}, total B {fr(a.get('total', 0.0))}", "", "", "",
                    "Corriger le tableau 14", o.get("total", 0.0) - a.get("total", 0.0))
        self.resume_ecarts("T14", d0, "L09", "Affectation du résultat différente de la comptabilité", "Capitaux propres")
        res = o.get("resultat", 0.0)
        ran = o.get("report_a_nouveau", 0.0)
        cap = self.L["t13"].get("capital") or L["passif"]["lignes"].get("111", {}).get("n", 0.0)
        r114 = L["passif"]["lignes"].get("114", {}).get("n1", 0.0)
        legale = a.get("reserve_legale", 0.0)
        requis = 0.0
        if res > TOL and self.forme in ("SA", "SARL"):
            base = res + min(ran, 0.0)
            plafond = cap / 10 if self.forme == "SA" else cap / 5
            requis = round(max(min(base * 0.05, plafond - r114), 0.0), 2) if base > 0 else 0.0
            if legale + TOL < requis:
                jur = ("Prélèvement d'un vingtième (5 %) du bénéfice, diminué des pertes antérieures, tant que la réserve "
                       "n'atteint pas le dixième du capital, à peine de nullité de toute délibération contraire (loi 17-95, "
                       "art. 329)." if self.forme == "SA" else
                       "Prélèvement d'un vingtième des bénéfices nets, avant tout partage, jusqu'à ce que la réserve atteigne "
                       "le cinquième du capital (Dahir des obligations et contrats).")
                self.pt("affectation", "Capitaux propres", "L09", "anomalie", "Dotation à la réserve légale insuffisante",
                        f"Résultat {fr(res)}, réserve légale à l'ouverture {fr(r114)}, capital {fr(cap)} : dotation requise "
                        f"{fr(requis)}, dotation faite {fr(legale)}", "", "", jur,
                        "Faire régulariser la dotation par l'assemblée", requis - legale)
        distrib = a.get("dividendes", 0.0) + a.get("tantiemes", 0.0)
        if distrib > TOL:
            distribuable = res + ran - requis + o.get("prelevements_reserves", 0.0) + o.get("instance", 0.0)
            if distrib > distribuable + TOL:
                self.pt("affectation", "Capitaux propres", "L09", "anomalie", "Distribution supérieure au bénéfice distribuable",
                        f"Dividendes et tantièmes {fr(distrib)} ; bénéfice distribuable {fr(distribuable)}",
                        "", "", "Un dividende prélevé sur un bénéfice non distribuable est un dividende fictif"
                                + (" (loi 17-95, art. 330 et 331)." if self.forme == "SA" else "."),
                        "Obtenir le procès-verbal et le calcul du bénéfice distribuable", distrib - distribuable)
            fp = L["actif"]["lignes"].get("211", {}).get("n1", 0.0)
            if self.forme == "SA" and fp > TOL:
                self.pt("affectation", "Capitaux propres", "L09", "attention",
                        "Distribution alors que des frais préliminaires restent à amortir",
                        f"Frais préliminaires nets à l'ouverture {fr(fp)} ; distribution {fr(distrib)}", "", "",
                        "Loi 17-95 : pas de distribution tant que les frais d'établissement ne sont pas amortis, sauf "
                        "réserves libres d'un montant au moins égal.", "Vérifier les réserves libres disponibles")
            self.dem("Capitaux propres", "Procès-verbal de l'assemblée qui a approuvé les comptes et affecté le résultat",
                     "Tableau 14", 1)
            self._retenue_dividendes(a.get("dividendes", 0.0))
        if a.get("tantiemes", 0.0) > TOL or self.s("6181") > TOL or t6(L, "jetons de presence") > TOL:
            m = max(a.get("tantiemes", 0.0), self.s("6181"), t6(L, "jetons de presence"))
            self.pt("affectation", "Associés et parties liées", "L09", "information", "Tantièmes et jetons de présence",
                    f"Montant : {fr(m)}",
                    "Comptabilisés au compte 6181.",
                    "Administrateur résident : revenu salarial (art. 56) ; s'il n'est pas salarié de la société, retenue de "
                    "30 % (art. 73-II-G-1°, 156-I). Administrateur non résident : retenue comme sur les dividendes "
                    "(art. 13-III).", "Montant voté par l'assemblée.",
                    "Obtenir la liste des bénéficiaires, leur résidence et la preuve des retenues versées", m)
        # dividendes restés à payer
        d_ouv = -s("4465", attr="net_ouv")
        d_fin = -s("4465")
        if self.forme == "SA" and d_ouv > TOL and d_fin > TOL and s("4465", attr="md") + TOL < d_ouv:
            self.pt("affectation", "Associés et parties liées", "L09", "attention", "Dividendes de l'exercice précédent non payés",
                    f"Dividendes à payer à l'ouverture {fr(d_ouv)}, à la clôture {fr(d_fin)}", "", "",
                    "Dans une SA, les dividendes sont mis en paiement dans les 9 mois de la clôture de l'exercice.",
                    "Obtenir l'échéancier de paiement", d_fin)

    def _retenue_dividendes(self, dividendes: float):
        taux = taux_dividendes(self.annee)
        ass = self.sections["associes"]
        if not ass:
            self.dem("Associés et parties liées", "Bordereaux de versement de la retenue à la source sur les dividendes et "
                                                  "attestations des associés sociétés", "Dividendes distribués")
            return
        attendu = 0.0
        for x in ass:
            montant = round(dividendes * x["part"], 2)
            if x["code"] == "sm":
                r, regime = 0.0, ("Exonérée si l'associé remet l'attestation de propriété des titres avec son numéro "
                                  "d'identification à l'IS (art. 6-I-C-1°)")
            elif x["code"] == "se":
                r, regime = taux, ("Non-résident : retenue au taux des produits des actions (art. 19-IV-B, 247-XXXVII-C), "
                                   "sous réserve de la convention fiscale")
            else:
                r, regime = taux, "Personne physique : retenue libératoire (art. 73-II-B-7°, 247-XXXVII-C)"
            ret = round(montant * r, 2) if r is not None else None
            attendu += ret or 0.0
            self.sections["dividendes"].append({"nom": x["nom"], "type": x["type"], "part": x["part"], "dividende": montant,
                                                "taux": r, "retenue": ret, "regime": regime})
        self.pt("dividendes", "Impôts et taxes", "L09", "attention", "Retenue à la source sur les dividendes distribués",
                f"Dividendes {fr(dividendes)} ; retenue attendue {fr(attendu)}" +
                ("" if taux is not None else " (taux non déterminé pour cette année)"),
                "", "La retenue est due au versement, à la mise à disposition ou à l'inscription en compte courant de "
                    "l'associé, et versée dans le mois suivant (art. 171-I-A, 174-II-A).", "",
                "Obtenir les bordereaux de versement et les attestations des associés sociétés", attendu)
        self.dem("Impôts et taxes", "Bordereaux de versement de la retenue à la source sur les dividendes et attestations de "
                                    "propriété des titres des associés sociétés", "Dividendes distribués", 1)

    # ------------------------------------------------------------------ prêts des associés et des tiers
    def prets(self):
        T18, s = self.L["t18"], self.s
        cap = self.L["t13"].get("capital") or -s("1111")
        int_ass = sum(x["interets_exercice"] for x in T18["associes"])
        int_cc = s("63114")
        d0 = len(self.rappro)
        self.rap("T18", "Intérêts de l'exercice versés aux associés", int_ass, int_cc, "Comptes 63114")
        self.resume_ecarts("T18", d0, "L10", "Intérêts des associés différents de la balance", "Associés et parties liées")
        for zone in ("associes", "tiers"):
            for x in T18[zone]:
                code, libelle = type_tiers(x)
                self.sections["prets"].append({"zone": "Associé" if zone == "associes" else "Tiers", "nom": nom_tiers(x),
                                               "type": libelle, "montant": x["montant"], "taux": x["taux"],
                                               "interets": x["interets_exercice"],
                                               "retenue": round(x["interets_exercice"] * 0.20, 2)})
        if int_cc > TOL and not T18["associes"]:
            self.pt("prets", "Associés et parties liées", "L10", "anomalie", "Intérêts de comptes courants sans tableau 18",
                    f"Intérêts des comptes courants comptabilisés : {fr(int_cc)} ; aucun prêteur au tableau 18", "",
                    "Le tableau 18 est la condition pour vérifier la déductibilité (art. 10-II-A-2°).", "",
                    "Compléter le tableau 18 (prêteur, montant, date, taux)")
        interets = max(int_ass, int_cc)
        if interets > TOL:
            prets = sum(x["montant"] for x in T18["associes"]) or -s("4463")
            non_ded, motifs = 0.0, []
            if getattr(self, "capital_non_libere", 0.0) > TOL:
                non_ded, motifs = interets, ["capital non entièrement libéré"]
            elif prets > cap + TOL and prets > 0:
                non_ded = round(interets * (prets - cap) / prets, 2)
                motifs.append(f"sommes avancées {fr(prets)} supérieures au capital {fr(cap)}")
            if non_ded:
                self._regle("intérêts des comptes courants d'associés non déductibles", "art. 10-II-A-2°", non_ded,
                            self._t3_porte("reintegrations", "interet", "compte courant", "associe"), "reintegrations", (),
                            "anomalie", "Intérêts déductibles seulement si le capital est entièrement libéré, dans la limite "
                                        "du capital et du taux fixé par arrêté : " + ", ".join(motifs))
            self.pt("prets", "Associés et parties liées", "L10", "attention", "Intérêts versés aux associés",
                    f"Intérêts {fr(interets)} ; taux indiqués : " +
                    (", ".join(sorted({_pct(x['taux'] if x['taux'] < 1 else x['taux'] / 100) for x in T18['associes'] if x['taux']}))
                     or "non indiqués"),
                    "", "Taux déductible plafonné par l'arrêté annuel du ministre des finances (art. 10-II-A-2°). Retenue de "
                        "20 % sur les intérêts versés à une société (art. 19-IV-C, qui doit décliner RC et IF) ou à une "
                        "personne physique (art. 73-II-F-1°).",
                    "Convention d'avance en compte courant soumise à la procédure des conventions réglementées.",
                    "Comparer le taux au taux de l'arrêté de l'année ; obtenir la convention et la preuve des retenues", interets)
            self.dem("Associés et parties liées", "Conventions d'avances en compte courant, calcul des intérêts et "
                                                  "bordereaux de retenue à la source", "Intérêts versés aux associés")
        # prêts consentis aux associés
        deb = self.L["actif"]["lignes"].get("346", {}).get("brut", 0.0)
        if deb > TOL:
            jur = ("SARL : il est interdit, à peine de nullité, aux gérants et associés personnes physiques (et à leurs "
                   "proches) d'emprunter auprès de la société ou de se faire consentir un découvert en compte courant (loi 5-96)."
                   if self.forme == "SARL" else
                   "SA : il est interdit, à peine de nullité, aux administrateurs personnes physiques de contracter des "
                   "emprunts auprès de la société ou de se faire consentir un découvert (loi 17-95)." if self.forme == "SA"
                   else "Prêts et découverts consentis aux dirigeants et associés personnes physiques interdits dans les SA "
                        "et les SARL.")
            self.pt("prets", "Associés et parties liées", "L10", "anomalie", "Comptes d'associés débiteurs",
                    f"Comptes d'associés à l'actif : {fr(deb)}",
                    "Une avance à un associé est une créance à justifier et à recouvrer.",
                    "Une avance sans intérêts à un associé peut être requalifiée en distribution ou en libéralité.", jur,
                    "Identifier les bénéficiaires et obtenir le remboursement ou la régularisation", deb)

    # ------------------------------------------------------------------ locations
    def locations(self):
        T19, s = self.L["t19"], self.s
        loyers = s("6131")
        d0 = len(self.rappro)
        k = sum(x["montant_charges"] for x in T19 if isinstance(x["montant_charges"], (int, float)))
        self.rap("T19", "Loyers compris dans les charges", k, loyers, "Comptes 6131")
        self.resume_ecarts("T19", d0, "L11", "Tableau des locations différent de la balance", "Fournisseurs et achats")
        if loyers > TOL and not T19:
            self.pt("bailleurs", "Fournisseurs et achats", "L11", "anomalie", "Locations comptabilisées sans tableau 19",
                    f"Locations et charges locatives : {fr(loyers)}", "",
                    "Le tableau 19 identifie les bailleurs et commande la retenue à la source sur les loyers.", "",
                    "Obtenir les baux et compléter le tableau 19")
            self.dem("Fournisseurs et achats", "Baux et contrats de location (bailleur, CNI ou identifiant fiscal, loyer annuel)",
                     "Tableau 19 et retenue sur les loyers", 1)
            return
        noms_associes = {m for a in self.sections["associes"] for m in _mots(a["nom"])}
        par_bailleur: dict[str, list] = {}
        for x in T19:
            par_bailleur.setdefault(norm(nom_tiers(x)) or norm(x["nature"]), []).append(x)
        gros_payeur = self.ca >= 200e6
        attendu_tot = 0.0
        for _, xs in par_bailleur.items():
            x = xs[0]
            code, libelle = type_tiers(x)
            annuel = sum(v["montant_annuel"] for v in xs if isinstance(v["montant_annuel"], (int, float)))
            if code in ("pp", "pe", "?") and not x.get("if"):
                if annuel <= 40000:
                    t, regime = 0.0, "Loyer annuel par propriétaire de 40 000 DH au plus : pas de retenue (art. 160 bis)"
                elif annuel < 120000:
                    t, regime = 0.10, "Retenue de 10 % sur le loyer brut (art. 73-II-B-5°, 160 bis)"
                else:
                    t, regime = 0.15, "Retenue de 15 % sur le loyer brut (art. 73-II-C-4°, 160 bis)"
                regime += " ; déclaration annuelle avant le 1er mars (art. 154 bis)"
            elif code in ("pp", "?"):
                t, regime = 0.05, ("Personne physique avec identifiant fiscal : 5 % si elle est imposée au résultat net "
                                   "réel ou simplifié (art. 73-II-A) ; sinon régime des revenus fonciers")
            elif code == "sm":
                t = 0.05 if gros_payeur else 0.0
                regime = ("Société : retenue de 5 % car le chiffre d'affaires du locataire atteint 200 MDH (art. 19-IV-A)"
                          if gros_payeur else "Société : pas de retenue (chiffre d'affaires du locataire inférieur à 200 MDH, "
                                              "art. 19-IV-A) ; loyer soumis à la TVA")
            else:
                t, regime = None, "Bailleur sans identifiant fiscal marocain : régime à déterminer"
            ret = round(annuel * t, 2) if t is not None else None
            attendu_tot += ret or 0.0
            lie = bool(_mots(nom_tiers(x)) & noms_associes)
            self.sections["bailleurs"].append({"nom": nom_tiers(x) or "(non indiqué)", "type": libelle, "bien": x["nature"],
                                               "annuel": annuel, "taux": t, "retenue": ret, "regime": regime, "lie": lie})
            if lie:
                self.pt("bailleurs", "Associés et parties liées", "L11", "attention", "Local loué à un associé",
                        f"{nom_tiers(x)} : loyer annuel {fr(annuel)} ({x['nature']})", "",
                        "Un loyer supérieur à la valeur locative normale est une libéralité non déductible (art. 11-IV).",
                        "Convention réglementée : autorisation et rapport spécial (SA, loi 17-95) ou rapport à l'assemblée (SARL, loi 5-96).",
                        "Obtenir le bail, une référence de loyer de marché et l'approbation de la convention", annuel)
        if attendu_tot > TOL:
            self.pt("bailleurs", "Impôts et taxes", "L11", "attention", "Retenue à la source sur les loyers",
                    f"Retenue attendue sur les loyers de l'exercice : {fr(attendu_tot)}", "",
                    "Retenue versée avant la fin du mois suivant le paiement (art. 174-IV) ; état des loyers joint à la "
                    "déclaration des rémunérations versées à des tiers (art. 151-V).", "",
                    "Obtenir les bordereaux de versement et la déclaration annuelle", attendu_tot)
            self.dem("Impôts et taxes", "Bordereaux de versement de la retenue sur les loyers et déclaration annuelle des loyers",
                     "Retenue sur les loyers (art. 160 bis, 154 bis)", 1)

    # ------------------------------------------------------------------ participations
    def participations(self):
        T11, s = self.L["t11"], self.s
        d0 = len(self.rappro)
        prix = sum(x["prix"] for x in T11 if isinstance(x["prix"], (int, float)))
        vnc = sum(x["vnc"] for x in T11 if isinstance(x["vnc"], (int, float)))
        self.rap("T11", "Prix d'acquisition des titres de participation", prix, s("251"), "Comptes 251")
        self.rap("T11", "Valeur nette des titres", vnc, s("251") + s("2951"), "Comptes 251 et 2951")
        self.rap("T11", "Produits des participations", sum(x["produits"] for x in T11 if isinstance(x["produits"], (int, float))),
                 -s("7321"), "Comptes 7321")
        self.resume_ecarts("T11", d0, "L12", "Tableau des titres de participation différent de la balance", "Immobilisations")
        if s("251") > TOL and not T11:
            self.pt("participations", "Associés et parties liées", "L12", "attention", "Titres de participation sans tableau 11",
                    f"Titres de participation : {fr(s('251'))}", "", "", "", "Compléter le tableau 11")
        gros = self.ca >= 50e6 or self.e["masses"]["total_actif"] >= 50e6
        tiers = self._noms_grand_livre()
        for x in T11:
            if not x["raison_sociale"]:
                continue
            pct = x["participation"] if isinstance(x["participation"], (int, float)) else 0.0
            pct = pct / 100 if pct > 1 else pct
            sn = x["situation_nette"] if isinstance(x["situation_nette"], (int, float)) else 0.0
            v = x["vnc"] if isinstance(x["vnc"], (int, float)) else 0.0
            quote = round(sn * pct, 2) if pct else None
            etrangere = not x["if"]
            ops = sorted({c for m in _mots(x["raison_sociale"]) for c in tiers.get(m, [])})
            self.sections["participations"].append({"nom": x["raison_sociale"], "if": x["if"], "part": pct, "vnc": v,
                                                    "quote_part": quote, "produits": x["produits"], "comptes": ", ".join(ops[:6]),
                                                    "etrangere": etrangere})
            if quote is not None and sn and v > quote + TOL:
                self.pt("participations", "Immobilisations", "L12", "attention", "Titre de participation à déprécier ?",
                        f"{x['raison_sociale']} : valeur nette {fr(v)}, quote-part de la situation nette {fr(quote)}",
                        "La valeur d'inventaire d'un titre (valeur d'usage) inférieure à sa valeur nette appelle une provision.",
                        "Provision déductible si la dépréciation est probable et chiffrée (art. 10-I-F-2°).", "",
                        "Obtenir les derniers états de la société détenue et apprécier sa valeur d'usage", v - quote)
            if ops:
                self.pt("participations", "Associés et parties liées", "L12", "attention" if etrangere and gros else "information",
                        "Opérations avec une société détenue",
                        f"{x['raison_sociale']} apparaît dans les comptes : {', '.join(ops[:6])}",
                        "Partie liée : opérations et soldes à présenter dans l'état des informations complémentaires.",
                        "Les bénéfices transférés par majoration ou minoration des prix entre entreprises liées sont rapportés "
                        "au résultat (art. 213-II)." + (" Avec une entreprise liée située hors du Maroc, la documentation des "
                                                        "prix de transfert est exigée dès 50 MDH de chiffre d'affaires ou "
                                                        "d'actif brut (art. 214-III-A)." if etrangere else ""),
                        "Convention avec une société ayant des dirigeants communs : procédure des conventions réglementées.",
                        "Obtenir les contrats, la politique de prix" + (" et la documentation des prix de transfert"
                                                                        if etrangere and gros else ""))

    def _noms_grand_livre(self) -> dict[str, set]:
        out: dict[str, set] = {}
        if self.gl is None:
            for c in self.bal:
                for m in _mots(c.libelle or ""):
                    if chiffres(c.numero)[:2] in ("34", "44", "24", "25", "48"):
                        out.setdefault(m, set()).add(c.numero)
            return out
        for n, lib_ in self.gl.libelles.items():
            if chiffres(n)[:2] in ("34", "44", "24", "25", "48", "71", "61"):
                for m in _mots(lib_):
                    out.setdefault(m, set()).add(n)
        return out

    # ------------------------------------------------------------------ ESG, tableau de financement, devises, méthodes
    def esg_tf(self):
        L, m = self.L, self.e["masses"]
        d0 = len(self.rappro)
        tf = L["tf"]

        def tfv(cle):
            return next((v["d"] for k, v in tf.items() if k.startswith(cle)), None)

        for cle, lib_, ours in (("fonds de roulement fonctionnel", "Fonds de roulement fonctionnel",
                                 m["financement_permanent"] - m["actif_immobilise"]),
                                ("besoin de financement global", "Besoin de financement global",
                                 m["actif_circulant"] - m["passif_circulant"]),
                                ("tresorerie nette", "Trésorerie nette", m["tresorerie_actif"] - m["tresorerie_passif"])):
            v = tfv(cle)
            if v is not None:
                self.rap("TF", lib_, v, round(ours, 2), "Bilan établi sur la balance")
        dist_tf = next((v["e"] or v["d"] for k, v in tf.items() if k.startswith("distribution de benefices")), 0.0)
        div = L["t14"].get("affectation", {}).get("dividendes", 0.0)
        if abs(abs(dist_tf) - div) > TOL:
            self.rap("TF", "Distributions de bénéfices (tableau 14)", abs(dist_tf), div, "Dividendes du tableau 14")
        self.resume_ecarts("TF", d0, "L13", "Tableau de financement différent du bilan", CYCLE)

    def devises(self):
        c4 = self.L["c4"]
        if not c4:
            return
        sorties = (c4.get("charges") or {}).get("sortie", 0.0)
        immos = (c4.get("immobilisations brutes") or {}).get("sortie", 0.0)
        entrees = (c4.get("produits") or {}).get("entree", 0.0)
        if sorties > TOL or immos > TOL:
            self.pt("devises", "Fournisseurs et achats", "L14", "attention", "Charges et achats payés en devises",
                    f"Charges en devises {fr(sorties)}, immobilisations en devises {fr(immos)} (tableau C4)",
                    "Dettes en devises à évaluer au cours de clôture (écarts de conversion).",
                    "Les rémunérations versées à des non-résidents (redevances, assistance technique, services) supportent "
                    "une retenue de 10 % (art. 15, 19-IV-B), sous réserve des conventions fiscales ; avec une entreprise liée "
                    "à l'étranger, les prix de transfert sont à justifier (art. 213-II, 214-III).", "",
                    "Obtenir la liste des factures de fournisseurs étrangers et les bordereaux de retenue", sorties + immos)
            self.dem("Fournisseurs et achats", "Factures des fournisseurs étrangers de services et bordereaux de retenue à la "
                                               "source", "Retenue sur les produits versés aux non-résidents (art. 15)")
        if (entrees > TOL or sorties > TOL) and abs(self.s("27", "37")) < TOL and abs(self.s("47", "17")) < TOL:
            self.pt("devises", "Clôture", "L14", "information", "Opérations en devises sans écart de conversion",
                    "Le tableau C4 montre des opérations en devises mais aucun écart de conversion n'est comptabilisé",
                    "Les créances et dettes en devises s'évaluent au cours de clôture.",
                    "Les écarts de conversion passif sont imposables et les écarts actif déductibles l'année de leur "
                    "constatation (art. 9-I-B-2°, 10-II-B).", "", "Vérifier les créances et dettes en devises à la clôture")

    def methodes(self):
        L = self.L
        for nom, cle, texte in (("C6", "c6", "Changements de méthodes déclarés"), ("A2", "a2", "Dérogations déclarées")):
            for t in L[cle]:
                self.sections["methodes"].append({"tableau": nom, "texte": t})
            if L[cle]:
                self.pt("methodes", CYCLE, "L15", "attention", texte,
                        f"Tableau {nom} : " + " ; ".join(L[cle][:3]),
                        "Tout changement ou dérogation doit être justifié et son effet sur le patrimoine, la situation "
                        "financière et le résultat chiffré ; les comptes de N-1 ne sont plus directement comparables.",
                        "Un changement de méthode d'amortissement ou d'évaluation peut modifier le résultat fiscal.", "",
                        "Obtenir la justification et le chiffrage")
        for nat, desc in L["t220"]:
            self.sections["methodes"].append({"tableau": "T220", "texte": f"{nat} : {desc}"})

    # ------------------------------------------------------------------ exercice précédent
    def precedent(self):
        L, L1 = self.L, self.L1
        if L1 is None:
            self.dem(CYCLE, "Liasse fiscale de l'exercice précédent (fichier Excel)",
                     "Comparatifs, déficits reportables, acomptes et répartition du capital au début de l'exercice", 2)
            return
        d0 = len(self.rappro)
        for code, v in L["actif"]["lignes"].items():
            x = L1["actif"]["lignes"].get(code)
            if x is not None:
                self.rap("Comparatif N-1", f"Actif : {v['libelle']}", v["n1"], x["net"], "Liasse de l'exercice précédent")
        for code, v in L["passif"]["lignes"].items():
            x = L1["passif"]["lignes"].get(code)
            if x is not None:
                self.rap("Comparatif N-1", f"Passif : {v['libelle']}", v["n1"], x["n"], "Liasse de l'exercice précédent")
        for code, v in L["cpc"]["lignes"].items():
            x = L1["cpc"]["lignes"].get(code)
            if x is not None:
                self.rap("Comparatif N-1", f"CPC : {v['libelle']}", v["n1"], x["total"], "Liasse de l'exercice précédent")
        self.resume_ecarts("Comparatif N-1", d0, "L16", "Colonne « exercice précédent » différente de la liasse précédente")
        if self.e_ouv:
            d1 = len(self.rappro)
            for code, x in L1["passif"]["lignes"].items():
                if code in ("119",):
                    continue
                ours = self.e_ouv["passif"].get(code, 0.0)
                self.rap("Ouverture", f"Passif : {x['libelle']}", x["n"] if code != "1119" else abs(x["n"]),
                         ours if code != "1119" else abs(ours), "Soldes d'ouverture de la balance")
            self.resume_ecarts("Ouverture", d1, "L16", "Soldes d'ouverture différents du bilan de la liasse précédente",
                               "Comparaison N-1")
        # acomptes (art. 170-I)
        is_n1 = L1["cpc"]["soldes"].get("XII", {}).get("total", 0.0)
        verses = self.s("3453", attr="md")
        if is_n1 > TOL and self.b1 is None:
            self.rap("Acomptes", "Acomptes attendus (impôt de l'exercice précédent)", verses, is_n1,
                     "Impôt sur les résultats de la liasse précédente ; liasse : débits du compte 3453")
            if verses + TOL < is_n1:
                self.pt("rappro", "Impôts et taxes", "L16", "attention", "Acomptes versés inférieurs à l'impôt de référence",
                        f"Impôt de l'exercice précédent {fr(is_n1)} ; acomptes comptabilisés {fr(verses)}", "",
                        "Quatre acomptes de 25 % de l'impôt de l'exercice de référence, avant la fin des 3e, 6e, 9e et 12e "
                        "mois (art. 170-I) ; à défaut, pénalité et majorations.", "",
                        "Obtenir les bordereaux de versement des acomptes", is_n1 - verses)
        if self.gl is not None and is_n1 > TOL:
            self._dates_acomptes(is_n1)

    def _dates_acomptes(self, is_n1):
        import datetime as dt
        du = self.L["identification"].get("du")
        if not du:
            return
        an = self.gl.a_nouveaux()
        paie = sorted((l.date, l.debit) for l in self.gl.lignes
                      if chiffres(l.compte).startswith("3453") and l.debit > 0 and l.journal not in an and l.date)
        retards = []
        for k in range(1, 5):
            m = du.month - 1 + 3 * k
            fin = dt.date(du.year + m // 12, m % 12 + 1, 1) - dt.timedelta(days=1)
            cumul = sum(x for d, x in paie if d <= fin)
            if cumul + TOL < is_n1 * 0.25 * k:
                retards.append(f"{k}e acompte (échéance {fin:%d/%m/%Y}) : versé {fr(cumul)} sur {fr(is_n1 * 0.25 * k)}")
        if retards:
            self.pt("rappro", "Impôts et taxes", "L16", "attention", "Acomptes versés en retard ou insuffisants",
                    "; ".join(retards), "", "Pénalité et majorations de retard (art. 170-IV).", "",
                    "Rapprocher les dates de versement des bordereaux-avis")

    # ------------------------------------------------------------------ ensemble
    def tout(self) -> dict:
        for f in (self.identification, self.bilan_cpc, self.capital, self.t3, self.immobilisations, self.provisions,
                  self.stocks, self.tva, self.affectation, self.prets, self.locations, self.participations, self.esg_tf,
                  self.devises, self.methodes, self.precedent):
            f()
        return {"rapprochements": self.rappro, "sections": self.sections, "constats": self.rv.constats,
                "demandes": self.rv.demandes, "forme": self.forme, "annee": self.annee,
                "identification": self.L["identification"], "fichier": os.path.basename(self.L["fichier"]),
                "fichier_n1": os.path.basename(self.L1["fichier"]) if self.L1 else None, "notes": self.L["notes"] + ((self.L1 or {}).get("notes") or [])}


def controler(L, L1, bal, b1=None, gl=None, forme="", exercice="", ctl_f=None, fournisseurs=None) -> dict:
    return Controle(L, L1, bal, b1, gl, forme, exercice, ctl_f, fournisseurs).tout()


def choisir(liasses: list[dict], annee: int | None) -> tuple[dict | None, dict | None]:
    """Liasse de l'exercice et liasse précédente, d'après l'année de clôture lue dans l'identification."""
    if not liasses:
        return None, None
    tri = sorted(liasses, key=lambda x: x.get("annee") or 0)
    if annee:
        n = next((x for x in tri if x.get("annee") == annee), None)
        p = next((x for x in tri if x.get("annee") == annee - 1), None)
        if n or p:
            return n, p
    return tri[-1], (tri[-2] if len(tri) > 1 else None)
