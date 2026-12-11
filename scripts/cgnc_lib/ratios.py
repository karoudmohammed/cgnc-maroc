"""Analyse par ratios, exercice et exercice précédent, avec le compte ou la ligne d'état qui fonde chaque montant.

L'exercice précédent vient, par ordre de préférence : de la balance N-1 ; de la liasse fiscale de l'exercice précédent ;
de la colonne « exercice précédent » de la liasse de l'exercice ; à défaut, des soldes d'ouverture (bilan seulement).
Aucun seuil n'est inventé : les signaux sont les seuils légaux (quart du capital, délais de paiement de la loi 69-21),
les changements de signe et les variations d'au moins 20 %.
"""
from __future__ import annotations

from . import etats as E
from .analytique import variation
from .grand_livre import fr

BASE_CM = ("711", "712", "716", "718", "732", "733", "738", "756", "7586")


def _d(a, b):
    return None if a is None or b is None or abs(b) < 0.005 else a / b


def _j(a, b):
    x = _d(a, b)
    return None if x is None else x * 360


def _s(*xs):
    return None if any(x is None for x in xs) else round(sum(xs), 2)


# ------------------------------------------------------------------ vues : les montants d'un exercice
def vue_balance(bal, e: dict, es: dict | None) -> dict:
    a = lambda k: e["actif"].get(k, {"brut": 0.0, "amort": 0.0})
    p = lambda k: e["passif"].get(k, 0.0)
    t = lambda k: E.cpc_total(e, k)
    m = e["masses"]
    v = {"source": "balance", "cp": m["capitaux_propres"], "fp": m["financement_permanent"], "ai": m["actif_immobilise"],
         "ac": m["actif_circulant"], "ta": m["tresorerie_actif"], "tp": m["tresorerie_passif"], "pc": m["passif_circulant"],
         "total": m["total_passif"], "dettes_fin": round(p("141") + p("148"), 2), "capital": -bal.somme(("1111",)),
         "res_119": p("119"), "clients": a("342")["brut"], "fournisseurs": p("441"),
         "stocks_net": round(sum(a(k)["brut"] - a(k)["amort"] for k in ("311", "312", "313", "314", "315")), 2),
         "st_311": a("311")["brut"], "st_312": a("312")["brut"],
         "st_prod": round(sum(a(k)["brut"] for k in ("313", "314", "315")), 2),
         "ca": e["soldes"]["CA"], "v711": t("711"), "v712": t("712"), "v713": t("713"), "v714": t("714"),
         "a611": t("611"), "a612": t("612"), "conso_mat": bal.somme(("6121", "6122", "6123", "6124")),
         "achats": bal.somme(("6111", "6121", "6122", "6123", "6125", "6126", "613", "614")),
         "personnel": t("617"), "interets": t("631"), "interets_cca": bal.somme(("63114",)),
         "is_": e["soldes"]["XII"], "rai": e["soldes"]["XI"], "rex": e["soldes"]["III"], "rn": e["soldes"]["XIII"],
         "tva_fact": bal.somme(("4455",), "mc"), "tva_ch": bal.somme(("34552",), "md"),
         "base_cm": -bal.somme(BASE_CM), "notes": []}
    if es:
        v.update(va=es["valeur_ajoutee"], ebe=es["ebe"], caf=es["caf"])
    else:
        v.update(va=None, ebe=None, caf=None)
    return v


def vue_ouverture(bal) -> dict:
    e0 = E.calculer(bal, ouverture=True)
    v = vue_balance(bal, e0, None)
    v["capital"] = -bal.somme(("1111",), "net_ouv")
    for k in ("ca", "v711", "v712", "v713", "v714", "a611", "a612", "conso_mat", "achats", "personnel", "interets",
              "interets_cca", "is_", "rai", "rex", "rn", "tva_fact", "tva_ch", "base_cm", "va", "ebe", "caf"):
        v[k] = None
    v["source"] = "ouverture"
    return v


def vue_liasse(L: dict, col: str) -> dict:
    """col = « n » (colonne de l'exercice de la liasse) ou « n1 » (sa colonne « exercice précédent »)."""
    act, pas, cpc, sol = L["actif"]["lignes"], L["passif"]["lignes"], L["cpc"]["lignes"], L["cpc"]["soldes"]
    ca_ = "n" if col == "n" else "n1"
    an = lambda k: act.get(k, {}).get("net" if col == "n" else "n1", 0.0)
    ab = lambda k: act.get(k, {}).get("brut", 0.0) if col == "n" else an(k)
    p = lambda k: pas.get(k, {}).get(ca_, 0.0)
    c = lambda k: cpc.get(k, {}).get("total" if col == "n" else "n1", 0.0)
    so = lambda k: sol.get(k, {}).get("total" if col == "n" else "n1", 0.0)
    ta, tp = L["actif"]["totaux"], L["passif"]["totaux"]
    tot = lambda d, k, x: d.get(k, {}).get(x, 0.0)
    xa = "net" if col == "n" else "n1"

    def t5(*debuts):
        vals = [x[ca_] for k, x in (L.get("t5") or {}).items() if k.startswith(debuts)]
        return next((x for x in vals if abs(x) > 0.005), vals[0] if vals else None)

    v = {"source": "liasse", "cp": tot(tp, "capitaux_propres", ca_), "fp": tot(tp, "financement_permanent", ca_),
         "ai": tot(ta, "immobilise", xa), "ac": tot(ta, "circulant", xa), "ta": tot(ta, "tresorerie", xa),
         "tp": tot(tp, "tresorerie", ca_), "pc": tot(tp, "passif_circulant", ca_), "total": tot(tp, "total", ca_),
         "dettes_fin": round(p("141") + p("148"), 2), "capital": p("111"), "res_119": p("119"),
         "clients": ab("342"), "fournisseurs": p("441"),
         "stocks_net": round(sum(an(k) for k in ("311", "312", "313", "314", "315")), 2),
         "st_311": ab("311"), "st_312": ab("312"), "st_prod": round(sum(ab(k) for k in ("313", "314", "315")), 2),
         "ca": c("CA") or round(c("711") + c("712"), 2), "v711": c("711"), "v712": c("712"), "v713": c("713"),
         "v714": c("714"), "a611": c("611"), "a612": c("612"), "conso_mat": c("612"),
         "achats": round(c("611") + c("612") + c("613"), 2), "personnel": c("617"), "interets": c("631"),
         "interets_cca": None, "is_": so("XII"), "rai": so("XI"), "rex": so("III"), "rn": so("XIII"),
         "tva_fact": None, "tva_ch": None,
         "base_cm": round(sum(c(k) for k in ("711", "712", "716", "718", "732", "733", "738", "756")), 2),
         "va": t5("valeur ajoutee"), "ebe": t5("excedent ou insuffisance brut"),
         "caf": t5("capacite d autofinancement"),
         "notes": ["Montants tirés de la liasse : créances clients nettes de provisions, délais calculés hors taxe, "
                   "achats et consommation de matières pris sur les lignes du CPC (variations de stocks comprises)."]}
    if not v["va"]:  # tableau 5 absent ou vide : soldes recalculés sur les lignes du CPC
        v["va"] = round(c("711") - c("611") + c("712") + c("713") + c("714") - c("612") - c("613"), 2)
    if not v["ebe"]:
        v["ebe"] = round(v["va"] + c("716") - c("616") - c("617"), 2)
    return v


# ------------------------------------------------------------------ calcul
def cotisation_minimale(v) -> float | None:
    return None if v.get("base_cm") is None else max(round(v["base_cm"] * 0.0025, 2), 3000.0)


def _valeurs(v: dict | None, annee: int | None) -> dict:
    """Valeur de chaque ratio pour un exercice (None si l'exercice ou le montant manque)."""
    if v is None:
        return {}
    g = v.get
    r = {}
    r["autonomie"] = _d(g("cp"), g("total"))
    r["endettement"] = _d(g("dettes_fin"), g("cp")) if g("cp") and g("cp") > 0 else None
    caf = g("caf")
    r["capacite"] = _d(g("dettes_fin"), caf) if caf is not None and caf > 0 else None
    r["couverture"] = _d(g("fp"), g("ai"))
    r["frf"] = _s(g("fp"), None if g("ai") is None else -g("ai"))
    r["bfg"] = _s(g("ac"), None if g("pc") is None else -g("pc"))
    r["tn"] = _s(g("ta"), None if g("tp") is None else -g("tp"))
    r["cp_capital"] = _d(g("cp"), g("capital")) if g("capital") and g("capital") > 0 else None
    r["liq_gen"] = _d(g("ac"), g("pc"))
    r["liq_red"] = _d(_s(g("ac"), None if g("stocks_net") is None else -g("stocks_net")), g("pc"))
    r["liq_imm"] = _d(g("ta"), g("pc"))
    ca_ttc = _s(g("ca"), g("tva_fact") or 0.0) if g("ca") is not None else None
    achats_ttc = _s(g("achats"), g("tva_ch") or 0.0) if g("achats") is not None else None
    r["dso"] = _j(g("clients"), ca_ttc)
    r["dpo"] = _j(g("fournisseurs"), achats_ttc)
    r["st_march"] = _j(g("st_311"), g("a611")) if g("st_311") else None
    r["st_mat"] = _j(g("st_312"), g("conso_mat")) if g("st_312") else None
    r["st_prod"] = _j(g("st_prod"), g("v712")) if g("st_prod") else None
    r["bfg_j"] = _j(r["bfg"], g("ca"))
    v711, a611 = g("v711"), g("a611")
    prod = _s(g("v712"), g("v713"), g("v714"))
    mb = _s(v711, None if a611 is None else -a611)
    r["marge_brute"] = _d(mb, v711) if v711 else None
    r["marge_conso"] = _d(_s(prod, None if g("a612") is None else -g("a612")), prod) if prod and prod > 0 else None
    r["taux_va"] = _d(g("va"), _s(mb, prod))
    r["ebe_ca"] = _d(g("ebe"), g("ca"))
    r["rex_ca"] = _d(g("rex"), g("ca"))
    r["rn_ca"] = _d(g("rn"), g("ca"))
    cp_hr = _s(g("cp"), None if g("res_119") is None else -g("res_119"))
    r["roe"] = _d(g("rn"), cp_hr) if cp_hr and cp_hr > 0 else None
    r["roa"] = _d(g("rn"), g("total"))
    r["pers_va"] = _d(g("personnel"), g("va")) if g("va") and g("va") > 0 else None
    r["interets_ca"] = _d(g("interets"), g("ca"))
    r["interets_cca"] = g("interets_cca")
    r["caf_ca"] = _d(caf, g("ca"))
    r["taux_effectif"] = _d(g("is_"), g("rai")) if g("rai") and g("rai") > 0 else None
    cm = cotisation_minimale(v)
    r["is_cm"] = None if g("is_") is None or cm is None else round(g("is_") - cm, 2)
    r["_cm"] = cm
    return r


# groupe, clé, libellé, comptes et calcul, unité
RATIOS = [
    ("Structure financière", "autonomie", "Autonomie financière", "Capitaux propres (A) ÷ total du passif", "%"),
    ("Structure financière", "endettement", "Endettement", "Dettes de financement (141 + 148) ÷ capitaux propres", "x"),
    ("Structure financière", "capacite", "Capacité de remboursement",
     "Dettes de financement (141 + 148) ÷ capacité d'autofinancement, en années", "ans"),
    ("Structure financière", "couverture", "Couverture des immobilisations",
     "Financement permanent (11 + 13 + 14 + 15 + 17) ÷ actif immobilisé net", "x"),
    ("Structure financière", "frf", "Fonds de roulement fonctionnel", "Financement permanent - actif immobilisé net", "DH"),
    ("Structure financière", "bfg", "Besoin de financement global",
     "Actif circulant (31 à 37 net) - passif circulant (441 à 449, 450, 470)", "DH"),
    ("Structure financière", "tn", "Trésorerie nette", "Trésorerie actif (51) - trésorerie passif (55)", "DH"),
    ("Structure financière", "cp_capital", "Capitaux propres rapportés au capital",
     "Capitaux propres (A) ÷ capital social (1111)", "%"),
    ("Liquidité", "liq_gen", "Liquidité générale", "Actif circulant ÷ passif circulant (hors trésorerie)", "x"),
    ("Liquidité", "liq_red", "Liquidité réduite", "(Actif circulant - stocks nets 31) ÷ passif circulant", "x"),
    ("Liquidité", "liq_imm", "Liquidité immédiate", "Trésorerie actif (51) ÷ passif circulant", "x"),
    ("Rotation en jours (360 jours)", "dso", "Délai clients",
     "Clients débiteurs bruts de l'actif (3421, 3423, 3424, 3425, 3427, 3428) ÷ (711 + 712 + TVA facturée : crédits du 4455) × 360", "j"),
    ("Rotation en jours (360 jours)", "dpo", "Délai fournisseurs",
     "Fournisseurs créditeurs du passif (4411, 4413, 4415, 4417) ÷ (6111 + 6121 + 6122 + 6123 + 6125 + 6126 + 613 + 614 + TVA sur charges : "
     "débits du 34552) × 360", "j"),
    ("Rotation en jours (360 jours)", "st_march", "Stock de marchandises", "311 brut ÷ achats revendus (611) × 360", "j"),
    ("Rotation en jours (360 jours)", "st_mat", "Stock de matières et fournitures",
     "312 brut ÷ (6121 + 6122 + 6123 ± 6124) × 360", "j"),
    ("Rotation en jours (360 jours)", "st_prod", "Stock de produits", "(313 + 314 + 315) bruts ÷ 712 × 360", "j"),
    ("Rotation en jours (360 jours)", "bfg_j", "Besoin de financement global en jours de chiffre d'affaires",
     "Besoin de financement global ÷ (711 + 712) × 360", "j"),
    ("Activité et rentabilité", "croissance_ca", "Croissance du chiffre d'affaires", "(711 + 712) N ÷ N-1 - 1", "%"),
    ("Activité et rentabilité", "croissance_va", "Croissance de la valeur ajoutée", "Valeur ajoutée N ÷ N-1 - 1", "%"),
    ("Activité et rentabilité", "marge_brute", "Taux de marge brute sur ventes en l'état", "(711 - 611) ÷ 711", "%"),
    ("Activité et rentabilité", "marge_conso", "Marge sur matières et services consommés",
     "(Production : 712 + 713 + 714 - achats consommés 612) ÷ production", "%"),
    ("Activité et rentabilité", "taux_va", "Taux de valeur ajoutée",
     "Valeur ajoutée ÷ (marge brute sur ventes en l'état + production)", "%"),
    ("Activité et rentabilité", "ebe_ca", "Excédent brut d'exploitation ÷ chiffre d'affaires", "EBE ÷ (711 + 712)", "%"),
    ("Activité et rentabilité", "rex_ca", "Résultat d'exploitation ÷ chiffre d'affaires", "Résultat d'exploitation ÷ (711 + 712)", "%"),
    ("Activité et rentabilité", "rn_ca", "Résultat net ÷ chiffre d'affaires", "Résultat net ÷ (711 + 712)", "%"),
    ("Activité et rentabilité", "roe", "Rentabilité des capitaux propres",
     "Résultat net ÷ (capitaux propres - résultat de l'exercice 119)", "%"),
    ("Activité et rentabilité", "roa", "Rentabilité de l'actif", "Résultat net ÷ total de l'actif net", "%"),
    ("Activité et rentabilité", "pers_va", "Charges de personnel ÷ valeur ajoutée", "617 ÷ valeur ajoutée", "%"),
    ("Activité et rentabilité", "interets_ca", "Charges d'intérêts ÷ chiffre d'affaires", "631 ÷ (711 + 712)", "%"),
    ("Activité et rentabilité", "interets_cca", "Intérêts des comptes courants", "63114", "DH"),
    ("Activité et rentabilité", "caf_ca", "Capacité d'autofinancement ÷ chiffre d'affaires", "CAF ÷ (711 + 712)", "%"),
    ("Fiscalité", "taux_effectif", "Taux effectif d'impôt", "670 ÷ résultat avant impôts (XI)", "%"),
    ("Fiscalité", "is_cm", "Impôt comptabilisé - cotisation minimale",
     "670 - 0,25 % de (711, 712, 716, 718, 732, 733, 738, 756, 7586), minimum 3 000 DH", "DH"),
]


def _lecture(k, a, b, v, v1, forme, annee) -> tuple[str, str]:
    """(signal, lecture) pour un ratio de l'exercice."""
    from .liasse_controles import taux_is
    sig, txt = "", ""
    ca = (v or {}).get("ca") or 0.0
    if k == "autonomie":
        txt = "Part des ressources apportées ou laissées par les associés."
        if a is not None and a < 0:
            sig = "Négatif"
    elif k == "endettement":
        txt = ("Les comptes courants d'associés (4463) sont des dettes du passif circulant dans le CGNC et ne sont pas "
               "comptés ici.")
    elif k == "capacite":
        if v and v.get("caf") is not None and v["caf"] <= 0:
            sig, txt = "CAF négative", "Capacité d'autofinancement nulle ou négative : la dette ne peut pas être remboursée par l'exploitation."
        else:
            txt = "Nombre d'années de capacité d'autofinancement nécessaires pour rembourser les dettes de financement."
    elif k == "couverture":
        txt = ("Une partie des immobilisations est financée par des ressources à court terme." if a is not None and a < 1
               else "Les ressources stables couvrent les immobilisations.")
    elif k in ("frf", "tn"):
        if a is not None and a < 0:
            sig = "Négatif"
            txt = ("Les ressources stables ne financent pas toutes les immobilisations." if k == "frf" else
                   "L'entreprise vit sur ses concours bancaires ; question de la continuité d'exploitation.")
        else:
            txt = ("Excédent de ressources stables disponible pour le cycle d'exploitation." if k == "frf" else
                   "Trésorerie disponible après financement du cycle d'exploitation.")
    elif k == "bfg":
        txt = "Positif : le cycle d'exploitation consomme de la trésorerie ; négatif : il en dégage."
    elif k == "cp_capital":
        regle = ("SA : l'assemblée extraordinaire est convoquée dans les 3 mois suivant l'approbation des comptes pour "
                 "décider de la dissolution anticipée ; à défaut de dissolution, le capital est réduit au plus tard à la "
                 "clôture du 2e exercice suivant, sauf reconstitution (loi 17-95, art. 357)." if forme == "SA" else
                 "SARL : les associés décident dans les 3 mois suivant l'approbation des comptes s'il y a lieu à dissolution "
                 "anticipée ; à défaut, le capital est réduit au plus tard à la clôture de l'exercice suivant, sauf "
                 "reconstitution (loi 5-96)." if forme == "SARL" else
                 "SA (loi 17-95, art. 357) et SARL (loi 5-96) : décision sur la dissolution anticipée dans les 3 mois "
                 "suivant l'approbation des comptes, puis réduction du capital à défaut de reconstitution.")
        if a is not None and a < 0.25:
            sig = "Seuil légal"
            txt = "Capitaux propres inférieurs au quart du capital. " + regle + " Question de la continuité d'exploitation."
        else:
            txt = "Seuil légal : un quart du capital."
    elif k == "liq_gen":
        if a is not None and a < 1:
            sig = "Inférieur à 1"
            txt = "Les actifs à court terme ne couvrent pas les dettes à court terme."
        else:
            txt = "Les actifs à court terme couvrent les dettes à court terme."
    elif k in ("liq_red", "liq_imm"):
        txt = "Sans les stocks, puis avec la seule trésorerie disponible."
    elif k == "dso":
        txt = ("Moyenne de l'exercice, toutes créances confondues. Un délai long annonce des créances anciennes : la "
               "provision n'est déductible que si un recours judiciaire est engagé dans les 12 mois (CGI, art. 10-I-F-2°).")
        if a is not None and a > 60 and ca > 2e6:
            sig = "Au-delà de 60 jours"
            txt += (" Délai légal entre commerçants : 60 jours à compter de la facture, 120 jours au plus si un délai est "
                    "convenu (code de commerce, art. 78-2, loi 69-21) ; le client en retard doit l'amende au Trésor.")
    elif k == "dpo":
        txt = "Moyenne de l'exercice, tous fournisseurs confondus ; seule la balance âgée par facture le confirme."
        if ca <= 2e6 and ca:
            txt += " Chiffre d'affaires d'au plus 2 MDH : les règles de délais de paiement de la loi 69-21 ne s'appliquent pas."
        elif a is not None and a > 60:
            sig = "Au-delà de 60 jours" if a <= 120 else "Au-delà de 120 jours"
            txt += (" Délai légal : 60 jours à compter de la facture, 120 jours au plus si un délai est convenu (code de "
                    "commerce, art. 78-2, loi 69-21). Retard : amende au Trésor au taux directeur de Bank Al-Maghrib pour le "
                    "1er mois puis 0,85 % par mois supplémentaire, sur le montant TTC (art. 78-3), versée avec la déclaration "
                    "trimestrielle (art. 78-4). L'amende n'est pas déductible (CGI, art. 11-I).")
    elif k in ("st_march", "st_mat", "st_prod"):
        txt = ("Un stock qui tourne lentement appelle l'examen de la dépréciation ; la provision n'est déductible que si "
               "elle est justifiée (CGI, art. 10-I-F-2°).")
    elif k == "bfg_j":
        txt = "Jours de chiffre d'affaires immobilisés dans le cycle d'exploitation."
    elif k == "marge_brute":
        txt = "Sans objet : pas de ventes de marchandises." if not (v or {}).get("v711") else "Marge sur les seules ventes de marchandises."
    elif k == "marge_conso":
        prod = (v or {}).get("v712") or 0.0
        txt = ("Sans objet : pas de production." if not prod else
               "Part de la production qui reste après les achats de matières, fournitures, travaux et sous-traitance (612).")
    elif k == "taux_va":
        txt = "Part de l'activité conservée après toutes les consommations externes (612, 613, 614)."
    elif k == "roe":
        txt = "Rapporté aux capitaux propres avant le résultat de l'exercice."
    elif k == "pers_va":
        txt = "Part de la valeur ajoutée absorbée par le personnel."
    elif k == "interets_cca":
        txt = ("Intérêts des comptes courants d'associés : déductibles si le capital est entièrement libéré, dans la limite "
               "du capital et du taux fixé par arrêté (CGI, art. 10-II-A-2°) ; retenue à la source de 20 %.")
        if (v or {}).get("interets_cca") is None:
            txt = "Non disponible dans la liasse : seul le grand livre ou la balance détaillée le donne."
    elif k == "taux_effectif":
        t = taux_is(annee, (v or {}).get("rai") or 0.0)
        txt = "Impôt rapporté au résultat comptable ; l'écart avec le taux légal vient des réintégrations, déductions et déficits."
        if t is not None:
            txt += f" Taux légal pour ce niveau de bénéfice : {t * 100:.2f} %".replace(".", ",") + "."
            if a is not None and abs(a - t) > 0.05:
                sig = "Écart avec le taux légal"
    elif k == "is_cm":
        cm = cotisation_minimale(v or {})
        txt = (f"Cotisation minimale estimée : {fr(cm)} (sans les taux réduits ni l'exonération des 36 premiers mois)."
               if cm is not None else "")
        if a is not None and abs(a) <= 1:
            sig = "Impôt = minimum"
            txt += " L'impôt comptabilisé est la cotisation minimale : résultat fiscal faible ou déficitaire."
        elif a is not None and a < -1:
            sig = "Sous le minimum"
            txt += " Impôt comptabilisé inférieur à la cotisation minimale (CGI, art. 144)."
    return sig, txt


def calculer(v: dict, v1: dict | None, v2_ca: float | None = None, v2_va: float | None = None, forme: str = "",
             annee: int | None = None) -> list[dict]:
    r, r1 = _valeurs(v, annee), _valeurs(v1, annee - 1 if annee else None)
    def croissance(a, b):
        return _d(a - b, abs(b)) if a is not None and b else None

    v1_ = v1 or {}
    r["croissance_ca"] = croissance(v.get("ca"), v1_.get("ca"))
    r["croissance_va"] = croissance(v.get("va"), v1_.get("va"))
    r1["croissance_ca"] = croissance(v1_.get("ca"), v2_ca)
    r1["croissance_va"] = croissance(v1_.get("va"), v2_va)
    out = []
    for groupe, k, lib, formule, unite in RATIOS:
        a, b = r.get(k), r1.get(k)
        if k in ("st_march", "st_mat", "st_prod") and a is None and b is None:
            continue
        sig, txt = _lecture(k, a, b, v, v1, forme, annee)
        if not sig and k not in ("croissance_ca", "croissance_va", "is_cm", "interets_cca"):
            _, rel, s2 = variation(a, b)
            if s2 in ("À expliquer", "Sens inversé"):
                sig = s2
        out.append({"groupe": groupe, "cle": k, "libelle": lib, "formule": formule, "unite": unite, "n": a, "n1": b,
                    "variation": None if a is None or b is None else a - b, "signal": sig, "lecture": txt})
    return out


def preparer(bal, gl, b1, liasses: list[dict] | None, exercice: str = "", forme: str = "") -> dict:
    """Ratios de l'exercice et de l'exercice précédent, avec la source retenue pour chacun."""
    from .liasse_controles import choisir, forme_juridique
    annee = next((int(x) for x in reversed("".join(ch if ch.isdigit() else " " for ch in str(exercice or "")).split())
                  if len(x) == 4), None)
    e = E.calculer(bal)
    es = E.esg(bal, e, gl)
    v = vue_balance(bal, e, es)
    notes, v1, source = [], None, ""
    ln, l1 = choisir(liasses or [], annee)
    if ln and annee and ln.get("annee") and ln["annee"] != annee:
        ln = None
    rs = (ln or {}).get("identification", {}).get("raison_sociale", "")
    forme = forme_juridique(forme, rs)
    v2_ca = v2_va = None
    if b1 is not None:
        e1 = E.calculer(b1)
        v1 = vue_balance(b1, e1, E.esg(b1, e1))
        source = "balance de l'exercice précédent"
    elif l1 is not None:
        v1 = vue_liasse(l1, "n")
        source = "liasse fiscale de l'exercice précédent"
    elif ln is not None:
        v1 = vue_liasse(ln, "n1")
        source = "colonne « exercice précédent » de la liasse fiscale de l'exercice"
    elif bal.ouverture_connue:
        v1 = vue_ouverture(bal)
        source = "soldes d'ouverture de la balance (bilan seulement)"
        notes.append("Exercice précédent sans balance ni liasse : les ratios tirés du compte de produits et charges ne sont "
                     "pas calculés pour l'exercice précédent.")
    else:
        notes.append("Ni balance de l'exercice précédent, ni liasse, ni soldes d'ouverture : pas de comparatif.")
    if l1 is not None:  # N-2 pour la croissance de l'exercice précédent
        v2 = vue_liasse(l1, "n1")
        v2_ca, v2_va = v2.get("ca"), v2.get("va")
    if v1:
        notes += v1.get("notes", [])
    lignes = calculer(v, v1, v2_ca, v2_va, forme, annee)
    res = {"lignes": lignes, "source_n1": source, "notes": notes, "forme": forme, "constats": [], "demandes": []}
    _points(res, v, v1, lignes)
    return res


def _points(res, v, v1, lignes):
    """Constats pour la revue : délais de paiement au-delà de la loi. Le quart du capital est déjà relevé par la revue."""
    from .revue import Revue
    rv = Revue()
    par = {x["cle"]: x for x in lignes}
    ca = v.get("ca") or 0.0
    if ca > 2e6:
        dpo = par.get("dpo")
        if dpo and dpo["n"] is not None and dpo["n"] > 60:
            avant = f" ({dpo['n1']:.0f} jours l'exercice précédent)" if dpo["n1"] is not None else ""
            rv.constat("Fournisseurs et achats", "R1", "attention", "Délai fournisseurs au-delà du délai légal",
                       f"Délai fournisseurs moyen de {dpo['n']:.0f} jours{avant}",
                       "Dettes fournisseurs anciennes à justifier ; vérifier les factures non parvenues et les litiges.",
                       "L'amende pour retard de paiement versée au Trésor n'est pas déductible (CGI, art. 11-I).",
                       "Code de commerce, art. 78-2 à 78-4 (loi 69-21) : 60 jours à compter de la facture, 120 jours au "
                       "plus si convenu ; amende au taux directeur de Bank Al-Maghrib pour le 1er mois de retard puis 0,85 % "
                       "par mois, sur le montant TTC ; déclaration électronique trimestrielle, avec un état visé par le "
                       "commissaire aux comptes (50 MDH et plus) ou un expert-comptable ou comptable agréé ; sanction en cas "
                       "de défaut de déclaration selon le chiffre d'affaires (art. 78-6).",
                       "Obtenir la balance âgée par facture, les délais convenus et les déclarations des délais de paiement")
            rv.demande("Fournisseurs et achats", "Balance âgée des fournisseurs par facture, conditions de paiement convenues "
                       "et déclarations des délais de paiement déposées avec leur état visé", "", None, None,
                       "Délais de paiement (loi 69-21)", 1)
        dso = par.get("dso")
        if dso and dso["n"] is not None and dso["n"] > 60:
            rv.constat("Clients et ventes", "R2", "attention", "Délai clients au-delà du délai légal",
                       f"Délai clients moyen de {dso['n']:.0f} jours",
                       "Créances anciennes : risque de non-recouvrement et de provision.",
                       "Provision pour créances douteuses déductible seulement avec un recours judiciaire engagé dans les "
                       "12 mois (CGI, art. 10-I-F-2°).",
                       "Délai légal de 60 jours, 120 jours au plus si convenu (code de commerce, art. 78-2, loi 69-21) ; le "
                       "client en retard doit l'amende au Trésor et l'entreprise peut réclamer l'indemnité de retard.",
                       "Obtenir la balance âgée des clients et les relances ; apprécier les provisions")
    res["constats"], res["demandes"] = rv.constats, rv.demandes


# ------------------------------------------------------------------ feuille
def feuille(wb, sous: str, res: dict | None) -> None:
    if not res:
        return
    from .sortie import FOIS, JOURS, NUM, PCT, Feuille, _v
    fmt = {"%": PCT, "x": FOIS, "j": JOURS, "DH": NUM, "ans": '0.0" ans";[Red]-0.0" ans";"–"'}
    f = Feuille(wb, "Ratios", "Analyse par ratios", sous,
                ["Ratio", "Comptes et calcul", "Exercice", "Exercice précédent", "Variation", "Signal", "Lecture"],
                [34, 50, 15, 15, 13, 18, 70], enroule=(1, 5, 6),
                intro="Exercice précédent : " + (res["source_n1"] or "non disponible") + ". Les délais sont des moyennes "
                      "calculées sur 360 jours. Signaux : seuils légaux, changement de signe, variation d'au moins 20 %. "
                      "La variation des taux est en points.")
    groupe = None
    for x in res["lignes"]:
        if x["groupe"] != groupe:
            groupe = x["groupe"]
            f.section(groupe)
        u = fmt[x["unite"]]
        val = lambda y: _v(y) if x["unite"] == "DH" else y
        couleur = ("rouge" if x["signal"] in ("Seuil légal", "Négatif", "CAF négative", "Au-delà de 120 jours", "Sous le minimum")
                   else "orange" if x["signal"] else None)
        f.ligne([x["libelle"], x["formule"], val(x["n"]), val(x["n1"]), val(x["variation"]), x["signal"], x["lecture"]],
                formats={2: u, 3: u, 4: u}, fonds={5: couleur})
    for n in res.get("notes") or []:
        f.note(n)
    f.fin()
