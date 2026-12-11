"""Revue analytique : variations N / N-1 des postes, des soldes de gestion, des ratios et des comptes.

Une variation est signalée « à expliquer » lorsqu'elle atteint 20 % en valeur relative, lorsqu'un
poste apparaît ou disparaît, ou lorsque son sens s'inverse. Le seuil est relatif, jamais en montant.
"""
from __future__ import annotations

from .etats import ACTIF, CPC, PASSIF, cpc_total
from .lecture import Balance
from .plan import chiffres, rattacher

SEUIL = 0.20


def variation(n: float | None, n1: float | None) -> tuple[float | None, float | None, str]:
    """(variation, variation relative, signal)."""
    if n is None or n1 is None:
        return None, None, ""
    v = round(n - n1, 2)
    if abs(n1) < 0.005 and abs(n) < 0.005:
        return 0.0, None, ""
    if abs(n1) < 0.005:
        return v, None, "Nouveau"
    if abs(n) < 0.005:
        return v, -1.0, "Disparu"
    rel = v / abs(n1)
    if (n > 0) != (n1 > 0):
        return v, rel, "Sens inversé"
    return v, rel, "À expliquer" if abs(rel) >= SEUIL else ""


def _div(a, b):
    return None if a is None or b is None or abs(b) < 0.005 else a / b


def lignes_etats(e: dict, e1: dict | None, cpc_n1: bool) -> list[tuple]:
    """Sections (titre, lignes) ; ligne = (libellé, N, N-1, style)."""
    out = []
    net = lambda d, k: (d["actif"].get(k, {}).get("brut", 0) - d["actif"].get(k, {}).get("amort", 0)) if d else None
    lignes = []
    for masse, rubs in ACTIF:
        for rub, ls in rubs:
            for k, lib in ls:
                a, b = net(e, k), net(e1, k)
                if abs(a or 0) >= 0.005 or abs(b or 0) >= 0.005:
                    lignes.append((lib, a, b, ""))
    m, m1 = e["masses"], (e1 or {}).get("masses")
    for lib, k in (("Actif immobilisé", "actif_immobilise"), ("Actif circulant", "actif_circulant"),
                   ("Trésorerie - actif", "tresorerie_actif"), ("TOTAL ACTIF", "total_actif")):
        lignes.append((lib, m[k], m1[k] if m1 else None, "total"))
    out.append(("BILAN — ACTIF (montants nets)", lignes))

    lignes = []
    for masse, rubs in PASSIF:
        for rub, ls in rubs:
            for k, lib in ls:
                a, b = e["passif"].get(k, 0.0), (e1["passif"].get(k, 0.0) if e1 else None)
                if abs(a) >= 0.005 or abs(b or 0) >= 0.005:
                    lignes.append((lib, a, b, ""))
    for lib, k in (("Capitaux propres", "capitaux_propres"), ("Financement permanent", "financement_permanent"),
                   ("Passif circulant", "passif_circulant"), ("Trésorerie - passif", "tresorerie_passif"),
                   ("TOTAL PASSIF", "total_passif")):
        lignes.append((lib, m[k], m1[k] if m1 else None, "total"))
    out.append(("BILAN — PASSIF", lignes))

    lignes = []
    s, s1 = e["soldes"], (e1["soldes"] if e1 and cpc_n1 else None)
    noms = {"III": "Résultat d'exploitation", "VI": "Résultat financier", "VII": "Résultat courant",
            "X": "Résultat non courant", "XI": "Résultat avant impôts", "XIII": "RÉSULTAT NET"}
    apres = {"II": ["III"], "V": ["VI", "VII"], "IX": ["X", "XI"], "XII": ["XIII"]}
    for code, titre, _, ls in CPC:
        for k, lib in ls:
            a, b = cpc_total(e, k), (cpc_total(e1, k) if s1 else None)
            if abs(a) >= 0.005 or abs(b or 0) >= 0.005:
                lignes.append((lib, a, b, ""))
        lignes.append((f"Total {titre.lower()}", s[code], s1[code] if s1 else None, "rubrique"))
        for c2 in apres.get(code, []):
            lignes.append((noms[c2], s[c2], s1[c2] if s1 else None, "total"))
    out.append(("COMPTE DE PRODUITS ET CHARGES", lignes))
    return out


def lignes_esg(es: dict, es1: dict | None, ca: float, ca1: float | None) -> list[tuple]:
    g = lambda k: (es[k], es1[k] if es1 else None)
    return [("Chiffre d'affaires (ventes de marchandises + ventes de biens et services)", ca, ca1, "rubrique")] + [
        (lib, *g(k), st) for lib, k, st in (
        ("Marge brute sur ventes en l'état", "marge_brute", ""), ("Production de l'exercice", "production", ""),
        ("Consommation de l'exercice", "consommation", ""), ("Valeur ajoutée", "valeur_ajoutee", "total"),
        ("Impôts et taxes", "impots_taxes", ""), ("Charges de personnel", "personnel", ""),
        ("Excédent brut d'exploitation", "ebe", "total"), ("Dotations d'exploitation", "dotations_exp", ""),
        ("Résultat d'exploitation", "res_exploitation", "total"), ("Résultat financier", "res_financier", ""),
        ("Résultat non courant", "res_non_courant", ""), ("Résultat net", "res_net", "total"),
        ("Capacité d'autofinancement", "caf", "total"))]


def ratios(e: dict, es: dict, bal: Balance) -> dict:
    m, s = e["masses"], e["soldes"]
    ca = s["CA"]
    clients = e["actif"].get("342", {"brut": 0, "amort": 0})
    stocks = sum(e["actif"].get(k, {}).get("brut", 0) - e["actif"].get(k, {}).get("amort", 0)
                 for k in ("311", "312", "313", "314", "315"))
    achats = cpc_total(e, "611") + cpc_total(e, "612") + cpc_total(e, "613")
    conso = cpc_total(e, "611") + cpc_total(e, "612")
    dettes_fin = e["passif"].get("141", 0) + e["passif"].get("148", 0)
    j = lambda a, b: None if _div(a, b) is None else _div(a, b) * 360
    return {
        "marge_brute": _div(es["marge_brute"], es["ventes_march"]) if es["ventes_march"] else None,
        "va_ca": _div(es["valeur_ajoutee"], ca), "ebe_ca": _div(es["ebe"], ca), "re_ca": _div(s["III"], ca),
        "rn_ca": _div(s["XIII"], ca), "pers_va": _div(es["personnel"], es["valeur_ajoutee"]),
        "frf": m["financement_permanent"] - m["actif_immobilise"],
        "bfg": m["actif_circulant"] - m["passif_circulant"],
        "tn": m["tresorerie_actif"] - m["tresorerie_passif"],
        "autonomie": _div(m["capitaux_propres"], m["total_passif"]),
        "endettement": _div(dettes_fin, m["capitaux_propres"]),
        "liquidite": _div(m["actif_circulant"] + m["tresorerie_actif"], m["passif_circulant"] + m["tresorerie_passif"]),
        "dso": j(clients["brut"] - clients["amort"], ca), "dpo": j(e["passif"].get("441", 0), achats),
        "stock_j": j(stocks, conso) if conso else None,
    }


LIB_RATIOS = [
    ("Taux de marge brute sur ventes en l'état", "marge_brute", "%"), ("Valeur ajoutée / chiffre d'affaires", "va_ca", "%"),
    ("EBE / chiffre d'affaires", "ebe_ca", "%"), ("Résultat d'exploitation / chiffre d'affaires", "re_ca", "%"),
    ("Résultat net / chiffre d'affaires", "rn_ca", "%"), ("Charges de personnel / valeur ajoutée", "pers_va", "%"),
    ("Fonds de roulement fonctionnel (financement permanent - actif immobilisé)", "frf", "DH"),
    ("Besoin de financement global (actif circulant - passif circulant)", "bfg", "DH"),
    ("Trésorerie nette (trésorerie actif - trésorerie passif)", "tn", "DH"),
    ("Autonomie financière (capitaux propres / total passif)", "autonomie", "%"),
    ("Endettement (dettes de financement / capitaux propres)", "endettement", "x"),
    ("Liquidité générale (actif circulant et trésorerie / passif circulant et trésorerie)", "liquidite", "x"),
    ("Délai clients en jours de chiffre d'affaires hors taxe", "dso", "j"),
    ("Délai fournisseurs en jours d'achats hors taxe (611 + 612 + 613)", "dpo", "j"),
    ("Rotation des stocks en jours de consommation (611 + 612)", "stock_j", "j"),
]


def lignes_comptes(bal: Balance, bal_n1: Balance | None) -> list[tuple]:
    """(compte, intitulé, N, N-1) pour tous les comptes des classes 1 à 7 ; N-1 = balance N-1 ou ouverture."""
    nums = set(c for c in bal.comptes if chiffres(c)[:1] in "1234567" and chiffres(c))
    if bal_n1 is not None:
        nums |= set(c for c in bal_n1.comptes if chiffres(c)[:1] in "1234567" and chiffres(c))
    out = []
    for num in sorted(nums):
        c, c1 = bal.comptes.get(num), (bal_n1.comptes.get(num) if bal_n1 is not None else None)
        lib = (c.libelle if c else "") or (c1.libelle if c1 else "") or rattacher(num)[1]
        n = c.net if c else 0.0
        if bal_n1 is not None:
            n1 = c1.net if c1 else 0.0
        elif bal.ouverture_connue and chiffres(num)[:1] in "12345":
            n1 = c.net_ouv if c else 0.0
        else:
            n1 = None
        out.append((num, lib, n, n1))
    return out
