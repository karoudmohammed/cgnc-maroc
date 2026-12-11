"""Plan de comptes du CGNC : chargement, recherche par préfixe, sens normal des soldes."""
from __future__ import annotations

import os
import re

_DATA = os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))), "data")
_PLAN: dict[str, str] | None = None

NIVEAUX = {1: "classe", 2: "rubrique", 3: "poste", 4: "compte", 5: "sous-compte"}


def plan() -> dict[str, str]:
    global _PLAN
    if _PLAN is None:
        _PLAN = {}
        with open(os.path.join(_DATA, "plan_cgnc.txt"), encoding="utf-8") as f:
            for ligne in f:
                ligne = ligne.rstrip("\n")
                if not ligne or ligne.startswith("#"):
                    continue
                code, _, lib = ligne.partition("|")
                _PLAN[code.strip()] = lib.strip()
    return _PLAN


_TETE = re.compile(r"\s*(\d+)")
_CHIFFRES: dict = {}


def chiffres(numero) -> str:
    """Partie numérique de tête d'un numéro de compte ('3421CLI01' -> '3421'). Résultat mémorisé : la fonction est
    appelée des millions de fois sur un grand livre volumineux."""
    try:
        return _CHIFFRES[numero]
    except (KeyError, TypeError):
        pass
    m = _TETE.match(str(numero if numero is not None else ""))
    r = m.group(1) if m else ""
    try:
        _CHIFFRES[numero] = r
    except TypeError:
        pass
    return r


def rattacher(numero) -> tuple[str, str, str]:
    """Rattache un compte au plan par le plus long préfixe connu.

    Retourne (code CGNC, intitulé CGNC, niveau). Niveau '' si rien ne correspond.
    Un compte d'entreprise rattaché seulement à un poste (3 chiffres) ou moins n'existe pas
    comme compte dans le CGNC : c'est une création de l'entreprise.
    """
    n = chiffres(numero)
    p = plan()
    for k in range(min(len(n), 5), 0, -1):
        if n[:k] in p:
            return n[:k], p[n[:k]], NIVEAUX[k]
    return "", "", ""


def intitule(code: str) -> str:
    return plan().get(code, "")


# Comptes dont le solde normal est inverse de celui de leur classe ou rubrique.
_DEBITEURS_EN_PASSIF = ("1119", "1169", "1189", "1199", "1319")
_INDIFFERENT = ("16", "119", "6114", "6124", "713", "6708", "8", "5115", "3497", "4497")


def sens_normal(numero) -> str:
    """'D', 'C' ou 'X' (indifférent) : sens normal du solde selon le CGNC."""
    n = chiffres(numero)
    if not n:
        return "X"
    if n.startswith(_DEBITEURS_EN_PASSIF):
        return "D"
    if n.startswith(("1181", "1161", "1191")):
        return "C"
    if n.startswith(_INDIFFERENT):
        return "X"
    c = n[0]
    if c == "1":
        return "C"
    if c == "2":
        return "C" if n[:2] in ("28", "29") else "D"
    if c == "3":
        return "C" if n[:2] == "39" else "D"
    if c == "4":
        return "C"
    if c == "5":
        return "D" if n[:2] == "51" else "C"
    if c == "6":
        # Les R.R.R. obtenus (9 en 4e position) fonctionnent en sens inverse.
        return "C" if n[:4] in ("6119", "6129", "6149") else "D"
    if c == "7":
        return "D" if n[:4] in ("7119", "7129") else "C"
    return "X"


def exercices_anterieurs(numero) -> bool:
    """Vrai si le compte de charges ou de produits concerne les exercices antérieurs."""
    code, lib, niveau = rattacher(numero)
    if niveau not in ("compte", "sous-compte"):
        return False
    if "exercices antérieurs" in lib:
        return True
    return "exercices antérieurs" in intitule(code[:4])
