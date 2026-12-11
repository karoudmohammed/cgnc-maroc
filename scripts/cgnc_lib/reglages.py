"""Réglages lus dans data/ : seuils des tests, éditions des textes, jours fériés, version."""
from __future__ import annotations

import datetime as dt
import hashlib
import json
import os

_DATA = os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))), "data")
_RACINE = os.path.dirname(_DATA)
_seuils: dict | None = None
_modifies: dict = {}


def _cle_valeur(chemin: str) -> dict:
    out = {}
    with open(chemin, encoding="utf-8") as f:
        for i, ligne in enumerate(f, 1):
            ligne = ligne.split("#", 1)[0].strip()
            if not ligne:
                continue
            if "=" not in ligne:
                raise ValueError(f"{os.path.basename(chemin)}, ligne {i} : « clé = valeur » attendu")
            k, v = (x.strip() for x in ligne.split("=", 1))
            out[k] = v
    return out


def seuils() -> dict:
    global _seuils
    if _seuils is None:
        _seuils = {k: float(v.replace(",", ".").replace(" ", "")) for k, v in _cle_valeur(os.path.join(_DATA, "seuils.txt")).items()}
    return _seuils


def s(cle: str) -> float:
    return seuils()[cle]


def remplacer_seuils(chemin: str) -> None:
    """Applique le fichier de réglages d'une mission par-dessus data/seuils.txt."""
    base = seuils()
    for k, v in _cle_valeur(chemin).items():
        if k not in base:
            raise SystemExit(f"Réglage inconnu dans {chemin} : « {k} ». Clés possibles : {', '.join(sorted(base))}.")
        v = float(v.replace(",", ".").replace(" ", ""))
        if v != base[k]:
            _modifies[k] = (base[k], v)
            base[k] = v


def appliquer_seuils_secteur(valeurs: dict) -> None:
    """Seuils propres au secteur : appliqués sauf pour les clés déjà fixées par la mission."""
    base = seuils()
    for k, v in valeurs.items():
        if k in base and k not in _modifies and v != base[k]:
            _modifies[k] = (base[k], v)
            base[k] = v


def reinitialiser() -> None:
    global _seuils
    _seuils = None
    _modifies.clear()


def seuils_modifies() -> dict:
    return dict(_modifies)


def referentiel() -> dict:
    return _cle_valeur(os.path.join(_DATA, "referentiel.txt"))


def version() -> str:
    try:
        with open(os.path.join(_RACINE, ".claude-plugin", "plugin.json"), encoding="utf-8") as f:
            return json.load(f).get("version", "?")
    except OSError:
        return "?"


def empreinte(chemin: str) -> str:
    h = hashlib.sha256()
    with open(chemin, "rb") as f:
        for bloc in iter(lambda: f.read(1 << 20), b""):
            h.update(bloc)
    return h.hexdigest()


def empreintes_referentiels() -> dict:
    return {n: empreinte(os.path.join(_DATA, n))[:12] for n in sorted(os.listdir(_DATA)) if n.endswith(".txt")}


def jours_feries() -> tuple[dict, dict]:
    """(fêtes civiles {(mois, jour): (nom, depuis)}, fêtes religieuses {date: nom})."""
    civiles, religieuses = {}, {}
    with open(os.path.join(_DATA, "jours_feries.txt"), encoding="utf-8") as f:
        for ligne in f:
            ligne = ligne.strip()
            if not ligne or ligne.startswith("#"):
                continue
            p = [x.strip() for x in ligne.split("|")]
            if len(p[0]) == 10:
                religieuses[dt.date.fromisoformat(p[0])] = p[1]
            else:
                m, j = p[0].split("-")
                civiles[(int(m), int(j))] = (p[1], int(p[2]) if len(p) > 2 and p[2] else 0)
    return civiles, religieuses


def alerte_edition(annee: int | None) -> str:
    """Message si l'exercice audité est postérieur à l'édition du CGI des règles."""
    try:
        ed = int(referentiel().get("cgi_edition", "0"))
    except ValueError:
        return ""
    if annee and ed and annee > ed:
        return (f"Les références fiscales renvoient au Code général des impôts, édition {ed}, alors que l'exercice revu est {annee} : "
                f"vérifiez les changements apportés par les lois de finances {ed + 1} à {annee} avant de conclure sur un point fiscal.")
    return ""
