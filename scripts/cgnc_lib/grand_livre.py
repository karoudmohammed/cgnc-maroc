"""Statistiques et détection d'anomalies sur le grand livre.

Profil : volumes, saisonnalité, journaux, concentration des tiers, écritures manuelles, fin d'exercice,
structure des écritures, loi de Benford.

Anomalies, en cinq groupes :
  A  intégrité des écritures (équilibre, numérotation, dates, libellés) ;
  B  écritures inhabituelles (contreparties hors fonctionnement CGNC, paires suspectes, journaux,
     montants ronds, doublons, extournes, montants juste sous un seuil, cohérence des cycles) ;
  C  statistiques sur les montants (Benford, valeurs extrêmes, ruptures mensuelles) ;
  D  séparation des exercices ;
  E  tiers (clients et fournisseurs).

Chaque anomalie porte les trois angles du triple contrôle (comptable, fiscal, juridique). Le score
d'une écriture tient d'abord à la gravité et à la nature des comptes touchés ; le montant ne sert
qu'à départager. Aucun test n'écarte une écriture parce que son montant est faible.
"""
from __future__ import annotations

import datetime as dt
import math
import os
import re
from collections import Counter, defaultdict
from statistics import median

from .lecture import TOL, GrandLivre, norm

from . import reglages as R
from .plan import _DATA, chiffres

GRAVITES = {"anomalie": 3, "attention": 2, "information": 1}
NOMS_GROUPES = {"F": "Comparaison avec N-1", "A": "Intégrité des écritures", "B": "Écritures inhabituelles", "C": "Statistiques sur les montants",
                "D": "Séparation des exercices", "E": "Tiers"}
MOIS = ["janv.", "févr.", "mars", "avr.", "mai", "juin", "juil.", "août", "sept.", "oct.", "nov.", "déc."]
# Jours fériés civils fixes au Maroc (les fêtes religieuses, qui suivent le calendrier lunaire, ne sont pas incluses).
GENERIQUES = re.compile(r"^(divers|div|diverses?|regul\w*|ajust\w*|correction|corr|od|o d|ecart\w*|annul\w*|extourne|"
                        r"a affecter|attente|en attente|xxx+|x|\.+|-+|\?+|test|provisoire|reprise)$")


# ------------------------------------------------------------------ référentiels
def _prefixes(champ: str) -> tuple[list[str], list[str]]:
    inc, exc = [], []
    for p in (x.strip() for x in champ.split(",")):
        if p.startswith("!"):
            exc.append(p[1:])
        elif p:
            inc.append(p)
    return inc, exc


def _correspond(n: str, inc: list[str], exc: list[str]) -> bool:
    return any(n.startswith(p) for p in inc) and not any(n.startswith(p) for p in exc)


def _lire_secteurs() -> tuple[dict, list]:
    """({secteur: [lignes à six champs]}, [(secteur, préfixes, part minimale)])."""
    regles, detections = defaultdict(list), []
    with open(os.path.join(_DATA, "secteurs.txt"), encoding="utf-8") as f:
        for i, ligne in enumerate(f, 1):
            ligne = ligne.strip()
            if not ligne or ligne.startswith("#"):
                continue
            if ligne.startswith("@detection"):
                sec, prefs, part = (x.strip() for x in ligne[len("@detection"):].split("|"))
                detections.append((sec, tuple(x.strip() for x in prefs.split(",")), float(part)))
                continue
            if ligne.startswith(("@note", "@seuil")):
                regles.setdefault(ligne.split()[1].split("|")[0].strip(), [])
                continue
            p = [x.strip() for x in ligne.split("|")]
            if len(p) != 7 or p[2] not in ("D", "C"):
                raise ValueError(f"secteurs.txt, ligne {i} : secteur puis 6 champs attendus, sens D ou C")
            regles[p[0]].append(p[1:])
    return regles, detections


def secteurs_connus() -> list[str]:
    return sorted(_lire_secteurs()[0])


def _directives(nom: str, secteur: str) -> list[list[str]]:
    out = []
    with open(os.path.join(_DATA, "secteurs.txt"), encoding="utf-8") as f:
        for ligne in f:
            ligne = ligne.strip()
            if ligne.startswith(nom + " "):
                p = [x.strip() for x in ligne[len(nom):].split("|")]
                if p[0] == secteur:
                    out.append(p[1:])
    return out


def notes_secteur(secteur: str) -> list[str]:
    """Points d'attention propres au secteur (lignes « @note » de data/secteurs.txt)."""
    return [p[0] for p in _directives("@note", secteur)] if secteur else []


def seuils_secteur(secteur: str) -> dict[str, float]:
    """Seuils propres au secteur (lignes « @seuil »), appliqués sauf si la mission les fixe elle-même."""
    return {p[0]: float(p[1]) for p in _directives("@seuil", secteur)} if secteur else {}


def deviner_secteur(gl: GrandLivre) -> str:
    """Secteur déduit du grand livre d'après les règles « @detection » de data/secteurs.txt, sinon « general »."""
    an = gl.a_nouveaux()
    charges = sum(l.debit for l in gl.lignes if l.journal not in an and chiffres(l.compte)[:1] == "6") or 1
    for sec, prefs, part in _lire_secteurs()[1]:
        if sum(l.debit for l in gl.lignes if l.journal not in an and chiffres(l.compte).startswith(prefs)) >= part * charges:
            return sec
    return "general"


def charger_comportements(secteur: str = "general") -> list[dict]:
    lignes = []
    with open(os.path.join(_DATA, "comportement_comptes.txt"), encoding="utf-8") as f:
        for i, ligne in enumerate(f, 1):
            ligne = ligne.strip()
            if not ligne or ligne.startswith("#"):
                continue
            p = [x.strip() for x in ligne.split("|")]
            if len(p) != 6 or p[1] not in ("D", "C"):
                raise ValueError(f"comportement_comptes.txt, ligne {i} : 6 champs attendus, sens D ou C")
            lignes.append(p)
    propres = _lire_secteurs()[0].get(secteur, []) if secteur and secteur != "general" else []
    regles = {}
    for p in lignes + propres:          # la règle du secteur remplace la règle générale de même préfixe et de même sens
        inc, exc = _prefixes(p[2])
        for pref in (x.strip() for x in p[0].split(",")):
            regles[(pref, p[1])] = {"prefixe": pref, "sens": p[1], "attendues": inc, "exclues": exc,
                                    "fonctionnement": p[3], "si_autre": p[4], "source": p[5]}
    return list(regles.values())


def charger_paires() -> list[dict]:
    regles = []
    with open(os.path.join(_DATA, "paires_suspectes.txt"), encoding="utf-8") as f:
        for i, ligne in enumerate(f, 1):
            ligne = ligne.strip()
            if not ligne or ligne.startswith("#"):
                continue
            p = [x.strip() for x in ligne.split("|")]
            if len(p) not in (8, 9) or p[2] not in GRAVITES:
                raise ValueError(f"paires_suspectes.txt, ligne {i} : 8 ou 9 champs attendus et une gravité connue")
            regles.append({"debit": _prefixes(p[0]), "credit": _prefixes(p[1]), "gravite": p[2], "titre": p[3],
                           "sauf": tuple(x.strip() for x in p[8].split(",") if x.strip()) if len(p) == 9 else (),
                           "comptable": p[4], "fiscal": p[5], "juridique": p[6], "diligence": p[7]})
    return regles


def _niveaux_nature() -> list[tuple[str, str]]:
    from .audit import charger_risques
    out = []
    for r in charger_risques():
        for p in r["prefixes"]:
            out.append((p, r["niveau"]))
    return sorted(out, key=lambda x: -len(x[0]))


# ------------------------------------------------------------------ outils
def fr(x: float) -> str:
    return f"{x:,.2f}".replace(",", " ").replace(".", ",")


def annee_exercice(gl: GrandLivre, exercice: str = "") -> int | None:
    m = re.search(r"(19|20)\d{2}", exercice or "")
    if m:
        return int(m.group(0))
    ans = Counter(l.date.year for l in gl.lignes if l.date)
    return ans.most_common(1)[0][0] if ans else None


def periode(gl: GrandLivre, exercice: str = "") -> tuple[dt.date, dt.date] | None:
    """Premier et dernier jour de l'exercice. L'exercice n'est pas toujours l'année civile : on lit les mois
    réellement mouvementés du grand livre (ceux qui portent au moins 0,5 % des lignes) ; s'ils tiennent en douze
    mois et ne commencent pas en janvier, l'exercice est décalé (du 1er juillet au 30 juin, par exemple)."""
    annee = annee_exercice(gl, exercice)
    if not annee:
        return None
    mois = Counter((l.date.year, l.date.month) for l in gl.lignes if l.date)
    seuil = 0.005 * sum(mois.values())
    actifs = sorted(k for k, n in mois.items() if n >= seuil)
    if actifs:
        (a1, m1), (a2, m2) = actifs[0], actifs[-1]
        duree = (a2 - a1) * 12 + m2 - m1 + 1
        if duree <= 12 and a1 != a2 and annee in (a1, a2):
            fin = (dt.date(a2 + (m2 == 12), m2 % 12 + 1, 1) - dt.timedelta(days=1))
            return dt.date(a1, m1, 1), fin
    return dt.date(annee, 1, 1), dt.date(annee, 12, 31)


class Ecriture:
    __slots__ = ("cle", "journal", "piece", "date", "lignes", "debits", "credits", "libelle", "montant", "role", "implicite")

    def __init__(self, cle, lignes, role):
        self.cle, self.lignes, self.role = cle, lignes, role
        self.journal, self.piece = lignes[0].journal, lignes[0].piece
        self.date = min((l.date for l in lignes if l.date), default=None)
        self.debits = [l for l in lignes if l.debit > TOL]
        self.credits = [l for l in lignes if l.credit > TOL]
        libs = Counter(l.libelle.strip() for l in lignes if l.libelle.strip())
        self.libelle = libs.most_common(1)[0][0] if libs else ""
        self.montant = round(max(sum(l.debit for l in lignes), sum(l.credit for l in lignes)), 2)
        self.implicite = ""   # contrepartie centralisée (journal de trésorerie) : compte et sens ("D" ou "C")

    @property
    def ref(self) -> str:
        return f"{self.journal or '?'} {self.piece or '(sans n°)'} du {self.date or '?'}"


def _ecritures(gl: GrandLivre):
    """Écritures du grand livre et mode de regroupement, calculés une seule fois par grand livre."""
    if "_ecritures" not in gl.__dict__:
        gl.__dict__["_ecritures"] = _regrouper(gl)
    return gl.__dict__["_ecritures"]


def _regrouper(gl: GrandLivre) -> tuple[list[Ecriture], str]:
    """Regroupe les lignes en écritures. Retourne (écritures, mode de regroupement)."""
    an = gl.a_nouveaux()
    avec_piece = sum(1 for l in gl.lignes if l.piece) / max(len(gl.lignes), 1) >= 0.8
    groupes = defaultdict(list)
    for l in gl.lignes:
        if l.journal in an:
            continue
        cle = (l.journal, l.piece, l.date) if avec_piece else (l.journal, l.date, norm(l.libelle))
        groupes[cle].append(l)
    mode = "pièce" if avec_piece else "journal, date et libellé (pas de numéro de pièce)"
    # Certains logiciels donnent deux numéros de pièce consécutifs à une même écriture (la ligne de TVA, par
    # exemple) : on fusionne, dans un même journal et à une même date, les pièces déséquilibrées qui s'équilibrent
    # ensemble.
    ecart = lambda ls: round(sum(l.debit - l.credit for l in ls), 2)
    fusions = 0
    # une même pièce passée sur plusieurs dates (règlement et frais, par exemple) : la réunir si elle s'équilibre ainsi
    if avec_piece:
        par_jp = defaultdict(list)
        for k, ls in groupes.items():
            if ls[0].piece and abs(ecart(ls)) > TOL:
                par_jp[(ls[0].journal, ls[0].piece)].append(k)
        for cles in par_jp.values():
            if len(cles) > 1 and abs(sum(ecart(groupes[k]) for k in cles)) <= TOL:
                cles.sort(key=lambda k: str(groupes[k][0].date))
                for k in cles[1:]:
                    groupes[cles[0]] += groupes.pop(k)
                fusions += len(cles) - 1
    par_jd = defaultdict(list)
    for k, ls in groupes.items():
        if abs(ecart(ls)) > TOL:
            par_jd[(ls[0].journal, ls[0].date)].append(k)
    for _, cles in par_jd.items():
        if len(cles) < 2:
            continue
        cles.sort(key=lambda k: (len(str(k[1])), str(k[1])) if avec_piece else str(k))
        i = 0
        while i < len(cles):
            cumul, j = list(groupes[cles[i]]), i
            while abs(ecart(cumul)) > TOL and j + 1 < len(cles):
                j += 1
                cumul += groupes[cles[j]]
            if abs(ecart(cumul)) <= TOL and j > i:
                groupes[cles[i]] = cumul
                for k in cles[i + 1:j + 1]:
                    del groupes[k]
                fusions += j - i
                i = j + 1
            else:
                i += 1
    # pièces non voisines du même journal et du même jour dont les écarts s'annulent exactement
    for cles in par_jd.values():
        reste = defaultdict(list)
        for k in cles:
            if k in groupes and abs(ecart(groupes[k])) > TOL:
                reste[ecart(groupes[k])].append(k)
        for e_, ks in list(reste.items()):
            if e_ > 0:
                for a, b in zip(ks, reste.get(round(-e_, 2), [])):
                    groupes[a] += groupes.pop(b)
                    fusions += 1
    # pièces restantes d'un même journal et d'un même jour, puis d'un même mois, qui ne s'équilibrent qu'ensemble
    for portee in ("jour", "mois"):
        lots = defaultdict(list)
        for k, ls in groupes.items():
            d = ls[0].date
            if d and abs(ecart(ls)) > TOL:
                lots[(ls[0].journal, d if portee == "jour" else (d.year, d.month))].append(k)
        for cles in lots.values():
            if 2 <= len(cles) <= 12 and abs(sum(ecart(groupes[k]) for k in cles)) <= TOL:
                for k in cles[1:]:
                    groupes[cles[0]] += groupes.pop(k)
                fusions += len(cles) - 1
    if fusions:
        mode += f" ; {fusions} pièce(s) réunie(s) à une autre pièce du même journal (même jour, ou même numéro) pour équilibrer l'écriture"
    out = [Ecriture(k, ls, gl.journaux.get(ls[0].journal, {}).get("role", "")) for k, ls in groupes.items()]
    # Journaux de trésorerie à contrepartie centralisée : le journal s'équilibre, mais la plupart des pièces
    # n'ont qu'un côté ; la contrepartie est le compte de trésorerie du journal, passé en totaux.
    par_j = defaultdict(list)
    for e in out:
        par_j[e.journal].append(e)
    centr = []
    for j, es in par_j.items():
        tot = sum(l.debit - l.credit for e in es for l in e.lignes)
        seuls = [e for e in es if abs(ecart(e.lignes)) > TOL]
        if abs(tot) > TOL or len(seuls) < 0.3 * len(es):
            continue
        tres = Counter(chiffres(l.compte)[:4] for e in es for l in e.lignes if chiffres(l.compte).startswith(("514", "516", "554")))
        if not tres:
            continue
        cpt = tres.most_common(1)[0][0]
        for e in seuls:
            e.implicite = (cpt, "C" if ecart(e.lignes) > 0 else "D")
        role = "caisse" if cpt.startswith("516") else "banque"
        if j in gl.journaux and gl.journaux[j]["role"] == "operations_diverses":
            gl.journaux[j]["role"] = role
            for e in es:
                e.role = role
        centr.append(f"{j} ({cpt})")
    if centr:
        mode += (f" ; journal(aux) de trésorerie à contrepartie centralisée : {', '.join(centr)} — la contrepartie de "
                 "chaque pièce est le compte de trésorerie du journal")
    return out, mode


def partiel(gl: GrandLivre) -> str:
    """Motif si le grand livre est un extrait (grand livre des tiers, sélection de comptes), sinon ''."""
    d = sum(l.debit for l in gl.lignes)
    c = sum(l.credit for l in gl.lignes)
    classes = {chiffres(l.compte)[:1] for l in gl.lignes}
    # extrait : classes de gestion ou de trésorerie absentes, ou écart débit - crédit de plus de 1 % (une écriture
    # déséquilibrée isolée n'en fait pas un extrait : le test A1 la relève)
    if abs(d - c) > R.s("partiel_ecart") * max(d, c, 1) or not ({"6", "7"} & classes) or "5" not in classes:
        return (f"Le grand livre fourni est un extrait (classes présentes : {', '.join(sorted(classes))} ; écart débit - crédit "
                f"{fr(d - c)}) : les écritures n'y figurent pas en entier, les tests qui lisent une écriture complète "
                "(équilibre, contreparties, paires de comptes, journaux, cycles) ne sont pas réalisés.")
    return ""


def _tiers(numero: str) -> bool:
    """Compte auxiliaire client ou fournisseur : 342 ou 441 suivi d'un code propre à l'entreprise."""
    n = chiffres(numero)
    return n.startswith(("342", "441")) and (len(str(numero)) > 6 or not str(numero).isdigit())


# ------------------------------------------------------------------ profil
def profil(gl: GrandLivre, exercice: str = "") -> dict:
    memo = gl.__dict__.setdefault("_profils", {})
    if exercice not in memo:
        memo[exercice] = _profil(gl, exercice)
    return memo[exercice]


def _profil(gl: GrandLivre, exercice: str = "") -> dict:
    an = gl.a_nouveaux()
    lignes = [l for l in gl.lignes if l.journal not in an]
    ecr, mode = _ecritures(gl)
    annee = annee_exercice(gl, exercice)
    P: dict = {"annee": annee, "mode_ecritures": mode}
    P["volume"] = {"lignes": len(lignes), "ecritures": len(ecr), "journaux": len({l.journal for l in lignes}),
                   "comptes": len({l.compte for l in lignes}),
                   "debit": round(sum(l.debit for l in lignes), 2),
                   "du": min((l.date for l in lignes if l.date), default=None),
                   "au": max((l.date for l in lignes if l.date), default=None),
                   "lignes_a_nouveaux": len(gl.lignes) - len(lignes)}

    def famille(l):
        n = chiffres(l.compte)
        if n.startswith(("711", "712")):
            return "ventes", l.credit - l.debit
        if n.startswith(("611", "612")) and not n.startswith(("6114", "6124")):
            return "achats", l.debit - l.credit
        if n.startswith(("613", "614")):
            return "externes", l.debit - l.credit
        if n.startswith("617"):
            return "personnel", l.debit - l.credit
        return None, 0.0

    mois = defaultdict(lambda: defaultdict(float))
    od_roles = {j for j, p in gl.journaux.items() if p["role"] == "operations_diverses"}
    for l in lignes:
        if not l.date:
            continue
        k = (l.date.year, l.date.month)
        mois[k]["lignes"] += 1
        mois[k]["debit"] += l.debit
        f, v = famille(l)
        if f:
            mois[k][f] += v
        if l.journal in od_roles:
            mois[k]["od"] += l.debit
        n = chiffres(l.compte)
        if n.startswith("516"):
            mois[k]["caisse_sorties"] += l.credit
    P["mois"] = [{"mois": f"{MOIS[m - 1]} {y}", "cle": (y, m), **{k: round(v, 2) for k, v in d.items()}}
                 for (y, m), d in sorted(mois.items())]

    # concentration des tiers
    conc = {}
    for lib, pref, cote in (("clients", "342", "debit"), ("fournisseurs", "441", "credit")):
        par = defaultdict(float)
        for l in lignes:
            if _tiers(l.compte) and chiffres(l.compte).startswith(pref):
                par[l.compte] += getattr(l, cote)
        tot = sum(par.values())
        top = sorted(par.items(), key=lambda x: -x[1])[:10]
        conc[lib] = {"nombre": len(par), "total": round(tot, 2),
                     "top": [(c, gl.libelles.get(c, ""), round(v, 2), v / tot if tot else 0) for c, v in top],
                     "part_top10": sum(v for _, v in top) / tot if tot else 0}
    P["tiers"] = conc

    # écritures manuelles et fin d'exercice
    tot_d = sum(l.debit for l in lignes) or 1
    od_d = sum(l.debit for l in lignes if l.journal in od_roles)
    P["od"] = {"journaux": sorted(od_roles), "part_montant": od_d / tot_d,
               "part_lignes": sum(1 for l in lignes if l.journal in od_roles) / max(len(lignes), 1)}
    if annee:
        fin = periode(gl, exercice)[1]
        der = [l for l in lignes if l.date and fin - dt.timedelta(days=int(R.s("cloture_jours")) - 1) <= l.date <= fin]
        apres = [l for l in lignes if l.date and l.date > fin]
        P["fin_exercice"] = {"lignes_5_derniers_jours": len(der), "part_montant_5_derniers_jours": sum(l.debit for l in der) / tot_d,
                             "lignes_apres_cloture": len(apres)}
    # structure
    tailles = [len(e.lignes) for e in ecr]
    montants = [max(l.debit, l.credit) for l in lignes]
    ronds = sum(1 for m in montants if m >= 1000 and abs(m - round(m, -3)) < 0.005)
    P["structure"] = {"lignes_par_ecriture_moy": (sum(tailles) / len(tailles)) if tailles else 0,
                      "lignes_par_ecriture_max": max(tailles, default=0),
                      "taux_montants_ronds": ronds / max(sum(1 for m in montants if m >= 1000), 1),
                      "sans_libelle": sum(1 for l in lignes if not l.libelle.strip()),
                      "libelles_frequents": Counter(l.libelle.strip() for l in lignes if l.libelle.strip()).most_common(10)}
    P["montants"] = stats_montants(gl, lignes)
    P["benford"] = benford([m for m in montants if m >= 10])
    P["benford_journaux"] = {j: benford([max(l.debit, l.credit) for l in lignes if l.journal == j and max(l.debit, l.credit) >= 10])
                             for j in sorted({l.journal for l in lignes})}
    return P


# ------------------------------------------------------------------ statistiques des montants
TRANCHES_MONTANTS = [(0, 1_000, "Moins de 1 000"), (1_000, 10_000, "De 1 000 à 10 000"), (10_000, 100_000, "De 10 000 à 100 000"),
                     (100_000, 1_000_000, "De 100 000 à 1 000 000"), (1_000_000, float("inf"), "1 000 000 et plus")]


def _mediane(v: list[float]) -> float:
    v = sorted(v)
    n = len(v)
    return 0.0 if not n else v[n // 2] if n % 2 else (v[n // 2 - 1] + v[n // 2]) / 2


def stats_montants(gl: GrandLivre, lignes) -> dict:
    """Répartition des montants par tranche, plus gros montants, et montants par compte (hors à-nouveaux)."""
    m = [(max(l.debit, l.credit), l) for l in lignes if max(l.debit, l.credit) > TOL]
    total = sum(x for x, _ in m) or 1
    tranches = []
    for bas, haut, lib in TRANCHES_MONTANTS:
        xs = [x for x, _ in m if bas <= x < haut]
        tranches.append({"tranche": lib, "lignes": len(xs), "part_lignes": len(xs) / max(len(m), 1), "montant": sum(xs),
                         "part_montant": sum(xs) / total})
    ronds = [x for x, _ in m if x >= 1000 and abs(x - round(x, -3)) < 0.005]
    vus, plus_gros = set(), []   # une ligne par écriture : sa plus forte
    for x, l in sorted(m, key=lambda t: -t[0]):
        k = (l.journal, l.piece, l.date)
        if k in vus:
            continue
        vus.add(k)
        plus_gros.append({"date": l.date, "journal": l.journal, "piece": l.piece, "compte": l.compte, "libelle": l.libelle,
                          "montant": x, "sens": "D" if l.debit > TOL else "C"})
        if len(plus_gros) == 25:
            break
    par = defaultdict(list)
    for x, l in m:
        par[l.compte].append(x)
    comptes = []
    for c, xs in sorted(par.items(), key=lambda t: -sum(t[1]))[:30]:
        med = _mediane(xs)
        comptes.append({"compte": c, "libelle": gl.libelles.get(c, ""), "lignes": len(xs), "total": sum(xs), "mediane": med,
                        "moyenne": sum(xs) / len(xs), "maximum": max(xs), "rapport": max(xs) / med if med > TOL else None})
    return {"lignes": len(m), "total": sum(x for x, _ in m), "mediane": _mediane([x for x, _ in m]),
            "tranches": tranches, "ronds": len(ronds), "part_ronds": len(ronds) / max(sum(1 for x, _ in m if x >= 1000), 1),
            "plus_gros": plus_gros, "comptes": comptes}


# ------------------------------------------------------------------ Benford
def benford(montants: list[float]) -> dict:
    n = len(montants)
    out = {"n": n}
    if n < 300:
        out["conclusion"] = "Trop peu de montants (moins de 300) pour un test de Benford significatif"
        return out
    p1 = Counter(int(f"{m:.10e}"[0]) for m in montants)
    p2 = Counter(int(f"{m:.10e}"[0] + f"{m:.10e}"[2]) for m in montants)
    att1 = {d: math.log10(1 + 1 / d) for d in range(1, 10)}
    att2 = {d: math.log10(1 + 1 / d) for d in range(10, 100)}
    mad1 = sum(abs(p1[d] / n - att1[d]) for d in att1) / 9
    mad2 = sum(abs(p2[d] / n - att2[d]) for d in att2) / 90

    def z(obs, p):
        return (abs(obs / n - p) - 1 / (2 * n)) / math.sqrt(p * (1 - p) / n)

    def verdict(mad, seuils):
        for s, lib in zip(seuils, ("conformité étroite", "conformité acceptable", "conformité marginale")):
            if mad <= s:
                return lib
        return "non-conformité"
    out.update({"premier": [(d, p1[d] / n, att1[d], z(p1[d], att1[d])) for d in range(1, 10)],
                "mad1": mad1, "verdict1": verdict(mad1, (0.006, 0.012, 0.015)),
                "mad2": mad2, "verdict2": verdict(mad2, (0.0012, 0.0018, 0.0022)),
                "pics2": sorted([(d, p2[d], p2[d] / n, att2[d], z(p2[d], att2[d])) for d in att2
                                 if p2[d] / n > att2[d] and z(p2[d], att2[d]) > 3], key=lambda x: -x[4])[:8]})
    out["conclusion"] = (f"Premier chiffre : {out['verdict1']} (écart moyen {mad1:.4f}) ; deux premiers chiffres : "
                         f"{out['verdict2']} (écart moyen {mad2:.4f})")
    return out


# ------------------------------------------------------------------ anomalies
def anomalies(gl: GrandLivre, bal=None, exercice: str = "", secteur: str = "", revues: dict | None = None,
              gl_n1: GrandLivre | None = None) -> dict:
    """Retourne {'tests': [...], 'ecritures': [...], 'mode': str, 'secteur': str, ...}.

    secteur : profil de data/secteurs.txt (vide = déduit du grand livre) ; revues : décisions du réviseur reprises
    d'un audit précédent {(journal, pièce, date, montant): décision} ; gl_n1 : grand livre de l'exercice précédent."""
    secteur_devine = not secteur
    secteur = secteur or deviner_secteur(gl)
    if secteur != "general" and secteur not in secteurs_connus():
        raise SystemExit(f"Secteur inconnu : « {secteur} ». Secteurs connus : general, {', '.join(secteurs_connus())}.")
    an = gl.a_nouveaux()
    lignes = [l for l in gl.lignes if l.journal not in an]
    ecr, mode = _ecritures(gl)
    annee = annee_exercice(gl, exercice)
    tests: list[dict] = []
    occ: dict = defaultdict(list)          # clé d'écriture -> [(ref test, détail)]
    par_cle = {e.cle: e for e in ecr}
    nature = _niveaux_nature()
    motif_partiel = partiel(gl)

    def test(ref, groupe, gravite, titre, constat, comptable="", fiscal="", juridique="", diligence="",
             cas=None, montant=None, comptes=""):
        """cas : liste de (écriture ou None, détail, montant)."""
        cas = cas or []
        if montant is None and cas:
            montant = round(sum(abs(c[2] or 0) for c in cas), 2)
        tests.append({"ref": ref, "groupe": groupe, "gravite": gravite, "titre": titre, "constat": constat,
                      "nombre": len(cas) if cas else None, "montant": montant, "comptes": comptes,
                      "exemples": "; ".join(f"{c[0].ref if c[0] else ''} {c[1]}".strip() for c in cas[:8]),
                      "cas": [{"date": c[0].date if c[0] else None, "journal": c[0].journal if c[0] else "",
                               "piece": c[0].piece if c[0] else "", "libelle": c[0].libelle if c[0] else "",
                               "detail": c[1], "montant": c[2]} for c in cas[:1000]],
                      "comptable": comptable, "fiscal": fiscal, "juridique": juridique, "diligence": diligence})
        for e, det, _ in cas:
            if e is not None:
                occ[e.cle].append((ref, gravite, titre, det))

    # =============================================================== A intégrité
    if motif_partiel:
        test("A0", "A", "information", "Grand livre partiel", motif_partiel, montant=None)
    cas = [] if motif_partiel else [(e, f"écart {fr(sum(l.debit - l.credit for l in e.lignes))}", sum(l.debit - l.credit for l in e.lignes))
           for e in ecr if abs(sum(l.debit - l.credit for l in e.lignes)) > TOL and not e.implicite]
    if cas:
        test("A1", "A", "anomalie", "Écritures déséquilibrées",
             f"{len(cas)} écriture(s) dont le débit diffère du crédit (regroupement par {mode})",
             "La partie double impose l'égalité des débits et des crédits (CGNC, organisation de la comptabilité)", "",
             "Comptabilité non probante si elle n'est pas régulière", "Rechercher les lignes manquantes", cas)

    # numérotation
    if any(l.piece for l in lignes):
        trous, dups, periodiques = [], [], []
        for j in sorted({l.journal for l in lignes}):
            seq = defaultdict(set)
            dates = defaultdict(set)
            for l in lignes:
                if l.journal == j and l.piece:
                    m = re.match(r"^(.*?)(\d+)$", l.piece.strip())
                    if m:
                        seq[m.group(1)].add(int(m.group(2)))
                    dates[l.piece].add(l.date)
            for pre, nums in seq.items():
                if len(nums) < 10:
                    continue
                a, b = min(nums), max(nums)
                nb_manque = (b - a + 1) - len(nums)
                if not 0 < nb_manque <= 0.2 * (b - a + 1):
                    continue   # séquence complète, ou numéros trop épars pour parler de rupture
                manque = [x for x in range(a, b + 1) if x not in nums]
                if manque:
                    plages, debut = [], manque[0]
                    for x, y in zip(manque, manque[1:] + [None]):
                        if y != x + 1:
                            plages.append(f"{pre}{debut}" if debut == x else f"{pre}{debut} à {pre}{x}")
                            if y is not None:
                                debut = y
                    trous.append((None, f"journal {j} : {len(manque)} numéro(s) manquant(s) ({', '.join(plages[:6])}"
                                        f"{' …' if len(plages) > 6 else ''})", 0))
            multi = [(p, ds) for p, ds in dates.items() if len({d for d in ds if d}) > 1]
            if len(multi) >= R.s("numerotation_minimum") or (len(multi) > 0.2 * max(len(dates), 1) and len(multi) >= 5):
                periodiques.append(j)   # numérotation recommencée chaque mois ou chaque jour : usage du logiciel
            else:
                for p, ds in multi:
                    dups.append((None, f"journal {j}, pièce {p} utilisée à {len(ds)} dates", 0))
        if trous:
            test("A2", "A", "attention", "Ruptures dans la numérotation des pièces",
                 "Numéros de pièces manquants dans une séquence continue : écritures supprimées, ou numérotation propre au logiciel",
                 "Chaque enregistrement doit renvoyer à une pièce justificative numérotée et classée (CGNC, organisation de la comptabilité)",
                 "Une comptabilité incomplète peut être écartée lors d'un contrôle fiscal (CGI art. 213-I)", "",
                 "Demander la liste des pièces annulées et l'explication des ruptures", trous, montant=None)
        if periodiques:
            test("A3", "A", "information", "Numérotation des pièces recommencée par période",
                 f"Journaux {', '.join(sorted(periodiques))} : les mêmes numéros reviennent à des dates différentes "
                 "(numérotation mensuelle ou journalière du logiciel). Les écritures sont isolées par journal, numéro et date",
                 "Une pièce doit rester identifiable sans ambiguïté : numéro et période", "", "",
                 "Vérifier que le classement des pièces suit la même numérotation", [], montant=None)
        if dups:
            test("A3", "A", "attention", "Même numéro de pièce à plusieurs dates",
                 "Un numéro de pièce réutilisé empêche d'isoler les écritures", "Référence unique de la pièce exigée", "", "",
                 "Vérifier la numérotation du logiciel", dups, montant=None)

    # dates
    per = periode(gl, exercice)
    if annee:
        debut_ex, fin = per
        nj = int(R.s("cloture_jours"))
        j5 = fin - dt.timedelta(days=nj - 1)
        libelle_ex = str(annee) if (debut_ex.month, fin.month) == (1, 12) else f"du {debut_ex:%d/%m/%Y} au {fin:%d/%m/%Y}"
        hors = [(e, f"daté du {e.date}", e.montant) for e in ecr if e.date and not debut_ex <= e.date <= fin]
        if hors:
            test("A4", "A", "anomalie", "Écritures datées hors de l'exercice",
                 f"{len(hors)} écriture(s) datée(s) hors de l'exercice {libelle_ex}",
                 "Rattachement à l'exercice (principe de spécialisation des exercices, CGNC)",
                 "Charge ou produit d'un autre exercice : rectification possible de cet exercice", "",
                 "Vérifier la date de la pièce et l'exercice de rattachement", hors)
    dim, fer, rel = [], [], []
    civiles, religieuses = R.jours_feries()
    # un journal mouvementé tous les jours de la semaine (commerce ouvert le dimanche, relevés bancaires) : rien à en tirer
    nb_j, nb_dim = Counter(e.journal for e in ecr if e.date), Counter(e.journal for e in ecr if e.date and e.date.weekday() == 6)
    continus = {j for j, n in nb_j.items() if nb_dim[j] >= R.s("dimanche_minimum") and nb_dim[j] >= R.s("dimanche_part") * n}
    for e in ecr:
        if not e.date or e.role in ("dotations",) or e.journal in continus:
            continue
        k = (e.date.month, e.date.day)
        nom = civiles[k][0] if k in civiles and e.date.year >= civiles[k][1] else None
        if e.date.weekday() == 6:
            dim.append((e, "dimanche", e.montant))
        elif e.date in religieuses:
            rel.append((e, f"{religieuses[e.date]} (date à un jour près)", e.montant))
        elif nom and not (k == (12, 31) or k == (1, 1) and e.role == "a_nouveau"):
            fer.append((e, f"jour férié ({nom})", e.montant))
    if dim or fer or rel:
        test("A5", "A", "information", "Écritures datées un dimanche ou un jour férié",
             f"{len(dim)} écriture(s) un dimanche, {len(fer)} un jour férié civil, {len(rel)} un jour de fête religieuse "
             "(fêtes religieuses : dates lunaires, exactes à un jour près"
             + ("" if not annee or annee <= int(R.referentiel().get("feries_jusqu_a", "0")) else f" ; non renseignées pour {annee}") + ")"
             + (f". Journaux mouvementés tous les jours, non examinés : {', '.join(sorted(continus))}" if continus else ""),
             "Une opération datée un jour non ouvré peut révéler une date reconstituée ou une saisie a posteriori", "", "",
             "Comparer à la date de la pièce justificative", dim + fer + rel)

    # libellés
    gen = [(e, f"« {e.libelle or '(vide)'} »", e.montant) for e in ecr
           if (not e.libelle or GENERIQUES.match(norm(e.libelle).strip(" .-"))) and
           any(chiffres(l.compte)[:1] in "12367" for l in e.lignes)]
    if gen:
        test("A6", "A", "attention", "Libellé absent ou générique",
             f"{len(gen)} écriture(s) touchant des comptes de capitaux, d'immobilisations, de stocks ou de résultat avec un libellé vide ou vague",
             "Chaque enregistrement doit permettre d'en connaître l'origine et le contenu (CGNC, organisation de la comptabilité)",
             "Charge sans justification de nature : déductibilité contestable (CGI art. 11-I)", "",
             "Obtenir la pièce et le motif de l'écriture", gen)

    # =============================================================== B écritures inhabituelles
    comp = charger_comportements(secteur)
    paires = charger_paires()

    def regle_pour(n, sens):
        best = None
        for r in comp:
            if r["sens"] == sens and n.startswith(r["prefixe"]) and (best is None or len(r["prefixe"]) > len(best["prefixe"])):
                best = r
        return best

    b1, b2 = defaultdict(list), defaultdict(list)
    for e in ([] if motif_partiel else ecr):
        if len(e.lignes) > R.s("centralisation_lignes"):   # écritures de centralisation : trop larges pour juger une paire
            continue
        deb = {chiffres(l.compte) for l in e.debits}
        cre = {chiffres(l.compte) for l in e.credits}
        if e.implicite:
            (deb if e.implicite[1] == "D" else cre).add(e.implicite[0])
        # B2 paires suspectes (le référentiel du cabinet)
        vues = set()
        for i, r in enumerate(paires):
            if r["sauf"] and any(d.startswith(r["sauf"]) for d in deb):
                continue
            if any(_correspond(d, *r["debit"]) for d in deb) and any(_correspond(c, *r["credit"]) for c in cre):
                b2[i].append((e, f"débit {', '.join(sorted(d for d in deb if _correspond(d, *r['debit'])))} / crédit "
                                 f"{', '.join(sorted(c for c in cre if _correspond(c, *r['credit'])))}", e.montant))
                vues.add(i)
        # B1 contreparties hors fonctionnement CGNC (inutile si une paire suspecte explique déjà l'écriture)
        if vues:
            continue
        for cote, autres, sens in ((e.debits, cre, "D"), (e.credits, deb, "C")):
            for l in cote:
                n = chiffres(l.compte)
                r = regle_pour(n, sens)
                if r is None or not autres:
                    continue
                if not any(_correspond(a, r["attendues"], r["exclues"]) for a in autres if a != n or len(autres) == 1):
                    b1[(r["prefixe"], sens)].append((e, f"{n} {'débité' if sens == 'D' else 'crédité'} contre "
                                                        f"{', '.join(sorted(autres))}", max(l.debit, l.credit)))
    for i, cas in b2.items():
        r = paires[i]
        test("B1", "B", r["gravite"], r["titre"], f"{len(cas)} écriture(s)", r["comptable"], r["fiscal"], r["juridique"],
             r["diligence"], cas)
    for (pref, sens), cas in sorted(b1.items()):
        r = regle_pour(pref, sens)
        test("B2", "B", "attention", f"Contrepartie inhabituelle : {pref} {'débité' if sens == 'D' else 'crédité'}",
             f"{len(cas)} ligne(s). Fonctionnement attendu : {r['fonctionnement']}",
             f"{r['si_autre']} (source : {r['source']})", "Selon la contrepartie : vérifier la nature réelle de l'opération", "",
             "Obtenir la pièce et vérifier l'imputation", cas)

    # B3 journal sans rapport avec la nature de l'opération
    roles = {p["role"] for p in gl.journaux.values()}
    familles = ((("711", "712"), "ventes", "ventes"), (("611", "612", "613", "614"), "achats", "achats"), (("617",), "paie", "paie"))

    def touche(e, pref):
        return any(chiffres(l.compte).startswith(pref) and not chiffres(l.compte).startswith(("6114", "6124")) for l in e.lignes)
    # part des écritures de chaque journal qui touchent chaque famille : un journal fait surtout de ventes est un
    # journal de ventes, même si son contenu ne ressemble pas au schéma habituel (promotion immobilière, par exemple)
    part_j = defaultdict(lambda: defaultdict(float))
    nb_j = Counter(e.journal for e in ecr)
    for e in ecr:
        for pref, role, _ in familles:
            if touche(e, pref):
                part_j[e.journal][role] += 1 / nb_j[e.journal]
    b3 = []
    for e in ([] if motif_partiel else ecr):
        if e.role != "operations_diverses":
            continue
        for pref, role, lib in ((("711", "712"), "ventes", "ventes"), (("611", "612", "613", "614"), "achats", "achats"),
                                (("617",), "paie", "paie")):
            if role in roles and part_j[e.journal][role] < 0.3 and touche(e, pref):
                b3.append((e, f"opération de {lib} saisie en opérations diverses alors qu'un journal de {lib} existe", e.montant))
                break
    if b3:
        test("B3", "B", "attention", "Opérations saisies hors de leur journal",
             f"{len(b3)} écriture(s) de ventes, d'achats ou de paie passées en opérations diverses",
             "Les écritures manuelles d'opérations diverses échappent aux contrôles du circuit normal (facturation, achats, paie)",
             "Chiffre d'affaires ou charges non rattachés à une facture du circuit : à justifier", "",
             "Obtenir la pièce et l'auteur de l'écriture", b3)

    # B4 montants ronds
    par_cpt = defaultdict(list)
    for l in lignes:
        if chiffres(l.compte)[:1] in ("6", "7") and not chiffres(l.compte).startswith(("617", "6114", "6124", "619", "639", "659")):
            par_cpt[l.compte].append(l)
    ronds_cpt = []
    for c, ls in par_cpt.items():
        grands = [l for l in ls if max(l.debit, l.credit) >= 1000]
        r = [l for l in grands if abs(max(l.debit, l.credit) - round(max(l.debit, l.credit), -3)) < 0.005]
        if len(grands) >= 5 and len(r) / len(grands) >= 0.25:
            ronds_cpt.append((None, f"{c} : {len(r)} montants ronds sur {len(grands)}", sum(max(l.debit, l.credit) for l in r)))
    ronds_od = [(e, f"{fr(e.montant)}", e.montant) for e in ecr
                if e.role == "operations_diverses" and e.montant >= R.s("od_rond_minimum") and abs(e.montant - round(e.montant, -3)) < 0.005
                and any(chiffres(l.compte)[:1] in ("6", "7") for l in e.lignes)]
    if ronds_cpt or ronds_od:
        test("B4", "B", "attention", "Montants ronds sur des comptes de résultat",
             "Comptes de charges ou de produits portant une part élevée de montants ronds (multiples de 1 000), et "
             "opérations diverses rondes d'au moins 10 000 touchant le résultat : estimations, forfaits ou écritures sans pièce",
             "Une charge ou un produit doit correspondre à une pièce, pas à une estimation (sauf provisions justifiées)",
             "Charge forfaitaire sans facture non déductible (CGI art. 11-I, 146)", "",
             "Obtenir les pièces des montants ronds", ronds_od + ronds_cpt)

    # B5 doublons
    # même compte, même montant, même sens et même libellé à moins de 7 jours ; une seule fois par écriture
    fen = defaultdict(list)
    for e in ecr:
        vus_e = set()
        # une charge ou une immobilisation n'est retenue que si l'écriture constate une dette (facture) : les frais
        # prélevés en banque ou sur les encaissements suivent le relevé et se répètent à l'identique
        facture = any(chiffres(x.compte).startswith("44") and x.credit > TOL for x in e.lignes)
        for l in e.lignes:
            n = chiffres(l.compte)
            if not facture and not n.startswith("441"):
                continue
            # risque visé : charge, immobilisation ou facture fournisseur comptée deux fois, ou fournisseur payé deux
            # fois ; les encaissements clients par échéances égales (promotion immobilière) n'en relèvent pas
            if not (n.startswith(("6", "2")) and l.debit > TOL or n.startswith("441")) \
                    or n.startswith(("6147", "617", "6131", "616", "6114", "6124", "619", "28", "29")):
                continue
            k = (l.compte, round(l.debit, 2), round(l.credit, 2), norm(l.libelle).strip())
            if k not in vus_e:
                vus_e.add(k)
                fen[k].append(e)
    dbl, deja = [], set()
    for (c, d, cr, lib), items in fen.items():
        items = sorted((x for x in items if x.date), key=lambda x: x.date)
        if len(items) > R.s("doublon_repetitions"):
            continue   # opération répétée à l'identique toute l'année (abonnement, loyer, vente au détail) : pas un doublon
        for e1, e2 in zip(items, items[1:]):
            if e1.cle != e2.cle and (e2.date - e1.date).days <= R.s("doublon_jours") and e2.cle not in deja:
                deja.add(e2.cle)
                dbl.append((e2, f"{c} {fr(max(d, cr))} « {lib[:30]} » déjà en {e1.ref}", max(d, cr)))
    refs = defaultdict(set)
    for e in ecr:
        for l in e.lignes:
            if chiffres(l.compte).startswith("441") and l.credit > TOL:
                for t in re.findall(r"\b(?:f|fa|fact|facture|n|no|ref)?\s*[°#:]?\s*([a-z]{0,4}\d{3,}[a-z0-9/-]*)", norm(l.libelle)):
                    if re.fullmatch(r"[a-z]{0,4}(19|20)\d{2}", t):
                        continue   # une année n'est pas un numéro de facture
                    refs[(l.compte, t, round(l.credit, 2))].add(e.cle)
    fac = [(par_cle[k], f"facture {t} de {fr(m)} sur {c} enregistrée dans {len(ks)} écritures", m)
           for (c, t, m), ks in refs.items() if len(ks) == 2 for k in sorted(ks, key=str)[1:]]   # 3 et plus : référence de contrat
    if dbl or fac:
        test("B5", "B", "attention", "Doublons possibles",
             "Charge, immobilisation ou fournisseur : même compte, même montant et même libellé à moins de 7 jours dans des écritures différentes, ou même "
             "numéro de facture fournisseur pour le même montant enregistré plusieurs fois",
             "Double enregistrement : charge ou dette surévaluée", "Charge et TVA déduites deux fois (CGI art. 11-I, 101-3°)", "",
             "Rapprocher des pièces et des relevés du fournisseur", fac + dbl)

    # B6 extournes autour de la clôture
    if annee:
        debut_fin = fin - dt.timedelta(days=int(R.s("extourne_jours_avant")))
        idx = defaultdict(list)
        for e in ecr:
            for l in e.lignes:
                if chiffres(l.compte)[:1] in ("6", "7"):
                    idx[(l.compte, round(l.debit, 2), round(l.credit, 2))].append(e)
        ext = []
        for e in ecr:
            if not e.date or e.date < debut_fin:
                continue
            for l in e.lignes:
                if chiffres(l.compte)[:1] not in ("6", "7"):
                    continue
                for o in idx.get((l.compte, round(l.credit, 2), round(l.debit, 2)), []):
                    if o.cle == e.cle or not o.date:
                        continue
                    # annulation courante dans le même journal de saisie (retour client, avoir), avant la clôture
                    routine = o.journal == e.journal and e.role in ("ventes", "achats", "banque", "caisse") and max(o.date, e.date) <= fin
                    if abs((o.date - e.date).days) <= R.s("extourne_ecart_jours") and not routine:
                        ext.append((e, f"{l.compte} {fr(max(l.debit, l.credit))} annulé par {o.ref}", max(l.debit, l.credit)))
                        break
            if re.search(r"extourne|annul|contre ?pass", norm(e.libelle)) and not any(x[0] is e for x in ext):
                ext.append((e, f"« {e.libelle} »", e.montant))
        if ext:
            test("B6", "B", "attention", "Écritures annulées autour de la clôture",
                 "Charges ou produits enregistrés puis annulés dans le mois qui entoure la clôture",
                 "Une annulation proche de la clôture peut servir à ajuster le résultat (séparation des exercices)",
                 "Résultat de l'exercice déplacé", "", "Obtenir les pièces de l'écriture et de son annulation", ext)

    # B7 montants juste sous un seuil légal
    # hors virements internes (caisse vers banque ou autre caisse) : les seuils visent les tiers
    caisse = [(e, l) for e in ecr for l in e.lignes if chiffres(l.compte).startswith("516")
              and not all(chiffres(x.compte)[:1] == "5" for x in e.lignes)]
    SEUIL_ESPECES, SEUIL_ENCAISSEMENT, part = R.s("especes_fournisseur"), R.s("especes_encaissement"), R.s("sous_seuil_part")
    sous5 = [(e, f"décaissement de {fr(l.credit)}", l.credit) for e, l in caisse if part * SEUIL_ESPECES <= l.credit <= SEUIL_ESPECES]
    sous20 = [(e, f"encaissement de {fr(l.debit)}", l.debit) for e, l in caisse
              if part * SEUIL_ENCAISSEMENT <= l.debit < SEUIL_ENCAISSEMENT]
    if len(sous5) >= R.s("sous_seuil_minimum") or sous20:
        test("B7", "B", "attention", "Montants en espèces juste sous un seuil légal",
             f"{len(sous5)} décaissement(s) entre {fr(part * SEUIL_ESPECES)} et {fr(SEUIL_ESPECES)} DH, {len(sous20)} encaissement(s) "
             f"entre {fr(part * SEUIL_ENCAISSEMENT)} et {fr(SEUIL_ENCAISSEMENT)} DH",
             "Une concentration juste sous un seuil suggère un fractionnement",
             "Seuils : 5 000 DH par jour et par fournisseur pour la déduction des charges payées en espèces (CGI art. 11-II) ; "
             "encaissements en espèces (CGI art. 193)", "", "Regrouper par fournisseur et par jour ; obtenir les pièces", sous5 + sous20)

    # B8 cohérence des cycles
    if not motif_partiel:
        _cycles(gl, lignes, ecr, bal, test)

    # =============================================================== C statistiques
    bf = benford([max(l.debit, l.credit) for l in lignes if max(l.debit, l.credit) >= 10])
    if bf["n"] >= R.s("benford_minimum") and bf["verdict1"] == "non-conformité":
        pics = ", ".join(f"{d} ({p * 100:.1f} % au lieu de {a * 100:.1f} %)" for d, _, p, a, _ in bf["pics2"][:5])
        test("C1", "C", "attention", "Distribution des montants éloignée de la loi de Benford",
             f"{bf['conclusion']}. Montants commençant par {pics or '—'} surreprésentés",
             "Signal statistique, pas une preuve : montants fabriqués, seuils d'autorisation, ou activité à prix fixes", "", "",
             "Examiner les montants qui commencent par les chiffres surreprésentés (feuille Benford)", montant=None)
    elif bf["n"] >= R.s("benford_minimum"):
        pics = ", ".join(f"{d} ({p * 100:.1f} % au lieu de {a * 100:.1f} %)" for d, _, p, a, _ in bf.get("pics2", [])[:5])
        test("C1", "C", "information", "Loi de Benford", bf["conclusion"] + (f". Deux premiers chiffres surreprésentés : {pics}"
             if pics else ""), "Le test sur les deux premiers chiffres demande beaucoup de montants : signal faible", "", "",
             "Examiner les montants concernés si le premier chiffre est lui aussi hors norme", montant=None)
    # C2 valeurs extrêmes par compte (méthode robuste : médiane et écart absolu médian)
    par = defaultdict(list)
    for e in ecr:
        for l in e.lignes:
            n = chiffres(l.compte)
            # frais bancaires, impôts et taxes : montants hétérogènes par nature, un écart n'y signifie rien
            if n[:1] in ("6", "7") and not n.startswith(("6114", "6124", "713", "619", "639", "659", "6147", "616")):
                par[l.compte].append((e, max(l.debit, l.credit)))
    ext = []
    for c, xs in par.items():
        if len(xs) < R.s("extreme_lignes_minimum"):
            continue
        xs = [(e, v) for e, v in xs if v > 0]
        logs = [math.log(v) for _, v in xs]
        if len(logs) < R.s("extreme_lignes_minimum"):
            continue
        med = median(logs)
        mad = median(abs(x - med) for x in logs)
        if mad <= 0:
            continue
        for e, v in xs:
            zr = 0.6745 * (math.log(v) - med) / mad
            if zr > R.s("extreme_z") and v > R.s("extreme_ratio") * math.exp(med):
                ext.append((e, f"{c} : {fr(v)} pour un montant habituel de {fr(math.exp(med))}", v))
    if ext:
        test("C2", "C", "attention", "Montants extrêmes par compte",
             f"{len(ext)} ligne(s) très au-dessus des montants habituels de leur compte (écart robuste supérieur à 3,5 sur l'échelle logarithmique)",
             "Opération exceptionnelle, erreur de saisie (zéro de trop) ou mauvaise imputation",
             "Charge exceptionnelle à justifier (CGI art. 11-I)", "", "Obtenir la pièce", sorted(ext, key=lambda x: -x[2]))
    # C3 ruptures mensuelles
    rupt = []
    P = profil(gl, exercice)
    for fam, lib in (("ventes", "Ventes"), ("achats", "Achats"), ("externes", "Charges externes"), ("personnel", "Personnel")):
        vals = [(m["mois"], m.get(fam, 0.0)) for m in P["mois"] if annee is None or debut_ex <= dt.date(m["cle"][0], m["cle"][1], 1) <= fin]
        actifs = [v for _, v in vals if abs(v) > TOL]
        if len(actifs) < 6:
            continue
        med = median(actifs)
        for mois, v in vals:
            if med > 0 and (v > R.s("mois_haut") * med or (v < R.s("mois_bas") * med)):
                rupt.append((None, f"{lib}, {mois} : {fr(v)} pour une médiane mensuelle de {fr(med)}", v))
    if rupt:
        test("C3", "C", "information", "Mois hors tendance",
             "Mois dont le montant s'écarte fortement de la médiane mensuelle (plus de 2,5 fois ou moins de 0,3 fois)",
             "Saisonnalité, opération exceptionnelle, ou rattachement au mauvais mois (séparation des périodes)",
             "Chiffre d'affaires mensuel à rapprocher des déclarations de TVA du mois (CGI art. 108, 110)", "",
             "Expliquer chaque écart avec la direction", rupt)

    # =============================================================== D séparation des exercices
    if annee:
        for fam, prefs, cote, lib in (("ventes", ("711", "712"), "credit", "Ventes"),
                                      ("achats", ("611", "612", "613", "614"), "debit", "Achats et charges externes")):
            hors = ("6114", "6124", "6147")
            tot = sum(getattr(l, cote) for l in lignes if chiffres(l.compte).startswith(prefs)
                      and not chiffres(l.compte).startswith(hors) and l.date and debut_ex <= l.date <= fin)
            der = [(e, l) for e in ecr for l in e.lignes if e.date and j5 <= e.date <= fin
                   and chiffres(l.compte).startswith(prefs) and not chiffres(l.compte).startswith(hors)]
            der.sort(key=lambda x: -getattr(x[1], cote))
            m = sum(getattr(l, cote) for _, l in der)
            if tot > 0 and m > R.s("cloture_facteur") * tot * nj / 365:
                test("D1", "D", "attention", f"{lib} concentrées sur les derniers jours de l'exercice",
                     f"{fr(m)} enregistrés du {j5:%d/%m} au {fin:%d/%m/%Y}, soit {m / tot * 100:.1f} % de l'exercice pour 1,4 % des jours",
                     "Risque de rattachement à l'exercice (CGNC, principe de spécialisation des exercices) : livraison ou service rendu après la clôture ?",
                     "Chiffre d'affaires ou charges déplacés d'un exercice à l'autre", "",
                     "Rapprocher les factures des bons de livraison et des pièces du mois suivant la clôture",
                     [(e, f"{l.compte} {fr(getattr(l, cote))}", getattr(l, cote)) for e, l in der if getattr(l, cote) > TOL])
        od_fin = [(e, e.libelle, e.montant) for e in ecr if e.role == "operations_diverses" and e.date
                  and fin - dt.timedelta(days=int(R.s("od_cloture_jours")) - 1) <= e.date <= fin and any(chiffres(l.compte)[:1] in ("6", "7") for l in e.lignes)
                  and not any(chiffres(l.compte).startswith(("28", "29", "39", "15", "45", "49", "59", "3491", "4491", "3427", "4417", "6114", "6124", "713"))
                              for l in e.lignes)]
        if od_fin:
            test("D2", "D", "attention", "Écritures manuelles de résultat des derniers jours",
                 f"{len(od_fin)} opération(s) diverse(s) des 3 derniers jours de l'exercice touchant le résultat, hors inventaire courant "
                 "(amortissements, provisions, stocks, régularisations)",
                 "Ajustements de dernière minute : à justifier un par un", "Résultat fiscal à vérifier", "",
                 "Obtenir la justification de chaque écriture", od_fin)
        janv = [(e, f"{l.compte} {fr(l.debit)}", l.debit) for e in ecr if e.date and (e.date.year, e.date.month) == (debut_ex.year, debut_ex.month)
                for l in e.lignes if chiffres(l.compte).startswith(("711", "712")) and l.debit > TOL]
        if janv:
            test("D3", "D", "information", "Avoirs sur ventes le premier mois de l'exercice",
                 f"{len(janv)} annulation(s) de ventes en {debut_ex:%m/%Y} : elles peuvent concerner des ventes de l'exercice précédent",
                 "Si la vente annulée date de l'exercice précédent, le produit de cet exercice était surévalué",
                 "Rectification possible de l'exercice précédent", "", "Rapprocher chaque avoir de la facture d'origine", janv)

    # =============================================================== E tiers
    _tests_tiers(gl, lignes, ecr, test)

    # =============================================================== écritures à examiner
    niv = {"élevé": 2, "moyen": 1}
    ecritures = []
    for cle, liste in occ.items():
        e = par_cle[cle]
        nat = 0
        for l in e.lignes:
            n = chiffres(l.compte)
            for p, lv in nature:
                if n.startswith(p):
                    nat = max(nat, niv.get(lv, 0))
                    break
        refs_ = sorted({r for r, *_ in liste})
        score = max(GRAVITES[g] for _, g, _, _ in liste) + nat + (len(refs_) - 1)
        # écart d'arrondi : une régularisation de moins de 10 DH reste listée, en fin de classement, sauf si elle
        # déséquilibre l'écriture
        if e.montant < R.s("arrondi") and "A1" not in refs_:
            score = min(score, 1)
        ecritures.append({"score": score, "journal": e.journal, "piece": e.piece, "date": e.date, "libelle": e.libelle,
                          "debits": ", ".join(sorted({l.compte for l in e.debits})),
                          "credits": ", ".join(sorted({l.compte for l in e.credits})), "montant": e.montant,
                          "tests": ", ".join(refs_), "detail": " ; ".join(dict.fromkeys(f"{t} ({d})" for _, _, t, d in liste)),
                          "nature": nat})
    # décisions du réviseur reprises d'un audit précédent : l'écriture reste listée, après les autres
    nb_revues = 0
    for x in ecritures:
        x["revue"] = (revues or {}).get(cle_revue(x["journal"], x["piece"], x["date"], x["montant"]), "")
        nb_revues += bool(x["revue"])
    ecritures.sort(key=lambda x: (bool(x["revue"]), -x["score"], -x["montant"]))
    tests.sort(key=lambda t: (-GRAVITES[t["gravite"]], t["ref"]))
    if gl_n1 is not None and not motif_partiel:
        _comparer_n1(gl, gl_n1, test)
        tests.sort(key=lambda t: (-GRAVITES[t["gravite"]], t["ref"]))
    return {"tests": tests, "ecritures": ecritures, "mode": mode, "annee": annee, "secteur": secteur,
            "secteur_devine": secteur_devine, "revues": nb_revues, "periode": per}


def cle_revue(journal, piece, date, montant) -> tuple:
    d = date.strftime("%Y-%m-%d") if hasattr(date, "strftime") else str(date or "").strip()[:10]
    m = re.fullmatch(r"(\d{2})/(\d{2})/(\d{4})", d)
    if m:
        d = f"{m[3]}-{m[2]}-{m[1]}"
    return (str(journal or "").strip(), str(piece or "").strip(), d, round(float(montant or 0), 2))


def lire_revues(chemin: str) -> dict:
    """Décisions du réviseur saisies dans la feuille « Écritures à examiner » d'un classeur d'audit précédent
    (colonne « Décision du réviseur »). Rend {clé d'écriture: décision}."""
    import openpyxl
    wb = openpyxl.load_workbook(chemin, read_only=True, data_only=True)
    if "Écritures à examiner" not in wb.sheetnames:
        raise SystemExit(f"{chemin} : feuille « Écritures à examiner » introuvable. Indiquez un classeur de revue établi précédemment.")
    out, cols = {}, None
    for ligne in wb["Écritures à examiner"].iter_rows(values_only=True):
        if cols is None:
            noms = [str(c or "").strip() for c in ligne]
            if "Journal" in noms and "Décision du réviseur" in noms:
                cols = {n: noms.index(n) for n in ("Journal", "Pièce", "Date", "Montant", "Décision du réviseur")}
            continue
        dec = ligne[cols["Décision du réviseur"]] if cols["Décision du réviseur"] < len(ligne) else None
        if dec not in (None, ""):
            out[cle_revue(ligne[cols["Journal"]], ligne[cols["Pièce"]], ligne[cols["Date"]], ligne[cols["Montant"]])] = str(dec).strip()
    if cols is None:
        raise SystemExit(f"{chemin} : colonne « Décision du réviseur » introuvable (classeur produit par une version antérieure à 0.5.0).")
    return out


def _comparer_n1(gl: GrandLivre, g1: GrandLivre, test) -> None:
    """Groupe F : ce qui change par rapport au grand livre de l'exercice précédent."""
    def mouvements(g):
        an = g.a_nouveaux()
        m = defaultdict(float)
        for l in g.lignes:
            if l.journal not in an:
                m[l.compte] += l.debit - l.credit
        return m, an
    m0, an0 = mouvements(gl)
    m1, an1 = mouvements(g1)
    seuil = R.s("n1_variation")
    # F1 comptes de gestion dont le mouvement net varie fortement
    var = []
    for c in sorted(set(m0) | set(m1)):
        n = chiffres(c)
        if n[:1] not in ("6", "7") or n.startswith(("6114", "6124", "713")):
            continue
        a, b = m0.get(c, 0.0), m1.get(c, 0.0)
        if abs(b) > TOL and abs(a) > TOL and abs(a - b) > seuil * abs(b):
            var.append((None, f"{c} {gl.libelles.get(c, '')[:30]} : {fr(abs(a))} contre {fr(abs(b))} ({(abs(a) - abs(b)) / abs(b) * 100:+.0f} %)", abs(a - b)))
    var.sort(key=lambda x: -x[2])
    if var:
        test("F1", "F", "information", "Comptes de gestion en forte variation par rapport à N-1",
             f"{len(var)} compte(s) de charges ou de produits dont le mouvement varie de plus de {seuil * 100:.0f} %",
             "Une variation forte s'explique (activité, prix, reclassement) ou révèle une erreur d'imputation ou de rattachement ; "
             "permanence des méthodes (CGNC, principes comptables)",
             "", "", "Obtenir l'explication de chaque variation", var, montant=None)
    # F2, F3 comptes de gestion nouveaux ou disparus
    nouv = [(None, f"{c} {gl.libelles.get(c, '')[:30]} : {fr(abs(m0[c]))}", abs(m0[c])) for c in sorted(m0)
            if chiffres(c)[:1] in ("6", "7") and abs(m0[c]) > TOL and abs(m1.get(c, 0.0)) <= TOL]
    disp = [(None, f"{c} {g1.libelles.get(c, '')[:30]} : {fr(abs(m1[c]))} en N-1", abs(m1[c])) for c in sorted(m1)
            if chiffres(c)[:1] in ("6", "7") and abs(m1[c]) > TOL and abs(m0.get(c, 0.0)) <= TOL]
    if nouv:
        test("F2", "F", "information", "Comptes de gestion nouveaux", f"{len(nouv)} compte(s) mouvementé(s) cette année et pas en N-1",
             "Nouvelle nature d'opération, ou changement d'imputation", "", "", "Vérifier la nature des opérations et l'imputation",
             sorted(nouv, key=lambda x: -x[2]), montant=None)
    if disp:
        test("F3", "F", "information", "Comptes de gestion disparus", f"{len(disp)} compte(s) mouvementé(s) en N-1 et plus cette année",
             "Charge ou produit récurrent qui n'apparaît plus : oubli, reclassement ou fin de contrat", "", "",
             "Vérifier que les charges récurrentes (loyer, assurance, abonnements, redevances) sont toutes enregistrées",
             sorted(disp, key=lambda x: -x[2]), montant=None)
    # F4 tiers nouveaux qui pèsent lourd
    part = R.s("n1_tiers_part")
    for pref, cote, lib in (("441", "credit", "fournisseur"), ("342", "debit", "client")):
        def volume(g, an):
            v = defaultdict(float)
            for l in g.lignes:
                if l.journal not in an and chiffres(l.compte).startswith(pref) and _tiers(l.compte):
                    v[l.compte] += getattr(l, cote)
            return v
        v0, v1 = volume(gl, an0), volume(g1, an1)
        tot = sum(v0.values())
        noms1 = {norm(g1.libelles.get(c, "")) for c in v1 if g1.libelles.get(c)}
        gros = [(None, f"{c} {gl.libelles.get(c, '')[:30]} : {fr(v)} ({v / tot * 100:.0f} % des {lib}s)", v) for c, v in v0.items()
                if tot > 0 and v > part * tot and c not in v1 and norm(gl.libelles.get(c, "")) not in noms1]
        if gros:
            test("F4", "F", "attention", f"Nouveau {lib} important",
                 f"{len(gros)} {lib}(s) absent(s) du grand livre N-1 et pesant plus de {part * 100:.0f} % du total de l'année",
                 "Un tiers nouveau et important appelle une prise de connaissance : réalité, contrat, conditions",
                 "Factures régulières à obtenir (CGI art. 146)" if pref == "441" else "",
                 "S'il s'agit d'un associé, d'un dirigeant ou d'une société liée : convention à autoriser ou à présenter à "
                 "l'assemblée (voir la règle « Opérations avec les associés » des risques juridiques)",
                 "Obtenir le contrat et identifier le tiers et ses dirigeants", sorted(gros, key=lambda x: -x[2]), montant=None)
    # F5 poids des opérations diverses
    def part_od(g, an):
        od = {j for j, p in g.journaux.items() if p["role"] == "operations_diverses"}
        tot = sum(l.debit for l in g.lignes if l.journal not in an) or 1
        return sum(l.debit for l in g.lignes if l.journal in od) / tot
    p0, p1 = part_od(gl, an0), part_od(g1, an1)
    if p0 > 1.5 * p1 and p0 - p1 > 0.05:
        test("F5", "F", "attention", "Poids des opérations diverses en hausse",
             f"Les opérations diverses pèsent {p0 * 100:.1f} % des mouvements contre {p1 * 100:.1f} % en N-1",
             "Davantage d'écritures manuelles : davantage de risques d'erreur ou d'ajustement", "", "",
             "Passer en revue les opérations diverses les plus importantes", [], montant=None)


def _cycles(gl, lignes, ecr, bal, test):
    """Cohérence entre comptes qui vont ensemble dans le CGNC."""
    def mvt(prefs, cote=None, excl=()):
        return sum((l.debit if cote == "D" else l.credit if cote == "C" else l.debit + l.credit) for l in lignes
                   if chiffres(l.compte).startswith(prefs) and not chiffres(l.compte).startswith(excl))

    def solde(prefs):
        if bal is None:
            return 0.0
        return sum(c.net for c in bal if chiffres(c.numero).startswith(prefs))

    def cyc(gravite, titre, constat, comptable, fiscal="", juridique="", diligence="", montant=None):
        test("B8", "B", gravite, titre, constat, comptable, fiscal, juridique, diligence, montant=montant)

    # cessions d'immobilisations
    p751, p651 = mvt("751", "C"), mvt("651", "D")
    sortie = mvt(("21", "22", "23", "24", "25"), "C", ("239", "2285"))
    if p751 > TOL and p651 < TOL:
        cyc("anomalie", "Produit de cession sans sortie de l'immobilisation",
            f"Produits de cession {fr(p751)} sans valeur nette comptable au 651",
            "La cession retire la valeur d'entrée et les amortissements de l'actif et porte la VNA au 651 (CGNC, rubrique 23)",
            "Plus-value surévaluée du montant de la VNA (CGI art. 9-I-C-1°) ; amortissement d'un bien sorti",
            "", "Obtenir l'acte de cession et reconstituer la sortie", p751)
    if p651 > TOL and p751 < TOL:
        cyc("attention", "Immobilisation sortie sans produit de cession",
            f"VNA de {fr(p651)} sans produit de cession",
            "Mise au rebut, destruction ou cession gratuite : à documenter",
            "Cession gratuite ou à un prix nul : libéralité possible (CGI art. 11-IV) ; TVA déduite à régulariser",
            "", "Obtenir le procès-verbal de mise au rebut ou l'acte", p651)
    if sortie > TOL and p651 < TOL and p751 < TOL:
        cyc("attention", "Immobilisations créditées sans cession ni VNA",
            f"{fr(sortie)} au crédit des comptes d'immobilisations sans passage par 651 ni 751",
            "Reclassement entre comptes, ou sortie mal comptabilisée", "Plus ou moins-value non dégagée", "",
            "Identifier les écritures au crédit des immobilisations", sortie)
    # paie
    sal = mvt("6171", "D")
    if sal > TOL:
        if mvt("4441", "C") < TOL and mvt("6174", "D") < TOL:
            cyc("anomalie", "Salaires sans cotisations CNSS", f"Rémunérations {fr(sal)} sans cotisation constatée (4441, 6174)",
                "Les charges sociales accompagnent les rémunérations", "",
                "Déclaration et versement des cotisations CNSS obligatoires (régime de sécurité sociale)",
                "Obtenir les bordereaux CNSS", sal)
        if mvt(("4457", "4452"), "C") < TOL:
            cyc("attention", "Salaires sans retenue d'IR comptabilisée",
                f"Rémunérations {fr(sal)} sans aucun crédit des comptes d'impôts à payer (4452, 4457)",
                "La retenue d'IR sur salaires doit apparaître dans un compte de l'État",
                "Retenue à la source de l'IR sur chaque paiement (voir la feuille des risques fiscaux)", "",
                "Obtenir les états de paie et les déclarations d'IR", sal)
    # TVA facturée
    ventes_e = [e for e in ecr if any(chiffres(l.compte).startswith(("711", "712")) and l.credit > TOL for l in e.lignes)]
    sans_tva = [e for e in ventes_e if not any(chiffres(l.compte).startswith("4455") for l in e.lignes)]
    if ventes_e and sans_tva and len(sans_tva) < len(ventes_e):
        cyc("attention", "Ventes sans TVA facturée",
            f"{len(sans_tva)} écriture(s) de vente sur {len(ventes_e)} sans ligne de TVA facturée (4455)",
            "Ventes exonérées, à l'export, ou TVA oubliée",
            "Exonération à justifier ligne par ligne (attestations, documents d'export) ; à défaut TVA due (CGI art. 108)", "",
            "Identifier la nature de chaque vente sans TVA", sum(e.montant for e in sans_tva))
    liquidee = sum(l.debit for e in ecr for l in e.lignes if chiffres(l.compte).startswith("4455")
                   and not any(chiffres(x.compte).startswith("342") for x in e.lignes))
    if mvt("4455", "C") > TOL and liquidee < TOL:
        cyc("attention", "TVA facturée jamais liquidée", "La TVA facturée (4455) n'est jamais soldée par une déclaration "
            "(ni virée à la TVA due 4456, ni imputée sur la TVA récupérable)",
            "Les déclarations de TVA ne sont pas traduites en comptabilité",
            "Rapprocher le grand livre des déclarations de TVA déposées (CGI art. 108, 110)", "",
            "Obtenir les déclarations de TVA de l'exercice")
    # dividendes et intérêts de comptes courants sans retenue
    div = [e for e in ecr if any(chiffres(l.compte).startswith("4465") and l.debit > TOL for l in e.lignes)
           and any(chiffres(l.compte).startswith("51") and l.credit > TOL for l in e.lignes)
           and not any(chiffres(l.compte).startswith("445") and l.credit > TOL for l in e.lignes)]
    if div:
        cyc("attention", "Dividendes payés sans retenue à la source dans l'écriture",
            f"{len(div)} paiement(s) de dividendes sans crédit d'un compte de l'État",
            "La retenue sur dividendes doit être constatée au paiement",
            "Retenue à la source sur les dividendes, versée dans le mois suivant (voir la feuille des risques fiscaux)",
            "Distribution conforme à la décision de l'assemblée", "Vérifier le calcul et le versement de la retenue",
            sum(e.montant for e in div))
    cca = [e for e in ecr if any(chiffres(l.compte).startswith("63114") and l.debit > TOL for l in e.lignes)
           and not any(chiffres(l.compte).startswith("445") for l in e.lignes)]
    if cca:
        cyc("attention", "Intérêts de comptes courants sans retenue à la source",
            f"{len(cca)} écriture(s) d'intérêts servis aux associés sans compte de l'État",
            "La retenue s'enregistre au moment où les intérêts sont servis",
            "Retenue de 20 % (10 % si non résident) ; intérêts déductibles dans les limites légales (CGI, voir la feuille des risques fiscaux)",
            "Convention avec l'associé (loi 5-96 art. 64 ; loi 17-95 art. 56)", "Obtenir la convention et le calcul",
            sum(e.montant for e in cca))
    # amortissements, stocks, régularisations
    if bal is not None:
        brut = solde(("22", "23")) - solde("2285") - solde("239")
        if brut > 1000 and mvt(("619", "659"), "D") < TOL:
            cyc("anomalie", "Aucune dotation aux amortissements",
                f"Immobilisations brutes {fr(brut)} et aucune dotation aux amortissements dans le grand livre",
                "Les dotations sont souvent passées en fin d'exercice : vérifier qu'elles n'ont pas été omises",
                "Un amortissement non comptabilisé est définitivement perdu (CGI art. 10-I-F-1°-b)", "",
                "Obtenir le tableau des amortissements", brut)
        stock = solde(("31", "32", "33"))
        if stock > TOL and mvt(("6114", "6124", "713")) < TOL and mvt(("611", "612"), "D", ("6114", "6124")) > TOL:
            cyc("attention", "Stocks sans variation comptabilisée",
                f"Stocks au bilan {fr(stock)} et achats dans l'exercice, sans aucune écriture de variation de stocks",
                "L'inventaire de clôture se traduit par la variation de stocks (fiche 6114)",
                "Résultat faussé de la variation non constatée (CGI art. 8-I)", "", "Obtenir l'inventaire physique", stock)
    q4 = mvt(("6131", "6134"), "D")
    if q4 > TOL and mvt("3491", "D") < TOL:
        cyc("information", "Aucune charge constatée d'avance",
            f"Loyers et primes d'assurance {fr(q4)} et aucune charge constatée d'avance (3491)",
            "Une prime ou un loyer payé d'avance pour une période qui déborde la clôture se rattache en partie à l'exercice suivant (CGNC, 3491)",
            "Charge de l'exercice suivant déduite trop tôt", "", "Revoir les contrats d'assurance et de bail")
    if mvt(("6311",), "D") > TOL and solde(("14", "55")) > -TOL and mvt(("14",)) < TOL:
        cyc("information", "Intérêts sans emprunt", "Intérêts comptabilisés alors qu'aucun emprunt ni crédit de trésorerie n'apparaît",
            "Nature des intérêts à vérifier (agios, crédit fournisseur, compte courant)", "Déductibilité selon la nature", "",
            "Obtenir les relevés et contrats")
    an = gl.a_nouveaux()
    ouv = defaultdict(float)
    for l in gl.lignes:
        if l.journal in an and chiffres(l.compte).startswith(("3491", "4491", "3427", "4417")):
            ouv[chiffres(l.compte)[:4]] += l.debit - l.credit
    for c, v in ouv.items():
        if abs(v) > TOL and mvt(c, "C" if v > 0 else "D") < TOL:
            cyc("attention", f"Régularisation d'ouverture {c} non contre-passée",
                f"Le compte {c} porte {fr(abs(v))} à l'ouverture et n'est pas contre-passé dans l'exercice",
                "Les régularisations de clôture sont contre-passées à l'ouverture de l'exercice suivant (CGNC, 342 et 349)",
                "Charge ou produit compté deux fois ou jamais", "", "Contre-passer et vérifier", abs(v))


def _tests_tiers(gl, lignes, ecr, test):
    an = gl.a_nouveaux()
    comptes = {l.compte for l in gl.lignes if _tiers(l.compte)}
    if len(comptes) < 2:
        return
    formes = re.compile(r"\b(sarl|sa|sas|ste|societe|stes|ets|etablissements|au|s a r l|s a|cie|group|groupe)\b")

    def nom(c):
        lib = gl.libelles.get(c, "")
        return re.sub(r"\s+", " ", formes.sub(" ", norm(lib))).strip()

    cl = defaultdict(set)
    fo = defaultdict(set)
    for c in comptes:
        k = nom(c)
        if len(k) < 3:
            continue
        (cl if chiffres(c).startswith("342") else fo)[k].add(c)
    both = [(None, f"« {k} » : client {', '.join(sorted(cl[k]))} et fournisseur {', '.join(sorted(fo[k]))}", 0)
            for k in cl if k in fo]
    if both:
        test("E1", "E", "attention", "Tiers à la fois client et fournisseur",
             f"{len(both)} tiers apparaissent à la fois en clients et en fournisseurs",
             "Risque de compensation non documentée entre créance et dette (CGNC, principe de clarté)",
             "Opérations réciproques : prix à comparer au prix normal (CGI art. 11-IV, 213-II)",
             "Si le tiers est lié à un associé ou un dirigeant : convention réglementée (loi 17-95 art. 56 ; loi 5-96 art. 64)",
             "Obtenir les contrats et vérifier les compensations", both, montant=None)

    # soldes par tiers et paiements en espèces
    solde = defaultdict(float)
    mouv = defaultdict(list)
    for l in gl.lignes:
        if l.compte in comptes:
            solde[l.compte] += l.debit - l.credit
            if l.journal not in an:
                mouv[l.compte].append(l)
    inv = [(None, f"{c} {gl.libelles.get(c, '')} : {'créditeur' if v < 0 else 'débiteur'} de {fr(abs(v))}", abs(v))
           for c, v in sorted(solde.items()) if (chiffres(c).startswith("342") and v < -TOL) or (chiffres(c).startswith("441") and v > TOL)]
    if inv:
        test("E2", "E", "information", "Tiers dont le solde est de sens inverse",
             f"{len(inv)} client(s) créditeur(s) ou fournisseur(s) débiteur(s) à la clôture",
             "Avances, avoirs non imputés ou paiements en double : à reclasser au bilan (clients créditeurs en 4421, fournisseurs débiteurs en 3411)",
             "", "", "Obtenir le détail et reclasser", inv)

    occas = []
    for c, ls in mouv.items():
        if not chiffres(c).startswith("441") or any(l.journal in an for l in gl.lignes if l.compte == c):
            continue
        fact = [l for l in ls if l.credit > TOL]
        ds = [l.date for l in ls if l.date]
        if 1 <= len(fact) <= 2 and ds and (max(ds) - min(ds)).days <= 60 and abs(solde[c]) <= TOL:
            esp = any(chiffres(x.compte).startswith("516") for e in ecr for x in e.lignes if any(y.compte == c for y in e.lignes))
            occas.append((None, f"{c} {gl.libelles.get(c, '')} : {fr(sum(l.credit for l in fact))}{', payé en espèces' if esp else ''}",
                          sum(l.credit for l in fact)))
    if occas:
        test("E3", "E", "information", "Fournisseurs occasionnels",
             f"{len(occas)} fournisseur(s) apparu(s), facturé(s) au plus deux fois et soldé(s) en moins de 60 jours",
             "Fournisseurs ponctuels : réalité de la prestation à vérifier par sondage",
             "Facture régulière exigée ; fournisseur défaillant ou fictif : charge et TVA rejetées (CGI art. 11-I, 146)", "",
             "Vérifier l'identifiant fiscal et la facture", occas)

    esp = defaultdict(float)
    det = defaultdict(list)
    for e in ecr:
        cai = sum(l.credit for l in e.lignes if chiffres(l.compte).startswith("516"))
        if cai <= TOL or not e.date:
            continue
        for l in e.lignes:
            if l.compte in comptes and chiffres(l.compte).startswith("441") and l.debit > TOL:
                esp[(l.compte, e.date)] += min(l.debit, cai)
                det[(l.compte, e.date)].append(e)
    trop = [(det[k][0], f"{k[0]} {gl.libelles.get(k[0], '')} le {k[1]} : {fr(v)} en {len(det[k])} paiement(s)", v)
            for k, v in esp.items() if v > R.s("especes_fournisseur")]
    if trop:
        test("E4", "E", "anomalie", "Fournisseurs payés en espèces au-delà de 5 000 DH par jour",
             f"{len(trop)} cas d'un même fournisseur payé en espèces pour plus de 5 000 DH le même jour (paiements fractionnés compris)",
             "Paiements en espèces importants", "Charge et TVA non déductibles au-delà de 5 000 DH par jour et par fournisseur (CGI art. 11-II, 106-II)",
             "", "Obtenir les pièces ; réintégrer la charge et reverser la TVA déduite", trop)
