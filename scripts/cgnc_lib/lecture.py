"""Lecture d'une balance générale ou d'un grand livre, quel que soit le logiciel d'origine.

Rien ne dépend du nom des colonnes exact, du nom des journaux ni de la longueur des comptes :
- les colonnes sont reconnues par mots-clés puis vérifiées par l'arithmétique ;
- le rôle des journaux (à-nouveaux, banque, achats...) est déduit de leur contenu ;
- en cas de doute, la disposition peut être imposée (paramètre `colonnes`).
"""
from __future__ import annotations

import csv
import datetime as dt
import os
import re
import unicodedata
from collections import defaultdict
from dataclasses import dataclass, field

from .plan import chiffres

TOL = 0.01


# ------------------------------------------------------------------ outils
def norm(v) -> str:
    s = "" if v is None else str(v)
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]+", " ", s.lower()).strip()


def nombre(v) -> float:
    if v is None or v == "":
        return 0.0
    if isinstance(v, bool):
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(" ", "").replace(" ", "").replace(" ", "")
    if not s or s in "-–":
        return 0.0
    neg = (s.startswith("(") and s.endswith(")")) or s.endswith("-") or s.startswith("-")
    s = s.strip("()-+")
    s = re.sub(r"[^0-9.,]", "", s)
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".") if re.search(r",\d{1,2}$", s) or s.count(",") == 1 else s.replace(",", "")
    try:
        x = float(s)
    except ValueError:
        return 0.0
    return -x if neg else x


def une_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if v is None or isinstance(v, (int, float)):
        return None
    s = str(v).strip()
    # tri rapide : une date écrite en texte a 6 à 19 caractères, commence par un chiffre et porte un séparateur
    if not 6 <= len(s) <= 19 or not s[0].isdigit() or not any(c in s for c in "/-."):
        return None
    try:
        return _DATES[s]
    except KeyError:
        pass
    r = None
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%d/%m/%y", "%d.%m.%Y", "%Y/%m/%d", "%Y-%m-%d %H:%M:%S"):
        try:
            r = dt.datetime.strptime(s, fmt).date()
            break
        except ValueError:
            continue
    if len(_DATES) < 100000:
        _DATES[s] = r
    return r


_DATES: dict = {}


def _lettre_vers_index(c: str) -> int:
    c = c.strip().upper()
    if c.isdigit():
        return int(c) - 1
    n = 0
    for ch in c:
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def _convertir_xls(chemin: str) -> str:
    """Convertit un classeur .xls en .xlsx dans un dossier temporaire, avec Excel (Windows) ou LibreOffice.
    Sans l'un ni l'autre, dit quoi faire. La bibliothèque xlrd, si elle est installée, évite cette conversion."""
    import shutil
    import subprocess
    import tempfile
    dossier = tempfile.mkdtemp(prefix="cgnc_xls_")
    cible = os.path.join(dossier, os.path.splitext(os.path.basename(chemin))[0] + ".xlsx")
    src = os.path.abspath(chemin)
    if os.name == "nt" and shutil.which("powershell"):
        script = ("$e = New-Object -ComObject Excel.Application; $e.Visible = $false; $e.DisplayAlerts = $false; "
                  "try { $w = $e.Workbooks.Open($env:CGNC_SRC, 0, $true); $w.SaveAs($env:CGNC_DST, 51); $w.Close($false) } "
                  "finally { $e.Quit() }")
        try:
            subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", script], check=True, timeout=300,
                           capture_output=True, env={**os.environ, "CGNC_SRC": src, "CGNC_DST": cible})
        except (subprocess.SubprocessError, OSError):
            pass
        if os.path.exists(cible):
            return cible
    office = shutil.which("soffice") or shutil.which("libreoffice")
    if office:
        try:
            subprocess.run([office, "--headless", "--convert-to", "xlsx", "--outdir", dossier, src], check=True, timeout=300,
                           capture_output=True)
        except (subprocess.SubprocessError, OSError):
            pass
        if os.path.exists(cible):
            return cible
    raise SystemExit("Fichier .xls (ancien format Excel) : pour le lire, installez la bibliothèque xlrd (pip install xlrd), "
                     "ou Excel ou LibreOffice sur ce poste, ou enregistrez le fichier en .xlsx.")


def lire_tableau(chemin: str, feuille: str | None = None) -> tuple[list[list], str, list[str]]:
    """Retourne (lignes, feuille retenue, feuilles disponibles)."""
    ext = os.path.splitext(chemin)[1].lower()
    if ext in (".csv", ".txt", ".tsv"):
        with open(chemin, "rb") as fichier:
            brut = fichier.read()
        for enc in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                texte = brut.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        try:
            dialecte = csv.Sniffer().sniff(texte[:5000], delimiters=";,\t|")
        except csv.Error:
            dialecte = csv.excel
            dialecte.delimiter = ";"
        return [list(r) for r in csv.reader(texte.splitlines(), dialecte)], "", []
    if ext == ".xls":
        try:
            import xlrd
        except ImportError:
            chemin = _convertir_xls(chemin)
        else:
            cl = xlrd.open_workbook(chemin)
            noms = cl.sheet_names()
            fe = cl.sheet_by_name(feuille) if feuille else max(cl.sheets(), key=lambda w: w.nrows * w.ncols)
            lignes = []
            for r in range(fe.nrows):
                ligne = []
                for c in fe.row(r):
                    if c.ctype == xlrd.XL_CELL_DATE:
                        try:
                            ligne.append(xlrd.xldate_as_datetime(c.value, cl.datemode))
                        except Exception:
                            ligne.append(c.value)
                    else:
                        ligne.append(None if c.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK) else c.value)
                lignes.append(ligne)
            return lignes, fe.name, noms
    import openpyxl

    wb = openpyxl.load_workbook(chemin, read_only=True, data_only=True)
    noms = wb.sheetnames
    if feuille:
        ws = wb[feuille]
    else:  # la feuille la plus fournie
        ws = max(wb.worksheets, key=lambda w: (w.max_row or 0) * (w.max_column or 0))
    return [list(r) for r in ws.iter_rows(values_only=True)], ws.title, noms


# ------------------------------------------------------------------ en-têtes
CLES = {
    "compte": ("compte", "cpte", "numero", "n compte", "code", "account", "no compte", "num"),
    "libelle": ("intitule", "libelle", "designation", "nom", "description", "label"),
    "debit": ("debit", "debiteur", "deb"),
    "credit": ("credit", "crediteur", "cred"),
    "solde": ("solde", "balance"),
    "date": ("date",),
    "journal": ("journal", "jnl", "code journal", "jal", "code j", "cj", "c j", "code jal", "code jnl"),
    "piece": ("piece", "n piece", "num piece", "document", "ecriture", "folio"),
    "contrepartie": ("c partie", "contrepartie", "contre partie", "cpartie"),
    "lettrage": ("lettrage", "lettre", "let"),
    "montant": ("montant", "amount"),
    "sens": ("sens", "d c", "dc"),
}
GROUPES = {
    "ouverture": ("debut", "ouverture", "initial", "a nouveau", "anouveau", "report", "anterieur", "n 1"),
    "mouvement": ("mouvement", "mvt", "periode", "exercice"),
    "cumul": ("cumul", "total", "totaux"),
    "cloture": ("fin", "cloture", "final", "solde"),
}


def _role(cellule: str) -> str | None:
    c = norm(cellule)
    if not c:
        return None
    mots = c.split()
    if c.startswith("libelle"):
        return "libelle"   # « Libellé écriture » n'est pas un numéro d'écriture
    # ordre : les rôles les plus spécifiques d'abord
    for role in ("contrepartie", "debit", "credit", "journal", "piece", "lettrage", "date", "libelle",
                 "sens", "montant", "solde", "compte"):
        for cle in CLES[role]:
            if cle == c or cle in mots or (len(cle) > 4 and cle in c):
                if role == "compte" and any(x in c for x in ("contre", "c partie")):
                    continue
                return role
    return None


def trouver_entete(lignes: list[list]) -> int:
    meilleur, score_max = -1, 0
    for i, ligne in enumerate(lignes[:60]):
        roles = [_role(c) for c in ligne]
        s = len({r for r in roles if r})
        if "compte" in roles and s >= 2 and s > score_max:
            meilleur, score_max = i, s
    if meilleur < 0:
        for i, ligne in enumerate(lignes[:60]):
            roles = {_role(c) for c in ligne}
            if {"debit", "credit"} <= roles:
                return i
    return meilleur


def _groupe(texte: str) -> str | None:
    c = norm(texte)
    for g, cles in GROUPES.items():
        if any(k in c for k in cles):
            return g
    return None


# ------------------------------------------------------------------ modèle
@dataclass
class Compte:
    numero: str
    libelle: str = ""
    od: float = 0.0  # ouverture débit
    oc: float = 0.0
    md: float = 0.0  # mouvements de l'exercice
    mc: float = 0.0
    sd: float = 0.0  # solde de clôture
    sc: float = 0.0

    @property
    def net(self) -> float:  # > 0 : débiteur
        return round(self.sd - self.sc, 2)

    @property
    def net_ouv(self) -> float:
        return round(self.od - self.oc, 2)


@dataclass
class Balance:
    comptes: dict[str, Compte] = field(default_factory=dict)
    notes: list[str] = field(default_factory=list)
    disposition: dict = field(default_factory=dict)
    mouvements_estimes: bool = False
    ouverture_connue: bool = True

    def __iter__(self):
        return iter(sorted(self.comptes.values(), key=lambda c: c.numero))

    def somme(self, prefixes, attr="net") -> float:
        if isinstance(prefixes, str):
            prefixes = (prefixes,)
        return round(sum(getattr(c, attr) for c in self.comptes.values()
                         if chiffres(c.numero).startswith(tuple(prefixes))), 2)


def _solde_vers_dc(net: float) -> tuple[float, float]:
    return (round(net, 2), 0.0) if net >= 0 else (0.0, round(-net, 2))


def lire_balance(chemin: str, feuille: str | None = None, colonnes: dict | None = None,
                 ligne_entete: int | None = None) -> Balance:
    lignes, feuille_lue, _ = lire_tableau(chemin, feuille)
    bal = Balance()
    if colonnes:  # disposition imposée : {"compte":"A","libelle":"B","od":"C",...}
        idx = {k: _lettre_vers_index(v) for k, v in colonnes.items()}
        debut = ligne_entete or 1
        paires_roles = None
    else:
        h = (ligne_entete - 1) if ligne_entete else trouver_entete(lignes)
        if h < 0:
            raise SystemExit("En-tête introuvable : précisez la disposition avec --colonnes.")
        entete = lignes[h]
        roles = [_role(c) for c in entete]
        if "compte" not in roles:
            raise SystemExit("Colonne des comptes introuvable : précisez --colonnes.")
        idx = {"compte": roles.index("compte")}
        if "libelle" in roles:
            idx["libelle"] = roles.index("libelle")
        # en-tête de groupe éventuel sur la ligne du dessus (cellules fusionnées : on propage)
        dessus, courant = [], None
        for c in (lignes[h - 1] if h > 0 else []):
            courant = _groupe(c) or (courant if c in (None, "") else None)
            dessus.append(courant)
        paires, i = [], 0
        while i < len(roles):
            if roles[i] == "debit" and i + 1 < len(roles) and roles[i + 1] == "credit":
                g = _groupe(entete[i]) if _groupe(entete[i]) not in (None, "cloture") or "solde" in norm(entete[i]) else None
                g = g or (dessus[i] if i < len(dessus) else None)
                paires.append((i, i + 1, g))
                i += 2
            else:
                i += 1
        solde_seul = [i for i, r in enumerate(roles) if r == "solde"]
        debut = h + 1
        paires_roles = (paires, solde_seul)

    brut = []
    for ligne in lignes[debut:]:
        if idx["compte"] >= len(ligne):
            continue
        num = str(ligne[idx["compte"]] if ligne[idx["compte"]] is not None else "").strip()
        if isinstance(ligne[idx["compte"]], float) and ligne[idx["compte"]].is_integer():
            num = str(int(ligne[idx["compte"]]))
        num = num.replace(" ", "")
        if not re.match(r"^\d{2,}", num):
            continue  # totaux, sous-titres, lignes vides
        lib = str(ligne[idx["libelle"]] or "").strip() if "libelle" in idx and idx["libelle"] < len(ligne) else ""
        if norm(lib).startswith("total"):
            continue
        brut.append((num, lib, ligne))

    def val(ligne, i):
        return nombre(ligne[i]) if i is not None and i < len(ligne) else 0.0

    if colonnes:
        for num, lib, l in brut:
            c = Compte(num, lib, *(val(l, idx.get(k)) for k in ("od", "oc", "md", "mc", "sd", "sc")))
            if "solde" in idx:
                c.sd, c.sc = _solde_vers_dc(val(l, idx["solde"]))
            bal.comptes[num] = c
        if "sd" not in idx and "solde" not in idx:
            for c in bal.comptes.values():
                c.sd, c.sc = _solde_vers_dc(c.od - c.oc + c.md - c.mc)
        bal.disposition = {"feuille": feuille_lue, "colonnes": colonnes}
    else:
        paires, solde_seul = paires_roles
        vals = [(num, lib, [(val(l, d), val(l, c)) for d, c, _ in paires], l) for num, lib, l in brut]
        n = len(paires)

        def net(k):
            return [round(v[2][k][0] - v[2][k][1], 2) for v in vals]

        def ok(a, b):
            if not a:
                return False
            return sum(abs(x - y) <= TOL for x, y in zip(a, b)) >= 0.98 * len(a)

        role = {}
        groupes = [g for _, _, g in paires]
        if n == 0 and solde_seul:
            role = {"solde": solde_seul[-1]}
        elif n == 1:
            role = {"cloture": 0}
        elif n >= 4 and ok([v[2][0][0] + v[2][1][0] for v in vals], [v[2][2][0] for v in vals]) \
                and ok(net(2), net(3)):
            role = {"ouverture": 0, "mouvement": 1, "cumul": 2, "cloture": 3}
        elif n >= 3 and ok([a + b for a, b in zip(net(0), net(1))], net(n - 1)):
            role = {"ouverture": 0, "mouvement": 1, "cloture": n - 1}
        elif n >= 3 and ok(net(1), net(2)):
            # mouvements de la période, cumuls (ouverture comprise), soldes
            role = {"periode": 0, "cumul": 1, "cloture": 2}
        elif n == 2 and ok(net(0), net(1)):
            role = {"cumul": 0, "cloture": 1}
        elif n == 2:
            role = {"ouverture": 0, "cloture": 1}
        else:
            for k, g in enumerate(groupes):
                if g and g not in role:
                    role[g] = k
            if "cloture" not in role:
                role["cloture"] = n - 1
            bal.notes.append("Disposition de la balance incertaine : vérifiez-la ou imposez --colonnes.")
        for num, lib, p, l in vals:
            c = Compte(num, lib)
            if "solde" in role:
                c.sd, c.sc = _solde_vers_dc(nombre(l[role["solde"]]))
            else:
                netc = p[role["cloture"]][0] - p[role["cloture"]][1]
                c.sd, c.sc = _solde_vers_dc(netc)
            if "ouverture" in role:
                c.od, c.oc = _solde_vers_dc(p[role["ouverture"]][0] - p[role["ouverture"]][1])
            if "mouvement" in role:
                c.md, c.mc = p[role["mouvement"]]
            elif "periode" in role:
                c.md, c.mc = p[role["periode"]]
                c.od, c.oc = _solde_vers_dc((p[role["cumul"]][0] - p[role["cumul"]][1]) - (c.md - c.mc))
            elif "cumul" in role and "ouverture" not in role:
                c.md, c.mc = p[role["cumul"]]
            elif "ouverture" in role:
                c.md, c.mc = _solde_vers_dc((c.sd - c.sc) - (c.od - c.oc))
            if num in bal.comptes:  # même compte sur plusieurs lignes : on cumule
                a = bal.comptes[num]
                for k in ("od", "oc", "md", "mc", "sd", "sc"):
                    setattr(a, k, getattr(a, k) + getattr(c, k))
            else:
                bal.comptes[num] = c
        if "ouverture" not in role and "periode" not in role:
            bal.ouverture_connue = False
            bal.notes.append("La balance ne donne pas les soldes d'ouverture : fournissez la balance N-1.")
        if "ouverture" in role and "mouvement" not in role:
            bal.mouvements_estimes = True
            bal.notes.append("Mouvements débit/crédit absents : seuls les mouvements nets sont connus.")
        bal.disposition = {"feuille": feuille_lue, "ligne_entete": debut,
                           "paires_debit_credit": [(d + 1, c + 1) for d, c, _ in paires], "roles": role}

    _retirer_totalisations(bal)
    return bal


def _retirer_totalisations(bal: Balance) -> None:
    """Retire les lignes de regroupement (compte = somme de ses sous-comptes)."""
    nums = sorted(bal.comptes)
    for n in nums:
        enfants = [m for m in nums if m != n and m.startswith(n) and len(m) > len(n)]
        if not enfants:
            continue
        c = bal.comptes[n]
        if abs(c.net - sum(bal.comptes[m].net for m in enfants if m in bal.comptes)) <= TOL and (c.sd or c.sc):
            del bal.comptes[n]
            bal.notes.append(f"Ligne de regroupement {n} ignorée (égale à la somme de ses sous-comptes).")


# ------------------------------------------------------------------ grand livre
@dataclass
class Ligne:
    compte: str
    date: object
    journal: str
    piece: str
    libelle: str
    debit: float
    credit: float
    contrepartie: str = ""
    lettrage: str = ""
    rang: int = 0


@dataclass
class GrandLivre:
    lignes: list[Ligne] = field(default_factory=list)
    libelles: dict[str, str] = field(default_factory=dict)
    journaux: dict[str, dict] = field(default_factory=dict)
    notes: list[str] = field(default_factory=list)
    disposition: dict = field(default_factory=dict)

    def a_nouveaux(self) -> set[str]:
        return {j for j, p in self.journaux.items() if p["role"] == "a_nouveau"}

    def ecritures(self) -> dict[tuple, list[Ligne]]:
        d = defaultdict(list)
        for l in self.lignes:
            d[(l.journal, l.piece, l.date)].append(l)
        return d


def lire_grand_livre(chemin: str, feuille: str | None = None, colonnes: dict | None = None,
                     ligne_entete: int | None = None, journaux_an: list[str] | None = None) -> GrandLivre:
    lignes, feuille_lue, _ = lire_tableau(chemin, feuille)
    gl = GrandLivre()
    rangs = None
    blocs = None if colonnes or ligne_entete else aplatir_blocs(lignes)
    if blocs:
        lignes, rangs, idx, libs = blocs
        gl.libelles.update(libs)
        debut = 0
        gl.notes.append("Grand livre présenté par blocs (le compte en ligne-titre, ses écritures dessous) : colonnes "
                        "reconnues d'après leur contenu ("
                        + ", ".join(k for k, v in sorted(idx.items(), key=lambda x: x[1]))
                        + "). Les lignes de total sont ignorées.")
    elif colonnes:
        idx = {k: _lettre_vers_index(v) for k, v in colonnes.items()}
        debut = ligne_entete or 1
    else:
        h = (ligne_entete - 1) if ligne_entete else trouver_entete(lignes)
        if h < 0:
            devine = deviner_colonnes_gl(lignes)
            if devine is None:
                raise SystemExit("En-tête du grand livre introuvable : précisez --colonnes.")
            idx = devine
            debut = 0
            gl.notes.append("Grand livre sans ligne d'en-tête : colonnes reconnues d'après leur contenu ("
                            + ", ".join(f"{k} = colonne {v + 1}" for k, v in sorted(devine.items(), key=lambda x: x[1]))
                            + "). Vérifiez-les, ou précisez --colonnes-gl.")
            h = None
        if h is not None:
            idx = {}
            for i, c in enumerate(lignes[h]):
                r = _role(c)
                if r and r not in idx:
                    idx[r] = i
            debut = h + 1
    if not ({"debit", "credit"} <= set(idx) or "montant" in idx):
        raise SystemExit("Colonnes débit/crédit introuvables dans le grand livre : précisez --colonnes.")

    def cell(l, k):
        i = idx.get(k)
        return l[i] if i is not None and i < len(l) else None

    courant, lib_courant = "", ""
    for pos, l in enumerate(lignes[debut:], start=debut):
        rang = rangs[pos] if rangs else pos + 1
        if not any(v not in (None, "") for v in l):
            continue
        num = ""
        if "compte" in idx:
            v = cell(l, "compte")
            num = str(int(v)) if isinstance(v, float) and v.is_integer() else str(v or "").strip().replace(" ", "")
        if "montant" in idx and "debit" not in idx:
            m, s = nombre(cell(l, "montant")), norm(cell(l, "sens"))
            d, c = (m, 0.0) if s.startswith("d") or (not s and m >= 0) else (0.0, abs(m))
        else:
            d, c = nombre(cell(l, "debit")), nombre(cell(l, "credit"))
        date = une_date(cell(l, "date"))
        if not re.match(r"^\d{3,}", num):
            # grand livre présenté par blocs : une ligne-titre porte le compte, les suivantes non
            titre = " ".join(str(x) for x in l if x not in (None, ""))
            m = re.match(r"^\s*(?:compte\s*:?\s*)?(\d{4,})\s*[-:]?\s*(.*)$", titre, re.I)
            if m and date is None and "compte" not in idx:
                courant, lib_courant = m.group(1), m.group(2).strip()
                gl.libelles.setdefault(courant, lib_courant)
                continue
            if "compte" in idx or not courant or date is None:
                continue  # totaux, reports de page
            num = courant
        if d == 0 and c == 0:
            continue
        if norm(cell(l, "libelle")).startswith(("total", "solde", "a reporter", "report de page")) and date is None:
            continue
        cp = cell(l, "contrepartie")
        cp = str(int(cp)) if isinstance(cp, float) and cp.is_integer() else str(cp or "").strip()
        gl.lignes.append(Ligne(num, date, str(cell(l, "journal") or "").strip(), str(cell(l, "piece") or "").strip(),
                               str(cell(l, "libelle") or "").strip(), d, c, cp,
                               str(cell(l, "lettrage") or "").strip(), rang))
    if not gl.lignes:
        raise SystemExit("Aucune écriture lue dans le grand livre : vérifiez la feuille et les colonnes.")
    gl.disposition = {"feuille": feuille_lue, "ligne_entete": debut,
                      "colonnes": {k: v + 1 for k, v in idx.items()}}
    _profiler_journaux(gl, journaux_an)
    return gl


def aplatir_blocs(lignes: list[list]):
    """Grand livre imprimé par blocs (Sage « Grand-livre des comptes ») : une ligne-titre porte le compte et son
    intitulé, les écritures suivent avec la date en première colonne, puis des lignes « Total compte ».

    Rend (lignes à plat avec le compte en tête, rangs d'origine, colonnes devinées, intitulés), ou None si la
    feuille n'a pas cette forme. Les cellules fusionnées décalent les colonnes par rapport à l'en-tête : on ne
    s'y fie pas, les colonnes sont reconnues d'après leur contenu."""
    def vide(v):
        return v in (None, "")
    plat, rangs, libs, courant = [], [], {}, ""
    for i, l in enumerate(lignes):
        if not l or vide(l[0]):
            continue
        c0 = l[0]
        if une_date(c0) is not None and not isinstance(c0, (int, float)):
            if courant:
                plat.append([courant] + list(l))
                rangs.append(i + 1)
            continue
        t = str(int(c0)) if isinstance(c0, float) and c0.is_integer() else str(c0).strip()
        reste = [v for v in l[1:] if not vide(v)]
        if re.fullmatch(r"\d{3,}\w*", t) and len(reste) <= 2 and not any(isinstance(v, (int, float)) for v in reste) \
                and not any(une_date(v) is not None for v in reste):
            courant = t
            libs.setdefault(t, " ".join(str(v).strip() for v in reste))
    if len(plat) < 10 or len(libs) < 3:
        return None
    n = max(len(l) for l in plat)
    garde = [j for j in range(n) if sum(1 for l in plat if j < len(l) and not vide(l[j])) > 0.002 * len(plat)]
    plat = [[l[j] if j < len(l) else None for j in garde] for l in plat]
    idx = deviner_colonnes_gl(plat)
    if idx is None:
        return None
    return plat, rangs, idx, libs


def deviner_colonnes_gl(lignes: list[list]) -> dict | None:
    """Reconnaît les colonnes d'un grand livre sans en-tête d'après leur contenu.

    Cherche : un compte (4 chiffres ou plus), une date, deux colonnes de montants rarement remplies
    ensemble (débit, crédit), puis parmi le reste le journal (peu de codes courts différents), la pièce
    (beaucoup de valeurs courtes), le libellé (texte le plus long) et le lettrage (peu rempli)."""
    rows = [l for l in lignes if l and re.match(r"^\s*\d{3,}", str(l[0] if l[0] is not None else ""))
            and any(une_date(v) for v in l[1:4])][:400]
    if len(rows) < 10:
        return None
    n = max(len(l) for l in rows)

    def col(i):
        return [l[i] if i < len(l) else None for l in rows]

    def rempli(v):
        return v not in (None, "")

    stats = []
    for i in range(n):
        vs = col(i)
        nv = [v for v in vs if rempli(v)]
        stats.append({
            "rempli": len(nv) / len(rows),
            "compte": sum(bool(re.match(r"^\d{3,}\w*$", str(v).strip())) for v in nv) / max(len(nv), 1),
            "date": sum(une_date(v) is not None for v in nv) / max(len(nv), 1),
            "num": sum(isinstance(v, (int, float)) or bool(re.match(r"^-?[\d\s.,]+$", str(v).strip())) for v in nv) / max(len(nv), 1),
            "distinct": len({str(v).strip() for v in nv}),
            "long": sum(len(str(v)) for v in nv) / max(len(nv), 1)})
    idx = {}
    idx["compte"] = next((i for i, s in enumerate(stats) if s["compte"] >= 0.9 and s["rempli"] >= 0.9), None)
    idx["date"] = next((i for i, s in enumerate(stats) if s["date"] >= 0.9 and s["rempli"] >= 0.9 and i != idx["compte"]), None)
    if idx["compte"] is None or idx["date"] is None:
        return None
    # débit et crédit : deux colonnes numériques voisines, jamais remplies ensemble, qui couvrent presque toutes les lignes
    paire = None
    for i in range(n - 1, 0, -1):
        a, b = col(i - 1), col(i)
        if stats[i - 1]["num"] < 0.95 or stats[i]["num"] < 0.95 or i - 1 in (idx["compte"], idx["date"]):
            continue
        ensemble = sum(bool(rempli(x) and rempli(y) and nombre(x) and nombre(y)) for x, y in zip(a, b)) / len(rows)
        union = sum(rempli(x) or rempli(y) for x, y in zip(a, b)) / len(rows)
        if ensemble <= 0.05 and union >= 0.9:
            paire = (i - 1, i)
            break
    if paire is None:
        return None
    idx["debit"], idx["credit"] = paire
    pris = set(idx.values())
    reste = [i for i in range(n) if i not in pris and i < paire[0] and stats[i]["rempli"] > 0]
    textes = [i for i in reste if stats[i]["num"] < 0.5]
    if textes:
        idx["libelle"] = max(textes, key=lambda i: stats[i]["long"])
        reste.remove(idx["libelle"])
    jnx = [i for i in reste if stats[i]["rempli"] >= 0.9 and stats[i]["distinct"] <= 40 and stats[i]["long"] <= 6]
    if jnx:
        idx["journal"] = min(jnx, key=lambda i: stats[i]["distinct"])
        reste.remove(idx["journal"])
    pcs = [i for i in reste if stats[i]["rempli"] >= 0.9 and stats[i]["long"] <= 12]
    if pcs:
        idx["piece"] = max(pcs, key=lambda i: stats[i]["distinct"])
        reste.remove(idx["piece"])
    lts = [i for i in reste if stats[i]["rempli"] < 0.9 and stats[i]["long"] <= 4]
    if lts:
        idx["lettrage"] = lts[0]
    return {k: v for k, v in idx.items() if v is not None}


def _profiler_journaux(gl: GrandLivre, journaux_an: list[str] | None) -> None:
    """Déduit le rôle de chaque journal de son contenu, jamais de son code."""
    dates = [l.date for l in gl.lignes if l.date]
    premier = min(dates) if dates else None
    par_j = defaultdict(list)
    for l in gl.lignes:
        par_j[l.journal].append(l)
    for j, ls in par_j.items():
        n = len(ls)
        part = lambda pref: sum(chiffres(l.compte).startswith(pref) for l in ls) / n
        ds = [l.date for l in ls if l.date]
        libs_an = sum(bool(re.search(r"a\s*nouveau|ouverture|report a|reprise des soldes|solde initial", norm(l.libelle)))
                      for l in ls) / n
        sans_gestion = not any(chiffres(l.compte)[:1] in ("6", "7") for l in ls)
        if journaux_an is not None:
            role = "a_nouveau" if j in journaux_an else None
        else:
            role = "a_nouveau" if sans_gestion and ds and max(ds) == premier and (libs_an > 0.5 or n >= 5) else None
            if role is None and sans_gestion and libs_an > 0.8:
                role = "a_nouveau"
        if role is None:
            # part en montant : un journal de trésorerie centralisé n'a que quelques lignes de banque ou de caisse,
            # mais elles portent la moitié des montants
            vol = sum(l.debit + l.credit for l in ls) or 1
            poids = lambda pref: sum(l.debit + l.credit for l in ls if chiffres(l.compte).startswith(pref)) / vol
            if part(("514", "554")) >= 0.3 or poids(("514", "554")) >= 0.35:
                role = "banque"
            elif part("516") >= 0.3 or poids("516") >= 0.35:
                role = "caisse"
            elif part(("617", "443", "444")) >= 0.5:
                role = "paie"
            elif part(("619", "639", "659", "28", "29", "39")) >= 0.6:
                role = "dotations"
            elif part("441") >= 0.2 and part(("6", "2", "3455")) >= 0.3:
                role = "achats"
            elif part("342") >= 0.2 and part(("7", "4455")) >= 0.3:
                role = "ventes"
            else:
                role = "operations_diverses"
        gl.journaux[j] = {"role": role, "lignes": n, "du": min(ds) if ds else None, "au": max(ds) if ds else None,
                          "debit": round(sum(l.debit for l in ls), 2), "credit": round(sum(l.credit for l in ls), 2)}
    if not gl.a_nouveaux():
        gl.notes.append("Aucun journal d'à-nouveaux reconnu : soldes d'ouverture supposés nuls "
                        "(fournissez la balance, ou indiquez le journal avec --journal-an).")


def balance_depuis_gl(gl: GrandLivre) -> Balance:
    bal = Balance(notes=list(gl.notes))
    an = gl.a_nouveaux()
    for l in gl.lignes:
        c = bal.comptes.setdefault(l.compte, Compte(l.compte, gl.libelles.get(l.compte, "")))
        if l.journal in an:
            c.od += l.debit
            c.oc += l.credit
        else:
            c.md += l.debit
            c.mc += l.credit
    for c in bal.comptes.values():
        c.od, c.oc = _solde_vers_dc(c.od - c.oc)
        c.md, c.mc = round(c.md, 2), round(c.mc, 2)
        c.sd, c.sc = _solde_vers_dc(c.od - c.oc + c.md - c.mc)
    bal.ouverture_connue = bool(an)
    bal.disposition = {"source": "grand livre"}
    return bal
