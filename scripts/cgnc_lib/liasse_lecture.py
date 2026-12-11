"""Lecture d'une liasse fiscale remplie (classeur Excel du modèle DGI « ExcelToXml », modèle normal).

Les lignes sont retrouvées par leur intitulé, pas par leur numéro de ligne : une liasse dont des lignes ont été
ajoutées (par exemple une ligne « Matériel informatique » dans le tableau des immobilisations) reste lisible.
Seules les valeurs enregistrées par Excel sont lues : un classeur dont les formules n'ont jamais été calculées
(produit par un autre logiciel sans passage par Excel) est signalé.
"""
from __future__ import annotations

import datetime as dt
import re
import warnings

from .lecture import nombre, norm, une_date

ESSENTIELLES = ("Actif", "Passif", "CPC")
_ROMAIN = re.compile(r"^(?:i|ii|iii|iv|v|vi|vii|viii|ix|x|xi|xii|xiii|xiv|xv|[a-h]|\d{1,2})\s+")


def _lettre(c: str) -> int:
    return ord(c) - 65


def lib(v) -> str:
    """Intitulé normalisé, sans numérotation de tête (« II. », « 1- », « A. », « * »)."""
    return _ROMAIN.sub("", norm(v), count=1)


def _num(v) -> float:
    if v is None or v == "":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return nombre(v)
    except Exception:
        return 0.0


def _txt(v) -> str:
    if v is None:
        return ""
    if isinstance(v, (dt.datetime, dt.date)):
        return f"{v:%d/%m/%Y}"
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


class Feuille:
    def __init__(self, lignes: list[list]):
        self.lignes = lignes

    def v(self, r: int, col: str):
        ligne = self.lignes[r] if 0 <= r < len(self.lignes) else []
        i = _lettre(col)
        return ligne[i] if i < len(ligne) else None

    def n(self, r: int, col: str) -> float:
        return _num(self.v(r, col))

    def t(self, r: int, col: str) -> str:
        return _txt(self.v(r, col))

    def libelles(self, cols: str):
        """(indice de ligne, intitulé normalisé, intitulé d'origine) ; intitulé = premier texte dans les colonnes données."""
        for r in range(len(self.lignes)):
            for c in cols:
                x = self.v(r, c)
                if isinstance(x, str) and x.strip() and not x.strip().startswith(("=", "(")):
                    yield r, lib(x), x.strip()
                    break

    def chercher(self, motif: str, cols: str = "ABCDEFGHIJ") -> int:
        for r in range(len(self.lignes)):
            for c in cols:
                if motif in norm(self.v(r, c)):
                    return r
        return -1


def _grilles(chemin: str) -> dict[str, Feuille]:
    from openpyxl import load_workbook
    g = {}
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = load_workbook(chemin, read_only=True, data_only=True)
        try:
            for ws in wb.worksheets:
                if getattr(ws, "sheet_state", "visible") != "visible":
                    continue
                g[ws.title.strip()] = Feuille([list(r) for r in ws.iter_rows(values_only=True)])
        finally:
            wb.close()
    return g


def nature(chemin: str) -> str | None:
    """« liasse » (remplie), « modèle » (vide) ou None si le classeur n'est pas une liasse. Ne lit que la feuille Actif."""
    if not chemin.lower().endswith((".xlsx", ".xlsm")):
        return None
    from openpyxl import load_workbook
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            wb = load_workbook(chemin, read_only=True, data_only=True)
            try:
                noms = {n.strip(): n for n in wb.sheetnames}
                if not all(f in noms for f in ESSENTIELLES) or "T3" not in noms:
                    return None
                a = Feuille([list(r) for r in wb[noms["Actif"]].iter_rows(values_only=True)])
            finally:
                wb.close()
    except Exception:
        return None
    for r, l, _ in a.libelles("BA"):
        if l.startswith("total general"):
            return "liasse" if any(abs(a.n(r, c)) > 0.005 for c in "CDEF") else "modèle"
    return "modèle"


# ------------------------------------------------------------------ correspondances intitulé -> poste
ACTIF_LIGNES = [("211", "frais preliminaires"), ("212", "charges a repartir"), ("213", "primes de remboursement"),
                ("221", "immobilisation en recherche"), ("221", "immobilisations en recherche"), ("222", "brevets"),
                ("223", "fonds commercial"), ("228", "autres immobilisations incorporelles"), ("231", "terrains"),
                ("232", "constructions"), ("233", "installations techniques"), ("234", "materiel de transport"),
                ("235", "mobilier"), ("238", "autres immobilisations corporelles"),
                ("239", "immobilisations corporelles en cours"), ("241", "prets immobilises"),
                ("248", "autres creances financieres"), ("251", "titres de participation"),
                ("258", "autres titres immobilises"), ("271", "diminution des creances immobilisees"),
                ("272", "augmentation"), ("311", "marchandises"), ("312", "matieres et fournitures"),
                ("313", "produits en cours"), ("314", "produits intermediaires"), ("315", "produits finis"),
                ("341", "fournis"), ("342", "clients"), ("343", "personnel"), ("345", "etat"),
                ("346", "comptes d associes"), ("348", "autres debiteurs"), ("349", "comptes de regularisation"),
                ("350", "titres valeurs de placement"), ("350", "titres et valeurs de placement"),
                ("370", "ecarts de conversion actif i"), ("511", "cheques"), ("514", "banques"), ("516", "caisse")]
PASSIF_LIGNES = [("111", "capital social"), ("1119", "moins actionnaires"), ("112", "prime"),
                 ("113", "ecarts de reevaluation"), ("114", "reserve legale"), ("115", "autres reserves"),
                 ("116", "report a nouveau"), ("118", "resultats nets en instance"), ("119", "resultat net de l exercice"),
                 ("131", "subvention"), ("135", "provisions reglementees"), ("141", "emprunts obligataires"),
                 ("148", "autres dettes de financement"), ("151", "provisions pour risques"),
                 ("155", "provisions pour charges"), ("171", "augmentation des creances immobilisees"),
                 ("172", "diminution des dettes de financement"), ("441", "fournisseurs"), ("442", "clients crediteurs"),
                 ("443", "personnel"), ("444", "organismes sociaux"), ("445", "etat"), ("446", "comptes d associes"),
                 ("448", "autres creanciers"), ("449", "comptes de regularisation"),
                 ("450", "autres provisions pour risques"), ("470", "ecarts de conversion passif elements"),
                 ("552", "credits d escompte"), ("553", "credits de tresorerie"), ("554", "banques")]
CPC_LIGNES = [("711", "ventes de marchandises"), ("712", "ventes de biens et services"), ("CA", "chiffres d affaires"),
              ("CA", "chiffre d affaires"), ("713", "variation de stocks de produits"),
              ("714", "immobilisations produites"), ("716", "subventions d exploitation"),
              ("718", "autres produits d exploitation"), ("719", "reprises d exploitation"),
              ("611", "achats revendus"), ("612", "achats consommes"), ("613", "autres charges externes"),
              ("616", "impots et taxes"), ("617", "charges de personnel"), ("618", "autres charges d exploitation"),
              ("619", "dotations d exploitation"), ("732", "produits des titres"), ("733", "gains de change"),
              ("738", "interets et autres produits"), ("739", "reprises financieres"), ("631", "charges d interets"),
              ("633", "pertes de change"), ("638", "autres charges financieres"), ("639", "dotations financieres"),
              ("751", "produits des cessions"), ("756", "subventions d equilibre"), ("757", "reprises sur subventions"),
              ("758", "autres produits non courants"), ("759", "reprises non courantes"),
              ("651", "valeurs nettes d amortissements"), ("656", "subventions accordees"),
              ("658", "autres charges non courantes"), ("659", "dotations non courantes")]
_SOLDES = re.compile(r"^(i|ii|iii|iv|v|vi|vii|viii|ix|x|xi|xii|xiv|xv)\s")


def _code(l: str, table) -> str | None:
    for code, mot in table:
        if l.startswith(mot):
            return code
    return None


# ------------------------------------------------------------------ tableaux
def _identification(g) -> dict:
    out = {"raison_sociale": "", "if": "", "ice": "", "rc": "", "du": None, "au": None, "modele": "", "adresse": ""}
    f = g.get("Identification")
    if f is None:
        return out

    def apres(r, c0):
        for i in range(c0 + 1, c0 + 6):
            x = f.v(r, chr(65 + i))
            if x not in (None, "", ":"):
                return x
        return None

    cles = {"raison sociale": "raison_sociale", "identifiant fiscal": "if", "ice": "ice", "rc": "rc",
            "exercice du": "du", "au": "au", "modele comptable": "modele", "adresse": "adresse"}
    for r in range(len(f.lignes)):
        for i, x in enumerate(f.lignes[r]):
            k = cles.get(norm(x))
            if k and not out[k]:
                v = apres(r, i)
                out[k] = une_date(v) if k in ("du", "au") else _txt(v)
    return out


def _bilan(f: Feuille, table, cols: dict, totaux: dict) -> dict:
    lignes, tot = {}, {}
    for r, l, brut in f.libelles("BA"):
        code = _code(l, table)
        vals = {k: f.n(r, c) for k, c in cols.items()}
        if code and code not in lignes:
            lignes[code] = {"libelle": brut, **vals}
        for k, mot in totaux.items():
            if re.match(mot, l) and k not in tot:
                tot[k] = vals
    return {"lignes": lignes, "totaux": tot}


def _cpc(f: Feuille) -> dict:
    lignes, soldes = {}, {}
    for r, _, brut in f.libelles("BA"):
        n0 = norm(brut)
        vals = {"propre": f.n(r, "C"), "anterieur": f.n(r, "D"), "total": f.n(r, "E"), "n1": f.n(r, "F")}
        m = _SOLDES.match(n0)
        if m and m.group(1).upper() not in soldes:
            soldes[m.group(1).upper()] = vals
        elif n0.startswith("resultat net") and "XIII" not in soldes:
            soldes["XIII"] = vals
        code = _code(lib(brut), CPC_LIGNES)
        if code and code not in lignes:
            lignes[code] = {"libelle": brut, **vals}
    return {"lignes": lignes, "soldes": soldes}


def _t3(f: Feuille) -> dict:
    t = {"benefice": 0.0, "perte": 0.0, "reintegrations": [], "deductions": [], "total_plus": 0.0, "total_moins": 0.0,
         "benefice_brut": 0.0, "deficit_brut": 0.0, "reports": {}, "benefice_net_fiscal": 0.0, "deficit_net_fiscal": 0.0,
         "amortissements_differes": 0.0, "deficits_restants": 0.0, "restants": {}}
    sect = sub = zone = None
    for r, l, brut in f.libelles("A"):
        b, c = f.n(r, "B"), f.n(r, "C")
        if l.startswith("benefice net fiscal"):
            t["benefice_net_fiscal"] = b or c
        elif l.startswith("deficit net fiscal"):
            t["deficit_net_fiscal"] = c or b
        elif l.startswith("benefice net"):
            t["benefice"] = b or c
        elif l.startswith("perte nette"):
            t["perte"] = c or b
        elif l.startswith("reintegrations fiscales"):
            sect, sub = "reintegrations", None
        elif l.startswith("deductions fiscales"):
            sect, sub = "deductions", None
        elif sect and l in ("courantes", "non courantes"):
            sub = l
        elif l.startswith("total") and sect:
            t["total_plus"], t["total_moins"], sect = b, c, None
        elif l.startswith("benefice brut"):
            t["benefice_brut"], zone = b or c, None
        elif l.startswith("deficit brut"):
            t["deficit_brut"] = c or b
        elif l.startswith("reports deficitaires"):
            zone = "reports"
        elif l.startswith("cumul des amortissements"):
            t["amortissements_differes"], zone = b or c, None
        elif l.startswith("cumul des deficits"):
            t["deficits_restants"], zone = c or b, "restants"
        elif l.startswith("exercice n") and zone:
            t[zone][l.replace("exercice ", "").replace(" ", "-")] = b or c
        elif sect and sub and (b or c):
            t[sect].append({"libelle": brut, "montant": b or c, "nature": sub})
    return t


_GROUPES = [("21", "immobilisation en non valeurs"), ("21", "immobilisations en non valeurs"),
            ("22", "immobilisations incorporelles"), ("23", "immobilisations corporelles"), ("total", "total general")]


def _mouvements(f: Feuille, cols: dict) -> dict:
    groupes, lignes, g = {}, [], None
    for r, l, brut in f.libelles("A"):
        vals = {k: f.n(r, c) for k, c in cols.items()}
        x = next((k for k, m in _GROUPES if l == m or (l.startswith(m) and k != "23") or
                  (k == "23" and l.startswith(m) and "en cours" not in l)), None)
        if x and not brut.lstrip().startswith("*"):
            g = x
            groupes[x] = vals
        elif g and g != "total":
            lignes.append({"groupe": g, "libelle": brut.lstrip("* ").strip(), **vals})
    return {"groupes": groupes, "lignes": lignes}


def _lignes_tableau(f: Feuille, debut: int, cols: dict, fin_si=("total",)) -> list[dict]:
    out = []
    for r in range(debut, len(f.lignes)):
        premier = norm(f.v(r, "A"))
        if premier.startswith(fin_si):
            break
        d = {}
        for k, c in cols.items():
            x = f.v(r, c)
            d[k] = x if isinstance(x, (int, float)) and not isinstance(x, bool) else _txt(x) if x is not None else ""
        if any(v not in ("", 0, 0.0) for v in d.values()):
            out.append(d)
    return out


def _t9(f: Feuille) -> dict:
    cles = [("29", "provisions pour depreciation de l actif immobilise"), ("135", "provisions reglementees"),
            ("15", "provisons durables"), ("15", "provisions durables"), ("39", "provisions pour depreciation de l actif circulant"),
            ("45", "autres provisions pour risques"), ("59", "provisions pour depreciation des comptes de tresorerie"),
            ("total", "total a b")]
    out = {}
    for r, l, brut in f.libelles("A"):
        k = _code(l, cles)
        if k and k not in out:
            out[k] = {"libelle": brut, **{n: f.n(r, c) for n, c in (("debut", "B"), ("dot_exp", "C"), ("dot_fin", "D"),
                                                                   ("dot_nc", "E"), ("rep_exp", "F"), ("rep_fin", "G"),
                                                                   ("rep_nc", "H"), ("fin", "I"))}}
    return out


def _par_libelle(f: Feuille, cols_lib: str, cols: dict) -> dict:
    out = {}
    for r, l, brut in f.libelles(cols_lib):
        out.setdefault(l, {"libelle": brut, **{k: f.n(r, c) for k, c in cols.items()}})
    return out


def _t13(f: Feuille) -> dict:
    capital = 0.0
    r = f.chercher("montant du capital")
    if r >= 0:
        capital = next((f.n(r, c) for c in "BCDEFGHIJKL" if isinstance(f.v(r, c), (int, float))), 0.0)
    h = next((i for i in range(len(f.lignes)) if norm(f.v(i, "A")) == "1"), -1)
    cols = {"nom": "A", "raison_sociale": "B", "if": "C", "cni": "D", "carte_etranger": "E", "adresse": "F",
            "titres_n1": "G", "titres_n": "H", "nominal": "I", "souscrit": "J", "appele": "K", "libere": "L"}
    associes, totaux = [], {}
    if h >= 0:
        for i in range(h + 1, len(f.lignes)):
            a = norm(f.v(i, "A"))
            if a.startswith("1 quand"):
                break
            d = {k: (f.t(i, c) if k in ("nom", "raison_sociale", "if", "cni", "carte_etranger", "adresse") else f.n(i, c))
                 for k, c in cols.items()}
            if d["nom"] or d["raison_sociale"]:
                associes.append(d)
            elif any(d[k] for k in ("titres_n", "souscrit", "libere")):
                totaux = d
    return {"capital": capital, "associes": associes, "totaux": totaux}


def _t14(f: Feuille) -> dict:
    o_cles = [("report_a_nouveau", "report a nouveau"), ("instance", "resultats nets en instance"),
              ("resultat", "resultat net de l exercice"), ("prelevements_reserves", "prelevements sur les reserves"),
              ("autres_prelevements", "autres prelevements"), ("total", "total a")]
    a_cles = [("reserve_legale", "reserve legale"), ("autres_reserves", "autres reserves"), ("tantiemes", "tantiemes"),
              ("dividendes", "dividendes"), ("autres_affectations", "autres affectations"),
              ("report_a_nouveau", "report a nouveau"), ("total", "total b")]
    origine, affectation = {}, {}
    for r in range(len(f.lignes)):
        k = _code(lib(f.v(r, "A")), o_cles)
        if k and k not in origine:
            origine[k] = f.n(r, "B")
        k = _code(lib(f.v(r, "C")), a_cles)
        if k and k not in affectation:
            affectation[k] = f.n(r, "D")
    return {"origine": origine, "affectation": affectation}


def _t18(f: Feuille) -> dict:
    cols = {"nom": "A", "raison_sociale": "C", "adresse": "D", "if": "E", "cni": "F", "montant": "G", "date": "H",
            "duree": "I", "taux": "J", "charge_globale": "K", "principal_anterieur": "L", "interets_anterieurs": "M",
            "principal_exercice": "N", "interets_exercice": "O", "observations": "P"}
    out, zone = {"associes": [], "tiers": [], "total": {}}, None
    for r in range(len(f.lignes)):
        a = lib(f.v(r, "A"))
        if a.startswith("associes"):
            zone = "associes"
            continue
        if a.startswith("tiers"):
            zone = "tiers"
            continue
        if a.startswith("total"):
            out["total"] = {k: f.n(r, c) for k, c in cols.items() if k in ("montant", "interets_exercice", "charge_globale")}
            break
        if zone:
            d = {k: (f.n(r, c) if k in ("montant", "duree", "taux", "charge_globale", "principal_anterieur",
                                        "interets_anterieurs", "principal_exercice", "interets_exercice") else f.t(r, c))
                 for k, c in cols.items()}
            if d["nom"] or d["raison_sociale"] or d["montant"]:
                out[zone].append(d)
    return out


def _tableau_apres(f: Feuille, motif: str, cols: dict, textes: tuple) -> list[dict]:
    h = f.chercher(motif)
    if h < 0:
        return []
    out = []
    for r in range(h + 1, len(f.lignes)):
        a = norm(f.v(r, "A"))
        if a.startswith(("total", "1 marquer", "1 marquer d une croix")):
            break
        d = {k: (f.t(r, c) if k in textes else f.n(r, c)) for k, c in cols.items()}
        if any(d[k] for k in textes[:3]) or any(d[k] for k in cols if k not in textes):
            out.append(d)
    return out


def _textes_declares(f: Feuille, cols: str, debut_motif: str) -> list[str]:
    h = f.chercher(debut_motif)
    out = []
    for r in range(h + 1 if h >= 0 else 0, len(f.lignes)):
        for c in cols:
            x = f.t(r, c)
            if x and not re.match(r"^(?:[IVX]+[.\-]|[A-H][.\-])", x) and norm(x) not in ("cgnc", ""):
                out.append(x)
    return out


def lire(chemin: str) -> dict:
    g = _grilles(chemin)
    manque = [f for f in ESSENTIELLES if f not in g]
    if manque:
        raise SystemExit(f"{chemin} : ce classeur n'est pas une liasse fiscale (feuilles absentes : {', '.join(manque)}).")
    L = {"fichier": chemin, "notes": [], "feuilles": sorted(g)}
    L["identification"] = _identification(g)
    au = L["identification"].get("au")
    L["annee"] = au.year if isinstance(au, (dt.date, dt.datetime)) else None
    L["actif"] = _bilan(g["Actif"], ACTIF_LIGNES, {"brut": "C", "amort": "D", "net": "E", "n1": "F"},
                        {"immobilise": r"total i a", "circulant": r"total ii", "tresorerie": r"total iii",
                         "total": r"total general"})
    L["passif"] = _bilan(g["Passif"], PASSIF_LIGNES, {"n": "C", "n1": "D"},
                         {"capitaux_propres": r"total des capitaux propres", "financement_permanent": r"total i a",
                          "passif_circulant": r"total ii", "tresorerie": r"total iii", "total": r"total general"})
    L["cpc"] = _cpc(g["CPC"])
    if not any(abs(v) > 0.005 for v in L["actif"]["totaux"].get("total", {}).values()):
        L["notes"].append("Le total du bilan est vide : si le classeur vient d'un autre logiciel, ouvrez-le dans Excel et "
                          "enregistrez-le pour que les formules soient calculées.")
    f = g.get
    L["t3"] = _t3(f("T3")) if f("T3") else None
    L["t4"] = _mouvements(f("T4"), {"debut": "B", "acquisition": "C", "production": "D", "virement_plus": "E",
                                    "cession": "F", "retrait": "G", "virement_moins": "H", "fin": "I"}) if f("T4") else None
    L["t5"] = _par_libelle(f("T5"), "A", {"n": "B", "n1": "C"}) if f("T5") else {}
    L["t6"] = _par_libelle(f("T6"), "B", {"n": "C", "n1": "D"}) if f("T6") else {}
    L["t7"] = _tableau_apres(f("T7"), "rubriques", {"rubrique": "A", "date": "B", "duree": "C", "valeur": "D",
                                                     "duree_amort": "E", "cumul_anterieur": "F", "redevances": "G",
                                                     "moins_un_an": "H", "plus_un_an": "I", "prix_residuel": "J",
                                                     "observations": "K"},
                             ("rubrique", "date", "observations")) if f("T7") else []
    L["t8"] = _mouvements(f("T8"), {"debut": "B", "dotation": "C", "sorties": "D", "fin": "E"}) if f("T8") else None
    L["t9"] = _t9(f("T9")) if f("T9") else {}
    L["t10"] = _tableau_apres(f("T10"), "date de cession", {"date": "A", "compte": "B", "brut": "C", "amort": "D",
                                                              "vna": "E", "produit": "F", "plus_value": "G",
                                                              "moins_value": "H"}, ("date", "compte")) if f("T10") else []
    if f("T11"):
        h = f("T11").chercher("date de cloture")
        L["t11"] = [x for x in _tableau_apres(f("T11"), "date de cloture" if h >= 0 else "raison sociale de la societe",
                                              {"raison_sociale": "A", "if": "B", "secteur": "C", "capital": "D",
                                               "participation": "E", "prix": "F", "vnc": "G", "date_cloture": "H",
                                               "situation_nette": "I", "resultat": "J", "produits": "K"},
                                              ("raison_sociale", "if", "secteur", "date_cloture"))]
    else:
        L["t11"] = []
    if f("T12"):
        t = f("T12")
        cles = [("facturee", "t v a facturee"), ("recuperable", "t v a recuperable"), ("sur_charges", "sur charges"),
                ("sur_immobilisations", "sur immobilisations"), ("due", "t v a due")]
        L["t12"] = {}
        for r, l, brut in t.libelles("A"):
            k = _code(l, cles)
            if k and k not in L["t12"]:
                L["t12"][k] = {n: t.n(r, c) for n, c in (("debut", "B"), ("operations", "C"), ("declarations", "D"),
                                                          ("fin", "E"))}
    else:
        L["t12"] = {}
    L["t13"] = _t13(f("T13")) if f("T13") else {"capital": 0.0, "associes": [], "totaux": {}}
    L["t14"] = _t14(f("T14")) if f("T14") else {"origine": {}, "affectation": {}}
    L["t16"] = [x for x in _tableau_apres(f("T16"), "immobilisations concernees",
                                          {"immobilisation": "A", "date": "B", "prix": "C", "valeur_reevaluee": "D",
                                           "amort_anterieurs": "E", "taux": "F", "duree": "G", "dotation": "H",
                                           "cumul": "I", "observations": "J"}, ("immobilisation", "date", "observations"))
                if not norm(x["immobilisation"]).startswith(("totaux", "2 prix", "prix d acquisition"))
                and x["immobilisation"]] if f("T16") else []
    L["t18"] = _t18(f("T18")) if f("T18") else {"associes": [], "tiers": [], "total": {}}
    L["t19"] = _tableau_apres(f("T19"), "nature du bien loue",
                              {"nature": "A", "lieu": "B", "nom": "C", "raison_sociale": "D", "adresse": "E", "if": "F",
                               "cni": "G", "carte_etranger": "H", "date": "I", "montant_annuel": "J",
                               "montant_charges": "K", "bail": "L", "leasing": "M"},
                              ("nature", "nom", "raison_sociale", "lieu", "adresse", "if", "cni", "carte_etranger", "date",
                               "bail", "leasing")) if f("T19") else []
    if f("T20"):
        t = f("T20")
        r = next((r for r, l, _ in t.libelles("A") if "total general" in l), -1)
        L["t20"] = {k: t.n(r, c) for k, c in (("brut_fin", "B"), ("prov_fin", "C"), ("net_fin", "D"), ("brut_ini", "E"),
                                               ("prov_ini", "F"), ("net_ini", "G"), ("variation", "H"))} if r >= 0 else {}
    else:
        L["t20"] = {}
    if f("TF"):
        t = f("TF")
        L["tf"] = {}
        for r in range(len(t.lignes)):
            for c in "BC":
                l = lib(t.v(r, c))
                if l and l not in L["tf"]:
                    L["tf"][l] = {k: t.n(r, x) for k, x in (("d", "D"), ("e", "E"), ("f", "F"), ("g", "G"))}
    else:
        L["tf"] = {}
    L["c4"] = _par_libelle(f("C4"), "A", {"entree": "B", "sortie": "C"}) if f("C4") else {}
    L["c6"] = _textes_declares(f("C6"), "BCD", "nature des changements") if f("C6") else []
    L["a2"] = _textes_declares(f("A2"), "BC", "indication des derogations") if f("A2") else []
    if f("T220"):
        t = f("T220")
        L["t220"] = [(t.t(r, "C"), t.t(r, "D")) for r in range(len(t.lignes))
                     if t.t(r, "C") and t.t(r, "D") and norm(t.t(r, "D")) not in ("cgnc", "description")]
    else:
        L["t220"] = []
    return L


def t6(L: dict, *mots) -> float:
    """Montant d'une ligne du détail du CPC (tableau 6) dont l'intitulé commence par l'un des mots donnés."""
    for l, v in (L.get("t6") or {}).items():
        if l.startswith(mots):
            return v["n"]
    return 0.0
