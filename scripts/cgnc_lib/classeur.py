"""Mise en page du classeur de revue : synthèse, points à traiter, pièces à demander, écritures proposées, feuilles par
cycle, et le fichier de demande de pièces destiné au client."""
from __future__ import annotations

import re
from datetime import datetime

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

from .plan import chiffres
from .sortie import (BLANC, BLEU, BORD, FOND, GRAS, GRAVITE, LIEN, NOTE, NUM, PCT, POLICE, SOUS, TEXTE, TITRE, Feuille, _v)

CYCLES = ["Tenue des comptes", "Écritures inhabituelles", "Statistiques des montants", "Trésorerie", "Clients et ventes", "Fournisseurs et achats", "Stocks", "Immobilisations",
          "Paie", "TVA", "Impôts et taxes", "Capitaux propres", "Associés et parties liées", "Clôture", "Liasse fiscale", "Comparaison N-1",
          "Autres"]
STATUTS = ["À faire", "En cours", "Réglé", "Sans suite"]
DECISIONS = ["Retenue", "Non retenue", "À discuter"]
ORDRE = {"anomalie": 0, "attention": 1, "information": 2}

# préfixe de compte -> cycle (le plus long préfixe l'emporte)
_PREFIXES = {
    "51": "Trésorerie", "55": "Trésorerie", "5": "Trésorerie",
    "342": "Clients et ventes", "3421": "Clients et ventes", "3424": "Clients et ventes", "3942": "Clients et ventes",
    "71": "Clients et ventes", "4491": "Clôture", "3427": "Clients et ventes",
    "441": "Fournisseurs et achats", "4417": "Clôture", "61": "Fournisseurs et achats", "3411": "Fournisseurs et achats",
    "31": "Stocks", "39": "Stocks", "6114": "Stocks", "6124": "Stocks", "713": "Stocks",
    "2": "Immobilisations", "28": "Immobilisations", "29": "Immobilisations", "619": "Immobilisations", "75": "Immobilisations",
    "65": "Immobilisations",
    "617": "Paie", "4432": "Paie", "4437": "Paie", "4441": "Paie", "4443": "Paie", "4445": "Paie", "4447": "Paie", "343": "Paie",
    "3455": "TVA", "4455": "TVA", "4456": "TVA", "3456": "TVA",
    "445": "Impôts et taxes", "345": "Impôts et taxes", "4457": "Impôts et taxes", "4453": "Impôts et taxes", "3453": "Impôts et taxes",
    "616": "Impôts et taxes", "67": "Impôts et taxes",
    "11": "Capitaux propres", "12": "Capitaux propres", "13": "Capitaux propres", "14": "Capitaux propres", "15": "Capitaux propres",
    "4463": "Associés et parties liées", "4464": "Associés et parties liées", "4465": "Associés et parties liées",
    "3463": "Associés et parties liées", "2415": "Associés et parties liées", "63114": "Associés et parties liées",
    "6181": "Associés et parties liées", "1481": "Capitaux propres",
    "347": "Clôture", "447": "Clôture", "349": "Clôture", "449": "Clôture", "3491": "Clôture",
}
_NUM = re.compile(r"(?<![\w/.,\-])([1-7]\d{2,9})(?![\d/.,\-])")
_DATE = re.compile(r"\d{4}-\d{2}-\d{2}|\d{1,2}/\d{1,2}/\d{2,4}")
_MONTANT = re.compile(r"\d{1,3}(?:[ \u202f\u00a0]\d{3})+(?:,\d{2})?|\d{1,3}(?:,\d{3})+(?:\.\d{2})?|\d+[,.]\d{2}\b")
# quand un texte cite plusieurs comptes, le cycle le plus spécifique l'emporte
_PRIORITE = ["Associés et parties liées", "Capitaux propres", "Immobilisations", "Paie", "TVA", "Impôts et taxes", "Stocks",
             "Clôture", "Clients et ventes", "Fournisseurs et achats", "Trésorerie"]


def cycle_de(texte: str, defaut: str = "Autres") -> str:
    t = _MONTANT.sub(" ", _DATE.sub(" ", str(texte or "")))
    trouves = []
    for m in _NUM.findall(t):
        n = chiffres(m)
        for k in range(len(n), 0, -1):
            if n[:k] in _PREFIXES:
                trouves.append(_PREFIXES[n[:k]])
                break
    if not trouves:
        return defaut
    return min(trouves, key=lambda c: _PRIORITE.index(c) if c in _PRIORITE else 99)


_CYCLE_TEST_GL = {"A": "Tenue des comptes", "B": "Écritures inhabituelles", "C": "Statistiques des montants", "D": "Clôture",
                  "F": "Comparaison N-1"}
TESTS_MONTANTS = ("B4", "B7")   # montants ronds, montants juste sous un seuil : lus avec les statistiques


def est_statistique(t: dict) -> bool:
    return t["groupe"] == "C" or t["ref"] in TESTS_MONTANTS


def est_inhabituelle(t: dict) -> bool:
    return t["groupe"] == "B" and not est_statistique(t)
_CYCLE_FISCAL = [("tva", "TVA"), ("espèces", "Trésorerie"), ("amortissement", "Immobilisations")]


_EN = re.compile(r"(?<![\d.,])(\d{1,3}(?:,\d{3})+)\.(\d{2})(?!\d)")
_PCT_EN = re.compile(r"(?<![\d,.])(\d+)\.(\d) %")


def fr_texte(t):
    """Nombres écrits à l'anglaise (1,234.56 ; 10.2 %) remis au format français."""
    if not isinstance(t, str):
        return t
    t = _EN.sub(lambda m: m.group(1).replace(",", "\u202f") + "," + m.group(2), t)
    t = re.sub(r"(?<![\d,.])0\.(\d{2,4})\b", r"0,\1", t)
    t = re.sub(r"\b(20\d{2}|19\d{2})-(\d{2})-(\d{2})\b", r"\3/\2/\1", t)
    return _PCT_EN.sub(r"\1,\2 %", t)


def fr_montant(x, decimales=2) -> str:
    return f"{x:,.{decimales}f}".replace(",", "\u202f").replace(".", ",")


def pluriel(n: int, singulier: str, pluriel_: str | None = None) -> str:
    return f"{n} {singulier if n <= 1 else (pluriel_ or singulier + 's')}"


def points_unifies(constats: list[dict], anom: dict | None, ctl_fiscaux: list[dict] | None, revue: dict | None,
                   liens: dict | None = None) -> list[dict]:
    """Tous les constats (balance, grand livre, contrôles fiscaux, revue par cycle) en une seule liste."""
    pts = []
    for c in constats:
        pts.append({"ref": c["ref"], "cycle": cycle_de(c.get("comptes", "") + " " + c["constat"], "Tenue des comptes"),
                    "gravite": c["gravite"], "point": c["constat"], "comptes": c.get("comptes", ""), "montant": c.get("montant"),
                    "comptable": "", "fiscal": "", "juridique": "", "travail": ""})
    for t in (anom or {}).get("tests", []):
        if est_statistique(t):
            cyc = "Statistiques des montants"
        elif t["groupe"] == "E":
            cyc = ("Clients et ventes" if "client" in t["titre"].lower() and "fournisseur" not in t["titre"].lower()
                   else "Fournisseurs et achats")
        else:
            cyc = _CYCLE_TEST_GL.get(t["groupe"], "Autres")
        lien = (liens or {}).get((t["ref"], t["titre"]))
        pts.append({"ref": t["ref"], "cycle": cyc, "gravite": t["gravite"], "point": f"{t['titre']} : {t['constat']}",
                    "comptes": ((f"Détail : {pluriel(len(t['cas']), 'cas', 'cas')} — " + t["exemples"]) if lien and t.get("cas")
                                else "Voir le détail" if lien else t["exemples"]), "montant": t["montant"], "comptable": t["comptable"], "fiscal": t["fiscal"],
                    "juridique": t["juridique"], "travail": t["diligence"], "lien": lien})
    for c in ctl_fiscaux or []:
        if c["gravite"] == "information" and c["montant"] in (None, 0):
            continue
        cyc = next((v for k, v in _CYCLE_FISCAL if k in c["theme"].lower()), "Impôts et taxes")
        pts.append({"ref": "FI", "cycle": cyc, "gravite": c["gravite"], "point": f"{c['theme']} : {c['constat']}",
                    "comptes": c["calcul"], "montant": c["montant"], "comptable": "", "fiscal": c["articles"] and f"CGI art. {c['articles']}".replace("CGI art. Art.", "CGI art."),
                    "juridique": "", "travail": ""})
    for c in (revue or {}).get("constats", []):
        pts.append({"ref": c["ref"], "cycle": c["cycle"], "gravite": c["gravite"], "point": f"{c['titre']} : {c['constat']}",
                    "comptes": "", "montant": c["montant"], "comptable": c["comptable"], "fiscal": c["fiscal"],
                    "juridique": c["juridique"], "travail": c["diligence"]})
    for p in pts:
        for k in ("point", "comptes", "comptable", "fiscal", "juridique", "travail"):
            v = fr_texte(p[k] or "")
            p[k] = "" if v.strip() in ("—", "-") else v
    pts.sort(key=lambda p: (ORDRE[p["gravite"]], CYCLES.index(p["cycle"]) if p["cycle"] in CYCLES else 99, p["ref"]))
    for i, p in enumerate(pts, 1):
        p["numero"] = i
    return pts


def cle_point(ref, point) -> str:
    return f"{str(ref or '').strip()}|{re.sub(r'[0-9 ,.]+', '', str(point or ''))[:90]}"


def lire_suivi(chemin: str) -> dict:
    """Réponses et statuts saisis dans « Points à traiter » et décisions sur les écritures proposées d'un classeur précédent."""
    wb = load_workbook(chemin, read_only=True, data_only=True)
    out = {"points": {}, "propositions": {}}
    for feuille, cle, champs, dest in (("Points à traiter", ("Réf.", "Point relevé"), ("Réponse / conclusion", "Statut"), "points"),
                                       ("Écritures proposées", ("N°", "Écriture"), ("Décision",), "propositions")):
        if feuille not in wb.sheetnames:
            continue
        cols = None
        for ligne in wb[feuille].iter_rows(values_only=True):
            if cols is None:
                noms = [str(c or "").strip() for c in ligne]
                if all(n in noms for n in cle + champs):
                    cols = {n: noms.index(n) for n in cle + champs}
                continue
            vals = {n: ligne[i] if i < len(ligne) else None for n, i in cols.items()}
            if not vals[cle[1]]:
                continue
            reponse = {n: vals[n] for n in champs if vals[n] not in (None, "", "À faire")}
            if reponse:
                k = cle_point(vals[cle[0]], vals[cle[1]]) if dest == "points" else str(vals[cle[1]]).strip()
                out[dest][k] = reponse
    return out


# ------------------------------------------------------------------ outils de mise en page
def _liste(ws, col, debut, fin, valeurs):
    dv = DataValidation(type="list", formula1='"' + ",".join(valeurs) + '"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"{col}{debut}:{col}{max(fin, debut)}")


def _vert_si(ws, plage, col, valeur):
    ws.conditional_formatting.add(plage, FormulaRule(formula=[f'${col}{plage.split(":")[0][1:]}="{valeur}"'],
                                                     fill=PatternFill("solid", fgColor="E2EFDA")))


def _titre(ws, r, texte):
    c = ws.cell(r, 1, texte)
    c.font = Font(name=POLICE, size=12, bold=True, color=BLEU)
    return r + 1


def _entetes(ws, r, noms, col=1):
    for i, h in enumerate(noms, start=col):
        c = ws.cell(r, i, h)
        c.font, c.fill, c.border = BLANC, FOND["entete"], BORD
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    return r + 1


def _cellule(ws, r, c, v, fmt=None, fond=None, gras=False, lien=None, enroule=False):
    x = ws.cell(r, c, v)
    x.border, x.font = BORD, GRAS if gras else TEXTE
    if lien:
        x.hyperlink, x.font = lien, LIEN
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        x.number_format = fmt or NUM
    if fond:
        x.fill = FOND[fond]
    x.alignment = Alignment(vertical="top", wrap_text=enroule)
    return x


# ------------------------------------------------------------------ feuilles de travail
def feuille_points(wb: Workbook, sous: str, pts: list[dict], suivi: dict) -> None:
    f = Feuille(wb, "Points à traiter", "Points à traiter", sous,
                ["N°", "Cycle", "Gravité", "Point relevé", "Comptes ou écritures", "Montant", "Incidence comptable",
                 "Incidence fiscale", "Incidence juridique", "Travail à faire", "Réponse / conclusion", "Statut", "Réf."],
                [6, 18, 11, 60, 34, 15, 36, 36, 32, 36, 40, 12, 6], filtre=True, enroule=(3, 4, 6, 7, 8, 9, 10),
                intro="Un point par ligne, du plus grave au moins grave, puis par cycle. Filtrez sur le cycle ou la gravité ; "
                      "un lien bleu dans « Comptes ou écritures » ouvre la liste complète des cas. "
                      "Notez la réponse du client ou votre conclusion et changez le statut : ces colonnes sont reprises à la "
                      "prochaine mise à jour du dossier.")
    debut = f.r
    for p in pts:
        lib, fond = GRAVITE[p["gravite"]]
        rep = suivi.get(cle_point(p["ref"], p["point"]), {})
        f.ligne([p["numero"], p["cycle"], lib, p["point"], p["comptes"], _v(p["montant"]), p["comptable"], p["fiscal"],
                 p["juridique"], p["travail"], rep.get("Réponse / conclusion", ""), rep.get("Statut", "À faire"), p["ref"]],
                fonds={2: fond}, formats={0: "0"})
        if p.get("lien"):
            c = f.ws.cell(f.r - 1, 5)
            c.hyperlink, c.font = p["lien"], Font(name=POLICE, size=10, color="0563C1")
    if not pts:
        f.note("Aucun point relevé.")
    f.fin()
    _liste(f.ws, "L", debut, f.r - 1, STATUTS)
    if f.r > debut:
        f.ws.conditional_formatting.add(f"A{debut}:M{f.r - 1}", FormulaRule(formula=[f'$L{debut}="Réglé"'],
                                                                            fill=PatternFill("solid", fgColor="E2EFDA")))
        f.ws.conditional_formatting.add(f"A{debut}:M{f.r - 1}", FormulaRule(formula=[f'$L{debut}="Sans suite"'],
                                                                            font=Font(color="808080")))


def feuille_demandes(wb: Workbook, sous: str, demandes: list[dict]) -> None:
    f = Feuille(wb, "Pièces à demander", "Pièces à demander au client", sous,
                ["N°", "Cycle", "Priorité", "Pièce demandée", "Référence", "Date", "Montant", "Libellé de l'écriture",
                 "Pourquoi", "Reçue le", "Observations"],
                [6, 18, 10, 52, 24, 11, 15, 34, 40, 12, 30], filtre=True, enroule=(3, 4, 7, 8, 10),
                intro="La même liste, sans la colonne « Pourquoi », est dans le fichier « Demande de pièces » à envoyer au client.")
    for i, d in enumerate(demandes, 1):
        f.ligne([i, d["cycle"], "Urgente" if d["priorite"] == 1 else "Normale", d["piece"], d["reference"],
                 d["date"].strftime("%d/%m/%Y") if hasattr(d["date"], "strftime") else (d["date"] or ""), _v(d["montant"]),
                 d.get("libelle", ""), d["motif"], None, None], fonds={2: "orange" if d["priorite"] == 1 else None}, formats={0: "0"})
    if not demandes:
        f.note("Aucune pièce à demander.")
    f.fin()


def feuille_propositions(wb: Workbook, sous: str, props: list[dict], suivi: dict) -> float:
    f = Feuille(wb, "Écritures proposées", "Écritures et retraitements proposés", sous,
                ["N°", "Écriture", "Compte", "Intitulé", "Débit", "Crédit", "Effet sur le résultat", "Effet fiscal", "Condition",
                 "Décision"],
                [6, 46, 12, 34, 15, 15, 15, 46, 40, 13], enroule=(1, 3, 7, 8),
                intro="Propositions à discuter avec le client : aucune n'est passée en comptabilité. Un montant vide est à "
                      "calculer. Les retraitements extra-comptables n'ont pas d'écriture.")
    total = 0.0
    debut = f.r
    lignes_decision = []
    for i, p in enumerate(props, 1):
        dec = suivi.get(p["libelle"], {}).get("Décision", "")
        lignes_decision.append(f.r)
        effet = _v(p["effet_resultat"]) if p["effet_resultat"] else ("aucun" if p["effet_resultat"] == 0 else "à calculer")
        f.ligne([i, p["libelle"], None, p["origine"], None, None, effet, p["effet_fiscal"], p["condition"], dec],
                style="rubrique", formats={0: "0"})
        for compte, lib, d, c in p["lignes"]:
            f.ligne([None, None, compte, lib, _v(d) if d else None, _v(c) if c else None])
        if p["effet_resultat"]:
            total += p["effet_resultat"]
    if not props:
        f.note("Aucune écriture proposée.")
    else:
        f.ligne(["", "Effet total chiffré sur le résultat", None, None, None, None, _v(total)], style="total")
    f.fin()
    for r in lignes_decision:
        _liste(f.ws, "J", r, r, DECISIONS)
    return total


def feuille_banque(wb: Workbook, sous: str, rappros: list[dict]) -> None:
    if not rappros:
        return
    f = Feuille(wb, "Banque", "Rapprochement bancaire", sous,
                ["Date", "Libellé", "Référence", "Débit", "Crédit", "Observation"], [12, 60, 22, 16, 16, 40], enroule=(1, 5),
                intro="Les opérations du relevé sont rapprochées des écritures du compte de banque : même montant, dates proches. "
                      "Restent ci-dessous celles qui n'ont pas trouvé leur pendant.")
    for r in rappros:
        f.section(f"{r['releve']} — compte {r['compte']} {r['libelle_compte']} — du {r['du']:%d/%m/%Y} au {r['au']:%d/%m/%Y}")
        for lib, v in (("Opérations du relevé", r["operations"]), ("Opérations rapprochées", r["rapprochees"])):
            f.ligne([None, lib, None, v], formats={3: "#,##0"})
        f.ligne([None, "Solde comptable à la fin du relevé", None, _v(r["solde_compta"])])
        f.ligne([None, "Solde comptable corrigé des opérations non rapprochées", None, _v(r["theorique"])])
        f.ligne([None, "Solde du relevé", None, _v(r["solde_banque"])])
        if r["ecart"] is not None:
            f.ligne([None, "Écart restant à expliquer", None, _v(r["ecart"])], style="total",
                    fonds={3: "rouge" if abs(r["ecart"]) > 0.01 else "vert"})
        if r["releve_seul"]:
            f.section("Au relevé, pas en comptabilité")
            for o in r["releve_seul"]:
                f.ligne([o["date"].strftime("%d/%m/%Y"), o["libelle"], "", _v(o["debit"]) or None, _v(o["credit"]) or None,
                         "À comptabiliser"])
        if r["compta_seule"]:
            f.section("En comptabilité, pas au relevé")
            for l in r["compta_seule"]:
                f.ligne([l.date.strftime("%d/%m/%Y"), l.libelle, f"{l.journal} {l.piece}".strip(), _v(l.debit) or None,
                         _v(l.credit) or None, "Chèque ou remise en circulation ?"])
        f.vide()


def feuille_tva(wb: Workbook, sous: str, lignes: list[dict]) -> None:
    if not lignes or not any(x["facturee"] or x["recuperable"] for x in lignes):
        return
    from openpyxl.chart import LineChart, Reference
    f = Feuille(wb, "TVA", "TVA mois par mois", sous,
                ["Mois", "Ventes hors taxe", "TVA facturée", "Taux apparent", "TVA récupérable", "TVA facturée liquidée",
                 "TVA déduite", "TVA due déclarée", "Crédit déclaré", "TVA payée", "Déclarations"],
                [10, 17, 16, 11, 16, 16, 16, 16, 15, 16, 12],
                intro="Ce que la comptabilité montre chaque mois : la TVA facturée et récupérable, puis la liquidation (déclaration) "
                      "et le paiement. Un mois sans déclaration, un taux qui s'écarte ou une TVA due non payée sont repris dans "
                      "les points à traiter.")
    debut = f.r
    for x in lignes:
        f.ligne([x["mois"], _v(x["ventes"]), _v(x["facturee"]), x["taux"], _v(x["recuperable"]), _v(x["facturee_liquidee"]),
                 _v(x["deduite"]), _v(x["due_declaree"]), _v(x["credit_declare"]), _v(x["payee"]), x["declarations"]],
                formats={3: PCT, 10: "0"}, fonds={10: "orange" if not x["declarations"] else None})
    fin = f.r - 1
    f.ligne(["Total", *[f"=SUM({c}{debut}:{c}{fin})" for c in "BC"], None,
             *[f"=SUM({c}{debut}:{c}{fin})" for c in "EFGHIJ"], f"=SUM(K{debut}:K{fin})"], style="total")
    for c in "BCEFGHIJ":
        f.ws[f"{c}{f.r - 1}"].number_format = NUM
    ch = LineChart()
    ch.title, ch.height, ch.width = "TVA facturée et TVA récupérable", 7, 20
    ch.add_data(Reference(f.ws, min_col=3, min_row=f.entete, max_row=fin), titles_from_data=True)
    ch.add_data(Reference(f.ws, min_col=5, min_row=f.entete, max_row=fin), titles_from_data=True)
    ch.set_categories(Reference(f.ws, min_col=1, min_row=debut, max_row=fin))
    f.ws.add_chart(ch, f"A{f.r + 2}")


def feuille_paie(wb: Workbook, sous: str, lignes: list[dict]) -> None:
    if not lignes or not any(x["brut"] for x in lignes):
        return
    f = Feuille(wb, "Paie", "Paie mois par mois", sous,
                ["Mois", "Salaires bruts", "Charges sociales", "Charges / brut", "Cotisations constatées", "IR retenu", "IR / brut",
                 "Net à payer", "Cotisations versées", "IR versé", "Net payé"],
                [10, 16, 16, 12, 16, 15, 10, 16, 15, 15, 16],
                intro="Charges de personnel comptabilisées par la paie et versements de la période. Les ratios d'un mois qui "
                      "s'écartent du ratio habituel sont repris dans les points à traiter.")
    debut = f.r
    for x in lignes:
        f.ligne([x["mois"], _v(x["brut"]), _v(x["sociales"]), x["taux_sociales"], _v(x["cnss"]), _v(x["ir"]), x["taux_ir"],
                 _v(x["net"]), _v(x["cnss_payee"]), _v(x["ir_paye"]), _v(x["net_paye"])], formats={3: PCT, 6: PCT},
                fonds={1: "orange" if not x["brut"] else None})
    fin = f.r - 1
    f.ligne(["Total", *[f"=SUM({c}{debut}:{c}{fin})" for c in "BC"], f"=IF(B{fin + 1}=0,\"\",C{fin + 1}/B{fin + 1})",
             *[f"=SUM({c}{debut}:{c}{fin})" for c in "EF"], f"=IF(B{fin + 1}=0,\"\",F{fin + 1}/B{fin + 1})",
             *[f"=SUM({c}{debut}:{c}{fin})" for c in "HIJK"]], style="total")
    for c in "BCEFHIJK":
        f.ws[f"{c}{f.r - 1}"].number_format = NUM
    for c in "DG":
        f.ws[f"{c}{f.r - 1}"].number_format = PCT


def feuille_agee(wb: Workbook, sous: str, lignes: list[dict]) -> None:
    if not lignes:
        return
    f = Feuille(wb, "Clients et fournisseurs", "Balance âgée des clients et des fournisseurs", sous,
                ["Compte", "Nom", "Solde (débit +)", "0 à 90 j", "91 à 180 j", "181 à 365 j", "Plus d'un an",
                 "Plus ancienne pièce ouverte", "Sens", "Méthode"],
                [14, 36, 16, 15, 15, 15, 15, 14, 16, 22], filtre=True, enroule=(1,),
                intro="Ancienneté des soldes à la clôture. Un solde de sens inverse (client créditeur, fournisseur débiteur) "
                      "n'est pas vieilli : il est à justifier tel quel.")
    for nature in ("Client", "Fournisseur"):
        xs = sorted((x for x in lignes if x["nature"] == nature), key=lambda x: -abs(x["solde"]))
        if not xs:
            continue
        f.section(f"{nature}s : {len(xs)} comptes")
        debut = f.r
        for x in xs:
            tr = x["tranches"] if x["sens_normal"] else [None] * 4
            f.ligne([x["compte"], x["libelle"], _v(x["solde"]), *[_v(t) or None for t in tr],
                     x["plus_ancien"].strftime("%d/%m/%Y") if x["plus_ancien"] else "", "normal" if x["sens_normal"] else "inverse",
                     x["methode"]], fonds={6: "orange" if x["sens_normal"] and x["tranches"][3] > 0.01 else None,
                                           8: None if x["sens_normal"] else "rouge"})
        fin = f.r - 1
        f.ligne(["Total", None, *[f"=SUM({c}{debut}:{c}{fin})" for c in "CDEFG"]], style="total")
        for c in "CDEFG":
            f.ws[f"{c}{f.r - 1}"].number_format = NUM
    f.fin()


def feuille_liees(wb: Workbook, sous: str, pl: dict) -> None:
    if not pl or not pl["comptes"]:
        return
    f = Feuille(wb, "Parties liées", "Opérations avec les associés, dirigeants et parties liées", sous,
                ["Compte", "Intitulé", "Ouverture (débit +)", "Débits", "Crédits", "Clôture (débit +)", "Règle de droit", "Textes"],
                [14, 34, 16, 16, 16, 16, 70, 30], enroule=(1, 6, 7),
                intro="Comptes courants d'associés, dividendes, sommes dues par les associés, intérêts et jetons de présence. "
                      "Le détail des écritures suit le tableau.")
    for x in pl["comptes"]:
        f.ligne([x["compte"], x["libelle"], _v(x["ouverture"]), _v(x["debits"]), _v(x["credits"]), _v(x["solde"]),
                 x["juridique"], x["textes"]], fonds={5: "rouge" if chiffres(x["compte"]).startswith(("3463", "2415")) and x["solde"] > 0.01 else None})
    if pl["lies"]:
        f.section("Clients ou fournisseurs qui portent le nom d'un associé")
        for c, lib, mots in pl["lies"]:
            f.ligne([c, lib, None, None, None, None, "Nom commun : " + ", ".join(mots)])
    f.section("Détail des écritures")
    for x in pl["comptes"]:
        for l in sorted(x["lignes"], key=lambda l: (l.date or datetime.min.date()))[:200]:
            f.ligne([x["compte"], f"{l.date:%d/%m/%Y} {l.journal} {l.piece} — {l.libelle}" if l.date else l.libelle, None,
                     _v(l.debit) or None, _v(l.credit) or None])
    f.fin()


def feuille_immos(wb: Workbook, sous: str, lignes: list[dict]) -> None:
    if not lignes:
        return
    f = Feuille(wb, "Immobilisations", "Tableau des immobilisations et des amortissements", sous,
                ["Poste", "Intitulé", "Brut à l'ouverture", "Acquisitions", "Sorties", "Brut à la clôture", "Amortissements à l'ouverture",
                 "Dotations", "Reprises et sorties", "Amortissements à la clôture", "Valeur nette", "Taux apparent"],
                [8, 40, 16, 16, 15, 16, 16, 15, 15, 16, 16, 11], enroule=(1,),
                intro="Reconstitué à partir des comptes 2 et 28. Taux apparent : dotations / (brut à l'ouverture + moitié des "
                      "acquisitions). À rapprocher du tableau des immobilisations du client.")
    debut = f.r
    for x in lignes:
        f.ligne([x["poste"], x["libelle"], _v(x["brut_ouv"]), _v(x["acquisitions"]), _v(x["sorties"]), _v(x["brut"]),
                 _v(x["amort_ouv"]), _v(x["dotations"]), _v(x["amort_sorties"]), _v(x["amort"]), _v(x["vnc"]), x["taux"]],
                formats={11: PCT}, fonds={10: "rouge" if x["vnc"] < -0.01 else None})
    fin = f.r - 1
    f.ligne(["Total", None, *[f"=SUM({c}{debut}:{c}{fin})" for c in "CDEFGHIJK"]], style="total")
    for c in "CDEFGHIJK":
        f.ws[f"{c}{f.r - 1}"].number_format = NUM


# ------------------------------------------------------------------ liasse fiscale
def feuille_liasse(wb: Workbook, sous: str, res: dict | None) -> None:
    if not res:
        return
    from .grand_livre import fr
    f = Feuille(wb, "Liasse fiscale", "Liasse fiscale : rapprochement et lecture des tableaux", sous,
                ["Tableau", "Ligne ou élément", "Liasse", "Comptabilité", "Écart", "Base de comparaison", "Lecture"],
                [16, 46, 16, 16, 15, 34, 70], enroule=(1, 5, 6),
                intro="Chaque tableau de la liasse est rapproché de la balance, puis lu pour ce qu'il dit des associés, de la "
                      "distribution, des bailleurs, des prêteurs et des sociétés détenues. Un écart en rouge est à expliquer "
                      "avant le dépôt. Les constats correspondants figurent dans « Points à traiter ».")
    i = res["identification"]
    f.section("Identification")
    periode = (f"du {i['du']:%d/%m/%Y} au {i['au']:%d/%m/%Y}" if hasattr(i.get("du"), "strftime") and hasattr(i.get("au"), "strftime")
               else "")
    for lib, v in (("Raison sociale", i.get("raison_sociale")), ("Identifiant fiscal", i.get("if")), ("ICE", i.get("ice")),
                   ("Registre du commerce", i.get("rc")), ("Exercice", periode),
                   ("Forme juridique retenue", res.get("forme") or "non déterminée"),
                   ("Liasse lue", res["fichier"]), ("Liasse de l'exercice précédent", res.get("fichier_n1") or "non fournie")):
        f.ligne(["", lib, None, None, None, None, v or ""])
    for n in res.get("notes") or []:
        f.note(n)

    f.section("Rapprochement avec la comptabilité")
    groupe = None
    for x in res["rapprochements"]:
        if x["tableau"] != groupe:
            groupe = x["tableau"]
        rouge = abs(x["ecart"]) > 1.5
        f.ligne([x["tableau"], x["ligne"], _v(x["liasse"]), _v(x["compta"]), _v(x["ecart"]), x["base"], ""],
                fonds={4: "rouge" if rouge else "vert"})

    sec = res["sections"]
    t3 = [x for x in sec["t3"] if (x["attendu"] or 0) or (x["porte"] or 0) or x["attendu"] is None]
    if t3:
        f.section("Passage du résultat comptable au résultat fiscal (tableau 3)")
        f.ligne(["Articles", "Règle", "Porté à la liasse", "Attendu", "Écart", "", "Lecture"], style="rubrique")
        for x in t3:
            manque = x["attendu"] is not None and x["ecart"] is not None and x["ecart"] < -1.5
            f.ligne([x["articles"], x["regle"], _v(x["porte"]), _v(x["attendu"]), _v(x["ecart"]), "", x["lecture"]],
                    fonds={4: "rouge" if manque else None})
    if sec["associes"]:
        f.section("Associés (tableau 13)")
        f.ligne(["Part du capital", "Associé", "Titres au début", "Titres à la fin", "", "Type", "Conséquence"], style="rubrique")
        for x in sec["associes"]:
            consequence = {"sm": "Dividendes exonérés de retenue sur attestation de propriété des titres (art. 6-I-C-1°)",
                           "se": "Non-résident : retenue sur dividendes et intérêts, sous réserve de la convention fiscale",
                           "pe": "Personne physique non résidente : retenue sur dividendes, sous réserve de la convention fiscale",
                           "pp": "Personne physique : retenue libératoire sur dividendes et sur intérêts des comptes courants"}.get(
                x["code"], "Type à identifier pour déterminer la retenue")
            f.ligne([x["part"], x["nom"], x["titres_n1"], x["titres_n"], None, x["type"], consequence],
                    formats={0: PCT, 2: "#,##0", 3: "#,##0"})
    if sec["dividendes"]:
        f.section("Dividendes distribués et retenue à la source (tableau 14)")
        f.ligne(["Taux", "Associé", "Dividende", "Retenue", "", "Type", "Régime"], style="rubrique")
        for x in sec["dividendes"]:
            f.ligne([x["taux"], x["nom"], _v(x["dividende"]), _v(x["retenue"]), None, x["type"], x["regime"]],
                    formats={0: PCT})
    if sec["bailleurs"]:
        f.section("Locations et retenue à la source sur les loyers (tableau 19)")
        f.ligne(["Taux", "Bailleur", "Loyer annuel", "Retenue", "", "Bien loué", "Régime"], style="rubrique")
        for x in sec["bailleurs"]:
            f.ligne([x["taux"], x["nom"] + (" (associé)" if x["lie"] else ""), _v(x["annuel"]), _v(x["retenue"]), None,
                     f"{x['bien']} — {x['type']}", x["regime"]], formats={0: PCT}, fonds={1: "orange" if x["lie"] else None})
    if sec["prets"]:
        f.section("Prêts et comptes courants rémunérés (tableau 18)")
        f.ligne(["Prêteur", "Nom", "Montant prêté", "Intérêts de l'exercice", "Retenue de 20 %", "Type", "Taux"], style="rubrique")
        for x in sec["prets"]:
            t = x["taux"] or 0
            f.ligne([x["zone"], x["nom"], _v(x["montant"]), _v(x["interets"]), _v(x["retenue"]), x["type"],
                     (t if t < 1 else t / 100) or None], formats={6: PCT})
    if sec["participations"]:
        f.section("Sociétés détenues (tableau 11)")
        f.ligne(["Part détenue", "Société", "Valeur nette", "Quote-part de la situation nette", "Produits inscrits",
                 "Comptes où elle apparaît", "Lecture"], style="rubrique")
        for x in sec["participations"]:
            deprec = x["quote_part"] is not None and x["vnc"] > (x["quote_part"] or 0) + 1.5
            lecture = ("Partie liée" + (", sans identifiant fiscal marocain : prix de transfert à justifier" if x["etrangere"] else "")
                       + ("; valeur nette supérieure à la quote-part de situation nette" if deprec else ""))
            f.ligne([x["part"] or None, x["nom"], _v(x["vnc"]), _v(x["quote_part"]),
                     _v(x["produits"]) if isinstance(x["produits"], (int, float)) else None, x["comptes"], lecture],
                    formats={0: PCT}, fonds={3: "orange" if deprec else None})
    if sec["methodes"]:
        f.section("Méthodes, changements et dérogations déclarés (C6, A2, T220)")
        for x in sec["methodes"]:
            f.ligne([x["tableau"], x["texte"], None, None, None, "", ""])
    f.fin()


# ------------------------------------------------------------------ synthèse
def feuille_synthese(wb: Workbook, societe: str, exercice: str, periode: str, pts: list[dict], demandes: list[dict],
                     total_prop: float, nb_prop: int, chiffres_cles: list[tuple], notes_secteur: list[str],
                     limites: list[str], plan: list[tuple], suivi: dict) -> None:
    ws = wb.create_sheet("Synthèse", 0)
    ws.sheet_view.showGridLines = False
    for col, w in zip("ABCDEFG", (30, 14, 14, 14, 14, 14, 50)):
        ws.column_dimensions[col].width = w
    ws["A1"], ws["A1"].font = f"Revue des comptes — {societe}".rstrip(" —"), TITRE
    ws["A2"], ws["A2"].font = f"Exercice {exercice}" + (f", {periode}" if periode else ""), Font(name=POLICE, size=12, bold=True)
    ws["A3"], ws["A3"].font = f"Situation au {datetime.now():%d/%m/%Y}. Montants en dirhams.", SOUS
    r = 5
    statut = {}
    for p in pts:
        statut[p["numero"]] = suivi.get(cle_point(p["ref"], p["point"]), {}).get("Statut", "À faire")
    r = _titre(ws, r, "Où en est la revue")
    r = _entetes(ws, r, ["Cycle", "Anomalies", "À vérifier", "Informations", "Réglés", "Pièces demandées", "Le point le plus grave"])
    feuilles = set(wb.sheetnames)
    cible = {"Écritures inhabituelles": "Écritures inhabituelles", "Statistiques des montants": "Statistiques des montants",
             "Trésorerie": "Banque", "TVA": "TVA", "Paie": "Paie", "Clients et ventes": "Clients et fournisseurs",
             "Fournisseurs et achats": "Clients et fournisseurs", "Immobilisations": "Immobilisations",
             "Associés et parties liées": "Parties liées", "Liasse fiscale": "Liasse fiscale"}
    debut = r
    for cyc in CYCLES:
        ps = [p for p in pts if p["cycle"] == cyc]
        ds = [d for d in demandes if d["cycle"] == cyc]
        if not ps and not ds:
            continue
        n = {g: sum(1 for p in ps if p["gravite"] == g) for g in ORDRE}
        regles = sum(1 for p in ps if statut[p["numero"]] in ("Réglé", "Sans suite"))
        pire = ps[0]["point"] if ps else ""
        feuille = cible.get(cyc)
        _cellule(ws, r, 1, cyc, gras=True, lien=f"#'{feuille}'!A1" if feuille in feuilles else None)
        _cellule(ws, r, 2, n["anomalie"] or None, "0", "rouge" if n["anomalie"] else None)
        _cellule(ws, r, 3, n["attention"] or None, "0", "orange" if n["attention"] else None)
        _cellule(ws, r, 4, n["information"] or None, "0")
        _cellule(ws, r, 5, regles or None, "0", "vert" if regles else None)
        _cellule(ws, r, 6, len(ds) or None, "0")
        texte = (pire[:160] + "…") if len(pire) > 160 else pire
        _cellule(ws, r, 7, texte, enroule=True)
        ws.row_dimensions[r].height = 15 * max(1, len(texte) // 52 + 1)
        r += 1
    _cellule(ws, r, 1, "Total", gras=True)
    for c in range(2, 7):
        L = "ABCDEFG"[c - 1]
        _cellule(ws, r, c, f"=SUM({L}{debut}:{L}{r - 1})", "0", gras=True).fill = FOND["total"]
    ws.cell(r, 1).fill = FOND["total"]
    r += 2
    if chiffres_cles:
        r = _titre(ws, r, "Chiffres clés")
        r = _entetes(ws, r, ["", "Exercice", "Exercice précédent", "Variation"])
        for lib, a, b in chiffres_cles:
            _cellule(ws, r, 1, lib)
            _cellule(ws, r, 2, _v(a))
            _cellule(ws, r, 3, _v(b))
            _cellule(ws, r, 4, (a - b) / abs(b) if a is not None and b not in (None, 0) else None, PCT)
            r += 1
        r += 1
    r = _titre(ws, r, "À traiter en premier")
    prem = [p for p in pts if p["gravite"] == "anomalie" and statut[p["numero"]] not in ("Réglé", "Sans suite")][:10]
    if not prem:
        prem = [p for p in pts if p["gravite"] == "attention" and statut[p["numero"]] not in ("Réglé", "Sans suite")][:10]
    if prem:
        r = _entetes(ws, r, ["Cycle", "N°", "Montant", "", "", "", "Point relevé"])
        for p in prem:
            _cellule(ws, r, 1, p["cycle"])
            _cellule(ws, r, 2, p["numero"], "0", lien=f"#'Points à traiter'!A{p['numero'] + 5}")
            _cellule(ws, r, 3, _v(p["montant"]))
            ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
            _cellule(ws, r, 7, p["point"][:220], enroule=True)
            ws.row_dimensions[r].height = 15 * max(2, len(p["point"][:220]) // 60 + 1)
            r += 1
    else:
        ws.cell(r, 1, "Aucun point ouvert.").font = TEXTE
        r += 1
    r += 1
    r = _titre(ws, r, "Écritures proposées")
    ws.cell(r, 1, (pluriel(nb_prop, "proposition") + (f" ; effet chiffré sur le résultat : {fr_montant(total_prop)} DH" if total_prop
                                                      else " ; effet sur le résultat à chiffrer"))
            if nb_prop else "Aucune écriture proposée.").font = TEXTE
    r += 2
    if notes_secteur:
        r = _titre(ws, r, "Points propres au secteur")
        for n in notes_secteur:
            c = ws.cell(r, 1, "•  " + n)
            c.font, c.alignment = TEXTE, Alignment(wrap_text=True, vertical="top")
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
            ws.row_dimensions[r].height = 15 * max(1, len(n) // 130 + 1)
            r += 1
        r += 1
    if limites:
        r = _titre(ws, r, "Ce que la revue n'a pas pu couvrir")
        for n in limites:
            c = ws.cell(r, 1, "•  " + n)
            c.font, c.alignment = TEXTE, Alignment(wrap_text=True, vertical="top")
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
            ws.row_dimensions[r].height = 15 * max(1, len(n) // 130 + 1)
            r += 1
        r += 1
    r = _titre(ws, r, "Contenu du classeur")
    for groupe, noms in plan:
        presents = [(n, d) for n, d in noms if n in wb.sheetnames]
        if not presents:
            continue
        ws.cell(r, 1, groupe).font = GRAS
        r += 1
        for nom, desc in presents:
            c = ws.cell(r, 1, "   " + nom)
            c.hyperlink, c.font = f"#'{nom}'!A1", LIEN
            ws.cell(r, 2, desc).font = TEXTE
            ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=7)
            r += 1
    ws.freeze_panes = "A5"
    ps = ws.page_setup
    ps.orientation, ps.fitToWidth, ps.fitToHeight = "portrait", 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


PLAN = [("Travail de revue", [("Points à traiter", "Tous les points relevés, avec la réponse et le statut"),
                              ("Pièces à demander", "Documents à obtenir du client, par cycle"),
                              ("Écritures proposées", "Corrections et retraitements à discuter"),
                              ("Écritures à examiner", "Chaque écriture signalée, de la plus à la moins sensible")]),
        ("Grand livre", [("Écritures inhabituelles", "Chaque contrôle sur les écritures et tous les cas relevés"),
                         ("Statistiques des montants", "Répartition, plus gros montants, montants par compte, montants extrêmes, "
                                                       "montants ronds, loi de Benford")]),
        ("Analyses par cycle", [("Banque", "Rapprochement des relevés avec le compte de banque"),
                                ("TVA", "TVA facturée, récupérable, déclarée et payée, mois par mois"),
                                ("Paie", "Salaires, charges sociales, IR retenu et versements, mois par mois"),
                                ("Clients et fournisseurs", "Ancienneté des soldes"),
                                ("Parties liées", "Opérations avec les associés et dirigeants"),
                                ("Immobilisations", "Mouvements des immobilisations et des amortissements"),
                                ("Ratios", "Structure, liquidité, rotations, rentabilité et fiscalité, sur deux exercices"),
                                ("Liasse fiscale", "Liasse rapprochée de la comptabilité, passage au résultat fiscal, associés, "
                                                   "bailleurs, prêteurs et sociétés détenues")]),
        ("Détail", [("Comptes sensibles", "Comptes à risque par leur nature, quel que soit le montant"),
                    ("Fiscal et juridique par compte", "Impôt ou règle de droit en jeu pour chaque compte concerné"),
                    ("Échéancier fiscal", "Déclarations et versements liés à l'exercice"),
                    ("Balance", "Tous les comptes, leur origine et leurs risques"),
                    ("Journaux", "Journaux et ce qu'ils contiennent"),
                    ("Profil du grand livre", "Volumes, saisonnalité, opérations diverses"),
                    ("Benford", "Répartition des premiers chiffres des montants"),
                    ("Traçabilité", "Fichiers lus, réglages et références des textes")])]
ORDRE_FEUILLES = ["Synthèse"] + [n for _, ns in PLAN for n, _ in ns]


def ordonner(wb: Workbook) -> None:
    rang = {n: i for i, n in enumerate(ORDRE_FEUILLES)}
    wb._sheets.sort(key=lambda ws: rang.get(ws.title, 50))
    wb.active = 0


# ------------------------------------------------------------------ fichier client
def ecrire_demande_client(chemin: str, societe: str, exercice: str, demandes: list[dict]) -> None:
    wb = Workbook()
    wb.remove(wb.active)
    f = Feuille(wb, "Demande de pièces", f"Demande de pièces justificatives — {societe}".rstrip(" —"), f"Exercice {exercice}",
                ["N°", "Rubrique", "Document demandé", "Référence", "Date", "Montant", "Libellé", "Transmis le", "Vos observations"],
                [6, 20, 56, 24, 11, 15, 36, 13, 40], filtre=True, enroule=(2, 3, 6, 8),
                intro="Merci de nous transmettre les documents ci-dessous. Pour chaque ligne, indiquez la date d'envoi ou vos "
                      "observations. Les lignes marquées en orange sont les plus urgentes.")
    for i, d in enumerate(demandes, 1):
        f.ligne([i, d["cycle"], d["piece"], d["reference"],
                 d["date"].strftime("%d/%m/%Y") if hasattr(d["date"], "strftime") else (d["date"] or ""), _v(d["montant"]),
                 d.get("libelle", ""), None, None], fonds={0: "orange" if d["priorite"] == 1 else None}, formats={0: "0"})
    if not demandes:
        f.note("Aucun document à demander à ce stade.")
    f.fin()
    wb.save(chemin)


# ------------------------------------------------------------------ grand livre : écritures inhabituelles et statistiques
def _date(d) -> str:
    return d.strftime("%d/%m/%Y") if hasattr(d, "strftime") else (str(d) if d else "")


def _sections_tests(f: Feuille, tests: list[dict], nom: str, liens: dict) -> None:
    for t in sorted(tests, key=lambda t: (ORDRE[t["gravite"]], t["ref"], t["titre"])):
        lib, fond = GRAVITE[t["gravite"]]
        n = len(t.get("cas") or [])
        entete = f"{t['ref']} · {t['titre']} — {lib}" + (f" — {pluriel(t['nombre'], 'cas', 'cas')}" if t.get("nombre") else "") + \
                 (f", {fr_montant(t['montant'])} DH" if t.get("montant") else "")
        liens[(t["ref"], t["titre"])] = f"#'{nom}'!A{f.r}"
        f.section(entete)
        f.ws.cell(f.r - 1, 1).fill = FOND[fond]
        if not re.fullmatch(r"\d+ (écriture|ligne|paiement|cas)\(s\)\.?", t["constat"].strip()):
            f.note(fr_texte(t["constat"]))
        angles = " · ".join(f"{k} : {fr_texte(v).rstrip('.')}" for k, v in (("Comptable", t["comptable"]), ("Fiscal", t["fiscal"]),
                                                                              ("Juridique", t["juridique"]), ("À faire", t["diligence"]))
                            if v and v.strip() not in ("—", "-"))
        if angles:
            f.note(angles + ".")
        for c in (t.get("cas") or []):
            f.ligne([_date(c["date"]), c["journal"], c["piece"], c["libelle"], fr_texte(c["detail"]), _v(c["montant"]) if c["montant"] else None])
        if n and t.get("nombre") and t["nombre"] > n:
            f.note(f"… {t['nombre'] - n} autres cas non listés.")
        f.vide()


def feuille_inhabituelles(wb: Workbook, sous: str, anom: dict, liens: dict) -> None:
    tests = [t for t in anom["tests"] if est_inhabituelle(t)]
    f = Feuille(wb, "Écritures inhabituelles", "Écritures inhabituelles", sous,
                ["Date", "Journal", "Pièce", "Libellé de l'écriture", "Ce qui est inhabituel", "Montant", "Votre conclusion"],
                [11, 9, 14, 40, 70, 15, 36], enroule=(3, 4, 6),
                intro="Chaque contrôle sur les écritures, du plus grave au moins grave, avec tous les cas relevés : associations de comptes "
                      "suspectes, contreparties qui sortent du fonctionnement normal du compte, opérations saisies hors de leur journal, "
                      "doublons, annulations autour de la clôture, tests fiscaux par écriture. Un cas n'est pas écarté pour son faible montant.")
    if not tests:
        f.note("Aucune écriture inhabituelle relevée.")
    _sections_tests(f, tests, "Écritures inhabituelles", liens)


def feuille_statistiques(wb: Workbook, sous: str, P: dict | None, anom: dict, liens: dict) -> None:
    tests = [t for t in anom["tests"] if est_statistique(t)]
    f = Feuille(wb, "Statistiques des montants", "Statistiques des montants", sous,
                ["", "Lignes", "Part des lignes", "Montant", "Part du montant", "Repère", "Détail"],
                [44, 12, 13, 18, 14, 14, 70], enroule=(0, 6),
                intro="Comment se répartissent les montants du grand livre (à-nouveaux exclus), et ce qui s'écarte de l'habituel. "
                      "Une statistique ne prouve rien : elle montre où regarder.")
    M = (P or {}).get("montants")
    if M:
        f.section("En bref")
        f.ligne(["Lignes examinées", M["lignes"], None, _v(M["total"])], formats={1: "#,##0"})
        f.ligne(["Montant médian d'une ligne", None, None, _v(M["mediane"])])
        f.ligne(["Montants ronds (multiples de 1 000, parmi les lignes d'au moins 1 000)", M["ronds"], M["part_ronds"]],
                formats={1: "#,##0", 2: PCT})
        b = (P or {}).get("benford", {})
        if b.get("conclusion"):
            f.ligne(["Loi de Benford (premier chiffre)", b.get("n"), None, None, None, None, fr_texte(b["conclusion"])], formats={1: "#,##0"})
            f.ws.cell(f.r - 1, 1).hyperlink, f.ws.cell(f.r - 1, 1).font = "#'Benford'!A1", Font(name=POLICE, size=10, color="0563C1")
        f.vide()
        f.section("Répartition des montants par tranche")
        for x in M["tranches"]:
            f.ligne([x["tranche"], x["lignes"], x["part_lignes"], _v(x["montant"]), x["part_montant"]],
                    formats={1: "#,##0", 2: PCT, 4: PCT})
        f.vide()
        f.section("Les 25 montants les plus élevés")
        f.ligne(["Date, journal, pièce", "Compte", "Sens", "Montant", None, None, "Libellé"], style="rubrique")
        for x in M["plus_gros"]:
            f.ligne([f"{_date(x['date'])}  {x['journal']} {x['piece']}".strip(), x["compte"], "Débit" if x["sens"] == "D" else "Crédit",
                     _v(x["montant"]), None, None, x["libelle"]])
        f.vide()
        f.section("Montants par compte (les 30 comptes les plus mouvementés)")
        f.ligne(["Compte", "Lignes", "Médiane", "Moyenne", "Maximum", "Maximum / médiane", "Intitulé"], style="rubrique")
        from . import reglages as R
        for x in M["comptes"]:
            f.ligne([x["compte"], x["lignes"], _v(x["mediane"]), _v(x["moyenne"]), _v(x["maximum"]),
                     round(x["rapport"], 1) if x["rapport"] else None, x["libelle"]],
                    formats={1: "#,##0", 2: NUM, 5: '0.0" x"'},
                    fonds={5: "orange" if x["rapport"] and x["rapport"] >= R.s("extreme_ratio") * 10 else None})
        f.note("Un maximum très supérieur à la médiane n'est pas une erreur en soi (une acquisition, un emprunt) ; les montants qui "
               "s'écartent vraiment des habitudes de leur compte sont listés plus bas.")
        f.vide()
    if tests:
        _sections_stat(f, tests, liens)
    elif not M:
        f.note("Aucune statistique disponible.")


def _sections_stat(f: Feuille, tests: list[dict], liens: dict) -> None:
    for t in sorted(tests, key=lambda t: (ORDRE[t["gravite"]], t["ref"])):
        lib, fond = GRAVITE[t["gravite"]]
        entete = f"{t['ref']} · {t['titre']} — {lib}" + (f" — {pluriel(t['nombre'], 'cas', 'cas')}" if t.get("nombre") else "")
        liens[(t["ref"], t["titre"])] = f"#'Statistiques des montants'!A{f.r}"
        f.section(entete)
        f.ws.cell(f.r - 1, 1).fill = FOND[fond]
        if not re.fullmatch(r"\d+ (écriture|ligne|paiement|cas)\(s\)\.?", t["constat"].strip()):
            f.note(fr_texte(t["constat"]))
        angles = " · ".join(f"{k} : {fr_texte(v).rstrip('.')}" for k, v in (("Comptable", t["comptable"]), ("Fiscal", t["fiscal"]),
                                                                              ("Juridique", t["juridique"]), ("À faire", t["diligence"]))
                            if v and v.strip() not in ("—", "-"))
        if angles:
            f.note(angles + ".")
        if t.get("cas"):
            f.ligne(["Date, journal, pièce", None, None, "Montant", None, None, "Détail"], style="rubrique")
        for c in (t.get("cas") or []):
            f.ligne([f"{_date(c['date'])}  {c['journal']} {c['piece']}".strip(), None, None, _v(c["montant"]) if c["montant"] else None,
                     None, None, fr_texte(c["detail"]) + (f" — {c['libelle']}" if c["libelle"] else "")])
        f.vide()
