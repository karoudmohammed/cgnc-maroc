"""Évolution sur plusieurs exercices : chiffres clés et ratios, une colonne par exercice."""
from __future__ import annotations

from datetime import datetime

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Font

from . import analytique as AN
from . import etats as E
from .sortie import BLANC, BORD, FOND, GRAS, NOTE, NUM, PCT, POLICE, SOUS, TEXTE, TITRE

CHIFFRES = [("Chiffre d'affaires", lambda e, es, r: e["soldes"]["CA"]),
            ("Valeur ajoutée", lambda e, es, r: es["valeur_ajoutee"]),
            ("Excédent brut d'exploitation", lambda e, es, r: es["ebe"]),
            ("Résultat d'exploitation", lambda e, es, r: e["soldes"]["III"]),
            ("Résultat net", lambda e, es, r: e["soldes"]["XIII"]),
            ("Capacité d'autofinancement", lambda e, es, r: es["caf"]),
            ("Capitaux propres", lambda e, es, r: e["masses"]["capitaux_propres"]),
            ("Fonds de roulement", lambda e, es, r: r["frf"]),
            ("Besoin de financement global", lambda e, es, r: r["bfg"]),
            ("Trésorerie nette", lambda e, es, r: r["tn"]),
            ("Total du bilan", lambda e, es, r: e["masses"]["total_actif"])]
FORMATS = {"%": PCT, "DH": NUM, "x": '0.00" x"', "j": '0" j"'}


def calculer(bal) -> dict:
    e = E.calculer(bal)
    es = E.esg(bal, e)
    r = AN.ratios(e, es, bal)
    return {"chiffres": [f(e, es, r) for _, f in CHIFFRES], "ratios": [r.get(k) for _, k, _ in AN.LIB_RATIOS]}


def _signal(vals: list) -> str:
    v = [x for x in vals if x is not None]
    if len(v) < 3:
        return ""
    hausse = all(b > a for a, b in zip(v, v[1:]))
    baisse = all(b < a for a, b in zip(v, v[1:]))
    if not (hausse or baisse) or v[0] == 0:
        return ""
    ecart = (v[-1] - v[0]) / abs(v[0])
    return f"{'hausse' if hausse else 'baisse'} continue ({ecart * 100:+.0f} % sur la période)" if abs(ecart) >= 0.2 else ""


def ecrire_tendance(chemin: str, societe: str, annees: list[str], resultats: list[dict]) -> list[dict]:
    wb = Workbook()
    ws = wb.active
    ws.title = "Évolution"
    ws.sheet_view.showGridLines = False
    n = len(annees)
    ws["A1"], ws["A1"].font = f"Évolution sur {n} exercices — {societe}".rstrip(" —"), TITRE
    ws["A2"], ws["A2"].font = f"Exercices {annees[0]} à {annees[-1]}. Montants en dirhams. Établi le {datetime.now():%d/%m/%Y}.", SOUS
    ws.column_dimensions["A"].width = 62
    for i in range(n + 2):
        ws.column_dimensions[chr(66 + i)].width = 16
    ws.column_dimensions[chr(66 + n + 1)].width = 40
    signaux = []

    def bloc(r, titre, libs, cle, formats):
        for i, h in enumerate([titre, *annees, f"Variation {annees[-2]}-{annees[-1]}" if n > 1 else "", "Tendance"], start=1):
            c = ws.cell(r, i, h)
            c.font, c.fill, c.border = BLANC, FOND["entete"], BORD
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        r += 1
        debut = r
        for k, lib in enumerate(libs):
            vals = [x[cle][k] for x in resultats]
            ws.cell(r, 1, lib).font = TEXTE
            ws.cell(r, 1).border = BORD
            for j, v in enumerate(vals, start=2):
                c = ws.cell(r, j, round(v, 4) if isinstance(v, float) else v)
                c.border, c.font, c.number_format = BORD, TEXTE, formats[k]
            var = (vals[-1] - vals[-2]) / abs(vals[-2]) if n > 1 and vals[-1] is not None and vals[-2] not in (None, 0) else None
            c = ws.cell(r, n + 2, var)
            c.border, c.font, c.number_format = BORD, TEXTE, PCT
            if var is not None and abs(var) >= 0.2:
                c.fill = FOND["orange"]
            sig = _signal(vals)
            c = ws.cell(r, n + 3, sig)
            c.border, c.font = BORD, TEXTE
            if sig:
                c.fill = FOND["orange"]
                signaux.append({"indicateur": lib, "tendance": sig})
            r += 1
        return r, debut

    r, debut_ch = bloc(4, "Chiffres clés", [l for l, _ in CHIFFRES], "chiffres", [NUM] * len(CHIFFRES))
    r, _ = bloc(r + 1, "Ratios", [l for l, _, _ in AN.LIB_RATIOS], "ratios", [FORMATS[u] for _, _, u in AN.LIB_RATIOS])
    r += 1
    ws.cell(r, 1, "Une variation de plus de 20 % d'un exercice à l'autre, ou une évolution dans le même sens sur toute la période, "
                  "est surlignée : elle appelle une explication, pas une conclusion.").font = NOTE
    ws.freeze_panes = "B5"
    if n > 1:
        ch = BarChart()
        ch.title, ch.height, ch.width = "Chiffre d'affaires et résultat net", 8, 18
        for ligne in (debut_ch, debut_ch + 4):
            ch.add_data(Reference(ws, min_col=1, max_col=n + 1, min_row=ligne), from_rows=True, titles_from_data=True)
        ch.set_categories(Reference(ws, min_col=2, max_col=n + 1, min_row=4))
        ws.add_chart(ch, f"{chr(66 + n + 3)}4")
        lc = LineChart()
        lc.title, lc.height, lc.width = "Trésorerie nette et besoin de financement", 8, 18
        for ligne in (debut_ch + 8, debut_ch + 9):
            lc.add_data(Reference(ws, min_col=1, max_col=n + 1, min_row=ligne), from_rows=True, titles_from_data=True)
        lc.set_categories(Reference(ws, min_col=2, max_col=n + 1, min_row=4))
        ws.add_chart(lc, f"{chr(66 + n + 3)}22")
    wb.save(chemin)
    return signaux
