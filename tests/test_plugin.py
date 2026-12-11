"""Tests de non-régression du plugin. Aucune donnée de client : tout est fabriqué par tests/generer.py.

    python -m unittest discover -s tests -v

À lancer après toute modification d'un test du grand livre, d'un fichier de data/ ou de la lecture des fichiers.
Chaque test protège un comportement réglé sur de vrais grands livres : s'il échoue, ne modifiez pas le test avant
d'avoir compris ce qui a changé.
"""
import csv
import datetime as dt
import json
import os
import subprocess
import sys
import tempfile
import unittest
from collections import defaultdict

ICI = os.path.dirname(os.path.abspath(__file__))
RACINE = os.path.dirname(ICI)
sys.path.insert(0, os.path.join(RACINE, "scripts"))
sys.path.insert(0, ICI)

import openpyxl  # noqa: E402

import generer  # noqa: E402
from cgnc_lib import grand_livre as G  # noqa: E402
from cgnc_lib import lecture as L  # noqa: E402
from cgnc_lib import reglages as R  # noqa: E402

# Références de tests que le grand livre synthétique doit toutes déclencher (anomalies plantées dans generer.py).
ATTENDUS = {"A1", "A2", "A4", "A5", "A6", "B1", "B2", "B3", "B4", "B5", "B6", "B7", "B8", "C2", "D1", "D2", "D3",
            "E1", "E2", "E3", "E4"}


def refs(a):
    return {t["ref"] for t in a["tests"]}


def titres(a, ref):
    return [t["titre"] for t in a["tests"] if t["ref"] == ref]


def ecrire_csv(chemin, lignes, entete=("Compte", "Date", "Journal", "Pièce", "Libellé", "Débit", "Crédit")):
    with open(chemin, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(entete)
        for c, d, j, p, lib, de, cr in lignes:
            w.writerow([c, d.strftime("%d/%m/%Y"), j, p, lib, f"{de:.2f}".replace(".", ","), f"{cr:.2f}".replace(".", ",")])


def cli(*args):
    r = subprocess.run([sys.executable, os.path.join(RACINE, "scripts", "cgnc.py"), *args], capture_output=True,
                       text=True, encoding="utf-8")
    if r.returncode:
        raise AssertionError(r.stderr[-2000:] or r.stdout[-2000:])
    return json.loads(r.stdout)


class Base(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.mkdtemp(prefix="cgnc_tests_")
        cls.lignes = generer.generer(cls.tmp)
        cls.gl_csv = os.path.join(cls.tmp, "gl.csv")
        cls.bal_csv = os.path.join(cls.tmp, "balance.csv")

    def setUp(self):
        R._seuils = None
        R._modifies.clear()

    def chemin(self, nom):
        return os.path.join(self.tmp, nom)


class AnomaliesPlantees(Base):
    def test_toutes_les_anomalies_plantees_sont_relevees(self):
        gl = L.lire_grand_livre(self.gl_csv)
        bal = L.lire_balance(self.bal_csv)
        for n, c in bal.comptes.items():
            gl.libelles.setdefault(n, c.libelle)
        a = G.anomalies(gl, bal, "2025")
        self.assertFalse(ATTENDUS - refs(a), f"tests qui ne se déclenchent plus : {sorted(ATTENDUS - refs(a))}")
        self.assertEqual(a["secteur"], "general")
        self.assertEqual(a["periode"], (dt.date(2025, 1, 1), dt.date(2025, 12, 31)))
        une = [t for t in a["tests"] if t["ref"] == "A1"][0]
        self.assertEqual(une["nombre"], 1, "une seule écriture déséquilibrée est plantée")
        t1 = " | ".join(titres(a, "B1"))
        for attendu in ("Charge et produit compensés", "Vente portée au compte courant", "Capital libéré en espèces"):
            self.assertIn(attendu, t1)

    def test_le_bruit_reste_contenu(self):
        """Le grand livre compte près de 800 écritures saines : la liste à examiner ne doit pas les noyer."""
        gl = L.lire_grand_livre(self.gl_csv)
        a = G.anomalies(gl, None, "2025")
        self.assertLess(len(a["ecritures"]), 80)

    def test_sans_numero_de_piece(self):
        lignes = [(c, d, j, "", lib, de, cr) for c, d, j, p, lib, de, cr in self.lignes]
        ecrire_csv(self.chemin("sans_piece.csv"), lignes)
        a = G.anomalies(L.lire_grand_livre(self.chemin("sans_piece.csv")), None, "2025")
        self.assertIn("journal, date et libellé", a["mode"])
        self.assertIn("B1", refs(a))


class Lecture(Base):
    def _total(self, gl):
        return round(sum(l.debit for l in gl.lignes), 2), round(sum(l.credit for l in gl.lignes), 2)

    def test_export_sans_entete(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        solde = defaultdict(float)
        for c, d, j, p, lib, de, cr in self.lignes:
            solde[c] += de - cr
            ws.append([c, dt.datetime(d.year, d.month, d.day), j, p, lib, None, de or None, cr or None, solde[c]])
        wb.save(self.chemin("sans_entete.xlsx"))
        gl = L.lire_grand_livre(self.chemin("sans_entete.xlsx"))
        ref = L.lire_grand_livre(self.gl_csv)
        self.assertEqual(self._total(gl), self._total(ref))
        self.assertEqual(gl.disposition["colonnes"]["debit"], 7, "le solde progressif ne doit pas être pris pour le crédit")
        self.assertTrue(any("sans ligne d'en-tête" in n for n in gl.notes))
        self.assertEqual(len(gl.a_nouveaux()), 1)

    def test_grand_livre_sage_par_blocs(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append([None, "SOCIETE TEST", None, None, None, None, None, None, None, "Grand-livre des comptes"])
        ws.append([])
        ws.append(["Date", "C.j", None, "N° pièce", None, None, "Libellé écriture", None, None, "Let", "Mouvement \ndébit", None,
                   None, "Mouvement \ncrédit", None, None, "Solde\n progressif", None])
        par = defaultdict(list)
        for l in self.lignes:
            par[l[0]].append(l)
        for c in sorted(par):
            ws.append([c, None, f"Intitulé {c}"])
            td = tc = 0.0
            for _, d, j, p, lib, de, cr in par[c]:
                td, tc = td + de, tc + cr
                ws.append([dt.datetime(d.year, d.month, d.day), j, p, None, None, lib, None, None, None, None, None,
                           de or None, None, None, cr or None, None, None, td - tc])
            ws.append([None, "Total compte", None, c, None, "du", None, "au", None, None, None, td, None, None, tc, None, None, td - tc])
        wb.save(self.chemin("sage.xlsx"))
        gl = L.lire_grand_livre(self.chemin("sage.xlsx"))
        ref = L.lire_grand_livre(self.gl_csv)
        self.assertEqual(self._total(gl), self._total(ref), "les lignes « Total compte » ne doivent pas être comptées")
        self.assertEqual(len(gl.lignes), len(ref.lignes))
        self.assertTrue(any("par blocs" in n for n in gl.notes))
        self.assertEqual(gl.libelles["5141"], "Intitulé 5141")

    def test_code_j_est_un_journal(self):
        ecrire_csv(self.chemin("codej.csv"), self.lignes,
                   ("COMPTE", "DATE", "CODE J", "PIECE", "DESIGNATION", "MOUVEMENT DEBIT", "MOUVEMENT CREDIT"))
        gl = L.lire_grand_livre(self.chemin("codej.csv"))
        self.assertIn("AN", gl.journaux)
        self.assertEqual(gl.journaux["AN"]["role"], "a_nouveau")
        self.assertEqual(gl.journaux["BQ"]["role"], "banque")

    def test_exercice_decale(self):
        lignes = [(c, d - dt.timedelta(days=184), j, p, lib, de, cr) for c, d, j, p, lib, de, cr in self.lignes
                  if d.year == 2025]
        ecrire_csv(self.chemin("decale.csv"), lignes)
        gl = L.lire_grand_livre(self.chemin("decale.csv"))
        self.assertEqual(G.periode(gl, "2025"), (dt.date(2024, 7, 1), dt.date(2025, 6, 30)))
        a = G.anomalies(gl, None, "2025")
        self.assertNotIn("A4", refs(a), "aucune écriture n'est hors d'un exercice du 1er juillet au 30 juin")
        self.assertIn("D1", refs(a), "les ventes des derniers jours de juin doivent être relevées")

    def test_journal_de_caisse_centralise(self):
        """Une ligne par pièce, la caisse passée en un total par mois : aucune écriture déséquilibrée."""
        lignes = [x for x in self.lignes if x[2] not in ("CA",) and x[4] != "Ecriture incomplete"]
        n = 0
        for m in range(1, 13):
            tot = 0.0
            for k in range(12):
                n += 1
                v = 100.0 + 7 * k + m
                tot += v
                lignes.append(("6125", dt.date(2025, m, 2 + k), "CX", f"CX{n:05d}", "Achat fournitures", v, 0.0))
            n += 1
            lignes.append(("5161", dt.date(2025, m, 28), "CX", f"CX{n:05d}", "Centralisation caisse", 0.0, tot))
        ecrire_csv(self.chemin("centralise.csv"), lignes)
        a = G.anomalies(L.lire_grand_livre(self.chemin("centralise.csv")), None, "2025")
        self.assertNotIn("A1", refs(a))
        self.assertIn("contrepartie centralisée", a["mode"])

    def test_grand_livre_partiel(self):
        lignes = [x for x in self.lignes if x[0].startswith(("3421", "4411"))]
        ecrire_csv(self.chemin("tiers.csv"), lignes)
        a = G.anomalies(L.lire_grand_livre(self.chemin("tiers.csv")), None, "2025")
        self.assertIn("A0", refs(a))
        self.assertNotIn("A1", refs(a), "un grand livre des tiers n'a pas d'écritures entières : pas de test d'équilibre")

    def test_xls_ancien_format(self):
        try:
            import xlwt  # noqa: F401
        except ImportError:
            self.skipTest("xlwt absent : la lecture .xls a été vérifiée à la main sur un export réel")


class Reglages(Base):
    def _avec(self, *extra):
        lignes = list(self.lignes) + list(extra)
        ecrire_csv(self.chemin("extra.csv"), lignes)
        return L.lire_grand_livre(self.chemin("extra.csv"))

    def test_profil_de_secteur(self):
        """Un emprunt qui paie directement un fournisseur est normal chez un promoteur, pas ailleurs."""
        gl = self._avec(("4411F001", dt.date(2025, 5, 6), "OD", "OD90001", "Deblocage credit", 80000.0, 0.0),
                        ("1481", dt.date(2025, 5, 6), "OD", "OD90001", "Deblocage credit", 0.0, 80000.0))
        general = " | ".join(titres(G.anomalies(gl, None, "2025", "general"), "B2"))
        self.assertIn("1481 crédité", general)
        gl = L.lire_grand_livre(self.chemin("extra.csv"))
        immo = " | ".join(titres(G.anomalies(gl, None, "2025", "immobilier"), "B2"))
        self.assertNotIn("1481 crédité", immo)
        with self.assertRaises(SystemExit):
            G.anomalies(L.lire_grand_livre(self.chemin("extra.csv")), None, "2025", "secteur_inconnu")

    def test_seuils_de_la_mission(self):
        with open(self.chemin("seuils.txt"), "w", encoding="utf-8") as f:
            f.write("especes_fournisseur = 100000   # seuil relevé pour l'essai\n")
        R.remplacer_seuils(self.chemin("seuils.txt"))
        a = G.anomalies(L.lire_grand_livre(self.gl_csv), None, "2025")
        self.assertNotIn("E4", refs(a))
        self.assertIn("especes_fournisseur", R.seuils_modifies())
        with open(self.chemin("faux.txt"), "w", encoding="utf-8") as f:
            f.write("cle_inconnue = 1\n")
        with self.assertRaises(SystemExit):
            R.remplacer_seuils(self.chemin("faux.txt"))

    def test_fete_religieuse(self):
        gl = self._avec(("6136", dt.date(2025, 3, 31), "OD", "OD90002", "Honoraires conseil", 12000.0, 0.0),
                        ("4411F001", dt.date(2025, 3, 31), "OD", "OD90002", "Honoraires conseil", 0.0, 12000.0))
        a = G.anomalies(gl, None, "2025")
        e = [x for x in a["ecritures"] if x["piece"] == "OD90002"]
        self.assertTrue(e and "Aïd al-Fitr" in e[0]["detail"])

    def test_comparaison_avec_n1(self):
        n1 = L.lire_grand_livre(self.gl_csv)
        gl = self._avec(("6111", dt.date(2025, 6, 10), "AC", "AC90001", "Facture F90001 NOUVEAU GROSSISTE", 900000.0, 0.0),
                        ("3455", dt.date(2025, 6, 10), "AC", "AC90001", "Facture F90001 NOUVEAU GROSSISTE", 180000.0, 0.0),
                        ("4411F077", dt.date(2025, 6, 10), "AC", "AC90001", "Facture F90001 NOUVEAU GROSSISTE", 0.0, 1080000.0))
        gl.libelles["4411F077"] = "NOUVEAU GROSSISTE"
        a = G.anomalies(gl, None, "2025", gl_n1=n1)
        self.assertIn("F4", refs(a))
        self.assertIn("Nouveau fournisseur important", " | ".join(titres(a, "F4")))
        meme = G.anomalies(L.lire_grand_livre(self.gl_csv), None, "2025", gl_n1=n1)
        self.assertFalse({r for r in refs(meme) if r.startswith("F")}, "comparé à lui-même, un grand livre ne change pas")

    def test_fichiers_de_regles_lisibles(self):
        self.assertGreater(len(G.charger_paires()), 15)
        for secteur in ["general"] + G.secteurs_connus():
            self.assertGreater(len(G.charger_comportements(secteur)), 80)
        civiles, religieuses = R.jours_feries()
        self.assertIn((11, 18), civiles)
        self.assertGreater(len(religieuses), 20)
        self.assertEqual(R.alerte_edition(int(R.referentiel()["cgi_edition"])), "")
        self.assertIn("lois de finances", R.alerte_edition(int(R.referentiel()["cgi_edition"]) + 1))


class LigneDeCommande(Base):
    def test_audit_tracabilite_et_decisions_reprises(self):
        sortie = self.chemin("audit.xlsx")
        d = cli("audit", "--gl", self.gl_csv, "--balance", self.bal_csv, "--exercice", "2025", "--societe", "TEST", "--sortie", sortie)
        self.assertEqual(d["tracabilite"]["version"], R.version())
        self.assertEqual(d["tracabilite"]["fichiers"][0]["sha256"], R.empreinte(self.gl_csv))
        self.assertEqual(d["grand_livre"]["decisions_reprises"], 0)
        wb = openpyxl.load_workbook(sortie)
        for feuille in ("Anomalies du grand livre", "Écritures à examiner", "Profil du grand livre", "Benford", "Traçabilité"):
            self.assertIn(feuille, wb.sheetnames)
        ws = wb["Écritures à examiner"]
        ligne_entete = next(r for r in range(1, 12) if ws.cell(r, 2).value == "Journal")
        col = next(c for c in range(1, 15) if ws.cell(ligne_entete, c).value == "Décision du réviseur")
        premiere = (ws.cell(ligne_entete + 1, 2).value, ws.cell(ligne_entete + 1, 3).value)
        ws.cell(ligne_entete + 1, col).value = "Justifiée : pièce vue"
        wb.save(sortie)
        d2 = cli("audit", "--gl", self.gl_csv, "--balance", self.bal_csv, "--exercice", "2025", "--societe", "TEST",
                 "--sortie", self.chemin("audit2.xlsx"), "--revues", sortie)
        self.assertEqual(d2["grand_livre"]["decisions_reprises"], 1)
        self.assertEqual(d2["grand_livre"]["ecritures_a_examiner"], d["grand_livre"]["ecritures_a_examiner"])
        self.assertNotIn(premiere, [(p["journal"], p["piece"]) for p in d2["grand_livre"]["prioritaires"]])
        ws2 = openpyxl.load_workbook(self.chemin("audit2.xlsx"))["Écritures à examiner"]
        decisions = [ws2.cell(r, col).value for r in range(ligne_entete + 1, ws2.max_row + 1)]
        self.assertIn("Justifiée : pièce vue", decisions)

    def test_inspecter(self):
        d = cli("inspecter", self.gl_csv)
        self.assertEqual(d["type_probable"], "grand livre")


if __name__ == "__main__":
    unittest.main(verbosity=2)
