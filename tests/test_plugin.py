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
        for feuille in ("Synthèse", "Points à traiter", "Pièces à demander", "Écritures proposées", "Écritures à examiner",
                        "TVA", "Paie", "Clients et fournisseurs", "Immobilisations", "Profil du grand livre", "Benford", "Traçabilité"):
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


def releve_depuis_gl(gl_csv, chemin, omis=(5, 17), frais=350.0):
    """Relevé bancaire fabriqué à partir des lignes 5141 du grand livre : deux opérations omises, des frais en plus."""
    lignes = list(csv.reader(open(gl_csv, encoding="utf-8-sig").read().splitlines(), delimiter=";"))[1:]
    f = lambda x: float(x.replace(",", "."))
    bq = [r for r in lignes if r[0].startswith("5141") and r[2] != "AN"]
    solde = sum(f(r[5]) - f(r[6]) for r in lignes if r[0].startswith("5141") and r[2] == "AN")
    ops = [(dt.datetime.strptime(r[1], "%d/%m/%Y").date() + dt.timedelta(days=2), r[4], f(r[6]), f(r[5]))
           for i, r in enumerate(bq) if i not in omis]
    ops.append((dt.date(2025, 6, 30), "FRAIS TENUE DE COMPTE", frais, 0.0))
    with open(chemin, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh, delimiter=";")
        w.writerow(["Date opération", "Libellé", "Débit", "Crédit", "Solde"])
        for d, lib, deb, cre in sorted(ops):
            solde += cre - deb
            w.writerow([d.strftime("%d/%m/%Y"), lib, f"{deb:.2f}".replace(".", ","), f"{cre:.2f}".replace(".", ","),
                        f"{solde:.2f}".replace(".", ",")])
    return [bq[i] for i in omis]


class RevueParCycle(Base):
    def setUp(self):
        super().setUp()
        from cgnc_lib import revue as RV
        self.RV = RV
        self.gl = L.lire_grand_livre(self.gl_csv)
        self.anom = G.anomalies(self.gl, L.balance_depuis_gl(self.gl), "2025")

    def test_cycles(self):
        r = self.RV.revue_complete(self.gl, L.balance_depuis_gl(self.gl), self.anom["periode"], self.anom)
        refs_ = {c["ref"] for c in r["constats"]}
        self.assertTrue({"P4", "P5", "V1", "I1", "T0", "L2"} <= refs_, refs_)
        self.assertEqual(len(r["tva"]), 12)
        self.assertTrue(any(x["poste"] == "234" for x in r["immobilisations"]))
        self.assertTrue({"RF1", "EP2"} <= {p["ref"] for p in r["propositions"]})
        self.assertTrue(any(d["priorite"] == 1 for d in r["demandes"]))
        self.assertTrue(all(x["nature"] in ("Client", "Fournisseur") for x in r["balance_agee"]))

    def test_rapprochement_bancaire(self):
        chemin = self.chemin("releve.csv")
        omis = releve_depuis_gl(self.gl_csv, chemin)
        r = self.RV.revue_complete(self.gl, L.balance_depuis_gl(self.gl), self.anom["periode"], self.anom,
                                   [("releve.csv", self.RV.lire_releve(chemin))])
        rb = r["rapprochements"][0]
        self.assertEqual(rb["ecart"], 0)
        self.assertEqual([o["libelle"] for o in rb["releve_seul"]], ["FRAIS TENUE DE COMPTE"])
        self.assertEqual(sorted(l.piece for l in rb["compta_seule"]), sorted(o[3] for o in omis))

    def test_cycle_des_points(self):
        from cgnc_lib.classeur import cycle_de, fr_texte
        self.assertEqual(cycle_de("CA CA00061 du 2025-02-03 débit 5161 / crédit 1111"), "Capitaux propres")
        self.assertEqual(cycle_de("Journal OD déséquilibré : débit 710,000.00", "Tenue des comptes"), "Tenue des comptes")
        self.assertEqual(cycle_de("4411F002 BETA (débiteur 9,000.00), 4463 Compte courant"), "Associés et parties liées")
        self.assertEqual(fr_texte("débit 15,728,930.14 soit 10.2 %"), "débit 15\u202f728\u202f930,14 soit 10,2 %")

    def test_secteurs_sans_regles(self):
        self.assertIn("agricole", G.secteurs_connus())
        self.assertTrue(any("6-I-A-29°" in n for n in G.notes_secteur("agricole")))
        self.assertEqual(G.notes_secteur("general"), [])


class DossierDeMission(Base):
    MOTS_INTERDITS = ("plugin", "houjja", "claude", " --", "data/")

    def test_creer_inventorier_lancer_et_reprendre(self):
        import shutil
        racine = self.chemin("Dossier client")
        os.makedirs(racine)
        shutil.copy(self.gl_csv, os.path.join(racine, "gl.csv"))
        shutil.copy(self.bal_csv, os.path.join(racine, "balance.csv"))
        d = cli("dossier", "creer", racine, "--societe", "TEST", "--exercice", "2025")
        self.assertEqual({x["vers"] for x in d["fichiers_classes"]}, {"1 Balance", "2 Grand livre"})
        manquants = " ".join(m["document"] for m in d["inventaire"]["manquants"])
        self.assertIn("Relevés bancaires", manquants)
        releve_depuis_gl(self.gl_csv, os.path.join(racine, "4 Banque", "releve.csv"))
        r1 = cli("dossier", "lancer", racine)
        trav = os.path.join(racine, "9 Travaux")
        for n in ("Revue des comptes.xlsx", "Note de synthèse.docx", "Demande de pièces.xlsx", "États de synthèse.xlsx"):
            self.assertTrue(os.path.exists(os.path.join(trav, n)), n)
        self.assertNotIn("Relevés bancaires", " ".join(m["document"] for m in r1["inventaire"]["manquants"]))
        # le réviseur répond à un point, puis la revue est relancée : la réponse et le statut sont repris
        chemin = os.path.join(trav, "Revue des comptes.xlsx")
        wb = openpyxl.load_workbook(chemin)
        ws = wb["Points à traiter"]
        point = ws["D6"].value
        ws["K6"], ws["L6"] = "Corrigé par le client", "Réglé"
        wb.save(chemin)
        r2 = cli("dossier", "lancer", racine)
        self.assertTrue(r2["versions_archivees"])
        ws = openpyxl.load_workbook(chemin)["Points à traiter"]
        ligne = next(r for r in ws.iter_rows(min_row=6, values_only=True) if r[3] == point)
        self.assertEqual((ligne[10], ligne[11]), ("Corrigé par le client", "Réglé"))
        # le fichier destiné au client ne dit pas pourquoi la pièce est demandée
        entete = [c.value for c in openpyxl.load_workbook(os.path.join(trav, "Demande de pièces.xlsx")).active[5]]
        self.assertNotIn("Pourquoi", entete)
        # la note de synthèse est un document Word lisible
        import zipfile
        with zipfile.ZipFile(os.path.join(trav, "Note de synthèse.docx")) as z:
            self.assertIn("Note de synthèse", z.read("word/document.xml").decode("utf-8"))

    def test_classeur_sans_mention_de_l_outil(self):
        sortie = self.chemin("revue.xlsx")
        cli("audit", "--gl", self.gl_csv, "--balance", self.bal_csv, "--exercice", "2026", "--societe", "TEST", "--sortie", sortie,
            "--note", self.chemin("note.docx"))
        wb = openpyxl.load_workbook(sortie)
        for ws in wb:
            for ligne in ws.iter_rows(values_only=True):
                for v in ligne:
                    if isinstance(v, str) and not v.startswith("="):
                        for mot in self.MOTS_INTERDITS:
                            self.assertNotIn(mot, v.lower(), f"{ws.title} : {v[:120]}")
        import zipfile
        with zipfile.ZipFile(self.chemin("note.docx")) as z:
            texte = z.read("word/document.xml").decode("utf-8").lower()
        for mot in self.MOTS_INTERDITS:
            self.assertNotIn(mot, texte)

    def test_tendance(self):
        b2 = self.chemin("balance_bis.csv")
        lignes = list(csv.reader(open(self.bal_csv, encoding="utf-8-sig").read().splitlines(), delimiter=";"))
        with open(b2, "w", newline="", encoding="utf-8") as f:
            csv.writer(f, delimiter=";").writerows(lignes)
        d = cli("tendance", "--balance", self.bal_csv, "--balance", b2, "--exercices", "2024,2025", "--sortie", self.chemin("evol.xlsx"))
        self.assertEqual(d["exercices"], ["2024", "2025"])
        ca = d["chiffres"]["Chiffre d'affaires"]
        self.assertEqual(ca[0], ca[1])
        self.assertTrue(os.path.exists(self.chemin("evol.xlsx")))


class LiasseFiscale(Base):
    def setUp(self):
        super().setUp()
        self.liasse = generer.generer_liasse(self.chemin("liasse.xlsx"), self.bal_csv)

    def test_lecture_et_nature(self):
        from cgnc_lib import dossier as D
        from cgnc_lib import liasse_lecture as LL
        self.assertEqual(LL.nature(self.liasse), "liasse")
        self.assertEqual(D.type_fichier(self.liasse), "liasse")
        self.assertIsNone(LL.nature(self.bal_csv))
        L_ = LL.lire(self.liasse)
        self.assertEqual(L_["annee"], 2025)
        self.assertEqual(len(L_["t13"]["associes"]), 2)
        self.assertEqual(L_["t14"]["affectation"]["dividendes"], 50000)

    def test_controles(self):
        from cgnc_lib import liasse_controles as LC
        from cgnc_lib import liasse_lecture as LL
        bal = L.lire_balance(self.bal_csv)
        r = LC.controler(LL.lire(self.liasse), None, bal, forme="SARL", exercice="2025")
        ecarts = [x for x in r["rapprochements"] if abs(x["ecart"]) > 1.5 and x["tableau"] in ("Bilan actif", "Bilan passif", "CPC")]
        self.assertEqual(ecarts, [], "une liasse tirée de la balance doit concorder")
        titres_ = {c["titre"] for c in r["constats"]}
        for t in ("Mouvements de titres entre associés", "Dotation à la réserve légale insuffisante",
                  "Retenue à la source sur les dividendes distribués", "Locations comptabilisées sans tableau 19"):
            self.assertIn(t, titres_)
        div = {x["nom"]: x for x in r["sections"]["dividendes"]}
        self.assertEqual(div["ALPHA HOLDING"]["retenue"], 0.0)
        self.assertAlmostEqual(div["Ahmed TEST"]["retenue"], round(50000 * 4000 / 6000 * 0.125, 2), places=2)
        self.assertTrue(any(d["piece"].startswith("Actes de cession") for d in r["demandes"]))

    def test_onglet_de_la_revue(self):
        sortie = self.chemin("revue_liasse.xlsx")
        d = cli("audit", "--balance", self.bal_csv, "--gl", self.gl_csv, "--exercice", "2025", "--societe", "TEST",
                "--liasse", self.liasse, "--forme", "SARL", "--sortie", sortie)
        self.assertIn("Liasse fiscale", d["points"]["par_cycle"])
        wb = openpyxl.load_workbook(sortie)
        self.assertIn("Liasse fiscale", wb.sheetnames)
        for ws in wb:
            for ligne in ws.iter_rows(values_only=True):
                for v in ligne:
                    if isinstance(v, str) and not v.startswith("="):
                        for mot in DossierDeMission.MOTS_INTERDITS:
                            self.assertNotIn(mot, v.lower(), f"{ws.title} : {v[:120]}")


class Ratios(Base):
    def test_comptes_retenus(self):
        from cgnc_lib import ratios as RA
        bal = L.lire_balance(self.bal_csv)
        r = RA.preparer(bal, None, None, [], "2025", "SARL")
        par = {x["cle"]: x for x in r["lignes"]}
        achats = bal.somme(("6111", "6121", "6122", "6123", "6125", "6126", "613", "614")) + bal.somme(("34552",), "md")
        from cgnc_lib import etats as E
        fournisseurs = E.calculer(bal)["passif"]["441"]  # soldes créditeurs, comme au bilan
        self.assertAlmostEqual(par["dpo"]["n"], fournisseurs / achats * 360, places=4)
        ca = -bal.somme(("711", "712"))
        self.assertAlmostEqual(par["marge_brute"]["n"], (-bal.somme(("711",)) - bal.somme(("611",))) / -bal.somme(("711",)), places=4)
        self.assertAlmostEqual(par["interets_ca"]["n"], bal.somme(("631",)) / ca, places=6)
        self.assertEqual(r["source_n1"], "soldes d'ouverture de la balance (bilan seulement)")
        self.assertIsNotNone(par["autonomie"]["n1"])
        self.assertIsNone(par["rn_ca"]["n1"])

    def test_exercice_precedent_tire_de_la_liasse(self):
        from cgnc_lib import liasse_lecture as LL
        from cgnc_lib import ratios as RA
        l1 = LL.lire(generer.generer_liasse(self.chemin("liasse_2024.xlsx"), self.bal_csv, annee=2024))
        bal = L.lire_balance(self.bal_csv)
        r = RA.preparer(bal, None, None, [l1], "2025", "")
        self.assertEqual(r["source_n1"], "liasse fiscale de l'exercice précédent")
        par = {x["cle"]: x for x in r["lignes"]}
        for k in ("autonomie", "liq_gen", "rn_ca", "pers_va"):
            self.assertAlmostEqual(par[k]["n"], par[k]["n1"], places=4, msg=k)

    def test_onglet_dans_les_deux_classeurs(self):
        cli("etats", "--balance", self.bal_csv, "--exercice", "2025", "--sortie", self.chemin("etats.xlsx"))
        cli("audit", "--balance", self.bal_csv, "--exercice", "2025", "--sortie", self.chemin("revue_r.xlsx"))
        for n in ("etats.xlsx", "revue_r.xlsx"):
            self.assertIn("Ratios", openpyxl.load_workbook(self.chemin(n)).sheetnames, n)


if __name__ == "__main__":
    unittest.main(verbosity=2)
