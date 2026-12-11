"""Revue par cycle à partir du grand livre : rapprochement bancaire, TVA, paie, balance âgée des tiers, parties liées,
immobilisations, identité des fournisseurs, écritures proposées et pièces à demander.

Chaque contrôle rend des « constats » de même forme que les tests du grand livre (trois angles : comptable, fiscal,
juridique) et, le cas échéant, des pièces à demander au client. Rien n'est conclu : les écritures proposées sont des
propositions à valider par le réviseur.
"""
from __future__ import annotations

import datetime as dt
import re
from collections import Counter, defaultdict
from statistics import median

from . import reglages as R
from .grand_livre import _ecritures, _tiers, fr
from .lecture import TOL, GrandLivre, _role, lire_tableau, nombre, norm, trouver_entete, une_date
from .plan import chiffres, intitule

CYCLES = ["Tenue des comptes", "Trésorerie", "Clients et ventes", "Fournisseurs et achats", "Stocks", "Immobilisations",
          "Paie", "TVA", "Impôts et taxes", "Capitaux propres", "Associés et parties liées", "Clôture", "Liasse fiscale",
          "Comparaison N-1", "Autres"]


def _n(l) -> str:
    return chiffres(l.compte)


class Revue:
    def __init__(self):
        self.constats: list[dict] = []
        self.demandes: list[dict] = []
        self.propositions: list[dict] = []

    def constat(self, cycle, ref, gravite, titre, constat, comptable="", fiscal="", juridique="", diligence="", montant=None):
        self.constats.append({"cycle": cycle, "ref": ref, "gravite": gravite, "titre": titre, "constat": constat,
                              "comptable": comptable, "fiscal": fiscal, "juridique": juridique, "diligence": diligence,
                              "montant": montant})

    def demande(self, cycle, piece, reference="", date=None, montant=None, motif="", priorite=2, libelle=""):
        self.demandes.append({"cycle": cycle, "piece": piece, "reference": reference, "date": date, "montant": montant,
                              "motif": motif, "priorite": priorite, "libelle": libelle})

    def proposer(self, ref, origine, libelle, lignes, effet_resultat, effet_fiscal, condition=""):
        self.propositions.append({"ref": ref, "origine": origine, "libelle": libelle, "lignes": lignes,
                                  "effet_resultat": effet_resultat, "effet_fiscal": effet_fiscal, "condition": condition})


# ===================================================================== rapprochement bancaire
def lire_releve(chemin: str, feuille: str | None = None) -> list[dict]:
    """Relevé bancaire Excel ou CSV : date, libellé, débit et crédit (ou montant signé), solde facultatif."""
    lignes, _, _ = lire_tableau(chemin, feuille)
    h = entete_releve(lignes)
    if h < 0:
        raise SystemExit(f"{chemin} : en-tête du relevé introuvable (colonnes date, libellé, débit, crédit ou montant).")
    idx = {}
    for i, c in enumerate(lignes[h]):
        r = _role(c)
        if r and r not in idx:
            idx[r] = i
    if "date" not in idx or not ({"debit", "credit"} <= set(idx) or "montant" in idx):
        raise SystemExit(f"{chemin} : colonnes date et débit/crédit (ou montant) introuvables dans le relevé.")

    def cell(l, k):
        i = idx.get(k)
        return l[i] if i is not None and i < len(l) else None

    ops = []
    for rang, l in enumerate(lignes[h + 1:], start=h + 2):
        d = une_date(cell(l, "date"))
        if d is None:
            continue
        if "debit" in idx:
            deb, cre = abs(nombre(cell(l, "debit"))), abs(nombre(cell(l, "credit")))
        else:
            m = nombre(cell(l, "montant"))
            deb, cre = (abs(m), 0.0) if m < 0 else (0.0, m)
        if deb < TOL and cre < TOL:
            continue
        s = cell(l, "solde")
        ops.append({"date": d, "libelle": str(cell(l, "libelle") or "").strip(), "debit": deb, "credit": cre,
                    "solde": nombre(s) if s not in (None, "") else None, "rang": rang})
    if not ops:
        raise SystemExit(f"{chemin} : aucune opération lue dans le relevé.")
    return ops


def entete_releve(lignes) -> int:
    """Ligne d'en-tête d'un relevé : une date et des montants (débit et crédit, ou montant signé), pas de numéro de compte."""
    for i, l in enumerate(lignes[:40]):
        roles = {_role(c) for c in l}
        if "date" in roles and "compte" not in roles and ({"debit", "credit"} <= roles or "montant" in roles):
            return i
    return -1


def _apparier(ops, lignes, jours, inverse):
    """Rapproche les opérations du relevé des lignes du compte de banque : même montant, sens opposé, dates proches.
    Convention normale : un débit au relevé (sortie) répond à un crédit du compte 514 en comptabilité."""
    dispo = defaultdict(list)
    for l in lignes:
        if l.debit > TOL:
            dispo[("entree", round(l.debit, 2))].append(l)
        if l.credit > TOL:
            dispo[("sortie", round(l.credit, 2))].append(l)
    pris, paires, seuls = set(), [], []
    for o in sorted(ops, key=lambda o: o["date"]):
        sortie = o["debit"] > TOL
        if inverse:
            sortie = not sortie
        m = round(o["debit"] or o["credit"], 2)
        cands = [l for l in dispo.get(("sortie" if sortie else "entree", m), [])
                 if id(l) not in pris and l.date and abs((l.date - o["date"]).days) <= jours]
        if cands:
            l = min(cands, key=lambda l: abs((l.date - o["date"]).days))
            pris.add(id(l))
            paires.append((o, l))
        else:
            seuls.append(o)
    return paires, seuls, pris


def rapprocher(gl: GrandLivre, releves: list[tuple[str, list[dict]]], rv: Revue, compte: str = "") -> list[dict]:
    an = gl.a_nouveaux()
    jours = int(R.s("rappro_jours"))
    par_cpt = defaultdict(list)
    for l in gl.lignes:
        if _n(l).startswith(("514", "554")) and l.journal not in an:
            par_cpt[l.compte].append(l)
    if not par_cpt:
        rv.constat("Trésorerie", "T0", "information", "Rapprochement bancaire impossible",
                   "Aucun compte de banque (514) mouvementé dans le grand livre")
        return []
    out = []
    for nom, ops in releves:
        du, au = min(o["date"] for o in ops), max(o["date"] for o in ops)
        meilleur = None
        for cpt in ([compte] if compte else sorted(par_cpt, key=lambda c: -len(par_cpt[c]))[:8]):
            lignes = [l for l in par_cpt.get(cpt, []) if l.date and du - dt.timedelta(days=jours) <= l.date <= au + dt.timedelta(days=jours)]
            for inverse in (False, True):
                paires, seuls, pris = _apparier(ops, lignes, jours, inverse)
                if meilleur is None or len(paires) > len(meilleur[2]):
                    meilleur = (cpt, inverse, paires, seuls, pris, lignes)
        cpt, inverse, paires, seuls, pris, lignes = meilleur
        non_releve = [l for l in lignes if id(l) not in pris and du <= l.date <= au]
        # soldes
        solde_compta = sum(l.debit - l.credit for l in gl.lignes if l.compte == cpt and (l.journal in an or (l.date and l.date <= au)))
        soldes = [o for o in ops if o["solde"] is not None]
        solde_banque = soldes[-1]["solde"] if soldes else None
        entrees_seules = sum(o["credit"] if not inverse else o["debit"] for o in seuls)
        sorties_seules = sum(o["debit"] if not inverse else o["credit"] for o in seuls)
        deb_compta_seuls = sum(l.debit for l in non_releve)
        cre_compta_seuls = sum(l.credit for l in non_releve)
        theorique = solde_compta + entrees_seules - sorties_seules - deb_compta_seuls + cre_compta_seuls
        ecart = None
        if solde_banque is not None:
            if abs(-solde_banque - theorique) < abs(solde_banque - theorique):
                solde_banque = -solde_banque
            ecart = round(solde_banque - theorique, 2)
        res = {"releve": nom, "compte": cpt, "libelle_compte": gl.libelles.get(cpt, ""), "du": du, "au": au,
               "operations": len(ops), "rapprochees": len(paires), "inverse": inverse,
               "releve_seul": seuls, "compta_seule": non_releve, "solde_compta": round(solde_compta, 2),
               "solde_banque": solde_banque, "theorique": round(theorique, 2), "ecart": ecart}
        out.append(res)
        lib = f"{nom} / compte {cpt}"
        if ecart is not None and abs(ecart) > TOL:
            rv.constat("Trésorerie", "T1", "anomalie", "Rapprochement bancaire non équilibré",
                       f"{lib} : après prise en compte des opérations non rapprochées, l'écart entre le solde du relevé "
                       f"({fr(solde_banque)}) et le solde comptable ajusté ({fr(theorique)}) est de {fr(ecart)}",
                       "Le solde de la banque doit se justifier par l'état de rapprochement (CGNC, principe de sincérité)",
                       "", "", "Obtenir l'état de rapprochement du client et le relevé complet de la période", ecart)
        vieux = [l for l in non_releve if l.credit > TOL and (au - l.date).days > R.s("rappro_cheque_jours")]
        if vieux:
            rv.constat("Trésorerie", "T2", "attention", "Paiements comptabilisés mais absents du relevé",
                       f"{lib} : {len(vieux)} paiement(s) passés en comptabilité depuis plus de {R.s('rappro_cheque_jours'):.0f} jours "
                       f"sans trace au relevé, {fr(sum(l.credit for l in vieux))} au total",
                       "Chèque non encaissé ou paiement fictif ; un chèque ancien non présenté peut être à annuler", "", "",
                       "Obtenir le relevé du mois suivant la clôture et la liste des chèques émis non encaissés",
                       sum(l.credit for l in vieux))
            for l in sorted(vieux, key=lambda l: -l.credit)[:30]:
                rv.demande("Trésorerie", "Preuve d'encaissement du chèque ou du virement par le bénéficiaire (relevé du mois suivant)",
                           f"{l.journal} {l.piece}", l.date, l.credit, f"Paiement comptabilisé, absent du relevé du compte {cpt}")
        remises = [l for l in non_releve if l.debit > TOL]
        if remises:
            rv.constat("Trésorerie", "T3", "attention", "Encaissements comptabilisés mais absents du relevé",
                       f"{lib} : {len(remises)} encaissement(s) passés en comptabilité sans trace au relevé, "
                       f"{fr(sum(l.debit for l in remises))} au total",
                       "Remise non créditée par la banque, ou encaissement enregistré pour améliorer la trésorerie de clôture",
                       "", "", "Vérifier le crédit effectif au relevé suivant", sum(l.debit for l in remises))
        if seuls:
            rv.constat("Trésorerie", "T4", "attention", "Opérations du relevé non comptabilisées",
                       f"{lib} : {len(seuls)} opération(s) du relevé sans écriture correspondante "
                       f"(entrées {fr(entrees_seules)}, sorties {fr(sorties_seules)})",
                       "Frais, agios, prélèvements ou virements reçus à comptabiliser", "Charges non déduites ou produits non déclarés", "",
                       "Obtenir les avis d'opéré et comptabiliser", entrees_seules + sorties_seules)
            for o in sorted(seuls, key=lambda o: -(o["debit"] + o["credit"]))[:30]:
                rv.demande("Trésorerie", "Avis d'opéré de la banque et pièce justificative", o["libelle"][:60], o["date"],
                           o["debit"] + o["credit"], "Opération au relevé sans écriture en comptabilité")
    return out


# ===================================================================== TVA
def revue_tva(gl: GrandLivre, ecr, per, rv: Revue, declarations: list[dict] | None = None) -> list[dict]:
    debut, fin = per
    mois = defaultdict(lambda: defaultdict(float))
    nb_decl = Counter()
    for e in ecr:
        if not e.date or not debut <= e.date <= fin:
            continue
        ns = [_n(l) for l in e.lignes]
        k = (e.date.year, e.date.month)
        gestion = any(n[:1] in "67" for n in ns)
        tres = any(n.startswith(("51", "55")) for n in ns)
        liq = not gestion and any((n.startswith("4455") and l.debit > TOL) or (n.startswith("3455") and l.credit > TOL)
                                  or (n.startswith("4456") and l.credit > TOL) for n, l in zip(ns, e.lignes))
        if liq:
            nb_decl[k] += 1
            for n, l in zip(ns, e.lignes):
                if n.startswith("4455"):
                    mois[k]["facturee_liquidee"] += l.debit - l.credit
                elif n.startswith("3455"):
                    mois[k]["deduite"] += l.credit - l.debit
                elif n.startswith("4456"):
                    mois[k]["due_declaree"] += l.credit - l.debit
                elif n.startswith("3456"):
                    mois[k]["credit_declare"] += l.debit - l.credit
                elif n.startswith(("51", "55")):  # déclaration et paiement dans la même écriture
                    mois[k]["due_declaree"] += l.credit - l.debit
                    mois[k]["payee"] += l.credit - l.debit
            continue
        for n, l in zip(ns, e.lignes):
            if n.startswith("4456") and tres:
                mois[k]["payee"] += l.debit - l.credit
            elif n.startswith("4455"):
                mois[k]["facturee"] += l.credit - l.debit
            elif n.startswith("3455"):
                mois[k]["recuperable"] += l.debit - l.credit
            elif n.startswith(("711", "712")):
                mois[k]["ventes"] += l.credit - l.debit
    lignes = []
    d = dt.date(debut.year, debut.month, 1)
    while d <= fin:
        k = (d.year, d.month)
        m = mois[k]
        taux = m["facturee"] / m["ventes"] if m["ventes"] > TOL else None
        lignes.append({"mois": f"{d:%m/%Y}", "ventes": m["ventes"], "facturee": m["facturee"], "taux": taux,
                       "recuperable": m["recuperable"], "facturee_liquidee": m["facturee_liquidee"], "deduite": m["deduite"],
                       "due_declaree": m["due_declaree"], "credit_declare": m["credit_declare"], "payee": m["payee"],
                       "declarations": nb_decl[k]})
        d = dt.date(d.year + (d.month == 12), d.month % 12 + 1, 1)
    tot = lambda c: sum(x[c] for x in lignes)
    if tot("facturee") < TOL and tot("recuperable") < TOL:
        return lignes
    fisc = ("Déclaration mensuelle si le chiffre d'affaires taxable de l'année précédente atteint 1 000 000 DH, trimestrielle sinon ; dépôt et "
            "paiement avant le 20 du mois suivant (CGI art. 108, 110, 111, 176). Déduction à exercer dans l'année où elle est née (art. 101-3°)")
    n_decl = sum(1 for x in lignes if x["declarations"])
    if n_decl == 0:
        rv.constat("TVA", "V1", "anomalie", "Aucune déclaration de TVA comptabilisée",
                   f"TVA facturée {fr(tot('facturee'))} et TVA récupérable {fr(tot('recuperable'))} sans aucune écriture de liquidation",
                   "Les comptes 4455 et 3455 doivent être soldés à chaque déclaration", fisc, "",
                   "Obtenir les déclarations de TVA déposées et les quittances de paiement", tot("facturee"))
    elif n_decl < len(lignes) and n_decl != max(1, len(lignes) // 3):
        rv.constat("TVA", "V2", "attention", "Déclarations de TVA manquantes",
                   f"{n_decl} mois portent une écriture de déclaration sur {len(lignes)} : régime trimestriel, ou déclarations non comptabilisées",
                   "", fisc, "", "Rapprocher des déclarations déposées (portail de la DGI)")
    taux = [x["taux"] for x in lignes if x["taux"] is not None and x["ventes"] > 0.02 * max(tot("ventes"), 1)]
    if len(taux) >= 4:
        med = median(taux)
        ecarts = [x for x in lignes if x["taux"] is not None and med > 0 and abs(x["taux"] - med) > R.s("tva_ecart_taux") * med
                  and x["ventes"] > 0.02 * tot("ventes")]
        if ecarts:
            rv.constat("TVA", "V3", "attention", "Taux apparent de TVA sur ventes irrégulier",
                       f"Taux habituel {med * 100:.1f} % ; mois éloignés : " + ", ".join(f"{x['mois']} ({x['taux'] * 100:.1f} %)" for x in ecarts[:8]),
                       "TVA facturée / ventes hors taxe du mois : un écart révèle des ventes sans TVA, un taux erroné ou une vente exonérée",
                       "Ventes taxables déclarées sans TVA, ou exonération à justifier (CGI art. 89 et suivants)", "",
                       "Examiner les factures des mois concernés")
    if tot("ventes") > TOL and tot("facturee") < 0.01 * tot("ventes"):
        rv.constat("TVA", "V4", "attention", "Ventes presque sans TVA",
                   f"TVA facturée {fr(tot('facturee'))} pour {fr(tot('ventes'))} de ventes",
                   "", "Opérations exonérées ou hors champ à justifier ; à défaut, TVA due sur les ventes", "",
                   "Obtenir le fondement de l'exonération (attestation, texte)")
    reste = sum(x["due_declaree"] - x["payee"] for x in lignes)
    dernier = next((x["due_declaree"] for x in reversed(lignes) if x["due_declaree"] > TOL), 0.0)
    if reste > dernier * 1.5 + TOL and reste > 1000:
        rv.constat("TVA", "V5", "anomalie", "TVA déclarée non payée",
                   f"TVA due déclarée {fr(tot('due_declaree'))}, payée {fr(tot('payee'))} : reste {fr(reste)}, plus que la dernière échéance ({fr(dernier)})",
                   "Dette de TVA ancienne", fisc, "", "Obtenir les quittances ; chiffrer pénalités et majorations", reste)
    if declarations:
        par = {x["periode"]: x for x in declarations}
        diff = []
        for x in lignes:
            dcl = par.get(x["mois"])
            if dcl is None:
                continue
            for cle, lib in (("ca", "ventes"), ("tva_facturee", "facturee"), ("tva_deductible", "recuperable")):
                if dcl.get(cle) is not None and abs(dcl[cle] - x[lib]) > max(1.0, 0.005 * abs(dcl[cle])):
                    diff.append(f"{x['mois']} {cle} : déclaré {fr(dcl[cle])}, comptabilisé {fr(x[lib])}")
        if diff:
            rv.constat("TVA", "V6", "anomalie", "Écarts entre déclarations de TVA et comptabilité",
                       f"{len(diff)} écart(s) : " + " ; ".join(diff[:12]),
                       "Chiffre d'affaires ou TVA comptabilisés différents de ce qui a été déclaré",
                       "Rectification à prévoir ; l'administration rapproche CA déclaré et CA comptable", "",
                       "Expliquer chaque écart ; déclaration rectificative si nécessaire")
    if n_decl and declarations:
        rv.demande("TVA", "Quittances de paiement de la TVA", "", None, tot("payee"), "Preuve des versements")
    return lignes


def lire_declarations_tva(chemin: str) -> list[dict]:
    """Modèle : période (MM/AAAA) ; chiffre d'affaires ; TVA facturée ; TVA déductible ; TVA due ; crédit ; versement."""
    lignes, _, _ = lire_tableau(chemin)
    h = next((i for i, l in enumerate(lignes[:20]) if any(norm(c).startswith("periode") for c in l if c)), -1)
    if h < 0:
        raise SystemExit(f"{chemin} : colonne « Période » introuvable (utilisez le modèle du dossier de mission).")
    noms = [norm(c) for c in lignes[h]]

    def col(*cles):
        return next((i for i, n in enumerate(noms) if any(n.startswith(k) for k in cles)), None)
    cols = {"ca": col("chiffre", "ca"), "tva_facturee": col("tva facturee", "tva collectee"),
            "tva_deductible": col("tva deductible", "tva recuperable"), "tva_due": col("tva due"),
            "credit": col("credit"), "versement": col("versement", "paye")}
    out = []
    for l in lignes[h + 1:]:
        p = l[0] if l else None
        if p in (None, ""):
            continue
        d = une_date(p) if not isinstance(p, str) or "/" not in p or len(p) > 7 else dt.date(int(p[3:]), int(p[:2]), 1)
        if d is None:
            continue
        out.append({"periode": f"{d:%m/%Y}", **{k: (nombre(l[i]) if i is not None and i < len(l) and l[i] not in (None, "") else None)
                                                  for k, i in cols.items()}})
    return out


# ===================================================================== paie


def _categorie_paie(n: str) -> str | None:
    if n.startswith("444"):
        return "cnss"
    if n.startswith(("4452", "4457")):
        return "ir"
    if n.startswith(("4432", "4437")):
        return "net"
    return None


def revue_paie(gl: GrandLivre, ecr, per, rv: Revue) -> list[dict]:
    """Charges de personnel par mois et versements. Un versement est un débit, dans une écriture de trésorerie, d'un
    compte que la paie a crédité (CNSS et autres organismes sociaux 444, IR 4452 ou 4457, net à payer 4432)."""
    debut, fin = per
    mois = defaultdict(lambda: defaultdict(float))
    comptes_paie = {}
    for e in ecr:
        if e.date and debut <= e.date <= fin and any(_n(l).startswith("617") for l in e.lignes):
            for l in e.lignes:
                cat = _categorie_paie(_n(l))
                if cat and l.credit > TOL:
                    comptes_paie[l.compte] = cat
    for e in ecr:
        if not e.date or not debut <= e.date <= fin:
            continue
        ns = [_n(l) for l in e.lignes]
        paie = any(n.startswith("617") for n in ns)
        tres = any(n.startswith(("51", "55")) for n in ns)
        k = (e.date.year, e.date.month)
        for n, l in zip(ns, e.lignes):
            if paie:
                if n.startswith(("6171", "6177", "6178")):
                    mois[k]["brut"] += l.debit - l.credit
                elif n.startswith("6174"):
                    mois[k]["sociales"] += l.debit - l.credit
                else:
                    cat = _categorie_paie(n)
                    if cat:
                        mois[k][cat] += l.credit - l.debit
            elif tres and l.compte in comptes_paie:
                mois[k][comptes_paie[l.compte] + "_paye" if comptes_paie[l.compte] != "cnss" else "cnss_payee"] += l.debit - l.credit
    lignes = []
    d = dt.date(debut.year, debut.month, 1)
    while d <= fin:
        m = mois[(d.year, d.month)]
        b = m["brut"]
        lignes.append({"mois": f"{d:%m/%Y}", **{c: m[c] for c in ("brut", "sociales", "cnss", "ir", "net", "cnss_payee", "ir_paye", "net_paye")},
                       "taux_sociales": m["sociales"] / b if b > TOL else None, "taux_ir": m["ir"] / b if b > TOL else None})
        d = dt.date(d.year + (d.month == 12), d.month % 12 + 1, 1)
    actifs = [x for x in lignes if x["brut"] > TOL]
    if not actifs:
        return lignes
    tot = lambda c: sum(x[c] for x in lignes)
    fisc_ir = "Retenue à la source sur chaque paiement, versée dans le mois suivant ; déclaration des traitements et salaires avant le 1er mars (CGI art. 79, 80, 156, 174-I)"
    sans = [x["mois"] for x in actifs if x["cnss"] < TOL and x["sociales"] < TOL]
    if sans:
        rv.constat("Paie", "P1", "anomalie", "Mois de paie sans cotisations sociales",
                   f"{len(sans)} mois : {', '.join(sans)}", "Charges sociales non constatées", "Cotisations déductibles si constatées (CGI art. 10-I-D)",
                   "Bordereau de déclaration des salaires et cotisations à la CNSS chaque mois (règlement intérieur de la CNSS, art. 27 et 28)", "Obtenir les bordereaux de déclaration CNSS (BDS) des mois concernés")
    sans_ir = [x["mois"] for x in actifs if x["ir"] < TOL]
    if sans_ir and len(sans_ir) < len(actifs):
        rv.constat("Paie", "P2", "attention", "Mois de paie sans retenue d'IR",
                   f"{len(sans_ir)} mois : {', '.join(sans_ir)}", "", fisc_ir, "", "Obtenir les journaux de paie des mois concernés")
    for cle, lib in (("taux_sociales", "charges sociales / salaires bruts"), ("taux_ir", "IR retenu / salaires bruts")):
        vals = [x[cle] for x in actifs if x[cle]]
        if len(vals) >= 4:
            med = median(vals)
            hors = [x for x in actifs if x[cle] and med > 0 and abs(x[cle] - med) > R.s("paie_ecart_taux") * med]
            if hors:
                rv.constat("Paie", "P3", "information", f"Ratio de paie irrégulier : {lib}",
                           f"Ratio habituel {med * 100:.1f} % ; mois éloignés : " + ", ".join(f"{x['mois']} ({x[cle] * 100:.1f} %)" for x in hors[:8]),
                           "Primes, régularisations, entrées ou sorties de salariés, ou erreur de paie", "", "",
                           "Obtenir le journal de paie des mois concernés et l'explication")
    for c_dues, c_payees, lib, ref in (("cnss", "cnss_payee", "Cotisations sociales constatées mais non versées", "P4"),
                                       ("ir", "ir_paye", "IR retenu sur les salaires mais non versé", "P5")):
        reste = tot(c_dues) - tot(c_payees)
        dernier = next((x[c_dues] for x in reversed(lignes) if x[c_dues] > TOL), 0.0)
        if tot(c_dues) > TOL and reste > 1.5 * dernier + TOL:
            rv.constat("Paie", ref, "attention", lib,
                       f"{fr(tot(c_dues))} constatés, {fr(tot(c_payees))} versés : reste {fr(reste)}, plus que la dernière échéance ({fr(dernier)})",
                       "Dette sociale ou fiscale ancienne",
                       fisc_ir if ref == "P5" else "Majorations et pénalités de retard non déductibles (CGI art. 11-I)",
                       "Retard de versement des cotisations à la CNSS (règlement intérieur de la CNSS, art. 27 et 28)" if ref == "P4" else "",
                       "Obtenir les bordereaux et quittances de versement", reste)
    rv.demande("Paie", "Journal de paie annuel, bordereaux CNSS (BDS) mensuels et quittances, déclaration annuelle des salaires",
               "", None, tot("brut"), "Rapprochement de la paie comptabilisée avec les déclarations sociales et fiscales")
    return lignes


# ===================================================================== balance âgée
TRANCHES = ["0 à 90 j", "91 à 180 j", "181 à 365 j", "Plus d'un an"]


def balance_agee(gl: GrandLivre, per, rv: Revue, bal=None) -> list[dict]:
    fin = per[1]
    an = gl.a_nouveaux()
    par = defaultdict(list)
    for l in gl.lignes:
        n = _n(l)
        if n.startswith(("342", "441")) and (not l.date or l.date <= fin):
            par[l.compte].append(l)
    tiers = [c for c in par if _tiers(c)] or list(par)
    lignes_t = [l for c in tiers for l in par[c]]
    lettre = sum(1 for l in lignes_t if l.lettrage) / max(len(lignes_t), 1) >= 0.3
    out = []
    for c in tiers:
        ls = sorted(par[c], key=lambda l: (l.date or dt.date.min))
        solde = round(sum(l.debit - l.credit for l in ls), 2)
        if abs(solde) < TOL:
            continue
        client = _n(ls[0]).startswith("342")
        sens = 1 if solde > 0 else -1
        ouverts, methode = [], "lettrage"
        if lettre:
            ouverts = [(l, sens * (l.debit - l.credit)) for l in ls if not l.lettrage]
            if abs(sum(sens * v for _, v in ouverts) - solde) > max(1.0, 0.01 * abs(solde)):
                ouverts = []
        if not ouverts:
            methode, reste = "premier entré, premier sorti", abs(solde)
            for l in reversed(ls):
                v = (l.debit if sens > 0 else l.credit)
                if v <= TOL:
                    continue
                pris = min(v, reste)
                ouverts.append((l, pris))
                reste -= pris
                if reste <= TOL:
                    break
        tr = [0.0] * 4
        plus_ancien = None
        for l, v in ouverts:
            age = 999 if l.journal in an or not l.date else (fin - l.date).days
            i = 0 if age <= 90 else 1 if age <= 180 else 2 if age <= 365 else 3
            tr[i] += v
            if l.date and (plus_ancien is None or l.date < plus_ancien):
                plus_ancien = l.date
        out.append({"compte": c, "libelle": gl.libelles.get(c, ""), "nature": "Client" if client else "Fournisseur",
                    "sens_normal": (sens > 0) == client, "solde": solde, "tranches": tr, "plus_ancien": plus_ancien,
                    "methode": methode})
    vieux_cl = [x for x in out if x["nature"] == "Client" and x["sens_normal"] and x["tranches"][3] > TOL]
    if vieux_cl:
        total = sum(x["tranches"][3] for x in vieux_cl)
        prov = -(bal.somme("3942") if bal is not None else sum(l.debit - l.credit for l in gl.lignes if _n(l).startswith("3942")))
        taux = _taux_tva_ventes(gl, per)
        ht = total / (1 + taux)
        rv.constat("Clients et ventes", "K1", "attention", "Créances clients de plus d'un an",
                   f"{len(vieux_cl)} client(s), {fr(total)} TTC de plus d'un an ; provision existante (3942) : {fr(prov)}",
                   "Créance ancienne : dépréciation à constater si le recouvrement est compromis (CGNC, principe de prudence)",
                   "Provision déductible si un recours judiciaire est engagé dans les 12 mois de sa constitution (CGI art. 10-I-F-2°)",
                   "", "Obtenir l'analyse du client sur chaque créance, les relances et les actions en justice", total)
        if ht - prov > TOL:
            rv.proposer("EP1", "Balance âgée des clients", "Dépréciation des créances clients de plus d'un an (base hors taxe estimée)",
                        [("6196", "Dotations aux provisions pour dépréciation de l'actif circulant", round(ht - prov, 2), 0.0),
                         ("3942", "Provisions pour dépréciation des clients et comptes rattachés", 0.0, round(ht - prov, 2))],
                        -round(ht - prov, 2), "Charge déductible seulement si un recours judiciaire est engagé dans les 12 mois ; sinon réintégration (CGI art. 10-I-F-2°)",
                        f"Base hors taxe estimée au taux apparent de TVA des ventes ({taux * 100:.1f} %) ; à ajuster créance par créance")
        for x in sorted(vieux_cl, key=lambda x: -x["tranches"][3])[:25]:
            rv.demande("Clients et ventes", "Relevé de compte et correspondance de relance ; preuve d'action en justice le cas échéant",
                       f"{x['compte']} {x['libelle']}", x["plus_ancien"], x["tranches"][3], "Créance de plus d'un an")
    vieux_fo = [x for x in out if x["nature"] == "Fournisseur" and x["sens_normal"] and x["tranches"][3] > TOL]
    if vieux_fo:
        rv.constat("Fournisseurs et achats", "K2", "attention", "Dettes fournisseurs de plus d'un an",
                   f"{len(vieux_fo)} fournisseur(s), {fr(sum(x['tranches'][3] for x in vieux_fo))} de plus d'un an",
                   "Dette ancienne : réalité de la dette, litige, ou dette éteinte à reprendre en produit", "Une dette éteinte est un produit imposable", "",
                   "Obtenir les relevés des fournisseurs concernés (circularisation)", sum(x["tranches"][3] for x in vieux_fo))
        for x in sorted(vieux_fo, key=lambda x: -x["tranches"][3])[:25]:
            rv.demande("Fournisseurs et achats", "Relevé de compte du fournisseur à la clôture", f"{x['compte']} {x['libelle']}", x["plus_ancien"],
                       x["tranches"][3], "Dette de plus d'un an")
    if out:
        rv.constat("Clients et ventes", "K0", "information", "Méthode de la balance âgée",
                   "Ancienneté calculée par le lettrage" if lettre else
                   "Lettrage absent ou insuffisant : ancienneté estimée en supposant que les règlements soldent d'abord les factures les plus anciennes")
    return out


def _taux_tva_ventes(gl, per) -> float:
    v = sum(l.credit - l.debit for l in gl.lignes if _n(l).startswith(("711", "712")) and l.date and per[0] <= l.date <= per[1])
    t = sum(l.credit - l.debit for l in gl.lignes if _n(l).startswith("4455") and l.date and per[0] <= l.date <= per[1])
    return min(max(t / v, 0.0), 0.2) if v > TOL else 0.2


# ===================================================================== parties liées
PREF_LIEES = ("4463", "4464", "4468", "3463", "3467", "3468", "2415", "4465", "63114", "6181")
MOTS_VIDES = {"compte", "courant", "associe", "associes", "associee", "cca", "sarl", "sa", "ste", "societe", "mr", "mme",
              "monsieur", "madame", "les", "des", "dividendes", "payer", "avance", "avances", "dirigeant", "gerant", "sas"}


def parties_liees(gl: GrandLivre, per, rv: Revue) -> dict:
    from .fiscal import charger_fiscalite
    regles = [r for r in charger_fiscalite() if r["impot"] == "Droit des sociétés"]
    an = gl.a_nouveaux()
    par = defaultdict(list)
    for l in gl.lignes:
        if _n(l).startswith(PREF_LIEES):
            par[l.compte].append(l)
    comptes = []
    for c, ls in sorted(par.items()):
        n = chiffres(c)
        ouv = sum(l.debit - l.credit for l in ls if l.journal in an)
        mvt = [l for l in ls if l.journal not in an]
        solde = ouv + sum(l.debit - l.credit for l in mvt)
        regle = max((r for r in regles if any(n.startswith(p) for p in r["prefixes"])),
                    key=lambda r: max(len(p) for p in r["prefixes"] if n.startswith(p)), default=None)
        comptes.append({"compte": c, "libelle": gl.libelles.get(c, "") or intitule(n[:4]), "ouverture": ouv,
                        "debits": sum(l.debit for l in mvt), "credits": sum(l.credit for l in mvt), "solde": solde,
                        "lignes": mvt, "juridique": regle["risque"] if regle else "", "textes": regle["articles"] if regle else ""})
    # tiers peut-être liés : un nom d'associé retrouvé dans un compte de client ou de fournisseur
    noms = set()
    for x in comptes:
        if chiffres(x["compte"]).startswith(("4463", "3463", "4465")):
            noms |= {m for m in norm(x["libelle"]).split() if len(m) >= 4 and m not in MOTS_VIDES}
    lies = []
    if noms:
        for c, lib in gl.libelles.items():
            if chiffres(c).startswith(("342", "441")) and noms & set(norm(lib).split()):
                lies.append((c, lib, sorted(noms & set(norm(lib).split()))))
    if comptes:
        deb = [x for x in comptes if chiffres(x["compte"]).startswith(("3463", "3467", "3468", "2415")) and x["solde"] > TOL]
        if deb:
            rv.constat("Associés et parties liées", "L1", "anomalie", "Sommes dues par des associés ou dirigeants",
                       ", ".join(f"{x['compte']} {x['libelle'][:25]} : {fr(x['solde'])}" for x in deb[:8]),
                       "Créance sur un associé ou un dirigeant", "Avance sans intérêt : produit financier à constater au taux réglementaire",
                       deb[0]["juridique"], "Identifier le débiteur et sa qualité ; obtenir la convention et son autorisation",
                       sum(x["solde"] for x in deb))
        rv.constat("Associés et parties liées", "L2", "information", "Opérations avec les associés et dirigeants",
                   f"{len(comptes)} compte(s) d'associés ou de dirigeants mouvementés ; détail dans la feuille « Parties liées »",
                   "", "", next((x["juridique"] for x in comptes if x["juridique"]), ""),
                   "Obtenir le registre des conventions, les autorisations du conseil et le rapport spécial ou le rapport du gérant")
        rv.demande("Associés et parties liées", "Conventions avec les associés et dirigeants, autorisations, rapport spécial ou rapport du gérant, PV d'assemblée",
                   "", None, None, "Opérations relevées sur les comptes d'associés et de dirigeants", 1)
    if lies:
        rv.constat("Associés et parties liées", "L3", "attention", "Clients ou fournisseurs portant le nom d'un associé",
                   "; ".join(f"{c} {lib[:30]} ({', '.join(m)})" for c, lib, m in lies[:10]),
                   "Possible partie liée enregistrée comme tiers ordinaire", "Conditions de prix à justifier (transfert de bénéfices)",
                   "Convention réglementée possible", "Vérifier l'identité du tiers et ses liens avec les associés")
    return {"comptes": comptes, "lies": lies}


# ===================================================================== immobilisations
NON_AMORTISSABLES = ("231", "248", "25", "239", "2481", "2486", "2487", "2488", "232")


def immobilisations(gl: GrandLivre, ecr, per, rv: Revue) -> list[dict]:
    an = gl.a_nouveaux()
    postes = defaultdict(lambda: defaultdict(float))
    dot_619 = 0.0
    acquisitions = []
    for l in gl.lignes:
        n = _n(l)
        if n[:1] != "2" or n.startswith("29"):
            if n.startswith("619") and l.journal not in an:
                dot_619 += l.debit - l.credit
            continue
        if n.startswith("28"):
            k = "2" + n[2:4]
            p = postes[k]
            if l.journal in an:
                p["amort_ouv"] += l.credit - l.debit
            else:
                p["dotations"] += l.credit
                p["amort_sorties"] += l.debit
        else:
            k = n[:3]
            p = postes[k]
            if l.journal in an:
                p["brut_ouv"] += l.debit - l.credit
            else:
                p["acquisitions"] += l.debit
                p["sorties"] += l.credit
                if l.debit > TOL and not n.startswith(("24", "25", "239")):
                    acquisitions.append(l)
    out = []
    for k in sorted(postes):
        p = postes[k]
        brut = p["brut_ouv"] + p["acquisitions"] - p["sorties"]
        amort = p["amort_ouv"] + p["dotations"] - p["amort_sorties"]
        base = p["brut_ouv"] + p["acquisitions"] / 2
        amortissable = not k.startswith(NON_AMORTISSABLES)
        out.append({"poste": k, "libelle": intitule(k), "brut_ouv": p["brut_ouv"], "acquisitions": p["acquisitions"],
                    "sorties": p["sorties"], "brut": brut, "amort_ouv": p["amort_ouv"], "dotations": p["dotations"],
                    "amort_sorties": p["amort_sorties"], "amort": amort, "vnc": brut - amort,
                    "taux": p["dotations"] / base if amortissable and base > TOL else None, "amortissable": amortissable})
    if not out:
        return out
    sans = [x for x in out if x["amortissable"] and x["brut"] > TOL and x["dotations"] < TOL and x["amort"] < x["brut"] - TOL
            and not x["poste"].startswith("21")]
    regle = "Amortissement déductible aux taux d'usage s'il est régulièrement constaté ; une dotation non comptabilisée est définitivement perdue (CGI art. 10-I-F-1°-b)"
    if sans:
        rv.constat("Immobilisations", "I1", "attention", "Immobilisations amortissables sans dotation",
                   ", ".join(f"{x['poste']} {x['libelle'][:30]} (brut {fr(x['brut'])})" for x in sans[:10]),
                   "Amortissement obligatoire même en cas de perte (CGNC, principe de prudence)", regle, "",
                   "Obtenir le tableau des immobilisations et des amortissements", sum(x["brut"] for x in sans))
        for x in sans:
            rv.proposer("EP2", "Immobilisations", f"Dotation aux amortissements {x['poste']} {x['libelle'][:40]} (montant à calculer au taux d'usage)",
                        [("6193", "Dotations aux amortissements des immobilisations corporelles", None, 0.0),
                         ("28" + x["poste"][1:], f"Amortissements {x['libelle'][:40]}", 0.0, None)],
                        None, regle, "Montant à calculer à partir de la date de mise en service et du taux d'usage")
    trop = [x for x in out if x["amort"] > x["brut"] + TOL and x["brut"] > TOL]
    if trop:
        rv.constat("Immobilisations", "I2", "anomalie", "Amortissements supérieurs à la valeur brute",
                   ", ".join(f"{x['poste']} : amortissements {fr(x['amort'])} pour un brut de {fr(x['brut'])}" for x in trop[:8]),
                   "Valeur nette négative : sortie d'immobilisation non constatée ou erreur d'imputation", "Dotations excédentaires à réintégrer", "",
                   "Rapprocher du tableau des immobilisations", sum(x["amort"] - x["brut"] for x in trop))
    vite = [x for x in out if x["taux"] is not None and x["taux"] > R.s("immo_taux_max")]
    if vite:
        rv.constat("Immobilisations", "I3", "information", "Taux d'amortissement apparent élevé",
                   ", ".join(f"{x['poste']} {x['taux'] * 100:.0f} %" for x in vite[:8]),
                   "Taux apparent = dotations / (brut d'ouverture + moitié des acquisitions) ; à comparer à la durée d'utilisation",
                   regle, "", "Vérifier les durées retenues")
    dot_28 = sum(x["dotations"] for x in out)
    if dot_619 > TOL and abs(dot_28 - dot_619) > max(1.0, 0.01 * dot_619):
        rv.constat("Immobilisations", "I4", "information", "Dotations : comptes 619 et 28 discordants",
                   f"Débits nets des comptes 619 : {fr(dot_619)} ; crédits des comptes 28 : {fr(dot_28)}",
                   "Les dotations aux provisions (619x hors 6191 à 6193) expliquent une partie de l'écart", "", "",
                   "Rapprocher du tableau des amortissements")
    for l in sorted(acquisitions, key=lambda l: -l.debit)[:int(R.s("immo_pieces_max"))]:
        rv.demande("Immobilisations", "Facture d'acquisition et procès-verbal de mise en service", f"{l.journal} {l.piece} {l.compte}",
                   l.date, l.debit, l.libelle[:60])
    return out


# ===================================================================== identité des fournisseurs
ICE = re.compile(r"(?<!\d)(\d{15})(?!\d)")
FORMES = re.compile(r"\b(sarl|sa|sas|snc|ste|societe|ets|etablissements|au|sarlau|ltd|group|groupe|maroc|morocco|s a r l)\b")


def identite_fournisseurs(gl: GrandLivre, rv: Revue) -> dict:
    ice_par = defaultdict(set)
    volume = defaultdict(float)
    for l in gl.lignes:
        if not _n(l).startswith("441"):
            continue
        volume[l.compte] += l.credit
        for m in ICE.findall(l.libelle):
            ice_par[l.compte].add(m)
    for c, lib in gl.libelles.items():
        if chiffres(c).startswith("441"):
            for m in ICE.findall(lib):
                ice_par[c].add(m)
    comptes = [c for c in volume if _tiers(c)] or list(volume)
    res = {"avec_ice": len([c for c in comptes if ice_par.get(c)]), "comptes": len(comptes), "doublons_ice": [], "doublons_nom": [],
           "sans_ice": []}
    if res["avec_ice"]:
        par_ice = defaultdict(set)
        for c, s in ice_par.items():
            for i in s:
                par_ice[i].add(c)
        res["doublons_ice"] = [(i, sorted(cs)) for i, cs in par_ice.items() if len(cs) > 1]
        res["sans_ice"] = sorted((c for c in comptes if not ice_par.get(c)), key=lambda c: -volume[c])
        if res["sans_ice"]:
            rv.constat("Fournisseurs et achats", "S1", "attention", "Fournisseurs sans ICE",
                       f"{len(res['sans_ice'])} fournisseur(s) sans identifiant commun de l'entreprise dans le grand livre, alors que d'autres en ont ; "
                       "les plus importants : " + ", ".join(f"{c} {gl.libelles.get(c, '')[:25]} ({fr(volume[c])})" for c in res["sans_ice"][:6]),
                       "", "Charges déductibles et TVA récupérable sur factures régulières, qui portent notamment l'ICE du client et l'identifiant fiscal du fournisseur (CGI art. 145-III, 146, 106-I-9°)", "",
                       "Vérifier les mentions des factures de ces fournisseurs", sum(volume[c] for c in res["sans_ice"]))
        if res["doublons_ice"]:
            rv.constat("Fournisseurs et achats", "S2", "anomalie", "Même ICE sur plusieurs comptes fournisseurs",
                       "; ".join(f"{i} : {', '.join(cs)}" for i, cs in res["doublons_ice"][:8]),
                       "Fichier fournisseurs en double : risque de double paiement", "", "", "Fusionner les comptes ; rapprocher les paiements")
    else:
        rv.constat("Fournisseurs et achats", "S0", "information", "ICE des fournisseurs absent du grand livre",
                   "Aucun identifiant commun de l'entreprise (15 chiffres) dans les intitulés ou libellés des fournisseurs : vérification à faire sur les factures",
                   "", "Charges déductibles et TVA récupérable sur factures régulières (CGI art. 145-III, 146)", "", "Contrôler l'ICE et l'identifiant fiscal sur un échantillon de factures")
    par_nom = defaultdict(set)
    for c in comptes:
        nom = re.sub(r"\s+", " ", FORMES.sub(" ", norm(gl.libelles.get(c, "")))).strip()
        if len(nom) >= 4:
            par_nom[nom].add(c)
    res["doublons_nom"] = [(n, sorted(cs)) for n, cs in par_nom.items() if len(cs) > 1]
    if res["doublons_nom"]:
        rv.constat("Fournisseurs et achats", "S3", "attention", "Même fournisseur sous plusieurs comptes",
                   "; ".join(f"« {n} » : {', '.join(cs)}" for n, cs in res["doublons_nom"][:10]),
                   "Fichier fournisseurs en double : risque de double paiement ou de solde mal suivi", "", "",
                   "Rapprocher les comptes et les paiements ; fusionner si c'est le même fournisseur")
    return res


# ===================================================================== retraitements et écritures proposées
def propositions_cloture(gl: GrandLivre, ecr, per, rv: Revue) -> None:
    an = gl.a_nouveaux()
    # paiements en espèces au-delà du seuil, par jour et par fournisseur : réintégration extra-comptable
    esp = defaultdict(float)
    for e in ecr:
        if not e.date or not per[0] <= e.date <= per[1]:
            continue
        if any(_n(l).startswith("5161") and l.credit > TOL for l in e.lignes):
            for l in e.lignes:
                if _n(l).startswith("441") and l.debit > TOL:
                    esp[(l.compte, e.date)] += l.debit
    seuil = R.s("especes_fournisseur")
    hors = {k: v for k, v in esp.items() if v > seuil}
    if hors:
        tot = sum(hors.values())
        taux = _taux_tva_ventes(gl, per)
        seuil_txt = f"{seuil:,.0f}".replace(",", "\u202f")
        rv.proposer("RF1", "Paiements en espèces", f"Réintégration des charges réglées en espèces au-delà de {seuil_txt} DH par jour et "
                    f"par fournisseur ({len(hors)} cas)", [], 0.0,
                    f"Résultat fiscal + {fr(tot / (1 + taux))} environ (hors taxe estimé) ; TVA correspondante non récupérable (CGI art. 11-II, 106-II)",
                    "Retraitement extra-comptable : aucune écriture dans les livres ; montant à établir facture par facture")
    # régularisations d'ouverture non contre-passées
    for pref, lib, sens, contre, effet in (("4417", "Fournisseurs, factures non parvenues", "D", "6 (charge d'origine)", 1),
                                         ("3491", "Charges constatées d'avance", "C", "6 (charge d'origine)", -1),
                                         ("4491", "Produits constatés d'avance", "D", "7 (produit d'origine)", 1),
                                         ("3427", "Clients, factures à établir", "C", "7 (produit d'origine)", -1)):
        ouv = sum(l.debit - l.credit for l in gl.lignes if _n(l).startswith(pref) and l.journal in an)
        mvt = sum(1 for l in gl.lignes if _n(l).startswith(pref) and l.journal not in an and
                  ((l.debit > TOL) if ouv < 0 else (l.credit > TOL)))
        if abs(ouv) > TOL and not mvt:
            m = round(abs(ouv), 2)
            lignes = [(pref, lib, m, 0.0), (contre, "à préciser", 0.0, m)] if sens == "D" else [(contre, "à préciser", m, 0.0), (pref, lib, 0.0, m)]
            rv.proposer("EP3", "Régularisations d'ouverture", f"Contre-passation de la régularisation d'ouverture {pref} {lib}", lignes,
                        effet * m, "Charge ou produit de l'exercice corrigé d'autant ; effet identique sur le résultat fiscal",
                        "Seulement si la facture ou la prestation d'origine a été enregistrée dans l'exercice")
    # comptes d'attente non soldés
    att = defaultdict(float)
    for l in gl.lignes:
        if _n(l).startswith(("347", "447", "349", "449")) and not _n(l).startswith(("3491", "4491")):
            att[l.compte] += l.debit - l.credit
    for c, s in att.items():
        if abs(s) > TOL:
            rv.proposer("EP4", "Comptes d'attente", f"Apurement du compte d'attente {c} {gl.libelles.get(c, '')[:30]}",
                        [(c, gl.libelles.get(c, ""), 0.0 if s > 0 else -s, s if s > 0 else 0.0), ("à déterminer", "contrepartie selon l'analyse", s if s > 0 else 0.0, 0.0 if s > 0 else -s)],
                        None, "Selon la nature de l'opération à identifier", "Un compte d'attente doit être soldé à la clôture")


def taux_is_info() -> str:
    t = R.referentiel().get("taux_is", "")
    return t


# ===================================================================== demandes issues des écritures à examiner
def demandes_ecritures(anom: dict, rv: Revue, score_min: int = 3) -> None:
    """Une pièce par écriture à examiner : toutes celles de score 5 et plus, puis les autres jusqu'au plafond."""
    dil = {t["titre"]: t["diligence"] for t in anom["tests"]}
    plafond, n = int(R.s("demandes_max")), 0
    for e in anom["ecritures"]:
        if e.get("revue") or e["score"] < score_min:
            continue
        if e["score"] < 5 and n >= plafond:
            continue
        n += 1
        titres = [x.split(" (")[0] for x in e["detail"].split(" ; ")]
        pieces = list(dict.fromkeys(dil.get(t, "") for t in titres if dil.get(t)))
        rv.demande(_cycle_ecriture(e), "Pièce justificative de l'écriture" + (" ; " + " ; ".join(pieces[:2]) if pieces else ""),
                   f"{e['journal']} {e['piece']}".strip(), e["date"], e["montant"], "; ".join(titres[:2]), 1 if e["score"] >= 5 else 2,
                   e["libelle"][:70])


def _cycle_ecriture(e) -> str:
    comptes = (e["debits"] + ", " + e["credits"])
    ns = [chiffres(x.strip()) for x in comptes.split(",") if x.strip()]
    for prefs, cyc in ((("617", "443", "444"), "Paie"), (("345", "445"), "TVA"), (("2", "28"), "Immobilisations"),
                       (("4463", "3463", "4465", "11"), "Associés et parties liées"), (("342", "71"), "Clients et ventes"),
                       (("441", "61"), "Fournisseurs et achats"), (("51", "55"), "Trésorerie")):
        if any(n.startswith(prefs) for n in ns):
            return cyc
    return "Autres"


# ===================================================================== point d'entrée
def revue_complete(gl: GrandLivre, bal, per, anom: dict | None = None, releves=None, compte_banque: str = "",
                   declarations_tva=None) -> dict:
    rv = Revue()
    ecr, _ = _ecritures(gl)
    if not releves and any(_n(l).startswith("514") for l in gl.lignes):
        rv.constat("Trésorerie", "T0", "information", "Rapprochement bancaire non fait",
                   "Les relevés bancaires n'ont pas été fournis : les soldes de banque ne sont pas rapprochés",
                   "", "", "", "Obtenir les relevés de l'exercice et du mois suivant la clôture, un fichier par compte")
        rv.demande("Trésorerie", "Relevés bancaires de l'exercice et du mois suivant la clôture (format Excel ou CSV si possible)",
                   "", None, None, "Rapprochement bancaire", 1)
    if declarations_tva is None and any(_n(l).startswith("4455") for l in gl.lignes):
        rv.demande("TVA", "Déclarations de TVA de l'exercice (chiffre d'affaires, TVA facturée, TVA déductible, versement)",
                   "", None, None, "Rapprochement des déclarations avec la comptabilité", 1)
    res = {"rapprochements": rapprocher(gl, releves, rv, compte_banque) if releves else [],
           "tva": revue_tva(gl, ecr, per, rv, declarations_tva),
           "paie": revue_paie(gl, ecr, per, rv),
           "balance_agee": balance_agee(gl, per, rv, bal),
           "parties_liees": parties_liees(gl, per, rv),
           "immobilisations": immobilisations(gl, ecr, per, rv),
           "fournisseurs": identite_fournisseurs(gl, rv)}
    propositions_cloture(gl, ecr, per, rv)
    if anom is not None:
        demandes_ecritures(anom, rv)
    ordre = {"anomalie": 0, "attention": 1, "information": 2}
    rv.constats.sort(key=lambda c: (ordre[c["gravite"]], CYCLES.index(c["cycle"]) if c["cycle"] in CYCLES else 99, c["ref"]))
    rv.demandes.sort(key=lambda d: (d["priorite"], CYCLES.index(d["cycle"]) if d["cycle"] in CYCLES else 99, -(d["montant"] or 0)))
    res.update(constats=rv.constats, demandes=rv.demandes, propositions=rv.propositions)
    return res
