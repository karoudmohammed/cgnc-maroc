"""Audit d'une balance ou d'un grand livre au regard du CGNC.

Deux familles de constats :
- incohérences : contrôles déterministes (équilibre, sens des soldes, comptes hors plan, concordances) ;
- risques par nature : comptes signalés pour ce qu'ils sont, quel que soit leur montant.
"""
from __future__ import annotations

import os
import re
from collections import defaultdict

from .etats import calculer
from .lecture import TOL, Balance, GrandLivre, norm
from .plan import _DATA, chiffres, exercices_anterieurs, intitule, rattacher, sens_normal


def fr(x: float) -> str:
    """Montant au format français : 12 345,67."""
    return f"{x:,.2f}".replace(",", "\u202f").replace(".", ",")


def _liste(comptes, n=12) -> str:
    comptes = list(comptes)
    s = ", ".join(comptes[:n])
    return s + (f" … (+{len(comptes) - n})" if len(comptes) > n else "")


def charger_risques() -> list[dict]:
    regles = []
    with open(os.path.join(_DATA, "risques_nature.txt"), encoding="utf-8") as f:
        for ligne in f:
            ligne = ligne.strip()
            if not ligne or ligne.startswith("#"):
                continue
            p = [x.strip() for x in ligne.split("|")]
            if len(p) >= 5:
                regles.append({"prefixes": [x.strip() for x in p[0].split(",")], "niveau": p[1], "risque": p[2],
                               "diligence": p[3], "houjja": p[4]})
    return regles


def lien_exercice_precedent(numero: str, ouv: float | None, md: float, mc: float, net: float) -> tuple[float | None, str]:
    """Part du solde de clôture (débit +) qui vient de l'exercice précédent, et phrase d'explication.

    Estimation par apurement chronologique : les mouvements qui réduisent le solde apurent
    d'abord le solde d'ouverture (premier entré, premier apuré)."""
    n = chiffres(numero)
    cl = n[:1]
    if cl in ("6", "7"):
        if ouv and abs(ouv) >= 0.005:
            return net, "Anomalie : compte de gestion repris à l'ouverture"
        if exercices_anterieurs(n):
            return net, "Oui, par nature : charge ou produit d'un exercice antérieur"
        return 0.0, "Non : compte de gestion de l'exercice"
    if cl not in ("1", "2", "3", "4", "5"):
        return None, "Hors bilan"
    if ouv is None:
        return None, "Inconnu : solde d'ouverture non fourni"
    if abs(ouv) < 0.005:
        return 0.0, "Non : solde né dans l'exercice" if abs(net) >= 0.005 else "Compte soldé"
    if abs(net) < 0.005:
        return 0.0, "Non : solde N-1 apuré, compte soldé"
    if (ouv > 0) != (net > 0):
        return 0.0, "Non : solde N-1 apuré, solde de sens inverse formé dans l'exercice"
    if md < 0.005 and mc < 0.005:
        return net, "Oui : solde repris de N-1 sans aucun mouvement dans l'exercice"
    reste = abs(ouv) - (mc if ouv > 0 else md)
    if reste < 0.005:
        return 0.0, "Non : solde N-1 apuré, solde formé dans l'exercice"
    part = round(min(reste, abs(net)) * (1 if net > 0 else -1), 2)
    if abs(part) >= abs(net) - 0.005:
        return part, "Oui : solde entièrement antérieur (le solde N-1 n'a été apuré qu'en partie)"
    return part, f"En partie : {fr(abs(part))} viennent de N-1 et ne sont pas apurés"


def _ouverture(c, bal: Balance, bal_n1: Balance | None) -> float | None:
    if bal.ouverture_connue:
        return c.net_ouv
    if bal_n1 is not None:
        x = bal_n1.comptes.get(c.numero)
        return x.net if x else 0.0
    return None


def risques_par_nature(bal: Balance, bal_n1: Balance | None = None) -> list[dict]:
    regles = charger_risques()
    out = []
    lies = re.compile(r"\b(hq|holding|groupe|group|filiale|maison mere|siege|associe|actionnaire|gerant|intercompany|interco)\b")
    for c in bal:
        n = chiffres(c.numero)
        if not (abs(c.net) >= 0.005 or c.md or c.mc):
            continue
        meilleur, longueur = None, 0
        for r in regles:
            for p in r["prefixes"]:
                if n.startswith(p) and len(p) > longueur:
                    meilleur, longueur = r, len(p)
        ouv = _ouverture(c, bal, bal_n1)
        n1 = bal_n1.comptes.get(c.numero) if bal_n1 is not None else None
        part, lien = lien_exercice_precedent(c.numero, ouv, c.md, c.mc, c.net)
        base = {"compte": c.numero, "libelle": c.libelle or rattacher(n)[1], "solde": c.net, "md": c.md, "mc": c.mc,
                "ouverture": ouv, "solde_n1": (n1.net if n1 else (0.0 if bal_n1 is not None else None)),
                "part_n1": part, "lien_n1": lien}
        if meilleur:
            out.append({**base, **{k: meilleur[k] for k in ("niveau", "risque", "diligence", "houjja")}})
        if n[:1] in ("6", "7") and exercices_anterieurs(n):
            out.append({**base, "niveau": "élevé",
                        "risque": "Charge ou produit sur exercices antérieurs : indice d'erreur de séparation des exercices",
                        "diligence": "Identifier l'exercice d'origine ; vérifier la déductibilité ou l'imposition et la prescription",
                        "houjja": "charges sur exercices antérieurs déductibilité"})
        if n[:2] in ("34", "44", "24", "14") and lies.search(norm(c.libelle)):
            out.append({**base, "niveau": "élevé",
                        "risque": "Intitulé évoquant une partie liée (groupe, siège, associé) : opérations intragroupe",
                        "diligence": "Obtenir les conventions ; vérifier les prix de transfert et l'information sur les parties liées",
                        "houjja": "prix de transfert entreprises dépendantes"})
    return out


def auditer(bal: Balance, gl: GrandLivre | None = None, bal_ref: Balance | None = None,
            bal_n1: Balance | None = None) -> tuple[list[dict], list[dict]]:
    """`bal` : balance auditée (lue ou reconstituée du grand livre). `bal_ref` : balance fournie
    en plus du grand livre, pour la concordance des deux documents."""
    K: list[dict] = []

    def constat(ref, gravite, texte, comptes="", montant=None, houjja=""):
        K.append({"ref": ref, "gravite": gravite, "constat": texte, "comptes": comptes, "montant": montant, "houjja": houjja})

    comptes = list(bal)
    # --- C01 équilibre de la balance
    for lib, d, c in (("soldes d'ouverture", "od", "oc"), ("mouvements", "md", "mc"), ("soldes de clôture", "sd", "sc")):
        td, tc = sum(getattr(x, d) for x in comptes), sum(getattr(x, c) for x in comptes)
        if abs(td - tc) > TOL:
            constat("C01", "anomalie", f"Balance déséquilibrée sur les {lib} : débit {td:,.2f}, crédit {tc:,.2f}",
                    montant=td - tc)
    # --- C02 ouverture + mouvements = clôture
    ko = [x.numero for x in comptes if bal.ouverture_connue and not bal.mouvements_estimes
          and abs((x.od - x.oc + x.md - x.mc) - (x.sd - x.sc)) > TOL]
    if ko:
        constat("C02", "anomalie", "Solde de clôture différent de l'ouverture augmentée des mouvements", _liste(ko))
    # --- C03 concordance grand livre / balance
    if gl is not None and bal_ref is not None:
        ecarts = []
        for n in sorted(set(bal.comptes) | set(bal_ref.comptes)):
            a, b = bal.comptes.get(n), bal_ref.comptes.get(n)
            if abs((a.net if a else 0) - (b.net if b else 0)) > TOL:
                ecarts.append(n)
        if ecarts:
            constat("C03", "anomalie", "Soldes du grand livre différents de ceux de la balance", _liste(ecarts))
        else:
            constat("C03", "information", "Le grand livre et la balance concordent compte par compte")
    # --- C05 comptes hors plan CGNC
    hors_classe, hors_compte = [], []
    for x in comptes:
        n = chiffres(x.numero)
        code, lib, niveau = rattacher(n)
        if n[:1] in ("9", "0") or not n:
            hors_classe.append(x.numero)
        elif niveau in ("", "classe", "rubrique", "poste"):
            hors_compte.append(f"{x.numero} ({x.libelle or 'sans intitulé'} → {niveau or 'aucun'} {code})")
    if hors_compte:
        constat("C05", "attention", "Comptes absents du plan de comptes du CGNC (créés par l'entreprise ou plan sectoriel) : "
                "vérifier le rattachement retenu", _liste(hors_compte, 20), houjja="plan de comptes CGNC codification des comptes")
    if hors_classe:
        constat("C05", "information", "Comptes des classes 9 et 0 (analytique, comptes spéciaux) : non repris dans les états",
                _liste(hors_classe))
    # --- C06 sens anormal du solde
    tiers = ("34", "44", "514", "554")
    anormaux, inverses = [], []
    for x in comptes:
        n, s = chiffres(x.numero), sens_normal(x.numero)
        if s == "X" or abs(x.net) < 0.005:
            continue
        if (s == "D" and x.net < 0) or (s == "C" and x.net > 0):
            txt = f"{x.numero} {x.libelle} ({'créditeur' if x.net < 0 else 'débiteur'} {abs(x.net):,.2f})"
            (inverses if n.startswith(tiers) else anormaux).append(txt)
    if anormaux:
        constat("C06", "anomalie", "Solde de sens contraire au fonctionnement du compte selon le CGNC", _liste(anormaux, 20),
                houjja="fonctionnement du compte sens du solde")
    if inverses:
        constat("C06", "attention", "Comptes de tiers ou de banque à solde inversé : reclassés de l'autre côté du bilan, "
                "à analyser (avance, trop-perçu, erreur d'imputation)", _liste(inverses, 20))
    # --- C07 caisse créditrice
    for x in comptes:
        if chiffres(x.numero).startswith("516") and x.net < -TOL:
            constat("C07", "anomalie", "Caisse créditrice à la clôture : impossible matériellement", f"{x.numero} {x.libelle}", x.net)
    # --- C09 amortissements et provisions sans base, ou supérieurs au brut
    e = calculer(bal)
    for ligne, v in e["actif"].items():
        if v["amort"] > v["brut"] + TOL and v["amort"] > 0:
            constat("C09", "anomalie", f"Amortissements et provisions supérieurs à la valeur brute sur le poste {ligne} "
                    f"({intitule(ligne)}) : brut {v['brut']:,.2f}, amortissements {v['amort']:,.2f}", ligne, v["amort"] - v["brut"])
    # --- C10 comptes en double sens
    for a, b, lib in (("1161", "1169", "Report à nouveau"), ("1181", "1189", "Résultats en instance d'affectation"),
                      ("1191", "1199", "Résultat net")):
        if abs(bal.somme(a)) > TOL and abs(bal.somme(b)) > TOL:
            constat("C10", "attention", f"{lib} : solde créditeur ({a}) et solde débiteur ({b}) coexistent, à compenser", f"{a}, {b}")
    if abs(bal.somme("118")) > TOL:
        constat("C11", "attention", "Résultats nets en instance d'affectation non soldés à la clôture : "
                "l'affectation du résultat précédent n'est pas constatée", "118", bal.somme("118"))
    gestion = any(abs(x.net) > TOL for x in comptes if chiffres(x.numero)[:1] in ("6", "7"))
    if gestion and abs(e["resultat_119"]) > TOL:
        constat("C12", "anomalie", "Le compte 119 porte un solde alors que les comptes de gestion ne sont pas soldés : "
                "le résultat serait compté deux fois", "119", e["resultat_119"])
    if any(abs(x.net) > TOL for x in comptes if chiffres(x.numero)[:1] == "8"):
        constat("C13", "attention", "Comptes de la classe 8 non soldés", _liste(x.numero for x in comptes if chiffres(x.numero)[:1] == "8"))
    ouv67 = [x.numero for x in comptes if chiffres(x.numero)[:1] in ("6", "7") and abs(x.net_ouv) > TOL]
    if ouv67:
        constat("C14", "anomalie", "Comptes de charges ou de produits portant un solde d'ouverture", _liste(ouv67))
    # --- C15 équilibre des états
    m = e["masses"]
    if abs(m["total_actif"] - m["total_passif"]) > TOL:
        constat("C15", "anomalie", f"Total actif ({m['total_actif']:,.2f}) différent du total passif ({m['total_passif']:,.2f})",
                montant=m["total_actif"] - m["total_passif"])
    # --- C16 dotations aux amortissements / variation des amortissements
    if not bal.mouvements_estimes and bal.ouverture_connue:
        dot = sum(x.md for x in comptes if chiffres(x.numero).startswith(("6191", "6192", "6193", "6591", "6391", "61981")))
        var = sum(x.mc for x in comptes if chiffres(x.numero).startswith("28"))
        if abs(dot - var) > 1:
            constat("C16", "attention", f"Dotations aux amortissements ({dot:,.2f}) différentes des amortissements "
                    f"constitués dans l'exercice (crédits des comptes 28 : {var:,.2f})", "619x, 6591, 28", dot - var)
        dotp = sum(x.md for x in comptes if chiffres(x.numero).startswith(
            ("6194", "6195", "6196", "61984", "6392", "6393", "6394", "6396", "6594", "6595", "6596")))
        varp = sum(x.mc for x in comptes if chiffres(x.numero).startswith(("29", "39", "59", "15", "45", "135")))
        if abs(dotp - varp) > 1:
            constat("C17", "attention", f"Dotations aux provisions ({dotp:,.2f}) différentes des provisions constituées "
                    f"dans l'exercice (crédits des comptes 13, 15, 29, 39, 45, 59 : {varp:,.2f})", montant=dotp - varp)
        # --- C18 variation de stocks
        for stock, var_cpt, lib, signe in (("311", "6114", "marchandises", 1), ("312", "6124", "matières et fournitures", 1),
                                           (("313", "314", "315"), "713", "produits", -1)):
            ds = bal.somme(stock) - bal.somme(stock, "net_ouv")
            vs = bal.somme(var_cpt)  # charges : débit + ; produits : crédit = net négatif
            attendu = -ds if signe == 1 else -ds
            if abs(vs - attendu) > 1:
                constat("C18", "attention", f"Variation du stock de {lib} au bilan ({ds:,.2f}) non concordante avec le "
                        f"compte de variation {var_cpt} ({vs:,.2f})", f"{stock}, {var_cpt}", vs - attendu)
    # --- C19 TVA
    if bal.somme("3456") > TOL and -bal.somme("4456") > TOL:
        constat("C19", "attention", "Crédit de TVA (3456) et TVA due (4456) simultanés à la clôture", "3456, 4456")
    # --- C20 impôt sur les résultats
    res_avant = e["soldes"]["XI"]
    if gestion and abs(e["soldes"]["XII"]) < TOL:
        constat("C20", "attention", f"Aucun impôt sur les résultats comptabilisé (résultat avant impôts {res_avant:,.2f}) : "
                "la cotisation minimale reste à examiner", "670", houjja="cotisation minimale base de calcul")
    # --- C21 capitaux propres
    cp, capital = m["capitaux_propres"], e["passif"].get("111", 0.0)
    if capital > 0 and cp < capital / 4:
        constat("C21", "anomalie", f"Situation nette ({cp:,.2f}) inférieure au quart du capital ({capital:,.2f}) : "
                "dans les 3 mois suivant l'approbation des comptes, convoquer l'assemblée extraordinaire (SA) ou consulter les "
                "associés (SARL) sur la dissolution anticipée, puis déposer, inscrire et publier la décision ; question de la "
                "continuité d'exploitation", "11",
                houjja="situation nette inférieure au quart du capital social")
    # --- C27 / C28 distribution prélevée sur des réserves non distribuables (loi 17-95, art. 329 à 331)
    cp_cpts = [x for x in comptes if chiffres(x.numero).startswith("11")]
    sortie_cp = sum(x.md for x in cp_cpts) - sum(x.mc for x in cp_cpts)
    if sortie_cp > TOL:
        nd = [x for x in cp_cpts if chiffres(x.numero).startswith(("114", "113")) and x.md > TOL]
        if nd:
            constat("C27", "anomalie", "Réserve légale ou écart de réévaluation débité alors que des fonds sortent des "
                    f"capitaux propres ({fr(sortie_cp)}) : ces postes ne sont pas distribuables, une distribution "
                    "prélevée sur eux serait un dividende fictif. Obtenir le procès-verbal d'affectation",
                    _liste(x.numero for x in nd), sum(x.md for x in nd), houjja="réserve légale non distribuable dividende fictif")
        non_dist = -sum(x.net for x in cp_cpts if chiffres(x.numero).startswith(("111", "113", "114")))
        if cp < non_dist - TOL:
            constat("C28", "anomalie", f"Des fonds sont sortis des capitaux propres ({fr(sortie_cp)}) alors que la situation "
                    f"nette ({fr(cp)}) est inférieure au capital augmenté des réserves non distribuables ({fr(non_dist)}) : "
                    "aucune distribution n'est permise dans ce cas", "11", montant=non_dist - cp,
                    houjja="distribution interdite situation nette inférieure au capital et réserves")
    # --- C29 dotation de la réserve légale (loi 17-95, art. 329 : 5 % du bénéfice diminué des pertes antérieures,
    #     jusqu'au dixième du capital)
    benef = sum(x.md for x in comptes if chiffres(x.numero).startswith(("1181", "1191")))
    if benef > TOL and capital > 0:
        pertes = sum(max(x.net_ouv, 0) for x in comptes if chiffres(x.numero).startswith(("1169", "1189", "1199")))
        rl = [x for x in comptes if chiffres(x.numero).startswith("114")]
        ouv_rl = -sum(x.net_ouv for x in rl)
        dote = sum(x.mc for x in rl)
        requis = min(0.05 * max(benef - pertes, 0), max(capital / 10 - ouv_rl, 0))
        if dote < requis - 1:
            constat("C29", "attention", f"Bénéfice affecté dans l'exercice ({fr(benef)}) : la réserve légale n'a été dotée que de "
                    f"{fr(dote)} alors que 5 % du bénéfice diminué des pertes antérieures, dans la limite du dixième du "
                    f"capital, représente {fr(requis)}. Vérifier la décision d'affectation", "114", requis - dote,
                    houjja="réserve légale prélèvement 5 % dixième du capital")
    # --- C22 écarts de conversion actif sans provision
    eca = bal.somme(("27", "37"))
    if eca > TOL and -bal.somme(("1516", "4506")) + TOL < eca:
        constat("C22", "attention", f"Écarts de conversion actif ({eca:,.2f}) non couverts par une provision pour pertes de change",
                "27, 37, 1516, 4506", houjja="écarts de conversion actif provision pour pertes de change")
    # --- C23 postes inconnus du modèle normal
    if e["defauts"]:
        constat("C23", "attention", "Comptes dont le poste n'existe pas dans le modèle normal : classés par défaut dans les états",
                _liste(f"{n} {l}" for n, l, *_ in e["defauts"]))

    # --- C24 continuité : clôture N-1 = ouverture N
    if bal_n1 is not None and bal.ouverture_connue:
        ecarts = []
        for num in sorted(set(bal.comptes) | set(bal_n1.comptes)):
            n = chiffres(num)
            if n[:1] not in ("1", "2", "3", "4", "5") or n[:2] == "11":
                continue
            a, b = bal_n1.comptes.get(num), bal.comptes.get(num)
            if abs((a.net if a else 0) - (b.net_ouv if b else 0)) > TOL:
                ecarts.append(f"{num} (N-1 {(a.net if a else 0):,.2f} / ouverture {(b.net_ouv if b else 0):,.2f})")
        if ecarts:
            constat("C24", "anomalie", "Soldes d'ouverture différents des soldes de clôture de la balance N-1",
                    _liste(ecarts, 15), houjja="principe d'intangibilité du bilan d'ouverture")
        res_n1 = -bal_n1.somme(("6", "7"))
        cp_n1 = -bal_n1.somme("11") + res_n1
        cp_ouv = -bal.somme("11", "net_ouv")
        if abs(cp_n1 - cp_ouv) > TOL:
            constat("C24", "attention", f"Capitaux propres d'ouverture ({fr(cp_ouv)}) différents des capitaux propres de "
                    f"clôture N-1 résultat compris ({fr(cp_n1)}) : distribution ou affectation passée en à-nouveaux ?",
                    "classe 11", cp_ouv - cp_n1)
        elif not ecarts:
            constat("C24", "information", "Les soldes d'ouverture reprennent exactement la balance N-1 "
                    f"(résultat N-1 de {fr(res_n1)} porté en capitaux propres)")

    # --- C25 sans grand livre : charges créditées, produits débités, d'après les mouvements de la balance
    if gl is None:
        if not bal.mouvements_estimes:
            inv = {}
            for x in comptes:
                n = chiffres(x.numero)
                if n[:1] not in ("6", "7") or sens_normal(n) == "X":
                    continue
                m = x.mc if sens_normal(n) == "D" else x.md
                if m > TOL:
                    inv[x.numero] = m
            if inv:
                constat("C25", "attention", "Comptes de gestion mouvementés en sens inverse d'après la balance (charges "
                        "créditées, produits débités) : annulations, avoirs, extournes ou reprises passées par le compte "
                        "de charge. À justifier par les écritures",
                        _liste(f"{c} ({fr(m)})" for c, m in sorted(inv.items())), sum(inv.values()))
        constat("C26", "information", "Grand livre non fourni : les contrôles par écriture n'ont pas été réalisés "
                "(concordance grand livre / balance, équilibre des journaux et des écritures, caisse créditrice en cours "
                "d'exercice, écritures en double, paiements en espèces) ni les statistiques et la détection d'anomalies "
                "(contreparties inhabituelles, paires suspectes, Benford, valeurs extrêmes, séparation des exercices, tiers)")
    if gl is not None:
        _auditer_gl(gl, bal, constat)
    return K, risques_par_nature(bal, bal_n1)


def _auditer_gl(gl: GrandLivre, bal: Balance, constat) -> None:
    an = gl.a_nouveaux()
    # --- G01 équilibre par journal et par écriture
    for j, p in gl.journaux.items():
        if abs(p["debit"] - p["credit"]) > TOL:
            constat("G01", "anomalie", f"Journal {j or '(sans code)'} déséquilibré : débit {p['debit']:,.2f}, crédit {p['credit']:,.2f}",
                    montant=p["debit"] - p["credit"])
    pieces = any(l.piece for l in gl.lignes)
    if pieces:
        ko = [f"{j} n° {p} du {d}" for (j, p, d), ls in gl.ecritures().items()
              if j not in an and abs(sum(l.debit - l.credit for l in ls)) > TOL]
        if ko:
            constat("G02", "attention", "Écritures non équilibrées par (journal, pièce, date) : pièces incomplètes ou "
                    "numérotation ne permettant pas d'isoler l'écriture", _liste(ko, 15))
    # --- G03 dates
    dates = [l.date for l in gl.lignes if l.date]
    sans_date = sum(1 for l in gl.lignes if not l.date)
    if sans_date:
        constat("G03", "attention", f"{sans_date} lignes sans date lisible")
    if dates:
        debut, fin = min(dates), max(dates)
        if (fin - debut).days > 366:
            constat("G03", "attention", f"Les écritures couvrent plus de douze mois : du {debut} au {fin}")
    # --- G04 solde de caisse négatif en cours d'exercice
    par_caisse = defaultdict(list)
    for l in gl.lignes:
        if chiffres(l.compte).startswith("5161") and l.date:
            par_caisse[l.compte].append(l)
    for cpt, ls in par_caisse.items():
        solde, pire, jour, par_jour = 0.0, 0.0, None, defaultdict(float)
        for l in ls:
            par_jour[l.date] += l.debit - l.credit
        for d in sorted(par_jour):
            solde += par_jour[d]
            if solde < pire - TOL:
                pire, jour = solde, d
        if jour:
            constat("G04", "anomalie", f"Caisse {cpt} créditrice en cours d'exercice : {pire:,.2f} au {jour}", cpt, pire,
                    houjja="caisse solde créditeur")
    # --- G05 charges créditées, produits débités (hors variations de stocks, R.R.R. et clôture)
    inv = defaultdict(float)
    for l in gl.lignes:
        n = chiffres(l.compte)
        if l.journal in an or n[:1] not in ("6", "7") or sens_normal(n) == "X":
            continue
        if (sens_normal(n) == "D" and l.credit) or (sens_normal(n) == "C" and l.debit):
            inv[l.compte] += l.credit + l.debit
    if inv:
        constat("G05", "information", "Comptes de gestion mouvementés en sens inverse (annulations, avoirs, extournes) : "
                "à revoir par sondage", _liste(f"{c} ({m:,.2f})" for c, m in sorted(inv.items())), sum(inv.values()))
    # --- G06 écritures en double
    vus, doubles = defaultdict(int), []
    for l in gl.lignes:
        if l.journal in an or not chiffres(l.compte).startswith(("2", "6", "7", "342", "441")) or chiffres(l.compte).startswith("6147"):
            continue
        vus[(l.compte, l.date, round(l.debit, 2), round(l.credit, 2), norm(l.libelle))] += 1
    doubles = [f"{c} le {d} : {max(db, cr):,.2f} « {lib[:30]} » ×{k}" for (c, d, db, cr, lib), k in vus.items() if k > 1 and lib]
    if doubles:
        constat("G06", "attention", "Lignes identiques (même compte, date, montant et libellé) : doubles enregistrements possibles",
                _liste(doubles, 15))
    # --- G07 lignes sans libellé
    vides = sum(1 for l in gl.lignes if not l.libelle.strip())
    if vides:
        constat("G07", "information", f"{vides} lignes sans libellé")
    # --- G08 comptes de tiers non lettrés (si le lettrage est fourni)
    if any(l.lettrage for l in gl.lignes):
        non = defaultdict(float)
        for l in gl.lignes:
            if chiffres(l.compte).startswith(("342", "441")) and not l.lettrage and l.journal not in an:
                non[l.compte] += l.debit - l.credit
        ouverts = {c: v for c, v in non.items() if abs(v) > TOL}
        if ouverts:
            constat("G08", "information", "Comptes clients et fournisseurs portant des lignes non lettrées : "
                    "à rapprocher de la balance âgée", _liste(f"{c} ({v:,.2f})" for c, v in sorted(ouverts.items())))
    # --- G09 à-nouveaux sur les comptes de gestion
    if any(chiffres(l.compte)[:1] in ("6", "7") for l in gl.lignes if l.journal in an):
        constat("G09", "anomalie", "Le journal d'à-nouveaux reprend des comptes de charges ou de produits")
