#!/usr/bin/env python3
"""CGNC Maroc — états de synthèse, audit et consultation du plan de comptes.

  python cgnc.py inspecter FICHIER                 disposition reconnue (colonnes, journaux)
  python cgnc.py etats   --balance B | --gl G  [--balance-n1 B1] [--sortie X.xlsx]
  python cgnc.py audit   --balance B et/ou --gl G  [--balance-n1 B1] [--sortie X.xlsx]
  python cgnc.py liasse  --balance B | --gl G  --modele LIASSE.xlsm --sortie COPIE.xlsm [--balance-n1 B1]
  python cgnc.py compte  3421 [6147 ...]           rattachement d'un compte au plan CGNC
  python cgnc.py tendance --balance B1 --balance B2 [...] --exercices 2023,2024  évolution sur plusieurs exercices
  python cgnc.py dossier creer|etat|lancer CHEMIN  dossier de mission : arborescence, inventaire, revue complète
"""
from __future__ import annotations

import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
try:
    import openpyxl  # noqa: F401
except ImportError:
    sys.exit("openpyxl n'est pas installé. Lancez : " + os.path.basename(sys.executable) + " -m pip install --user openpyxl "
             "(voir PREREQUIS.md à la racine du plugin).")
from cgnc_lib import audit as A  # noqa: E402
from cgnc_lib import etats as E  # noqa: E402
from cgnc_lib import fiscal as F  # noqa: E402
from cgnc_lib import lecture as L  # noqa: E402
from cgnc_lib import plan as P  # noqa: E402


def _cols(s):
    return dict(x.split("=") for x in s.split(",")) if s else None


def charger(a):
    """Retourne (balance de travail, grand livre ou None, balance fournie ou None)."""
    gl = bal_f = None
    if a.gl:
        gl = L.lire_grand_livre(a.gl, a.feuille_gl, _cols(a.colonnes_gl), a.entete_gl,
                                a.journal_an.split(",") if a.journal_an else None)
    if a.balance:
        bal_f = L.lire_balance(a.balance, a.feuille, _cols(a.colonnes), a.entete)
    if gl is None and bal_f is None:
        raise SystemExit("Indiquez --balance et/ou --gl.")
    if bal_f is not None:
        bal = bal_f
    else:
        bal = L.balance_depuis_gl(gl)
    if gl is not None and bal_f is not None:  # intitulés de la balance vers le grand livre
        for n, c in bal_f.comptes.items():
            gl.libelles.setdefault(n, c.libelle)
    for c in bal.comptes.values():
        if not c.libelle:
            c.libelle = (gl.libelles.get(c.numero) if gl else "") or P.rattacher(c.numero)[1]
    return bal, gl, bal_f


def cmd_inspecter(a):
    lignes, feuille, feuilles = L.lire_tableau(a.fichier, a.feuille)
    h = L.trouver_entete(lignes)
    out = {"feuilles": feuilles, "feuille_lue": feuille, "ligne_entete": h + 1,
           "entete": [str(x) if x is not None else "" for x in (lignes[h] if h >= 0 else [])]}
    roles = [L._role(c) for c in (lignes[h] if h >= 0 else [])]
    out["roles_des_colonnes"] = {f"{i + 1}": r for i, r in enumerate(roles) if r}
    est_gl = "date" in roles or "journal" in roles
    if L.aplatir_blocs(lignes):
        est_gl = True
        out["disposition_devinee"] = {"presentation": "par blocs (compte en ligne-titre)",
                                      **{k: v + 1 for k, v in L.aplatir_blocs(lignes)[2].items()}}
    elif h < 0 and L.deviner_colonnes_gl(lignes) is not None:
        est_gl = True
        out["disposition_devinee"] = {k: v + 1 for k, v in L.deviner_colonnes_gl(lignes).items()}
    out["type_probable"] = "grand livre" if est_gl else "balance"
    try:
        if est_gl:
            gl = L.lire_grand_livre(a.fichier, a.feuille)
            out.update(lignes=len(gl.lignes), comptes=len({l.compte for l in gl.lignes}), notes=gl.notes,
                       journaux={j: {**p, "du": str(p["du"]), "au": str(p["au"])} for j, p in gl.journaux.items()})
        else:
            b = L.lire_balance(a.fichier, a.feuille)
            cs = list(b)
            out.update(comptes=len(cs), disposition=b.disposition, notes=b.notes,
                       totaux={k: round(sum(getattr(c, k) for c in cs), 2) for k in ("od", "oc", "md", "mc", "sd", "sc")},
                       longueurs_des_comptes=sorted({len(c.numero) for c in cs}))
    except SystemExit as e:
        out["erreur"] = str(e)
    out["premieres_lignes"] = [[str(x)[:24] if x is not None else "" for x in l[:14]] for l in lignes[max(h, 0):max(h, 0) + 4]]
    print(json.dumps(out, ensure_ascii=False, indent=1, default=str))


def _etats(a):
    bal, gl, bal_f = charger(a)
    e = E.calculer(bal)
    notes = list(bal.notes) + (gl.notes if gl else [])
    if a.balance_n1:
        b1 = L.lire_balance(a.balance_n1, a.feuille_n1, _cols(a.colonnes_n1), None)
        e1, cpc_prec, es1 = E.calculer(b1), True, None
        es1 = E.esg(b1, e1)
    elif bal.ouverture_connue:
        b1, e1, cpc_prec, es1 = None, E.calculer(bal, ouverture=True), False, None
        notes.append("Balance N-1 non fournie : le bilan précédent vient des soldes d'ouverture ; "
                     "les colonnes N-1 du CPC et de l'ESG restent vides.")
    else:
        b1 = e1 = es1 = None
        cpc_prec = False
        notes.append("Ni balance N-1 ni soldes d'ouverture : pas de comparatif, pas de tableau de financement.")
    es = E.esg(bal, e, gl)
    notes += es["notes"]
    tf = E.tableau_financement(bal, e, e1, es, gl) if e1 else None
    if tf and gl is None:
        notes.append("Tableau de financement établi sur les mouvements de la balance : les virements de poste à poste "
                     "ne sont pas neutralisés. Fournissez le grand livre pour des flux exacts.")
    m = e["masses"]
    ctl = [("Total actif = total passif", m["total_actif"], m["total_passif"]),
           ("Résultat net du bilan = résultat net du CPC", e["passif"].get("119", 0.0), e["soldes"]["XIII"] + e["resultat_119"]),
           ("Résultat net du CPC = résultat net de l'ESG", e["soldes"]["XIII"], es["res_net"]),
           ("Résultat d'exploitation du CPC = celui de l'ESG", e["soldes"]["III"], es["res_exploitation"]),
           ("Total produits - total charges = résultat net", e["soldes"]["XIV"] - e["soldes"]["XV"], e["soldes"]["XIII"])]
    if e1:
        ctl.append(("Total actif N-1 = total passif N-1", e1["masses"]["total_actif"], e1["masses"]["total_passif"]))
    if tf:
        ctl.append(("TF : variation du fonds de roulement par les flux = par le bilan", tf["var_frf_flux"], tf["var_frf_bilan"]))
        ctl.append(("TF : variation FRF = variation BFG + variation trésorerie", tf["var_frf_bilan"], tf["var_bfg"] + tf["var_tresorerie"]))
    return bal, gl, bal_f, b1, e, e1, cpc_prec, es, es1, tf, ctl, notes


def _ratios(a, bal, gl, b1, liasses=None):
    from cgnc_lib import liasse_lecture as LL
    from cgnc_lib import ratios as RA
    if liasses is None:
        liasses = [LL.lire(x) for x in (getattr(a, "liasse", None) or [])]
    return RA.preparer(bal, gl, b1, liasses, a.exercice, getattr(a, "forme", "") or "")


def cmd_etats(a):
    from cgnc_lib.sortie import ecrire_etats
    bal, gl, bal_f, b1, e, e1, cpc_prec, es, es1, tf, ctl, notes = _etats(a)
    sortie = a.sortie or "etats_de_synthese.xlsx"
    ecrire_etats(sortie, a.societe, a.exercice, e, e1, cpc_prec, es, es1, tf, ctl, bal, notes, b1, _ratios(a, bal, gl, b1))
    m = e["masses"]
    print(json.dumps({
        "fichier": os.path.abspath(sortie), "comptes": len(bal.comptes),
        "total_actif": m["total_actif"], "total_passif": m["total_passif"],
        "chiffre_affaires": e["soldes"]["CA"], "resultat_exploitation": e["soldes"]["III"],
        "resultat_net": e["soldes"]["XIII"], "caf": es["caf"],
        "controles": [{"controle": l, "ecart": round(x - y, 2), "ok": abs(x - y) <= 0.01} for l, x, y in ctl],
        "comptes_reclasses": len(e["reclassements"]), "comptes_classes_par_defaut": len(e["defauts"]),
        "notes": notes}, ensure_ascii=False, indent=1))


def executer_audit(a, sortie: str, note: str | None = None, demandes: str | None = None) -> dict:
    """Revue complète : classeur, et si demandé note de synthèse (.docx) et demande de pièces pour le client."""
    import datetime as dt
    from cgnc_lib import classeur as K
    from cgnc_lib import reglages as R
    from cgnc_lib import revue as RV
    from cgnc_lib.sortie import ecrire_audit
    R.reinitialiser()
    if getattr(a, "seuils", None):
        R.remplacer_seuils(a.seuils)
    bal, gl, bal_f = charger(a)
    travail = L.balance_depuis_gl(gl) if gl is not None else bal
    if gl is not None:
        for c in travail.comptes.values():
            c.libelle = c.libelle or gl.libelles.get(c.numero, "") or P.rattacher(c.numero)[1]
    b1 = L.lire_balance(a.balance_n1, a.feuille_n1, _cols(a.colonnes_n1), None) if a.balance_n1 else None
    constats, risques = A.auditer(travail, gl, bal_f if gl is not None else None, b1)
    fiscaux = F.risques_fiscaux(travail)
    ctl_f = F.controles_fiscaux(travail, a.exercice, gl, b1)
    ech = F.echeancier(a.exercice, -travail.somme(("711", "712")))
    suivi_chemin = getattr(a, "suivi", None) or getattr(a, "revues", None)
    suivi = K.lire_suivi(suivi_chemin) if suivi_chemin else None
    prof = anom = revue = None
    secteur = ""
    releves = []
    if gl is not None:
        from cgnc_lib import grand_livre as GL
        revues = GL.lire_revues(suivi_chemin) if suivi_chemin else None
        gl1 = L.lire_grand_livre(a.gl_n1, a.feuille_gl_n1) if getattr(a, "gl_n1", None) else None
        secteur = getattr(a, "secteur", "") or GL.deviner_secteur(gl)
        R.appliquer_seuils_secteur(GL.seuils_secteur(secteur))
        prof = GL.profil(gl, a.exercice)
        anom = GL.anomalies(gl, travail, a.exercice, getattr(a, "secteur", ""), revues, gl1)
        releves = [(os.path.basename(x), RV.lire_releve(x)) for x in (getattr(a, "releve", None) or [])]
        decl = RV.lire_declarations_tva(a.declarations_tva) if getattr(a, "declarations_tva", None) else None
        revue = RV.revue_complete(gl, travail, anom["periode"], anom, releves or None, getattr(a, "compte_banque", "") or "", decl)
    annee = anom["annee"] if anom else (int(a.exercice[-4:]) if a.exercice[-4:].isdigit() else None)
    exercice = a.exercice or (str(annee) if annee else "")
    fichiers = [(lib, ch) for lib, ch in (("Grand livre", a.gl), ("Balance", a.balance), ("Balance N-1", a.balance_n1),
                                          ("Grand livre N-1", getattr(a, "gl_n1", None)),
                                          ("Déclarations de TVA", getattr(a, "declarations_tva", None)),
                                          ("Revue précédente", suivi_chemin), ("Réglages de la mission", getattr(a, "seuils", None))) if ch]
    fichiers += [("Relevé bancaire", x) for x in (getattr(a, "releve", None) or [])]
    trace = {"version": R.version(), "date": dt.datetime.now().strftime("%d/%m/%Y %H:%M"),
             "fichiers": [{"role": lib, "nom": os.path.basename(ch), "taille": os.path.getsize(ch), "sha256": R.empreinte(ch)}
                          for lib, ch in fichiers],
             "options": {k: v for k, v in vars(a).items() if v not in (None, "", False, []) and k not in ("f", "cmd")
                         and k not in ("gl", "balance", "balance_n1", "gl_n1", "revues", "suivi", "seuils", "sortie", "releve",
                                       "declarations_tva", "note", "demandes", "liasse")},
             "secteur": (anom["secteur"] + (" (d'après le grand livre)" if anom["secteur_devine"] else "")) if anom else "",
             "periode": f"du {anom['periode'][0]:%d/%m/%Y} au {anom['periode'][1]:%d/%m/%Y}" if anom and anom.get("periode") else "",
             "lecture": gl.notes if gl is not None else [],
             "seuils_modifies": {k: {"valeur_du_plugin": v[0], "valeur_de_la_mission": v[1]} for k, v in R.seuils_modifies().items()},
             "referentiel": R.referentiel(), "empreintes_des_regles": R.empreintes_referentiels(),
             "alerte_edition": R.alerte_edition(annee),
             "decisions_reprises": anom["revues"] if anom else 0}
    limites = []
    if gl is None:
        limites.append("Grand livre non fourni : les écritures, la TVA, la paie, l'ancienneté des tiers, les parties liées et les "
                       "immobilisations n'ont pas été examinées.")
    elif any(t["ref"] == "A0" for t in anom["tests"]):
        limites.append("Le grand livre fourni est partiel : les contrôles qui lisent une écriture entière n'ont pas été faits.")
    if gl is not None and not releves:
        limites.append("Relevés bancaires non fournis : les soldes de banque ne sont pas rapprochés.")
    if gl is not None and not getattr(a, "declarations_tva", None):
        limites.append("Déclarations de TVA non fournies : la TVA comptabilisée n'est pas rapprochée de la TVA déclarée.")
    if b1 is None:
        limites.append("Balance de l'exercice précédent non fournie : le comparatif repose sur les soldes d'ouverture.")
    liasse = None
    from cgnc_lib import liasse_lecture as LL
    lues = [LL.lire(x) for x in (getattr(a, "liasse", None) or [])]
    if lues:
        from cgnc_lib import liasse_controles as LC
        ln, l1 = LC.choisir(lues, annee)
        if ln is None:
            limites.append("La liasse fournie est celle de l'exercice précédent : la liasse de l'exercice n'a pas été rapprochée.")
        else:
            liasse = LC.controler(ln, l1, travail, b1, gl, getattr(a, "forme", ""), exercice, ctl_f,
                                  (revue or {}).get("fournisseurs"))
            fichiers += [("Liasse fiscale", ln["fichier"])] + ([("Liasse fiscale N-1", l1["fichier"])] if l1 else [])
    else:
        limites.append("Liasse fiscale non fournie : la déclaration du résultat fiscal et ses tableaux n'ont pas été rapprochés "
                       "de la comptabilité.")
    notes_sect = []
    if secteur:
        from cgnc_lib import grand_livre as GL
        notes_sect = GL.notes_secteur(secteur)
    trace["fichiers"] = [{"role": lib, "nom": os.path.basename(ch), "taille": os.path.getsize(ch), "sha256": R.empreinte(ch)}
                         for lib, ch in fichiers]
    res = ecrire_audit(sortie, a.societe, exercice, constats, risques, gl.journaux if gl else None, fiscaux, ctl_f, ech,
                       travail, b1, prof, anom, trace, revue, suivi, notes_sect, limites, liasse,
                       _ratios(argparse.Namespace(exercice=exercice, forme=getattr(a, "forme", "")), travail, gl, b1, lues))
    props = (revue or {}).get("propositions", [])
    dems = res["demandes"]
    if note:
        from cgnc_lib.note import ecrire_note
        ecrire_note(note, a.societe, exercice, trace["periode"], trace["fichiers"], res["points"], res["chiffres_cles"], props,
                    res["total_propositions"], dems, notes_sect, ([trace["alerte_edition"]] if trace["alerte_edition"] else []) + limites,
                    (suivi or {}).get("points"))
    if demandes:
        K.ecrire_demande_client(demandes, a.societe, exercice, dems)
    resume_gl = None
    if anom is not None:
        resume_gl = {"regroupement": anom["mode"], "secteur": trace["secteur"], "periode": trace["periode"],
                     "decisions_reprises": anom["revues"],
                     "tests": [{k: t[k] for k in ("ref", "gravite", "titre", "nombre", "montant")} for t in anom["tests"]],
                     "ecritures_a_examiner": len(anom["ecritures"]),
                     "prioritaires": [{k: e[k] for k in ("score", "journal", "piece", "date", "montant", "detail")}
                                      for e in anom["ecritures"][:15] if not e["revue"]],
                     "benford": prof["benford"].get("conclusion")}
    pts = res["points"]
    return {"fichier": os.path.abspath(sortie), "note": os.path.abspath(note) if note else None,
            "demande_de_pieces": os.path.abspath(demandes) if demandes else None,
            "points": {"total": len(pts), **{g: sum(1 for p in pts if p["gravite"] == g) for g in ("anomalie", "attention", "information")},
                       "par_cycle": {c: sum(1 for p in pts if p["cycle"] == c) for c in K.CYCLES if any(p["cycle"] == c for p in pts)},
                       "anomalies": [{k: p[k] for k in ("numero", "cycle", "ref", "point", "montant")} for p in pts if p["gravite"] == "anomalie"][:25]},
            "pieces_a_demander": len(dems), "ecritures_proposees": len(props), "effet_propositions": res["total_propositions"],
            "notes_secteur": notes_sect, "limites": limites, "constats": constats, "risques": risques,
            "controles_fiscaux": ctl_f, "risques_fiscaux": len(fiscaux), "journaux": gl.journaux if gl else None,
            "grand_livre": resume_gl,
            "tracabilite": {k: trace[k] for k in ("version", "date", "fichiers", "seuils_modifies", "alerte_edition")}}


def cmd_audit(a):
    out = executer_audit(a, a.sortie or "audit_cgnc.xlsx", a.note, a.demandes)
    print(json.dumps(out, ensure_ascii=False, indent=1, default=str))


def cmd_tendance(a):
    from cgnc_lib import tendance as T
    if len(a.balance) < 2:
        raise SystemExit("Indiquez au moins deux balances (--balance, une par exercice, de la plus ancienne à la plus récente).")
    annees = a.exercices.split(",") if a.exercices else [f"Exercice {i + 1}" for i in range(len(a.balance))]
    if len(annees) != len(a.balance):
        raise SystemExit("Autant d'exercices (--exercices) que de balances, dans le même ordre.")
    res = [T.calculer(L.lire_balance(b)) for b in a.balance]
    sortie = a.sortie or "evolution.xlsx"
    sig = T.ecrire_tendance(sortie, a.societe, annees, res)
    print(json.dumps({"fichier": os.path.abspath(sortie), "exercices": annees,
                      "chiffres": {lib: [r["chiffres"][i] for r in res] for i, (lib, _) in enumerate(T.CHIFFRES)},
                      "tendances": sig}, ensure_ascii=False, indent=1, default=str))


def cmd_dossier(a):
    import argparse as ap
    from cgnc_lib import dossier as D
    if a.action == "creer":
        out = D.creer(a.chemin, a.societe, a.exercice, a.secteur)
        out["inventaire"].pop("_chemins", None)
        print(json.dumps(out, ensure_ascii=False, indent=1, default=str))
        return
    inv = D.etat(a.chemin)
    ch = inv.pop("_chemins")
    if a.action == "etat":
        print(json.dumps(inv, ensure_ascii=False, indent=1, default=str))
        return
    if not inv["pret"]:
        print(json.dumps({**inv, "revue": "non lancée : il faut au moins la balance ou le grand livre"}, ensure_ascii=False, indent=1))
        return
    fiche = inv["fiche"]
    trav = os.path.join(a.chemin, D.TRAVAUX)
    noms = {"classeur": "Revue des comptes.xlsx", "note": "Note de synthèse.docx", "demandes": "Demande de pièces.xlsx",
            "etats": "États de synthèse.xlsx", "liasse": "Liasse remplie.xlsm"}
    precedent = os.path.join(trav, noms["classeur"])
    archives = D.archiver(a.chemin, list(noms.values()))
    suivi = None
    if os.path.exists(precedent):
        suivi = os.path.join(a.chemin, archives[0]) if archives else precedent
    seuils = os.path.join(a.chemin, "Réglages de la mission.txt")
    ns = ap.Namespace(balance=ch["balance"][0] if ch["balance"] else None, gl=ch["grand livre"][0] if ch["grand livre"] else None,
                      balance_n1=ch["balance N-1"][0] if ch["balance N-1"] else None,
                      gl_n1=ch["grand livre N-1"][0] if ch["grand livre N-1"] else None, feuille=None, feuille_gl=None,
                      feuille_n1=None, feuille_gl_n1=None, colonnes=None, colonnes_gl=None, colonnes_n1=None, entete=None,
                      entete_gl=None, journal_an=None, societe=fiche.get("societe", ""), exercice=fiche.get("exercice", ""),
                      secteur=fiche.get("secteur", ""), seuils=seuils if os.path.exists(seuils) else None, suivi=suivi, revues=None,
                      releve=ch["relevés"], compte_banque=fiche.get("compte_banque", ""),
                      declarations_tva=ch["déclarations TVA"][0] if ch["déclarations TVA"] else None,
                      liasse=ch.get("liasse") or None, forme=fiche.get("forme", ""))
    out = {"inventaire": inv, "versions_archivees": archives}
    revue = executer_audit(ns, os.path.join(trav, noms["classeur"]), os.path.join(trav, noms["note"]), os.path.join(trav, noms["demandes"]))
    out["revue"] = {k: revue[k] for k in ("fichier", "note", "demande_de_pieces", "points", "pieces_a_demander", "ecritures_proposees",
                                          "effet_propositions", "notes_secteur", "limites", "tracabilite")}
    out["revue"]["grand_livre"] = revue["grand_livre"] and {k: revue["grand_livre"][k] for k in ("secteur", "periode", "ecritures_a_examiner",
                                                                                              "decisions_reprises", "prioritaires")}
    if not ns.exercice and revue["grand_livre"] and revue["grand_livre"]["periode"]:
        ns.exercice = revue["grand_livre"]["periode"][-4:]
    from cgnc_lib.sortie import ecrire_etats
    bal, gl, bal_f, b1, e, e1, cpc_prec, es, es1, tf, ctl, notes = _etats(ns)
    ecrire_etats(os.path.join(trav, noms["etats"]), ns.societe, ns.exercice, e, e1, cpc_prec, es, es1, tf, ctl, bal, notes, b1,
                 _ratios(ns, bal, gl, b1))
    out["etats"] = {"fichier": os.path.abspath(os.path.join(trav, noms["etats"])),
                    "controles_en_ecart": [l for l, x, y in ctl if abs(x - y) > 0.01]}
    if ch["modèle de liasse"]:
        try:
            from cgnc_lib.liasse import remplir
            out["liasse"] = {"message": remplir(ch["modèle de liasse"][0], os.path.join(trav, noms["liasse"]), bal, b1),
                             "fichier": os.path.abspath(os.path.join(trav, noms["liasse"]))}
        except BaseException as x:  # Excel absent ou modèle illisible : la revue reste valable
            out["liasse"] = {"erreur": str(x)}
    print(json.dumps(out, ensure_ascii=False, indent=1, default=str))


def cmd_liasse(a):
    from cgnc_lib.liasse import remplir
    bal, gl, _ = charger(a)
    b1 = L.lire_balance(a.balance_n1, a.feuille_n1, _cols(a.colonnes_n1), None) if a.balance_n1 else None
    print(remplir(a.modele, a.sortie, bal, b1))
    print("Liasse remplie :", os.path.abspath(a.sortie))


def cmd_compte(a):
    out = []
    for n in a.numeros:
        code, lib, niveau = P.rattacher(n)
        ch = P.chiffres(n)
        d = {"compte": n, "rattache_a": code, "intitule_cgnc": lib, "niveau": niveau,
             "existe_dans_le_cgnc": niveau in ("compte", "sous-compte"), "sens_normal": P.sens_normal(n),
             "hierarchie": [f"{ch[:k]} {P.intitule(ch[:k])}" for k in range(1, min(len(ch), 5) + 1) if ch[:k] in P.plan()]}
        if ch[:1] in "12345" and ch:
            cote, ligne, col = E._ligne_bilan(ch, 1 if P.sens_normal(n) != "C" else -1)
            d["etat"] = f"Bilan {'actif' if cote == 'A' else 'passif'}, ligne {ligne} ({P.intitule(ligne)}), colonne {col}"
        elif ch[:1] in ("6", "7"):
            k = E._ligne_cpc(ch)
            d["etat"] = f"CPC, ligne {k} ({P.intitule(k)})" + (", colonne exercices précédents" if P.exercices_anterieurs(ch) else "")
        regles = [r for r in A.charger_risques() if any(ch.startswith(p) for p in r["prefixes"])]
        if regles:
            r = max(regles, key=lambda r: max(len(p) for p in r["prefixes"] if ch.startswith(p)))
            d["risque_par_nature"] = {k: r[k] for k in ("niveau", "risque", "diligence", "houjja")}
        d["fiscalite_cgi_2026"] = [{**{k: r[k] for k in ("impot", "fait", "risque", "declarations", "articles")},
                                    "retenu_si": F.CONDITIONS[r["condition"]]}
                                   for r in F.regles_du_compte(ch)]
        out.append(d)
    print(json.dumps(out, ensure_ascii=False, indent=1))


def main():
    for flux in (sys.stdout, sys.stderr):
        try:
            flux.reconfigure(encoding="utf-8")
        except Exception:
            pass
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sp = p.add_subparsers(dest="cmd", required=True)
    s = sp.add_parser("inspecter"); s.add_argument("fichier"); s.add_argument("--feuille"); s.set_defaults(f=cmd_inspecter)

    def communs(s):
        s.add_argument("--balance"); s.add_argument("--gl"); s.add_argument("--balance-n1", dest="balance_n1")
        s.add_argument("--feuille"); s.add_argument("--feuille-gl", dest="feuille_gl"); s.add_argument("--feuille-n1", dest="feuille_n1")
        s.add_argument("--colonnes", help="ex. compte=A,libelle=B,od=C,oc=D,md=E,mc=F,sd=I,sc=J")
        s.add_argument("--colonnes-gl", dest="colonnes_gl",
                       help="ex. compte=A,date=B,piece=C,journal=D,libelle=E,contrepartie=I,debit=J,credit=K")
        s.add_argument("--colonnes-n1", dest="colonnes_n1")
        s.add_argument("--entete", type=int, help="numéro de la ligne d'en-tête de la balance")
        s.add_argument("--entete-gl", dest="entete_gl", type=int)
        s.add_argument("--journal-an", dest="journal_an", help="codes des journaux d'à-nouveaux, séparés par des virgules")
        s.add_argument("--societe", default=""); s.add_argument("--exercice", default=""); s.add_argument("--sortie")

    for nom, f in (("etats", cmd_etats), ("audit", cmd_audit), ("liasse", cmd_liasse)):
        s = sp.add_parser(nom); communs(s); s.set_defaults(f=f)
        if nom == "liasse":
            s.add_argument("--modele", required=True)
        if nom == "etats":
            s.add_argument("--liasse", action="append", help="liasse fiscale remplie (.xlsm ou .xlsx), pour l'exercice "
                                                             "précédent des ratios quand la balance N-1 manque")
            s.add_argument("--forme", default="", help="forme juridique (SA, SARL…)")
        if nom == "audit":
            s.add_argument("--secteur", default="", help="profil de data/secteurs.txt (general, immobilier…) ; déduit du grand livre si absent")
            s.add_argument("--seuils", help="fichier de réglages de la mission (mêmes clés que data/seuils.txt)")
            s.add_argument("--revues", help="classeur d'audit précédent dont la colonne « Décision du réviseur » est reprise")
            s.add_argument("--gl-n1", dest="gl_n1", help="grand livre de l'exercice précédent, pour la comparaison")
            s.add_argument("--feuille-gl-n1", dest="feuille_gl_n1")
            s.add_argument("--suivi", help="classeur de revue précédent : réponses, statuts et décisions repris")
            s.add_argument("--releve", action="append", help="relevé bancaire (Excel ou CSV) ; répétez l'option par compte")
            s.add_argument("--compte-banque", dest="compte_banque", default="", help="compte 514 à rapprocher")
            s.add_argument("--declarations-tva", dest="declarations_tva", help="tableau des déclarations de TVA déposées")
            s.add_argument("--note", help="note de synthèse à écrire (.docx)")
            s.add_argument("--demandes", help="demande de pièces à envoyer au client (.xlsx)")
            s.add_argument("--liasse", action="append", help="liasse fiscale remplie (.xlsm ou .xlsx) de l'exercice ou de "
                                                             "l'exercice précédent ; répétez l'option pour les deux")
            s.add_argument("--forme", default="", help="forme juridique (SA, SARL…) ; sinon lue dans la raison sociale")
    s = sp.add_parser("compte"); s.add_argument("numeros", nargs="+"); s.set_defaults(f=cmd_compte)
    s = sp.add_parser("tendance"); s.add_argument("--balance", action="append", required=True)
    s.add_argument("--exercices", help="ex. 2022,2023,2024"); s.add_argument("--societe", default=""); s.add_argument("--sortie")
    s.set_defaults(f=cmd_tendance)
    s = sp.add_parser("dossier"); s.add_argument("action", choices=["creer", "etat", "lancer"]); s.add_argument("chemin")
    s.add_argument("--societe", default=""); s.add_argument("--exercice", default=""); s.add_argument("--secteur", default="")
    s.set_defaults(f=cmd_dossier)
    a = p.parse_args()
    if a.cmd == "liasse" and not a.sortie:
        raise SystemExit("Indiquez --sortie pour la copie remplie de la liasse.")
    a.f(a)


if __name__ == "__main__":
    main()
