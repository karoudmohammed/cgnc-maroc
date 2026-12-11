#!/usr/bin/env python3
"""CGNC Maroc — états de synthèse, audit et consultation du plan de comptes.

  python cgnc.py inspecter FICHIER                 disposition reconnue (colonnes, journaux)
  python cgnc.py etats   --balance B | --gl G  [--balance-n1 B1] [--sortie X.xlsx]
  python cgnc.py audit   --balance B et/ou --gl G  [--balance-n1 B1] [--sortie X.xlsx]
  python cgnc.py liasse  --balance B | --gl G  --modele LIASSE.xlsm --sortie COPIE.xlsm [--balance-n1 B1]
  python cgnc.py compte  3421 [6147 ...]           rattachement d'un compte au plan CGNC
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


def cmd_etats(a):
    from cgnc_lib.sortie import ecrire_etats
    bal, gl, bal_f, b1, e, e1, cpc_prec, es, es1, tf, ctl, notes = _etats(a)
    sortie = a.sortie or "etats_de_synthese.xlsx"
    ecrire_etats(sortie, a.societe, a.exercice, e, e1, cpc_prec, es, es1, tf, ctl, bal, notes, b1)
    m = e["masses"]
    print(json.dumps({
        "fichier": os.path.abspath(sortie), "comptes": len(bal.comptes),
        "total_actif": m["total_actif"], "total_passif": m["total_passif"],
        "chiffre_affaires": e["soldes"]["CA"], "resultat_exploitation": e["soldes"]["III"],
        "resultat_net": e["soldes"]["XIII"], "caf": es["caf"],
        "controles": [{"controle": l, "ecart": round(x - y, 2), "ok": abs(x - y) <= 0.01} for l, x, y in ctl],
        "comptes_reclasses": len(e["reclassements"]), "comptes_classes_par_defaut": len(e["defauts"]),
        "notes": notes}, ensure_ascii=False, indent=1))


def cmd_audit(a):
    from cgnc_lib.sortie import ecrire_audit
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
    sortie = a.sortie or "audit_cgnc.xlsx"
    prof = anom = None
    from cgnc_lib import reglages as R
    import datetime as dt
    if a.seuils:
        R.remplacer_seuils(a.seuils)
    if gl is not None:
        from cgnc_lib import grand_livre as GL
        revues = GL.lire_revues(a.revues) if a.revues else None
        gl1 = L.lire_grand_livre(a.gl_n1, a.feuille_gl_n1) if a.gl_n1 else None
        prof = GL.profil(gl, a.exercice)
        anom = GL.anomalies(gl, travail, a.exercice, a.secteur, revues, gl1)
    annee = anom["annee"] if anom else (int(a.exercice[-4:]) if a.exercice[-4:].isdigit() else None)
    fichiers = [(lib, ch) for lib, ch in (("Grand livre", a.gl), ("Balance", a.balance), ("Balance N-1", a.balance_n1),
                                          ("Grand livre N-1", a.gl_n1), ("Décisions reprises de", a.revues),
                                          ("Réglages de la mission", a.seuils)) if ch]
    trace = {"version": R.version(), "date": dt.datetime.now().strftime("%d/%m/%Y %H:%M"),
             "fichiers": [{"role": lib, "nom": os.path.basename(ch), "taille": os.path.getsize(ch), "sha256": R.empreinte(ch)}
                          for lib, ch in fichiers],
             "options": {k: v for k, v in vars(a).items() if v not in (None, "", False) and k not in ("f", "cmd")
                         and k not in ("gl", "balance", "balance_n1", "gl_n1", "revues", "seuils", "sortie")},
             "secteur": (anom["secteur"] + (" (déduit du grand livre)" if anom["secteur_devine"] else " (indiqué)")) if anom else "",
             "periode": f"du {anom['periode'][0]:%d/%m/%Y} au {anom['periode'][1]:%d/%m/%Y}" if anom and anom.get("periode") else "",
             "lecture": gl.notes if gl is not None else [],
             "seuils_modifies": {k: {"valeur_du_plugin": v[0], "valeur_de_la_mission": v[1]} for k, v in R.seuils_modifies().items()},
             "referentiel": R.referentiel(), "empreintes_des_regles": R.empreintes_referentiels(),
             "alerte_edition": R.alerte_edition(annee),
             "decisions_reprises": anom["revues"] if anom else 0}
    ecrire_audit(sortie, a.societe, a.exercice, constats, risques, gl.journaux if gl else None, fiscaux, ctl_f, ech,
                 travail, b1, prof, anom, trace)
    resume_gl = None
    if anom is not None:
        resume_gl = {"regroupement": anom["mode"], "secteur": trace["secteur"], "periode": trace["periode"],
                     "decisions_reprises": anom["revues"],
                     "tests": [{k: t[k] for k in ("ref", "gravite", "titre", "nombre", "montant")} for t in anom["tests"]],
                     "ecritures_a_examiner": len(anom["ecritures"]),
                     "prioritaires": [{k: e[k] for k in ("score", "journal", "piece", "date", "montant", "detail")}
                                      for e in anom["ecritures"][:15] if not e["revue"]],
                     "benford": prof["benford"].get("conclusion")}
    print(json.dumps({"fichier": os.path.abspath(sortie), "constats": constats, "risques": risques,
                      "controles_fiscaux": ctl_f, "risques_fiscaux": len(fiscaux),
                      "journaux": gl.journaux if gl else None, "grand_livre": resume_gl,
                      "tracabilite": {k: trace[k] for k in ("version", "date", "fichiers", "seuils_modifies", "alerte_edition")}},
                     ensure_ascii=False, indent=1, default=str))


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
        if nom == "audit":
            s.add_argument("--secteur", default="", help="profil de data/secteurs.txt (general, immobilier…) ; déduit du grand livre si absent")
            s.add_argument("--seuils", help="fichier de réglages de la mission (mêmes clés que data/seuils.txt)")
            s.add_argument("--revues", help="classeur d'audit précédent dont la colonne « Décision du réviseur » est reprise")
            s.add_argument("--gl-n1", dest="gl_n1", help="grand livre de l'exercice précédent, pour la comparaison")
            s.add_argument("--feuille-gl-n1", dest="feuille_gl_n1")
    s = sp.add_parser("compte"); s.add_argument("numeros", nargs="+"); s.set_defaults(f=cmd_compte)
    a = p.parse_args()
    if a.cmd == "liasse" and not a.sortie:
        raise SystemExit("Indiquez --sortie pour la copie remplie de la liasse.")
    a.f(a)


if __name__ == "__main__":
    main()
