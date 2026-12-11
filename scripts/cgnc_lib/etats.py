"""États de synthèse du CGNC, modèle normal : Bilan, CPC, ESG, Tableau de financement.

L'affectation se fait par poste (3 premiers chiffres) : tout compte du CGNC, et tout
sous-compte créé par l'entreprise, trouve sa ligne. Un compte dont le poste est inconnu du
modèle normal est classé sur la ligne « autres » de sa rubrique et signalé.
"""
from __future__ import annotations

from collections import defaultdict

from .lecture import Balance, GrandLivre
from .plan import chiffres, exercices_anterieurs

# ------------------------------------------------------------------ structure du bilan
ACTIF = [
    ("ACTIF IMMOBILISÉ", [
        ("IMMOBILISATIONS EN NON-VALEURS (A)", [("211", "Frais préliminaires"),
                                                ("212", "Charges à répartir sur plusieurs exercices"),
                                                ("213", "Primes de remboursement des obligations")]),
        ("IMMOBILISATIONS INCORPORELLES (B)", [("221", "Immobilisation en recherche et développement"),
                                               ("222", "Brevets, marques, droits et valeurs similaires"),
                                               ("223", "Fonds commercial"),
                                               ("228", "Autres immobilisations incorporelles")]),
        ("IMMOBILISATIONS CORPORELLES (C)", [("231", "Terrains"), ("232", "Constructions"),
                                             ("233", "Installations techniques, matériel et outillage"),
                                             ("234", "Matériel de transport"),
                                             ("235", "Mobilier, matériel de bureau et aménagements divers"),
                                             ("238", "Autres immobilisations corporelles"),
                                             ("239", "Immobilisations corporelles en cours")]),
        ("IMMOBILISATIONS FINANCIÈRES (D)", [("241", "Prêts immobilisés"), ("248", "Autres créances financières"),
                                             ("251", "Titres de participation"), ("258", "Autres titres immobilisés")]),
        ("ÉCARTS DE CONVERSION - ACTIF (E)", [("271", "Diminution des créances immobilisées"),
                                              ("272", "Augmentation des dettes de financement")]),
    ]),
    ("ACTIF CIRCULANT", [
        ("STOCKS (F)", [("311", "Marchandises"), ("312", "Matières et fournitures consommables"),
                        ("313", "Produits en cours"), ("314", "Produits intermédiaires et produits résiduels"),
                        ("315", "Produits finis")]),
        ("CRÉANCES DE L'ACTIF CIRCULANT (G)", [("341", "Fournisseurs débiteurs, avances et acomptes"),
                                               ("342", "Clients et comptes rattachés"), ("343", "Personnel"),
                                               ("345", "État"), ("346", "Comptes d'associés"),
                                               ("348", "Autres débiteurs"),
                                               ("349", "Comptes de régularisation - Actif")]),
        ("TITRES ET VALEURS DE PLACEMENT (H)", [("350", "Titres et valeurs de placement")]),
        ("ÉCARTS DE CONVERSION - ACTIF (I) (éléments circulants)", [("370", "Écarts de conversion - Actif (éléments circulants)")]),
    ]),
    ("TRÉSORERIE", [
        ("TRÉSORERIE - ACTIF", [("511", "Chèques et valeurs à encaisser"), ("514", "Banques, T.G. et C.P."),
                                ("516", "Caisses, régies d'avances et accréditifs")]),
    ]),
]
PASSIF = [
    ("FINANCEMENT PERMANENT", [
        ("CAPITAUX PROPRES (A)", [("111", "Capital social ou personnel (1)"),
                                  ("1119", "moins : actionnaires, capital souscrit non appelé"),
                                  ("112", "Primes d'émission, de fusion, d'apport"),
                                  ("113", "Écarts de réévaluation"), ("114", "Réserve légale"),
                                  ("115", "Autres réserves"), ("116", "Report à nouveau (2)"),
                                  ("118", "Résultats nets en instance d'affectation (2)"),
                                  ("119", "Résultat net de l'exercice (2)")]),
        ("CAPITAUX PROPRES ASSIMILÉS (B)", [("131", "Subventions d'investissement"), ("135", "Provisions réglementées")]),
        ("DETTES DE FINANCEMENT (C)", [("141", "Emprunts obligataires"), ("148", "Autres dettes de financement")]),
        ("PROVISIONS DURABLES POUR RISQUES ET CHARGES (D)", [("151", "Provisions pour risques"),
                                                             ("155", "Provisions pour charges")]),
        ("ÉCARTS DE CONVERSION - PASSIF (E)", [("171", "Augmentation des créances immobilisées"),
                                               ("172", "Diminution des dettes de financement")]),
        ("COMPTES DE LIAISON (à solder)", [("160", "Comptes de liaison des établissements et succursales")]),
    ]),
    ("PASSIF CIRCULANT", [
        ("DETTES DU PASSIF CIRCULANT (F)", [("441", "Fournisseurs et comptes rattachés"),
                                            ("442", "Clients créditeurs, avances et acomptes"), ("443", "Personnel"),
                                            ("444", "Organismes sociaux"), ("445", "État"),
                                            ("446", "Comptes d'associés"), ("448", "Autres créanciers"),
                                            ("449", "Comptes de régularisation - Passif")]),
        ("AUTRES PROVISIONS POUR RISQUES ET CHARGES (G)", [("450", "Autres provisions pour risques et charges")]),
        ("ÉCARTS DE CONVERSION - PASSIF (H) (éléments circulants)", [("470", "Écarts de conversion - Passif (éléments circulants)")]),
    ]),
    ("TRÉSORERIE", [
        ("TRÉSORERIE - PASSIF", [("552", "Crédits d'escompte"), ("553", "Crédits de trésorerie"),
                                 ("554", "Banques (soldes créditeurs)")]),
    ]),
]
LIGNES_ACTIF = {k for _, rub in ACTIF for _, ls in rub for k, _ in ls}
LIGNES_PASSIF = {k for _, rub in PASSIF for _, ls in rub for k, _ in ls}
# Ligne par défaut quand le poste n'existe pas dans le modèle normal.
DEFAUT = {"21": "212", "22": "228", "23": "238", "24": "248", "25": "258", "27": "271", "31": "311",
          "34": "348", "35": "350", "37": "370", "51": "514", "11": "115", "13": "135", "14": "148",
          "15": "151", "16": "160", "17": "171", "44": "448", "45": "450", "47": "470", "55": "554"}
# Reclassement d'un compte de tiers ou de banque dont le solde est inversé.
VERS_PASSIF = {"341": "441", "342": "442", "343": "443", "345": "445", "346": "446", "348": "448",
               "349": "449", "514": "554"}
VERS_ACTIF = {"441": "341", "442": "342", "443": "343", "444": "348", "445": "345", "446": "346",
              "448": "348", "449": "349", "554": "514"}

# ------------------------------------------------------------------ structure du CPC
CPC = [
    ("I", "PRODUITS D'EXPLOITATION", "P", [
        ("711", "Ventes de marchandises (en l'état)"), ("712", "Ventes de biens et services produits"),
        ("713", "Variation de stocks de produits (±)"),
        ("714", "Immobilisations produites par l'entreprise pour elle-même"),
        ("716", "Subventions d'exploitation"), ("718", "Autres produits d'exploitation"),
        ("719", "Reprises d'exploitation ; transferts de charges")]),
    ("II", "CHARGES D'EXPLOITATION", "C", [
        ("611", "Achats revendus de marchandises"), ("612", "Achats consommés de matières et fournitures"),
        ("613", "Autres charges externes"), ("616", "Impôts et taxes"), ("617", "Charges de personnel"),
        ("618", "Autres charges d'exploitation"), ("619", "Dotations d'exploitation")]),
    ("IV", "PRODUITS FINANCIERS", "P", [
        ("732", "Produits des titres de participation et autres titres immobilisés"),
        ("733", "Gains de change"), ("738", "Intérêts et autres produits financiers"),
        ("739", "Reprises financières ; transferts de charges")]),
    ("V", "CHARGES FINANCIÈRES", "C", [
        ("631", "Charges d'intérêts"), ("633", "Pertes de change"), ("638", "Autres charges financières"),
        ("639", "Dotations financières")]),
    ("VIII", "PRODUITS NON COURANTS", "P", [
        ("751", "Produits des cessions d'immobilisations"), ("756", "Subventions d'équilibre"),
        ("757", "Reprises sur subventions d'investissement"), ("758", "Autres produits non courants"),
        ("759", "Reprises non courantes ; transferts de charges")]),
    ("IX", "CHARGES NON COURANTES", "C", [
        ("651", "Valeurs nettes d'amortissements des immobilisations cédées"), ("656", "Subventions accordées"),
        ("658", "Autres charges non courantes"),
        ("659", "Dotations non courantes aux amortissements et aux provisions")]),
    ("XII", "IMPÔTS SUR LES RÉSULTATS", "C", [("670", "Impôts sur les résultats")]),
]
LIGNES_CPC = {k for *_, ls in CPC for k, _ in ls}
DEFAUT_CPC = {"61": "618", "63": "638", "65": "658", "67": "670", "71": "718", "73": "738", "75": "758"}


def _ligne_bilan(n: str, net: float) -> tuple[str, str, str]:
    """Retourne (côté 'A'/'P', ligne, colonne 'brut'/'amort'/'montant') pour un compte des classes 1 à 5."""
    r2, p3 = n[:2], n[:3]
    if r2 in ("28", "29", "39", "59"):  # amortissements et provisions : colonne de droite de l'actif
        if r2 == "59":
            return "A", "514", "amort"
        cible = n[0] + (n[2:4] if len(n) >= 4 else "")
        if r2 == "39" and n[:3] == "395":
            cible = "350"
        if cible not in LIGNES_ACTIF:
            cible = {"28": {"1": "212", "2": "228", "3": "238"}, "29": {"2": "228", "3": "238", "4": "248", "5": "258"},
                     "39": {"1": "311", "4": "348", "5": "350"}}[r2].get(n[2:3], DEFAUT.get(n[0] + n[2:3], "238"))
        return "A", cible, "amort"
    if n.startswith("1119"):
        return "P", "1119", "montant"
    if n[0] == "1":
        ligne = p3 if p3 in LIGNES_PASSIF else DEFAUT.get(r2, "115")
        return "P", ligne, "montant"
    if n[0] == "2":
        return "A", (p3 if p3 in LIGNES_ACTIF else DEFAUT.get(r2, "238")), "brut"
    if n[0] == "3":
        ligne = "350" if r2 == "35" else "370" if r2 == "37" else p3 if p3 in LIGNES_ACTIF else DEFAUT.get(r2, "348")
        if net < 0 and ligne in VERS_PASSIF:
            return "P", VERS_PASSIF[ligne], "montant"
        return "A", ligne, "brut"
    if n[0] == "4":
        ligne = "450" if r2 == "45" else "470" if r2 == "47" else p3 if p3 in LIGNES_PASSIF else DEFAUT.get(r2, "448")
        if net > 0 and ligne in VERS_ACTIF:
            return "A", VERS_ACTIF[ligne], "brut"
        return "P", ligne, "montant"
    # classe 5
    if r2 == "55":
        ligne = p3 if p3 in LIGNES_PASSIF else "554"
        if net > 0 and ligne in VERS_ACTIF:
            return "A", VERS_ACTIF[ligne], "brut"
        return "P", ligne, "montant"
    ligne = p3 if p3 in LIGNES_ACTIF else "514"
    if net < 0 and ligne in VERS_PASSIF:
        return "P", VERS_PASSIF[ligne], "montant"
    return "A", ligne, "brut"


def _ligne_cpc(n: str) -> str:
    p3 = "613" if n[:3] == "614" else n[:3]
    return p3 if p3 in LIGNES_CPC else DEFAUT_CPC.get(n[:2], "618" if n[0] == "6" else "718")


def calculer(bal: Balance, ouverture: bool = False) -> dict:
    """Bilan et CPC à partir d'une balance. `ouverture=True` : bilan d'ouverture (soldes de début)."""
    actif = defaultdict(lambda: {"brut": 0.0, "amort": 0.0})
    passif = defaultdict(float)
    cpc = defaultdict(lambda: {"propre": 0.0, "anterieur": 0.0})
    trace, reclass, defauts, hors = [], [], [], []
    for c in bal:
        n = chiffres(c.numero)
        net = c.net_ouv if ouverture else c.net
        if abs(net) < 0.005:
            continue
        cl = n[:1]
        if cl in "12345" and cl:
            cote, ligne, col = _ligne_bilan(n, net)
            poste_naturel = n[:3]
            if cote == "A":
                actif[ligne][col] += net if col == "brut" else -net
            else:
                passif[ligne] += -net
            if (cl in "34" or n[:2] in ("51", "55")) and n[:2] not in ("39", "59") and (
                    (cl in "3" or n[:2] == "51") != (cote == "A")):
                reclass.append((c.numero, c.libelle, net, ligne))
            if n[:2] not in ("28", "29", "39", "59") and not n.startswith("1119") and poste_naturel not in (
                    LIGNES_ACTIF | LIGNES_PASSIF) and n[:2] not in ("35", "37", "45", "47"):
                defauts.append((c.numero, c.libelle, net, ligne))
            trace.append((c.numero, c.libelle, "Bilan actif" if cote == "A" else "Bilan passif", ligne,
                          {"brut": "Brut", "amort": "Amortissements et provisions", "montant": "Montant"}[col],
                          net if col == "brut" else -net))
        elif cl in ("6", "7"):
            if ouverture:
                continue
            ligne = _ligne_cpc(n)
            col = "anterieur" if exercices_anterieurs(n) else "propre"
            cpc[ligne][col] += net if cl == "6" else -net
            if ("613" if n[:3] == "614" else n[:3]) not in LIGNES_CPC:
                defauts.append((c.numero, c.libelle, net, ligne))
            trace.append((c.numero, c.libelle, "CPC", ligne,
                          "Exercices précédents" if col == "anterieur" else "Propres à l'exercice",
                          net if cl == "6" else -net))
        else:
            hors.append((c.numero, c.libelle, net))

    def tot(ligne):
        return round(cpc[ligne]["propre"] + cpc[ligne]["anterieur"], 2)

    s = {}
    for code, _, sens, ls in CPC:
        s[code] = round(sum(tot(k) for k, _ in ls), 2)
    s["CA"] = round(tot("711") + tot("712"), 2)
    s["III"] = round(s["I"] - s["II"], 2)
    s["VI"] = round(s["IV"] - s["V"], 2)
    s["VII"] = round(s["III"] + s["VI"], 2)
    s["X"] = round(s["VIII"] - s["IX"], 2)
    s["XI"] = round(s["VII"] + s["X"], 2)
    s["XIII"] = round(s["XI"] - s["XII"], 2)
    s["XIV"] = round(s["I"] + s["IV"] + s["VIII"], 2)
    s["XV"] = round(s["II"] + s["V"] + s["IX"] + s["XII"], 2)
    resultat_gestion = s["XIII"]
    resultat_119 = round(passif["119"], 2)
    passif["119"] = round(resultat_119 + resultat_gestion, 2)

    def total_actif(bloc):
        return round(sum(actif[k]["brut"] - actif[k]["amort"] for _, ls in bloc for k, _ in ls), 2)

    def total_passif(bloc):
        return round(sum((-passif[k] if k == "1119" else passif[k]) for _, ls in bloc for k, _ in ls), 2)

    # 1119 est porté en déduction du capital : passif["1119"] vaut -solde débiteur.
    masses = {
        "actif_immobilise": total_actif(ACTIF[0][1]), "actif_circulant": total_actif(ACTIF[1][1]),
        "tresorerie_actif": total_actif(ACTIF[2][1]),
        "financement_permanent": round(sum(passif[k] for _, ls in PASSIF[0][1] for k, _ in ls), 2),
        "passif_circulant": round(sum(passif[k] for _, ls in PASSIF[1][1] for k, _ in ls), 2),
        "tresorerie_passif": round(sum(passif[k] for _, ls in PASSIF[2][1] for k, _ in ls), 2),
    }
    masses["total_actif"] = round(masses["actif_immobilise"] + masses["actif_circulant"] + masses["tresorerie_actif"], 2)
    masses["total_passif"] = round(masses["financement_permanent"] + masses["passif_circulant"] + masses["tresorerie_passif"], 2)
    masses["capitaux_propres"] = round(sum(passif[k] for k, _ in PASSIF[0][1][0][1]), 2)
    return {"actif": {k: dict(v) for k, v in actif.items()}, "passif": dict(passif),
            "cpc": {k: dict(v) for k, v in cpc.items()}, "soldes": s, "masses": masses,
            "resultat_gestion": resultat_gestion, "resultat_119": resultat_119,
            "trace": trace, "reclassements": reclass, "defauts": defauts, "hors_bilan": hors}


def cpc_total(e: dict, ligne: str) -> float:
    v = e["cpc"].get(ligne, {})
    return round(v.get("propre", 0.0) + v.get("anterieur", 0.0), 2)


# ------------------------------------------------------------------ ESG
# Dotations et reprises « durables » (hors actif circulant, passif circulant et trésorerie).
DUR_OUI = {"dot_exp": ("6191", "6192", "6193", "6194", "61955", "61981"),
           "dot_fin": ("6391", "6392"),
           "dot_nc": ("6591", "6594", "65955", "65962"),
           "rep_exp": ("7191", "7192", "7193", "7194", "71981"),
           "rep_fin": ("7391", "7392"),
           "rep_nc": ("7591", "7594", "75955", "75962", "757")}
DUR_NON = ("61957", "6196", "6394", "6396", "65957", "65963", "7196", "7197", "7394", "7396", "7397",
           "75957", "75963", "7597")
DUR_DOUTE = {"dot_exp": ("6195", "6198"), "dot_fin": ("6393", "6398"), "dot_nc": ("6595", "6596", "6598"),
             "rep_exp": ("7195", "7198"), "rep_fin": ("7393", "7398"), "rep_nc": ("7595", "7596", "7598")}


def _part_durable(compte: str, gl: GrandLivre | None) -> float | None:
    """Part des mouvements d'un compte de dotation/reprise dont la contrepartie est durable."""
    if gl is None:
        return None
    dur = circ = 0.0
    ecr = gl.ecritures()
    for l in gl.lignes:
        if l.compte != compte or l.journal in gl.a_nouveaux():
            continue
        cps = [l.contrepartie] if l.contrepartie else [x.compte for x in ecr[(l.journal, l.piece, l.date)]
                                                      if x.compte != compte]
        m = l.debit + l.credit
        for cp in cps[:1] or [""]:
            p = chiffres(cp)[:2]
            if p in ("13", "15", "28", "29"):
                dur += m
            elif p in ("39", "45", "59"):
                circ += m
    return dur / (dur + circ) if dur + circ else None


def esg(bal: Balance, e: dict, gl: GrandLivre | None = None) -> dict:
    t = lambda k: cpc_total(e, k)
    r = {"ventes_march": t("711"), "achats_revendus": t("611")}
    r["marge_brute"] = round(r["ventes_march"] - r["achats_revendus"], 2)
    r["ventes_bs"], r["var_stocks"], r["immo_produites"] = t("712"), t("713"), t("714")
    r["production"] = round(r["ventes_bs"] + r["var_stocks"] + r["immo_produites"], 2)
    r["achats_consommes"], r["autres_ch_ext"] = t("612"), t("613")
    r["consommation"] = round(r["achats_consommes"] + r["autres_ch_ext"], 2)
    r["valeur_ajoutee"] = round(r["marge_brute"] + r["production"] - r["consommation"], 2)
    r["subv_exp"], r["impots_taxes"], r["personnel"] = t("716"), t("616"), t("617")
    r["ebe"] = round(r["valeur_ajoutee"] + r["subv_exp"] - r["impots_taxes"] - r["personnel"], 2)
    r["autres_prod"], r["autres_ch"], r["reprises_exp"], r["dotations_exp"] = t("718"), t("618"), t("719"), t("619")
    r["res_exploitation"] = round(r["ebe"] + r["autres_prod"] - r["autres_ch"] + r["reprises_exp"] - r["dotations_exp"], 2)
    s = e["soldes"]
    r.update(res_financier=s["VI"], res_courant=s["VII"], res_non_courant=s["X"], impots=s["XII"], res_net=s["XIII"])
    # Capacité d'autofinancement
    caf = {k: 0.0 for k in DUR_OUI}
    notes = []
    for c in bal:
        n = chiffres(c.numero)
        if n[:1] not in ("6", "7") or abs(c.net) < 0.005:
            continue
        montant = c.net if n[0] == "6" else -c.net
        if n.startswith(DUR_NON):
            continue
        for cle in DUR_OUI:
            if n.startswith(DUR_OUI[cle]):
                caf[cle] += montant
                break
            if n.startswith(DUR_DOUTE[cle]):
                part = _part_durable(c.numero, gl)
                if part is None:
                    # sans grand livre : si une seule famille de provisions a bougé, elle tranche
                    mv = lambda pref: sum(x.md + x.mc for x in bal if chiffres(x.numero).startswith(pref))
                    dur, circ = mv(("13", "15", "29")), mv(("39", "45", "59"))
                    part = 0.0 if (circ and not dur) else 1.0 if (dur and not circ) else None
                if part is None:
                    part = 1.0
                    notes.append(f"{c.numero} {c.libelle} : caractère durable ou circulant non déterminable, "
                                 "retenu comme durable dans la CAF.")
                caf[cle] += montant * part
                break
    caf = {k: round(v, 2) for k, v in caf.items()}
    r["caf_detail"] = caf
    r["pc_immo"], r["vna_immo"] = t("751"), t("651")
    r["caf"] = round(r["res_net"] + caf["dot_exp"] + caf["dot_fin"] + caf["dot_nc"] - caf["rep_exp"] - caf["rep_fin"]
                     - caf["rep_nc"] - r["pc_immo"] + r["vna_immo"], 2)
    r["distributions"] = round(sum(c.mc for c in bal if chiffres(c.numero).startswith("4465")), 2)
    r["autofinancement"] = round(r["caf"] - r["distributions"], 2)
    r["notes"] = notes
    return r


# ------------------------------------------------------------------ Tableau de financement
def _flux(bal: Balance, gl: GrandLivre | None, prefixes, sens: str, exclure_cp=()) -> float:
    """Somme des mouvements débit ('D') ou crédit ('C') de l'exercice sur des comptes.

    Avec un grand livre, les écritures dont la contrepartie est dans `exclure_cp` sont écartées
    (virements internes de poste à poste, écarts de conversion, incorporations de réserves)."""
    prefixes = tuple(prefixes)
    if gl is None:
        return round(sum((c.md if sens == "D" else c.mc) for c in bal if chiffres(c.numero).startswith(prefixes)), 2)
    an, ecr, total = gl.a_nouveaux(), gl.ecritures(), 0.0
    for l in gl.lignes:
        if l.journal in an or not chiffres(l.compte).startswith(prefixes):
            continue
        m = l.debit if sens == "D" else l.credit
        if not m:
            continue
        if exclure_cp:
            cps = [l.contrepartie] if l.contrepartie else [
                x.compte for x in ecr[(l.journal, l.piece, l.date)]
                if x is not l and ((x.credit if sens == "D" else x.debit) > 0)]
            if cps and all(chiffres(cp).startswith(tuple(exclure_cp)) for cp in cps):
                continue
        total += m
    return round(total, 2)


def tableau_financement(bal: Balance, e: dict, e_prec: dict, es: dict, gl: GrandLivre | None = None) -> dict:
    m, p = e["masses"], e_prec["masses"]
    synth = []
    for lib, cle in (("Financement permanent", "financement_permanent"), ("Moins actif immobilisé", "actif_immobilise")):
        synth.append((lib, m[cle], p[cle]))
    frf = (m["financement_permanent"] - m["actif_immobilise"], p["financement_permanent"] - p["actif_immobilise"])
    bfg = (m["actif_circulant"] - m["passif_circulant"], p["actif_circulant"] - p["passif_circulant"])
    tn = (m["tresorerie_actif"] - m["tresorerie_passif"], p["tresorerie_actif"] - p["tresorerie_passif"])
    interne = ("21", "22", "23", "24", "25", "17", "27")
    f = lambda pref, sens, excl=(): _flux(bal, gl, pref, sens, excl)
    r = {
        "autofinancement": es["autofinancement"], "caf": es["caf"], "distributions": es["distributions"],
        "cess_incorp": cpc_total_pref(bal, "7512"), "cess_corp": cpc_total_pref(bal, ("7513", "7518")),
        "cess_fin": cpc_total_pref(bal, "7514"),
        "recup_creances": f(("24",), "C", ("24", "17", "27", "29", "6")),
        "aug_capital": max(0.0, round(f(("111", "112"), "C", ("11",)) - f(("1119",), "D", ("11",)), 2)),
        "subv_invest": f(("1311",), "C"),
        "aug_dettes": round(f(("14",), "C", ("14", "17", "27")) - f(("213",), "D"), 2),
        "acq_incorp": f(("22",), "D", interne), "acq_corp": f(("23",), "D", interne),
        "acq_fin": f(("25",), "D", interne), "aug_creances": f(("24",), "D", ("24", "17", "27")),
        "remb_capitaux": f(("1111", "1112", "1117"), "D", ("11",)),
        "remb_dettes": f(("14",), "D", ("14", "17", "27")),
        "non_valeurs": f(("211", "212"), "D", ("21",)),
    }
    if gl is None:
        # sans grand livre, capital : variation nette seulement
        var = round((e["passif"].get("111", 0) + e["passif"].get("1119", 0) + e["passif"].get("112", 0))
                    - (e_prec["passif"].get("111", 0) + e_prec["passif"].get("1119", 0) + e_prec["passif"].get("112", 0)), 2)
        r["aug_capital"], r["remb_capitaux"] = max(0.0, var), max(0.0, -var)
    r["cessions"] = round(r["cess_incorp"] + r["cess_corp"] + r["cess_fin"] + r["recup_creances"], 2)
    r["aug_cp"] = round(r["aug_capital"] + r["subv_invest"], 2)
    r["ressources_stables"] = round(r["autofinancement"] + r["cessions"] + r["aug_cp"] + r["aug_dettes"], 2)
    r["acquisitions"] = round(r["acq_incorp"] + r["acq_corp"] + r["acq_fin"] + r["aug_creances"], 2)
    r["emplois_stables"] = round(r["acquisitions"] + r["remb_capitaux"] + r["remb_dettes"] + r["non_valeurs"], 2)
    r["var_frf_flux"] = round(r["ressources_stables"] - r["emplois_stables"], 2)
    r["var_frf_bilan"] = round(frf[0] - frf[1], 2)
    r["var_bfg"] = round(bfg[0] - bfg[1], 2)
    r["var_tresorerie"] = round(tn[0] - tn[1], 2)
    r["ecart"] = round(r["var_frf_flux"] - r["var_frf_bilan"], 2)
    r["synthese"] = synth + [("FONDS DE ROULEMENT FONCTIONNEL (A)", round(frf[0], 2), round(frf[1], 2)),
                             ("Actif circulant", m["actif_circulant"], p["actif_circulant"]),
                             ("Moins passif circulant", m["passif_circulant"], p["passif_circulant"]),
                             ("BESOIN DE FINANCEMENT GLOBAL (B)", round(bfg[0], 2), round(bfg[1], 2)),
                             ("TRÉSORERIE NETTE (A - B)", round(tn[0], 2), round(tn[1], 2))]
    r["source"] = "grand livre (écritures)" if gl else "mouvements de la balance"
    return r


def cpc_total_pref(bal: Balance, prefixes) -> float:
    if isinstance(prefixes, str):
        prefixes = (prefixes,)
    return round(sum(-c.net for c in bal if chiffres(c.numero).startswith(tuple(prefixes))), 2)
