"""Grand livre synthétique 2025 avec anomalies plantées, pour les tests de non-régression.

Aucune donnée de client : sociétés, montants et écritures sont inventés. Chaque anomalie plantée porte en
commentaire la référence du test qui doit la relever (A1, B5, E4…).

    python tests/generer.py dossier      -> écrit gl.csv et balance.csv dans le dossier
"""
import csv, random, datetime as dt, sys
from collections import defaultdict


def generer(out, graine=7):
    """Écrit gl.csv et balance.csv dans `out` et rend les lignes (compte, date, journal, pièce, libellé, débit, crédit)."""
    random.seed(graine)
    L = []  # (compte, date, journal, piece, libelle, debit, credit)
    lib = {}
    num = defaultdict(int)
    def piece(j):
        num[j] += 1; return f"{j}{num[j]:05d}"
    def ecr(j, d, libelle, lignes, p=None):
        p = p or piece(j)
        for c, de, cr in lignes:
            L.append((c, d, j, p, libelle, round(de, 2), round(cr, 2)))
        return p
    def amt(m=8000, s=1.0): return round(random.lognormvariate(0, s) * m, 2)
    def jour(m):
        while True:
            d = dt.date(2025, m, random.randint(1, 28))
            if d.weekday() < 5: return d
    clients = {f"3421C{i:03d}": n for i, n in enumerate(["ATLAS DISTRIBUTION", "MAGHREB TRADING", "SOUSS AGRO", "RIF BTP", "NOUR SERVICES",
              "OASIS HOTELS", "DELTA PHARMA", "ZENITH AUTO", "KASBAH TEXTILE", "OCEAN FOODS", "MEDINA IMMO", "SAHARA LOGISTIQUE"], 1)}
    fourn = {f"4411F{i:03d}": n for i, n in enumerate(["ALPHA EQUIPEMENTS", "BETA FOURNITURES", "GAMMA TRANSPORT", "OMEGA PAPIER",
              "SIGMA INFORMATIQUE", "ATLAS DISTRIBUTION SARL", "KAPPA ENERGIE", "LAMBDA EMBALLAGES"], 1)}
    lib.update(clients); lib.update(fourn)
    lib.update({"1111": "Capital social", "1152": "Réserves facultatives", "1140": "Réserve légale", "1481": "Emprunts bancaires",
                "2340": "Matériel de transport", "2332": "Matériel et outillage", "2833": "Amortissements matériel", "3111": "Stock marchandises",
                "3455": "TVA récupérable", "4455": "TVA facturée", "4456": "TVA due", "4432": "Rémunérations dues", "4441": "CNSS",
                "4457": "Etat impôts à payer", "4463": "Compte courant associé", "4465": "Dividendes à payer", "5141": "Banque", "5161": "Caisse",
                "6111": "Achats de marchandises", "6114": "Variation de stocks", "6125": "Achats non stockés", "6131": "Locations",
                "6134": "Primes d'assurance", "6135": "Rémunérations du personnel extérieur", "6136": "Honoraires", "6142": "Transports",
                "6147": "Services bancaires", "6171": "Rémunérations du personnel", "6174": "Charges sociales", "6193": "Dotations amortissements",
                "6311": "Intérêts des emprunts", "7111": "Ventes de marchandises", "7513": "Produits de cession", "7581": "Pénalités reçues",
                "1191": "Résultat"})
    # à-nouveaux
    an = [("1111", 0, 500000), ("1140", 0, 30000), ("1152", 0, 120000), ("1481", 0, 300000), ("2332", 400000, 0), ("2340", 250000, 0),
          ("2833", 0, 180000), ("3111", 150000, 0), ("5141", 300000, 0), ("5161", 20000, 0), ("4465", 0, 0)]
    tot = sum(d - c for _, d, c in an)
    an.append(("4411F002", 0, tot) if tot > 0 else ("3421C001", -tot, 0))
    ecr("AN", dt.date(2025, 1, 1), "A nouveaux", an, "AN00001")
    # activité
    for m in range(1, 13):
        for _ in range(random.randint(14, 20)):                       # ventes
            c = random.choice(list(clients)); ht = amt(12000); d = jour(m)
            ecr("VT", d, f"Facture {clients[c]}", [(c, ht * 1.2, 0), ("7111", 0, ht), ("4455", 0, ht * 0.2)])
            ecr("BQ", d + dt.timedelta(days=random.randint(5, 40)) if m < 12 else d + dt.timedelta(days=2), f"Règlement {clients[c]}", [("5141", ht * 1.2, 0), (c, 0, ht * 1.2)])
        for _ in range(random.randint(9, 13)):                        # achats
            f = random.choice(list(fourn)); ht = amt(7000); d = jour(m); cpt = random.choice(["6111", "6111", "6125", "6142", "6136"])
            ref = f"F{random.randint(10000, 99999)}"
            ecr("AC", d, f"Facture {ref} {fourn[f]}", [(cpt, ht, 0), ("3455", ht * 0.2, 0), (f, 0, ht * 1.2)])
            ecr("BQ", d + dt.timedelta(days=random.randint(10, 50)) if m < 12 else d, f"Paiement {fourn[f]}", [(f, ht * 1.2, 0), ("5141", 0, ht * 1.2)])
        d = dt.date(2025, m, 25) if dt.date(2025, m, 25).weekday() < 5 else dt.date(2025, m, 24)
        brut = 85000 + random.randint(-3000, 3000)
        ecr("PA", d, f"Paie {m:02d}/2025", [("6171", brut, 0), ("6174", brut * 0.21, 0), ("4441", 0, brut * 0.27), ("4457", 0, brut * 0.12),
                                             ("4432", 0, brut * 0.82)])
        ecr("BQ", d, f"Virement salaires {m:02d}", [("4432", brut * 0.82, 0), ("5141", 0, brut * 0.82)])
        ecr("BQ", jour(m), "Loyer bureaux", [("6131", 15000, 0), ("5141", 0, 15000)])
        ecr("BQ", jour(m), "Frais bancaires", [("6147", round(random.uniform(80, 400), 2), 0), ("5141", 0, 0)])
        L[-1] = L[-1][:5] + (0, L[-2][5])
        for _ in range(4):                                             # petites dépenses de caisse
            v = amt(600, 0.6); ecr("CA", jour(m), "Achat fournitures", [("6125", v, 0), ("5161", 0, v)])
        ecr("CA", jour(m), "Alimentation caisse", [("5161", 3000, 0), ("5141", 0, 3000)])
    ecr("BQ", dt.date(2025, 3, 10), "Assurance flotte annuelle", [("6134", 48000, 0), ("5141", 0, 48000)])
    ecr("OD", dt.date(2025, 12, 31), "Dotations aux amortissements", [("6193", 95000, 0), ("2833", 0, 95000)])
    ecr("OD", dt.date(2025, 12, 31), "Variation de stock", [("6114", 150000, 0), ("3111", 0, 150000)])
    ecr("OD", dt.date(2025, 12, 31), "Stock final", [("3111", 170000, 0), ("6114", 0, 170000)])
    # ---------------- anomalies plantées
    ecr("OD", dt.date(2025, 4, 15), "Ecriture incomplete", [("6142", 5000, 0), ("5141", 0, 4500)])                    # A1
    num["VT"] += 6                                                                                                        # A2 trou
    ecr("VT", dt.date(2026, 1, 5), "Facture ATLAS DISTRIBUTION", [("3421C001", 12000, 0), ("7111", 0, 10000), ("4455", 0, 2000)])  # A4
    ecr("OD", dt.date(2025, 6, 8), "Reclassement", [("6136", 7000, 0), ("4411F004", 0, 7000)])                         # A5 dimanche
    ecr("OD", dt.date(2025, 5, 14), "divers", [("6135", 50000, 0), ("5141", 0, 50000)])                                   # A6 + B4
    ecr("OD", dt.date(2025, 7, 9), "Compensation honoraires client", [("6136", 20000, 0), ("7111", 0, 20000)])          # paire charge/produit
    ecr("OD", dt.date(2025, 7, 22), "Vente associé", [("4463", 36000, 0), ("7111", 0, 30000), ("4455", 0, 6000)])        # vente au CCA
    ecr("CA", dt.date(2025, 2, 3), "Augmentation de capital", [("5161", 100000, 0), ("1111", 0, 100000)])                # capital espèces
    ecr("OD", dt.date(2025, 11, 20), "Reprise reserve", [("1152", 40000, 0), ("7581", 0, 40000)])                        # réserve -> produit
    ecr("OD", dt.date(2025, 8, 5), "Financement fournisseur par emprunt", [("1481", 25000, 0), ("4411F005", 0, 25000)])  # comportement
    ecr("OD", dt.date(2025, 9, 18), "Facture MAGHREB TRADING", [("3421C002", 24000, 0), ("7111", 0, 20000), ("4455", 0, 4000)])  # B3
    ecr("AC", dt.date(2025, 10, 6), "Facture F55555 OMEGA PAPIER", [("6125", 9000, 0), ("3455", 1800, 0), ("4411F004", 0, 10800)])  # B5
    ecr("AC", dt.date(2025, 10, 20), "Facture F55555 OMEGA PAPIER", [("6125", 9000, 0), ("3455", 1800, 0), ("4411F004", 0, 10800)])
    ecr("OD", dt.date(2025, 12, 22), "Transport decembre", [("6142", 10000, 0), ("4411F003", 0, 10000)])                # B6
    ecr("OD", dt.date(2025, 12, 30), "Annulation transport", [("4411F003", 10000, 0), ("6142", 0, 10000)])
    for j in (3, 10, 17, 24):                                                                                             # B7
        ecr("CA", dt.date(2025, 9, j), "Achat fournitures", [("6125", 4900, 0), ("5161", 0, 4900)])
    for _ in range(3):                                                                                                    # E4 fractionné
        ecr("CA", dt.date(2025, 11, 12), "Reglement BETA FOURNITURES", [("4411F002", 3000, 0), ("5161", 0, 3000)])
    ecr("BQ", dt.date(2025, 10, 1), "Cession camion", [("5141", 60000, 0), ("7513", 0, 60000)])                          # B8 cession
    ecr("BQ", dt.date(2025, 6, 30), "Paiement dividendes", [("4465", 50000, 0), ("5141", 0, 50000)])                    # B8 dividendes
    ecr("OD", dt.date(2025, 6, 20), "Affectation resultat", [("1152", 50000, 0), ("4465", 0, 50000)])
    ecr("AC", dt.date(2025, 5, 7), "Facture F88888 SIGMA INFORMATIQUE", [("6125", 95000, 0), ("3455", 19000, 0), ("4411F005", 0, 114000)])  # C2
    for k in range(6):                                                                                                    # D1
        c = random.choice(list(clients)); ht = 60000 + k * 1000
        ecr("VT", dt.date(2025, 12, 29), f"Facture {clients[c]}", [(c, ht * 1.2, 0), ("7111", 0, ht), ("4455", 0, ht * 0.2)])
    ecr("OD", dt.date(2025, 12, 30), "Ajustement marge", [("3421C003", 18000, 0), ("7111", 0, 18000)])                  # D2 + B8 TVA
    ecr("VT", dt.date(2025, 1, 9), "Avoir ZENITH AUTO", [("7111", 8000, 0), ("4455", 1600, 0), ("3421C008", 0, 9600)])  # D3
    ecr("BQ", dt.date(2025, 4, 2), "Avance client OCEAN FOODS", [("5141", 30000, 0), ("3421C010", 0, 30000)])         # E2
    lib["4411F009"] = "MU CONSEIL"
    ecr("AC", dt.date(2025, 8, 11), "Facture F70001 MU CONSEIL", [("6136", 40000, 0), ("3455", 8000, 0), ("4411F009", 0, 48000)])  # E3
    ecr("CA", dt.date(2025, 8, 12), "Reglement MU CONSEIL", [("4411F009", 48000, 0), ("5161", 0, 48000)])
    with open(out + "/gl.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, delimiter=";"); w.writerow(["Compte", "Date", "Journal", "Pièce", "Libellé", "Débit", "Crédit"])
        for c, d, j, p, l, de, cr in L:
            w.writerow([c, d.strftime("%d/%m/%Y"), j, p, l, f"{de:.2f}".replace(".", ","), f"{cr:.2f}".replace(".", ",")])
    b = defaultdict(lambda: [0, 0, 0, 0])
    for c, d, j, p, l, de, cr in L:
        x = b[c]
        if j == "AN": x[0] += de; x[1] += cr
        else: x[2] += de; x[3] += cr
    with open(out + "/balance.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["Compte", "Intitulé", "Solde ouverture débit", "Solde ouverture crédit", "Mouvement débit", "Mouvement crédit", "Solde débit", "Solde crédit"])
        for c in sorted(b):
            od, oc, md, mc = b[c]; o = od - oc; s = o + md - mc
            w.writerow([c, lib.get(c, c), f"{max(o, 0):.2f}", f"{max(-o, 0):.2f}", f"{md:.2f}", f"{mc:.2f}", f"{max(s, 0):.2f}", f"{max(-s, 0):.2f}"])
    return L


if __name__ == "__main__":
    print(len(generer(sys.argv[1])), "lignes")
