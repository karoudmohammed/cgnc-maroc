# cgnc-maroc

Plugin Claude pour le plan comptable marocain (CGNC, modèle normal).

| Skill | Rôle |
|---|---|
| `etats-de-synthese` | Bilan, CPC, ESG, Tableau de financement et revue analytique N / N-1 en Excel à partir d'une balance ou d'un grand livre ; remplissage d'une copie de la liasse fiscale |
| `audit-comptable` | Incohérences d'une balance ou d'un grand livre au regard du CGNC ; comptes à risque selon leur nature et lien de leur solde avec N-1 ; risques fiscaux par compte, contrôles fiscaux et échéancier selon le CGI 2026 |
| `plan-comptable` | Explication d'un compte, rattachement des comptes d'entreprise, proposition d'écriture, lecture des états, plans sectoriels (via Houjja) |

## Installation

Dans Claude Code (accès en lecture au dépôt privé requis) :

```
/plugin install cgnc-maroc --marketplace karoudmohammed/cgnc-maroc
```

Sur une version plus ancienne de Claude Code :

```
/plugin marketplace add karoudmohammed/cgnc-maroc
/plugin install cgnc-maroc@cgnc-maroc
```

Mise à jour : `/plugin update cgnc-maroc`.

## Prérequis

- Python 3.10 ou plus, et `pip install openpyxl`.
- Excel sous Windows pour le remplissage de la liasse (facultatif).
- Le connecteur Houjja pour les citations de textes (facultatif pour les calculs).

## Utilisation directe

```
python scripts/cgnc.py inspecter "balance.xlsx"
python scripts/cgnc.py etats  --balance "balance.xlsx" --gl "grand_livre.xlsx" --balance-n1 "balance_n-1.xlsx" --societe "NOM" --exercice 2023 --sortie "etats.xlsx"
python scripts/cgnc.py audit  --balance "balance.xlsx" --gl "grand_livre.xlsx" --balance-n1 "balance_n-1.xlsx" --sortie "audit.xlsx"
python scripts/cgnc.py liasse --balance "balance.xlsx" --modele "Liasse.xlsm" --sortie "liasse_remplie.xlsm"
python scripts/cgnc.py compte 3421 61462
```

## Données de référence

- `data/plan_cgnc.txt` : plan de comptes du CGNC (classes 1 à 8), tiré du Code comptable tome 2 et des fiches par compte de Houjja.
- `data/risques_nature.txt` : référentiel des risques par nature de compte. À adapter par le cabinet.
- `data/fiscalite_cgi.txt` : lien entre les comptes du CGNC et le Code général des impôts, édition 2026 (risque fiscal, déclarations et versements, articles), établi à partir du CGI 2026 de Houjja.

## Limites

Modèle normal seulement ; pas d'ETIC ; les plans sectoriels sont expliqués, pas produits. Les fichiers `.xls` et PDF doivent être convertis en `.xlsx` ou `.csv`.
