# cgnc-maroc

Plugin Claude pour le plan comptable marocain (CGNC, modèle normal).

| Skill | Rôle |
|---|---|
| `etats-de-synthese` | Bilan, CPC, ESG, Tableau de financement en Excel à partir d'une balance ou d'un grand livre ; remplissage d'une copie de la liasse fiscale |
| `audit-comptable` | Incohérences d'une balance ou d'un grand livre au regard du CGNC ; comptes à risque selon leur nature |
| `plan-comptable` | Explication d'un compte, rattachement des comptes d'entreprise, proposition d'écriture, lecture des états, plans sectoriels (via Houjja) |

## Prérequis

- Python 3.10 ou plus, et `pip install openpyxl`.
- Excel sous Windows pour le remplissage de la liasse (facultatif).
- Le connecteur Houjja pour les citations de textes (facultatif pour les calculs).

## Utilisation directe

```
python scripts/cgnc.py inspecter "balance.xlsx"
python scripts/cgnc.py etats  --balance "balance.xlsx" --gl "grand_livre.xlsx" --balance-n1 "balance_n-1.xlsx" --societe "NOM" --exercice 2023 --sortie "etats.xlsx"
python scripts/cgnc.py audit  --balance "balance.xlsx" --gl "grand_livre.xlsx" --sortie "audit.xlsx"
python scripts/cgnc.py liasse --balance "balance.xlsx" --modele "Liasse.xlsm" --sortie "liasse_remplie.xlsm"
python scripts/cgnc.py compte 3421 61462
```

## Données de référence

- `data/plan_cgnc.txt` : plan de comptes du CGNC (classes 1 à 8), tiré du Code comptable tome 2 et des fiches par compte de Houjja.
- `data/risques_nature.txt` : référentiel des risques par nature de compte. À adapter par le cabinet.

## Limites

Modèle normal seulement ; pas d'ETIC ; les plans sectoriels sont expliqués, pas produits. Les fichiers `.xls` et PDF doivent être convertis en `.xlsx` ou `.csv`.
