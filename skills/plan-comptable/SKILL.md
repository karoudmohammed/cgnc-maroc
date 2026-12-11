---
name: plan-comptable
description: Interprète le plan comptable marocain. Explique le rôle et le fonctionnement d'un compte du CGNC, rattache les comptes propres à une entreprise au bon poste, propose l'écriture d'une opération, commente des états de synthèse (soldes de gestion, ratios) et répond sur les plans comptables sectoriels (immobilier, coopératives, associations, micro-crédit, mutuelles, caisses de retraite, OPCVM, OPCC, ORMVA, partis politiques, clubs de football, Bank Al-Maghrib, agricole). À utiliser pour toute question sur un numéro de compte, une imputation, une écriture ou la lecture d'états marocains.
---

# Plan comptable marocain : interprétation

**Règle du cabinet : triple contrôle.** Avant de conclure sur un compte, un risque ou une écriture, examine-le sous les trois angles comptable, juridique et fiscal, en suivant `${CLAUDE_PLUGIN_ROOT}/TRIPLE_CONTROLE.md`. Si la loi interdit l'opération, le risque juridique prime sur le traitement fiscal.

Sources, dans cet ordre :

**Avant le premier appel au script dans la conversation**, lis et applique `${CLAUDE_PLUGIN_ROOT}/PREREQUIS.md` : il vérifie Python et `openpyxl` sur le poste et installe ce qui manque.


1. **Le plan structuré du plugin** pour la codification : `python "${CLAUDE_PLUGIN_ROOT}/scripts/cgnc.py" compte 3421 61462 ...` renvoie le compte CGNC de rattachement, sa hiérarchie (classe, rubrique, poste, compte), son sens normal, sa ligne dans le Bilan ou le CPC et son risque par nature. Le plan complet est dans `${CLAUDE_PLUGIN_ROOT}/data/plan_cgnc.txt`.
2. **Houjja** pour le fond, sur les trois angles : comptable (fonctionnement du compte, règles d'évaluation, avis du CNC, plans sectoriels), juridique (lois sur les sociétés, code de commerce, droit social) et fiscal (CGI de la dernière édition). Cherche avec `search_library` ; les fiches « fonctionnement des comptes » sont classées par numéro de compte. Réponds à partir des passages trouvés et cite-les (document, page, lien). Ne donne pas de mémoire un seuil, un taux, un délai ou un article. Si Houjja ne couvre pas la question, ou n'est pas connecté, dis-le.

## Expliquer un compte

Lance `compte`, puis cherche sa fiche dans Houjja. Donne : ce que le compte enregistre, ce qui le débite et le crédite, son sens normal, sa place dans les états, les comptes voisins avec lesquels on le confond, le risque attaché à sa nature.

## Rattacher les comptes d'une entreprise

Les entreprises allongent les numéros et créent des sous-comptes. La règle : le plus long préfixe connu du CGNC donne le compte ; les trois premiers chiffres donnent le poste, donc la ligne des états. Si `existe_dans_le_cgnc` est faux, le compte est une création de l'entreprise ou vient d'un plan sectoriel : compare son intitulé au poste de rattachement et dis si l'imputation est cohérente. Quand l'intitulé contredit le numéro (par exemple une dette logée en classe 3), signale-le et propose le compte correct.

## Proposer une écriture

Demande ce qui manque pour trancher (assujettissement à la TVA, immobilisation ou charge, exercice de rattachement, devise, partie liée). Présente l'écriture en tableau : compte, intitulé CGNC, débit, crédit, puis une ligne de justification avec la référence Houjja. Vérifie chaque numéro avec `compte` avant de l'écrire. Quand deux traitements sont défendables, donne les deux et ce qui les départage.

## Commenter des états de synthèse

À partir du classeur produit par la skill `etats-de-synthese` : formation du résultat par les soldes de gestion, structure financière (fonds de roulement fonctionnel, besoin de financement global, trésorerie nette), capacité d'autofinancement, évolution par rapport à N-1. Calcule les ratios à partir des chiffres du classeur en montrant la formule. Distingue ce que les chiffres établissent de ce qui est une hypothèse.

## Plans sectoriels

Les états du plugin sont établis selon le CGNC seulement. Pour un plan sectoriel, réponds aux questions de compréhension à partir de Houjja (dossier « Plans Comptables » et avis du CNC) : comptes propres au secteur, différences avec le CGNC, états exigés. Le plan des assurances et celui des établissements de crédit ne figurent pas dans la bibliothèque à ce jour : dis-le si la question les concerne.
