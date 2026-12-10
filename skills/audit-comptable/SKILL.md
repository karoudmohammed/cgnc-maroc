---
name: audit-comptable
description: Audite une balance générale ou un grand livre marocain au regard du CGNC, relève les incohérences (équilibre, sens des soldes, comptes hors plan, concordances, caisse créditrice, doublons) et signale les comptes à risque selon leur nature, quel que soit leur montant. À utiliser quand l'utilisateur demande de contrôler, auditer, revoir ou fiabiliser une balance ou un grand livre.
---

# Audit de cohérence CGNC

Script : `python "${CLAUDE_PLUGIN_ROOT}/scripts/cgnc.py"`.

## Déroulement

1. Inspecte le ou les fichiers comme dans la skill `etats-de-synthese` (`inspecter`, puis `--colonnes`, `--journal-an` si la lecture est fausse). Le rôle des journaux vient de leur contenu : montre le tableau des rôles déduits à l'utilisateur s'il y a un doute.
2. Lance :
   `python cgnc.py audit --balance "BAL.xlsx" --gl "GL.xlsx" --societe "NOM" --exercice 2023 --sortie "NOM_2023_audit.xlsx"`
   Balance seule, grand livre seul, ou les deux (la concordance des deux est alors contrôlée). Le grand livre ouvre des contrôles en plus : équilibre des journaux et des écritures, caisse créditrice en cours d'exercice, lignes en double, comptes de gestion mouvementés en sens inverse, lettrage.
3. Lis le JSON renvoyé (`constats`, `risques`, `journaux`) et restitue.

## Restitution

- Commence par les **anomalies**, puis les points d'**attention**, puis les **informations**. Pour chaque constat : ce qui est relevé, les comptes, ce que l'utilisateur doit obtenir ou corriger.
- Puis les **risques par nature**, du niveau élevé au niveau faible. La matérialité est appréciée par la nature du compte, pas par son montant : ne retire jamais un compte de la liste parce que son solde est faible.
- Chaque constat et chaque risque porte un champ `houjja` : c'est la recherche à lancer dans la bibliothèque Houjja (`search_library`) pour citer le texte applicable. Avant d'affirmer une règle (seuil, taux, délai, condition de déductibilité, article de loi), cherche-la dans Houjja et cite le passage ; ne la donne pas de mémoire. Si Houjja ne couvre pas le point ou n'est pas connecté, dis-le.
- Ne conclus pas à une erreur là où le script signale seulement un point à vérifier : un solde inversé ou une ligne en double appelle une pièce justificative, pas un verdict.
- Si le grand livre est fourni, appuie les constats importants sur les écritures elles-mêmes (date, journal, pièce, libellé, contrepartie) en les relisant dans le fichier.

## Référentiel des risques

`${CLAUDE_PLUGIN_ROOT}/data/risques_nature.txt` : une ligne par famille de comptes (préfixes, niveau, risque, diligence, recherche Houjja). C'est le référentiel du cabinet : si l'utilisateur veut ajouter, retirer ou reclasser un risque, modifie ce fichier. S'y ajoutent deux règles codées : tout compte « exercices antérieurs » est à risque élevé, et tout compte de tiers dont l'intitulé évoque une partie liée (groupe, siège, associé) aussi.

## Limites à dire clairement

L'audit porte sur la cohérence comptable et la nature des comptes. Il ne remplace ni l'examen des pièces, ni les confirmations de tiers, ni l'inventaire physique. Les contrôles reposent sur les seuls fichiers fournis.
