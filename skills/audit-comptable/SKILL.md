---
name: audit-comptable
description: Audite une balance générale ou un grand livre marocain sous trois angles, comptable (CGNC), juridique (droit des sociétés, code de commerce) et fiscal (Code général des impôts 2026), relève les incohérences (équilibre, sens des soldes, comptes hors plan, concordances, continuité avec N-1, caisse créditrice, doublons), analyse le grand livre (statistiques, contreparties hors fonctionnement CGNC, paires de comptes suspectes, loi de Benford, montants extrêmes, séparation des exercices, tiers, écritures à examiner par priorité), signale les comptes à risque selon leur nature quel que soit leur montant, indique si chaque solde vient de l'exercice précédent, et donne pour chaque compte les risques fiscaux et juridiques et les déclarations ou formalités liées. À utiliser quand l'utilisateur demande de contrôler, auditer, revoir ou fiabiliser une balance ou un grand livre, ou d'en apprécier les risques fiscaux ou juridiques.
---

# Audit de cohérence CGNC

Script : `python "${CLAUDE_PLUGIN_ROOT}/scripts/cgnc.py"`.

**Avant le premier calcul de la conversation**, lis et applique `${CLAUDE_PLUGIN_ROOT}/PREREQUIS.md` : il vérifie Python et `openpyxl` sur le poste et installe ce qui manque.

**Règle du cabinet : triple contrôle.** Avant de conclure sur un compte, un risque ou une écriture, examine-le sous les trois angles comptable, juridique et fiscal, en suivant `${CLAUDE_PLUGIN_ROOT}/TRIPLE_CONTROLE.md`. Si la loi interdit l'opération, le risque juridique prime sur le traitement fiscal.

## Déroulement

1. Inspecte le ou les fichiers comme dans la skill `etats-de-synthese` (`inspecter`, puis `--colonnes`, `--journal-an` si la lecture est fausse). Le rôle des journaux vient de leur contenu : montre le tableau des rôles déduits à l'utilisateur s'il y a un doute.
2. Lance :
   `python cgnc.py audit --balance "BAL.xlsx" --gl "GL.xlsx" --balance-n1 "BAL_N-1.xlsx" --societe "NOM" --exercice 2023 --sortie "NOM_2023_audit.xlsx"`
   Balance seule, grand livre seul, ou les deux (la concordance des deux est alors contrôlée). Demande la balance N-1 : elle permet de contrôler que l'ouverture reprend la clôture N-1 (C24), d'afficher le solde N-1 de chaque compte et de contrôler les acomptes d'impôt. Le grand livre ouvre des contrôles en plus : équilibre des journaux et des écritures, caisse créditrice en cours d'exercice, lignes en double, comptes de gestion mouvementés en sens inverse, lettrage.
3. Lis le JSON renvoyé (`constats`, `risques`, `controles_fiscaux`, `journaux`, `grand_livre`) et restitue.

## Restitution

- Commence par les **anomalies**, puis les points d'**attention**, puis les **informations**. Pour chaque constat : ce qui est relevé, les comptes, ce que l'utilisateur doit obtenir ou corriger.
- Puis les **risques par nature**, du niveau élevé au niveau faible. La matérialité est appréciée par la nature du compte, pas par son montant : ne retire jamais un compte de la liste parce que son solde est faible.
- Chaque constat et chaque risque porte un champ `houjja` : c'est la recherche à lancer dans la bibliothèque Houjja (`search_library`) pour citer le texte applicable. Avant d'affirmer une règle (seuil, taux, délai, condition de déductibilité, article de loi), cherche-la dans Houjja et cite le passage ; ne la donne pas de mémoire. Si Houjja ne couvre pas le point ou n'est pas connecté, dis-le.
- Ne conclus pas à une erreur là où le script signale seulement un point à vérifier : un solde inversé ou une ligne en double appelle une pièce justificative, pas un verdict.
- Si le grand livre est fourni, appuie les constats importants sur les écritures elles-mêmes (date, journal, pièce, libellé, contrepartie) en les relisant dans le fichier.

## Statistiques et anomalies du grand livre

Avec un grand livre, les constats des tests rejoignent « Points à traiter » (colonne Réf. : A, B, C, D, E, F) et le classeur gagne « Écritures à examiner », « Écritures inhabituelles » (chaque contrôle et tous ses cas), « Statistiques des montants » (répartition, plus gros montants, montants par compte, montants extrêmes, Benford), les feuilles par cycle, « Profil du grand livre » et « Benford ». Le JSON les résume dans `grand_livre` (`tests`, `prioritaires`, `benford`, `regroupement`).

- Si l'utilisateur travaille dans un dossier de mission (sous-dossiers « 1 Balance », « 2 Grand livre »…), suis plutôt la skill `dossier-de-revue` (`cgnc.py dossier lancer`).
- Revue par cycle (avec le grand livre) : `--releve FICHIER` (répétable, un relevé par compte ; `--compte-banque` si plusieurs comptes 514), `--declarations-tva FICHIER` (colonnes Période, Chiffre d'affaires HT, TVA facturée, TVA déductible, TVA due, Crédit, Versement), `--note note.docx` (note de synthèse Word), `--demandes demande.xlsx` (liste à envoyer au client), `--suivi ancien_classeur.xlsx` (reprend réponses, statuts et décisions). Le JSON résume les points par cycle (`points`), les pièces, les écritures proposées et `limites` (ce qui n'a pas pu être couvert) : dis à l'utilisateur quel document lèverait chaque limite.
- Le classeur s'ouvre sur « Synthèse » puis « Points à traiter » (liste unique de tous les constats, avec colonnes Réponse et Statut). Renvoie l'utilisateur à ces deux feuilles plutôt que de recopier les listes.
- Pour comparer plusieurs exercices : `cgnc.py tendance --balance B1 --balance B2 [...] --exercices 2023,2024` ; les `tendances` du JSON (hausse ou baisse continue de plus de 20 %) sont des questions à poser, pas des conclusions.
- Options de l'audit du grand livre : `--secteur` (profil de `data/secteurs.txt` ; sans l'option, le secteur est déduit et le JSON dit lequel : fais-le confirmer, il change les contreparties jugées normales) ; `--gl-n1` (grand livre de l'exercice précédent : ajoute les tests F de comparaison) ; `--seuils fichier` (réglages de la mission, mêmes clés que `data/seuils.txt`) ; `--revues ancien_audit.xlsx` (reprend la colonne « Décision du réviseur » : les écritures déjà revues passent en fin de liste et sortent des prioritaires).
- Propose à l'utilisateur de noter ses conclusions dans la colonne « Décision du réviseur » et de garder le classeur pour l'audit suivant.
- La feuille « Traçabilité » et la clé `tracabilite` du JSON donnent la version, l'empreinte des fichiers lus et les seuils modifiés. Si `alerte_edition` n'est pas vide, dis-le en premier : les règles fiscales datent d'une édition antérieure à l'exercice, vérifie dans Houjja les lois de finances suivantes avant de conclure.
- Fêtes religieuses (A5) : dates lunaires exactes à un jour près ; ne conclus rien d'une écriture datée ce jour-là sans la pièce.
- Confidentialité : ne recopie dans la conversation que les écritures utiles à la réponse ; ne publie jamais un classeur d'audit ni un grand livre client.
- Lecture : un export sans ligne d'en-tête est reconnu d'après le contenu des colonnes (la note du JSON dit quelles colonnes ont été retenues : faites-la confirmer). Une pièce scindée en deux numéros consécutifs le même jour est réunie ; un journal de trésorerie à contrepartie centralisée (une ligne par pièce, la banque ou la caisse passée en totaux) est reconnu et sa contrepartie est prise en compte. `regroupement` le signale.
- Un grand livre imprimé par blocs (Sage « Grand-livre des comptes » : le compte en ligne-titre, ses écritures dessous, des lignes « Total compte ») est lu tel quel. L'exercice décalé (du 1er juillet au 30 juin, par exemple) est reconnu d'après les mois mouvementés : les tests de clôture portent sur les vrais derniers jours de l'exercice.
- Usages reconnus et non signalés : numérotation des pièces recommencée chaque mois (A3 en information), journaux mouvementés tous les jours y compris le dimanche (écartés de A5), frais prélevés sur un encaissement client, abonnements et ventes au détail répétés à l'identique.
- Un grand livre partiel (grand livre des tiers, sélection de comptes : classes absentes ou écart débit - crédit de plus de 1 %) est signalé par A0 ; les tests qui lisent une écriture entière n'y sont pas faits.
- Les régularisations de moins de 10 DH restent listées mais en fin de classement, sauf si elles déséquilibrent l'écriture.

- Les tests sont groupés : **A** intégrité (équilibre, numérotation, dates, libellés) ; **B** écritures inhabituelles (paires suspectes, contreparties hors fonctionnement CGNC, journal inadapté, montants ronds, doublons, extournes autour de la clôture, montants juste sous un seuil légal, cohérence des cycles) ; **C** statistiques (Benford, montants extrêmes, mois hors tendance) ; **D** séparation des exercices ; **E** tiers (client et fournisseur à la fois, soldes inversés, fournisseurs occasionnels, espèces au-delà de 5 000 DH par jour et par fournisseur).
- Restitue d'abord les **écritures prioritaires** (score de 5 et plus) : pour chacune, ce qui est inhabituel, la pièce à demander et les trois angles (comptable, fiscal, juridique) que porte le test.
- Le score tient à la gravité et à la **nature** des comptes touchés ; le montant ne sert qu'à départager. Ne filtre jamais une écriture parce que son montant est faible.
- Un test statistique (Benford, montant extrême, mois hors tendance) **ne prouve rien** : présente-le comme un endroit où regarder. Le test de Benford n'a de sens qu'à partir de quelques centaines de montants et pour des montants « naturels » (pas des loyers ou des salaires fixes).
- Si `regroupement` indique qu'il n'y a pas de numéro de pièce, les écritures sont reconstituées par journal, date et libellé : dis que les tests par écriture sont moins fiables.
- Le comportement normal de chaque compte (contreparties attendues au débit et au crédit) est dans `${CLAUDE_PLUGIN_ROOT}/data/comportement_comptes.txt`, avec sa source (CGNC, fiche du compte, ou usage à confirmer). Les paires suspectes et leurs trois angles sont dans `${CLAUDE_PLUGIN_ROOT}/data/paires_suspectes.txt`. Ce sont des référentiels du cabinet : modifie-les si l'utilisateur le demande. Une règle marquée « usage » doit être confirmée dans Houjja avant d'être présentée comme une règle du CGNC.

- Pour chaque risque par nature, le champ `lien_n1` dit si le solde vient de l'exercice précédent (`part_n1` en donne le montant estimé, en supposant que les mouvements qui réduisent le solde apurent d'abord l'ouverture). Signale en priorité les soldes anciens non apurés sur les comptes d'attente, de tiers et de TVA.
- Puis les **contrôles fiscaux** (cotisation minimale, impôt sur les sociétés, contribution sociale de solidarité, acomptes, dons, TVA, espèces) : ce sont des ordres de grandeur, pas une liasse fiscale ; dis-le.
- La feuille « Risques fiscaux et juridiques » liste les seuls comptes qui portent un risque fiscal, avec ce que le compte a enregistré, les déclarations liées et les articles du CGI 2026. Avant de citer un article à l'utilisateur, relis-le dans Houjja (document « CGI-2026.pdf ») : le référentiel résume, le texte fait foi.

## Référentiel des risques

`${CLAUDE_PLUGIN_ROOT}/data/risques_nature.txt` : une ligne par famille de comptes (préfixes, niveau, risque, diligence, recherche Houjja). C'est le référentiel du cabinet : si l'utilisateur veut ajouter, retirer ou reclasser un risque, modifie ce fichier. S'y ajoutent deux règles codées : tout compte « exercices antérieurs » est à risque élevé, et tout compte de tiers dont l'intitulé évoque une partie liée (groupe, siège, associé) aussi.

`${CLAUDE_PLUGIN_ROOT}/data/fiscalite_cgi.txt` : lien entre les comptes du CGNC et le CGI 2026 (préfixes, impôt, condition, fait comptable, risque fiscal, déclarations et versements, articles). Un risque n'est retenu que si le fait comptable qui le déclenche s'est produit : compte débité (`md`), crédité (`mc`), mouvementé (`mvt`), solde débiteur (`sd`) ou créditeur (`sc`), d'après le fonctionnement du compte dans le CGNC. Exemple : une réserve facultative ne porte un risque de retenue à la source que si elle est débitée et que des fonds sont sortis des capitaux propres (`dist`) ; non mouvementée, ou débitée pour absorber une perte, elle n'est pas listée. La réserve légale et les écarts de réévaluation ne sont pas distribuables (loi 17-95, art. 329 à 331) : dans ce même cas, ils sont signalés comme anomalie (C27), pas comme retenue à la source. Pour chaque impôt, le préfixe le plus long l'emporte. Les comptes du plan ont tous été examinés ; ceux laissés sans règle (banques, dépôts et cautionnements, emprunts bancaires…) sont listés en fin de fichier et n'emportent pas de risque fiscal propre : n'en invente pas. Une nouvelle règle ne doit citer qu'un article lu dans Houjja ; à chaque nouvelle édition du CGI, relis les articles cités.

## Limites à dire clairement

L'audit porte sur la cohérence comptable et la nature des comptes. Il ne remplace ni l'examen des pièces, ni les confirmations de tiers, ni l'inventaire physique. Les contrôles reposent sur les seuls fichiers fournis. Les montants fiscaux sont estimés à partir de la balance (taux normal de 20 %, cotisation minimale à 0,25 %, clôture au 31 décembre) et ne remplacent pas la liasse fiscale.
