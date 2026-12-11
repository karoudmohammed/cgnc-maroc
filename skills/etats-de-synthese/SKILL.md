---
name: etats-de-synthese
description: Établit les états de synthèse marocains du CGNC (Bilan, CPC, ESG, Tableau de financement, modèle normal) à partir d'une balance générale ou d'un grand livre Excel/CSV, et remplit le classeur de liasse fiscale. À utiliser quand l'utilisateur fournit une balance ou un grand livre et demande les états financiers, le bilan, le CPC, l'ESG, le tableau de financement ou la liasse.
---

# États de synthèse CGNC

Les montants sont calculés par le script, jamais par toi. Ton rôle : vérifier que le fichier est bien lu, lancer le calcul, contrôler, expliquer.

Script : `python "${CLAUDE_PLUGIN_ROOT}/scripts/cgnc.py"` (Python 3.10 ou plus et `openpyxl`).

**Avant le premier calcul de la conversation**, lis et applique `${CLAUDE_PLUGIN_ROOT}/PREREQUIS.md` : il vérifie Python et `openpyxl` sur le poste et installe ce qui manque.

**Règle du cabinet : triple contrôle.** Avant de conclure sur un compte, un risque ou une écriture, examine-le sous les trois angles comptable, juridique et fiscal, en suivant `${CLAUDE_PLUGIN_ROOT}/TRIPLE_CONTROLE.md`. Si la loi interdit l'opération, le risque juridique prime sur le traitement fiscal.

## Déroulement

1. **Inspecter chaque fichier** avant tout calcul :
   `python cgnc.py inspecter "FICHIER"`
   Vérifie dans la réponse : la ligne d'en-tête, le rôle donné à chaque colonne, pour une balance les paires débit/crédit et leur rôle (ouverture, mouvement, cumul, clôture) et l'égalité des totaux débit et crédit, pour un grand livre le rôle déduit de chaque journal.
2. **Corriger la lecture si elle est fausse.** Les exports diffèrent d'un logiciel à l'autre ; ne suppose rien :
   - colonnes : `--colonnes compte=A,libelle=B,od=C,oc=D,md=E,mc=F,sd=I,sc=J` (balance), `--colonnes-gl compte=A,date=B,piece=C,journal=D,libelle=E,contrepartie=I,debit=J,credit=K` (grand livre) ; `montant=` et `sens=` remplacent `debit=`/`credit=` si le fichier a une seule colonne de montant ;
   - feuille : `--feuille`, `--feuille-gl` ; ligne d'en-tête : `--entete`, `--entete-gl` ;
   - journaux d'à-nouveaux : le rôle des journaux est déduit de leur contenu, pas de leur code. S'il est mal déduit, impose-le avec `--journal-an CODE1,CODE2`.
   - Fichier PDF : demande un export `.xlsx` ou `.csv`. Un `.xls` est lu directement si Excel, LibreOffice ou `xlrd` est présent ; sinon le programme dit quoi installer.
3. **Calculer** :
   `python cgnc.py etats --balance "BAL_N.xlsx" --gl "GL_N.xlsx" --balance-n1 "BAL_N-1.xlsx" --societe "NOM" --exercice 2023 --sortie "NOM_2023_etats.xlsx"`
   - Balance seule, grand livre seul, ou les deux. Avec les deux, la balance donne les soldes et le grand livre les flux du tableau de financement.
   - Demande toujours la balance N-1. Sans elle, le bilan précédent vient des soldes d'ouverture et les colonnes N-1 du CPC et de l'ESG restent vides : dis-le.
   - Sans grand livre, les flux du tableau de financement viennent des mouvements bruts de la balance ; les virements de poste à poste ne sont pas neutralisés : dis-le.
4. **Ratios** : l'exercice précédent vient de `--balance-n1`, sinon d'une liasse fiscale (`--liasse`, la liasse N-1 ou la colonne « exercice précédent » de la liasse N), sinon des soldes d'ouverture (bilan seulement). La feuille dit quelle source a servi : dis-le à l'utilisateur. Les seuls seuils sont légaux (capitaux propres sous le quart du capital, délais de paiement de 60 jours ou 120 jours convenus, loi 69-21) ; les autres signaux sont un changement de signe ou une variation d'au moins 20 %. N'ajoute pas de norme sectorielle sans source.
5. **Lire les contrôles** renvoyés (`controles`, `notes`, `comptes_reclasses`, `comptes_classes_par_defaut`). Tout écart doit être expliqué à l'utilisateur avant de présenter les états comme fiables. Un écart sur le tableau de financement s'analyse dans le grand livre (cessions, virements d'en-cours, incorporations de réserves, écarts de conversion).
6. **Liasse fiscale** (si demandée, Excel sous Windows requis) :
   `python cgnc.py liasse --balance "BAL_N.xlsx" --balance-n1 "BAL_N-1.xlsx" --modele "Liasse.xlsm" --sortie "NOM_2023_liasse.xlsm"`
   Le modèle n'est jamais modifié ; une copie est remplie (feuilles « Balance N » et « Balance N-1 »), macros désactivées. L'identification, les tableaux hors balance et l'export XML restent à faire par l'utilisateur dans le classeur. Sans Excel, la feuille « Balance N » du classeur d'états est au même format et se colle à la main.

## Ce que contient le classeur d'états

Sommaire (chiffres clés N / N-1, points à retenir), Bilan Actif, Bilan Passif, CPC, ESG (TFR et CAF), Tableau de financement, Revue analytique (variations des postes et des soldes de gestion), Ratios (structure, liquidité, rotations en jours, activité et rentabilité, fiscalité ; exercice et exercice précédent ; comptes retenus, signal et lecture), Variations par compte, Contrôles, Affectation des comptes (chaque compte, sa ligne, sa colonne, son montant), Reclassements, Balance N et Balance N-1 au format liasse. L'ETIC n'est pas produit.

Revue analytique : une variation est signalée « À expliquer » à partir de 20 % en valeur relative, « Nouveau » ou « Disparu » si le poste n'a de solde que sur un exercice, « Sens inversé » si le solde change de signe. Aucun seuil en montant. La dernière colonne est laissée à l'auditeur pour l'explication obtenue. Pour commenter, appuie-toi sur les comptes de la feuille « Variations par compte ».

## Règles appliquées (à connaître pour répondre aux questions)

- Affectation par poste (trois premiers chiffres) : tout compte du CGNC et tout sous-compte créé par l'entreprise trouve sa ligne. Un poste absent du modèle normal est classé sur la ligne « autres » de sa rubrique et listé dans « Reclassements ».
- Un compte de tiers ou de banque dont le solde est inversé (client créditeur, fournisseur débiteur, banque créditrice) est présenté de l'autre côté du bilan, compte par compte.
- Amortissements et provisions (28, 29, 39, 59) : colonne de droite de l'actif, sur la ligne du poste qu'ils corrigent.
- Charges et produits des exercices antérieurs : colonne 2 du CPC.
- Résultat : si les classes 6 et 7 ne sont pas soldées, il est calculé et ajouté à la ligne 119.
- CAF : les dotations et reprises sur éléments circulants et de trésorerie sont exclues. Pour les comptes ambigus (6195, 6393, 6595, 6596, 7195, 7393, 7595, 7596), le grand livre tranche par la contrepartie ; sans lui ils sont retenus comme durables et une note le signale.

## Limites à dire clairement

Modèle normal seulement. Plans sectoriels : non produits (seule la compréhension est couverte, voir la skill `plan-comptable`). Les retraitements hors comptabilité (passage au résultat fiscal, tableaux de la liasse autres que ceux alimentés par la balance) ne sont pas faits.
