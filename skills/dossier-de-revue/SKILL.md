---
name: dossier-de-revue
description: Organise et conduit une revue des comptes marocaine à partir d'un dossier de mission sur le poste. Crée l'arborescence des documents à réunir (balance, grand livre, exercice précédent, relevés bancaires, déclarations de TVA, paie, juridique, immobilisations et tiers, travaux), classe les fichiers déjà déposés, dit ce qui manque et ce que chaque document permettra, lance la revue complète (classeur de revue par cycle, états de synthèse, note de synthèse Word, demande de pièces pour le client, liasse si le modèle est fourni) et la met à jour à chaque nouveau document en reprenant les réponses et statuts saisis. À utiliser quand l'utilisateur crée ou indique un dossier pour une mission, dit « commence », « démarre », « mets à jour la revue », ou demande quels documents fournir.
---

# Dossier de revue

Script : `python "${CLAUDE_PLUGIN_ROOT}/scripts/cgnc.py"`.

**Avant le premier calcul de la conversation**, lis et applique `${CLAUDE_PLUGIN_ROOT}/PREREQUIS.md`.

**Règle du cabinet : triple contrôle.** Pour chaque point que tu commentes, les angles comptable, juridique et fiscal (`${CLAUDE_PLUGIN_ROOT}/TRIPLE_CONTROLE.md`). Si la loi interdit l'opération, le risque juridique prime.

## 1. Quand l'utilisateur indique un dossier et dit de commencer

1. Demande le chemin du dossier s'il ne l'a pas donné (il l'a souvent créé lui-même, vide ou avec quelques fichiers). Ajoute le dossier à la session si l'outil le demande.
2. Crée la structure : `python cgnc.py dossier creer "CHEMIN" --societe "NOM" --exercice AAAA` (société et exercice s'ils sont connus ; sinon ils seront déduits du grand livre). Les fichiers posés à la racine sont lus et rangés dans le bon dossier ; dis lesquels ont été déplacés.
3. Présente à l'utilisateur, en une liste courte, **les dossiers créés et ce qu'il doit y déposer**, en commençant par ce qui manque et qui est indispensable (balance, grand livre), puis ce qui est utile et ce que cela débloque (relevés → rapprochement bancaire ; déclarations de TVA → rapprochement TVA ; exercice précédent → comparatif). Le JSON `inventaire.manquants`, `revue_possible`, `revue_impossible` te donne tout cela.
4. Si la balance ou le grand livre est déjà là, ne t'arrête pas : passe à l'étape 2.

## 2. Lancer ou mettre à jour la revue

1. `python cgnc.py dossier etat "CHEMIN"` : vérifie ce qui est fourni. Si un fichier est rangé au mauvais endroit (`fournis["à vérifier"]`), dis-le.
2. `python cgnc.py dossier lancer "CHEMIN"` : écrit dans `9 Travaux` :
   - `Revue des comptes.xlsx` : synthèse, points à traiter par cycle, pièces à demander, écritures proposées, écritures à examiner, feuilles par cycle (banque, TVA, paie, clients et fournisseurs, parties liées, immobilisations), « Liasse fiscale » si une liasse remplie est fournie, détail ;
   - `Note de synthèse.docx` : la note pour le dossier, à relire et signer ;
   - `Demande de pièces.xlsx` : la liste à envoyer au client (sans les motifs internes) ;
   - `États de synthèse.xlsx`, et `Liasse remplie.xlsm` si un modèle de liasse est dans `5 Fiscal`.
   Les versions précédentes sont copiées dans `9 Travaux/Versions précédentes` avant d'être remplacées ; les réponses, statuts et décisions saisis par le réviseur sont repris.
3. Rends compte en peu de lignes : les anomalies (`revue.points.anomalies`), les pièces urgentes, les écritures proposées et leur effet, **puis ce qui manque encore** (`inventaire.manquants`) et ce que chaque document ajouterait. Termine par l'invitation à déposer ces documents et à redemander la mise à jour.
4. Ne recopie pas dans la conversation des listes entières d'écritures ou de tiers : renvoie aux feuilles du classeur.

## 3. Itérer

À chaque « mets à jour », « j'ai ajouté les relevés », « relance » : refais l'étape 2. Signale ce qui a changé depuis la dernière fois (nouveaux contrôles possibles, points réglés par le réviseur dans la colonne Statut, points nouveaux).

## Points d'attention

- **Fiche du dossier** (`Fiche du dossier.txt`) : société, exercice, secteur (vide = déduit du grand livre ; general, immobilier, agricole, association), forme juridique, compte de banque à rapprocher. Propose de la compléter si le secteur ou la forme comptent pour un point juridique.
- **Réglages de la mission** : un fichier `Réglages de la mission.txt` à la racine (mêmes clés que `data/seuils.txt`) est appliqué et rappelé dans la feuille Traçabilité.
- **Liasse fiscale** : la liasse remplie (Excel) de l'exercice et celle de l'exercice précédent vont dans `5 Fiscal` ; elles sont reconnues à leur contenu et distinguées du modèle vide. Elles sont rapprochées de la balance et chaque tableau est lu sous les trois angles (voir la skill `audit-comptable`). La forme juridique de la fiche sert à la règle de réserve légale (SA : loi 17-95 ; SARL : Dahir des obligations et contrats).
- **Déclarations de TVA** : le modèle `5 Fiscal/Déclarations TVA.xlsx` est créé vide ; tant qu'il n'est pas rempli, le rapprochement n'est pas fait.
- **Relevés bancaires** : Excel ou CSV avec date, libellé, débit et crédit (ou montant signé) et, si possible, le solde. Un PDF ne peut pas être rapproché : demande l'export.
- **Documents PDF** (paie, juridique, tiers) : classés, pas lus par le programme. Tu peux les lire toi-même à la demande pour répondre à un point, en citant la pièce.
- **Confidentialité** : les fichiers restent sur le poste ; ne recopie dans la conversation que ce qui sert la réponse.
- Les références fiscales renvoient au CGI édition 2026 ; si l'exercice est postérieur, la synthèse le signale : vérifie dans Houjja les lois de finances suivantes avant de conclure.
