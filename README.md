<p align="center"><img src="assets/banniere.png" alt="maroc-revue-comptable : un dossier client en entrée ; revue par cycle, points à traiter, note de synthèse, demande de pièces, états CGNC en sortie ; liasse fiscale contrôlée tableau par tableau ; ratios sur deux exercices. Installation avec Claude ou avec un GPT personnalisé dans ChatGPT."></p>

**Installer en une ligne** : ouvrez un terminal, collez cette commande (bouton copier à droite du bloc) et appuyez sur Entrée.

```
claude plugin install maroc-revue-comptable --marketplace karoudmohammed/maroc-revue-comptable
```

Puis tapez `claude`, créez un dossier vide pour le client et dites « Commence la revue dans ce dossier » (ou donnez simplement votre balance). Détails et autres façons d'installer : [Installer le plugin](#installer-le-plugin-dans-claude-recommandé). Sans Claude : [Utiliser avec ChatGPT](#utiliser-avec-chatgpt).

<h1 align="center">maroc-revue-comptable</h1>

<p align="center"><b>La revue comptable, fiscale et juridique des sociétés marocaines, à partir d'une simple balance.</b></p>

Vous donnez à Claude une balance ou un grand livre ; il vous rend des états de synthèse prêts à relire, une revue analytique, un audit de cohérence et une cartographie des risques de chaque compte, vus sous trois angles : **comptable** (CGNC), **fiscal** (CGI 2026) et **juridique** (droit des sociétés, code de commerce).

> ⚠️ **À lire avant usage.** Cet outil aide à la revue ; il ne signe rien à votre place. Les états, contrôles et montants fiscaux qu'il produit ne remplacent ni l'examen des pièces, ni le jugement d'un professionnel, ni un conseil comptable, fiscal ou juridique. Ses référentiels résument des textes et n'ont pas encore été revus par un fiscaliste ni par un juriste : seuls le CGNC, le CGI, les lois et les textes officiels en vigueur font foi. Vérifiez chaque conclusion avant de l'utiliser.

---

## En une minute

```mermaid
flowchart LR
    A["📄 Votre balance<br/>ou grand livre<br/>(Excel ou CSV)"] --> B(("🤖 Claude<br/>+ maroc-revue-comptable"))
    N["📄 Balance N-1<br/>(conseillée)"] -.-> B
    B --> C["📊 Classeur d'états<br/>Bilan, CPC, ESG, TF,<br/>revue analytique"]
    B --> D["🔍 Classeur d'audit<br/>incohérences, risques<br/>fiscaux et juridiques"]
    B --> E["🧾 Copie de la liasse<br/>DGI remplie"]
    H[("📚 Houjja<br/>textes officiels")] -.-> B
```

| Vous voulez… | Le plugin vous donne… |
|---|---|
| Les **états de synthèse** d'un client | Bilan, CPC, ESG, Tableau de financement (modèle normal), contrôlés et équilibrés |
| **Comprendre ce qui a bougé** d'une année sur l'autre | Une revue analytique des postes et des soldes de gestion, et une analyse par ratios sur deux exercices (structure, liquidité, rotations, rentabilité, fiscalité), chaque ratio avec ses comptes et sa lecture |
| **Fiabiliser** une balance ou un grand livre | Les incohérences au regard du CGNC, classées de la plus grave à la simple information |
| Savoir **où regarder en priorité** | Les comptes sensibles par nature, et si leur solde traîne depuis l'exercice précédent |
| **Fouiller un grand livre** | Les écritures inhabituelles classées par priorité, les statistiques du grand livre et la loi de Benford |
| Préparer la **revue fiscale et juridique** | Pour chaque compte, l'impôt ou la règle de droit en jeu, le risque, la déclaration ou formalité liée, et le texte à relire |
| Gagner du temps sur la **liasse** | Une copie de votre modèle de liasse DGI, remplie avec les balances N et N-1 |
| **Contrôler une liasse** déjà remplie | Chaque tableau rapproché de la comptabilité, le passage au résultat fiscal vérifié, et ce que disent les associés, la distribution, les bailleurs, les prêteurs et les sociétés détenues sur les retenues à la source et les règles de droit |
| Une réponse sur **un compte** ou une écriture | L'explication du compte, son rattachement au CGNC, l'écriture proposée, textes à l'appui |

---

## 🔺 La règle d'or : le triple contrôle

Aucun compte n'est jugé sous un seul angle. Pour chacun, le plugin et Claude se posent trois questions :

| Angle | La question | Les textes |
|---|---|---|
| 📒 **Comptable** | Que s'est-il réellement passé sur ce compte ? | CGNC, fiches de fonctionnement des comptes |
| ⚖️ **Juridique** | La loi permet-elle l'opération, ou impose-t-elle une formalité ? | Loi 17-95 (SA), loi 5-96 (SARL), code de commerce |
| 🧾 **Fiscal** | Quelle conséquence pour l'impôt ? | Code général des impôts 2026 |

**Quand la loi interdit une opération, l'angle juridique l'emporte.** Exemple : sortir de l'argent de la réserve légale ressemble, vu du fisc, à un dividende soumis à retenue à la source ; en droit, c'est interdit (dividende fictif). Le plugin le signale donc comme une anomalie, pas comme une simple retenue à vérifier.

---

## Comment l'utiliser : parlez-lui simplement

Pas de commande à retenir. Deux façons de travailler.

**Un dossier par mission (recommandé).** Créez un dossier vide sur votre poste, par exemple `Clients/SOCIETE X 2025`, puis dites :

> 💬 *« Commence la revue dans le dossier Clients/SOCIETE X 2025. »*

Claude y crée les sous-dossiers, range les fichiers que vous y aviez déjà mis, et vous dit **ce qui manque et à quoi chaque document servira**. Déposez les documents, dites *« mets à jour la revue »* : il relance tout, garde vos réponses et vous dit ce qui manque encore.

```
SOCIETE X 2025/
├── 1 Balance/                    balance de l'exercice                       (indispensable)
├── 2 Grand livre/                grand livre de l'exercice                   (indispensable)
├── 3 Exercice précédent/         balance et grand livre N-1
├── 4 Banque/                     relevés bancaires en Excel ou CSV, un par compte
├── 5 Fiscal/                     déclarations de TVA (modèle fourni), liasses remplies N et N-1, modèle de liasse .xlsm
├── 6 Social/                     journal de paie, bordereaux CNSS              (classés, non lus)
├── 7 Juridique/                  statuts, PV, registre des conventions         (classés, non lus)
├── 8 Immobilisations et tiers/   immobilisations, crédit-bail, baux           (classés, non lus)
├── 9 Travaux/                    ce que produit la revue, et les versions précédentes
├── Fiche du dossier.txt          société, exercice, secteur, forme juridique
└── LISEZ-MOI.txt
```

**Ou directement dans la conversation.** Déposez vos fichiers et demandez, en français :

> 💬 *« Voici la balance 2023 et la balance 2022 de la société X. Prépare les états de synthèse. »*

> 💬 *« Audite ce grand livre et dis-moi ce qui ne va pas. »*

> 💬 *« Quels sont les risques fiscaux et juridiques de cette balance ? Quelles déclarations dois-je vérifier ? »*

> 💬 *« Remplis la liasse fiscale à partir de ces balances. »* (joignez votre modèle de liasse)

> 💬 *« À quoi sert le compte 4463 ? Comment comptabiliser une avance d'un associé ? »*

Claude lit d'abord le fichier, vous montre comment il l'a compris (colonnes, journaux) et vous demande confirmation s'il a un doute. **Les montants sont toujours calculés par le programme, jamais "de tête" par Claude.**

💡 **Pour un meilleur résultat**, fournissez :
- **la balance N-1** : elle débloque la revue analytique, le lien de chaque solde avec l'exercice précédent et le contrôle des acomptes d'impôt ;
- **le grand livre** : il débloque les contrôles écriture par écriture, les statistiques et la détection d'anomalies (voir plus bas).

---

## Ce que vous recevez

| Fichier | Pour qui | Ce qu'il contient |
|---|---|---|
| **Revue des comptes.xlsx** | Le réviseur | Tout le travail : synthèse, points à traiter, analyses par cycle, détail |
| **Note de synthèse.docx** | Le dossier, l'associé | Les points significatifs par cycle, les ajustements proposés, l'étendue et les limites des travaux, à relire et signer |
| **Demande de pièces.xlsx** | Le client | Les documents à fournir, par rubrique, avec une colonne pour sa réponse. Sans les motifs internes |
| **États de synthèse.xlsx** | Le dossier | Bilan, CPC, ESG, tableau de financement, revue analytique |
| **Évolution.xlsx** *(sur demande)* | L'associé | Chiffres clés et ratios sur plusieurs exercices, avec graphiques |

Les couleurs disent la même chose partout :

| Couleur | Signification |
|---|---|
| 🟥 Rouge | Anomalie, ou risque élevé : à traiter |
| 🟧 Orange | À vérifier, ou risque moyen |
| 🟩 Vert | Conforme, ou risque faible |
| 🟦 Bleu | Information |

### 📊 Le classeur d'états

| Feuille | Ce que vous y trouvez |
|---|---|
| Bilan Actif, Bilan Passif, CPC | Les états du modèle normal, avec N-1 si fourni |
| ESG | Tableau de formation des résultats et capacité d'autofinancement |
| Tableau de financement | Emplois et ressources de l'exercice |
| **Revue analytique** | Chaque poste et solde de gestion : N, N-1, variation. Une colonne vide pour noter l'explication obtenue du client |
| **Ratios** | Une trentaine de ratios sur deux exercices, avec les comptes retenus, le signal (seuil légal, changement de signe, variation d'au moins 20 %) et la lecture comptable, fiscale ou juridique. Sans balance N-1, l'exercice précédent vient de la liasse fiscale, sinon des soldes d'ouverture (bilan seulement) |
| Variations par compte | Le détail compte par compte, pour expliquer une variation |
| Contrôles | Les vérifications d'équilibre : « Conforme » ou « Écart » |
| Affectation des comptes | Où chaque compte a été classé, et pourquoi |
| Balance N, Balance N-1 | Au format de la liasse, prêtes à coller |

**Quand une variation est-elle signalée ?** Dès 20 % de hausse ou de baisse, quand un poste apparaît ou disparaît, ou quand un solde change de sens. **Jamais en fonction du montant** : une petite variation sur un compte sensible compte autant qu'une grosse.

### 🔍 Le classeur de revue

Il se lit dans l'ordre des onglets : d'abord où en est la revue, puis ce qu'il faut faire, puis les analyses, puis le détail.

| Feuille | Ce que vous y trouvez |
|---|---|
| **Synthèse** | Par cycle : anomalies, points à vérifier, points réglés, pièces demandées et le point le plus grave, avec un lien vers l'analyse du cycle. Les chiffres clés, les dix points à traiter en premier, ce que la revue n'a pas pu couvrir |
| **Points à traiter** | **Une seule liste** de tous les constats (balance, grand livre, fiscal, cycles), du plus grave au moins grave, avec les incidences comptable, fiscale et juridique, le travail à faire, et deux colonnes pour vous : **Réponse / conclusion** et **Statut** (à faire, en cours, réglé, sans suite). Elles sont reprises à chaque mise à jour |
| **Pièces à demander** | Les documents à obtenir, par cycle, les urgents d'abord |
| **Écritures proposées** | Les corrections à discuter avec le client (provision des créances anciennes, dotation manquante, contre-passation d'une régularisation, apurement d'un compte d'attente) et les retraitements fiscaux, avec leur effet sur le résultat et une colonne **Décision** |
| **Écritures à examiner** | Chaque écriture signalée, de la plus sensible à la moins sensible, avec une colonne pour votre conclusion |
| **Écritures inhabituelles** | Chaque contrôle sur les écritures (associations de comptes suspectes, contreparties hors du fonctionnement normal du compte, opérations saisies hors de leur journal, doublons, annulations autour de la clôture, tests fiscaux par écriture), avec ses trois angles et **tous** les cas relevés. Chaque point de la liste y renvoie par un lien |
| **Statistiques des montants** | Répartition des montants par tranche, les 25 plus élevés, montants par compte (médiane, maximum), montants extrêmes, montants ronds, montants juste sous un seuil légal, mois hors tendance, loi de Benford |
| Banque | Le rapprochement du relevé avec le compte de banque : écart restant, opérations d'un seul côté |
| TVA | Mois par mois : ventes, TVA facturée et taux apparent, TVA récupérable, déclarée, payée ; écarts avec les déclarations |
| Paie | Mois par mois : salaires, charges sociales, IR retenu, versements à la CNSS et à l'État |
| Clients et fournisseurs | Balance âgée (par le lettrage quand il existe) : 0-90 j, 91-180 j, 181-365 j, plus d'un an |
| Parties liées | Comptes d'associés et de dirigeants, la règle de droit applicable, les tiers qui portent le nom d'un associé, le détail des écritures |
| Immobilisations | Brut, acquisitions, sorties, amortissements, valeur nette et taux apparent par poste |
| Comptes sensibles | Les comptes à risque par nature, et **la part du solde qui vient de N-1 sans avoir été apurée** |
| Fiscal et juridique par compte | L'impôt ou la règle de droit en jeu pour chaque compte concerné (détaillé ci-dessous) |
| Échéancier fiscal, Balance, Journaux, Profil du grand livre, Benford | Le détail |
| Traçabilité | Les fichiers lus et leur empreinte, les réglages, les éditions des textes |

---

## 🧾 L'audit fiscal et juridique, en clair

### Un risque n'est signalé que s'il existe vraiment

Le plugin ne colle pas une liste de risques sur chaque compte. Il regarde **ce que le compte a réellement enregistré** dans l'exercice, puis le rapproche du CGI 2026 et du droit des affaires.

| Exemple | Ce que fait le plugin |
|---|---|
| Réserve légale, sans mouvement | **Rien à signaler** : une réserve qui dort n'a pas d'enjeu fiscal |
| Réserve légale débitée, et de l'argent sort des capitaux propres | ⛔ **Anomalie** : la réserve légale n'est pas distribuable (loi 17-95). Une distribution prélevée sur elle serait un dividende fictif ; le plugin demande à quoi elle a servi |
| Réserve facultative débitée, et de l'argent sort des capitaux propres | ⚠️ Possible **distribution** : retenue à la source de 10 % à vérifier |
| Report à nouveau débité pour éponger une perte | **Rien à signaler** : c'est une affectation interne, pas une distribution |
| Capital crédité (augmentation de capital) | ⚠️ **Droits d'enregistrement** : exonération ou droit applicable selon le mode d'apport |
| Immobilisation acquise dans l'année | ⚠️ Base d'amortissement, TVA, paiement en espèces |
| Banque | **Rien à signaler** en propre : les risques sont portés par les charges et produits qu'elle règle |
| Avance de la société à un associé ou un gérant | ⛔ **Interdit** pour un gérant ou associé personne physique de SARL, et pour un administrateur de SA : le contrat est nul |
| Compte courant d'associé mouvementé | ⚠️ **Convention réglementée** : autorisation, rapport spécial, approbation par l'assemblée |
| Fournisseurs (chiffre d'affaires au-delà de 2 MDH) | ⚠️ **Délais de paiement** : 60 ou 120 jours au plus, déclaration trimestrielle, amende en cas de retard |

Pour chaque risque retenu, la feuille indique : ce que le compte a enregistré, le risque, **les déclarations, versements et formalités liés**, et **les textes** à relire.

### Ce qui est couvert

**Fiscal :** **IS** · **TVA** · **IR sur salaires** · **retenues à la source** (dividendes, intérêts, honoraires, loyers, non-résidents) · **contribution sociale de solidarité** · **droits d'enregistrement** · **risques de contrôle fiscal** (espèces, comptes d'attente, prescription)

**Juridique :** réserves non distribuables et dividendes fictifs · prêts interdits aux associés et dirigeants · conventions réglementées · libération du capital · paiement des dividendes · capitaux propres inférieurs au quart du capital · dotation de la réserve légale · délais de paiement fournisseurs

Les 413 comptes du plan CGNC (classes 1 à 7) ont été examinés sous l'angle fiscal, pas seulement ceux d'un client ; l'angle juridique couvre les comptes de capitaux propres, d'associés, de dividendes et de fournisseurs. 22 n'ont pas de risque fiscal propre (banques, emprunts bancaires, dépôts et cautionnements…) ; la liste et la raison figurent dans le référentiel.

### Les calculs de vraisemblance

| Contrôle | La question posée |
|---|---|
| Cotisation minimale | L'impôt comptabilisé atteint-il au moins la cotisation minimale ? |
| Impôt sur les sociétés | L'impôt comptabilisé est-il cohérent avec le résultat et les réintégrations évidentes ? |
| Charges non déductibles | Amendes et pénalités, dons au-delà des plafonds, charges d'exercices antérieurs |
| Contribution sociale de solidarité | Est-elle due au vu du bénéfice ? |
| Acomptes | Les acomptes versés correspondent-ils à l'impôt de l'exercice précédent ? |
| TVA | TVA facturée cohérente avec le chiffre d'affaires ? Régime mensuel ou trimestriel ? Crédit et dette de TVA en même temps ? |
| Véhicules | Plafond d'amortissement des véhicules de tourisme |
| Espèces *(avec le grand livre)* | Paiements et encaissements au-delà des seuils légaux |
| Prescription | Jusqu'à quand l'exercice peut-il être contrôlé ? |

Ce sont des **ordres de grandeur** pour orienter la revue, calculés à partir de la balance (taux normal, clôture au 31 décembre).

### La liasse fiscale, tableau par tableau

Fournissez la liasse remplie (Excel), et si possible celle de l'exercice précédent : l'onglet « Liasse fiscale » du classeur la rapproche de la comptabilité et la lit sous les trois angles.

| Tableau | Rapproché de | Ce qu'il apprend à la revue |
|---|---|---|
| Bilan, CPC, T5, TF | Les états établis sur la balance | Une liasse qui ne reprend pas la comptabilité ; des tableaux qui ne concordent pas entre eux |
| T3 Résultat fiscal | Le CPC | Réintégrations et déductions attendues : impôt, amendes, libéralités, dons, cadeaux, espèces, écarts de conversion, dividendes reçus, provisions, intérêts des associés, véhicules ; déficits imputés ; impôt dû |
| T4, T8, T16, T7, T10 | Comptes 2, 28, 6132, 651, 751 | Biens non amortis, non-valeurs, véhicules au-delà de 400 000 DH, crédit-bail, cessions et régularisation de TVA |
| T9, T20 | Comptes 29, 39, 45, 15, 31, dotations et reprises | Provisions incohérentes avec le CPC, provisions à justifier |
| T11 Titres de participation | Comptes 251, 2951, 7321 | Sociétés liées, prix de transfert, titres à déprécier |
| T12 TVA | Comptes 4455, 3455, 4456 | Chiffre d'affaires sans TVA (export à justifier), crédit persistant |
| T13 Capital | Compte 1111 | Type de chaque associé, cessions de titres à enregistrer et à agréer, capital non libéré |
| T14 Affectation | Comptes 114, 115, 116, 4465 | Réserve légale (SA : loi 17-95 ; SARL : Dahir des obligations et contrats), dividende fictif, retenue par associé |
| T18 Prêts | Compte 63114 | Intérêts non déductibles, retenue de 20 %, comptes d'associés débiteurs interdits |
| T19 Locations | Compte 6131 | Retenue sur loyers selon le bailleur et le montant, local loué à un associé |
| C4, C6, A2 | — | Opérations en devises (retenue sur non-résidents), changements de méthode et dérogations |

---

## 🔎 Le grand livre à la loupe

Avec un grand livre, le plugin lit **chaque écriture** et cherche ce qui sort de l'ordinaire. Il ne se contente pas d'une liste de « paires interdites » : il connaît, pour chaque compte du CGNC, **les comptes qui doivent normalement se trouver en face** au débit et au crédit (d'après le fonctionnement des comptes décrit par le CGNC et les fiches de Houjja), et signale ce qui s'en écarte.

| Famille | Exemples de ce qui est repéré |
|---|---|
| **A. Intégrité** | Écriture déséquilibrée · numéros de pièces manquants · écriture datée hors de l'exercice, un dimanche ou un jour férié · libellé vide ou « divers » |
| **B. Écritures inhabituelles** | Charge et produit compensés · vente portée au compte courant d'un associé · capital libéré en espèces · réserve virée en produit · immobilisation sortie sans VNA · vente saisie en OD alors qu'un journal de ventes existe · montants ronds · doublons et factures saisies deux fois · annulations autour de la clôture · paiements en espèces juste sous 5 000 DH |
| **B. Cycles incohérents** | Produit de cession sans sortie d'immobilisation · salaires sans CNSS ni IR · ventes sans TVA · dividendes ou intérêts de comptes courants payés sans retenue · aucune dotation aux amortissements · régularisations d'ouverture non contre-passées |
| **C. Statistiques** | Loi de Benford · montants extrêmes pour un compte · mois hors tendance |
| **D. Séparation des exercices** | Ventes ou achats concentrés sur les derniers jours · écritures manuelles du 29 au 31 décembre · avoirs de janvier sur des ventes de l'année précédente |
| **E. Tiers** | Même société cliente et fournisseur · client créditeur, fournisseur débiteur · fournisseur occasionnel payé en espèces · fournisseur payé plus de 5 000 DH en espèces le même jour |
| **F. Comparaison avec N-1** | Avec le grand livre de l'année précédente : comptes de gestion en forte variation, nouveaux ou disparus · nouveau fournisseur ou client important · opérations diverses en hausse |

Chaque écriture signalée reçoit un **score** : la gravité du test, plus la sensibilité des comptes touchés, plus un point par test supplémentaire. **Le montant ne sert qu'à départager** : une petite écriture sur un compte sensible passe avant une grosse écriture banale. La feuille *Écritures à examiner* devient la liste des pièces à demander au client.

### Les contrôles par cycle

| Cycle | Ce qui est contrôlé |
|---|---|
| **Banque** | Rapprochement du relevé : opérations du relevé non comptabilisées, paiements comptabilisés absents du relevé depuis plus de 60 jours, remises non créditées, écart restant |
| **TVA** | Liquidation chaque mois (ou trimestre), taux apparent sur les ventes, ventes sans TVA, TVA déclarée non payée, écarts avec les déclarations déposées |
| **Paie** | Mois sans cotisations sociales ou sans IR, ratios qui s'écartent, cotisations et IR constatés mais non versés |
| **Clients et fournisseurs** | Créances et dettes de plus d'un an, provision des créances au regard du recours judiciaire, fournisseurs sans ICE, même ICE ou même nom sur plusieurs comptes |
| **Parties liées** | Sommes dues par les associés, conventions à autoriser, clients ou fournisseurs portant le nom d'un associé |
| **Immobilisations** | Postes amortissables sans dotation, amortissements supérieurs au brut, taux apparents élevés, factures d'acquisition à demander |

### Ce qui rend l'audit adaptable et vérifiable

| Besoin | Ce que fait le plugin |
|---|---|
| **Le secteur** | Un promoteur immobilier n'enregistre pas comme un négociant. Le plugin déduit le secteur du grand livre (ou vous le lui dites) et applique ses règles propres : `data/secteurs.txt`. Secteurs décrits : immobilier (règles de comptes), agricole et association (points fiscaux propres, repris dans la synthèse). Un cabinet peut en ajouter. |
| **Vos seuils** | Tous les seuils des tests sont dans `data/seuils.txt`. Pour une mission, donnez un fichier avec les seules valeurs à changer ; elles sont rappelées dans le classeur. |
| **Vos décisions** | La feuille « Écritures à examiner » a une colonne **Décision du réviseur**. Remplissez-la ; à l'audit suivant, donnez l'ancien classeur : vos décisions sont reprises et les écritures déjà revues passent en fin de liste. |
| **La preuve** | La feuille **Traçabilité** garde la version du plugin, l'empreinte de chaque fichier lu, les options, les seuils modifiés et l'édition des textes : de quoi refaire le même audit un an plus tard. |
| **Les textes à jour** | Si l'exercice audité est postérieur à l'édition du CGI des règles, le classeur le dit en tête et demande de vérifier les lois de finances suivantes. |
| **Les jours fériés** | Fêtes civiles et religieuses dans `data/jours_feries.txt`. Les fêtes religieuses suivent la lune : elles sont exactes à un jour près, à compléter chaque année. |

> ⚠️ Un test statistique **ne prouve rien** : il indique où regarder. Benford n'a de sens qu'avec plusieurs centaines de montants « naturels ».

---

## 📚 Houjja : les textes à l'appui

Le plugin travaille avec le connecteur **Houjja**, la bibliothèque des textes marocains (CGNC, CGI par édition, avis du CNC, plans sectoriels, lois sur les sociétés, code de commerce). Les trois angles du triple contrôle y sont vérifiés. Quand Claude cite un seuil, un taux ou un article, il le cherche dans Houjja et vous donne la référence. Sans Houjja, les calculs fonctionnent, mais Claude vous dira qu'il ne peut pas citer de texte.

---

## Installer le plugin dans Claude (recommandé)

Il faut d'abord avoir installé **Claude Code**. Il y a deux endroits où taper la commande, et elle ne s'écrit pas pareil :

**Dans un terminal** (PowerShell, Invite de commandes, Terminal sur Mac) : la commande commence par `claude`.
```
claude plugin install maroc-revue-comptable --marketplace karoudmohammed/maroc-revue-comptable
```

**Dans Claude Code déjà ouvert** (application Claude de bureau, onglet *Code*, ou après avoir tapé `claude` dans un terminal) : la commande commence par `/`.
```
/plugin install maroc-revue-comptable --marketplace karoudmohammed/maroc-revue-comptable
```

Sur une version plus ancienne de Claude Code, tapez plutôt ces deux lignes (dans un terminal) :
```
claude plugin marketplace add karoudmohammed/maroc-revue-comptable
claude plugin install maroc-revue-comptable@maroc-revue-comptable
```

C'est tout. Pour recevoir les nouvelles versions : `claude plugin update maroc-revue-comptable` dans un terminal, ou `/plugin update maroc-revue-comptable` dans Claude Code.

Vous aviez installé l'ancienne version `cgnc-maroc` ? Désinstallez-la d'abord : `claude plugin uninstall cgnc-maroc`.

Tant que le dépôt est privé, il faut avoir été invité sur GitHub.

### Ce dont votre poste a besoin

**Vous n'avez rien à préparer** : au premier calcul, Claude vérifie le poste et installe ce qui manque. Il vous demande votre accord avant d'installer un logiciel.

| Élément | À quoi il sert | Obligatoire ? |
|---|---|---|
| Python 3.10 ou plus | Fait tourner les calculs | Oui (Claude propose de l'installer) |
| openpyxl | Lit et écrit les fichiers Excel | Oui (Claude l'installe) |
| Excel sous Windows | Remplir la liasse DGI | Seulement pour la liasse |
| Connecteur Houjja | Citer les textes officiels | Conseillé |

---

## Utiliser avec ChatGPT

Le plugin est conçu pour Claude ; ChatGPT ne sait pas l'installer tel quel. Vous pouvez toutefois créer un **GPT personnalisé** qui fait tourner les mêmes calculs. *Cette voie n'a pas encore été testée par le cabinet.*

1. Sur GitHub, ouvrez le dépôt, cliquez sur **Code**, puis **Download ZIP**. Gardez le fichier tel quel, `maroc-revue-comptable-main.zip`.
2. Dans ChatGPT, ouvrez **Explorer les GPT**, puis **Créer**, et passez à l'onglet **Configurer**.
3. Nom : *Revue comptable Maroc*. Image : le fichier `assets/icon.png` du dépôt.
4. **Instructions** : copiez tout le contenu du fichier `chatgpt/INSTRUCTIONS_GPT.md`.
5. **Connaissances** : téléversez le fichier ZIP de l'étape 1.
6. **Fonctionnalités** : cochez **Interpréteur de code et analyse de données**.
7. Enregistrez, en le partageant seulement avec votre équipe.

Ce qui change par rapport à Claude :

| | Claude + plugin | GPT personnalisé |
|---|---|---|
| États, revue analytique, audit | ✅ | ✅ (calculs dans l'espace de ChatGPT) |
| Liasse DGI remplie | ✅ (Excel sous Windows) | ❌ : collez la feuille « Balance N » à la main |
| Textes vérifiés dans Houjja | ✅ | ❌ : les articles des référentiels sont cités sans pouvoir être relus |
| Mises à jour | `/plugin update` | Téléverser à nouveau le ZIP à chaque version |
| Où sont traités les fichiers clients | Sur votre poste | Dans l'espace de calcul de ChatGPT |

---

## 🔒 Confidentialité : ce que vous devez savoir avant d'y déposer un dossier client

Une balance ou un grand livre contient des données couvertes par le **secret professionnel** : noms de clients, de fournisseurs, de salariés, montants.

- **Les calculs se font sur votre poste** (dans Claude Code) : le programme lit vos fichiers localement et n'envoie rien par lui-même.
- **Mais Claude lit ce que le programme lui rend** — les constats, les écritures signalées, leurs libellés — pour vous répondre. Ces extraits passent par le service d'Anthropic, comme tout ce que vous écrivez dans la conversation. Avec ChatGPT, le fichier entier est téléversé chez OpenAI.
- **Avant de déposer un dossier**, vérifiez ce que prévoient votre lettre de mission, la politique de votre cabinet et les conditions de votre abonnement (conservation des données, utilisation pour l'entraînement). Les offres professionnelles et les offres grand public n'ont pas les mêmes règles.
- **En cas de doute**, anonymisez : remplacez les intitulés des comptes de tiers par des codes avant de déposer le fichier. Les tests fonctionnent sur les numéros de compte.
- **Ne publiez jamais** un classeur d'audit ou un grand livre client. Le dépôt du plugin ne contient aucune donnée de client, et ses tests utilisent un grand livre inventé.

---

## Ce que le plugin ne fait pas (encore)

- Seul le **modèle normal** est produit ; pas l'ETIC. Les **plans sectoriels** sont expliqués, pas produits.
- Les fichiers **PDF** doivent d'abord être enregistrés en **.xlsx** ou **.csv**. Les anciens fichiers **.xls** sont lus si Excel, LibreOffice ou la bibliothèque `xlrd` est présent sur le poste.
- Pour la liasse à remplir, l'identification de la société, les tableaux hors balance et l'export XML restent à faire dans le classeur. Une liasse en PDF n'est pas encore lue.
- Les PDF du dossier (paie, juridique, tiers) sont classés, pas lus par le programme : Claude peut les lire à la demande.
- Les secteurs autres que l'immobilier, l'agricole et les associations n'ont pas encore de règles propres : le cabinet peut les ajouter dans `data/secteurs.txt`.
- Il ne remplace ni l'inventaire physique, ni les confirmations de tiers, ni l'examen des pièces.

---

## Questions fréquentes

**Mes données partent-elles quelque part ?**
Les calculs tournent sur votre poste ; les classeurs sont écrits dans votre dossier. Comme pour tout usage de Claude, ce que vous partagez dans la conversation est traité par Claude.

**Le logiciel du client nomme ses journaux autrement. Est-ce un problème ?**
Non. Le rôle de chaque journal est déduit de son contenu, pas de son nom.

**Le client a créé ses propres sous-comptes. Sont-ils reconnus ?**
Oui. Tout sous-compte est rattaché à son compte du CGNC par ses premiers chiffres.

**Pourquoi un petit montant est-il classé à risque élevé ?**
Parce que la matérialité est appréciée par la **nature** du compte, pas par son montant. Un compte d'attente de 500 DH non justifié mérite la même attention qu'un de 500 000 DH.

**Puis-je adapter les risques à la méthode du cabinet ?**
Oui. Les deux référentiels sont de simples fichiers texte : demandez à Claude d'y ajouter, retirer ou reclasser un risque.

---

## Pour les équipes techniques

<details>
<summary>Ligne de commande, fichiers de référence et structure du dépôt</summary>

### Commandes

```
python scripts/verifier.py
python scripts/cgnc.py inspecter "balance.xlsx"
python scripts/cgnc.py etats  --balance "balance.xlsx" --gl "grand_livre.xlsx" --balance-n1 "balance_n-1.xlsx" --societe "NOM" --exercice 2023 --sortie "etats.xlsx"
python scripts/cgnc.py audit  --balance "balance.xlsx" --gl "grand_livre.xlsx" --balance-n1 "balance_n-1.xlsx" --societe "NOM" --exercice 2023 --sortie "audit.xlsx"
python scripts/cgnc.py audit  --gl "grand_livre.xlsx" --gl-n1 "grand_livre_n-1.xlsx" --secteur immobilier --seuils "seuils_mission.txt" --revues "audit_precedent.xlsx" --sortie "audit.xlsx"
python scripts/cgnc.py liasse --balance "balance.xlsx" --balance-n1 "balance_n-1.xlsx" --modele "Liasse.xlsm" --sortie "liasse_remplie.xlsm"
python scripts/cgnc.py compte 3421 61462
python scripts/cgnc.py audit  --gl "gl.xlsx" --releve "releve.csv" --declarations-tva "tva.xlsx" --suivi "revue_precedente.xlsx" --note "note.docx" --demandes "demande.xlsx" --sortie "revue.xlsx"
python scripts/cgnc.py audit  --gl "gl.xlsx" --liasse "liasse_2025.xlsm" --liasse "liasse_2024.xlsm" --forme SARL --sortie "revue.xlsx"
python scripts/cgnc.py tendance --balance "bal_2023.xlsx" --balance "bal_2024.xlsx" --balance "bal_2025.xlsx" --exercices 2023,2024,2025 --sortie "evolution.xlsx"
python scripts/cgnc.py dossier creer "CHEMIN" --societe "NOM" --exercice 2025
python scripts/cgnc.py dossier etat "CHEMIN"
python scripts/cgnc.py dossier lancer "CHEMIN"
python -m unittest discover -s tests        # tests de non-régression, sur un grand livre inventé
```

### Fichiers de référence

| Fichier | Contenu |
|---|---|
| `data/plan_cgnc.txt` | Plan de comptes du CGNC, classes 1 à 8 (Code comptable tome 2 et fiches par compte, via Houjja) |
| `data/risques_nature.txt` | Risques par nature de compte : niveau, risque, diligence, recherche Houjja. À adapter par le cabinet |
| `data/fiscalite_cgi.txt` | Lien entre comptes du CGNC, CGI 2026 et droit des affaires : impôt ou domaine du droit, condition de déclenchement, fait comptable, risque, déclarations ou formalités, textes |
| `data/comportement_comptes.txt` | Pour chaque compte, les contreparties attendues au débit et au crédit, avec la source (CGNC, fiche, ou usage à confirmer) |
| `data/paires_suspectes.txt` | Paires de comptes suspectes dans une même écriture, avec les angles comptable, fiscal et juridique et la diligence |
| `data/secteurs.txt` | Règles de fonctionnement propres à un secteur (immobilier), et la façon de le reconnaître |
| `data/seuils.txt` | Tous les seuils des tests du grand livre, expliqués un par un |
| `data/jours_feries.txt` | Fêtes civiles et religieuses du Maroc, à compléter chaque année |
| `data/referentiel.txt` | Éditions des textes sur lesquels reposent les règles |

### Structure

| Dossier | Rôle |
|---|---|
| `skills/` | Les quatre skills : `dossier-de-revue`, `etats-de-synthese`, `audit-comptable`, `plan-comptable` |
| `scripts/cgnc_lib/` | Lecture des fichiers, états, analytique, audit, grand livre (statistiques et anomalies), fiscalité, liasse, mise en forme Excel |
| `tests/` | Tests de non-régression : un grand livre inventé avec 21 familles d'anomalies plantées, et les formats d'export rencontrés |
| `PREREQUIS.md` | Ce que Claude vérifie et installe sur le poste |
| `TRIPLE_CONTROLE.md` | La règle du triple contrôle comptable, juridique, fiscal |
| `chatgpt/` | Les instructions du GPT personnalisé |
| `assets/` | L'icône |
| `.claude-plugin/` | Manifeste du plugin et de la marketplace |

</details>

---

## Licence

Code publié sous licence [MIT](LICENSE) : libre d'utilisation, de modification et de diffusion, sans aucune garantie. L'avertissement en tête de ce document s'applique.
