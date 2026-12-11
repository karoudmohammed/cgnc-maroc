# cgnc-maroc

**Un assistant de cabinet pour le plan comptable marocain.**
Vous donnez à Claude une balance ou un grand livre ; il vous rend des états de synthèse prêts à relire, une revue analytique, un audit de cohérence et une cartographie des risques fiscaux, compte par compte, selon le Code général des impôts 2026.

> ⚠️ **À lire avant usage.** Cet outil aide à la revue ; il ne signe rien à votre place. Les états, contrôles et montants fiscaux qu'il produit ne remplacent ni l'examen des pièces, ni le jugement d'un professionnel, ni un conseil comptable, fiscal ou juridique. Ses référentiels résument des textes et n'ont pas encore été revus par un fiscaliste : seuls le CGNC, le CGI et les textes officiels en vigueur font foi. Vérifiez chaque conclusion avant de l'utiliser.

---

## En une minute

```mermaid
flowchart LR
    A["📄 Votre balance<br/>ou grand livre<br/>(Excel ou CSV)"] --> B(("🤖 Claude<br/>+ cgnc-maroc"))
    N["📄 Balance N-1<br/>(conseillée)"] -.-> B
    B --> C["📊 Classeur d'états<br/>Bilan, CPC, ESG, TF,<br/>revue analytique"]
    B --> D["🔍 Classeur d'audit<br/>incohérences, risques,<br/>fiscalité CGI 2026"]
    B --> E["🧾 Copie de la liasse<br/>DGI remplie"]
    H[("📚 Houjja<br/>textes officiels")] -.-> B
```

| Vous voulez… | Le plugin vous donne… |
|---|---|
| Les **états de synthèse** d'un client | Bilan, CPC, ESG, Tableau de financement (modèle normal), contrôlés et équilibrés |
| **Comprendre ce qui a bougé** d'une année sur l'autre | Une revue analytique : variations des postes, des soldes de gestion et de 15 ratios |
| **Fiabiliser** une balance ou un grand livre | Les incohérences au regard du CGNC, classées de la plus grave à la simple information |
| Savoir **où regarder en priorité** | Les comptes sensibles par nature, et si leur solde traîne depuis l'exercice précédent |
| Préparer la **revue fiscale** | Pour chaque compte, l'impôt concerné, le risque, la déclaration liée et l'article du CGI 2026 |
| Gagner du temps sur la **liasse** | Une copie de votre modèle de liasse DGI, remplie avec les balances N et N-1 |
| Une réponse sur **un compte** ou une écriture | L'explication du compte, son rattachement au CGNC, l'écriture proposée, textes à l'appui |

---

## Comment l'utiliser : parlez-lui simplement

Pas de commande à retenir. Déposez vos fichiers dans la conversation et demandez, en français :

> 💬 *« Voici la balance 2023 et la balance 2022 de la société X. Prépare les états de synthèse. »*

> 💬 *« Audite ce grand livre et dis-moi ce qui ne va pas. »*

> 💬 *« Quels sont les risques fiscaux de cette balance ? Quelles déclarations dois-je vérifier ? »*

> 💬 *« Remplis la liasse fiscale à partir de ces balances. »* (joignez votre modèle de liasse)

> 💬 *« À quoi sert le compte 4463 ? Comment comptabiliser une avance d'un associé ? »*

Claude lit d'abord le fichier, vous montre comment il l'a compris (colonnes, journaux) et vous demande confirmation s'il a un doute. **Les montants sont toujours calculés par le programme, jamais "de tête" par Claude.**

💡 **Pour un meilleur résultat**, fournissez :
- **la balance N-1** : elle débloque la revue analytique, le lien de chaque solde avec l'exercice précédent et le contrôle des acomptes d'impôt ;
- **le grand livre** : il débloque les contrôles écriture par écriture (journaux, doublons, caisse, paiements en espèces).

---

## Ce que vous recevez

Chaque classeur s'ouvre sur un **Sommaire** : chiffres clés, points à retenir, et des liens vers chaque feuille. Les couleurs disent la même chose partout :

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
| **Revue analytique** | Chaque poste, solde de gestion et ratio : N, N-1, variation. Une colonne vide pour noter l'explication obtenue du client |
| Variations par compte | Le détail compte par compte, pour expliquer une variation |
| Contrôles | Les vérifications d'équilibre : « Conforme » ou « Écart » |
| Affectation des comptes | Où chaque compte a été classé, et pourquoi |
| Balance N, Balance N-1 | Au format de la liasse, prêtes à coller |

**Quand une variation est-elle signalée ?** Dès 20 % de hausse ou de baisse, quand un poste apparaît ou disparaît, ou quand un solde change de sens. **Jamais en fonction du montant** : une petite variation sur un compte sensible compte autant qu'une grosse.

### 🔍 Le classeur d'audit

| Feuille | Ce que vous y trouvez |
|---|---|
| **Incohérences** | 33 contrôles : balance équilibrée, solde de sens anormal, caisse créditrice, amortissements supérieurs à la valeur brute, ouverture différente de la clôture N-1, journaux déséquilibrés, écritures en double… |
| **Risques par nature** | Les comptes sensibles (attente, associés, parties liées, exercices antérieurs, provisions…), la diligence à mener, et **la part du solde qui vient de N-1 sans avoir été apurée** |
| **Risques fiscaux** | L'audit fiscal compte par compte (détaillé ci-dessous) |
| **Contrôles fiscaux** | Les calculs fiscaux de vraisemblance |
| **Échéancier fiscal** | Les déclarations et versements à venir, avec leurs dates |
| Balance | Tous les comptes, avec leur lien à N-1, leur niveau de risque et les impôts concernés |
| Journaux *(avec le grand livre)* | Le rôle reconnu de chaque journal (achats, ventes, banque, paie, OD…), quel que soit son nom dans le logiciel du client |

---

## 🧾 L'audit fiscal, en clair

### Un risque n'est signalé que s'il existe vraiment

Le plugin ne colle pas une liste de risques sur chaque compte. Il regarde **ce que le compte a réellement enregistré** dans l'exercice, puis le rapproche du CGI 2026.

| Exemple | Ce que fait le plugin |
|---|---|
| Réserve légale, sans mouvement | **Rien à signaler** : une réserve qui dort n'a pas d'enjeu fiscal |
| Réserve légale débitée, et de l'argent sort des capitaux propres | ⛔ **Anomalie** : la réserve légale n'est pas distribuable (loi 17-95). Une distribution prélevée sur elle serait un dividende fictif ; le plugin demande à quoi elle a servi |
| Réserve facultative débitée, et de l'argent sort des capitaux propres | ⚠️ Possible **distribution** : retenue à la source de 10 % à vérifier |
| Report à nouveau débité pour éponger une perte | **Rien à signaler** : c'est une affectation interne, pas une distribution |
| Capital crédité (augmentation de capital) | ⚠️ **Droits d'enregistrement** : exonération ou droit applicable selon le mode d'apport |
| Immobilisation acquise dans l'année | ⚠️ Base d'amortissement, TVA, paiement en espèces |
| Banque | **Rien à signaler** en propre : les risques sont portés par les charges et produits qu'elle règle |

Pour chaque risque retenu, la feuille indique : ce que le compte a enregistré, le risque fiscal, **les déclarations et versements liés**, et **les articles du CGI 2026** à relire.

### Les impôts couverts

**IS** · **TVA** · **IR sur salaires** · **retenues à la source** (dividendes, intérêts, honoraires, loyers, non-résidents) · **contribution sociale de solidarité** · **droits d'enregistrement** · **risques de contrôle fiscal** (espèces, comptes d'attente, prescription)

Les 413 comptes du plan CGNC (classes 1 à 7) ont été examinés, pas seulement ceux d'un client. 22 n'ont pas de risque fiscal propre (banques, emprunts bancaires, dépôts et cautionnements…) ; la liste et la raison figurent dans le référentiel.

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

Ce sont des **ordres de grandeur** pour orienter la revue, calculés à partir de la balance (taux normal, clôture au 31 décembre). Ils ne remplacent pas la liasse fiscale.

---

## 📚 Houjja : les textes à l'appui

Le plugin travaille avec le connecteur **Houjja**, la bibliothèque des textes marocains (CGNC, CGI par édition, avis du CNC, plans sectoriels, lois). Quand Claude cite un seuil, un taux ou un article, il le cherche dans Houjja et vous donne la référence. Sans Houjja, les calculs fonctionnent, mais Claude vous dira qu'il ne peut pas citer de texte.

---

## Installer le plugin

1. Ouvrez **Claude Code** : dans l'application Claude de bureau, onglet *Code*, ou dans un terminal.
2. Tapez :
   ```
   /plugin install cgnc-maroc --marketplace karoudmohammed/cgnc-maroc
   ```
   Sur une version plus ancienne de Claude Code, tapez plutôt ces deux lignes :
   ```
   /plugin marketplace add karoudmohammed/cgnc-maroc
   /plugin install cgnc-maroc@cgnc-maroc
   ```
3. C'est tout. Pour recevoir les nouvelles versions : `/plugin update cgnc-maroc`.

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

## Ce que le plugin ne fait pas (encore)

- Seul le **modèle normal** est produit ; pas l'ETIC. Les **plans sectoriels** sont expliqués, pas produits.
- Les fichiers **.xls** et **PDF** doivent d'abord être enregistrés en **.xlsx** ou **.csv**.
- Pour la liasse, l'identification de la société, les tableaux hors balance et l'export XML restent à faire dans le classeur.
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
python scripts/cgnc.py liasse --balance "balance.xlsx" --balance-n1 "balance_n-1.xlsx" --modele "Liasse.xlsm" --sortie "liasse_remplie.xlsm"
python scripts/cgnc.py compte 3421 61462
```

### Fichiers de référence

| Fichier | Contenu |
|---|---|
| `data/plan_cgnc.txt` | Plan de comptes du CGNC, classes 1 à 8 (Code comptable tome 2 et fiches par compte, via Houjja) |
| `data/risques_nature.txt` | Risques par nature de compte : niveau, risque, diligence, recherche Houjja. À adapter par le cabinet |
| `data/fiscalite_cgi.txt` | Lien entre comptes du CGNC et CGI 2026 : impôt, condition de déclenchement, fait comptable, risque, déclarations, articles |

### Structure

| Dossier | Rôle |
|---|---|
| `skills/` | Les trois skills : `etats-de-synthese`, `audit-comptable`, `plan-comptable` |
| `scripts/cgnc_lib/` | Lecture des fichiers, états, analytique, audit, fiscalité, liasse, mise en forme Excel |
| `PREREQUIS.md` | Ce que Claude vérifie et installe sur le poste |
| `.claude-plugin/` | Manifeste du plugin et de la marketplace |

</details>
