# Triple contrôle : comptable, fiscal, juridique

Règle du cabinet : **aucune conclusion sur un compte, un risque ou une écriture sans l'avoir examinée sous les trois angles.** Un angle seul trompe : un débit de réserve légale ressemble fiscalement à une distribution soumise à retenue, alors que le droit des sociétés l'interdit purement et simplement.

## Les trois questions, dans cet ordre

1. **Comptable — que s'est-il passé ?**
   Ce que le compte enregistre d'après le CGNC (fonctionnement du compte, sens normal, contrepartie attendue) et ce que ses mouvements de l'exercice révèlent. Sources : le plan du plugin (`cgnc.py compte`), puis les fiches par compte et le CGNC dans Houjja.

2. **Juridique — la loi le permet-elle, ou l'impose-t-elle ?**
   Droit des sociétés (loi 17-95 sur les SA, loi 5-96 sur les SARL et autres sociétés), code de commerce (délais de paiement, tenue des comptes), droit social, selon la nature de l'opération : distribution, prêt à un associé ou un dirigeant, convention avec un administrateur, libération du capital, pertes, dividendes impayés… Sources : Houjja, thème juridique.

3. **Fiscal — quelle conséquence fiscale ?**
   Impôt concerné, déductibilité, retenue à la source, TVA, déclaration et échéance. Source : le CGI de la dernière édition dans Houjja (2026 à ce jour).

## Comment conclure

- **Si la loi interdit l'opération, le risque juridique prime** : présente-la comme une anomalie juridique, puis seulement ses conséquences fiscales éventuelles. Ne la présente jamais comme une opération fiscale ordinaire.
- Si les trois angles sont sans enjeu, dis-le en une ligne ; ne crée pas de risque pour remplir.
- Cite chaque angle à partir des passages Houjja lus en entier. Si un angle n'est pas couvert par Houjja, ou si Houjja n'est pas connecté, dis quel angle n'a pas été vérifié.
- La forme juridique compte : une règle de la loi sur les SA ne s'applique pas d'office à une SARL. Si la forme de la société n'est pas connue, demande-la ou présente les deux cas.

## Dans les fichiers produits

Le classeur d'audit porte déjà les trois angles : « Risques par nature » et la colonne « Ce que le compte a enregistré » pour le comptable, « Risques fiscaux et juridiques » pour le fiscal et le juridique (colonne « Impôt ou domaine du droit »), « Incohérences » pour les anomalies. Quand tu commentes un compte, réunis les trois.
