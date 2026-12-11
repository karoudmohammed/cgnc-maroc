# Prérequis du poste : à vérifier avant le premier calcul

Toutes les skills de ce plugin lancent des scripts Python sur le poste de l'utilisateur. Avant le premier appel à `cgnc.py` dans une conversation, vérifie le poste et installe ce qui manque. Une seule fois par conversation suffit.

## 1. Trouver la commande Python

Essaie dans cet ordre et garde la première qui affiche une version 3.10 ou plus récente :

- Windows : `py -3 --version`, puis `python --version`
- macOS et Linux : `python3 --version`, puis `python --version`

Sous Windows, si `python` ouvre le Microsoft Store ou n'affiche rien, ce n'est pas un vrai Python : passe à la suite.

Utilise ensuite cette commande partout où les skills écrivent `python` (par exemple `py -3 "${CLAUDE_PLUGIN_ROOT}/scripts/cgnc.py" ...`).

## 2. Lancer la vérification

`<commande python> "${CLAUDE_PLUGIN_ROOT}/scripts/verifier.py"`

Le script n'a besoin d'aucune bibliothèque. Il renvoie un JSON : `pret` vaut `true` si tout est en place, et `a_installer` liste ce qui manque.

## 3. Installer ce qui manque

**openpyxl manquant** : installe-le sans demander, c'est une bibliothèque Python ordinaire, puis dis-le à l'utilisateur en une ligne.

`<commande python> -m pip install --user openpyxl`

Si `pip` est absent : `<commande python> -m ensurepip --user`, puis relance la commande ci-dessus. Si l'installation échoue derrière un proxy ou sans accès internet, montre l'erreur à l'utilisateur et demande-lui de contacter l'informatique ; ne contourne pas le proxy.

**Python absent ou trop ancien** : c'est une installation sur le système. Demande d'abord l'accord de l'utilisateur, en lui disant ce qui sera installé, puis :

- Windows : `winget install --id Python.Python.3.12 -e --accept-package-agreements`
- macOS : `brew install python@3.12` (si Homebrew est absent, indique le site python.org à l'utilisateur au lieu d'installer Homebrew)
- Linux : donne la commande du gestionnaire de paquets à l'utilisateur ; elle demande des droits d'administrateur.

Après l'installation, une nouvelle fenêtre de terminal peut être nécessaire pour que la commande soit trouvée : reprends à l'étape 1, puis installe openpyxl.

Si une installation est refusée par l'utilisateur ou bloquée par la politique du poste, arrête-toi et explique ce qui manque ; ne cherche pas d'autre moyen.

## 4. Ce qui ne s'installe pas

- **Excel** : nécessaire seulement pour remplir la liasse (`liasse`), et seulement sous Windows. S'il manque, les autres commandes fonctionnent ; propose la feuille « Balance N » du classeur d'états, au format de la liasse, à coller à la main.
- **Fichiers .xls** (ancien format) : lus par conversion avec Excel (Windows) ou LibreOffice s'il est installé, ou directement si la bibliothèque `xlrd` est présente (`pip install xlrd`, avec l'accord de l'utilisateur). Sans aucun des trois, demande un export `.xlsx`.
- **Houjja** : c'est un connecteur, pas un logiciel. S'il n'est pas connecté, les calculs fonctionnent, mais tu ne peux citer aucun texte : dis-le à l'utilisateur et propose-lui de connecter Houjja dans les paramètres des connecteurs de Claude.

## 5. Relancer

Relance `verifier.py`. Quand `pret` vaut `true`, continue la tâche demandée.
