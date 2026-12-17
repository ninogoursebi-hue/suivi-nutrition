# suivi-nutrition
Programme Python pour enregistrer mes apports nutritionnels dans un classeur Excel

Petit programme Python en ligne de commande pour enregistrer mes apports nutritionnels du jour (calories, protéines, glucides, lipides, eau, créatine) directement dans un classeur Excel, sans avoir à ouvrir le fichier.

Projet personnel, réalisé pour remplacer la saisie manuelle dans mon tableau de suivi musculation et nutrition.

## Fonctionnalités

- Ajout d'une quantité à un apport du jour : la valeur est **additionnée** à ce qui est déjà saisi, ce qui permet de renseigner chaque repas au fil de la journée.
- Choix de l'apport par son **code** (`kcal`, `p`, `g`, `lip`, `eau`, `c`) ou par son **numéro** dans le menu.
- Recherche automatique de la **ligne du jour** dans le journal (plusieurs formats de date reconnus). Si la date du jour n'existe pas encore, une nouvelle ligne est créée.
- **Vérification des saisies** : la quantité doit être un nombre positif, la virgule est acceptée (`0,5` ou `0.5`).
- **Confirmation** avant toute écriture : la valeur actuelle, l'ajout et la nouvelle valeur sont affichés, puis le programme demande `o/n`.
- **Copie de sécurité** automatique du classeur avant chaque enregistrement.
- Messages d'erreur clairs si le classeur, la feuille ou les colonnes sont introuvables (aucune modification n'est alors effectuée).

## Prérequis

- Python 3
- La bibliothèque [openpyxl](https://openpyxl.readthedocs.io/)

```bash
python3 -m pip install openpyxl
```

## Utilisation

1. Place `saisie_nutrition.py` dans le **même dossier** que le classeur `suivi_musculation_nutrition.xlsx`.
2. Lance le programme :

```bash
python3 saisie_nutrition.py
```

3. Choisis l'apport à ajouter, indique la quantité, puis confirme.

### Exemple de session

```
Suivi nutrition — 17/12/2026

1. kcal — Calories (kcal) (kcal)
2. p    — Protéines (g) (g)
3. g    — Glucides (g) (g)
4. lip  — Lipides (g) (g)
5. eau  — Eau (L) (L)
6. c    — Créatine (g) (g)
0. Terminer

Que veux-tu ajouter ? (code ou numéro) : p
Quantité (g) : 30

Protéines (g) — 17/12/2026
Valeur actuelle : 90 g
Ajout : 30 g
Nouvelle valeur : 120 g
Confirmer l'enregistrement ? (o/n) : o
enregistré, copie de sécurité : suivi_musculation_nutrition.backup.xlsx
```

## Structure attendue du classeur

Le classeur n'est pas fourni dans ce dépôt (il contient des données personnelles). Pour utiliser le programme avec ton propre fichier, il doit respecter ce format :

- Nom du fichier : `suivi_musculation_nutrition.xlsx`
- Feuille : `Journal quotidien`
- Ligne 4 : les en-têtes de colonnes, dont `Date`, `Calories (kcal)`, `Protéines (g)`, `Glucides (g)`, `Lipides (g)`, `Eau (L)` et `Créatine (g)`
- À partir de la ligne 5 : une ligne par jour

Les noms, la feuille et les colonnes peuvent être modifiés en haut du fichier `saisie_nutrition.py` (variables `FICHIER`, `FEUILLE` et `CHAMPS`).

## Remarques

- La copie de sécurité (`suivi_musculation_nutrition.backup.xlsx`) contient l'état du classeur **avant** la dernière modification et est écrasée à chaque enregistrement.
- Ferme le classeur dans Excel avant d'utiliser le programme, sinon l'enregistrement peut échouer.

## Pistes d'amélioration

- Résumé de la semaine (moyennes et totaux)
- Graphiques d'évolution
- Objectifs journaliers et comparaison avec les apports saisis
- Interface graphique
