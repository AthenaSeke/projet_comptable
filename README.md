# Projet comptable — revue analytique SYSCOHADA

Application web qui prend la balance générale de l'exercice N et celle de N-1, les contrôle, puis produit trois
classeurs Excel : le compte de résultat, le bilan et les cycles (revue analytique).

## Fonctionnement général

1. L'utilisateur crée un compte, se connecte et envoie ses deux balances (`siteweb/app.py`). Elles sont rangées dans
   `balances/` sous les noms `BalanceN_<client>.xlsx` et `BalanceN-1_<client>.xlsx`, `<client>` étant le numéro du dossier.
2. `syscohada.py` contrôle les balances et écrit ses résultats dans `result.json` :
   - `bloquage` : erreurs à corriger avant de continuer ;
   - `erreur` : remarques facultatives.
   Une page « Éditeur Excel » permet de corriger les balances dans le navigateur puis de relancer le contrôle.
3. L'utilisateur renseigne les données signalétiques du dossier (nom, identifiant, date, durée, préparateur...), enregistrées en base MySQL
   dans la table `donnees_signaletiques`.
4. `app.py` lance en arrière-plan `compteresultat.py`, `bilan.py` puis `lescycles.py`. La page de progression interroge `/status/<task_id>`
   jusqu'à ce que `lescycles.py` écrive l'état `done`.
5. Les classeurs sont écrits dans `siteweb/static/` : `resultat<client>.xlsx`, `bilanfinal<client>.xlsx`, `cycles_final<client>.xlsx`.
6. À la fin, `lescycles.py` supprime les données du dossier (tables `donnees_signaletiques` et `files`, et les deux balances).

## Organisation des fichiers

| Fichier | Rôle |
|---|---|
| `siteweb/app.py` | Application Flask : comptes utilisateurs, envoi des balances, éditeur Excel, lancement des scripts, suivi, résultats |
| `siteweb/templates/` | Pages HTML (Jinja) et feuille de style |
| `syscohada.py` | Contrôle des balances |
| `compteresultat.py` | Génère le compte de résultat (modèle `compte de resultat.xlsx`) |
| `bilan.py` | Génère le bilan (modèle `maquette.xlsx`) |
| `lescycles.py` | Génère le classeur des cycles (modèle `cycles.xlsx`) |
| `result.json` | Exemple de fichier de constats produit par `syscohada.py` |

Chaque script de génération s'exécute ainsi : `python3 <script>.py <client> [task_id]`.

## Format d'une balance

Une ligne par compte, colonnes fixes :

| A | B | C | D | E | F | G | H |
|---|---|---|---|---|---|---|---|
| Compte | Intitulé | Débit ouverture | Crédit ouverture | Mouvements débit | Mouvements crédit | Solde débit (clôture) | Solde crédit (clôture) |

- `debut(page)` renvoie la première ligne dont la colonne A est un numéro de compte : les lignes d'en-tête sont ignorées.
- `ajouter_des_0(page, start)` remplace par 0 les cellules de montant vides ou contenant du texte.
- Les montants de N-1 sont lus dans les colonnes C/D (ouverture) ou G/H de la balance N-1, selon le script.

## Les scripts en détail

### `syscohada.py` : contrôle des balances
- `ensure_real_excel` convertit un faux fichier Excel (texte tabulé, CSV) en vrai `.xlsx` (`..._converted.xlsx`).
- `verif_compte` supprime les lignes dont le numéro de compte est invalide (par exemple une ligne TOTAL) et les signale.
- `verification` contrôle l'équilibre débit/crédit à l'ouverture (C/D) puis à la clôture (G/H). Une balance de clôture déséquilibrée est bloquante.
- `verification_syscohada` compare chaque numéro de compte au plan SYSCOHADA (suite de `match` par classe, sous-classe puis compte) et détecte
  les numéros non conformes et les soldes anormaux (compte normalement débiteur qui est créditeur, et inversement).
- `intangibilite_compte` vérifie que le solde de clôture de N-1 est égal à celui d'ouverture de N pour les comptes de bilan (classes 1 à 5, hors 13),
  et signale les comptes présents dans une seule balance avec un solde non nul. Pour retrouver un compte dans l'autre balance, la fonction
  relève une fois la ligne de chaque compte dans un dictionnaire (`positions`) au lieu de reparcourir la feuille.
- `verif_soldes` signale un compte qui a à la fois un solde débiteur et un solde créditeur.
- Le résultat est écrit dans `result.json`.

### `compteresultat.py` : compte de résultat
Pour chaque compte des classes 6 à 8, le script ajoute `crédit - débit` à la ligne du modèle qui correspond au début du numéro
(par exemple `601` -> ligne 8, `701` -> ligne 7, `61` -> ligne 24). Colonne G = exercice N, colonne H = exercice N-1.
- compte présent en N et en N-1 : N-1 est pris dans les soldes de clôture de la balance N-1 ;
- compte présent seulement en N : N-1 est pris dans les soldes d'ouverture de la balance N ;
- compte présent seulement en N-1 : N vaut 0.
Il calcule ensuite les sous-totaux : marge commerciale, chiffre d'affaires, excédent brut d'exploitation, résultat d'exploitation,
résultat financier, résultat des activités ordinaires, résultat HAO et résultat net. Les lignes qui ne sont pas des comptes (total, ligne vide) sont ignorées.

### `bilan.py` : bilan
Même principe avec la balance N : chaque compte est placé dans la ligne du modèle de bilan correspondant à son numéro,
avec le solde de clôture (N) et celui d'ouverture (N-1). Les informations du dossier sont lues en base et écrites en en-tête.

### `lescycles.py` : cycles (revue analytique)
Le modèle `cycles.xlsx` contient neuf feuilles (`ws1` à `ws9` : « CP - PRC », Immobilisations, Trésorerie...).
- `etablir_cycles` parcourt les comptes des balances N et N-1. Pour chacun, un `match` sur le numéro choisit la feuille et le repère
  (un intitulé du modèle). Le script insère une ligne sous ce repère (`insert_rows`) et y écrit le compte, l'intitulé, le solde N, le solde N-1,
  l'écart et le pourcentage d'évolution.
- `get_ligne(i, text, col, page)` renvoie la première ligne, à partir de `i`, dont la colonne `col` vaut `text`. Elle sert à retrouver les repères
  et les lignes « TOTAUX : ». Pour ne pas relire la feuille à chaque appel, elle retient les positions :
  - dans les balances, elle relève une fois pour toutes la position de chaque valeur ;
  - dans les feuilles du modèle, elle retient la position des titres et la décale à chaque `insert_rows`, comme le ferait Excel.
- `calculs(feuille)` calcule les écarts, les pourcentages et les totaux de chaque feuille.
- Le classeur est enregistré dans `siteweb/static/`, puis les données du dossier sont supprimées.

## Configuration (fichier `.env`)

Les paramètres sensibles ne sont pas dans le code. Ils sont lus dans l'environnement, ou dans `/home/AthenaBidias/.env` (chargé avec `python-dotenv`) :

```
DB_HOST=...          # serveur MySQL
DB_USER=...          # utilisateur MySQL
DB_PASSWORD=...      # mot de passe MySQL
DB_NAME=...          # nom de la base
SECRET_KEY=...       # clé de session Flask
MAIL_USERNAME=...    # compte d'envoi des mails
MAIL_PASSWORD=...    # mot de passe d'application du compte mail
```

- Installation : `pip install flask flask-mail mysql-connector-python bcrypt openpyxl pandas python-dotenv`
- Le fichier `.env` ne se partage pas. Sur le serveur : `chmod 600 /home/AthenaBidias/.env`.
- Si une variable manque, le programme s'arrête en indiquant son nom.
- Toutes les requêtes SQL utilisent des paramètres (`%s`), ce qui évite les injections SQL.
- Les mots de passe des utilisateurs sont enregistrés hachés avec `bcrypt`.

## Remarques

- Les chemins `/home/AthenaBidias/...` correspondent à l'hébergement PythonAnywhere ; ils sont à adapter pour un autre serveur.
- Les modèles Excel sont lus par intitulé : ne modifiez pas les libellés des lignes repères.
