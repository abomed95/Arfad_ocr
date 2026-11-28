# Agent local d'extraction de documents vers Excel

100 % local : Tesseract (OCR) + Ollama (qwen3) + Python. Aucune donnée ne sort de la machine.
Tu choisis les champs à extraire ; l'agent les range dans un Excel, une ligne par document.

## Installation (Windows)

1. Python 3.11+, Ollama et `ollama pull qwen3:8b` (ou `qwen3:4b` pour un PC plus léger).
2. Tesseract (installateur UB Mannheim) avec **French** et **Arabic**. Si son dossier n'est pas dans
   le PATH, l'agent le retrouve tout seul dans `C:\Program Files\Tesseract-OCR`.
3. Dépendances :

```powershell
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

## Utilisation

```powershell
# Profil par défaut (documents administratifs)
python agent.py documents_test

# Un profil du dossier profils/ (ex. factures), vers un autre Excel
python agent.py .\factures --profil facture --sortie factures.xlsx

# Tes propres champs, sans écrire de fichier
python agent.py .\scans --champs "numero_bl:texte:Numéro du bon de livraison; poids:nombre:Poids total en kg; date_bl:date:Date de livraison; observation?:texte:Remarque éventuelle"

# Garder ces champs pour la prochaine fois
python agent.py .\scans --champs "..." --enregistrer-profil bon_livraison
python agent.py .\scans --profil bon_livraison --sortie bons.xlsx
```

Format de `--champs` : `nom:type:description` séparés par `;`.
- `type` : `texte`, `date` ou `nombre` (facultatif, `texte` par défaut).
- La **description** est le levier le plus important : plus elle est précise (« montant TTC, pas le HT »),
  meilleure est l'extraction.
- `nom?` : champ optionnel (pas d'alerte orange s'il est vide). Sans `?`, un champ vide est signalé.

Dans un profil JSON, un champ peut avoir `"contexte": ["hors taxe", "ht"]` : la valeur doit alors se trouver
sur la même ligne que l'un de ces mots, sinon elle est signalée en orange. C'est le filet contre les valeurs
prises au mauvais endroit (ex. total TTC mis dans le champ HT). Si le libellé est sur une autre ligne que le
montant (tableaux), la cellule peut être signalée à tort : c'est une alerte de relecture, pas une erreur.
`exemples` permet de donner plusieurs exemples, dont un cas où un champ est absent.

Un profil peut aussi être un fichier JSON (voir `profils/administratif.json`) ; il accepte un **exemple**
(`exemple_texte` + `exemple_json`) qui améliore nettement la précision.

## Ce que fait l'Excel

- **Ajout à la suite** : chaque lancement ajoute des lignes ; rien n'est écrasé.
- **Pas de doublons** : un fichier déjà enregistré (même contenu) est ignoré. `--forcer` pour le retraiter.
  Les fichiers en erreur sont retentés automatiquement au lancement suivant.
- Dates enregistrées comme de **vraies dates** Excel, montants comme de **vrais nombres** (filtres et sommes OK).
- Cellules **orange** : valeur à vérifier (absente du texte lu, champ essentiel vide, date ou nombre illisible).
  Cellule **rouge** : le fichier n'a pas pu être traité.
- Si l'Excel est ouvert, les résultats vont dans un fichier de secours horodaté (rien n'est perdu).
- Un même fichier Excel va avec un même profil : si les colonnes changent, l'agent le dit et s'arrête.

## Mesurer la précision

```powershell
python evaluer.py documents_test --modele qwen3:8b
python evaluer.py .\mes_factures --profil facture
```

Il faut un `verite_terrain.json` dans le dossier (nom du fichier -> valeurs attendues). Seuls les champs
listés sont évalués. Mesure toujours sur de vrais documents avant de promettre une précision à un client.

## Limites connues

- Les **tableaux** (lignes d'articles) ne sont pas gérés : un champ = une valeur par document.
- Un document avec **plusieurs factures ou plusieurs pages utiles** : le texte est tronqué à 6000 caractères.
- Un **nouveau jeu de champs** n'a pas d'exemple : mesure-le avec `evaluer.py` et ajoute un exemple au profil
  si la précision est faible.
- Le contrôle orange ne détecte pas une valeur **présente mais mal attribuée** (ex. HT pris pour TTC) :
  seule la relecture humaine ou `evaluer.py` la révèle.
- Qualité de l'OCR : scan flou, penché ou manuscrit = résultats dégradés. Somali et afar non gérés par défaut.
- `profils/facture.json` est un point de départ non testé sur de vrais documents.

## Licences des briques

Ollama, pydantic, openpyxl, pdfplumber, pypdfium2 (Apache/BSD/MIT), Tesseract, pytesseract (Apache 2.0),
reportlab (BSD), Pillow (HPND), qwen3 (Apache 2.0). Aucune brique AGPL/GPL embarquée.
