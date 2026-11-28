# Jeu de test n°2 (documents fictifs)

> Les dossiers de test ne sont pas versionnés : recrée-les avec `python generer_documents.py documents_test` (jeu n°1) et `python generer_test2.py` (jeu n°2, dossiers `test_factures` et `test_admin`).

Dossiers à copier dans `C:\Arfad_ocr` :
- `test_factures/` : 5 factures x 3 formats = 15 fichiers (profil `facture`)
- `test_admin/`    : 3 documents administratifs de types nouveaux x 3 formats = 9 fichiers (profil `administratif`)

Formats : `_numerique.pdf` (texte), `_scan.pdf` (image dans un PDF), `_photo.png` (penchée, ombrée, bruitée, pliure).

Ces documents n'ont PAS servi à régler l'agent : c'est une mesure plus honnête que le jeu n°1.

## Commandes (environnement .venv actif, Ollama lancé)

```powershell
cd C:\Arfad_ocr

# 1) Mesure de précision
python evaluer.py test_factures --profil facture --modele qwen3:8b
python evaluer.py test_admin --modele qwen3:8b

# 2) Voir l'Excel produit
python agent.py test_factures --profil facture --sortie test_factures.xlsx --detail
start test_factures.xlsx
```

Relance la même commande `agent.py` : rien ne doit être ajouté (déjà enregistré).

## Pièges volontairement présents

- Factures : tableau d'articles (prix unitaires qui ressemblent à des totaux), date d'échéance à côté de la date de
  facture, TVA, numéros de téléphone et de registre de commerce, montants avec virgule (`12 400,00`), devise USD.
- `facture_D` : pas de date d'échéance. `facture_E` : facture de comptoir, **sans client et sans montant HT**
  (les bonnes réponses sont vides : l'agent ne doit rien inventer).
- `quittance_loyer` : pas de date de naissance (réponse attendue vide).
- `quittance_loyer_photo.png` : l'OCR lit « Diri » au lieu de « Dirir » : une erreur d'OCR réaliste.

## À noter

- Les chiffres de précision comptent des **champs**, pas des documents.
- Les lignes `ERREUR NON SIGNALÉE` sont les plus importantes : ce sont les erreurs que l'Excel ne met pas en orange.
- Compare `qwen3:8b` et `qwen3:4b`, et regarde l'écart entre `numerique`, `scan` et `photo`.
