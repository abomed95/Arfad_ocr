"""Génère des documents administratifs FICTIFS pour tester l'agent.

Chaque document est produit en 3 formats :
  - *_numerique.pdf : PDF avec texte sélectionnable
  - *_scan.pdf      : PDF qui ne contient qu'une image (comme un vrai scan)
  - *_photo.png     : image légèrement penchée, bruitée (comme une photo/scan de mauvaise qualité)

Et un fichier verite_terrain.json avec les bonnes réponses, pour mesurer la précision.
Toutes les personnes, numéros et organismes sont inventés.

Usage : python generer_documents.py ./documents_test
"""
import json
import random
import sys
from pathlib import Path

import pypdfium2 as pdfium
from PIL import Image, ImageFilter
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas

# Données entièrement inventées
DOCS = [
    {
        "slug": "attestation_travail_01",
        "type_document": "Attestation de travail",
        "numero_reference": "AT/2026/0147",
        "date_document": "12 mars 2026",
        "nom_complet": "Hassan Omar Warsama",
        "date_naissance": "03/05/1991",
        "organisme_emetteur": "Société Corne Logistique SARL",
        "ville": "Djibouti",
        "objet_ou_fonction": "Gestionnaire de stock",
        "corps": [
            "Nous soussignés, Société Corne Logistique SARL, attestons que",
            "Monsieur Hassan Omar Warsama, né le 03/05/1991,",
            "est employé au sein de notre entreprise en qualité de",
            "Gestionnaire de stock depuis le 01 septembre 2021.",
            "La présente attestation est délivrée pour servir et valoir ce que de droit.",
        ],
    },
    {
        "slug": "certificat_residence_01",
        "type_document": "Certificat de résidence",
        "numero_reference": "CR-2026-0583",
        "date_document": "28 janvier 2026",
        "nom_complet": "Amina Idriss Farah",
        "date_naissance": "17/11/1988",
        "organisme_emetteur": "Mairie de Balbala",
        "ville": "Balbala",
        "objet_ou_fonction": "quartier Hayableh",
        "corps": [
            "Le Maire de la commune de Balbala certifie que",
            "Madame Amina Idriss Farah, née le 17/11/1988,",
            "réside effectivement au quartier Hayableh, Balbala.",
            "Le présent certificat est établi à la demande de l'intéressée.",
        ],
    },
    {
        "slug": "facture_proforma_01",
        "type_document": "Facture proforma",
        "numero_reference": "PF-2026-0092",
        "date_document": "05/02/2026",
        "nom_complet": "Ismaël Daher Abdillahi",
        "date_naissance": "",
        "organisme_emetteur": "Atelier Numérique du Golfe",
        "ville": "Djibouti",
        "objet_ou_fonction": "Maintenance de 5 ordinateurs",
        "corps": [
            "Client : Ismaël Daher Abdillahi",
            "Prestation : Maintenance de 5 ordinateurs",
            "Montant hors taxe : 250 000 FDJ",
            "Validité de l'offre : 30 jours.",
        ],
    },
    {
        "slug": "convocation_01",
        "type_document": "Convocation",
        "numero_reference": "CONV/DRH/0215",
        "date_document": "19 octobre 2026",
        "nom_complet": "Fatouma Ali Mohamed",
        "date_naissance": "22/08/1995",
        "organisme_emetteur": "Direction des Ressources Humaines",
        "ville": "Djibouti",
        "objet_ou_fonction": "Entretien de recrutement",
        "corps": [
            "Madame Fatouma Ali Mohamed, née le 22/08/1995,",
            "est convoquée pour un entretien de recrutement",
            "le 26 octobre 2026 à 09h00, salle 3.",
            "Merci de vous munir d'une pièce d'identité.",
        ],
    },
    {
        "slug": "attestation_scolarite_01",
        "type_document": "Attestation de scolarité",
        "numero_reference": "AS/LY/2026/0420",
        "date_document": "02 novembre 2026",
        "nom_complet": "Yasmine Mahdi Houssein",
        "date_naissance": "09/01/2008",
        "organisme_emetteur": "Lycée de Tadjourah",
        "ville": "Tadjourah",
        "objet_ou_fonction": "Classe de Terminale S",
        "corps": [
            "Le Proviseur du Lycée de Tadjourah atteste que",
            "l'élève Yasmine Mahdi Houssein, née le 09/01/2008,",
            "est régulièrement inscrite en classe de Terminale S",
            "pour l'année scolaire 2026-2027.",
        ],
    },
    {
        "slug": "bon_commande_01",
        "type_document": "Bon de commande",
        "numero_reference": "BC-2026-1178",
        "date_document": "14/09/2026",
        "nom_complet": "Moussa Robleh Ahmed",
        "date_naissance": "",
        "organisme_emetteur": "Entreprise Horizon Services",
        "ville": "Djibouti",
        "objet_ou_fonction": "Fournitures de bureau",
        "corps": [
            "Commande passée par : Moussa Robleh Ahmed",
            "Objet : Fournitures de bureau",
            "Quantité : 40 lots   Total : 180 000 FDJ",
            "Livraison sous 10 jours ouvrés.",
        ],
    },
]


def pdf_numerique(doc: dict, chemin: Path) -> None:
    c = canvas.Canvas(str(chemin), pagesize=A4)
    larg, haut = A4
    c.setFont("Helvetica-Bold", 14)
    c.drawString(50, haut - 60, doc["organisme_emetteur"].upper())
    c.setFont("Helvetica", 10)
    c.drawString(50, haut - 76, "République de Djibouti - Document fictif de test")
    c.setFont("Helvetica", 11)
    c.drawString(50, haut - 110, f"N° {doc['numero_reference']}")
    c.drawRightString(larg - 50, haut - 110, f"{doc['ville']}, le {doc['date_document']}")
    c.setFont("Helvetica-Bold", 16)
    c.drawCentredString(larg / 2, haut - 170, doc["type_document"].upper())
    c.setFont("Helvetica", 12)
    y = haut - 230
    for ligne in doc["corps"]:
        c.drawString(60, y, ligne)
        y -= 24
    c.drawString(60, 120, "Le responsable")
    c.drawString(60, 100, "(signature et cachet)")
    c.showPage()
    c.save()


def rasteriser(chemin_pdf: Path, dpi: int = 200) -> Image.Image:
    page = pdfium.PdfDocument(str(chemin_pdf))[0]
    return page.render(scale=dpi / 72).to_pil().convert("L")


def degrader(img: Image.Image, rng: random.Random) -> Image.Image:
    """Imite un scan ou une photo : rotation légère, flou, bruit, contraste faible."""
    img = img.rotate(rng.uniform(-2.0, 2.0), expand=True, fillcolor=255, resample=Image.BICUBIC)
    img = img.filter(ImageFilter.GaussianBlur(radius=0.8))
    bruit = Image.effect_noise(img.size, 18)
    img = Image.blend(img, bruit, 0.12)
    return img.point(lambda p: int(p * 0.9 + 15))


def main(sortie: Path) -> None:
    sortie.mkdir(parents=True, exist_ok=True)
    rng = random.Random(42)
    verite = {}
    champs = ["type_document", "numero_reference", "date_document", "nom_complet",
              "date_naissance", "organisme_emetteur", "ville", "objet_ou_fonction"]
    for doc in DOCS:
        base = sortie / doc["slug"]
        pdf_num = base.with_name(base.name + "_numerique.pdf")
        pdf_numerique(doc, pdf_num)

        img = degrader(rasteriser(pdf_num), rng)
        scan_pdf = base.with_name(base.name + "_scan.pdf")
        img.convert("RGB").save(scan_pdf, "PDF", resolution=200)

        img2 = degrader(rasteriser(pdf_num, dpi=150), rng)
        photo = base.with_name(base.name + "_photo.png")
        img2.save(photo)

        attendu = {k: doc[k] for k in champs}
        for f in (pdf_num, scan_pdf, photo):
            verite[f.name] = attendu
    (sortie / "verite_terrain.json").write_text(
        json.dumps(verite, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"{len(verite)} fichiers générés dans {sortie}")


if __name__ == "__main__":
    main(Path(sys.argv[1] if len(sys.argv) > 1 else "documents_test"))
