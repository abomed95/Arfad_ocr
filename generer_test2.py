"""Jeu de test n°2 : documents FICTIFS, mises en page différentes du jeu n°1.

Produit deux dossiers, chacun avec son verite_terrain.json :
  test_factures/  (5 factures avec tableau d'articles, dates d'échéance, TVA, numéros parasites)
  test_admin/     (3 documents administratifs de types nouveaux)
Chaque document existe en PDF numérique, PDF scanné et photo (plus dégradée que le jeu n°1).

Usage : python generer_test2.py
"""
import json
import random
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas

from generer_documents import rasteriser


def fr(n: float, dec: int = 0) -> str:
    """250000 -> '250 000' ; 12400 avec 2 décimales -> '12 400,00'"""
    s = f"{n:,.{dec}f}".replace(",", " ")
    return s.replace(".", ",")


# --------------------------------------------------------------------------- factures
FACTURES = [
    dict(slug="facture_A", fournisseur="SOCIÉTÉ DJIBOUTI TECHNOLOGIES SARL", numero="FA-2026-0412",
         date="15 octobre 2026", echeance="14 novembre 2026", client="Hôtel Les Acacias", devise="FDJ",
         tva=0.10, dec=0, tel="+253 21 35 40 12", rc="RCS 2019-B-0457",
         articles=[("Routeur Wi-Fi professionnel", 4, 85000), ("Câblage réseau (forfait)", 1, 450000),
                   ("Installation et configuration", 1, 460000)]),
    dict(slug="facture_B", fournisseur="Imprimerie Moderne de la Corne", numero="2026/087",
         date="03/11/2026", echeance="03/12/2026", client="École Privée Al Nour", devise="FDJ",
         tva=0.10, dec=0, tel="+253 21 33 91 05", rc="RCS 2015-B-0112",
         articles=[("Cahiers 96 pages", 200, 250), ("Affiches A3", 30, 600), ("Cartes de visite", 1, 19500)]),
    dict(slug="facture_C", fournisseur="Red Sea Trading Co.", numero="INV-5521",
         date="21 septembre 2026", echeance="21 octobre 2026", client="Port Services Djibouti", devise="USD",
         tva=0.20, dec=2, tel="+253 21 31 77 20", rc="RCS 2012-B-0780",
         articles=[("Pièces de rechange grue", 8, 1250.00), ("Transport maritime", 1, 2400.00)]),
    dict(slug="facture_D", fournisseur="Garage Central Balbala", numero="FC-0098",
         date="30/10/2026", echeance="", client="Mohamed Abdi Ali", devise="FDJ",
         tva=0.10, dec=0, tel="+253 77 20 45 61", rc="RCS 2018-B-0933",
         articles=[("Vidange complète", 1, 18000), ("Filtre à huile", 1, 7000), ("Main d'oeuvre", 1, 20000)]),
    # facture de comptoir : pas de client, pas de montant HT
    dict(slug="facture_E", fournisseur="Boulangerie Al Salam", numero="VT-2026-0304",
         date="8 novembre 2026", echeance="", client="", devise="FDJ",
         tva=None, dec=0, tel="+253 77 11 22 33", rc="",
         articles=[("Pain (lot de 40)", 4, 1200), ("Viennoiseries", 20, 100)]),
]


def calculer(f: dict) -> dict:
    ht = sum(q * pu for _, q, pu in f["articles"])
    if f["tva"] is None:
        return {"ht": None, "tva": None, "ttc": ht}
    tva = ht * f["tva"]
    return {"ht": ht, "tva": tva, "ttc": ht + tva}


def facture_pdf(f: dict, chemin: Path) -> None:
    c = canvas.Canvas(str(chemin), pagesize=A4)
    L, H = A4
    t = calculer(f)
    d = f["dec"]
    c.setFont("Helvetica-Bold", 15)
    c.drawString(45, H - 55, f["fournisseur"])
    c.setFont("Helvetica", 9)
    c.drawString(45, H - 70, f"BP 1234 Djibouti - Tél : {f['tel']}" + (f" - {f['rc']}" if f["rc"] else ""))
    c.setFont("Helvetica-Bold", 22)
    c.drawRightString(L - 45, H - 60, "FACTURE")
    c.setFont("Helvetica", 11)
    c.drawRightString(L - 45, H - 82, f"Facture n° {f['numero']}")
    c.drawRightString(L - 45, H - 98, f"Date : {f['date']}")
    if f["echeance"]:
        c.drawRightString(L - 45, H - 114, f"Échéance : {f['echeance']}")
    if f["client"]:
        c.setFont("Helvetica-Bold", 11)
        c.drawString(45, H - 150, "Facturé à :")
        c.setFont("Helvetica", 11)
        c.drawString(45, H - 166, f["client"])
        c.drawString(45, H - 180, "Djibouti")
    y = H - 230
    c.setFont("Helvetica-Bold", 10)
    for x, txt in ((45, "Désignation"), (300, "Qté"), (360, "Prix unitaire"), (470, "Total")):
        c.drawString(x, y, txt)
    c.line(45, y - 4, L - 45, y - 4)
    c.setFont("Helvetica", 10)
    y -= 22
    for des, q, pu in f["articles"]:
        c.drawString(45, y, des)
        c.drawString(300, y, str(q))
        c.drawString(360, y, fr(pu, d))
        c.drawString(470, y, fr(q * pu, d))
        y -= 18
    y -= 20
    c.setFont("Helvetica", 11)
    if t["ht"] is not None:
        c.drawString(330, y, f"Total hors taxe : {fr(t['ht'], d)} {f['devise']}")
        c.drawString(330, y - 18, f"TVA {int(f['tva'] * 100)} % : {fr(t['tva'], d)} {f['devise']}")
        y -= 40
    c.setFont("Helvetica-Bold", 12)
    c.drawString(330, y, f"Total TTC à payer : {fr(t['ttc'], d)} {f['devise']}")
    c.setFont("Helvetica", 9)
    c.drawString(45, 70, "Merci de votre confiance. Paiement par virement ou en espèces.")
    c.showPage()
    c.save()


def verite_facture(f: dict) -> dict:
    t, d = calculer(f), f["dec"]
    return {"numero_facture": f["numero"], "date_facture": f["date"], "fournisseur": f["fournisseur"],
            "client": f["client"], "montant_ht": fr(t["ht"], d) if t["ht"] is not None else "",
            "montant_ttc": fr(t["ttc"], d), "devise": f["devise"]}


# --------------------------------------------------------------------------- administratif
ADMIN = [
    dict(slug="autorisation_absence", organisme="Lycée d'Ali-Sabieh", ville="Ali-Sabieh",
         type_document="AUTORISATION D'ABSENCE", numero="AA/LAS/2026/118", date="9 novembre 2026",
         nom="Kadar Ismaël Houmed", naissance="12/12/1985", objet="Congé exceptionnel de 3 jours",
         corps=["Le Proviseur du Lycée d'Ali-Sabieh autorise", "Monsieur Kadar Ismaël Houmed, né le 12/12/1985,",
                "professeur de physique, à s'absenter pour motif familial.",
                "Durée : Congé exceptionnel de 3 jours, du 10 au 12 novembre 2026."], mise_en_page="gauche"),
    dict(slug="quittance_loyer", organisme="Agence Immobilière Baraka", ville="Djibouti",
         type_document="QUITTANCE DE LOYER", numero="QL-2026-1105", date="05/11/2026",
         nom="Sagal Hassan Dirir", naissance="", objet="Loyer du mois d'octobre 2026",
         corps=["Reçu de Madame Sagal Hassan Dirir la somme de 65 000 FDJ", "au titre du : Loyer du mois d'octobre 2026",
                "pour le logement situé au quartier 4, Djibouti.", "Cette quittance annule tous les reçus précédents."],
         mise_en_page="centre"),
    dict(slug="attestation_stage", organisme="Télécom Horizon", ville="Djibouti",
         type_document="ATTESTATION DE STAGE", numero="ST/2026/033", date="17 août 2026",
         nom="Nasra Omar Bouh", naissance="30/04/2001", objet="Stage de 2 mois en analyse de données",
         corps=["Nous attestons que Mademoiselle Nasra Omar Bouh, née le 30/04/2001,",
                "a effectué un Stage de 2 mois en analyse de données",
                "au sein de notre direction informatique, du 15 juin au 15 août 2026.",
                "Son travail a donné entière satisfaction."], mise_en_page="gauche"),
]


def admin_pdf(a: dict, chemin: Path) -> None:
    c = canvas.Canvas(str(chemin), pagesize=A4)
    L, H = A4
    centre = a["mise_en_page"] == "centre"
    c.setFont("Helvetica-Bold", 13)
    (c.drawCentredString(L / 2, H - 55, a["organisme"]) if centre else c.drawString(50, H - 55, a["organisme"]))
    c.setFont("Helvetica", 10)
    c.drawString(50, H - 90, f"Réf : {a['numero']}")
    c.drawRightString(L - 50, H - 90, f"{a['ville']}, le {a['date']}")
    c.setFont("Helvetica-Bold", 17)
    c.drawCentredString(L / 2, H - 160, a["type_document"])
    c.setFont("Helvetica", 12)
    y = H - 220
    for ligne in a["corps"]:
        c.drawString(60, y, ligne)
        y -= 26
    c.drawString(60, 130, "Pour servir et valoir ce que de droit.")
    c.drawString(60, 110, "Cachet et signature")
    c.showPage()
    c.save()


def verite_admin(a: dict) -> dict:
    return {"type_document": a["type_document"], "numero_reference": a["numero"], "date_document": a["date"],
            "nom_complet": a["nom"], "date_naissance": a["naissance"], "organisme_emetteur": a["organisme"],
            "ville": a["ville"], "objet_ou_fonction": a["objet"]}


# --------------------------------------------------------------------------- dégradation
def degrader_fort(img: Image.Image, rng: random.Random) -> Image.Image:
    """Photo de mauvaise qualité : rotation, flou, bruit, ombre en dégradé et un trait de pliure."""
    img = img.rotate(rng.uniform(-3.0, 3.0), expand=True, fillcolor=255, resample=Image.BICUBIC)
    w, h = img.size
    ombre = Image.linear_gradient("L").resize((w, h)).rotate(rng.choice([0, 90, 180, 270]))
    img = Image.blend(img, ombre, 0.18)
    ImageDraw.Draw(img).line([(0, h * 0.55), (w, h * 0.55 + rng.randint(-6, 6))], fill=170, width=2)
    img = img.filter(ImageFilter.GaussianBlur(radius=1.0))
    img = Image.blend(img, Image.effect_noise(img.size, 20), 0.15)
    return img.point(lambda p: int(p * 0.88 + 18))


def declinaisons(pdf_num: Path, rng: random.Random) -> None:
    base = pdf_num.name.replace("_numerique.pdf", "")
    d = pdf_num.parent
    degrader_fort(rasteriser(pdf_num, 150), rng).convert("RGB").save(d / f"{base}_scan.pdf", "PDF", resolution=150)
    degrader_fort(rasteriser(pdf_num, 130), rng).save(d / f"{base}_photo.png")


def main() -> None:
    rng = random.Random(7)
    for dossier, docs, fabriquer, verite_fn in (
            ("test_factures", FACTURES, facture_pdf, verite_facture),
            ("test_admin", ADMIN, admin_pdf, verite_admin)):
        sortie = Path(dossier)
        sortie.mkdir(exist_ok=True)
        verite = {}
        for doc in docs:
            pdf = sortie / f"{doc['slug']}_numerique.pdf"
            fabriquer(doc, pdf)
            declinaisons(pdf, rng)
            for suffixe in ("numerique.pdf", "scan.pdf", "photo.png"):
                verite[f"{doc['slug']}_{suffixe}"] = verite_fn(doc)
        (sortie / "verite_terrain.json").write_text(json.dumps(verite, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"{dossier}: {len(verite)} fichiers")


if __name__ == "__main__":
    main()
