"""Agent local d'extraction de données de documents vers Excel.

Tu choisis les champs à extraire (profil JSON ou option --champs). L'agent lit le document
(PDF numérique, PDF scanné, image), fait extraire les champs par un LLM local (Ollama),
les contrôle, puis AJOUTE une ligne par document dans un fichier Excel.
Tout est local : aucune donnée ne sort de la machine.

Exemples :
  python agent.py ./documents_test
  python agent.py ./factures --profil facture --sortie factures.xlsx
  python agent.py ./scans --champs "numero_bl:texte:Numéro du bon de livraison; poids:nombre:Poids total en kg; date_bl:date:Date de livraison"
"""
import argparse
import hashlib
import json
import re
import shutil
import sys
import time
import unicodedata
from datetime import date, datetime
from pathlib import Path

import ollama
import pdfplumber
import pypdfium2 as pdfium
import pytesseract
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from PIL import Image, ImageOps
from pydantic import BaseModel, Field, create_model

EXTENSIONS = {".pdf", ".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp"}
SEUIL_TEXTE_PDF = 40          # en dessous, le PDF est considéré comme un scan -> OCR
DOSSIER_PROFILS = Path(__file__).resolve().parent / "profils"
TYPES = ("texte", "date", "nombre")
RESERVES = {"date_traitement", "fichier", "statut", "champs_a_verifier",
            "methode", "duree_s", "empreinte"}
NOM_FEUILLE = "Extraction"
FORMAT_DATE_EXCEL = "DD/MM/YYYY"

# Si Tesseract est installé mais absent du PATH Windows, on le retrouve tout seul.
if shutil.which("tesseract") is None:
    for _p in (r"C:\Program Files\Tesseract-OCR\tesseract.exe",
               r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe"):
        if Path(_p).exists():
            pytesseract.pytesseract.tesseract_cmd = _p
            break


# --------------------------------------------------------------------------
# 1. Profils : la liste des champs que l'utilisateur veut extraire
# --------------------------------------------------------------------------
class Champ(BaseModel):
    nom: str
    description: str
    type: str = "texte"          # texte | date | nombre
    essentiel: bool = True       # si vide dans le résultat -> signalé en orange
    # Mots qui doivent figurer sur la MÊME ligne que la valeur dans le document (ex. ["hors taxe", "ht"]).
    # Sinon la valeur est signalée en orange : filet contre les valeurs prises au mauvais endroit.
    contexte: list[str] = []


class Profil(BaseModel):
    nom: str = "Personnalisé"
    type_documents: str = ""
    champs: list[Champ]
    exemple_texte: str | None = None     # un exemple (texte -> JSON) aide beaucoup le modèle
    exemple_json: dict | None = None
    # Plusieurs exemples possibles : [{"texte": "...", "json": {...}}]. Utile pour montrer
    # un cas où un champ est absent (le modèle apprend à laisser vide).
    exemples: list[dict] = []

    def tous_exemples(self) -> list[tuple[str, dict]]:
        out = [(e["texte"], e["json"]) for e in self.exemples]
        if self.exemple_texte and self.exemple_json:
            out.insert(0, (self.exemple_texte, self.exemple_json))
        return out

    @property
    def noms(self) -> list[str]:
        return [c.nom for c in self.champs]

    def champs_de_type(self, t: str) -> set[str]:
        return {c.nom for c in self.champs if c.type == t}

    def modele_llm(self) -> type[BaseModel]:
        """Schéma envoyé à Ollama. Tout est obligatoire et en texte : le modèle recopie,
        Python convertit ensuite les dates et les nombres."""
        return create_model("Extraction", **{
            c.nom: (str, Field(description=c.description)) for c in self.champs})


def slug(texte: str) -> str:
    s = unicodedata.normalize("NFKD", texte)
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"[^a-z0-9]+", "_", s.lower()).strip("_")


def valider_profil(p: Profil) -> Profil:
    vus = set()
    for c in p.champs:
        if not re.fullmatch(r"[a-z][a-z0-9_]*", c.nom):
            raise ValueError(f"Nom de champ invalide : {c.nom!r} (lettres minuscules, chiffres, _)")
        if c.nom in RESERVES:
            raise ValueError(f"Nom de champ réservé : {c.nom!r}")
        if c.nom in vus:
            raise ValueError(f"Champ en double : {c.nom!r}")
        if c.type not in TYPES:
            raise ValueError(f"Type inconnu pour {c.nom!r} : {c.type!r} (attendu : {', '.join(TYPES)})")
        vus.add(c.nom)
    if not p.champs:
        raise ValueError("Le profil ne contient aucun champ.")
    return p


def profil_depuis_texte(spec: str) -> Profil:
    """Format : 'nom[?]:type:description ; nom2:type:description'
    Un '?' après le nom rend le champ optionnel. Le type et la description sont facultatifs."""
    champs = []
    for morceau in spec.split(";"):
        if not morceau.strip():
            continue
        parts = [x.strip() for x in morceau.split(":", 2)]
        nom_brut = parts[0]
        essentiel = not nom_brut.endswith("?")
        nom = slug(nom_brut.rstrip("?"))
        type_ = "texte"
        desc = nom_brut.rstrip("?")
        if len(parts) == 2:
            if parts[1].lower() in TYPES:
                type_ = parts[1].lower()
            else:
                desc = parts[1]
        elif len(parts) == 3:
            type_ = parts[1].lower() or "texte"
            desc = parts[2] or desc
        champs.append(Champ(nom=nom, description=desc, type=type_, essentiel=essentiel))
    return valider_profil(Profil(champs=champs))


def charger_profil(ref: str) -> Profil:
    chemin = Path(ref)
    if not chemin.suffix:
        chemin = DOSSIER_PROFILS / f"{ref}.json"
    if not chemin.exists():
        dispo = ", ".join(sorted(p.stem for p in DOSSIER_PROFILS.glob("*.json")))
        raise FileNotFoundError(f"Profil introuvable : {ref} (profils disponibles : {dispo})")
    return valider_profil(Profil.model_validate_json(chemin.read_text(encoding="utf-8")))


def profil_defaut() -> Profil:
    return charger_profil("administratif")


# --------------------------------------------------------------------------
# 2. Lecture du fichier -> texte
# --------------------------------------------------------------------------
def langues_ocr() -> str:
    try:
        dispo = set(pytesseract.get_languages(config=""))
    except pytesseract.TesseractNotFoundError:
        print("Tesseract absent : seuls les PDF numériques seront traités.")
        return "eng"
    voulues = [l for l in ("fra", "eng", "ara") if l in dispo]
    return "+".join(voulues) if voulues else "eng"


def preparer_image(img: Image.Image) -> Image.Image:
    """Prétraitement simple : niveaux de gris, contraste, taille suffisante pour l'OCR."""
    img = ImageOps.exif_transpose(img).convert("L")
    img = ImageOps.autocontrast(img)
    if min(img.size) < 1500:
        facteur = 1500 / min(img.size)
        img = img.resize((int(img.width * facteur), int(img.height * facteur)), Image.LANCZOS)
    return img


def ocr_image(img: Image.Image, langues: str) -> str:
    return pytesseract.image_to_string(preparer_image(img), lang=langues, config="--psm 6")


def lire_fichier(chemin: Path, langues: str) -> tuple[str, str]:
    """Retourne (texte, méthode) où méthode = 'pdf_texte', 'pdf_ocr' ou 'image_ocr'."""
    if chemin.suffix.lower() == ".pdf":
        with pdfplumber.open(chemin) as pdf:
            texte = "\n".join((p.extract_text() or "") for p in pdf.pages)
        if len(texte.strip()) >= SEUIL_TEXTE_PDF:
            return texte, "pdf_texte"
        doc = pdfium.PdfDocument(str(chemin))
        pages = [doc[i].render(scale=300 / 72).to_pil() for i in range(len(doc))]
        return "\n".join(ocr_image(p, langues) for p in pages), "pdf_ocr"
    return ocr_image(Image.open(chemin), langues), "image_ocr"


# --------------------------------------------------------------------------
# 3. Extraction par le LLM
# --------------------------------------------------------------------------
def consigne(profil: Profil) -> str:
    genre = f" {profil.type_documents}" if profil.type_documents else ""
    return (
        f"Tu extrais des champs d'un document{genre} (texte issu d'un PDF ou d'un OCR, "
        "il peut contenir des erreurs). Remplis TOUS les champs que tu trouves dans le texte. "
        "Recopie chaque valeur exactement comme elle est écrite, sans la reformuler et sans "
        "convertir les dates ni les montants. Mets une chaîne vide \"\" seulement si "
        "l'information est vraiment absente du texte. N'invente jamais de valeur. "
        "Réponds uniquement avec le JSON demandé."
    )


def extraire(texte: str, modele: str, profil: Profil) -> dict[str, str]:
    schema = profil.modele_llm()
    messages = [{"role": "system", "content": consigne(profil)}]
    for ex_texte, ex_json in profil.tous_exemples():
        messages += [
            {"role": "user", "content": ex_texte},
            {"role": "assistant", "content": json.dumps(ex_json, ensure_ascii=False)},
        ]
    messages.append({"role": "user", "content": texte[:6000]})
    derniere = None
    for tentative, temperature in enumerate((0, 0.3)):   # 2e essai si le JSON est invalide
        try:
            r = ollama.chat(
                model=modele,
                messages=messages,
                format=schema.model_json_schema(),
                think=False,            # pas de mode raisonnement : plus rapide, JSON propre
                keep_alive="30m",       # garde le modèle en VRAM pendant un lot
                options={"temperature": temperature, "num_ctx": 4096},
            )
            obj = schema.model_validate_json(r.message.content)
            return {k: (v or "").strip() for k, v in obj.model_dump().items()}
        except ValueError as e:   # ValidationError et JSON invalide héritent de ValueError
            derniere = e
    raise ValueError(f"réponse du modèle invalide après 2 essais : {derniere}")


# --------------------------------------------------------------------------
# 4. Normalisation et contrôles (faits en Python, pas par le LLM)
# --------------------------------------------------------------------------
def normaliser(s: str) -> str:
    s = unicodedata.normalize("NFKD", s)
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"[^a-z0-9]", "", s.lower())


MOIS = {"janvier": 1, "fevrier": 2, "mars": 3, "avril": 4, "mai": 5, "juin": 6,
        "juillet": 7, "aout": 8, "septembre": 9, "octobre": 10, "novembre": 11, "decembre": 12}


def date_iso(valeur: str | None) -> str | None:
    """'12 mars 2026' ou '03/05/1991' -> '2026-03-12'. None si illisible."""
    if not valeur:
        return None
    v = unicodedata.normalize("NFKD", valeur.lower())
    v = "".join(c for c in v if not unicodedata.combining(c)).strip()
    m = re.search(r"(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{4})", v)
    if m:
        j, mo, a = map(int, m.groups())
    else:
        m = re.search(r"(\d{1,2})(?:er)?\s+([a-z]+)\s+(\d{4})", v)
        if not m or m.group(2) not in MOIS:
            return None
        j, mo, a = int(m.group(1)), MOIS[m.group(2)], int(m.group(3))
    try:
        return date(a, mo, j).isoformat()
    except ValueError:
        return None


def nombre_vers_float(valeur: str | None) -> float | None:
    """'250 000 FDJ' -> 250000.0 ; '1.250,50' -> 1250.5 ; '1,5' -> 1.5. None si illisible."""
    if not valeur:
        return None
    m = re.search(r"\d(?:[\d \u00a0\u202f.,]*\d)?", valeur)
    if not m:
        return None
    s = re.sub(r"[ \u00a0\u202f]", "", m.group(0))
    if "," in s and "." in s:                       # le dernier séparateur est la décimale
        dec = "," if s.rfind(",") > s.rfind(".") else "."
        mil = "." if dec == "," else ","
        s = s.replace(mil, "").replace(dec, ".")
    elif "," in s:
        s = s.replace(",", ".") if re.fullmatch(r"\d+,\d{1,2}", s) else s.replace(",", "")
    elif "." in s:
        s = s if re.fullmatch(r"\d+\.\d{1,2}", s) else s.replace(".", "")
    try:
        return float(s)
    except ValueError:
        return None


def _plat(s: str) -> str:
    """minuscules, sans accents, espaces uniques."""
    s = unicodedata.normalize("NFKD", s.lower())
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", s)


def contexte_ok(valeur: str, mots: list[str], texte: str) -> bool:
    """Vrai si, sur une ligne contenant la valeur, l'un des mots du contexte est présent.
    Si la valeur n'est sur aucune ligne entière (coupée par l'OCR), on ne peut pas juger : vrai."""
    cible = normaliser(valeur)
    motifs = [re.compile(r"(?<![a-z0-9])" + re.escape(_plat(m)) + r"(?![a-z0-9])") for m in mots]
    trouvee = False
    for ligne in texte.splitlines():
        if cible in normaliser(ligne):
            trouvee = True
            if any(p.search(_plat(ligne)) for p in motifs):
                return True
    return not trouvee


def champs_douteux(valeurs: dict[str, str], profil: Profil, texte: str) -> list[str]:
    """Un champ est douteux si : il est vide alors qu'il est essentiel, sa valeur n'apparaît pas
    dans le texte lu (risque d'invention), une date / un nombre est illisible, ou la valeur
    n'est pas accompagnée de son mot-clé (ex. « hors taxe » pour un montant HT)."""
    ref = normaliser(texte)
    douteux = []
    for c in profil.champs:
        val = valeurs.get(c.nom) or ""
        if not val:
            if c.essentiel:
                douteux.append(c.nom)
        elif normaliser(val) not in ref:
            douteux.append(c.nom)
        elif c.type == "date" and date_iso(val) is None:
            douteux.append(c.nom)
        elif c.type == "nombre" and nombre_vers_float(val) is None:
            douteux.append(c.nom)
        elif c.contexte and not contexte_ok(val, c.contexte, texte):
            douteux.append(c.nom)
    return douteux


# --------------------------------------------------------------------------
# 5. Traitement d'un fichier
# --------------------------------------------------------------------------
def empreinte(chemin: Path) -> str:
    h = hashlib.sha256()
    with open(chemin, "rb") as f:
        for bloc in iter(lambda: f.read(1 << 20), b""):
            h.update(bloc)
    return h.hexdigest()[:16]


def traiter(chemin: Path, modele: str, langues: str, profil: Profil | None = None) -> dict:
    profil = profil or profil_defaut()
    debut = time.perf_counter()
    ligne = {"fichier": chemin.name, "empreinte": empreinte(chemin), "methode": None,
             "duree_s": None, "champs_a_verifier": "", "statut": "ok"}
    try:
        texte, ligne["methode"] = lire_fichier(chemin, langues)
        if len(texte.strip()) < 10:
            raise ValueError("aucun texte lisible (scan vide ou trop flou)")
        valeurs = extraire(texte, modele, profil)
        for nom in profil.noms:
            ligne[nom] = valeurs.get(nom) or None
        douteux = champs_douteux(valeurs, profil, texte)
        ligne["champs_a_verifier"] = ", ".join(douteux)
        if douteux:
            ligne["statut"] = "a_verifier"
    except Exception as e:  # on n'arrête jamais le lot à cause d'un fichier
        ligne["statut"] = "erreur"
        ligne["champs_a_verifier"] = str(e)[:200]
    ligne["duree_s"] = round(time.perf_counter() - debut, 1)
    return ligne


# --------------------------------------------------------------------------
# 6. Excel : on AJOUTE à la suite, sans écraser ce qui existe
# --------------------------------------------------------------------------
def colonnes(profil: Profil) -> list[str]:
    return (["date_traitement", "fichier"] + profil.noms
            + ["statut", "champs_a_verifier", "methode", "duree_s", "empreinte"])


class ExcelIncompatible(Exception):
    pass


def deja_traites(sortie: Path) -> set[str]:
    """Empreintes des fichiers déjà enregistrés avec succès (les erreurs sont retentées)."""
    if not sortie.exists():
        return set()
    try:
        ws = load_workbook(sortie, read_only=True)[NOM_FEUILLE]
    except (KeyError, PermissionError, OSError):
        return set()
    lignes = ws.iter_rows(values_only=True)
    entete = next(lignes, None)
    if not entete or "empreinte" not in entete or "statut" not in entete:
        return set()
    i_emp, i_stat = entete.index("empreinte"), entete.index("statut")
    return {r[i_emp] for r in lignes if r[i_emp] and r[i_stat] != "erreur"}


def valeur_excel(brut: str | None, type_: str):
    """Valeur typée pour la cellule : vraie date, vrai nombre, sinon texte tel quel."""
    if not brut:
        return None
    if type_ == "date":
        iso = date_iso(brut)
        return date.fromisoformat(iso) if iso else brut
    if type_ == "nombre":
        n = nombre_vers_float(brut)
        if n is None:
            return brut
        return int(n) if n == int(n) else n
    return brut


def exporter_excel(lignes: list[dict], sortie: Path, profil: Profil) -> Path:
    cols = colonnes(profil)
    if sortie.exists():
        wb = load_workbook(sortie)
        if NOM_FEUILLE not in wb.sheetnames:
            raise ExcelIncompatible(f"{sortie.name} n'a pas de feuille « {NOM_FEUILLE} ».")
        ws = wb[NOM_FEUILLE]
        entete = [c.value for c in ws[1]]
        if entete != cols:
            raise ExcelIncompatible(
                f"Les colonnes de {sortie.name} ne correspondent pas au profil « {profil.nom} ». "
                "Utilise un autre nom de fichier avec --sortie, ou le même profil que la première fois.")
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = NOM_FEUILLE
        ws.append(cols)
        for c in ws[1]:
            c.font = Font(bold=True)
        ws.freeze_panes = "A2"

    orange = PatternFill("solid", fgColor="FFD9A0")
    rouge = PatternFill("solid", fgColor="F4B6B6")
    types = {c.nom: c.type for c in profil.champs}
    maintenant = datetime.now().replace(microsecond=0)
    for l in lignes:
        ligne_excel = []
        for nom in cols:
            if nom == "date_traitement":
                ligne_excel.append(maintenant)
            elif nom in types:
                ligne_excel.append(valeur_excel(l.get(nom), types[nom]))
            else:
                ligne_excel.append(l.get(nom))
        ws.append(ligne_excel)
        r = ws.max_row
        douteux = {x.strip() for x in (l.get("champs_a_verifier") or "").split(",")}
        for i, nom in enumerate(cols, start=1):
            cell = ws.cell(r, i)
            if isinstance(cell.value, datetime):
                cell.number_format = "DD/MM/YYYY HH:MM"
            elif isinstance(cell.value, date):
                cell.number_format = FORMAT_DATE_EXCEL
            if nom in douteux:
                cell.fill = orange
        if l["statut"] == "erreur":
            ws.cell(r, cols.index("statut") + 1).fill = rouge

    ws.auto_filter.ref = ws.dimensions
    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = min(
            max(len(str(c.value if c.value is not None else "")) for c in col) + 2, 45)
    try:
        wb.save(sortie)
        return sortie
    except PermissionError:   # fichier ouvert dans Excel : on ne perd pas le travail
        alt = sortie.with_name(f"{sortie.stem}_{datetime.now():%Y%m%d_%H%M%S}{sortie.suffix}")
        wb.save(alt)
        print(f"! {sortie.name} est ouvert dans Excel : résultats enregistrés dans {alt.name}")
        return alt


# --------------------------------------------------------------------------
# 7. Ligne de commande
# --------------------------------------------------------------------------
def lister_fichiers(entree: Path) -> list[Path]:
    if entree.is_file():
        return [entree]
    return sorted(f for f in entree.iterdir() if f.suffix.lower() in EXTENSIONS)


def verifier_ollama(modele: str) -> None:
    try:
        ollama.show(modele)
    except Exception as e:
        msg = str(e).lower()
        if "not found" in msg:
            sys.exit(f"Le modèle {modele} n'est pas installé : lance  ollama pull {modele}")
        sys.exit("Ollama ne répond pas : lance l'application Ollama (ou « ollama serve ») "
                 f"puis recommence. Détail : {e}")


def main(argv: list[str] | None = None) -> None:
    try:
        sys.stdout.reconfigure(encoding="utf-8")   # accents corrects dans PowerShell
    except (AttributeError, ValueError):
        pass
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("entree", type=Path, help="dossier de documents, ou un seul fichier")
    p.add_argument("--profil", default="administratif",
                   help="nom d'un profil du dossier profils/ (ex. facture) ou chemin d'un .json")
    p.add_argument("--champs", help="champs à extraire : 'nom:type:description; nom2:type:description' "
                                    "(type = texte, date ou nombre ; 'nom?' = champ optionnel)")
    p.add_argument("--enregistrer-profil", metavar="NOM",
                   help="sauvegarde les --champs dans profils/NOM.json pour les réutiliser")
    p.add_argument("--modele", default="qwen3:8b")
    p.add_argument("--sortie", type=Path, default=Path("extraction.xlsx"))
    p.add_argument("--detail", action="store_true", help="affiche les champs extraits")
    p.add_argument("--forcer", action="store_true",
                   help="retraite aussi les fichiers déjà présents dans l'Excel (crée des doublons)")
    a = p.parse_args(argv)

    profil = profil_depuis_texte(a.champs) if a.champs else charger_profil(a.profil)
    if a.enregistrer_profil:
        if not a.champs:
            sys.exit("--enregistrer-profil s'utilise avec --champs")
        DOSSIER_PROFILS.mkdir(exist_ok=True)
        cible = DOSSIER_PROFILS / f"{slug(a.enregistrer_profil)}.json"
        profil.nom = a.enregistrer_profil
        cible.write_text(profil.model_dump_json(indent=2, exclude_none=True), encoding="utf-8")
        print(f"Profil enregistré : {cible}")

    fichiers = lister_fichiers(a.entree)
    if not fichiers:
        sys.exit(f"Aucun document ({', '.join(sorted(EXTENSIONS))}) dans {a.entree}")
    verifier_ollama(a.modele)
    langues = langues_ocr()
    print(f"Profil : {profil.nom} ({len(profil.champs)} champs) | OCR : {langues} | modèle : {a.modele}")

    connus = set() if a.forcer else deja_traites(a.sortie)
    lignes, ignores = [], 0
    for f in fichiers:
        if empreinte(f) in connus:
            ignores += 1
            continue
        l = traiter(f, a.modele, langues, profil)
        print(f"{l['statut']:<11} {l['duree_s']:>5}s  {f.name}  {l['champs_a_verifier']}")
        if a.detail:
            for nom in profil.noms:
                print(f"      {nom:<22} {l.get(nom)!r}")
        lignes.append(l)
    if ignores:
        print(f"{ignores} fichier(s) déjà dans {a.sortie.name} : ignorés (--forcer pour les retraiter)")
    if not lignes:
        print("Rien de nouveau à enregistrer.")
        return
    try:
        fichier = exporter_excel(lignes, a.sortie, profil)
    except ExcelIncompatible as e:
        sys.exit(f"Erreur : {e}")
    print(f"-> {fichier} : {len(lignes)} ligne(s) ajoutée(s)")


if __name__ == "__main__":
    main()
