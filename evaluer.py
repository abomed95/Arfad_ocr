"""Mesure la précision de l'agent champ par champ et par type de fichier.

Usage : python evaluer.py ./documents_test --modele qwen3:8b
        python evaluer.py ./factures --profil facture --modele qwen3:4b

Le dossier doit contenir verite_terrain.json :
  {"facture1.pdf": {"numero_facture": "FA-001", "montant_ttc": "295 000"}, ...}
Seuls les champs présents dans ce fichier sont évalués. Une valeur "" signifie « absent du document ».
Pour comparer deux modèles, lance le script deux fois (qwen3:4b puis qwen3:8b).
"""
import argparse
import json
import sys
from collections import defaultdict
from pathlib import Path

from agent import (charger_profil, date_iso, langues_ocr, lister_fichiers, nombre_vers_float,
                   normaliser, traiter, verifier_ollama)


def egal(type_: str, attendu: str, obtenu: str | None) -> bool:
    if not attendu:                      # champ absent du document : on attend vide
        return not obtenu
    if not obtenu:
        return False
    if type_ == "date":
        return date_iso(attendu) is not None and date_iso(attendu) == date_iso(obtenu)
    if type_ == "nombre":
        return nombre_vers_float(attendu) is not None and nombre_vers_float(attendu) == nombre_vers_float(obtenu)
    return normaliser(attendu) == normaliser(obtenu)


def suffixe(nom: str) -> str:
    return nom.rsplit("_", 1)[-1].split(".")[0]   # numerique / scan / photo, sinon fin du nom


def main() -> None:
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except (AttributeError, ValueError):
        pass
    p = argparse.ArgumentParser()
    p.add_argument("dossier", type=Path)
    p.add_argument("--profil", default="administratif")
    p.add_argument("--modele", default="qwen3:8b")
    a = p.parse_args()

    profil = charger_profil(a.profil)
    types = {c.nom: c.type for c in profil.champs}
    verite = json.loads((a.dossier / "verite_terrain.json").read_text(encoding="utf-8"))
    verifier_ollama(a.modele)
    langues = langues_ocr()

    par_champ = defaultdict(lambda: [0, 0])
    par_format = defaultdict(lambda: [0, 0, 0.0])    # bons, total, durée cumulée
    nb_fichiers = defaultdict(int)
    non_signalees = 0     # erreurs que la colonne champs_a_verifier n'a PAS détectées
    trop_longues = 0      # valeur attendue présente mais noyée dans trop de texte

    for f in lister_fichiers(a.dossier):
        if f.name not in verite:
            continue
        l = traiter(f, a.modele, langues, profil)
        douteux = {x.strip() for x in (l.get("champs_a_verifier") or "").split(",")}
        fmt = suffixe(f.name)
        nb_fichiers[fmt] += 1
        par_format[fmt][2] += l["duree_s"] or 0
        if l["statut"] == "erreur":
            print(f"  ERREUR DE TRAITEMENT {f.name} : {l['champs_a_verifier']}")
        for champ, attendu in verite[f.name].items():
            if champ not in types:
                continue
            obtenu = l.get(champ)
            ok = egal(types[champ], attendu, obtenu)
            par_champ[champ][0] += ok
            par_champ[champ][1] += 1
            par_format[fmt][0] += ok
            par_format[fmt][1] += 1
            if not ok:
                if attendu and obtenu and normaliser(attendu) in normaliser(obtenu):
                    trop_longues += 1
                if champ not in douteux:
                    non_signalees += 1
                    print(f"  ERREUR NON SIGNALÉE {f.name} [{champ}] "
                          f"attendu={attendu!r} obtenu={obtenu!r}")

    print(f"\n=== Profil {profil.nom} | modèle {a.modele} ===")
    print("Précision par champ :")
    for champ, (b, t) in par_champ.items():
        print(f"  {champ:<22} {b}/{t}  {100 * b / t:5.1f} %")
    print("Précision par format de fichier :")
    for fmt, (b, t, d) in par_format.items():
        if t:
            print(f"  {fmt:<10} {100 * b / t:5.1f} %   {d / nb_fichiers[fmt]:5.1f} s/fichier")
    print(f"Erreurs non signalées par la colonne champs_a_verifier : {non_signalees}")
    if trop_longues:
        print(f"Dont valeurs correctes mais accompagnées de trop de texte : {trop_longues}")


if __name__ == "__main__":
    main()
