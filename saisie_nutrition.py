#!/usr/bin/env python3
"""Ajoute des apports nutritionnels au Journal quotidien du classeur Excel voisin."""
from datetime import date, datetime
from pathlib import Path
import shutil

try:
    from openpyxl import load_workbook
except ImportError:
    print("Installe d'abord le module requis avec : python3 -m pip install openpyxl")
    raise SystemExit(1)

FICHIER = Path(__file__).resolve().with_name("suivi_musculation_nutrition.xlsx")
FEUILLE = "Journal quotidien"
CHAMPS = {
    "kcal": ("Calories (kcal)", "kcal"),
    "p": ("Protéines (g)", "g"),
    "g": ("Glucides (g)", "g"),
    "lip": ("Lipides (g)", "g"),
    "eau": ("Eau (L)", "L"),
    "c": ("Créatine (g)", "g"),
}

def main():
    if not FICHIER.exists():
        print(f"Classeur introuvable : {FICHIER.name}")
        print("Place le programme dans le même dossier que le classeur Excel.")
        raise SystemExit(1)
    print(f"\nSuivi nutrition — {date.today():%d/%m/%Y}\n")
    codes = list(CHAMPS)
    for i, code in enumerate(codes, 1):
        titre, unite = CHAMPS[code]
        print(f"{i}. {code:4} — {titre} ({unite})")
    print("0. Terminer")
    choix = input("\nQue veux-tu ajouter ? (code ou numéro) : ").strip().lower()
    if choix == "0":
        return
    if choix.isdigit() and 1 <= int(choix) <= len(codes):
        choix = codes[int(choix) - 1]
    if choix not in CHAMPS:
        print("Choix non reconnu, aucune modification effectuée.")
        return
    titre, unite = CHAMPS[choix]
    while True:
        try:
            qte = float(input(f"Quantité ({unite}) : ").strip().replace(",", "."))
            if qte <= 0:
                raise ValueError
            break
        except ValueError:
            print("Entre un nombre positif, par exemple 600 ou 0,5.")

    wb = load_workbook(FICHIER)
    if FEUILLE not in wb.sheetnames:
        print(f"Feuille introuvable : {FEUILLE}")
        return
    ws = wb[FEUILLE]
    cols = {str(c.value).strip(): c.column for c in ws[4] if c.value is not None}
    if "Date" not in cols or titre not in cols:
        print("Colonnes attendues introuvables, aucune modification effectuée.")
        return
    today = date.today()
    row = None
    empty = None
    for r in range(5, ws.max_row + 1):
        d = ws.cell(r, cols["Date"]).value
        if d is None and empty is None:
            empty = r
        if isinstance(d, datetime):
            d = d.date()
        if d == today:
            row = r
            break
        if isinstance(d, str):
            for fmt in ("%d %b %Y", "%d %B %Y", "%d/%m/%Y", "%Y-%m-%d"):
                try:
                    if datetime.strptime(d.strip(), fmt).date() == today:
                        row = r
                        break
                except ValueError:
                    pass
            if row:
                break
    if row is None:
        row = empty or ws.max_row + 1
        ws.cell(row, cols["Date"]).value = today
        ws.cell(row, cols["Date"]).number_format = "dd mmm yyyy"
    cell = ws.cell(row, cols[titre])
    before = cell.value if isinstance(cell.value, (int, float)) else 0
    after = before + qte
    print(f"\n{titre} — {today:%d/%m/%Y}\nValeur actuelle : {before:g} {unite}\nAjout : {qte:g} {unite}\nNouvelle valeur : {after:g} {unite}")
    if input("Confirmer l'enregistrement ? (o/n) : ").strip().lower() not in ("o", "oui"):
        print("Annulé, aucune modification enregistrée.")
        return
    cell.value = after
    backup = FICHIER.with_name(FICHIER.stem + ".backup" + FICHIER.suffix)
    shutil.copy2(FICHIER, backup)
    wb.save(FICHIER)
    print(f"enregistré, copie de sécurité : {backup.name}")


if __name__ == "__main__":
    main()
