# Operations des totaux dans les fichiers excel

from pathlib import Path
import openpyxl
import pandas as ps


# Chemin relatif vers le dossier Excel_files
BASE_DIR = Path(__file__).resolve().parent / "Excel_files"

# Liste de fichiers Excel
files = [
    BASE_DIR / "january.xlsx",
    BASE_DIR / "february.xlsx",
    BASE_DIR / "march.xlsx",
]


for file in files:
    WB = openpyxl.load_workbook(file)
    sheet = WB['Sheet1']
    # Calcul du total global dans le fichier excel
    sheet["F9"] = "=SUM(F5:F8)"
    # Afficher le titre du total
    sheet["E9"] ="Total Global"
    # le total aura un format monetaire
    sheet["F9"].style="Currency"
    WB.save(file)



