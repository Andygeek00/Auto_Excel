# Collecter le contenu d'une cellule à partir de plusieurs fichiers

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

Values = []
Values_dict = {}

for file in files:
    WB = openpyxl.load_workbook(file)
    sheet = WB["Sheet1"]
    # on recupere la valeur qui se trouve dans notre feuille excel à la ligne F5
    value = sheet["F5"].value
    Values.append(value)

# Transformer la liste en dictionnaire pour ensuite 
# -- transformer le dictionnaire en fichiers excel
Values_dict['values'] = Values

# transformation en fichier excel
ps.DataFrame(Values_dict).to_excel('values_collected.xlsx')


# Afficher la liste des valeurs collectées
print('La liste obtenue:',Values)
print('Le dictionnaire obtenu:',Values_dict)







