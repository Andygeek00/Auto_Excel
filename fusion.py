# Fusionner plusieurs fichiers Excel

from pathlib import Path
import pandas as ps

# Chemin relatif vers le dossier Excel_files
BASE_DIR = Path(__file__).resolve().parent / "Excel_files"

# Lister les fichiers Excel à combiner
files = [
    BASE_DIR / "january.xlsx",
    BASE_DIR / "february.xlsx",
    BASE_DIR / "march.xlsx",
]

# 1. Créer une liste vide pour stocker chaque tableau
liste_df = []

# 2. Lire chaque fichier et l'ajouter à la liste
for file in files:
    df = ps.read_excel(file, skiprows=3)
    print(df)
    liste_df.append(df)

# 3. Combiner tous les tableaux d'un coup après la boucle
files_combined = ps.concat(liste_df, ignore_index=True)

# 4. Créer le fichier Excel correspondant (index=False évite une colonne de numéros inutile)
files_combined.to_excel(Path(__file__).resolve().parent / "file_combined.xlsx", index=False)
