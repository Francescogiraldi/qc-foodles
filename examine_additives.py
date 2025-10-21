import pandas as pd

# Examiner le fichier d'additifs
try:
    print("=== FICHIER ADDITIFS ===")
    file_path = 'Additifs autorisés_Authorized additives.xlsx'
    xls = pd.ExcelFile(file_path)
    print('Onglets disponibles:', xls.sheet_names)
    
    for sheet in xls.sheet_names:
        print(f'\n--- Onglet: {sheet} ---')
        df = pd.read_excel(xls, sheet, header=0)
        print(f'Colonnes: {list(df.columns)}')
        print(f'Nombre de lignes: {len(df)}')
        if len(df) > 0:
            print('Aperçu des 3 premières lignes:')
            print(df.head(3).to_string())
except Exception as e:
    print(f'Erreur additifs: {e}')

print("\n" + "="*50)

# Examiner le fichier d'allergènes
try:
    print("=== FICHIER ALLERGENES ===")
    file_path = 'Allergenes_14_obligatoires.xlsx'
    xls = pd.ExcelFile(file_path)
    print('Onglets disponibles:', xls.sheet_names)
    
    for sheet in xls.sheet_names:
        print(f'\n--- Onglet: {sheet} ---')
        df = pd.read_excel(xls, sheet, header=0)
        print(f'Colonnes: {list(df.columns)}')
        print(f'Nombre de lignes: {len(df)}')
        if len(df) > 0:
            print('Aperçu des 3 premières lignes:')
            print(df.head(3).to_string())
except Exception as e:
    print(f'Erreur allergènes: {e}')

print("\n" + "="*50)

# Examiner le fichier Nutri-Score
try:
    print("=== FICHIER NUTRI-SCORE ===")
    file_path = 'Nutri-Score analysis_Outil_Calcul_Nutri-Score pour fichier INCO.xlsx'
    xls = pd.ExcelFile(file_path)
    print('Onglets disponibles:', xls.sheet_names)
    
    for sheet in xls.sheet_names:
        print(f'\n--- Onglet: {sheet} ---')
        df = pd.read_excel(xls, sheet, header=0)
        print(f'Colonnes: {list(df.columns)}')
        print(f'Nombre de lignes: {len(df)}')
        if len(df) > 0:
            print('Aperçu des 3 premières lignes:')
            print(df.head(3).to_string())
except Exception as e:
    print(f'Erreur Nutri-Score: {e}')