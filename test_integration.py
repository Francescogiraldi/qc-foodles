#!/usr/bin/env python3
import sys
import os
sys.path.append(os.path.dirname(os.path.abspath(__file__)))

from generate_qc_foodles import load_additives_from_workbook
from pathlib import Path

def test_additives_integration():
    """Test de l'intégration du fichier d'additifs"""
    print("=== TEST INTEGRATION ADDITIFS ===")
    
    additives_file = Path("Additifs autorisés_Authorized additives.xlsx")
    
    if not additives_file.exists():
        print(f"❌ Fichier d'additifs non trouvé: {additives_file}")
        return False
    
    try:
        aut_tol, non_aut = load_additives_from_workbook(additives_file)
        
        print(f"✅ Fichier d'additifs chargé avec succès")
        print(f"   - Additifs autorisés tolérés: {len(aut_tol)} codes")
        print(f"   - Additifs non autorisés: {len(non_aut)} codes")
        
        if aut_tol:
            print(f"   - Exemples autorisés: {list(aut_tol)[:5]}")
        if non_aut:
            print(f"   - Exemples non autorisés: {list(non_aut)[:5]}")
        
        return True
        
    except Exception as e:
        print(f"❌ Erreur lors du chargement des additifs: {e}")
        return False

def test_file_structure():
    """Test de la structure des fichiers de référence"""
    print("\n=== TEST STRUCTURE FICHIERS ===")
    
    files_to_check = [
        "Additifs autorisés_Authorized additives.xlsx",
        "Allergenes_14_obligatoires.xlsx", 
        "Nutri-Score analysis_Outil_Calcul_Nutri-Score pour fichier INCO.xlsx"
    ]
    
    all_present = True
    for file_name in files_to_check:
        file_path = Path(file_name)
        if file_path.exists():
            print(f"✅ {file_name} - présent")
        else:
            print(f"❌ {file_name} - manquant")
            all_present = False
    
    return all_present

if __name__ == "__main__":
    print("TESTS D'INTEGRATION DES FICHIERS DE REFERENCE")
    print("=" * 50)
    
    # Test de la structure des fichiers
    files_ok = test_file_structure()
    
    # Test de l'intégration des additifs
    additives_ok = test_additives_integration()
    
    print("\n" + "=" * 50)
    print("RÉSUMÉ DES TESTS:")
    print(f"  - Fichiers présents: {'✅' if files_ok else '❌'}")
    print(f"  - Intégration additifs: {'✅' if additives_ok else '❌'}")
    
    if files_ok and additives_ok:
        print("\n🎉 Tous les tests sont passés avec succès!")
        print("L'application est prête à utiliser les fichiers de référence.")
    else:
        print("\n⚠️  Certains tests ont échoué.")
        print("Vérifiez la présence et la structure des fichiers de référence.")