import pandas as pd
import numpy as np
import re
import csv
from pathlib import Path
from typing import Dict, List, Set, Tuple, Optional, Any

# ===== CONSTANTES EXACTES DE QC_1.html =====

# Mapping canonique des colonnes
CANON_PREF = {
    "id": ["Code interne", "Identifiant", "ID", "Code", "Référence"],
    "nom": ["Nom", "Nom du produit", "Produit", "Dénomination"],
    "ing": ["Ingrédients", "Liste d'ingrédients", "Composition"],
    "all": ["Allergènes", "Allergenes", "Allergens"],
    "add": ["Additifs", "Additives"],
    "kcal": ["Énergie (kcal/100g)", "Energie kcal", "kcal", "Calories"],
    "kj": ["Énergie (kJ/100g)", "Energie kJ", "kJ", "Kilojoules"],
    "sat": ["Acides gras saturés (g/100g)", "AG saturés", "Saturés", "Sat"],
    "sug": ["Sucres (g/100g)", "Sucres", "Sugar"],
    "pro": ["Protéines (g/100g)", "Protéines", "Proteins"],
    "salt": ["Sel (g/100g)", "Sel", "Salt"],
    "sodium": ["Sodium (mg/100g)", "Sodium"],
    "fibres": ["Fibres (g/100g)", "Fibres", "Fibers"],
    "fvn": ["Fruits, légumes, noix (%)", "FVN", "Fruits légumes"],
    "ns": ["Nutri-Score", "NutriScore", "NS"]
}

# Regex de fallback pour la détection des colonnes
CANON_FALLBACK_REGEX = {
    "id": r"(?i)(code|id|ref|référence)",
    "nom": r"(?i)(nom|produit|dénomination)",
    "ing": r"(?i)(ingrédient|composition)",
    "kcal": r"(?i)(kcal|calorie)",
    "kj": r"(?i)(kj|kilojoule)",
    "sat": r"(?i)(saturé|sat)",
    "sug": r"(?i)(sucre|sugar)",
    "pro": r"(?i)(protéine|protein)",
    "salt": r"(?i)(sel|salt)",
    "sodium": r"(?i)(sodium)",
    "fibres": r"(?i)(fibre|fiber)",
    "fvn": r"(?i)(fruit|légume|fvn)",
    "ns": r"(?i)(nutri.?score|ns)"
}

# Alias pour détecter la feuille "Base à remplir"
BASE_SHEET_ALIASES = [
    "Fichier : Base à remplir",
    "Base à remplir",
    "Base",
    "Données",
    "Data",
    "Produits"
]

# Synonymes d'allergènes (14 allergènes obligatoires)
ALLERGEN_SYNONYMS = {
    "gluten": ["blé", "seigle", "orge", "avoine", "épeautre", "kamut"],
    "crustacés": ["crevette", "homard", "crabe", "écrevisse"],
    "œufs": ["oeuf", "egg"],
    "poisson": ["fish"],
    "arachides": ["cacahuète", "peanut"],
    "soja": ["soy"],
    "lait": ["lactose", "caséine", "lactosérum", "milk"],
    "fruits à coque": ["amande", "noisette", "noix", "pistache", "noix de cajou", "noix de pécan", "noix du brésil", "noix de macadamia"],
    "céleri": ["celery"],
    "moutarde": ["mustard"],
    "graines de sésame": ["sésame", "sesame"],
    "anhydride sulfureux": ["sulfite", "so2"],
    "lupin": ["lupine"],
    "mollusques": ["moule", "huître", "escargot", "calamar"]
}

# Dictionnaire de mapping des noms d'additifs vers E-codes
ADDITIF_NOMS_TO_E = {
    "acide citrique": "E330",
    "acide ascorbique": "E300",
    "vitamine c": "E300",
    "lecithine": "E322",
    "lecithine de soja": "E322",
    "lecithine de tournesol": "E322",
    "carraghenane": "E407",
    "gomme xanthane": "E415",
    "gomme guar": "E412",
    "pectine": "E440",
    "agar": "E406",
    "bicarbonate de sodium": "E500",
    "carbonate de sodium": "E500",
    "chlorure de sodium": "E508",
    "nitrite de sodium": "E250",
    "nitrate de sodium": "E251",
    "sorbate de potassium": "E202",
    "benzoate de sodium": "E211",
    "acide sorbique": "E200",
    "acide benzoique": "E210",
    "tocopherol": "E306",
    "alpha-tocopherol": "E307",
    "beta-carotene": "E160a",
    "carotene": "E160a",
    "curcumine": "E100",
    "paprika": "E160c",
    "anthocyanes": "E163",
    "chlorophylle": "E140",
    "riboflavine": "E101",
    "tartrazine": "E102",
    "rouge cochenille": "E124",
    "bleu brillant": "E133",
    "caramel": "E150",
    "dioxyde de titane": "E171",
    "oxyde de fer": "E172"
}

# Ingrédients à exclure du calcul de pourcentage
EXCLUDE_PCT = {"sauce", "epices", "épices", "herbes", "aromes", "arômes", "sel", "eau", "poivre", "huile", "vinaigre", "sucre", "farine"}

# Mots-clés pour viande et lait
MEAT_KWS = ["boeuf", "bœuf", "viande", "poulet", "volaille", "dinde", "porc", "agneau", "veau", "canard", "charcuterie", "jambon"]
MILK_KWS = ["lait", "crème", "lactosérum", "fromage", "beurre", "yaourt"]

# Variables globales pour les additifs (seront chargées depuis le fichier Excel)
AUT_TOL = set()  # Additifs autorisés tolérés
NON_AUT = set()  # Additifs non autorisés

# ===== FONCTIONS UTILITAIRES EXACTES =====

def _norm_txt(s: str) -> str:
    """Normalisation de texte exacte de QC_1.html"""
    return re.sub(r'[^\w\s]', '', str(s or "").lower().strip())

def norm(s: str) -> str:
    """Normalisation simple"""
    return str(s or "").lower().strip()

def to_float(val) -> Optional[float]:
    """Conversion vers float avec gestion des erreurs"""
    if val is None or pd.isna(val):
        return None
    try:
        return float(str(val).replace(',', '.'))
    except (ValueError, TypeError):
        return None

def find_base_sheet(xls: pd.ExcelFile) -> str:
    """Trouve la feuille 'Base à remplir' avec tolérance d'intitulé"""
    for alias in BASE_SHEET_ALIASES:
        for sheet in xls.sheet_names:
            if alias.lower() in sheet.lower():
                return sheet
    # Si aucune correspondance, prendre la première feuille
    return xls.sheet_names[0] if xls.sheet_names else None

def build_map_strict(columns: List[str]) -> Dict[str, str]:
    """Mapping robuste des colonnes avec préférence canonique puis regex fallback"""
    colmap = {}
    
    # Normaliser les colonnes
    norm_cols = {_norm_txt(col): col for col in columns}
    
    # 1. Mapping canonique préférentiel
    for key, prefs in CANON_PREF.items():
        for pref in prefs:
            norm_pref = _norm_txt(pref)
            if norm_pref in norm_cols:
                colmap[key] = norm_cols[norm_pref]
                break
    
    # 2. Fallback regex pour les colonnes non trouvées
    for key, pattern in CANON_FALLBACK_REGEX.items():
        if key not in colmap:
            for col in columns:
                if re.search(pattern, col):
                    colmap[key] = col
                    break
    
    return colmap

def colget(df: pd.DataFrame, colmap: Dict[str, str], key: str, dtype: str = "str"):
    """Extraction de colonne avec conversion de type"""
    col_name = colmap.get(key)
    if col_name not in df.columns:
        if dtype == "float":
            return pd.Series([None] * len(df), dtype=float)
        return pd.Series([""] * len(df), dtype=str)
    
    series = df[col_name]
    
    if dtype == "float":
        return series.apply(to_float)
    elif dtype == "str":
        return series.fillna("").astype(str)
    
    return series

def extract_ecodes(text: str) -> List[str]:
    """Extraction des E-codes depuis un texte"""
    if not text:
        return []
    # Recherche des patterns E + nombre
    matches = re.findall(r'\bE\s*(\d{3,4}[a-z]*)\b', str(text), re.IGNORECASE)
    return [f"E{match}" for match in matches]

def word_tokens(text: str) -> List[str]:
    """Tokenisation en mots"""
    if not text:
        return []
    return re.findall(r'[A-Za-zÀ-ÖØ-öø-ÿ\'-]{3,}', str(text).lower())

def same_lemma(word1: str, word2: str) -> bool:
    """Comparaison de lemmes avec tolérance singulier/pluriel"""
    w1, w2 = word1.lower(), word2.lower()
    if w1 == w2:
        return True
    # Tolérance pluriel simple
    if w1.endswith('s') and w1[:-1] == w2:
        return True
    if w2.endswith('s') and w2[:-1] == w1:
        return True
    return False

def tokenize_ing_list(ing_text: str) -> List[str]:
    """Tokenisation de la liste d'ingrédients"""
    if not ing_text:
        return []
    # Séparer par virgules et nettoyer
    parts = [part.strip() for part in str(ing_text).split(',')]
    return [part for part in parts if part and len(part) > 2]

def percentages(ing_text: str) -> List[float]:
    """Extraction des pourcentages depuis la liste d'ingrédients"""
    if not ing_text:
        return []
    # Recherche des patterns de pourcentage
    matches = re.findall(r'(\d+(?:[.,]\d+)?)\s*%', str(ing_text))
    pcts = []
    for match in matches:
        try:
            pct = float(match.replace(',', '.'))
            pcts.append(pct)
        except ValueError:
            continue
    return pcts

def load_additives_from_workbook(workbook_path: Path) -> Tuple[Set[str], Set[str]]:
    """Charge les additifs autorisés et non autorisés depuis le classeur Excel"""
    try:
        # Lire les onglets autorisés et non autorisés
        xls = pd.ExcelFile(workbook_path)
        
        aut_tol = set()
        non_aut = set()
        
        # Chercher les onglets appropriés
        for sheet_name in xls.sheet_names:
            sheet_lower = sheet_name.lower()
            
            if 'autoris' in sheet_lower and 'non' not in sheet_lower:
                # Onglet des additifs autorisés
                df = pd.read_excel(xls, sheet_name, header=0)
                for col in df.columns:
                    if 'code' in col.lower() or 'e' in col.lower():
                        ecodes = df[col].dropna().astype(str)
                        for ecode in ecodes:
                            extracted = extract_ecodes(ecode)
                            aut_tol.update(extracted)
                            # Ajouter aussi le code direct s'il commence par E
                            if ecode.upper().startswith('E'):
                                aut_tol.add(ecode.upper())
            
            elif 'non' in sheet_lower and 'autoris' in sheet_lower:
                # Onglet des additifs non autorisés
                df = pd.read_excel(xls, sheet_name, header=0)
                for col in df.columns:
                    if 'code' in col.lower() or 'e' in col.lower():
                        ecodes = df[col].dropna().astype(str)
                        for ecode in ecodes:
                            extracted = extract_ecodes(ecode)
                            non_aut.update(extracted)
                            # Ajouter aussi le code direct s'il commence par E
                            if ecode.upper().startswith('E'):
                                non_aut.add(ecode.upper())
        
        return aut_tol, non_aut
        
    except Exception as e:
        print(f"Erreur lors du chargement des additifs: {e}")
        return set(), set()

def load_allergens_from_workbook(workbook_path: Path) -> Dict[str, List[str]]:
    """Charge les allergènes obligatoires depuis le classeur Excel"""
    try:
        xls = pd.ExcelFile(workbook_path)
        allergen_data = {}
        
        # Chercher l'onglet principal des allergènes
        for sheet_name in xls.sheet_names:
            df = pd.read_excel(xls, sheet_name, header=0)
            
            # Chercher les colonnes contenant les allergènes
            for col in df.columns:
                col_lower = col.lower()
                if any(keyword in col_lower for keyword in ['allergène', 'allergen', 'nom']):
                    allergens = df[col].dropna().astype(str).tolist()
                    
                    # Chercher une colonne de synonymes
                    synonym_col = None
                    for syn_col in df.columns:
                        if any(keyword in syn_col.lower() for keyword in ['synonyme', 'synonym', 'alias']):
                            synonym_col = syn_col
                            break
                    
                    # Construire le dictionnaire d'allergènes
                    for i, allergen in enumerate(allergens):
                        allergen_clean = allergen.strip().lower()
                        if allergen_clean:
                            synonyms = []
                            if synonym_col and i < len(df[synonym_col]):
                                syn_text = str(df[synonym_col].iloc[i])
                                if syn_text and syn_text != 'nan':
                                    synonyms = [s.strip().lower() for s in syn_text.split(',') if s.strip()]
                            
                            allergen_data[allergen_clean] = synonyms
                    break
        
        # Fusionner avec les synonymes existants
        merged_allergens = ALLERGEN_SYNONYMS.copy()
        merged_allergens.update(allergen_data)
        
        return merged_allergens
        
    except Exception as e:
        print(f"Erreur lors du chargement des allergènes: {e}")
        return ALLERGEN_SYNONYMS

def detect_additives(ing_text: str, aut_tol: set, non_aut: set):
    """Détection des additifs dans le texte d'ingrédients"""
    s = str(ing_text or "")
    found = set(extract_ecodes(s))
    s_norm = norm(s)
    
    # Recherche par nom d'additif
    for name, ecode in ADDITIF_NOMS_TO_E.items():
        if name in s_norm:
            found.add(ecode)
    
    # Classification
    non_ok = sorted([e for e in found if e in non_aut])
    ok_tol = sorted([e for e in found if e in aut_tol and e not in non_aut])
    unknown = sorted([e for e in found if e not in non_aut and e not in aut_tol])
    
    return ok_tol, non_ok, unknown

# ===== FONCTIONS NUTRI-SCORE EXACTES =====

def _p_energy_kj(kj_100g):
    """Points énergie (kJ)"""
    if kj_100g is None or pd.isna(kj_100g):
        return 0
    kj = float(kj_100g)
    if kj <= 335: return 0
    elif kj <= 670: return 1
    elif kj <= 1005: return 2
    elif kj <= 1340: return 3
    elif kj <= 1675: return 4
    elif kj <= 2010: return 5
    elif kj <= 2345: return 6
    elif kj <= 2680: return 7
    elif kj <= 3015: return 8
    elif kj <= 3350: return 9
    else: return 10

def _p_sug(sug_100g):
    """Points sucres"""
    if sug_100g is None or pd.isna(sug_100g):
        return 0
    sug = float(sug_100g)
    if sug <= 4.5: return 0
    elif sug <= 9: return 1
    elif sug <= 13.5: return 2
    elif sug <= 18: return 3
    elif sug <= 22.5: return 4
    elif sug <= 27: return 5
    elif sug <= 31: return 6
    elif sug <= 36: return 7
    elif sug <= 40: return 8
    elif sug <= 45: return 9
    else: return 10

def _p_sat(sat_100g):
    """Points acides gras saturés"""
    if sat_100g is None or pd.isna(sat_100g):
        return 0
    sat = float(sat_100g)
    if sat <= 1: return 0
    elif sat <= 2: return 1
    elif sat <= 3: return 2
    elif sat <= 4: return 3
    elif sat <= 5: return 4
    elif sat <= 6: return 5
    elif sat <= 7: return 6
    elif sat <= 8: return 7
    elif sat <= 9: return 8
    elif sat <= 10: return 9
    else: return 10

def _p_sod(salt_100g):
    """Points sodium (depuis sel)"""
    if salt_100g is None or pd.isna(salt_100g):
        return 0
    # Conversion sel -> sodium (mg)
    sodium_mg = float(salt_100g) * 1000 / 2.5
    if sodium_mg <= 90: return 0
    elif sodium_mg <= 180: return 1
    elif sodium_mg <= 270: return 2
    elif sodium_mg <= 360: return 3
    elif sodium_mg <= 450: return 4
    elif sodium_mg <= 540: return 5
    elif sodium_mg <= 630: return 6
    elif sodium_mg <= 720: return 7
    elif sodium_mg <= 810: return 8
    elif sodium_mg <= 900: return 9
    else: return 10

def _p_pro(pro_100g):
    """Points protéines (négatifs)"""
    if pro_100g is None or pd.isna(pro_100g):
        return 0
    pro = float(pro_100g)
    if pro <= 1.6: return 0
    elif pro <= 3.2: return -1
    elif pro <= 4.8: return -2
    elif pro <= 6.4: return -3
    elif pro <= 8.0: return -4
    else: return -5

def _p_fibre(fibre_100g):
    """Points fibres (négatifs)"""
    if fibre_100g is None or pd.isna(fibre_100g):
        return 0
    fibre = float(fibre_100g)
    if fibre <= 0.9: return 0
    elif fibre <= 1.9: return -1
    elif fibre <= 2.8: return -2
    elif fibre <= 3.7: return -3
    elif fibre <= 4.7: return -4
    else: return -5

def _p_fvn(fvn_pct):
    """Points fruits/légumes/noix (négatifs)"""
    if fvn_pct is None or pd.isna(fvn_pct):
        return 0
    fvn = float(fvn_pct)
    if fvn <= 40: return 0
    elif fvn <= 60: return -1
    elif fvn <= 80: return -2
    else: return -5

def compute_ns_food(kcal_100g, sug_100g, sat_100g, salt_100g, pro_100g, fibre_100g=None, fvn_pct=None):
    """Calcul du Nutri-Score pour aliments solides"""
    try:
        # Conversion kcal -> kJ si nécessaire
        if kcal_100g is not None and not pd.isna(kcal_100g):
            kj_100g = float(kcal_100g) * 4.184
        else:
            return None
        
        # Points négatifs (à limiter)
        p_energy = _p_energy_kj(kj_100g)
        p_sug = _p_sug(sug_100g)
        p_sat = _p_sat(sat_100g)
        p_sod = _p_sod(salt_100g)
        
        # Points positifs (à favoriser)
        p_pro = _p_pro(pro_100g)
        p_fibre = _p_fibre(fibre_100g)
        p_fvn = _p_fvn(fvn_pct)
        
        # Score FSAm
        score = p_energy + p_sug + p_sat + p_sod + p_pro + p_fibre + p_fvn
        
        # Grade
        if score <= -1: grade = "A"
        elif score <= 2: grade = "B"
        elif score <= 10: grade = "C"
        elif score <= 18: grade = "D"
        else: grade = "E"
        
        return {"grade": grade, "points": score}
        
    except Exception:
        return None

# ===== FONCTION RULES_ROW EXACTE =====

def rules_row(nom, ing, kcal, sug, sat, salt, pro, fibres=None, fvn=None, ns_declared="", converted_flags=None,
              aut_tol: set = frozenset(), non_aut: set = frozenset()) -> str:
    """Fonction de validation exacte de QC_1.html"""
    msgs = []
    ing = (ing or "").replace("\n", ", ").strip()
    ing_lc = ing.lower()

    # Champs requis Nutri-Score
    for label, v in [("kcal_100g", kcal), ("sucres (g/100g)", sug), ("acides gras saturés (g/100g)", sat),
                     ("sel (g/100g)", salt), ("protéines (g/100g)", pro)]:
        if v is None or (isinstance(v, float) and pd.isna(v)):
            msgs.append(("NUTRISCORE", f"Nutri-Score: champ manquant « {label} » → fournir la valeur pour 100 g."))

    # Cohérence Nom ↔ Ingrédients
    stop = {"de", "du", "des", "à", "au", "aux", "la", "le", "les", "et", "avec", "sur", "en", "d"}
    name_toks = [w for w in re.findall(r"[A-Za-zÀ-ÖØ-öø-ÿ'-]{3,}", str(nom or "").lower()) if w not in stop]
    missing, missing_pct = [], []
    tokens_ing = word_tokens(ing)
    
    for tok in set(name_toks):
        if tok in {"sauce", "avec", "et"}:
            continue
        present = any(same_lemma(tok, w) for w in tokens_ing)
        if not present:
            missing.append(tok)
        else:
            hit = next((w for w in tokens_ing if same_lemma(tok, w)), None)
            if hit and norm(hit) not in EXCLUDE_PCT:
                if not re.search(rf"{re.escape(hit)}[^%]{{0,40}}(\d+[.,]?\d*\s*%)", ing_lc):
                    missing_pct.append(hit)
    
    if missing:
        msgs.append(("INGREDIENTS", "Cohérence nom/ingrédients: éléments du nom non retrouvés → " + ", ".join(sorted(set(missing))) + "."))
    if missing_pct:
        msgs.append(("INGREDIENTS", "Pourcentage manquant pour ingrédients cités dans le nom → " + ", ".join(sorted(set(missing_pct))) + "."))

    # % et ordre
    parts = tokenize_ing_list(ing)
    pcts = percentages(ing)
    if parts and (len(pcts) < max(1, int(0.4 * len(parts)))):
        msgs.append(("INGREDIENTS", "Pourcentages: vérifier que TOUT ingrédient >2% indique son % (exigence Foodles)."))
    if pcts:
        s = sum(pcts)
        if not (96 <= s <= 101.0):
            msgs.append(("INGREDIENTS", f"Pourcentages: somme des ingrédients principaux ≈ 98% ±2 attendue (actuel {round(s, 1)}%)."))
        if len(pcts) >= 2 and not all(pcts[i] >= pcts[i+1] - 0.01 for i in range(len(pcts) - 1)):
            msgs.append(("INGREDIENTS", "Ordre des ingrédients: non décroissant (vérifier l'ordre du + au - présent)."))

    # Sous-ingrédients
    if ("(" in ing) ^ (")" in ing):
        msgs.append(("INGREDIENTS", "Sous-ingrédients: parenthèses non équilibrées."))
    elif "(" not in ing and any(k in ing_lc for k in ["beurre", "fromage", "crème"]):
        msgs.append(("INGREDIENTS", "Sous-ingrédients: détailler la composition entre parenthèses (ex. beurre (crème (**LAIT**), sel))."))

    # Allergènes — format **MAJUSCULES**
    for canon, syns in ALLERGEN_SYNONYMS.items():
        hit = (canon in ing_lc) or any(w in ing_lc for w in syns)
        if hit and not re.search(rf"\*\*{canon.upper()}\*\*", ing):
            msgs.append(("ALLERGENES", f"Mettre l'allergène « {canon.upper()} » en **MAJUSCULES** entre ** dans la liste d'ingrédients."))

    # Origine & lait
    if any(k in ing_lc or k in norm(nom) for k in MEAT_KWS):
        msgs.append(("ORIGINE_BIO", "Origine: indiquer le pays pour viandes/volailles."))
    if any(k in ing_lc for k in MILK_KWS) and not re.search(r"(cru|raw|thermis[ée]e?|pasteuris[ée]e?)", ing_lc):
        msgs.append(("ORIGINE_BIO", "Lait >50%: préciser le traitement (cru/thermisé/pasteurisé)."))

    # BIO
    if "*" in (ing or "") or " bio" in (" " + ing_lc):
        ok = ("*" in (ing or "")) and re.search(r"ingr[ée]dients? issus de l['']agriculture biologique", ing, flags=re.IGNORECASE)
        if not ok and " bio" not in (" " + ing_lc):
            pass
        elif not ok:
            msgs.append(("ORIGINE_BIO", "BIO: ajouter * après l'ingrédient bio ET la mention finale « Ingrédients issus de l'agriculture biologique »."))
    
    # Additifs (politique Foodles)
    ok_tol, non_ok, unknown = detect_additives(ing, aut_tol=aut_tol, non_aut=non_aut)
    if non_ok:
        msgs.append(("ADDITIFS", "Additifs NON autorisés selon la charte Foodles → " + ", ".join(non_ok) + "."))
    if ok_tol:
        msgs.append(("ADDITIFS", "Additifs autorisés tolérés (seulement en SOUS-ingrédients) → " + ", ".join(ok_tol) + "."))
    if unknown:
        msgs.append(("ADDITIFS", "Additifs à vérifier (hors liste interne) → " + ", ".join(unknown) + "."))

    # Format
    if re.search(r",\s*,|;\s*;|\s{2,}", ing):
        msgs.append(("FORMAT", "Nettoyer la ponctuation et les espaces en double dans la liste d'ingrédients."))

    # Conversions appliquées
    if converted_flags:
        if converted_flags.get("kcal_from_kj"):
            msgs.append(("CONVERSION", "Énergie: conversion kJ→kcal appliquée pour le calcul du Nutri-Score."))
        if converted_flags.get("salt_from_sodium"):
            msgs.append(("CONVERSION", "Sel: conversion sodium→sel appliquée pour le calcul du Nutri-Score."))

    # Suggestion Nutri-Score si manquant
    if not str(ns_declared or "").strip():
        ns = compute_ns_food(kcal, sug, sat, salt, pro, fibre=fibres, fvn_pct=fvn)
        if ns:
            msgs.append(("NUTRISCORE", f"Nutri-Score non évalué ; valeur estimée suggérée Foodles : {ns['grade']} (points FSAm={ns['points']})."))

    # Tri et formatage des messages
    ORDER = {"ALLERGENES": 1, "ADDITIFS": 2, "INGREDIENTS": 3, "ORIGINE_BIO": 4, "NUTRISCORE": 5, "FORMAT": 6, "CONVERSION": 7}
    MAX_BULLETS = 10
    msgs_sorted = sorted(msgs, key=lambda x: ORDER.get(x[0], 99))
    seen = set()
    bullets = []
    for tag, m in msgs_sorted:
        if m not in seen:
            seen.add(m)
            bullets.append("• " + m)
        if len(bullets) >= MAX_BULLETS:
            bullets.append("• ... (autres points disponibles sur demande)")
            break
    
    return "\n".join(bullets)

# ===== FONCTION PRINCIPALE EXACTE =====

def run_foodles_validator(
    supplier_file: Path,
    additives_workbook: Path | None = None,
    out_prefix: str | None = None
):
    """Fonction principale exacte de QC_1.html"""
    global AUT_TOL, NON_AUT
    
    # Vérifications de présence
    if not additives_workbook or not additives_workbook.exists():
        raise RuntimeError("❌ Classeur Additifs introuvable. Place un .xlsx valide.")
    if not supplier_file or not supplier_file.exists():
        raise RuntimeError(f"❌ Fichier fournisseur introuvable : {supplier_file}")

    # 1) Charger "Fichier : Base à remplir"
    xls = pd.ExcelFile(supplier_file)
    base_sheet = find_base_sheet(xls)
    df = pd.read_excel(xls, base_sheet, header=0, dtype=object)

    # 2) Mapping strict des colonnes
    colmap = build_map_strict(list(df.columns))
    missing_req = [k for k in ["id", "nom", "ing"] if colmap.get(k) not in df.columns]
    if missing_req:
        raise RuntimeError(
            "❌ Colonnes manquantes dans « Fichier : Base à remplir » : " +
            ", ".join(missing_req) +
            ". Merci d'utiliser les entêtes canoniques Foodles (Code interne, Nom, Ingrédients…)."
        )

    # 3) Référentiels additifs
    AUT_TOL, NON_AUT = load_additives_from_workbook(additives_workbook)
    
    # 3b) Référentiels allergènes
    allergen_file = Path("Allergenes_14_obligatoires.xlsx")
    if allergen_file.exists():
        allergen_data = load_allergens_from_workbook(allergen_file)
        # Mettre à jour les synonymes d'allergènes globaux
        ALLERGEN_SYNONYMS.update(allergen_data)
    
    # 3c) Référentiels Nutri-Score
    nutriscore_file = Path("Nutri-Score analysis_Outil_Calcul_Nutri-Score pour fichier INCO.xlsx")
    if nutriscore_file.exists():
        nutriscore_data = load_nutriscore_from_workbook(nutriscore_file)
        print(f"✅ Données Nutri-Score chargées : {len(nutriscore_data)} feuilles trouvées")

    # 4) Colonnes + conversions
    kcal_ser = colget(df, colmap, "kcal", "float")
    kj_ser = colget(df, colmap, "kj", "float")
    salt_ser = colget(df, colmap, "salt", "float")
    sodium_ser = colget(df, colmap, "sodium", "float")

    kcal_conv = kcal_ser.copy()
    kcal_flag = (kcal_conv.isna()) & (kj_ser.notna())
    kcal_conv[kcal_flag] = kj_ser[kcal_flag] / 4.184

    salt_conv = salt_ser.copy()
    salt_flag = (salt_conv.isna()) & (sodium_ser.notna())
    salt_conv[salt_flag] = sodium_ser[salt_flag] * 2.5 / 1000.0

    base = pd.DataFrame({
        "id": colget(df, colmap, "id", "str"),
        "nom": colget(df, colmap, "nom", "str"),
        "ing": colget(df, colmap, "ing", "str"),
        "all": colget(df, colmap, "all", "str"),
        "add": colget(df, colmap, "add", "str"),
        "kcal": kcal_conv,
        "sat": colget(df, colmap, "sat", "float"),
        "sug": colget(df, colmap, "sug", "float"),
        "pro": colget(df, colmap, "pro", "float"),
        "salt": salt_conv,
        "ns": colget(df, colmap, "ns", "str"),
        "fibres": colget(df, colmap, "fibres", "float"),
        "fvn": colget(df, colmap, "fvn", "float"),
    })

    # 5) Rejet minimal (ID & Nom vides)
    dropped_rows = []
    kept = []
    for i, r in base.iterrows():
        pid = str(r["id"] or "").strip()
        nom = str(r["nom"] or "").strip()
        if not pid and not nom:
            d = r.to_dict()
            d["__raison_rejet__"] = "id & nom vides"
            d["__index_source__"] = int(i)
            dropped_rows.append(d)
            continue
        kept.append(r)
    base2 = pd.DataFrame(kept).reset_index(drop=True)

    # 6) Règles Foodles
    rows = []
    for i, r in base2.iterrows():
        # Traitement spécial pour l'ID : convertir en string et supprimer les décimales inutiles
        raw_id = r["id"]
        if pd.notna(raw_id) and str(raw_id).strip() != "":
            # Si c'est un nombre, le convertir en entier puis en string pour éviter les décimales
            try:
                if isinstance(raw_id, (int, float)) and not pd.isna(raw_id):
                    pid = str(int(float(raw_id)))
                else:
                    pid = str(raw_id).strip()
            except (ValueError, TypeError):
                pid = str(raw_id).strip()
        else:
            pid = f"ROW-{i+1}"
        
        nom = r["nom"] if pd.notna(r["nom"]) else ""
        ing = r["ing"] if pd.notna(r["ing"]) else ""

        converted_flags = {
            "kcal_from_kj": bool(kcal_flag.iloc[i]) if i < len(kcal_flag) else False,
            "salt_from_sodium": bool(salt_flag.iloc[i]) if i < len(salt_flag) else False
        }

        corr = rules_row(
            nom, ing,
            r.get("kcal"), r.get("sug"), r.get("sat"), r.get("salt"), r.get("pro"),
            fibres=r.get("fibres"), fvn=r.get("fvn"), ns_declared=r.get("ns", ""),
            converted_flags=converted_flags,
            aut_tol=AUT_TOL, non_aut=NON_AUT
        )

        rows.append({
            "Identifiant produit": pid,
            "Nom Produit": nom,
            "Ingrédients déclarés": (ing or "").replace("\n", ", ").strip(),
            "Corrections (FR)": corr
        })

    out = pd.DataFrame(rows, columns=["Identifiant produit", "Nom Produit", "Ingrédients déclarés", "Corrections (FR)"])

    # 7) Diagnostics
    diag = {}
    diag["mapping_colonnes"] = pd.DataFrame({"clé": list(colmap.keys()), "colonne détectée": [colmap[k] for k in colmap]})
    diag["lignes_rejetées"] = pd.DataFrame(dropped_rows) if dropped_rows else pd.DataFrame(columns=list(base.columns) + ["__raison_rejet__", "__index_source__"])
    diag["compteurs"] = pd.DataFrame([{
        "feuille_choisie": str(base_sheet),
        "produits_totaux_detectés": int(len(base)),
        "produits_rejetés": int(len(diag["lignes_rejetées"])),
        "produits_conservés": int(len(out)),
    }])
    
    def count_tag(s, tag_text):
        return int(tag_text in (s or ""))
    
    stats = {
        "ALLERGENES": out["Corrections (FR)"].apply(lambda s: count_tag(s, "Mettre l'allergène")).sum(),
        "ADDITIFS_KO": out["Corrections (FR)"].apply(lambda s: count_tag(s, "Additifs NON autorisés")).sum(),
        "ADDITIFS_TOL": out["Corrections (FR)"].apply(lambda s: count_tag(s, "Additifs autorisés tolérés")).sum(),
        "ADDITIFS_AVERIF": out["Corrections (FR)"].apply(lambda s: count_tag(s, "Additifs à vérifier")).sum(),
        "ING_POURC": out["Corrections (FR)"].apply(lambda s: count_tag(s, "Pourcentages:")).sum(),
        "FORMAT": out["Corrections (FR)"].apply(lambda s: count_tag(s, "FORMAT")).sum(),
        "NS_MISSING_SUGGEST": out["Corrections (FR)"].apply(lambda s: count_tag(s, "Nutri-Score non évalué")).sum()
    }
    diag["stats"] = pd.DataFrame([stats])

    # 8) Exports
    prefix = out_prefix or supplier_file.stem.replace(" ", "_")
    out_csv = f"Corrections_{prefix}_FR.csv"
    out_xlsx = f"rapport_diagnostics_{prefix}.xlsx"

    out.to_csv(out_csv, index=False, encoding="utf-8-sig", sep=";", quoting=csv.QUOTE_ALL, lineterminator="\r\n")
    with pd.ExcelWriter(out_xlsx, engine="openpyxl") as w:
        for name, df_ in diag.items():
            df_.to_excel(w, index=False, sheet_name=name[:31])

    return out, {"csv": Path(out_csv), "diag": Path(out_xlsx)}

# ===== FONCTION BUILD_QC_CSV POUR COMPATIBILITÉ =====

def build_qc_csv(df_input: pd.DataFrame, first_n: int = None) -> pd.DataFrame:
    """Fonction de compatibilité pour l'interface Streamlit"""
    try:
        # Créer un fichier temporaire avec les données
        import tempfile
        import os
        
        # Limiter le nombre de lignes si spécifié
        if first_n is not None:
            df_input = df_input.head(first_n)
        
        # Créer un fichier Excel temporaire
        with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as tmp_file:
            # Créer un classeur avec la feuille "Base à remplir"
            with pd.ExcelWriter(tmp_file.name, engine='openpyxl') as writer:
                df_input.to_excel(writer, sheet_name='Base à remplir', index=False)
            
            supplier_file = Path(tmp_file.name)
        
        # Chercher le fichier d'additifs
        current_dir = Path(__file__).parent
        additives_file = current_dir / "Additifs autorisés_Authorized additives.xlsx"
        
        if not additives_file.exists():
            # Chercher dans le répertoire courant
            for pattern in ["*additif*", "*Additif*", "*ADDITIF*"]:
                for f in current_dir.glob(pattern):
                    if f.suffix.lower() in ['.xlsx', '.xls']:
                        additives_file = f
                        break
                if additives_file.exists():
                    break
        
        if not additives_file.exists():
            raise FileNotFoundError("Fichier d'additifs non trouvé. Assurez-vous que 'Additifs autorisés_Authorized additives.xlsx' est présent.")
        
        # Appeler le validateur principal
        result_df, result_files = run_foodles_validator(supplier_file, additives_file)
        
        # Nettoyer le fichier temporaire
        try:
            os.unlink(supplier_file)
        except:
            pass
            
        return result_df
        
    except Exception as e:
        # Retourner un DataFrame d'erreur
        return pd.DataFrame([{
            "Identifiant produit": "ERREUR",
            "Nom Produit": "Erreur de traitement",
            "Ingrédients déclarés": "",
            "Corrections (FR)": f"Erreur: {str(e)}"
        }])

def load_nutriscore_from_workbook(workbook_path: Path) -> Dict[str, Any]:
    """
    Charge les données de référence Nutri-Score depuis un classeur Excel.
    Retourne un dictionnaire avec les paramètres et seuils Nutri-Score.
    """
    try:
        xls = pd.ExcelFile(workbook_path)
        nutriscore_data = {}
        
        # Parcourir toutes les feuilles pour trouver les données pertinentes
        for sheet_name in xls.sheet_names:
            sheet_lower = sheet_name.lower()
            
            # Chercher les feuilles contenant des données de calcul Nutri-Score
            if any(keyword in sheet_lower for keyword in ['nutri', 'score', 'calcul', 'seuil', 'threshold']):
                try:
                    df = pd.read_excel(xls, sheet_name, header=0, dtype=object)
                    
                    # Stocker les données de la feuille
                    nutriscore_data[sheet_name] = {
                        'columns': list(df.columns),
                        'data': df.to_dict('records')[:10]  # Limiter aux 10 premières lignes
                    }
                    
                    print(f"✅ Feuille Nutri-Score trouvée : {sheet_name}")
                    print(f"   Colonnes : {list(df.columns)}")
                    
                except Exception as e:
                    print(f"⚠️ Erreur lecture feuille {sheet_name} : {e}")
                    continue
        
        if not nutriscore_data:
            print("⚠️ Aucune feuille Nutri-Score identifiée")
            
        return nutriscore_data
        
    except Exception as e:
        print(f"❌ Erreur chargement Nutri-Score : {e}")
        return {}