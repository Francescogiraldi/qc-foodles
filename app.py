import streamlit as st
import pandas as pd
import io
from generate_qc_foodles import build_qc_csv, find_base_sheet

st.set_page_config(
    page_title="QC Foodles - Contrôle Qualité",
    page_icon="🔍",
    layout="wide"
)

st.title("🔍 QC Foodles - Contrôle Qualité")
st.markdown("Application de contrôle qualité pour les données produits Foodles")

# Upload du fichier
uploaded_file = st.file_uploader(
    "📁 Choisissez un fichier Excel",
    type=['xlsx', 'xls'],
    help="Formats supportés: .xlsx, .xls"
)

if uploaded_file is not None:
    try:
        # Lecture du fichier Excel
        xls = pd.ExcelFile(uploaded_file)
        
        # Détection automatique de la feuille de base
        try:
            base_sheet = find_base_sheet(xls)
            st.success(f"✅ Feuille détectée automatiquement: **{base_sheet}**")
        except Exception as e:
            st.warning(f"⚠️ Détection automatique échouée: {e}")
            base_sheet = xls.sheet_names[0]
        
        # Sélection manuelle de la feuille (optionnel)
        selected_sheet = st.selectbox(
            "📋 Feuille à analyser:",
            options=xls.sheet_names,
            index=xls.sheet_names.index(base_sheet) if base_sheet in xls.sheet_names else 0
        )
        
        # Lecture des données
        df_raw = pd.read_excel(xls, selected_sheet)
        
        # Affichage des informations sur le fichier
        st.markdown("### 📊 Informations sur le fichier")
        col1, col2, col3 = st.columns(3)
        
        with col1:
            st.metric("Nombre de lignes", len(df_raw))
        with col2:
            st.metric("Nombre de colonnes", len(df_raw.columns))
        with col3:
            st.metric("Feuille sélectionnée", selected_sheet)
        
        # Aperçu des données
        st.markdown("### 👀 Aperçu des données (10 premières lignes)")
        
        # Préparer l'aperçu avec formatage des codes internes
        df_preview = df_raw.head(10).copy()
        
        # Identifier et formater les colonnes qui pourraient contenir des codes internes
        id_columns = []
        for col in df_preview.columns:
            col_lower = col.lower()
            if any(keyword in col_lower for keyword in ['code', 'id', 'identifiant', 'référence', 'ref', 'ean']):
                id_columns.append(col)
        
        # Formater les colonnes d'ID pour éviter l'affichage avec virgules
        for col in id_columns:
            if col in df_preview.columns:
                df_preview[col] = df_preview[col].apply(
                    lambda x: str(int(float(x))) if pd.notna(x) and str(x).replace('.', '').replace('-', '').isdigit() else str(x) if pd.notna(x) else ''
                )
        
        st.dataframe(df_preview, use_container_width=True)
        
        # Configuration du nombre de lignes à traiter
        firstN = st.slider(
            "🔢 Nombre de lignes à traiter:",
            min_value=1,
            max_value=min(100, len(df_raw)),
            value=min(10, len(df_raw)),
            help="Limitez le nombre de lignes pour un traitement plus rapide"
        )
        
        # Bouton de génération
        if st.button("🚀 Générer le CSV de contrôle qualité", type="primary"):
            with st.spinner("⏳ Génération du CSV en cours..."):
                try:
                    # Génération du CSV QC
                    df_qc = build_qc_csv(df_raw, first_n=firstN)
                    
                    if len(df_qc) == 0:
                        st.error("❌ Aucune donnée générée. Vérifiez que votre fichier contient les colonnes attendues.")
                    else:
                        st.success(f"✅ CSV généré avec succès! {len(df_qc)} lignes traitées.")
                        
                        # Affichage du résultat
                        st.markdown("### 📋 Résultat du contrôle qualité")
                        st.dataframe(df_qc, use_container_width=True)
                        
                        # Statistiques
                        st.markdown("### 📈 Statistiques")
                        col1, col2, col3, col4 = st.columns(4)
                        
                        with col1:
                            st.metric("Produits traités", len(df_qc))
                        with col2:
                            corrections_count = len(df_qc[df_qc["Corrections (FR)"] != ""])
                            st.metric("Produits avec corrections", corrections_count)
                        with col3:
                            success_rate = ((len(df_qc) - corrections_count) / len(df_qc) * 100) if len(df_qc) > 0 else 0
                            st.metric("Taux de conformité", f"{success_rate:.1f}%")
                        with col4:
                            st.metric("Colonnes générées", len(df_qc.columns))
                        
                        # Téléchargement du CSV
                        csv_buffer = io.StringIO()
                        df_qc.to_csv(csv_buffer, index=False, encoding='utf-8-sig')
                        csv_data = csv_buffer.getvalue()
                        
                        st.download_button(
                            label="💾 Télécharger le CSV",
                            data=csv_data,
                            file_name=f"QC_Foodles_{selected_sheet}.csv",
                            mime="text/csv",
                            help="Télécharger le fichier CSV de contrôle qualité"
                        )
                        
                except Exception as e:
                    st.error(f"❌ Erreur lors de la génération: {str(e)}")
                    st.exception(e)
        
    except Exception as e:
        st.error(f"❌ Erreur lors de la lecture du fichier: {str(e)}")
        st.exception(e)

else:
    st.info("👆 Veuillez charger un fichier Excel pour commencer l'analyse.")
    
    # Instructions d'utilisation
    st.markdown("### 📖 Instructions d'utilisation")
    st.markdown("""
    1. **Chargez votre fichier Excel** (.xlsx ou .xls)
    2. **Sélectionnez la feuille** contenant vos données produits
    3. **Configurez le nombre de lignes** à traiter
    4. **Cliquez sur "Générer"** pour lancer le contrôle qualité
    5. **Téléchargez le CSV** avec les corrections suggérées
    
    ### 🔍 Colonnes attendues
    L'application recherche automatiquement ces colonnes dans votre fichier :
    - **Identifiant produit** : code interne, EAN, référence, etc.
    - **Nom produit** : nom, libellé, désignation, etc.
    - **Ingrédients** : ingrédients, composition, liste ingrédients, etc.
    
    ### 📋 Format de sortie
    Le CSV généré contient 4 colonnes :
    - **Identifiant produit** : identifiant unique du produit
    - **Nom Produit** : nom commercial du produit
    - **Ingrédients déclarés** : liste des ingrédients
    - **Corrections (FR)** : suggestions de corrections et améliorations
    """)