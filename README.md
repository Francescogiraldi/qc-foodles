# 🔍 QC Foodles - Contrôle Qualité

Application web de contrôle qualité pour les données produits Foodles, développée avec Streamlit et Python.

## 📋 Description

QC Foodles est une application de validation automatique des données produits qui vérifie la conformité des informations nutritionnelles, des ingrédients, des allergènes et des additifs selon les standards Foodles. L'application génère automatiquement des rapports de correction et des diagnostics détaillés.

## ✨ Fonctionnalités

### 🎯 Validation Automatique
- **Mapping intelligent des colonnes** : Détection automatique des colonnes dans les fichiers Excel
- **Validation des règles Foodles** : Application des règles métier spécifiques
- **Contrôle des additifs** : Vérification contre la liste des additifs autorisés/interdits
- **Détection des allergènes** : Identification des allergènes obligatoires
- **Calcul Nutri-Score** : Validation des données nutritionnelles

### 📊 Rapports et Diagnostics
- **Rapport de corrections** : CSV avec suggestions d'amélioration
- **Diagnostic détaillé** : Fichier Excel avec statistiques complètes
- **Métriques en temps réel** : Taux de conformité et statistiques

### 🔧 Intégration des Référentiels
- **Additifs autorisés** : `Additifs autorisés_Authorized additives.xlsx`
- **Allergènes obligatoires** : `Allergenes_14_obligatoires.xlsx`
- **Nutri-Score** : `Nutri-Score analysis_Outil_Calcul_Nutri-Score pour fichier INCO.xlsx`

## 🚀 Installation

### Prérequis
- Python 3.8+
- pip

### Installation locale

1. **Cloner le repository**
```bash
git clone https://github.com/votre-username/qc-foodles.git
cd qc-foodles
```

2. **Installer les dépendances**
```bash
pip install -r requirements.txt
```

3. **Lancer l'application**
```bash
streamlit run app.py
```

4. **Accéder à l'application**
Ouvrez votre navigateur à l'adresse : `http://localhost:8501`

### Installation avec Docker

1. **Construire l'image**
```bash
docker build -t qc-foodles .
```

2. **Lancer le conteneur**
```bash
docker run -p 8501:8501 qc-foodles
```

3. **Avec Docker Compose**
```bash
docker-compose up
```

## 📖 Utilisation

### 1. Chargement du fichier
- Cliquez sur "📁 Choisissez un fichier Excel"
- Sélectionnez votre fichier (.xlsx ou .xls)
- L'application détecte automatiquement la feuille de données

### 2. Configuration
- Vérifiez la feuille sélectionnée
- Ajustez le nombre de lignes à traiter (1-100)
- Consultez l'aperçu des données

### 3. Génération du rapport
- Cliquez sur "🚀 Générer le CSV de contrôle qualité"
- Consultez les résultats et statistiques
- Téléchargez le fichier CSV de corrections

## 📁 Structure du Projet

```
qc-foodles/
├── app.py                                          # Application Streamlit principale
├── generate_qc_foodles.py                         # Moteur de validation
├── requirements.txt                               # Dépendances Python
├── Dockerfile                                     # Configuration Docker
├── docker-compose.yml                            # Orchestration Docker
├── README.md                                      # Documentation
├── .gitignore                                     # Fichiers à ignorer
├── Additifs autorisés_Authorized additives.xlsx  # Référentiel additifs
├── Allergenes_14_obligatoires.xlsx               # Référentiel allergènes
└── Nutri-Score analysis_Outil_Calcul_Nutri-Score pour fichier INCO.xlsx
```

## 🔧 Configuration

### Colonnes Attendues

L'application recherche automatiquement ces colonnes dans vos fichiers :

| Type | Colonnes Recherchées |
|------|---------------------|
| **Identifiant** | Code interne, Identifiant, ID, Code, Référence |
| **Nom produit** | Nom, Nom du produit, Produit, Dénomination |
| **Ingrédients** | Ingrédients, Liste d'ingrédients, Composition |
| **Allergènes** | Allergènes, Allergenes, Allergens |
| **Additifs** | Additifs, Additives |
| **Nutrition** | Énergie (kcal/100g), Sucres (g/100g), etc. |

### Format de Sortie

Le CSV généré contient 4 colonnes principales :
- **Identifiant produit** : Identifiant unique du produit
- **Nom Produit** : Nom commercial du produit
- **Ingrédients déclarés** : Liste des ingrédients
- **Corrections (FR)** : Suggestions de corrections et améliorations

## 🛠️ Développement

### Architecture

- **Frontend** : Streamlit pour l'interface utilisateur
- **Backend** : Python avec pandas pour le traitement des données
- **Validation** : Moteur de règles métier personnalisé
- **Export** : CSV et Excel pour les rapports

### Règles de Validation

1. **Champs obligatoires** : Vérification des données nutritionnelles
2. **Cohérence Nom ↔ Ingrédients** : Validation de la correspondance
3. **Additifs** : Contrôle contre les listes autorisées/interdites
4. **Allergènes** : Détection et signalement obligatoire
5. **Format** : Validation des formats de données
6. **Nutri-Score** : Calcul et validation automatique

## 📊 Métriques et Diagnostics

L'application génère automatiquement :
- **Mapping des colonnes** : Correspondance détectée
- **Lignes rejetées** : Produits non conformes
- **Statistiques** : Compteurs par type d'erreur
- **Taux de conformité** : Pourcentage de réussite

## 🤝 Contribution

1. Fork le projet
2. Créez une branche feature (`git checkout -b feature/AmazingFeature`)
3. Committez vos changements (`git commit -m 'Add some AmazingFeature'`)
4. Push vers la branche (`git push origin feature/AmazingFeature`)
5. Ouvrez une Pull Request

## 📝 Licence

Ce projet est sous licence MIT. Voir le fichier `LICENSE` pour plus de détails.

## 🆘 Support

Pour toute question ou problème :
1. Consultez la documentation
2. Vérifiez les issues existantes
3. Créez une nouvelle issue si nécessaire

## 🔄 Changelog

### v1.0.0 (2024)
- ✅ Interface Streamlit complète
- ✅ Validation des règles Foodles
- ✅ Intégration des référentiels (additifs, allergènes, Nutri-Score)
- ✅ Génération de rapports automatiques
- ✅ Support Docker
- ✅ Formatage correct des codes internes

---

**Développé avec ❤️ pour Foodles**