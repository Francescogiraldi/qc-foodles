# 🚀 Configuration GitHub - QC Foodles

Ce guide vous explique comment créer un repository GitHub et pousser votre projet.

## 📋 Prérequis

1. **Compte GitHub** : Assurez-vous d'avoir un compte sur [GitHub.com](https://github.com)
2. **Git configuré** : Vérifiez votre configuration Git locale

```bash
git config --global user.name "Votre Nom"
git config --global user.email "votre.email@example.com"
```

## 🔧 Étapes de Configuration

### 1. Créer un Repository sur GitHub

1. Connectez-vous à [GitHub.com](https://github.com)
2. Cliquez sur le bouton **"New"** ou **"+"** → **"New repository"**
3. Remplissez les informations :
   - **Repository name** : `qc-foodles` (ou le nom de votre choix)
   - **Description** : `Application de contrôle qualité pour les données produits Foodles`
   - **Visibility** : Choisissez Public ou Private selon vos besoins
   - ⚠️ **NE PAS** cocher "Add a README file" (nous en avons déjà un)
   - ⚠️ **NE PAS** ajouter .gitignore ou license (déjà présents)
4. Cliquez sur **"Create repository"**

### 2. Connecter votre Repository Local

Après création, GitHub vous donnera des instructions. Utilisez la section **"push an existing repository from the command line"** :

```bash
# Ajouter l'origine remote (remplacez YOUR_USERNAME et YOUR_REPO_NAME)
git remote add origin https://github.com/YOUR_USERNAME/YOUR_REPO_NAME.git

# Renommer la branche principale en 'main' (optionnel, recommandé)
git branch -M main

# Pousser vers GitHub
git push -u origin main
```

### 3. Commandes Complètes

Voici les commandes exactes à exécuter dans votre terminal :

```bash
# 1. Vérifier le statut de votre repository local
git status

# 2. Ajouter l'origine remote (REMPLACEZ L'URL par la vôtre)
git remote add origin https://github.com/VOTRE_USERNAME/qc-foodles.git

# 3. Vérifier que l'origine a été ajoutée
git remote -v

# 4. Renommer la branche en 'main' (optionnel)
git branch -M main

# 5. Pousser vers GitHub
git push -u origin main
```

### 4. Vérification

Après le push, vous devriez voir :
- ✅ Tous vos fichiers sur GitHub
- ✅ Le README.md affiché automatiquement
- ✅ L'historique des commits

## 🔐 Authentification

### Option 1 : HTTPS avec Token (Recommandé)
1. Allez dans **Settings** → **Developer settings** → **Personal access tokens** → **Tokens (classic)**
2. Générez un nouveau token avec les permissions `repo`
3. Utilisez ce token comme mot de passe lors du push

### Option 2 : SSH (Avancé)
1. Générez une clé SSH : `ssh-keygen -t ed25519 -C "votre.email@example.com"`
2. Ajoutez la clé publique à GitHub : **Settings** → **SSH and GPG keys**
3. Utilisez l'URL SSH : `git@github.com:USERNAME/REPO.git`

## 📁 Structure du Repository

Votre repository GitHub contiendra :

```
qc-foodles/
├── 📄 README.md                    # Documentation principale
├── 🐍 app.py                       # Application Streamlit
├── ⚙️ generate_qc_foodles.py       # Moteur de validation
├── 📋 requirements.txt             # Dépendances Python
├── 🐳 Dockerfile                   # Configuration Docker
├── 🐳 docker-compose.yml           # Orchestration Docker
├── 🚫 .gitignore                   # Fichiers à ignorer
├── 📊 Additifs autorisés_*.xlsx    # Référentiel additifs
├── 🔍 Allergenes_14_obligatoires.xlsx # Référentiel allergènes
└── 📈 Nutri-Score analysis_*.xlsx  # Référentiel Nutri-Score
```

## 🚀 Déploiement Automatique (Optionnel)

### GitHub Actions pour CI/CD

Créez `.github/workflows/deploy.yml` pour automatiser le déploiement :

```yaml
name: Deploy QC Foodles

on:
  push:
    branches: [ main ]

jobs:
  deploy:
    runs-on: ubuntu-latest
    steps:
    - uses: actions/checkout@v3
    - name: Set up Python
      uses: actions/setup-python@v3
      with:
        python-version: '3.9'
    - name: Install dependencies
      run: |
        python -m pip install --upgrade pip
        pip install -r requirements.txt
    - name: Run tests
      run: python -m pytest test_integration.py
```

### GitHub Pages (pour documentation)

1. Allez dans **Settings** → **Pages**
2. Source : **Deploy from a branch**
3. Branch : **main** / **root**

## 🔄 Workflow de Développement

### Commits Futurs

```bash
# Ajouter des modifications
git add .

# Commit avec message descriptif
git commit -m "feat: nouvelle fonctionnalité X"

# Pousser vers GitHub
git push origin main
```

### Types de Messages de Commit

- `feat:` Nouvelle fonctionnalité
- `fix:` Correction de bug
- `docs:` Mise à jour documentation
- `style:` Formatage, style
- `refactor:` Refactorisation
- `test:` Ajout/modification tests
- `chore:` Maintenance, configuration

## 🆘 Résolution de Problèmes

### Erreur : "remote origin already exists"
```bash
git remote remove origin
git remote add origin https://github.com/USERNAME/REPO.git
```

### Erreur : "failed to push some refs"
```bash
git pull origin main --allow-unrelated-histories
git push origin main
```

### Erreur d'authentification
- Vérifiez votre token GitHub
- Utilisez `git config --global credential.helper store`

## 📞 Support

- 📖 [Documentation Git](https://git-scm.com/docs)
- 🐙 [GitHub Docs](https://docs.github.com)
- 💬 [GitHub Community](https://github.community)

---

**🎉 Félicitations ! Votre projet QC Foodles est maintenant sur GitHub !**