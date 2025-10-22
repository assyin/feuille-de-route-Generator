# 📦 Guide d'Installation

## Méthode 1 : Avec Environnement Virtuel (Recommandé)

### Étape 1 : Installer python3-venv

```bash
sudo apt update
sudo apt install python3.12-venv
```

### Étape 2 : Créer l'environnement virtuel

```bash
cd Feuille-de-Route-Generateur
python3 -m venv venv
```

### Étape 3 : Activer l'environnement virtuel

```bash
source venv/bin/activate
```

Votre terminal devrait maintenant afficher `(venv)` au début de la ligne.

### Étape 4 : Installer les dépendances

```bash
pip install -r requirements.txt
```

### Étape 5 : Lancer l'application

```bash
streamlit run app.py
```

### Désactiver l'environnement virtuel (quand terminé)

```bash
deactivate
```

---

## Méthode 2 : Installation Système (Alternative)

Si vous ne pouvez pas créer d'environnement virtuel, installez les packages système :

```bash
sudo apt update
sudo apt install python3-pandas python3-openpyxl python3-streamlit
```

**Note** : Les versions système peuvent être plus anciennes.

---

## Méthode 3 : Avec --break-system-packages (Non recommandé)

⚠️ **Attention** : Cette méthode peut affecter votre système Python.

```bash
pip install --break-system-packages -r requirements.txt
```

---

## Méthode 4 : Avec pipx + pip-run

Pour une installation isolée :

```bash
sudo apt install pipx
pipx install streamlit
pipx install pandas
pipx install openpyxl
```

---

## Vérification de l'Installation

Pour vérifier que tout est installé correctement :

### Vérifier Python

```bash
python3 --version
```

Doit afficher : Python 3.8 ou supérieur

### Vérifier les packages

```bash
python3 -c "import pandas; import openpyxl; import streamlit; print('✅ Tous les packages sont installés')"
```

### Lancer les tests

```bash
python3 test_generation.py
```

Si les tests passent (3/3 ✅), l'installation est réussie !

---

## Démarrage Rapide (après installation)

### Avec environnement virtuel

```bash
source venv/bin/activate  # Activer l'environnement
streamlit run app.py      # Lancer l'application
```

### Sans environnement virtuel

```bash
streamlit run app.py
```

L'application s'ouvrira automatiquement dans votre navigateur à `http://localhost:8501`

---

## Dépannage

### Erreur : "streamlit: command not found"

Si streamlit n'est pas dans le PATH :

```bash
# Avec venv activé
python3 -m streamlit run app.py

# Sans venv
python3 -m streamlit run app.py
```

### Erreur : "ModuleNotFoundError: No module named 'streamlit'"

Les dépendances ne sont pas installées. Retournez à l'étape d'installation.

### Erreur : "externally-managed-environment"

Utilisez la Méthode 1 (environnement virtuel) ou la Méthode 2 (packages système).

---

## Script d'Installation Automatique

Créez un fichier `install.sh` :

```bash
#!/bin/bash

echo "🚀 Installation du Générateur de Feuilles de Route"
echo "=================================================="
echo ""

# Vérifier Python
if ! command -v python3 &> /dev/null; then
    echo "❌ Python 3 n'est pas installé"
    exit 1
fi

echo "✅ Python trouvé : $(python3 --version)"
echo ""

# Installer python3-venv si nécessaire
if ! dpkg -l | grep -q python3.12-venv; then
    echo "📦 Installation de python3-venv..."
    sudo apt update
    sudo apt install -y python3.12-venv
fi

# Créer l'environnement virtuel
echo "🔧 Création de l'environnement virtuel..."
python3 -m venv venv

# Activer et installer
echo "📥 Installation des dépendances..."
source venv/bin/activate
pip install --upgrade pip
pip install -r requirements.txt

echo ""
echo "✅ Installation terminée !"
echo ""
echo "Pour démarrer l'application :"
echo "  source venv/bin/activate"
echo "  streamlit run app.py"
```

Rendez-le exécutable et lancez-le :

```bash
chmod +x install.sh
./install.sh
```

---

## Résumé des Commandes

### Installation Complète

```bash
# Installer python3-venv
sudo apt install python3.12-venv

# Créer et activer l'environnement
python3 -m venv venv
source venv/bin/activate

# Installer les dépendances
pip install -r requirements.txt

# Lancer l'application
streamlit run app.py
```

### Utilisation Quotidienne

```bash
# Activer l'environnement
source venv/bin/activate

# Lancer l'application
streamlit run app.py

# Désactiver quand terminé
deactivate
```

---

**Besoin d'aide ?** Consultez le README.md pour plus d'informations.
