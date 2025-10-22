#!/bin/bash

echo "╔════════════════════════════════════════════════════════════════╗"
echo "║   🚀 Installation du Générateur de Feuilles de Route          ║"
echo "╚════════════════════════════════════════════════════════════════╝"
echo ""

# Vérifier Python
if ! command -v python3 &> /dev/null; then
    echo "❌ Python 3 n'est pas installé"
    echo "   Installez-le avec: sudo apt install python3"
    exit 1
fi

echo "✅ Python trouvé : $(python3 --version)"
echo ""

# Option 1 : Essayer avec venv
echo "📦 Tentative d'installation avec environnement virtuel..."
echo ""

# Vérifier si python3-venv est disponible
if python3 -m venv --help &> /dev/null; then
    echo "✅ python3-venv est disponible"

    # Créer l'environnement virtuel
    if [ ! -d "venv" ]; then
        echo "🔧 Création de l'environnement virtuel..."
        python3 -m venv venv
    else
        echo "✅ Environnement virtuel déjà existant"
    fi

    # Activer et installer
    echo "📥 Installation des dépendances..."
    source venv/bin/activate
    pip install --upgrade pip -q
    pip install -r requirements.txt

    echo ""
    echo "╔════════════════════════════════════════════════════════════════╗"
    echo "║              ✅ Installation Réussie !                         ║"
    echo "╚════════════════════════════════════════════════════════════════╝"
    echo ""
    echo "Pour démarrer l'application :"
    echo "  1. source venv/bin/activate"
    echo "  2. streamlit run app.py"
    echo ""

else
    # python3-venv non disponible
    echo "⚠️  python3-venv n'est pas installé"
    echo ""
    echo "Choisissez une option :"
    echo ""
    echo "  1) Installer python3-venv (recommandé)"
    echo "     sudo apt install python3.12-venv"
    echo "     puis relancez ./install.sh"
    echo ""
    echo "  2) Installer avec --break-system-packages (non recommandé)"
    echo "     pip install --break-system-packages -r requirements.txt"
    echo ""
    echo "  3) Installer les packages système"
    echo "     sudo apt install python3-pandas python3-openpyxl python3-streamlit"
    echo ""

    read -p "Voulez-vous installer python3-venv maintenant ? (o/n) " -n 1 -r
    echo ""

    if [[ $REPLY =~ ^[Oo]$ ]]; then
        echo "📦 Installation de python3-venv..."
        sudo apt update
        sudo apt install -y python3.12-venv

        echo ""
        echo "✅ python3-venv installé. Relancez ./install.sh"
    fi
fi
