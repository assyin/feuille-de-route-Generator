#!/bin/bash

# Script de démarrage de l'application

echo "🚚 Générateur de Feuilles de Route de Transport de Fonds"
echo "========================================================"
echo ""

# Vérifier si Python est installé
if ! command -v python3 &> /dev/null; then
    echo "❌ Python 3 n'est pas installé. Veuillez l'installer d'abord."
    exit 1
fi

# Vérifier si streamlit est installé
if ! python3 -c "import streamlit" 2>/dev/null; then
    echo "📦 Installation des dépendances..."
    pip install -r requirements.txt
    echo ""
fi

# Démarrer l'application
echo "🚀 Démarrage de l'application..."
echo "   L'application s'ouvrira dans votre navigateur"
echo ""

streamlit run app.py --server.port=8502
