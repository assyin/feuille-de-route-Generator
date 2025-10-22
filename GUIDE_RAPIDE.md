# 🚀 Guide de Démarrage Rapide

## Installation en 30 secondes

```bash
# 1. Installer les dépendances
pip install -r requirements.txt

# 2. Démarrer l'application
streamlit run app.py
```

Ou utilisez le script de démarrage :
```bash
./start.sh
```

## Utilisation Simple

### Étape 1 : Télécharger les fichiers
- **Fichier DATA** : Votre fichier de données quotidiennes (ex: DATA-20102025.xlsx)
- **Template** : Le fichier template (Abdelmoumen.xlsx)

### Étape 2 : Sélectionner les paramètres
- **Date** : Choisissez la date dans la liste
- **Mode** :
  - Circuit unique → 1 feuille
  - Tous les circuits → Fichier ZIP avec toutes les feuilles

### Étape 3 : Générer
Cliquez sur "Générer" et téléchargez le(s) fichier(s) !

## Tests Automatiques

Pour vérifier que tout fonctionne :
```bash
python3 test_generation.py
```

## Structure des Fichiers Générés

### Circuit unique
```
ABDELMOUMEN_20-10-2025.xlsx
```

### Tous les circuits
```
Feuilles_de_route_20-10-2025.zip
├── ABDELMOUMEN_20-10-2025.xlsx
├── LA CORNICHE_20-10-2025.xlsx
├── YEM_20-10-2025.xlsx
└── ...
```

## Dépannage Express

### L'application ne démarre pas
```bash
pip install --upgrade streamlit pandas openpyxl
```

### Erreur "Worksheet not found"
Vérifiez que votre fichier DATA contient bien une feuille "Feuil1"

### Aucune donnée générée
- Vérifiez la date sélectionnée
- Vérifiez que le circuit existe pour cette date

## Mapping des Données

| Donnée | → | Colonne Template |
|--------|---|------------------|
| CodeAgence | → | A (Code) |
| NomAgence | → | C (Nom) |
| Caisse (1/0) | → | P (X si 1) |
| GAB (1/0) | → | Q (X si 1) |
| MTbillets + Appel | → | R (BBM-A) |
| MTbillets + Collecte | → | S (BBM-C) |
| MTpieces + Appel | → | T (PM-A) |
| MTpieces + Collecte | → | U (PM-C) |
| KsMAD | → | Z (Numéros sacs) |
| NbrBord | → | AM (BDR MAD) |
| NbrBordDVS | → | AN (BDR DVS) |

## Fonctionnalités

✅ Filtrage automatique par date/circuit
✅ Préservation du formatage Excel
✅ Gestion des cellules fusionnées
✅ Mapping intelligent des checkboxes
✅ Génération individuelle ou en masse
✅ Validation des données
✅ Interface web intuitive
✅ Export ZIP pour génération multiple

## Support

Pour toute question, consultez le **README.md** complet.

---
**Version** : 1.0 | **Date** : Octobre 2025
