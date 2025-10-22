# 🚚 Générateur de Feuilles de Route de Transport de Fonds

Application Python automatisée pour générer des feuilles de route de transport de fonds à partir de données quotidiennes.

## 📋 Description

Cette application automatise le processus fastidieux de création manuelle des feuilles de route de circuits de collecte/livraison. Elle prend en entrée un fichier de données quotidiennes et génère automatiquement des feuilles de route formatées selon le template fourni.

### Fonctionnalités principales

✅ **Filtrage automatique** des données par date et circuit
✅ **Génération individuelle** pour un circuit spécifique
✅ **Génération en masse** de tous les circuits d'une date
✅ **Préservation du formatage** Excel (cellules fusionnées, bordures, styles)
✅ **Mapping intelligent** des colonnes avec logique conditionnelle
✅ **Validation des données** avec messages d'erreur clairs
✅ **Interface web simple** et intuitive avec Streamlit
✅ **Téléchargement** individuel ou groupé (fichier ZIP)

## 🛠️ Installation

### Prérequis

- Python 3.8 ou supérieur
- pip (gestionnaire de paquets Python)

### Étapes d'installation

1. **Cloner ou télécharger le projet**

```bash
cd Feuille-de-Route-Generateur
```

2. **Installer les dépendances**

```bash
pip install -r requirements.txt
```

Les bibliothèques suivantes seront installées :
- `pandas` : Manipulation des données
- `openpyxl` : Lecture/écriture de fichiers Excel
- `streamlit` : Interface web
- `python-dateutil` : Gestion des dates

## 🚀 Utilisation

### Démarrer l'application

```bash
streamlit run app.py
```

L'application s'ouvrira automatiquement dans votre navigateur par défaut à l'adresse `http://localhost:8501`

### Guide d'utilisation pas à pas

#### 1. Chargement des fichiers

- **Fichier DATA** : Téléchargez votre fichier de données quotidiennes (ex: `DATA-20102025.xlsx`)
- **Template** : Téléchargez le fichier template (ex: `Abdelmoumen.xlsx`)

L'application charge automatiquement les données et affiche le nombre d'opérations détectées.

#### 2. Sélection des paramètres

- **Date** : Sélectionnez la date dans la liste déroulante (dates détectées dans le fichier DATA)
- **Mode de génération** :
  - **Circuit unique** : Générer une seule feuille de route pour un circuit spécifique
  - **Tous les circuits** : Générer toutes les feuilles de route pour la date sélectionnée

#### 3. Prévisualisation

Vérifiez le nombre d'opérations détectées et consultez un aperçu des données filtrées.

#### 4. Génération

Cliquez sur **"Générer la/les feuille(s) de route"**

- **Mode circuit unique** : Téléchargement direct du fichier Excel généré
- **Mode tous les circuits** : Téléchargement d'un fichier ZIP contenant toutes les feuilles

### Exemple de nom de fichier généré

- Circuit unique : `Abdelmoumen_20-10-2025.xlsx`
- Tous les circuits : `Feuilles_de_route_20-10-2025.zip`

## 📊 Structure des Fichiers

### Fichier DATA (source)

Le fichier doit contenir une feuille nommée **"Feuil1"** avec les colonnes suivantes :

| Colonne | Description | Type | Obligatoire |
|---------|-------------|------|-------------|
| Date | Date de l'opération | dd/mm/yyyy | Oui |
| secteur | Nom du circuit | Texte | Oui |
| CodeAgence | Code de l'agence | Texte | Oui |
| NomAgence | Nom de l'agence | Texte | Oui |
| type | Type d'opération | "Appel" ou "Collecte" | Oui |
| MTbillets | Montant en billets | Nombre | Non |
| MTpieces | Montant en pièces | Nombre | Non |
| caisse | Opération caisse | 0 ou 1 | Non |
| gab | Opération GAB | 0 ou 1 | Non |
| KsMAD | Numéros de sacs | Texte | Non |
| NbrBord | Nombre de bordereaux MAD | Nombre | Non |
| NbrBordDVS | Nombre de bordereaux DVS | Nombre | Non |
| HA | Heure d'arrivée | HH:MM | Non |
| HD | Heure de départ | HH:MM | Non |
| commentaire | Observations | Texte | Non |
| etat | État de l'opération | Texte | Non |

### Template Excel

Le template doit contenir une feuille **"Model vide"** avec :

- **Ligne 2, Col J** : Date
- **Ligne 4, Col J** : Nom du circuit
- **À partir de la ligne 8** : Données des opérations

## 🔧 Logique de Mapping

### Colonnes directes

| Colonne DATA | → | Colonne Template |
|--------------|---|------------------|
| CodeAgence | → | Col A (Code) |
| NomAgence | → | Col C (Nom) |
| KsMAD | → | Col Z (Numéros de sacs) |
| NbrBord | → | Col AM (BDR MAD) |
| NbrBordDVS | → | Col AN (BDR DVS) |
| HA | → | Col AO (Arrivée) |
| HD | → | Col AQ (Départ) |
| commentaire | → | Col AS (Observations) |
| etat | → | Col AV (Vérif. Fin de mission) |

### Colonnes avec checkboxes

**Caisse (Col P)** : Coché "X" si `caisse = 1`
**GAB (Col Q)** : Coché "X" si `gab = 1`

### Colonnes avec logique conditionnelle (Appel/Collecte)

#### BBM - Billets Banque Marocains (Cols R-S)
- Si `type = "Appel"` ET `MTbillets > 0` → Cocher Col R (A)
- Si `type = "Collecte"` ET `MTbillets > 0` → Cocher Col S (C)

#### PM - Pièces de Monnaie (Cols T-U)
- Si `type = "Appel"` ET `MTpieces > 0` → Cocher Col T (A)
- Si `type = "Collecte"` ET `MTpieces > 0` → Cocher Col U (C)

#### BBE - Billets Banque Étrangers (Cols V-W)
- Si `type = "Appel"` ET `NbrBordDVS > 0` → Cocher Col V (A)
- Si `type = "Collecte"` ET `NbrBordDVS > 0` → Cocher Col W (C)

#### CHQ - Chèques (Cols X-Y)
- Non implémenté (aucune règle spécifique définie)

## 📁 Structure du Projet

```
Feuille-de-Route-Generateur/
│
├── app.py                      # Application Streamlit principale
├── data_processor.py           # Module de traitement des données
├── excel_generator.py          # Module de génération Excel
├── requirements.txt            # Dépendances Python
├── README.md                   # Documentation
│
├── Models excel/               # Dossier des fichiers exemple
│   ├── DATA 20102025.xlsx      # Fichier de données exemple
│   └── Abdelmoumen.xlsx        # Template exemple
│
└── output/                     # Dossier des fichiers générés (créé automatiquement)
```

## 🐛 Dépannage

### Erreur "Worksheet named 'DATA' not found"

Le fichier DATA doit contenir une feuille nommée **"Feuil1"**. Vérifiez le nom de la feuille dans votre fichier.

### Erreur "Colonnes manquantes"

Assurez-vous que votre fichier DATA contient toutes les colonnes obligatoires listées dans la section "Structure des Fichiers".

### Aucune donnée générée

Vérifiez que :
- La date sélectionnée existe dans le fichier DATA
- Le circuit sélectionné existe pour cette date
- Le format de date est correct (dd/mm/yyyy)

### Problème de formatage dans le fichier généré

Assurez-vous que le template contient bien une feuille **"Model vide"** avec le formatage de base (bordures, cellules fusionnées, etc.).

## 🔄 Workflow de l'Application

```
1. Upload fichier DATA + Template
         ↓
2. Chargement et validation des données
         ↓
3. Sélection date + circuit(s)
         ↓
4. Filtrage des données
         ↓
5. Copie du template vierge
         ↓
6. Remplissage de l'en-tête (date, circuit)
         ↓
7. Pour chaque opération :
   - Mapper les colonnes directes
   - Appliquer la logique conditionnelle
   - Gérer les checkboxes
         ↓
8. Sauvegarde du fichier
         ↓
9. Téléchargement (fichier unique ou ZIP)
```

## 📝 Notes Techniques

- **Préservation du formatage** : Utilise `openpyxl` en mode lecture-écriture pour conserver les styles
- **Gestion des doublons** : Chaque opération d'une même agence génère une ligne distincte
- **Performance** : Optimisé avec pandas pour traiter 2000+ opérations rapidement
- **Validation** : Vérification automatique des colonnes et types de données

## 🆘 Support

Pour toute question ou problème :

1. Vérifiez que vos fichiers respectent la structure décrite
2. Consultez la section "Dépannage"
3. Vérifiez les messages d'erreur dans l'interface Streamlit

## 📄 Licence

Ce projet est développé pour un usage interne de gestion de transport de fonds.

---

**Version** : 1.0
**Dernière mise à jour** : Octobre 2025
