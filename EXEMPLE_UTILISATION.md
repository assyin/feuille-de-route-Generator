# 📝 Exemples d'Utilisation

## Cas d'Usage 1 : Génération d'une seule feuille de route

**Scénario** : Vous devez générer la feuille de route du circuit ABDELMOUMEN pour le 20/10/2025.

### Via l'Interface Web

1. Démarrez l'application :
   ```bash
   streamlit run app.py
   ```

2. Téléchargez vos fichiers :
   - DATA : `DATA-20102025.xlsx`
   - Template : `Abdelmoumen.xlsx`

3. Sélectionnez :
   - Date : `20/10/2025`
   - Mode : `Circuit unique`
   - Circuit : `ABDELMOUMEN`

4. Cliquez sur **"Générer la feuille de route"**

5. Téléchargez le fichier : `ABDELMOUMEN_20-10-2025.xlsx`

### Via Code Python

```python
from data_processor import DataProcessor
from excel_generator import ExcelGenerator

# Charger les données
dp = DataProcessor('Models excel/DATA 20102025.xlsx')
dp.load_data()

# Filtrer pour ABDELMOUMEN
filtered = dp.filter_data('20/10/2025', 'ABDELMOUMEN')
print(f"{len(filtered)} opérations trouvées")

# Générer la feuille
eg = ExcelGenerator('Models excel/Abdelmoumen.xlsx')
eg.load_template()
eg.generate_roadmap(filtered, '20/10/2025', 'ABDELMOUMEN', 'output/ABDELMOUMEN.xlsx')

print("✅ Feuille générée !")
```

---

## Cas d'Usage 2 : Génération de toutes les feuilles d'une journée

**Scénario** : Vous devez générer toutes les feuilles de route pour le 20/10/2025 (57 circuits).

### Via l'Interface Web

1. Démarrez l'application

2. Téléchargez vos fichiers

3. Sélectionnez :
   - Date : `20/10/2025`
   - Mode : `Tous les circuits de la date`

4. Cliquez sur **"Générer les feuilles de route"**

5. Téléchargez le fichier ZIP : `Feuilles_de_route_20-10-2025.zip`

6. Extrayez le ZIP pour obtenir 57 fichiers Excel

### Via Code Python

```python
from data_processor import DataProcessor
from excel_generator import ExcelGenerator
import os

dp = DataProcessor('Models excel/DATA 20102025.xlsx')
dp.load_data()

# Obtenir tous les circuits de la date
circuits = dp.get_circuits_for_date('20/10/2025')
print(f"{len(circuits)} circuits à générer")

eg = ExcelGenerator('Models excel/Abdelmoumen.xlsx')
eg.load_template()

# Générer pour chaque circuit
os.makedirs('output', exist_ok=True)
for circuit in circuits:
    filtered = dp.filter_data('20/10/2025', circuit)
    output_path = f'output/{circuit}_20-10-2025.xlsx'

    if eg.generate_roadmap(filtered, '20/10/2025', circuit, output_path):
        print(f"✓ {circuit}: {len(filtered)} opérations")
    else:
        print(f"✗ {circuit}: échec")

print("✅ Génération terminée !")
```

---

## Cas d'Usage 3 : Vérification des données avant génération

**Scénario** : Vous voulez vérifier quels circuits ont des opérations pour une date donnée.

```python
from data_processor import DataProcessor

dp = DataProcessor('Models excel/DATA 20102025.xlsx')
dp.load_data()

# Obtenir les circuits pour une date
circuits = dp.get_circuits_for_date('20/10/2025')

print(f"Date : 20/10/2025")
print(f"Nombre de circuits : {len(circuits)}\n")

# Afficher le détail pour chaque circuit
for circuit in circuits:
    filtered = dp.filter_data('20/10/2025', circuit)
    print(f"  {circuit:25s} : {len(filtered):3d} opérations")
```

**Résultat attendu** :
```
Date : 20/10/2025
Nombre de circuits : 57

  ABDELMOUMEN              :  35 opérations
  AIN CHOCK                :   9 opérations
  AIN CHOK                 :  44 opérations
  ...
```

---

## Cas d'Usage 4 : Analyser les données d'un circuit

**Scénario** : Vous voulez voir les détails des opérations d'un circuit avant de générer.

```python
from data_processor import DataProcessor
import pandas as pd

dp = DataProcessor('Models excel/DATA 20102025.xlsx')
dp.load_data()

# Filtrer pour un circuit
filtered = dp.filter_data('20/10/2025', 'ABDELMOUMEN')

# Afficher les colonnes importantes
display_cols = ['CodeAgence', 'NomAgence', 'type', 'MTbillets', 'MTpieces',
                'caisse', 'gab', 'NbrBord', 'etat']

print(filtered[display_cols].to_string())
```

---

## Cas d'Usage 5 : Validation des données

**Scénario** : Vérifier si le fichier DATA contient des erreurs.

```python
from data_processor import DataProcessor

dp = DataProcessor('Models excel/DATA 20102025.xlsx')
dp.load_data()

# Valider
is_valid, errors = dp.validate_data()

if is_valid:
    print("✅ Toutes les données sont valides")
else:
    print("⚠️ Avertissements détectés :")
    for error in errors:
        print(f"  - {error}")
```

---

## Cas d'Usage 6 : Génération automatisée quotidienne

**Scénario** : Script à exécuter chaque jour pour générer toutes les feuilles.

```python
from data_processor import DataProcessor
from excel_generator import ExcelGenerator
from datetime import datetime
import os
import zipfile

# Date du jour (format dd/mm/yyyy)
today = datetime.now().strftime('%d/%m/%Y')

print(f"Génération des feuilles de route pour {today}")

# Charger les données
dp = DataProcessor('DATA.xlsx')  # Votre fichier DATA du jour
if not dp.load_data():
    print("❌ Erreur chargement données")
    exit(1)

# Obtenir les circuits
circuits = dp.get_circuits_for_date(today)
print(f"✓ {len(circuits)} circuits à traiter")

# Générer
eg = ExcelGenerator('Template.xlsx')
eg.load_template()

output_dir = f'output_{today.replace("/", "-")}'
os.makedirs(output_dir, exist_ok=True)

generated_files = []

for idx, circuit in enumerate(circuits, 1):
    print(f"[{idx}/{len(circuits)}] Génération de {circuit}...")

    filtered = dp.filter_data(today, circuit)
    output_path = os.path.join(output_dir, f'{circuit}_{today.replace("/", "-")}.xlsx')

    if eg.generate_roadmap(filtered, today, circuit, output_path):
        generated_files.append(output_path)

# Créer un ZIP
zip_filename = f'Feuilles_de_route_{today.replace("/", "-")}.zip'
with zipfile.ZipFile(zip_filename, 'w', zipfile.ZIP_DEFLATED) as zipf:
    for file in generated_files:
        zipf.write(file, os.path.basename(file))

print(f"\n✅ {len(generated_files)} feuilles générées")
print(f"📦 Archive créée : {zip_filename}")
```

---

## Cas d'Usage 7 : Génération avec paramètres personnalisés

**Scénario** : Générer seulement certains circuits spécifiques.

```python
from data_processor import DataProcessor
from excel_generator import ExcelGenerator

# Circuits à générer
circuits_demandes = ['ABDELMOUMEN', 'LA CORNICHE', 'YEM']

dp = DataProcessor('Models excel/DATA 20102025.xlsx')
dp.load_data()

eg = ExcelGenerator('Models excel/Abdelmoumen.xlsx')
eg.load_template()

for circuit in circuits_demandes:
    filtered = dp.filter_data('20/10/2025', circuit)

    if not filtered.empty:
        output_path = f'output/{circuit}.xlsx'
        eg.generate_roadmap(filtered, '20/10/2025', circuit, output_path)
        print(f"✓ {circuit}: {len(filtered)} opérations")
    else:
        print(f"⚠️ {circuit}: aucune donnée")
```

---

## Notes Importantes

### Format de Date
Toujours utiliser le format **dd/mm/yyyy** :
- ✅ `20/10/2025`
- ❌ `2025-10-20`
- ❌ `10/20/2025`

### Nom des Circuits
Le nom du circuit doit correspondre exactement à celui dans la colonne `secteur` :
- ✅ `ABDELMOUMEN` (majuscules)
- ❌ `abdelmoumen` (minuscules)
- ❌ `Abdelmoumen` (casse mixte)

### Chemins de Fichiers
Utilisez des chemins relatifs ou absolus valides :
- ✅ `Models excel/DATA 20102025.xlsx`
- ✅ `/chemin/absolu/DATA.xlsx`
- ❌ `DATA.xlsx` (si le fichier n'est pas dans le dossier courant)

---

**Pour plus d'informations, consultez le README.md**
