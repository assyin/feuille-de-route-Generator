# 📦 Guide du Système de Backup

## Vue d'ensemble

Le système de backup permet de créer, gérer et restaurer des versions nommées de votre code. Tous les backups sont stockés dans le dossier `backups/` avec un index JSON pour faciliter la gestion.

## Fichiers sauvegardés

Le système sauvegarde automatiquement ces 5 fichiers essentiels:
- `excel_generator.py` - Génération des feuilles Excel
- `data_processor.py` - Traitement des données
- `app.py` - Interface Streamlit
- `pdf_generator.py` - Conversion PDF
- `requirements.txt` - Dépendances Python

## Commandes disponibles

### 1. Créer un backup

```bash
python3 backup_manager.py create <nom> [description]
```

**Exemples:**
```bash
# Backup simple
python3 backup_manager.py create "version_stable"

# Backup avec description
python3 backup_manager.py create "avant_modif_pdf" "Version avant ajout de la fonctionnalité PDF"

# Backup avec nom composé
python3 backup_manager.py create "version 1.2.3" "Release candidate"
```

**Notes:**
- Le nom peut contenir des espaces (ils seront remplacés par des underscores)
- Un timestamp unique est automatiquement ajouté
- 5 fichiers sont toujours sauvegardés

### 2. Lister les backups

```bash
python3 backup_manager.py list
```

**Affiche:**
- Index numérique (pour restauration facile)
- Nom du backup
- Date de création
- Description
- Nombre de fichiers
- Nom technique (avec timestamp)

**Exemple de sortie:**
```
📦 BACKUPS DISPONIBLES (2)
================================================================================

[1] version_avec_erreurs
    Date: 2025-10-22T09:25:21.254508
    Description: Version AVANT corrections - avec 394 fusions
    Fichiers: 5
    Nom technique: version_avec_erreurs_20251022_092521

[2] version_corrigee
    Date: 2025-10-22T09:25:08.674719
    Description: Version après corrections des anomalies
    Fichiers: 5
    Nom technique: version_corrigee_20251022_092508
```

### 3. Restaurer un backup

```bash
python3 backup_manager.py restore <nom|index>
```

**Exemples:**
```bash
# Restaurer par index (plus simple)
python3 backup_manager.py restore 1

# Restaurer par nom
python3 backup_manager.py restore version_corrigee

# Restaurer par nom technique complet
python3 backup_manager.py restore version_corrigee_20251022_092508
```

**Sécurité:**
- Un backup de sécurité automatique est créé AVANT la restauration
- Nommé: `pre_restore_safety_YYYYMMDD_HHMMSS`
- Permet d'annuler la restauration si nécessaire

**Processus:**
1. Affiche les détails du backup à restaurer
2. Crée un backup de sécurité de la version actuelle
3. Restaure tous les fichiers du backup sélectionné
4. Affiche le nombre de fichiers restaurés

### 4. Afficher les détails d'un backup

```bash
python3 backup_manager.py show <nom|index>
```

**Exemples:**
```bash
python3 backup_manager.py show 1
python3 backup_manager.py show version_corrigee
```

**Affiche:**
- Toutes les informations du backup
- Liste des fichiers avec leurs tailles
- Statut de chaque fichier (présent/manquant)

**Exemple de sortie:**
```
📦 DÉTAILS DU BACKUP
============================================================
Nom: version_corrigee
Nom technique: version_corrigee_20251022_092508
Date: 2025-10-22T09:25:08.674719
Description: Version après corrections des anomalies
Chemin: backups/version_corrigee_20251022_092508

Fichiers (5):
  ✓ excel_generator.py (23,456 bytes)
  ✓ data_processor.py (15,234 bytes)
  ✓ app.py (12,890 bytes)
  ✓ pdf_generator.py (5,678 bytes)
  ✓ requirements.txt (234 bytes)
```

### 5. Supprimer un backup

```bash
python3 backup_manager.py delete <nom|index>
```

**Exemples:**
```bash
python3 backup_manager.py delete 1
python3 backup_manager.py delete version_ancienne
```

**Sécurité:**
- Demande une confirmation avant suppression
- Tapez "oui", "o", "yes" ou "y" pour confirmer
- Supprime le dossier du backup ET l'entrée dans l'index

## Backups disponibles actuellement

### 1. version_avec_erreurs
**Date:** 22 Octobre 2025, 09:25
**Description:** Version AVANT corrections - avec 394 fusions et paramètres d'impression incorrects

**Problèmes dans cette version:**
- ❌ 394 cellules fusionnées (au lieu de 282)
- ❌ fitToWidth = 1 (devrait être None)
- ❌ print_area défini (devrait être None)
- ❌ 105 lignes pour 44 opérations (devrait être 84)

**À utiliser:** Si vous devez revenir à l'ancienne version pour comparaison

### 2. version_corrigee
**Date:** 22 Octobre 2025, 09:25
**Description:** Version après corrections des anomalies - respect exact du modèle de référence

**Améliorations:**
- ✅ 282 cellules fusionnées (94 par page × 3 pages)
- ✅ fitToWidth = None (comme le modèle)
- ✅ print_area = None (comme le modèle)
- ✅ 84 lignes pour 40 opérations (correct)
- ✅ Utilisation du modèle de référence
- ✅ Pages 2-4 identiques à la page 1

**À utiliser:** Version actuelle recommandée

## Workflow recommandé

### Avant de faire des modifications importantes:

```bash
# 1. Créer un backup de la version actuelle
python3 backup_manager.py create "avant_modif_$(date +%Y%m%d)" "Backup avant modifications du $(date +%d/%m/%Y)"

# 2. Lister les backups pour vérifier
python3 backup_manager.py list

# 3. Faire vos modifications...

# 4. Si tout va bien, créer un nouveau backup
python3 backup_manager.py create "apres_modif_ok" "Modifications testées et validées"

# 5. Si problème, restaurer le backup précédent
python3 backup_manager.py restore 1  # ou le nom du backup
```

### Scénarios d'utilisation

#### Scénario 1: Tester une nouvelle fonctionnalité
```bash
# Backup avant
python3 backup_manager.py create "avant_nouvelle_fonction" "Avant ajout de la fonction X"

# Développer la fonction...

# Si ça marche:
python3 backup_manager.py create "fonction_x_ok" "Fonction X ajoutée et testée"

# Si ça ne marche pas:
python3 backup_manager.py restore avant_nouvelle_fonction
```

#### Scénario 2: Comparer deux versions
```bash
# Version actuelle
python3 backup_manager.py show version_corrigee

# Restaurer l'ancienne version temporairement
python3 backup_manager.py restore version_avec_erreurs

# Tester/comparer...

# Revenir à la version corrigée
python3 backup_manager.py restore version_corrigee
```

#### Scénario 3: Nettoyer les anciens backups
```bash
# Lister tous les backups
python3 backup_manager.py list

# Supprimer les backups non nécessaires
python3 backup_manager.py delete 5
python3 backup_manager.py delete ancien_backup
```

## Structure des dossiers

```
Feuille-de-Route-Generateur/
├── backups/                          # Dossier des backups
│   ├── backup_index.json            # Index des backups
│   ├── version_avec_erreurs_20251022_092521/
│   │   ├── excel_generator.py
│   │   ├── data_processor.py
│   │   ├── app.py
│   │   ├── pdf_generator.py
│   │   └── requirements.txt
│   └── version_corrigee_20251022_092508/
│       ├── excel_generator.py
│       ├── data_processor.py
│       ├── app.py
│       ├── pdf_generator.py
│       └── requirements.txt
├── backup_manager.py                 # Script de gestion
└── GUIDE_BACKUP.md                  # Ce guide
```

## Format de l'index (backup_index.json)

```json
{
  "backups": [
    {
      "name": "version_corrigee",
      "display_name": "version_corrigee",
      "backup_name": "version_corrigee_20251022_092508",
      "timestamp": "20251022_092508",
      "date": "2025-10-22T09:25:08.674719",
      "description": "Version après corrections",
      "files": [
        "excel_generator.py",
        "data_processor.py",
        "app.py",
        "pdf_generator.py",
        "requirements.txt"
      ],
      "path": "backups/version_corrigee_20251022_092508"
    }
  ]
}
```

## Conseils et bonnes pratiques

### Nommage des backups
- ✅ Utilisez des noms descriptifs: `version_stable`, `avant_refactoring`
- ✅ Incluez le contexte: `avant_modif_pdf`, `apres_correction_fusions`
- ✅ Utilisez des dates pour les versions: `version_2025_10_22`
- ❌ Évitez les noms génériques: `backup1`, `test`, `tmp`

### Descriptions
- ✅ Expliquez le contexte: "Version avant ajout de la fonctionnalité PDF"
- ✅ Notez les problèmes: "Version avec bug de fusions (394 au lieu de 282)"
- ✅ Marquez les versions importantes: "Version de production du 22/10/2025"

### Maintenance
- Créez un backup avant chaque modification importante
- Gardez au moins 2-3 backups récents
- Supprimez les vieux backups dont vous n'avez plus besoin
- Testez la restauration occasionnellement pour vérifier l'intégrité

### Sécurité
- Les backups de sécurité automatiques sont créés lors des restaurations
- Nommés `pre_restore_safety_*` pour identification facile
- Peuvent être supprimés après vérification que tout fonctionne

## Dépannage

### Backup ne se crée pas
**Problème:** Permission refusée ou erreur d'écriture
**Solution:**
```bash
# Vérifier les permissions
ls -la backups/

# Créer le dossier si nécessaire
mkdir -p backups
chmod 755 backups
```

### Restauration échoue
**Problème:** Fichiers manquants ou corrompus
**Solution:**
```bash
# Vérifier les détails du backup
python3 backup_manager.py show <nom>

# Vérifier manuellement le dossier
ls -la backups/<nom_backup>/

# Si le backup est corrompu, utiliser un autre
python3 backup_manager.py list
python3 backup_manager.py restore <autre_backup>
```

### Index corrompu
**Problème:** backup_index.json illisible
**Solution:**
```bash
# Sauvegarder l'index actuel
cp backups/backup_index.json backups/backup_index.json.bak

# Recréer un index vide
echo '{"backups": []}' > backups/backup_index.json

# Réindexer manuellement les backups existants
# (Nécessite de recréer les entrées manuellement)
```

## Support

Pour toute question ou problème:
1. Vérifiez ce guide
2. Listez les backups disponibles: `python3 backup_manager.py list`
3. Vérifiez les détails: `python3 backup_manager.py show <nom>`
4. En cas de doute, créez TOUJOURS un backup avant de modifier

---

**Créé le:** 22 Octobre 2025
**Version:** 1.0
**Auteur:** Assistant Claude
