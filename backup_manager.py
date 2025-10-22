#!/usr/bin/env python3
"""
Gestionnaire de backups avec versions nommées
Permet de créer et restaurer des backups des fichiers de code
"""

import os
import shutil
import json
from datetime import datetime
from typing import List, Dict, Optional

BACKUP_DIR = "backups"
BACKUP_INDEX_FILE = os.path.join(BACKUP_DIR, "backup_index.json")

# Fichiers à sauvegarder
FILES_TO_BACKUP = [
    "excel_generator.py",
    "data_processor.py",
    "app.py",
    "pdf_generator.py",
    "requirements.txt"
]


class BackupManager:
    """Gestionnaire de backups avec versions nommées"""

    def __init__(self):
        """Initialise le gestionnaire de backups"""
        os.makedirs(BACKUP_DIR, exist_ok=True)
        self.index = self._load_index()

    def _load_index(self) -> Dict:
        """Charge l'index des backups"""
        if os.path.exists(BACKUP_INDEX_FILE):
            try:
                with open(BACKUP_INDEX_FILE, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except:
                return {"backups": []}
        return {"backups": []}

    def _save_index(self):
        """Sauvegarde l'index des backups"""
        with open(BACKUP_INDEX_FILE, 'w', encoding='utf-8') as f:
            json.dump(self.index, f, indent=2, ensure_ascii=False)

    def create_backup(self, name: str, description: str = "") -> bool:
        """
        Crée un backup avec un nom donné

        Args:
            name: Nom du backup (sera formaté)
            description: Description optionnelle du backup

        Returns:
            True si succès, False sinon
        """
        try:
            # Formater le nom (enlever espaces, caractères spéciaux)
            safe_name = name.replace(" ", "_").replace("/", "_").replace("\\", "_")
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            backup_name = f"{safe_name}_{timestamp}"
            backup_path = os.path.join(BACKUP_DIR, backup_name)

            # Créer le dossier de backup
            os.makedirs(backup_path, exist_ok=True)

            # Copier les fichiers
            files_backed_up = []
            for filename in FILES_TO_BACKUP:
                if os.path.exists(filename):
                    dest_path = os.path.join(backup_path, filename)
                    shutil.copy2(filename, dest_path)
                    files_backed_up.append(filename)
                    print(f"  ✓ {filename}")

            # Ajouter à l'index
            backup_info = {
                "name": safe_name,
                "display_name": name,
                "backup_name": backup_name,
                "timestamp": timestamp,
                "date": datetime.now().isoformat(),
                "description": description,
                "files": files_backed_up,
                "path": backup_path
            }

            self.index["backups"].append(backup_info)
            self._save_index()

            print(f"\n✅ Backup créé: {backup_name}")
            print(f"   📁 {len(files_backed_up)} fichiers sauvegardés")
            return True

        except Exception as e:
            print(f"❌ Erreur lors de la création du backup: {e}")
            return False

    def list_backups(self) -> List[Dict]:
        """
        Liste tous les backups disponibles

        Returns:
            Liste des informations de backup
        """
        return self.index["backups"]

    def restore_backup(self, identifier: str) -> bool:
        """
        Restaure un backup par son nom ou index

        Args:
            identifier: Nom du backup ou index (numéro)

        Returns:
            True si succès, False sinon
        """
        try:
            # Trouver le backup
            backup_info = None

            # Par index numérique
            if identifier.isdigit():
                idx = int(identifier) - 1  # Index commence à 1 pour l'utilisateur
                if 0 <= idx < len(self.index["backups"]):
                    backup_info = self.index["backups"][idx]
            else:
                # Par nom
                for backup in self.index["backups"]:
                    if backup["name"] == identifier or backup["backup_name"] == identifier:
                        backup_info = backup
                        break

            if not backup_info:
                print(f"❌ Backup '{identifier}' introuvable")
                return False

            backup_path = backup_info["path"]
            if not os.path.exists(backup_path):
                print(f"❌ Le dossier de backup n'existe plus: {backup_path}")
                return False

            print(f"\n🔄 Restauration du backup: {backup_info['display_name']}")
            print(f"   Date: {backup_info['date']}")
            print(f"   Description: {backup_info['description']}")
            print("\n   Fichiers à restaurer:")

            # Créer un backup de sécurité avant restauration
            safety_backup_name = f"pre_restore_safety_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
            print(f"\n   Création d'un backup de sécurité: {safety_backup_name}")
            self.create_backup(safety_backup_name, "Backup automatique avant restauration")

            # Restaurer les fichiers
            restored_count = 0
            for filename in backup_info["files"]:
                source_path = os.path.join(backup_path, filename)
                if os.path.exists(source_path):
                    shutil.copy2(source_path, filename)
                    print(f"  ✓ {filename}")
                    restored_count += 1
                else:
                    print(f"  ⚠️  {filename} (fichier manquant dans le backup)")

            print(f"\n✅ Restauration terminée: {restored_count} fichiers restaurés")
            return True

        except Exception as e:
            print(f"❌ Erreur lors de la restauration: {e}")
            import traceback
            traceback.print_exc()
            return False

    def delete_backup(self, identifier: str) -> bool:
        """
        Supprime un backup

        Args:
            identifier: Nom du backup ou index

        Returns:
            True si succès, False sinon
        """
        try:
            # Trouver le backup
            backup_info = None
            backup_idx = None

            if identifier.isdigit():
                idx = int(identifier) - 1
                if 0 <= idx < len(self.index["backups"]):
                    backup_info = self.index["backups"][idx]
                    backup_idx = idx
            else:
                for idx, backup in enumerate(self.index["backups"]):
                    if backup["name"] == identifier or backup["backup_name"] == identifier:
                        backup_info = backup
                        backup_idx = idx
                        break

            if not backup_info:
                print(f"❌ Backup '{identifier}' introuvable")
                return False

            # Supprimer le dossier
            backup_path = backup_info["path"]
            if os.path.exists(backup_path):
                shutil.rmtree(backup_path)

            # Retirer de l'index
            self.index["backups"].pop(backup_idx)
            self._save_index()

            print(f"✅ Backup supprimé: {backup_info['display_name']}")
            return True

        except Exception as e:
            print(f"❌ Erreur lors de la suppression: {e}")
            return False

    def show_backup_details(self, identifier: str):
        """
        Affiche les détails d'un backup

        Args:
            identifier: Nom du backup ou index
        """
        backup_info = None

        if identifier.isdigit():
            idx = int(identifier) - 1
            if 0 <= idx < len(self.index["backups"]):
                backup_info = self.index["backups"][idx]
        else:
            for backup in self.index["backups"]:
                if backup["name"] == identifier or backup["backup_name"] == identifier:
                    backup_info = backup
                    break

        if not backup_info:
            print(f"❌ Backup '{identifier}' introuvable")
            return

        print(f"\n📦 DÉTAILS DU BACKUP")
        print(f"{'═' * 60}")
        print(f"Nom: {backup_info['display_name']}")
        print(f"Nom technique: {backup_info['backup_name']}")
        print(f"Date: {backup_info['date']}")
        print(f"Description: {backup_info['description']}")
        print(f"Chemin: {backup_info['path']}")
        print(f"\nFichiers ({len(backup_info['files'])}):")
        for filename in backup_info['files']:
            file_path = os.path.join(backup_info['path'], filename)
            if os.path.exists(file_path):
                size = os.path.getsize(file_path)
                print(f"  ✓ {filename} ({size:,} bytes)")
            else:
                print(f"  ✗ {filename} (manquant)")


def main():
    """Fonction principale pour l'interface en ligne de commande"""
    import sys

    manager = BackupManager()

    if len(sys.argv) < 2:
        print("\n📦 GESTIONNAIRE DE BACKUPS")
        print("=" * 60)
        print("\nCommandes disponibles:")
        print("  python backup_manager.py create <nom> [description]")
        print("  python backup_manager.py list")
        print("  python backup_manager.py restore <nom|index>")
        print("  python backup_manager.py delete <nom|index>")
        print("  python backup_manager.py show <nom|index>")
        print("\nExemples:")
        print("  python backup_manager.py create \"version_stable\" \"Version avant corrections\"")
        print("  python backup_manager.py list")
        print("  python backup_manager.py restore version_stable")
        print("  python backup_manager.py restore 1")
        sys.exit(0)

    command = sys.argv[1].lower()

    if command == "create":
        if len(sys.argv) < 3:
            print("❌ Usage: create <nom> [description]")
            sys.exit(1)
        name = sys.argv[2]
        description = " ".join(sys.argv[3:]) if len(sys.argv) > 3 else ""

        print(f"\n📦 Création du backup: {name}")
        print("=" * 60)
        manager.create_backup(name, description)

    elif command == "list":
        backups = manager.list_backups()
        print(f"\n📦 BACKUPS DISPONIBLES ({len(backups)})")
        print("=" * 80)

        if not backups:
            print("\n  Aucun backup disponible")
        else:
            for idx, backup in enumerate(backups, 1):
                print(f"\n[{idx}] {backup['display_name']}")
                print(f"    Date: {backup['date']}")
                print(f"    Description: {backup['description']}")
                print(f"    Fichiers: {len(backup['files'])}")
                print(f"    Nom technique: {backup['backup_name']}")

    elif command == "restore":
        if len(sys.argv) < 3:
            print("❌ Usage: restore <nom|index>")
            sys.exit(1)
        identifier = sys.argv[2]
        manager.restore_backup(identifier)

    elif command == "delete":
        if len(sys.argv) < 3:
            print("❌ Usage: delete <nom|index>")
            sys.exit(1)
        identifier = sys.argv[2]

        # Demander confirmation
        print(f"\n⚠️  ATTENTION: Vous allez supprimer le backup '{identifier}'")
        response = input("Continuer? (oui/non): ")
        if response.lower() in ['oui', 'o', 'yes', 'y']:
            manager.delete_backup(identifier)
        else:
            print("Annulé")

    elif command == "show":
        if len(sys.argv) < 3:
            print("❌ Usage: show <nom|index>")
            sys.exit(1)
        identifier = sys.argv[2]
        manager.show_backup_details(identifier)

    else:
        print(f"❌ Commande inconnue: {command}")
        print("Commandes disponibles: create, list, restore, delete, show")
        sys.exit(1)


if __name__ == "__main__":
    main()
