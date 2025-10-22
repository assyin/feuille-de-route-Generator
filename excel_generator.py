"""
Module de génération des feuilles de route Excel
Gère la création et le remplissage des templates Excel
"""

import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment
from openpyxl.worksheet.pagebreak import Break
import pandas as pd
from datetime import datetime
from typing import Optional, List, Tuple
import os
import math
from copy import copy
import tempfile


class ExcelGenerator:
    """Classe pour générer les feuilles de route Excel"""

    def __init__(self, template_path: str):
        """
        Initialise le générateur Excel

        Args:
            template_path: Chemin vers le fichier template Excel
        """
        self.template_path = template_path
        self.converted_template_path = None  # Chemin du fichier converti si .xls
        self.template_wb = None
        self.template_sheet_name = None

    def load_template(self) -> bool:
        """
        Charge le template Excel

        Returns:
            True si le chargement réussit, False sinon
        """
        try:
            template_path = self.template_path

            # Si le fichier est .xls (ancien format), le convertir en .xlsx
            if template_path.endswith('.xls') and not template_path.endswith('.xlsx'):
                print(f"Conversion du fichier .xls en .xlsx...")

                # Créer un fichier temporaire .xlsx
                temp_xlsx = tempfile.NamedTemporaryFile(mode='wb', suffix='.xlsx', delete=False)
                temp_xlsx_path = temp_xlsx.name
                temp_xlsx.close()

                try:
                    # Lire le fichier .xls avec pandas et xlrd
                    xls = pd.ExcelFile(template_path, engine='xlrd')

                    # Écrire dans un nouveau fichier .xlsx avec openpyxl
                    with pd.ExcelWriter(temp_xlsx_path, engine='openpyxl') as writer:
                        for sheet_name in xls.sheet_names:
                            df = pd.read_excel(template_path, sheet_name=sheet_name, header=None, engine='xlrd')
                            df.to_excel(writer, sheet_name=sheet_name, index=False, header=False)

                    # Utiliser le fichier converti et le stocker
                    template_path = temp_xlsx_path
                    self.converted_template_path = temp_xlsx_path
                    print(f"Conversion réussie : {temp_xlsx_path}")

                except Exception as e:
                    print(f"Erreur lors de la conversion .xls -> .xlsx : {e}")
                    if os.path.exists(temp_xlsx_path):
                        os.unlink(temp_xlsx_path)
                    return False
            else:
                # Fichier déjà en .xlsx, utiliser directement
                self.converted_template_path = template_path

            self.template_wb = openpyxl.load_workbook(template_path)

            # Utiliser la feuille "Model vide" comme template
            if 'Model vide' in self.template_wb.sheetnames:
                self.template_sheet_name = 'Model vide'
            elif 'Feuille de route abdelmoumen' in self.template_wb.sheetnames:
                self.template_sheet_name = 'Feuille de route abdelmoumen'
            else:
                # Sinon utiliser la première feuille
                self.template_sheet_name = self.template_wb.sheetnames[0]

            print(f"Template chargé : {self.template_sheet_name}")
            return True

        except Exception as e:
            print(f"Erreur lors du chargement du template : {e}")
            return False

    def _copy_cell_style(self, source_cell, target_cell):
        """
        Copie le style d'une cellule vers une autre

        Args:
            source_cell: Cellule source
            target_cell: Cellule cible
        """
        if source_cell.has_style:
            target_cell.font = copy(source_cell.font)
            target_cell.border = copy(source_cell.border)
            target_cell.fill = copy(source_cell.fill)
            target_cell.number_format = copy(source_cell.number_format)
            target_cell.protection = copy(source_cell.protection)
            target_cell.alignment = copy(source_cell.alignment)

    def _fill_header(self, ws, date: str, circuit: str, page_offset: int = 0):
        """
        Remplit l'en-tête de la feuille de route

        Args:
            ws: Worksheet Excel
            date: Date au format dd/mm/yyyy
            circuit: Nom du circuit
            page_offset: Décalage de page (0 pour page 1, 29 pour page 2, etc.)
        """
        # Date (ligne 2 + offset, colonne J = col 10)
        date_row = 2 + page_offset
        try:
            cell = ws.cell(date_row, 10)
            if not isinstance(cell, openpyxl.cell.cell.MergedCell):
                cell.value = date
        except:
            pass

        # Circuit (ligne 4 + offset, colonne J = col 10)
        circuit_row = 4 + page_offset
        try:
            cell = ws.cell(circuit_row, 10)
            if not isinstance(cell, openpyxl.cell.cell.MergedCell):
                cell.value = circuit
        except:
            pass

        if page_offset == 0:
            print(f"En-tête rempli : Date={date}, Circuit={circuit}")

    def _set_cell_value(self, ws, row: int, col: int, value):
        """
        Définit la valeur d'une cellule en gérant les cellules fusionnées

        Args:
            ws: Worksheet
            row: Numéro de ligne
            col: Numéro de colonne
            value: Valeur à définir
        """
        cell = ws.cell(row, col)
        # Vérifier si c'est une cellule fusionnée
        if isinstance(cell, openpyxl.cell.cell.MergedCell):
            # Pour les cellules fusionnées, on ne peut pas définir la valeur
            # On passe simplement
            return
        cell.value = value

    def _map_row_data(self, ws, row_num: int, data_row: pd.Series):
        """
        Mappe les données d'une ligne du fichier DATA vers une ligne du template

        Args:
            ws: Worksheet Excel
            row_num: Numéro de ligne dans le template (commence à 8)
            data_row: Série pandas contenant les données
        """
        # Colonnes de base (index 0 = colonne Excel A = 1)
        # Col 0 (A) : Code
        self._set_cell_value(ws, row_num, 1, str(data_row['CodeAgence']))

        # Col 2 (C) : Nom
        self._set_cell_value(ws, row_num, 3, str(data_row['NomAgence']))

        # Col 15 (P) : Caisse - Checkbox
        self._set_cell_value(ws, row_num, 16, 'X' if data_row.get('caisse', 0) == 1 else '')

        # Col 16 (Q) : GAB - Checkbox
        self._set_cell_value(ws, row_num, 17, 'X' if data_row.get('gab', 0) == 1 else '')

        # Colonnes avec logique A/C (Appel/Collecte)
        operation_type = data_row.get('type', '')

        # BBM (Billets Banque Marocains) - Cols 17-18 (R-S)
        if operation_type == 'Appel' and data_row.get('MTbillets', 0) > 0:
            self._set_cell_value(ws, row_num, 18, 'X')  # Col 17 = Excel R
        elif operation_type == 'Collecte' and data_row.get('MTbillets', 0) > 0:
            self._set_cell_value(ws, row_num, 19, 'X')  # Col 18 = Excel S

        # PM (Pièces de Monnaie) - Cols 19-20 (T-U)
        if operation_type == 'Appel' and data_row.get('MTpieces', 0) > 0:
            self._set_cell_value(ws, row_num, 20, 'X')  # Col 19 = Excel T
        elif operation_type == 'Collecte' and data_row.get('MTpieces', 0) > 0:
            self._set_cell_value(ws, row_num, 21, 'X')  # Col 20 = Excel U

        # BBE (Billets Banque Étrangers) - Cols 21-22 (V-W)
        # Basé sur la logique : si DVS > 0
        if data_row.get('NbrBordDVS', 0) > 0:
            if operation_type == 'Appel':
                self._set_cell_value(ws, row_num, 22, 'X')  # Col 21 = Excel V
            elif operation_type == 'Collecte':
                self._set_cell_value(ws, row_num, 23, 'X')  # Col 22 = Excel W

        # CHQ (Chèques) - Cols 23-24 (X-Y)
        # Laisser vide pour l'instant (pas de logique spécifique dans les specs)

        # Col 25 (Z) : Numéros de sacs
        ks_mad = data_row.get('KsMAD', '')
        # Ne pas afficher "nan", laisser vide si pas de valeur
        if pd.notna(ks_mad) and str(ks_mad).strip() and str(ks_mad).lower() != 'nan':
            self._set_cell_value(ws, row_num, 26, str(ks_mad))
        else:
            self._set_cell_value(ws, row_num, 26, '')

        # Col 39 (AM) : BDR MAD
        self._set_cell_value(ws, row_num, 40, int(data_row.get('NbrBord', 0)) if pd.notna(data_row.get('NbrBord')) else 0)

        # Col 40 (AN) : BDR DVS
        self._set_cell_value(ws, row_num, 41, int(data_row.get('NbrBordDVS', 0)) if pd.notna(data_row.get('NbrBordDVS')) else 0)

        # Col 41 (AO) : Arrivée
        ha = data_row.get('HA', '00:00')
        self._set_cell_value(ws, row_num, 42, str(ha) if pd.notna(ha) and ha != '' else '00:00')

        # Col 43 (AQ) : Départ
        hd = data_row.get('HD', '00:00')
        self._set_cell_value(ws, row_num, 44, str(hd) if pd.notna(hd) and hd != '' else '00:00')

        # Col 45 (AS) : Observations
        # IMPORTANT: Laisser cette colonne vide comme demandé
        self._set_cell_value(ws, row_num, 46, '')

        # Col 48 (AV) : Vérif. Fin de mission
        self._set_cell_value(ws, row_num, 49, str(data_row.get('etat', '')))

    def _copy_row_style(self, ws, source_row: int, target_row: int, max_col: int = 50):
        """
        Copie le style d'une ligne vers une autre

        Args:
            ws: Worksheet
            source_row: Numéro de la ligne source
            target_row: Numéro de la ligne cible
            max_col: Nombre maximum de colonnes à copier
        """
        for col in range(1, max_col + 1):
            source_cell = ws.cell(source_row, col)
            target_cell = ws.cell(target_row, col)
            self._copy_cell_style(source_cell, target_cell)

    def _configure_print_settings(self, ws, num_operations: int) -> Tuple[int, int]:
        """
        Configure les paramètres de base pour l'impression A4 Paysage

        Paramètres configurés:
        - Orientation: Paysage (landscape)
        - Format: A4 (paperSize = 9)
        - Sauts de page: Tous les 28 lignes

        Paramètres NON configurés (restent None comme le modèle):
        - fitToWidth: None
        - fitToHeight: None
        - print_area: None
        - print_title_rows: None

        Args:
            ws: Worksheet
            num_operations: Nombre d'opérations dans la feuille

        Returns:
            Tuple (dernière_ligne, nombre_pages_estimé)
        """
        # Calculer le nombre de pages
        rows_per_page = 18
        estimated_pages = math.ceil(num_operations / rows_per_page)

        # Calculer la dernière ligne (pages × 28 lignes par page)
        last_data_row = estimated_pages * 28

        # CONFIGURATION DE BASE POUR A4 PAYSAGE
        # Ces paramètres sont essentiels pour le format A4
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.paperSize = ws.PAPERSIZE_A4  # Code 9 = A4

        # MISE À L'ÉCHELLE: 68% pour tenir sur la largeur A4
        # Le modèle de référence utilise scale=68 pour réduire la taille
        ws.page_setup.scale = 68

        # SAUTS DE PAGE: Tous les 28 lignes (une page complète)
        # Les sauts de page aident Excel à paginer correctement
        for page_num in range(1, estimated_pages):
            break_row = page_num * 28
            try:
                ws.row_breaks.append(Break(id=break_row))
            except:
                pass  # Ignorer si le saut existe déjà

        print(f"  → {num_operations} opérations sur {estimated_pages} page(s)")
        print(f"  → Total: {last_data_row} lignes")
        print(f"  → Orientation: Paysage (landscape)")
        print(f"  → Format: A4")
        print(f"  → Échelle: 68% (pour tenir sur la largeur)")
        print(f"  → Sauts de page: {estimated_pages - 1} (tous les 28 lignes)")
        print(f"  → ✅ Configuration A4 Paysage appliquée!")

        return last_data_row, estimated_pages

    def generate_roadmap(self, filtered_data: pd.DataFrame, date: str, circuit: str, output_path: str) -> bool:
        """
        Génère une feuille de route pour un circuit donné

        Args:
            filtered_data: DataFrame avec les données filtrées
            date: Date au format dd/mm/yyyy
            circuit: Nom du circuit
            output_path: Chemin du fichier de sortie

        Returns:
            True si la génération réussit, False sinon
        """
        try:
            if filtered_data.empty:
                print(f"Aucune donnée pour le circuit {circuit} à la date {date}")
                return False

            # Charger le template
            if self.template_wb is None:
                if not self.load_template():
                    return False

            # IMPORTANT: Utiliser le modèle de référence Feuille-de-Route-Model.xlsx
            # Ce modèle a exactement la structure correcte avec 94 cellules fusionnées
            reference_model_path = "Models excel/Error/Feuille-de-Route-Model.xlsx"

            # Si le modèle de référence existe, l'utiliser; sinon utiliser le template fourni
            if os.path.exists(reference_model_path):
                print(f"Utilisation du modèle de référence: {reference_model_path}")
                template_wb = openpyxl.load_workbook(reference_model_path)
                # Le modèle de référence a une feuille nommée différemment
                template_ws = template_wb.active
            else:
                # Fallback sur le template fourni
                template_path_to_use = self.converted_template_path if self.converted_template_path else self.template_path
                template_wb = openpyxl.load_workbook(template_path_to_use)
                template_ws = template_wb[self.template_sheet_name]

            # Créer un nouveau workbook
            wb = openpyxl.Workbook()
            wb.remove(wb.active)  # Supprimer la feuille par défaut

            # Copier la feuille template
            ws = wb.create_sheet(f"Feuille de route {circuit}")

            # Copier seulement les 28 premières lignes du template (1 page)
            # Ne pas copier les lignes 29-33 qui sont juste de l'espace vide
            MAX_TEMPLATE_ROWS = 28

            # Copier les cellules (valeurs et styles) pour la première page
            for row_idx in range(1, MAX_TEMPLATE_ROWS + 1):
                for col_idx in range(1, 54):  # 53 colonnes (A-AW)
                    src_cell = template_ws.cell(row_idx, col_idx)
                    dest_cell = ws.cell(row_idx, col_idx)

                    # Copier la valeur
                    dest_cell.value = src_cell.value

                    # Copier le style
                    if src_cell.has_style:
                        dest_cell.font = copy(src_cell.font)
                        dest_cell.border = copy(src_cell.border)
                        dest_cell.fill = copy(src_cell.fill)
                        dest_cell.number_format = copy(src_cell.number_format)
                        dest_cell.protection = copy(src_cell.protection)
                        dest_cell.alignment = copy(src_cell.alignment)

            # Copier les cellules fusionnées UNIQUEMENT pour les 28 premières lignes
            for merged_range in template_ws.merged_cells.ranges:
                if merged_range.min_row <= MAX_TEMPLATE_ROWS:
                    ws.merge_cells(str(merged_range))

            # Copier les dimensions des colonnes
            for col_letter in template_ws.column_dimensions:
                if col_letter in template_ws.column_dimensions:
                    ws.column_dimensions[col_letter].width = template_ws.column_dimensions[col_letter].width

            # Copier les dimensions des lignes (seulement les 28 premières)
            for row_num in range(1, MAX_TEMPLATE_ROWS + 1):
                if row_num in template_ws.row_dimensions:
                    ws.row_dimensions[row_num].height = template_ws.row_dimensions[row_num].height

            # Configuration de pagination
            ROWS_PER_PAGE = 18  # Nombre maximum de lignes de données par page
            PAGE_HEIGHT = 28    # Hauteur totale d'une page (en-tête 7 + données 18 + footer 3)

            total_rows = len(filtered_data)
            print(f"Remplissage de {total_rows} opérations...")

            # Calculer le nombre de pages nécessaires
            num_pages = (total_rows + ROWS_PER_PAGE - 1) // ROWS_PER_PAGE
            print(f"  → {num_pages} page(s) nécessaire(s)")

            # Pour chaque page, copier le template complet
            for page_num in range(num_pages):
                page_start_row = page_num * PAGE_HEIGHT + 1

                # Copier la structure du template pour cette page (si ce n'est pas la première)
                if page_num > 0:
                    print(f"  → Création de la page {page_num + 1}...")

                    # Copier les lignes 1-28 du template vers la nouvelle page
                    row_offset = page_num * PAGE_HEIGHT

                    for template_row in range(1, PAGE_HEIGHT + 1):
                        dest_row = template_row + row_offset

                        for col_idx in range(1, 54):  # 53 colonnes (A-AW)
                            src_cell = template_ws.cell(template_row, col_idx)
                            dest_cell = ws.cell(dest_row, col_idx)

                            # Copier la valeur (sauf pour les lignes de données 8-25)
                            if template_row < 8 or template_row > 25:  # En-tête (1-7) et footer (26-28)
                                dest_cell.value = src_cell.value

                            # Copier le style
                            if src_cell.has_style:
                                dest_cell.font = copy(src_cell.font)
                                dest_cell.border = copy(src_cell.border)
                                dest_cell.fill = copy(src_cell.fill)
                                dest_cell.number_format = copy(src_cell.number_format)
                                dest_cell.alignment = copy(src_cell.alignment)

                    # Copier les dimensions des lignes pour cette page
                    for template_row in range(1, PAGE_HEIGHT + 1):
                        dest_row = template_row + row_offset
                        if template_row in template_ws.row_dimensions:
                            ws.row_dimensions[dest_row].height = template_ws.row_dimensions[template_row].height

                    # Copier les cellules fusionnées pour cette page avec le bon offset
                    for merged_range in template_ws.merged_cells.ranges:
                        if merged_range.min_row <= PAGE_HEIGHT:
                            # Ajuster les coordonnées pour la nouvelle page
                            new_min_row = merged_range.min_row + row_offset
                            new_max_row = merged_range.max_row + row_offset
                            new_range = f"{openpyxl.utils.get_column_letter(merged_range.min_col)}{new_min_row}:" \
                                       f"{openpyxl.utils.get_column_letter(merged_range.max_col)}{new_max_row}"
                            try:
                                ws.merge_cells(new_range)
                            except Exception as e:
                                # Ignorer si déjà fusionné ou erreur
                                pass

                    # Remplir l'en-tête pour cette page
                    self._fill_header(ws, date, circuit, row_offset)
                else:
                    # Pour la première page, juste remplir l'en-tête
                    self._fill_header(ws, date, circuit, 0)

            # Maintenant remplir les données
            for idx, (_, row_data) in enumerate(filtered_data.iterrows()):
                # Calculer sur quelle page on est
                page_num = idx // ROWS_PER_PAGE
                row_in_page = idx % ROWS_PER_PAGE

                # Position réelle dans la feuille
                current_row = (page_num * PAGE_HEIGHT) + 8 + row_in_page

                # Mapper les données
                self._map_row_data(ws, current_row, row_data)

            # CONFIGURATION D'IMPRESSION - CRITIQUE POUR IMPRESSION DIRECTE
            print(f"\n📄 Configuration de l'impression...")
            last_row, estimated_pages = self._configure_print_settings(ws, total_rows)

            # Sauvegarder le fichier
            wb.save(output_path)
            print(f"\n✅ Feuille de route générée : {output_path}")
            print(f"   📊 {total_rows} opérations | {estimated_pages} page(s)")
            print(f"   📍 Zone: A1:AW{last_row} | ✨ Prêt à imprimer!")

            return True

        except Exception as e:
            print(f"❌ Erreur lors de la génération : {e}")
            import traceback
            import io
            # Capturer le traceback dans une chaîne au lieu de l'afficher directement
            error_output = io.StringIO()
            traceback.print_exc(file=error_output)
            error_text = error_output.getvalue()
            print(f"Détails de l'erreur:\n{error_text}")
            return False

    def generate_multiple_roadmaps(self, data_processor, date: str, circuits: List[str], output_dir: str) -> List[str]:
        """
        Génère plusieurs feuilles de route pour différents circuits

        Args:
            data_processor: Instance de DataProcessor
            date: Date au format dd/mm/yyyy
            circuits: Liste des circuits à générer
            output_dir: Répertoire de sortie

        Returns:
            Liste des chemins des fichiers générés
        """
        generated_files = []

        # Créer le répertoire de sortie s'il n'existe pas
        os.makedirs(output_dir, exist_ok=True)

        for circuit in circuits:
            # Filtrer les données pour ce circuit
            filtered_data = data_processor.filter_data(date, circuit)

            if filtered_data.empty:
                print(f"Aucune donnée pour {circuit}")
                continue

            # Générer le nom du fichier
            date_str = date.replace('/', '-')
            filename = f"{circuit}_{date_str}.xlsx"
            output_path = os.path.join(output_dir, filename)

            # Générer la feuille de route
            if self.generate_roadmap(filtered_data, date, circuit, output_path):
                generated_files.append(output_path)

        return generated_files
