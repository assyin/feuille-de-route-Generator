"""
Module de génération des feuilles de route Excel
Gère la création et le remplissage des templates Excel
"""

import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment
import pandas as pd
from datetime import datetime
from typing import Optional, List
import os
from copy import copy


class ExcelGenerator:
    """Classe pour générer les feuilles de route Excel"""

    def __init__(self, template_path: str):
        """
        Initialise le générateur Excel

        Args:
            template_path: Chemin vers le fichier template Excel
        """
        self.template_path = template_path
        self.template_wb = None
        self.template_sheet_name = None

    def load_template(self) -> bool:
        """
        Charge le template Excel

        Returns:
            True si le chargement réussit, False sinon
        """
        try:
            self.template_wb = openpyxl.load_workbook(self.template_path)

            # Utiliser la feuille "Model vide" comme template
            if 'Model vide' in self.template_wb.sheetnames:
                self.template_sheet_name = 'Model vide'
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

    def _fill_header(self, ws, date: str, circuit: str):
        """
        Remplit l'en-tête de la feuille de route

        Args:
            ws: Worksheet Excel
            date: Date au format dd/mm/yyyy
            circuit: Nom du circuit
        """
        # Date (ligne 2, colonne J = col 10)
        # J2 est fusionnée avec T2, donc on écrit dans J2 (la première cellule)
        try:
            ws.cell(2, 10).value = date
        except:
            # Si erreur (cellule fusionnée), essayer d'écrire directement
            # en défusionnant temporairement
            pass

        # Circuit (ligne 4, colonne J = col 10)
        ws.cell(4, 10).value = circuit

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

            # Créer un nouveau workbook avec seulement la feuille template
            template_wb = openpyxl.load_workbook(self.template_path)
            template_ws = template_wb[self.template_sheet_name]

            # Créer un nouveau workbook
            wb = openpyxl.Workbook()
            wb.remove(wb.active)  # Supprimer la feuille par défaut

            # Copier la feuille template
            ws = wb.create_sheet(f"Feuille de route {circuit}")

            # Copier toutes les cellules, styles et fusions
            for row in template_ws.iter_rows():
                for cell in row:
                    new_cell = ws.cell(row=cell.row, column=cell.column, value=cell.value)
                    if cell.has_style:
                        new_cell.font = copy(cell.font)
                        new_cell.border = copy(cell.border)
                        new_cell.fill = copy(cell.fill)
                        new_cell.number_format = copy(cell.number_format)
                        new_cell.protection = copy(cell.protection)
                        new_cell.alignment = copy(cell.alignment)

            # Copier les cellules fusionnées
            for merged_range in template_ws.merged_cells.ranges:
                ws.merge_cells(str(merged_range))

            # Copier les dimensions des colonnes
            for col_letter in template_ws.column_dimensions:
                if col_letter in template_ws.column_dimensions:
                    ws.column_dimensions[col_letter].width = template_ws.column_dimensions[col_letter].width

            # Copier les dimensions des lignes
            for row_num in template_ws.row_dimensions:
                if row_num in template_ws.row_dimensions:
                    ws.row_dimensions[row_num].height = template_ws.row_dimensions[row_num].height

            # Remplir l'en-tête
            self._fill_header(ws, date, circuit)

            # Commencer à insérer les données à partir de la ligne 8
            start_row = 8

            print(f"Remplissage de {len(filtered_data)} opérations...")

            for idx, (_, row_data) in enumerate(filtered_data.iterrows()):
                current_row = start_row + idx

                # Mapper les données (la ligne 8 existe déjà dans le template)
                self._map_row_data(ws, current_row, row_data)

            # Sauvegarder le fichier
            wb.save(output_path)
            print(f"Feuille de route générée : {output_path}")

            return True

        except Exception as e:
            print(f"Erreur lors de la génération : {e}")
            import traceback
            traceback.print_exc()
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
