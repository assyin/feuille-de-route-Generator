"""
Module de traitement des données du fichier DATA
Gère le chargement, filtrage et validation des données
"""

import pandas as pd
from datetime import datetime
from typing import List, Dict, Optional, Tuple


class DataProcessor:
    """Classe pour traiter les données du fichier DATA"""

    def __init__(self, file_path: str):
        """
        Initialise le processeur de données

        Args:
            file_path: Chemin vers le fichier Excel DATA
        """
        self.file_path = file_path
        self.df = None
        self.required_columns = [
            'Date', 'NomBanque', 'secteur', 'CodeAgence', 'NomAgence',
            'NbrBord', 'NbrBordDVS', 'MTbillets', 'MTpieces', 'Total',
            'KsMAD', 'type', 'etat', 'caisse', 'gab', 'HA', 'HD', 'commentaire'
        ]

    def load_data(self) -> bool:
        """
        Charge les données depuis le fichier Excel

        Returns:
            True si le chargement réussit, False sinon
        """
        try:
            # Lire la première feuille (Feuil1)
            self.df = pd.read_excel(self.file_path, sheet_name='Feuil1')

            # Valider les colonnes
            missing_cols = [col for col in self.required_columns if col not in self.df.columns]
            if missing_cols:
                print(f"Colonnes manquantes : {missing_cols}")
                return False

            # Convertir la colonne Date en format datetime
            self.df['Date'] = pd.to_datetime(self.df['Date'], format='%d/%m/%Y', errors='coerce')

            # Remplacer les NaN par des valeurs par défaut
            self.df['caisse'] = self.df['caisse'].fillna(0).astype(int)
            self.df['gab'] = self.df['gab'].fillna(0).astype(int)
            self.df['MTbillets'] = self.df['MTbillets'].fillna(0)
            self.df['MTpieces'] = self.df['MTpieces'].fillna(0)
            self.df['NbrBord'] = self.df['NbrBord'].fillna(0).astype(int)
            self.df['NbrBordDVS'] = self.df['NbrBordDVS'].fillna(0).astype(int)
            self.df['commentaire'] = self.df['commentaire'].fillna('')
            self.df['HA'] = self.df['HA'].fillna('00:00')
            self.df['HD'] = self.df['HD'].fillna('00:00')

            print(f"Données chargées : {len(self.df)} lignes")
            return True

        except Exception as e:
            print(f"Erreur lors du chargement des données : {e}")
            return False

    def get_unique_circuits(self) -> List[str]:
        """
        Retourne la liste des circuits uniques

        Returns:
            Liste des noms de circuits
        """
        if self.df is None:
            return []

        circuits = self.df['secteur'].dropna().unique().tolist()
        return sorted(circuits)

    def get_unique_dates(self) -> List[str]:
        """
        Retourne la liste des dates uniques au format dd/mm/yyyy

        Returns:
            Liste des dates
        """
        if self.df is None:
            return []

        dates = self.df['Date'].dropna().dt.strftime('%d/%m/%Y').unique().tolist()
        return sorted(dates)

    def filter_data(self, date: str, circuit: Optional[str] = None) -> pd.DataFrame:
        """
        Filtre les données par date et circuit

        Args:
            date: Date au format dd/mm/yyyy
            circuit: Nom du circuit (optionnel, si None retourne toutes les données de la date)

        Returns:
            DataFrame filtré
        """
        if self.df is None:
            return pd.DataFrame()

        # Convertir la date string en datetime
        try:
            filter_date = pd.to_datetime(date, format='%d/%m/%Y')
        except:
            print(f"Format de date invalide : {date}")
            return pd.DataFrame()

        # Filtrer par date
        filtered = self.df[self.df['Date'] == filter_date].copy()

        # Filtrer par circuit si spécifié
        if circuit:
            filtered = filtered[filtered['secteur'] == circuit]

        # Trier par CodeAgence
        filtered = filtered.sort_values(by='CodeAgence')

        return filtered

    def get_circuits_for_date(self, date: str) -> List[str]:
        """
        Retourne la liste des circuits disponibles pour une date donnée

        Args:
            date: Date au format dd/mm/yyyy

        Returns:
            Liste des circuits
        """
        filtered = self.filter_data(date)
        if filtered.empty:
            return []

        circuits = filtered['secteur'].dropna().unique().tolist()
        return sorted(circuits)

    def validate_data(self) -> Tuple[bool, List[str]]:
        """
        Valide les données chargées

        Returns:
            Tuple (valide, liste des erreurs)
        """
        errors = []

        if self.df is None or self.df.empty:
            errors.append("Aucune donnée chargée")
            return False, errors

        # Vérifier les valeurs manquantes critiques
        critical_cols = ['Date', 'secteur', 'CodeAgence', 'NomAgence', 'type']
        for col in critical_cols:
            null_count = self.df[col].isnull().sum()
            if null_count > 0:
                errors.append(f"{null_count} valeurs manquantes dans la colonne '{col}'")

        # Vérifier les types valides
        valid_types = ['Appel', 'Collecte']
        invalid_types = self.df[~self.df['type'].isin(valid_types)]['type'].unique()
        if len(invalid_types) > 0:
            errors.append(f"Types invalides trouvés : {invalid_types}")

        return len(errors) == 0, errors
