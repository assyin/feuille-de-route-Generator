"""
Module de conversion Excel vers PDF
Convertit les feuilles de route Excel en PDF avec préservation de la mise en page
"""

import openpyxl
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.units import cm
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, PageBreak, Spacer
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
import os


class PDFGenerator:
    """Classe pour convertir les fichiers Excel en PDF"""

    def __init__(self):
        """Initialise le générateur PDF"""
        self.page_width, self.page_height = landscape(A4)

    def excel_to_pdf(self, excel_path: str, pdf_path: str) -> bool:
        """
        Convertit un fichier Excel en PDF

        Args:
            excel_path: Chemin vers le fichier Excel
            pdf_path: Chemin de sortie pour le PDF

        Returns:
            True si la conversion réussit, False sinon
        """
        try:
            print(f"\n📄 Conversion Excel → PDF...")
            print(f"   Source: {excel_path}")
            print(f"   Destination: {pdf_path}")

            # Charger le fichier Excel
            wb = openpyxl.load_workbook(excel_path)
            ws = wb.active

            # Créer le document PDF en paysage
            doc = SimpleDocTemplate(
                pdf_path,
                pagesize=landscape(A4),
                rightMargin=1*cm,
                leftMargin=1*cm,
                topMargin=1*cm,
                bottomMargin=1*cm
            )

            # Déterminer la zone de données
            print_area = ws.print_area
            if print_area:
                # Extraire les coordonnées de la zone d'impression
                # Format: "'Feuille de route CIRCUIT'!$A$1:$AW$100"
                if '!' in print_area:
                    print_area = print_area.split('!')[1]
                # Retirer les $
                print_area = print_area.replace('$', '')
                # Parser la zone (ex: A1:AW100)
                start_cell, end_cell = print_area.split(':')
                # Pour simplifier, on prend toutes les données
                max_row = ws.max_row
                max_col = 49  # Jusqu'à la colonne AW
            else:
                max_row = ws.max_row
                max_col = ws.max_column

            print(f"   Zone de données: 1-{max_row} × 1-{max_col}")

            # Construire le contenu par page
            elements = []
            rows_per_page = 18  # 18 lignes de données par page
            page_height = 28    # 28 lignes par page (header 7 + data 18 + footer 3)

            current_page = 0
            current_row = 1

            while current_row <= max_row:
                # Déterminer les lignes pour cette page
                page_start = current_page * page_height + 1
                page_end = min(page_start + page_height - 1, max_row)

                # Extraire les données pour cette page
                page_data = []
                for row_idx in range(page_start, page_end + 1):
                    row_values = []
                    for col_idx in range(1, max_col + 1):
                        cell = ws.cell(row_idx, col_idx)
                        value = cell.value if cell.value is not None else ''
                        row_values.append(str(value))
                    page_data.append(row_values)

                if page_data:
                    # Créer le tableau pour cette page
                    # Calculer les largeurs de colonnes
                    available_width = self.page_width - 2*cm
                    col_widths = [available_width / max_col] * max_col

                    # Créer le tableau
                    table = Table(page_data, colWidths=col_widths)

                    # Style du tableau
                    style = TableStyle([
                        # En-têtes (lignes 1-7)
                        ('BACKGROUND', (0, 0), (-1, 6), colors.lightgrey),
                        ('TEXTCOLOR', (0, 0), (-1, 6), colors.black),
                        ('FONTNAME', (0, 0), (-1, 6), 'Helvetica-Bold'),
                        ('FONTSIZE', (0, 0), (-1, -1), 7),
                        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                        # Bordures
                        ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
                        ('BOX', (0, 0), (-1, -1), 1, colors.black),
                        # Lignes de données
                        ('FONTNAME', (0, 7), (-1, -1), 'Helvetica'),
                        ('FONTSIZE', (0, 7), (-1, -1), 6),
                    ])

                    table.setStyle(style)
                    elements.append(table)

                    # Ajouter un saut de page si ce n'est pas la dernière page
                    if page_end < max_row:
                        elements.append(PageBreak())

                current_page += 1
                current_row = page_end + 1

                # Sécurité pour éviter les boucles infinies
                if current_page > 100:
                    print("   ⚠️  Limite de 100 pages atteinte")
                    break

            # Générer le PDF
            doc.build(elements)

            print(f"   ✅ PDF généré avec succès!")
            print(f"   📄 {current_page} page(s) créée(s)")

            return True

        except Exception as e:
            print(f"   ❌ Erreur lors de la conversion: {e}")
            import traceback
            traceback.print_exc()
            return False


def convert_excel_to_pdf(excel_path: str, pdf_path: str) -> bool:
    """
    Fonction utilitaire pour convertir un fichier Excel en PDF

    Args:
        excel_path: Chemin vers le fichier Excel source
        pdf_path: Chemin de sortie pour le fichier PDF

    Returns:
        True si la conversion réussit, False sinon
    """
    generator = PDFGenerator()
    return generator.excel_to_pdf(excel_path, pdf_path)
