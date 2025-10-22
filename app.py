"""
Application Streamlit pour générer des feuilles de route de transport de fonds
"""

import streamlit as st
import pandas as pd
import os
from datetime import datetime
import zipfile
import io

from data_processor import DataProcessor
from excel_generator import ExcelGenerator
from pdf_generator import convert_excel_to_pdf


# Configuration de la page
st.set_page_config(
    page_title="Générateur de Feuilles de Route",
    page_icon="🚚",
    layout="wide"
)

# Titre de l'application
st.title("🚚 Générateur de Feuilles de Route de Transport de Fonds")
st.markdown("---")


# Initialiser les variables de session
if 'data_processor' not in st.session_state:
    st.session_state.data_processor = None
if 'excel_generator' not in st.session_state:
    st.session_state.excel_generator = None
if 'data_loaded' not in st.session_state:
    st.session_state.data_loaded = False


# Section 1 : Upload des fichiers
st.header("📁 1. Chargement des Fichiers")

col1, col2 = st.columns(2)

with col1:
    st.subheader("Fichier DATA (source)")
    data_file = st.file_uploader(
        "Téléchargez le fichier DATA Excel",
        type=['xlsx', 'xls'],
        key='data_file',
        help="Fichier contenant toutes les opérations quotidiennes"
    )

with col2:
    st.subheader("Template de Circuit")
    template_file = st.file_uploader(
        "Téléchargez le template Excel",
        type=['xlsx', 'xls'],
        key='template_file',
        help="Template de feuille de route (ex: Abdelmoumen.xlsx)"
    )


# Charger les fichiers
if data_file and template_file:
    # Sauvegarder temporairement les fichiers
    data_path = f"temp_data_{datetime.now().strftime('%Y%m%d%H%M%S')}.xlsx"
    template_path = f"temp_template_{datetime.now().strftime('%Y%m%d%H%M%S')}.xlsx"

    with open(data_path, 'wb') as f:
        f.write(data_file.getvalue())

    with open(template_path, 'wb') as f:
        f.write(template_file.getvalue())

    # Charger les données
    if not st.session_state.data_loaded:
        with st.spinner("Chargement des données..."):
            st.session_state.data_processor = DataProcessor(data_path)
            st.session_state.excel_generator = ExcelGenerator(template_path)

            if st.session_state.data_processor.load_data():
                st.session_state.data_loaded = True
                st.success(f"✅ Données chargées : {len(st.session_state.data_processor.df)} opérations")

                # Valider les données
                is_valid, errors = st.session_state.data_processor.validate_data()
                if not is_valid:
                    st.warning("⚠️ Avertissements de validation :")
                    for error in errors:
                        st.write(f"- {error}")
            else:
                st.error("❌ Erreur lors du chargement des données")
                st.stop()

    st.markdown("---")

    # Section 2 : Sélection des paramètres
    st.header("⚙️ 2. Paramètres de Génération")

    # Obtenir les dates disponibles
    available_dates = st.session_state.data_processor.get_unique_dates()

    col3, col4 = st.columns(2)

    with col3:
        st.subheader("Date")
        selected_date = st.selectbox(
            "Sélectionnez la date",
            options=available_dates,
            help="Date des opérations à générer"
        )

    with col4:
        st.subheader("Mode de génération")
        generation_mode = st.radio(
            "Choisissez le mode",
            options=["Circuit unique", "Tous les circuits de la date"],
            help="Générer une seule feuille ou toutes les feuilles de la date"
        )

    # Si circuit unique, afficher la liste des circuits
    selected_circuit = None
    if generation_mode == "Circuit unique":
        circuits_for_date = st.session_state.data_processor.get_circuits_for_date(selected_date)

        if circuits_for_date:
            selected_circuit = st.selectbox(
                "Sélectionnez le circuit",
                options=circuits_for_date,
                help="Circuit pour lequel générer la feuille de route"
            )
        else:
            st.warning(f"Aucun circuit trouvé pour la date {selected_date}")
            st.stop()

    st.markdown("---")

    # Section 3 : Prévisualisation
    st.header("👁️ 3. Prévisualisation des Données")

    if selected_date:
        if generation_mode == "Circuit unique" and selected_circuit:
            filtered_data = st.session_state.data_processor.filter_data(selected_date, selected_circuit)
            st.info(f"📊 {len(filtered_data)} opérations trouvées pour {selected_circuit} le {selected_date}")
        else:
            filtered_data = st.session_state.data_processor.filter_data(selected_date)
            circuits_for_date = st.session_state.data_processor.get_circuits_for_date(selected_date)
            st.info(f"📊 {len(filtered_data)} opérations trouvées pour {len(circuits_for_date)} circuits le {selected_date}")
            st.write(f"**Circuits :** {', '.join(circuits_for_date)}")

        # Afficher un aperçu des données
        if not filtered_data.empty:
            with st.expander("Voir les données filtrées"):
                try:
                    # Colonnes à afficher
                    display_cols = ['CodeAgence', 'NomAgence', 'secteur', 'type', 'MTbillets', 'MTpieces', 'caisse', 'gab']
                    # Vérifier que les colonnes existent
                    available_cols = [col for col in display_cols if col in filtered_data.columns]

                    if available_cols:
                        # Limiter à 5 lignes max pour éviter les problèmes d'affichage
                        num_rows = min(5, len(filtered_data))
                        preview_data = filtered_data[available_cols].head(num_rows).reset_index(drop=True)

                        # Afficher avec une hauteur fixe
                        st.dataframe(preview_data, use_container_width=True, height=200, hide_index=True)

                        if len(filtered_data) > 5:
                            st.caption(f"Affichage de 5 premières lignes sur {len(filtered_data)} au total")
                    else:
                        st.write(f"📊 {len(filtered_data)} opérations prêtes à générer")
                except Exception as e:
                    st.write(f"📊 {len(filtered_data)} opérations prêtes à générer")

    st.markdown("---")

    # Section 4 : Génération
    st.header("🚀 4. Génération des Feuilles de Route")

    # Bouton de génération
    if st.button("Générer la/les feuille(s) de route", type="primary", use_container_width=True):
        output_dir = "output"
        os.makedirs(output_dir, exist_ok=True)

        with st.spinner("Génération en cours..."):
            if generation_mode == "Circuit unique":
                # Générer une seule feuille
                filtered_data = st.session_state.data_processor.filter_data(selected_date, selected_circuit)

                date_str = selected_date.replace('/', '-')
                output_filename = f"{selected_circuit}_{date_str}.xlsx"
                output_path = os.path.join(output_dir, output_filename)

                if st.session_state.excel_generator.generate_roadmap(
                    filtered_data, selected_date, selected_circuit, output_path
                ):
                    st.success(f"✅ Feuille de route générée avec succès !")

                    # Boutons de téléchargement côte à côte
                    col_excel, col_pdf = st.columns(2)

                    # Télécharger Excel
                    with col_excel:
                        with open(output_path, 'rb') as f:
                            st.download_button(
                                label=f"📥 Excel",
                                data=f.read(),
                                file_name=output_filename,
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                use_container_width=True
                            )

                    # Générer et télécharger PDF
                    with col_pdf:
                        pdf_filename = output_filename.replace('.xlsx', '.pdf')
                        pdf_path = os.path.join(output_dir, pdf_filename)

                        with st.spinner("Conversion PDF..."):
                            if convert_excel_to_pdf(output_path, pdf_path):
                                with open(pdf_path, 'rb') as f:
                                    st.download_button(
                                        label=f"📄 PDF",
                                        data=f.read(),
                                        file_name=pdf_filename,
                                        mime="application/pdf",
                                        use_container_width=True
                                    )
                            else:
                                st.error("Erreur conversion PDF")
                else:
                    st.error("❌ Erreur lors de la génération")

            else:
                # Générer toutes les feuilles
                circuits_for_date = st.session_state.data_processor.get_circuits_for_date(selected_date)

                progress_bar = st.progress(0)
                status_text = st.empty()

                generated_files = []

                for idx, circuit in enumerate(circuits_for_date):
                    status_text.text(f"Génération de {circuit}... ({idx + 1}/{len(circuits_for_date)})")

                    filtered_data = st.session_state.data_processor.filter_data(selected_date, circuit)

                    date_str = selected_date.replace('/', '-')
                    output_filename = f"{circuit}_{date_str}.xlsx"
                    output_path = os.path.join(output_dir, output_filename)

                    if st.session_state.excel_generator.generate_roadmap(
                        filtered_data, selected_date, circuit, output_path
                    ):
                        generated_files.append((circuit, output_path))

                    progress_bar.progress((idx + 1) / len(circuits_for_date))

                status_text.text("")
                progress_bar.empty()

                if generated_files:
                    st.success(f"✅ {len(generated_files)} feuilles de route générées avec succès !")

                    # Boutons de téléchargement côte à côte
                    col_excel_zip, col_pdf_zip = st.columns(2)

                    # ZIP Excel
                    with col_excel_zip:
                        zip_buffer = io.BytesIO()
                        with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
                            for circuit, file_path in generated_files:
                                zip_file.write(file_path, os.path.basename(file_path))

                        zip_buffer.seek(0)

                        date_str = selected_date.replace('/', '-')
                        zip_filename = f"Feuilles_de_route_Excel_{date_str}.zip"

                        st.download_button(
                            label=f"📥 ZIP Excel ({len(generated_files)} fichiers)",
                            data=zip_buffer,
                            file_name=zip_filename,
                            mime="application/zip",
                            use_container_width=True
                        )

                    # ZIP PDF
                    with col_pdf_zip:
                        with st.spinner(f"Conversion de {len(generated_files)} fichiers en PDF..."):
                            pdf_files = []
                            for circuit, excel_path in generated_files:
                                pdf_filename = os.path.basename(excel_path).replace('.xlsx', '.pdf')
                                pdf_path = os.path.join(output_dir, pdf_filename)
                                if convert_excel_to_pdf(excel_path, pdf_path):
                                    pdf_files.append((circuit, pdf_path))

                            if pdf_files:
                                pdf_zip_buffer = io.BytesIO()
                                with zipfile.ZipFile(pdf_zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
                                    for circuit, pdf_path in pdf_files:
                                        zip_file.write(pdf_path, os.path.basename(pdf_path))

                                pdf_zip_buffer.seek(0)

                                pdf_zip_filename = f"Feuilles_de_route_PDF_{date_str}.zip"

                                st.download_button(
                                    label=f"📄 ZIP PDF ({len(pdf_files)} fichiers)",
                                    data=pdf_zip_buffer,
                                    file_name=pdf_zip_filename,
                                    mime="application/zip",
                                    use_container_width=True
                                )
                            else:
                                st.error("Erreur lors de la conversion PDF")

                    # Afficher la liste des fichiers générés
                    with st.expander("Fichiers générés"):
                        for circuit, file_path in generated_files:
                            st.write(f"✓ {os.path.basename(file_path)}")

                else:
                    st.error("❌ Aucune feuille n'a pu être générée")

    # Nettoyage des fichiers temporaires à la fermeture
    # (Les fichiers temp seront supprimés automatiquement par l'OS)

else:
    st.info("👆 Veuillez télécharger le fichier DATA et le template pour commencer")


# Footer
st.markdown("---")
st.markdown(
    """
    <div style='text-align: center; color: gray;'>
        <p>Générateur de Feuilles de Route v1.0 | Développé avec Streamlit & Python</p>
    </div>
    """,
    unsafe_allow_html=True
)
