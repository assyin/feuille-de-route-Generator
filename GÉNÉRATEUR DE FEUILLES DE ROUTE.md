Je souhaite développer une application Python qui automatise la génération de feuilles de route de transport de fonds (circuits de collecte/livraison) à partir d'un fichier de données quotidiennes vers un template Excel formaté.

Problématique : Actuellement, je dois manuellement copier les données d'un fichier DATA vers des templates de circuits (Abdelmoumen, etc.), ce qui prend beaucoup de temps et génère des erreurs.

Solution attendue : Une application simple qui filtre automatiquement les données par circuit et date, puis génère un fichier Excel rempli selon le template fourni.

FICHIERS FOURNIS
Je vais vous fournir deux fichiers Excel :

DATA-20102025.xlsx : Fichier source contenant toutes les opérations quotidiennes

Abdelmoumen.xls : Template de feuille de route (vide et avec exemple de données)

STRUCTURE DU FICHIER SOURCE (DATA-20102025.xlsx)
Le fichier contient une feuille "DATA" avec 25 colonnes :

Colonnes principales :
Date : Format dd/mm/yyyy (ex: 20/10/2025)

NomBanque : Nom de la banque cliente

secteur : Nom du circuit (ex: "Abdelmoumen", "YEM", "LA CORNICHE", etc.)

CodeAgence : Code de l'agence (ex: "0129", "78031002", "CLIENT-CL")

NomAgence : Nom complet de l'agence (ex: "BAGATELLE / AWB CASA")

NbrBord : Nombre de bordereaux MAD

NbrBordDVS : Nombre de bordereaux devises

MTbillets : Montant en billets

MTpieces : Montant en pièces

Total : Montant total

KsMAD : Numéros des sacs/bordereaux (ex: "C000215974/C000215973")

type : Type d'opération ("Appel" pour livraison, "Collecte" pour ramassage)

etat : État de l'opération (ex: "Normal")

caisse : Binaire (0 ou 1) - indique si c'est une opération caisse

gab : Binaire (0 ou 1) - indique si c'est une opération GAB

HA, HD : Heures arrivée/départ (format "00:00")

commentaire : Observations éventuelles

Nombre de lignes typique : ~2000 opérations par jour, réparties sur plusieurs circuits

STRUCTURE DU TEMPLATE (Abdelmoumen.xls)
Le template contient 2 feuilles :

Feuille 1 : "Feuille de route [nom du circuit]"
Structure d'en-tête (lignes 1-6) :

Ligne 1 : Cellule fusionnée contenant "Date" avec la date à remplir (cellule Col 9)

Ligne 3 :

Col 0: "TF_002V1" (référence fixe)

Col 6-9: "Circuit" avec le nom du circuit (ex: "Abdelmoumen")

Autres cellules: "CPT" Refernce fixe a 'CPT CASA', ("Début de service", "Fin de service" vide)

Ligne 5 : En-têtes des colonnes principales

Ligne 6 : Sous-en-têtes pour les types d'opérations (A = Appel, C = Collecte)

Colonnes de données (à partir de la ligne 7) :

Position	Nom Colonne	Description
Col 0	Code	Code de l'agence (CodeAgence)
Col 2	Nom	Nom de l'agence (NomAgence)
Col 15	Caisse	Checkbox - "X" si caisse=1, vide sinon
Col 16	GAB	Checkbox - "X" si gab=1, vide sinon
Col 17	BBM-A	Billets Banque Marocains - Appel (checkbox)
Col 18	BBM-C	Billets Banque Marocains - Collecte (checkbox)
Col 19	PM-A	Pièces de Monnaie - Appel (checkbox)
Col 20	PM-C	Pièces de Monnaie - Collecte (checkbox)
Col 21	BBE-A	Billets Banque Étrangers - Appel (checkbox)
Col 22	BBE-C	Billets Banque Étrangers - Collecte (checkbox)
Col 23	CHQ-A	Chèques - Appel (checkbox)
Col 24	CHQ-C	Chèques - Collecte (checkbox)
Col 25	Numéros de sacs	Numéros des bordereaux/sacs (KsMAD)
Col 39	BDR MAD	Nombre de bordereaux MAD (NbrBord)
Col 40	BDR DVS	Nombre de bordereaux devises (NbrBordDVS)
Col 41	Arrivée	Heure d'arrivée (format "00:00")
Col 43	Départ	Heure de départ (format "00:00")
Col 45	Observations	Commentaires (commentaire)
Col 48	Vérif. Fin de mission	État (etat)
Feuille 2 : "Fourgons"
Liste des véhicules disponibles (S0101 à S0125) - à utiliser pour liste déroulante dans le template

LOGIQUE DE MAPPING DÉTAILLÉE
1. Mapping Direct (colonne → colonne)
text
DATA.Date → Template ligne 1, col 9
DATA.secteur → Template ligne 3, col 9 (nom du circuit)
DATA.CodeAgence → Template col 0
DATA.NomAgence → Template col 2
DATA.KsMAD → Template col 25
DATA.NbrBord → Template col 39
DATA.NbrBordDVS → Template col 40
DATA.HA → Template col 41 (ou "00:00" par défaut)
DATA.HD → Template col 43 (ou "00:00" par défaut)
DATA.commentaire → Template col 45
DATA.etat → Template col 48
2. Mapping Conditionnel (Checkboxes)
Caisse (Col 15) :

python
if DATA.caisse == 1:
    Template.col_15 = "X"
else:
    Template.col_15 = ""  # vide
GAB (Col 16) :

python
if DATA.gab == 1:
    Template.col_16 = "X"
else:
    Template.col_16 = ""
3. Mapping Complexe (Type d'Opération + Montants)
Important : Les colonnes BBM, PM, BBE, CHQ ont deux sous-colonnes chacune (A pour Appel, C pour Collecte)

BBM (Billets de Banque Marocains) - Cols 17-18 :

python
if DATA.type == "Appel" and DATA.MTbillets > 0:
    Template.col_17 = "X"  # Marquer A
    # Optionnel: ajouter montant si nécessaire
elif DATA.type == "Collecte" and DATA.MTbillets > 0:
    Template.col_18 = "X"  # Marquer C
PM (Pièces de Monnaie) - Cols 19-20 :

python
if DATA.type == "Appel" and DATA.MTpieces > 0:
    Template.col_19 = "X"  # Marquer A
elif DATA.type == "Collecte" and DATA.MTpieces > 0:
    Template.col_20 = "X"  # Marquer C
BBE et CHQ (Cols 21-24) :
Pour l'instant, laisser vides sauf si logique métier spécifique existe dans les données. Vous pourrez implémenter une logique basée sur d'autres critères si nécessaire.

4. Gestion des Doublons/Groupement
Cas particulier : Une même agence peut avoir plusieurs opérations le même jour (plusieurs lignes dans DATA).

Règles :

Si même CodeAgence, créer une ligne par opération dans le template

Conserver l'ordre des données source

SPÉCIFICATIONS TECHNIQUES
Bibliothèques Python recommandées :
openpyxl : Pour manipuler les fichiers Excel avec préservation du formatage

pandas : Pour lire et filtrer les données

streamlit OU gradio : Pour créer l'interface utilisateur simple

datetime : Pour gérer les dates

Interface Utilisateur (Simple)
Inputs requis :

Upload du fichier DATA (format Excel)

Sélection de la date (date picker)

Sélection du circuit/secteur (dropdown automatique depuis les valeurs uniques de la colonne "secteur")

Dropdown optionnel : Véhicule (chargé depuis la feuille "Fourgons" du template)

Output :

Bouton "Générer la feuille de route"

Téléchargement automatique du fichier Excel généré : [Circuit]_[Date].xlsx

Workflow de l'Application
text
1. L'utilisateur upload le fichier DATA
2. L'application charge le template vierge (Abdelmoumen.xls)
3. L'utilisateur sélectionne date + circuit
4. L'application filtre les données :
   - Filtrer par DATA.Date == date_selectionnée
   - Filtrer par DATA.secteur == circuit_selectionné
5. Copier le template vierge
6. Remplir l'en-tête :
   - Date dans ligne 1, col 9
   - Circuit dans ligne 3, col 9
   - Début/Fin service laisser vide
7. Pour chaque ligne de données filtrées :
   - Ajouter une ligne dans le template (à partir ligne 7)
   - Appliquer tous les mappings (direct, conditionnel, complexe)
   - Gérer les checkboxes (X ou vide)
8. Sauvegarder le fichier avec le bon nom
9. Proposer le téléchargement
Contraintes Importantes
Préserver le formatage du template : Utiliser openpyxl en mode "read-write" pour conserver les cellules fusionnées, bordures, couleurs, etc.

Gestion des cellules fusionnées : Attention aux cellules d'en-tête qui sont fusionnées (notamment Date et Circuit)

Validation des données :

Vérifier que le fichier DATA contient bien les colonnes requises

Afficher un message d'erreur si aucune donnée ne correspond aux filtres

Validation du format de date

Performance : Le fichier DATA peut contenir 2000+ lignes, optimiser le filtrage avec pandas

Logs/Feedback utilisateur :

Afficher le nombre d'opérations trouvées après filtrage

Indiquer la progression pendant la génération

Confirmer le succès avec un message

EXEMPLE DE RÉSULTAT ATTENDU
Input :

Fichier DATA avec 1956 opérations du 20/10/2025

Date sélectionnée : 20/10/2025

Circuit sélectionné : "Abdelmoumen"

Output attendu :

Fichier Abdelmoumen_20-10-2025.xlsx

En-tête rempli avec date et nom circuit

Environ 15-20 lignes d'opérations filtrées pour ce circuit

Toutes les colonnes correctement mappées

Checkboxes marquées selon les règles

Format identique au template original

LIVRABLES DEMANDÉS
Code Python complet avec commentaires détaillés

Interface Streamlit ou Gradio fonctionnelle et intuitive

README avec instructions d'installation et d'utilisation

Gestion des erreurs robuste avec messages clairs

Fonction de test pour valider le mapping avec quelques exemples

QUESTIONS À CLARIFIER 
Faut-il gérer plusieurs circuits en une seule fois (génération multiple) ?

Reponse : Oui donner la possibilité de gener tout les circuit a la foit et les telecharger dans un fichier une par une ou telecharger tout les cicruit regroupé dans un seul fichier

Y a-t-il des règles spécifiques pour BBE et CHQ que je n'ai pas mentionnées ?
Non pas de regle specifique.

Voulez-vous pouvoir éditer le template directement dans l'interface ?

Non
