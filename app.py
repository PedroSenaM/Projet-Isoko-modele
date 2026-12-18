import base64
import hashlib
import io
import json
import math
import xml.etree.ElementTree as ET
from datetime import datetime, timezone

import folium
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import ExifTags, Image, ImageDraw
from shapely.geometry import Polygon as ShapelyPolygon
from streamlit_folium import st_folium

# ==============================================================================
# CONFIGURATION DE LA PAGE
# ==============================================================================
st.set_page_config(
    page_title="Projet Isoko Modèle — MRV & PSE Concession 5220 (v4.2)",
    page_icon="🌳",
    layout="wide",
    initial_sidebar_state="expanded",
)

DATA_VERSION = "v18_corporate"

# ==============================================================================
# THÈME VISUEL 2 : CORPORATE CLAIR + @MEDIA PRINT
# ==============================================================================
st.markdown(
    """
<style>
    .stApp {
        background-color: #FFFFFF;
        color: #1F2937;
    }
    [data-testid="stSidebar"] {
        background-color: #F8F9FA;
        border-right: 1px solid #E5E7EB;
    }
    h1, h2, h3 {
        color: #0F4C81 !important;
    }
    [data-testid="stMetric"] {
        background-color: #F8F9FA;
        border: 1px solid #E5E7EB;
        border-radius: 8px;
        padding: 12px 14px;
    }
    [data-testid="stMetricValue"] {
        color: #0F4C81;
        font-size: 1.5rem !important;
    }
    @media print {
        [data-testid="stSidebar"],
        header[data-testid="stHeader"],
        .stButton,
        .stDownloadButton,
        .stChatInput,
        .no-print {
            display: none !important;
        }
        .stApp, body {
            background-color: #FFFFFF !important;
            color: #000000 !important;
        }
        .block-container {
            max-width: 100% !important;
            padding: 0.5cm !important;
        }
        [data-testid="stMetric"] {
            border: 1px solid #000000 !important;
            break-inside: avoid;
        }
    }
</style>
""",
    unsafe_allow_html=True,
)

# ==============================================================================
# DONNÉES DE RÉFÉRENCE (CONCESSION 5220 - ISOKO)
# ==============================================================================
CONCESSION_INFO = {
    "Concession": "5220 - Isoko",
    "Province": "Mai-Ndombe",
    "Territoire": "Oshwe",
    "Secteur": "Lukenie",
    "Groupement": "Batito-Sud",
    "Villages": "32 (incluant Oshwe)",
    "Surface SIG (ha)": "211 283 ha",
    "Surface forêt (ha)": "126 231 ha",
    "Population estimée": "98 384 hab.",
    "Faune clé": "Éléphants, Bonobos, Buffles de forêt",
    "Moteurs de déforestation": "Agriculture sur brûlis (Sud - axe Kasai) & Makala (Nord - axe Lukénie)",
    "Référence allométrique": "Chave et al. (2014) — Forêts tropicales du Bassin du Congo (Tier 3)",
    "Connectivité Terrain": "Terminaux Starlink (Oshwe, Isoko Nord, Yuki Sud) + Garmin inReach Mini 3",
    "Dispositif Humain": "48 permanents (ségrégation Implémentation / MRV) + 250–400 opérateurs communautaires",
}

SPECIES_WOOD_DENSITY = {
    "Acacia auriculiformis (Bois-énergie)": 0.60,
    "Theobroma cacao (Cacao sous ombrage)": 0.42,
    "Elaeis guineensis (Palmier sélectionné)": 0.45,
    "Leucaena leucocephala (Haies vives)": 0.56,
    "Millettia laurentii (Wenge — RNA)": 0.78,
    "Inga edulis (Arbre d'ombrage)": 0.52,
    "Musanga cecropioides (Parasolier — RNA)": 0.28,
    "Pericopsis elata (Afrormosia — Essences locales)": 0.64,
}

BOUNDS = {"lat_min": -4.02, "lat_max": -3.38, "lon_min": 19.38, "lon_max": 19.86}

CONCESSION_OUTLINE = [
    [-3.410, 19.475], [-3.420, 19.560], [-3.410, 19.680], [-3.425, 19.795],
    [-3.530, 19.835], [-3.680, 19.845], [-3.770, 19.810], [-3.780, 19.650],
    [-3.820, 19.575], [-3.950, 19.555], [-4.000, 19.530], [-3.975, 19.460],
    [-3.925, 19.415], [-3.830, 19.440], [-3.760, 19.405], [-3.620, 19.440],
    [-3.490, 19.460],
]

ACTIVITY_STYLES = {
    "Pépinière communautaire (Bois-énergie / Agroforesterie)": {"hex": "#FF6F00", "pin_color": "orange", "icon": "seedling"},
    "Boisement ou reboisement à vocation bois-énergie": {"hex": "#1B5E20", "pin_color": "darkgreen", "icon": "tree"},
    "Agroforesterie": {"hex": "#0277BD", "pin_color": "blue", "icon": "leaf"},
    "Agriculture libre de déforestation": {"hex": "#F9A825", "pin_color": "beige", "icon": "tractor"},
    "Régénération naturelle assistée": {"hex": "#6A1B9A", "pin_color": "purple", "icon": "spa"},
    "Conservation forestière": {"hex": "#00695C", "pin_color": "cadetblue", "icon": "shield-alt"},
}

DEFAULT_ACTIVITIES = [
    {"ID": "ACT-01", "Activité PAY4FOREST": "Agriculture libre de déforestation", "Zone": "Sud concession", "Villages": "Yuki, Yukikengendu, Yuki Ngolo, Yuki Kangonda", "Date début": "2026-06-15", "Superficie cible (ha)": 2000, "Superficie validée (ha)": 320, "Facteur CO2 (tCO2e/ha/an)": 4.5, "Arbres/ha": 50},
    {"ID": "ACT-02", "Activité PAY4FOREST": "Agroforesterie", "Zone": "Sud concession", "Villages": "Yuki, Yukikengendu, Yuki Ngolo, Yuki Kangonda", "Date début": "2026-05-10", "Superficie cible (ha)": 9000, "Superficie validée (ha)": 1150, "Facteur CO2 (tCO2e/ha/an)": 8.5, "Arbres/ha": 250},
    {"ID": "ACT-03", "Activité PAY4FOREST": "Agroforesterie", "Zone": "Nord concession", "Villages": "Oshwe, Iyembe, et ses environs", "Date début": "2026-07-01", "Superficie cible (ha)": 2500, "Superficie validée (ha)": 400, "Facteur CO2 (tCO2e/ha/an)": 8.5, "Arbres/ha": 250},
    {"ID": "ACT-04", "Activité PAY4FOREST": "Agroforesterie", "Zone": "Nord concession", "Villages": "Isoko, Bindja, Lisala, Nongenzale, Nongempela, Bisenge", "Date début": "2026-07-20", "Superficie cible (ha)": 1700, "Superficie validée (ha)": 280, "Facteur CO2 (tCO2e/ha/an)": 8.5, "Arbres/ha": 250},
    {"ID": "ACT-05", "Activité PAY4FOREST": "Boisement ou reboisement à vocation bois-énergie", "Zone": "Nord concession", "Villages": "Isoko, Bindja, Lisala, Nongenzale, Nongempela, Bisenge", "Date début": "2026-04-12", "Superficie cible (ha)": 2500, "Superficie validée (ha)": 450, "Facteur CO2 (tCO2e/ha/an)": 14.0, "Arbres/ha": 1100},
    {"ID": "ACT-06", "Activité PAY4FOREST": "Boisement ou reboisement à vocation bois-énergie", "Zone": "Nord concession", "Villages": "Oshwe, Iyembe, et ses environs", "Date début": "2026-04-25", "Superficie cible (ha)": 6500, "Superficie validée (ha)": 980, "Facteur CO2 (tCO2e/ha/an)": 14.0, "Arbres/ha": 1100},
    {"ID": "ACT-07", "Activité PAY4FOREST": "Régénération naturelle assistée", "Zone": "Sud concession", "Villages": "Yuki, Yukikengendu, Yuki Ngolo, Yuki Kangonda", "Date début": "2026-08-05", "Superficie cible (ha)": 800, "Superficie validée (ha)": 150, "Facteur CO2 (tCO2e/ha/an)": 6.0, "Arbres/ha": 400},
    {"ID": "ACT-08", "Activité PAY4FOREST": "Conservation forestière", "Zone": "Centre concession", "Villages": "Massif forestier central (Batito-Sud)", "Date début": "2026-03-01", "Superficie cible (ha)": 0, "Superficie validée (ha)": 0, "Facteur CO2 (tCO2e/ha/an)": 10.0, "Arbres/ha": 0},
    {"ID": "ACT-09", "Activité PAY4FOREST": "Régénération naturelle non assistée", "Zone": "À définir", "Villages": "-", "Date début": "2026-09-01", "Superficie cible (ha)": 0, "Superficie validée (ha)": 0, "Facteur CO2 (tCO2e/ha/an)": 3.5, "Arbres/ha": 0},
]

DEMO_INREACH_POINTS = [
    {"Nom": "Pépinière Communautaire — Axe Oshwe / Isoko", "Activité": "Pépinière communautaire (Bois-énergie / Agroforesterie)", "Zone": "Nord concession", "Type": "Polygone + Pin (inReach Mini 3)", "Latitude": -3.4350, "Longitude": 19.5050, "Surface (ha)": 12.5, "Date": "2026-04-05", "Opérateur": "ONG Forêt Verte Oshwe (Resp. Jean-Paul M.)", "Statut": "Validé (0% chevauchement Shapely)", "NDVI Sentinel-2": 0.64, "Alertes Radar RADD": "0 alerte", "Description": "Périmètre clôturé en terre ferme près d'Isoko (capacité : 120 000 plants/an d'Acacia auriculiformis, cacao et essences locales).", "Coords": [[-3.4300, 19.4990], [-3.4300, 19.5110], [-3.4400, 19.5110], [-3.4400, 19.4990]]},
    {"Nom": "Parcelle Pilote Makala Durable — Isoko / Bindja", "Activité": "Boisement ou reboisement à vocation bois-énergie", "Zone": "Nord concession", "Type": "Polygone + Pin (inReach Mini 3)", "Latitude": -3.4520, "Longitude": 19.5620, "Surface (ha)": 45.2, "Date": "2026-04-12", "Opérateur": "ONG Forêt Verte Oshwe (Équipe Bindja)", "Statut": "Validé (0% chevauchement Shapely)", "NDVI Sentinel-2": 0.71, "Alertes Radar RADD": "0 alerte", "Description": "Plantation d'Acacia auriculiformis sur zone de savane/culture dégradée (Nord) pour produire du makala durable.", "Coords": [[-3.4450, 19.5530], [-3.4450, 19.5710], [-3.4590, 19.5710], [-3.4590, 19.5530]]},
    {"Nom": "Bloc Bois-Énergie — Secteur Oshwe / Iyembe", "Activité": "Boisement ou reboisement à vocation bois-énergie", "Zone": "Nord concession", "Type": "Polygone + Pin (inReach Mini 3)", "Latitude": -3.4750, "Longitude": 19.4950, "Surface (ha)": 85.0, "Date": "2026-04-25", "Opérateur": "ONG Action Climat Lukénie", "Statut": "Validé (0% chevauchement Shapely)", "NDVI Sentinel-2": 0.69, "Alertes Radar RADD": "0 alerte", "Description": "Reboisement bois-énergie en terre ferme (zone dégradée Nord-Ouest) réduisant la pression sur la forêt dense.", "Coords": [[-3.4670, 19.4850], [-3.4670, 19.5050], [-3.4830, 19.5050], [-3.4830, 19.4850]]},
    {"Nom": "Bloc Agroforesterie Nord — Nongenzale", "Activité": "Agroforesterie", "Zone": "Nord concession", "Type": "Polygone + Pin (inReach Mini 3)", "Latitude": -3.4550, "Longitude": 19.6550, "Surface (ha)": 38.5, "Date": "2026-07-20", "Opérateur": "Groupement Familial Nongenzale (Chef B. Ilunga)", "Statut": "Validé (0% chevauchement Shapely)", "NDVI Sentinel-2": 0.68, "Alertes Radar RADD": "0 alerte", "Description": "Association cultures vivrières (manioc, arachide) et arbres fertilitaires sur les terres agricoles du Nord-Est.", "Coords": [[-3.4470, 19.6450], [-3.4470, 19.6650], [-3.4630, 19.6650], [-3.4630, 19.6450]]},
    {"Nom": "Bloc Agroforesterie Cacao & Palmier — Yuki Sud", "Activité": "Agroforesterie", "Zone": "Sud concession", "Type": "Polygone + Pin (inReach Mini 3)", "Latitude": -3.9520, "Longitude": 19.5150, "Surface (ha)": 62.8, "Date": "2026-05-10", "Opérateur": "Groupement Familial Yuki (Maman Marie K.)", "Statut": "Validé (0% chevauchement Shapely)", "NDVI Sentinel-2": 0.74, "Alertes Radar RADD": "0 alerte", "Description": "Système agroforestier pérenne (cacao sous ombrage, palmier sélectionné et manioc) en terre ferme dans la zone Culture Sud.", "Coords": [[-3.9440, 19.5050], [-3.9440, 19.5250], [-3.9600, 19.5250], [-3.9600, 19.5050]]},
    {"Nom": "Périmètre Agriculture Libre de Déforestation — Est Yuki", "Activité": "Agriculture libre de déforestation", "Zone": "Sud concession", "Type": "Polygone + Pin (inReach Mini 3)", "Latitude": -3.9280, "Longitude": 19.4750, "Surface (ha)": 54.0, "Date": "2026-06-15", "Opérateur": "Coopérative Agricole Yuki-Ngolo (Resp. P. Kabongo)", "Statut": "Validé (0% chevauchement Shapely)", "NDVI Sentinel-2": 0.62, "Alertes Radar RADD": "0 alerte", "Description": "Itinéraire technique agricole durable sans brûlis sur plateau (à l'est de Yuki, hors zone inondable du Kasai).", "Coords": [[-3.9200, 19.4650], [-3.9200, 19.4850], [-3.9360, 19.4850], [-3.9360, 19.4650]]},
    {"Nom": "Zone Régénération Naturelle Assistée (RNA) — Yuki-Kengendu", "Activité": "Régénération naturelle assistée", "Zone": "Sud concession", "Type": "Polygone + Pin (inReach Mini 3)", "Latitude": -3.8900, "Longitude": 19.5200, "Surface (ha)": 32.4, "Date": "2026-08-05", "Opérateur": "ONG Développement Durable Mai-Ndombe", "Statut": "Validé (0% chevauchement Shapely)", "NDVI Sentinel-2": 0.77, "Alertes Radar RADD": "0 alerte", "Description": "Mise en défens participative en zone de transition forêt secondaire / culture au nord de Yuki-Kengendu.", "Coords": [[-3.8820, 19.5100], [-3.8820, 19.5300], [-3.8980, 19.5300], [-3.8980, 19.5100]]},
    {"Nom": "Noyau de Conservation Forestière — Massif Central", "Activité": "Conservation forestière", "Zone": "Centre concession", "Type": "Polygone + Pin (inReach Mini 3)", "Latitude": -3.6400, "Longitude": 19.6100, "Surface (ha)": 420.0, "Date": "2026-03-01", "Opérateur": "Équipe Conservation KFBS / Batito-Sud", "Statut": "Validé (Zone tampon biodiversité)", "NDVI Sentinel-2": 0.86, "Alertes Radar RADD": "0 alerte", "Description": "Forêt dense sempervirente intacte au cœur de la concession 5220 (habitat Bonobos et Éléphants de forêt).", "Coords": [[-3.6100, 19.5750], [-3.6100, 19.6450], [-3.6700, 19.6450], [-3.6700, 19.5750]]},
]

DEMO_OVERLAP_CONFLICT = {
    "Nom": "Tentative Doublon (Rejetée) — Déclaration ONG Externe",
    "Parcelle_Conflit": "Parcelle Pilote Makala Durable — Isoko / Bindja",
    "Latitude": -3.4555,
    "Longitude": 19.5695,
    "Coords": [[-3.4500, 19.5620], [-3.4500, 19.5780], [-3.4620, 19.5780], [-3.4620, 19.5620]],
    "Motif": "Chevauchement géométrique détecté par Shapely sur une parcelle déjà rémunérée en PSE. Enregistrement et décaissement bloqués automatiquement.",
}

DEMO_RADAR_ALERTS = [
    {"ID Alerte": "RADD-2026-114", "Zone": "Terre Ferme Nord (Forêt Sud-Bindja)", "Latitude": -3.4650, "Longitude": 19.6050, "Date Détection": "2026-11-14", "Surface Perturbée (ha)": 0.45, "Confiance": "Haute (Sentinel-1 Radar)", "Problème Détecté": "Ouverture illégale de canopée (coupe de bois pour charbon/makala) détectée par radar en forêt dense, hors zone autorisée.", "Action Terrain": "Patrouille communautaire dépêchée — coupe makala stoppée avant extension vers les blocs PSE."},
    {"ID Alerte": "RADD-2026-119", "Zone": "Terre Ferme Sud (Plateau Est-Yuki)", "Latitude": -3.9320, "Longitude": 19.5350, "Date Détection": "2026-11-28", "Surface Perturbée (ha)": 0.30, "Confiance": "Haute (Sentinel-1 Radar)", "Problème Détecté": "Défrichement sur brûlis agricole détecté en lisière forestière (risque de feu vers les parcelles agroforestières).", "Action Terrain": "Vérification terrain en cours — sensibilisation agricole et rappel des règles sans brûlis."},
    {"ID Alerte": "RADD-2026-123", "Zone": "Terre Ferme Est (Lisière Est-Nongenzale)", "Latitude": -3.5600, "Longitude": 19.7750, "Date Détection": "2026-12-05", "Surface Perturbée (ha)": 0.62, "Confiance": "Haute (Sentinel-1 Radar)", "Problème Détecté": "Sciage artisanal illégal détecté sous couvert nuageux en périphérie Est de la concession.", "Action Terrain": "Équipe écogardes Nord mobilisée avec Garmin inReach Mini 3 pour constat géolocalisé."},
    {"ID Alerte": "RADD-2026-127", "Zone": "Terre Ferme Ouest (Périphérie Axe Oshwe)", "Latitude": -3.7400, "Longitude": 19.4550, "Date Détection": "2026-12-12", "Surface Perturbée (ha)": 0.38, "Confiance": "Haute (Sentinel-1 Radar)", "Problème Détecté": "Ouverture de piste et abattage isolé détectés par radar Sentinel-1 en bordure Ouest.", "Action Terrain": "Patrouille préventive planifiée — sécurisation de la zone tampon vers le massif central."},
]

DEFAULT_BIOMETRIC_TRACKING = [
    {"Code Parcelle": "ISO-BE-05", "Activité": "Boisement bois-énergie", "Zone": "Nord concession", "Opérateur (ONG / Famille)": "ONG Forêt Verte Oshwe — Équipe Bindja", "Espèce principale": "Acacia auriculiformis (Bois-énergie)", "Date plantation": "2026-04-12", "Densité bois ρ (g/cm³)": 0.60, "Arbres plantés/ha": 1100, "Taux survie (%)": 91, "Hauteur J0 (cm)": 35, "Hauteur M+3 (cm)": 95, "Hauteur M+6 (cm)": 185, "Hauteur M+12 (cm)": 340, "DAP M+12 (cm)": 6.2, "Observation terrain": "Croissance rapide confirmée sur sol sablonneux dégradé (Isoko)."},
    {"Code Parcelle": "ISO-BE-06", "Activité": "Boisement bois-énergie", "Zone": "Nord concession", "Opérateur (ONG / Famille)": "ONG Action Climat Lukénie — Oshwe", "Espèce principale": "Acacia auriculiformis (Bois-énergie)", "Date plantation": "2026-04-25", "Densité bois ρ (g/cm³)": 0.60, "Arbres plantés/ha": 1100, "Taux survie (%)": 92, "Hauteur J0 (cm)": 32, "Hauteur M+3 (cm)": 90, "Hauteur M+6 (cm)": 178, "Hauteur M+12 (cm)": 325, "DAP M+12 (cm)": 5.9, "Observation terrain": "Désherbage mécanique assuré par les cultures intercalaires."},
    {"Code Parcelle": "ISO-AGF-02", "Activité": "Agroforesterie", "Zone": "Sud concession", "Opérateur (ONG / Famille)": "Groupement Familial Yuki — Maman Marie K.", "Espèce principale": "Theobroma cacao (Cacao sous ombrage)", "Date plantation": "2026-05-10", "Densité bois ρ (g/cm³)": 0.42, "Arbres plantés/ha": 250, "Taux survie (%)": 89, "Hauteur J0 (cm)": 40, "Hauteur M+3 (cm)": 65, "Hauteur M+6 (cm)": 110, "Hauteur M+12 (cm)": 175, "DAP M+12 (cm)": 3.8, "Observation terrain": "Association réussie avec manioc et arbres d'ombrage Inga."},
    {"Code Parcelle": "ISO-AGF-04", "Activité": "Agroforesterie", "Zone": "Nord concession", "Opérateur (ONG / Famille)": "Groupement Familial Nongenzale — B. Ilunga", "Espèce principale": "Inga edulis (Arbre d'ombrage)", "Date plantation": "2026-07-20", "Densité bois ρ (g/cm³)": 0.52, "Arbres plantés/ha": 250, "Taux survie (%)": 93, "Hauteur J0 (cm)": 55, "Hauteur M+3 (cm)": 82, "Hauteur M+6 (cm)": 125, "Hauteur M+12 (cm)": 240, "DAP M+12 (cm)": 5.1, "Observation terrain": "Bon enracinement ; entretien mécanique sans brûlis."},
    {"Code Parcelle": "ISO-AGR-01", "Activité": "Agriculture libre de déforestation", "Zone": "Sud concession", "Opérateur (ONG / Famille)": "Coopérative Yuki-Ngolo — P. Kabongo", "Espèce principale": "Leucaena leucocephala (Haies vives)", "Date plantation": "2026-06-15", "Densité bois ρ (g/cm³)": 0.56, "Arbres plantés/ha": 120, "Taux survie (%)": 96, "Hauteur J0 (cm)": 20, "Hauteur M+3 (cm)": 78, "Hauteur M+6 (cm)": 150, "Hauteur M+12 (cm)": 220, "DAP M+12 (cm)": 4.4, "Observation terrain": "Rendement manioc +35% sans défrichement de forêt primaire."},
    {"Code Parcelle": "ISO-RNA-07", "Activité": "Régénération naturelle assistée", "Zone": "Sud concession", "Opérateur (ONG / Famille)": "ONG Développement Durable Mai-Ndombe", "Espèce principale": "Millettia laurentii (Wenge — RNA)", "Date plantation": "2026-08-05", "Densité bois ρ (g/cm³)": 0.78, "Arbres plantés/ha": 400, "Taux survie (%)": 88, "Hauteur J0 (cm)": 45, "Hauteur M+3 (cm)": 88, "Hauteur M+6 (cm)": 140, "Hauteur M+12 (cm)": 245, "DAP M+12 (cm)": 5.4, "Observation terrain": "Dégagement des lianes effectué ; protection anti-feux active."},
]

MAKALA_TRANSITION_AGR = [
    {"Activité de Transition (AGR)": "Fours de carbonisation améliorés (Type Casamance)", "Zone cible": "Nord (Oshwe, Isoko, Bindja)", "Période": "Années 1 à 5", "Impact attendu": "Rendement énergétique doublé (de 12% à 25%) → -45% de bois prélevé en forêt naturelle.", "Bénéficiaires": "Charbonniers locaux (ONG & familles)", "Statut": "Déploiement pilote"},
    {"Activité de Transition (AGR)": "Cultures vivrières intercalaires (Manioc, Arachide, Niébé)", "Zone cible": "Nord (inter-rangs des plantations d'Acacia)", "Période": "Années 1 à 3", "Impact attendu": "Revenu immédiat dès le 6e mois tout en assurant le désherbage naturel des jeunes arbres.", "Bénéficiaires": "Groupements familiaux (1/3)", "Statut": "Actif"},
    {"Activité de Transition (AGR)": "Apiculture forestière & Produits Forestiers Non Ligneux (PFNL)", "Zone cible": "Nord & Périphérie Massif Central", "Période": "Années 1 à 5+", "Impact attendu": "Valorisation directe de la forêt debout (miel, chenilles, marantacées) sans abattage.", "Bénéficiaires": "Associations de femmes & PA (Oshwe)", "Statut": "En structuration"},
    {"Activité de Transition (AGR)": "Foyers améliorés domestiques (distribution communautaire)", "Zone cible": "32 villages (Batito-Sud)", "Période": "Années 1 à 4", "Impact attendu": "Réduction de 35% de la consommation domestique de bois-énergie par ménage.", "Bénéficiaires": "Ménages ruraux", "Statut": "Planifié"},
]

DEFAULT_TEAMS_DATA = [
    {"Pôle": "Coordination, PSE & Logistique", "Fonction": "Directeur de Projet", "Effectif": 1, "Affectation": "Base Oshwe / Kinshasa", "Mission Principale": "Pilotage global, relations bailleurs PAY4FOREST, autorités locales et validation budgétaire."},
    {"Pôle": "Coordination, PSE & Logistique", "Fonction": "Coordinateur des Opérations (Nord / Sud)", "Effectif": 1, "Affectation": "Concession 5220 (Nord & Sud)", "Mission Principale": "Planification hebdomadaire terrain, suivi des objectifs d'hectares et encadrement des ONG locales."},
    {"Pôle": "Coordination, PSE & Logistique", "Fonction": "Responsable Administratif & Paiements PSE", "Effectif": 1, "Affectation": "Base Oshwe / Isoko", "Mission Principale": "Trésorerie, contrats ONG (2/3) & familles (1/3), décaissement des jalons PSE après validation MRV."},
    {"Pôle": "Coordination, PSE & Logistique", "Fonction": "Technicien Logistique, Solaire & Starlink", "Effectif": 1, "Affectation": "Bases Nord & Sud", "Mission Principale": "Maintenance des 3 terminaux Starlink (bases solaires 48V), parc motos/4x4 et intrants pépinières."},
    {"Pôle": "Coordination, PSE & Logistique", "Fonction": "Chauffeurs / Pilotes Fluviaux", "Effectif": 2, "Affectation": "Axes Lukénie & Kasai", "Mission Principale": "Transport des plants, équipements et équipes entre Oshwe, Isoko, Bindja et Yuki."},
    {"Pôle": "Implémentation — Bois-Énergie & Pépinières", "Fonction": "Ingénieur Forestier", "Effectif": 1, "Affectation": "Nord (9 000 ha)", "Mission Principale": "Supervision technique des plantations d'Acacia auriculiformis et suivi phytosanitaire."},
    {"Pôle": "Implémentation — Bois-Énergie & Pépinières", "Fonction": "Techniciens Pépiniéristes", "Effectif": 3, "Affectation": "Pépinière Centrale Oshwe / Isoko", "Mission Principale": "Production de 120 000 à 500 000 plants/an (Acacia, cacao, essences locales) et gestion de l'irrigation."},
    {"Pôle": "Implémentation — Bois-Énergie & Pépinières", "Fonction": "Moniteurs Forestiers Terrain", "Effectif": 8, "Affectation": "Nord (Isoko, Bindja, Oshwe, Iyembe)", "Mission Principale": "Encadrement direct des équipes communautaires (ONG & familles) lors du piquetage et de la plantation."},
    {"Pôle": "Implémentation — Agroforesterie & Agri. Durable", "Fonction": "Ingénieurs Agronomes", "Effectif": 2, "Affectation": "1 Sud (Yuki) / 1 Nord (Oshwe)", "Mission Principale": "Déploiement des systèmes cacao/palmier/manioc et itinéraires agricoles sans brûlis (15 200 ha)."},
    {"Pôle": "Implémentation — Agroforesterie & Agri. Durable", "Fonction": "Vulgarisateurs Agricoles", "Effectif": 8, "Affectation": "4 Sud / 4 Nord", "Mission Principale": "Formation des groupements familiaux aux cultures intercalaires et pratiques agricoles durables."},
    {"Pôle": "Implémentation — RNA, Conservation & Makala", "Fonction": "Technicien AGR & Efficacité Énergétique", "Effectif": 1, "Affectation": "Nord & 32 villages Batito-Sud", "Mission Principale": "Déploiement des fours Casamance, foyers améliorés, apiculture et filières PFNL (transition Années 1–5)."},
    {"Pôle": "Implémentation — RNA, Conservation & Makala", "Fonction": "Écogardes / Patrouilleurs Communautaires", "Effectif": 8, "Affectation": "Massif Central & Zone RNA (Sud)", "Mission Principale": "Surveillance anti-feux, entretien des pare-feux RNA et intervention rapide sur alertes Radar RADD."},
    {"Pôle": "Contrôle Indépendant (MRV & Gouvernance)", "Fonction": "Spécialiste SIG, Satellite & MRV", "Effectif": 1, "Affectation": "Base Isoko / Plateforme Cloud", "Mission Principale": "Contrôle anti-chevauchement Shapely, analyse Sentinel-1/2, allométrie Chave et al. et audits bailleurs."},
    {"Pôle": "Contrôle Indépendant (MRV & Gouvernance)", "Fonction": "Agents de Vérification MRV (Indépendants)", "Effectif": 6, "Affectation": "3 Nord / 3 Sud", "Mission Principale": "Relevés Garmin inReach Mini 3, photos Android EXIF, mesures DAP/Hauteur (PSP) et envoi via Starlink."},
    {"Pôle": "Contrôle Indépendant (MRV & Gouvernance)", "Fonction": "Agents Sociaux & Fonciers (§7.1 – §7.3)", "Effectif": 4, "Affectation": "Groupement Batito-Sud (32 villages)", "Mission Principale": "Suivi CLIP, cartographie participative, collecte des titres coutumiers et médiation communautaire."},
]

SEGREGATION_MATRIX = [
    {"Activité PAY4FOREST": "Pépinière & Bois-Énergie (Nord)", "Équipe d'Implémentation": "Ing. Forestier + Pépiniéristes + Moniteurs + ONG", "Équipe de Contrôle Indépendant": "Agents MRV Nord + Spécialiste SIG", "Preuve Obligatoire pour Déblocage PSE": "Polygone inReach Mini 3 (0% chevauchement Shapely) + Photos EXIF Starlink + Survie > 80% (M+6)."},
    {"Activité PAY4FOREST": "Agroforesterie & Agri. sans Déforestation", "Équipe d'Implémentation": "Ing. Agronomes + Vulgarisateurs + Familles", "Équipe de Contrôle Indépendant": "Agents MRV Sud/Nord + Agents Fonciers", "Preuve Obligatoire pour Déblocage PSE": "Titre coutumier (§7.3) + Photos EXIF géolocalisées + Absence de brûlis (Sentinel-2)."},
    {"Activité PAY4FOREST": "RNA & Conservation Forestière", "Équipe d'Implémentation": "Technicien AGR + Écogardes communautaires", "Équipe de Contrôle Indépendant": "Spécialiste SIG & MRV + Agents MRV", "Preuve Obligatoire pour Déblocage PSE": "0 alerte Radar Sentinel-1 RADD + PV patrouille + Mesures DAP/Hauteur Chave et al. (M+12)."},
    {"Activité PAY4FOREST": "Plan de Transition Makala (AGR)", "Équipe d'Implémentation": "Technicien AGR & Énergie", "Équipe de Contrôle Indépendant": "Agents Sociaux + Responsable PSE", "Preuve Obligatoire pour Déblocage PSE": "PV de remise des fours Casamance + Photos EXIF d'utilisation effective transmises via Starlink."},
]

TIMELINE_PHASES = [
    {"Phase": "Phase 0 : Préparation & Gouvernance", "Période": "Mois 1 – 3 (T1 An 1)", "Début": "2026-01-01", "Fin": "2026-03-31", "Objectif Surfaces": "Installation bases", "Actions d'Implémentation": "Installation bases solaires + 3 terminaux Starlink ; mise en place pépinière centrale (Oshwe/Isoko) ; recrutement des 48 permanents.", "Actions de Contrôle MRV & PSE": "Actualisation CLIP (§7.1), cartographie participative des clans et collecte des premiers titres coutumiers (§7.3)."},
    {"Phase": "Phase 1 : Déploiement Pilote", "Période": "Mois 4 – 12 (An 1)", "Début": "2026-04-01", "Fin": "2026-12-31", "Objectif Surfaces": "5 000 ha cumulés", "Actions d'Implémentation": "Plantations pilotes Bois-énergie (Nord) et Agroforesterie (Sud) ; distribution des premiers fours Casamance et cultures intercalaires.", "Actions de Contrôle MRV & PSE": "Relevés inReach Mini 3 + contrôle Shapely ; Paiement Jalon 1 (30%) à J0 et Jalon 2 (30%) à M+6 sur photos EXIF Starlink."},
    {"Phase": "Phase 2 : Passage à l'Échelle", "Période": "Année 2 (2027)", "Début": "2027-01-01", "Fin": "2027-12-31", "Objectif Surfaces": "12 000 ha cumulés", "Actions d'Implémentation": "Extension pépinières Nord/Sud ; déploiement massif agriculture sans brûlis (axe Kasai) et blocs agroforestiers.", "Actions de Contrôle MRV & PSE": "1er audit biométrique M+12 (DAP/Hauteur Chave et al.) des blocs An 1 ; Paiement Jalon 3 (40%) après validation Sentinel-1 RADD."},
    {"Phase": "Phase 3 : Vitesse de Croisière", "Période": "Année 3 (2028)", "Début": "2028-01-01", "Fin": "2028-12-31", "Objectif Surfaces": "20 000 ha cumulés", "Actions d'Implémentation": "Entretien des parcelles An 1–2 ; nouvelles plantations dans les villages périphériques ; consolidation apiculture & PFNL.", "Actions de Contrôle MRV & PSE": "Suivi continu NDVI (gain de biomasse) et Radar RADD ; audit indépendant à mi-parcours pour les bailleurs."},
    {"Phase": "Phase 4 : Achèvement de la Cible", "Période": "Année 4 (2029)", "Début": "2029-01-01", "Fin": "2029-12-31", "Objectif Surfaces": "25 000 ha (100%)", "Actions d'Implémentation": "Dernières plantations clôturant les 13 200 ha Nord et 11 800 ha Sud ; structuration logistique de la filière makala durable.", "Actions de Contrôle MRV & PSE": "Validation spatiale intégrale des 25 000 ha sans double comptage ; inventaire biométrique complet des parcelles permanentes (PSP)."},
    {"Phase": "Phase 5 : Autonomie & 1re Récolte", "Période": "Année 5+ (2030)", "Début": "2030-01-01", "Fin": "2030-12-31", "Objectif Surfaces": "Exploitation durable", "Actions d'Implémentation": "1re coupe rotative durable d'Acacia (blocs An 1) substituant le bois de forêt naturelle ; montée en production cacao/palmier (Sud).", "Actions de Contrôle MRV & PSE": "Transition des financements PSE vers des revenus autonomes durables ; maintien de la veille satellitaire Starlink/RADD."},
]

STARLINK_HUBS = [
    {"Station Relais": "Hub Nord — Base Isoko / Oshwe", "Terminal": "Starlink Standard (Solaire 48V)", "Position GPS": "-3.4350, 19.5050", "Statut": "En ligne", "Latence (ms)": 44, "Débit Montant (Mbps)": 22.5, "Dernière Sync (UTC)": "2026-12-17 09:42:18", "Paquets Transmis": 184},
    {"Station Relais": "Hub Sud — Base Yuki / Axe Kasai", "Terminal": "Starlink Standard (Solaire 48V)", "Position GPS": "-3.9520, 19.5150", "Statut": "En ligne", "Latence (ms)": 48, "Débit Montant (Mbps)": 19.8, "Dernière Sync (UTC)": "2026-12-17 10:15:04", "Paquets Transmis": 142},
    {"Station Relais": "Kit Mobile — Inventaire & Patrouilles", "Terminal": "Starlink Mini (LiFePO4)", "Position GPS": "-3.6400, 19.6100", "Statut": "Veille (Sync 18h)", "Latence (ms)": 52, "Débit Montant (Mbps)": 14.2, "Dernière Sync (UTC)": "2026-12-16 18:03:51", "Paquets Transmis": 67},
]


def make_sha256_short(payload_str):
    return hashlib.sha256(payload_str.encode("utf-8")).hexdigest()[:16].upper()


DEFAULT_STARLINK_LOGS = [
    {"Horodatage UTC": "2026-12-17 10:15:04", "Station Starlink": "Hub Sud — Base Yuki / Axe Kasai", "Type de Donnée": "Photo Android EXIF (demo_cacao_yuki.jpg)", "Opérateur": "Groupement Familial Yuki — Maman Marie K.", "Volume (Ko)": 2840, "Empreinte SHA-256": make_sha256_short("demo_cacao_yuki.jpg|-3.9500|19.5180|2026-12-17"), "Statut Traçabilité": "Scellé (Cloud MRV)"},
    {"Horodatage UTC": "2026-12-17 09:42:18", "Station Starlink": "Hub Nord — Base Isoko / Oshwe", "Type de Donnée": "Polygone Garmin inReach Mini 3 (Makala 45,2 ha)", "Opérateur": "ONG Forêt Verte Oshwe — Équipe Bindja", "Volume (Ko)": 48, "Empreinte SHA-256": make_sha256_short("Makala_Bindja|45.2|-3.4520|19.5620"), "Statut Traçabilité": "Scellé (0% chevauchement)"},
    {"Horodatage UTC": "2026-12-16 18:03:51", "Station Starlink": "Kit Mobile — Inventaire & Patrouilles", "Type de Donnée": "Relevé Biométrique PSP (ISO-BE-05 : DAP 6,2 cm)", "Opérateur": "ONG Forêt Verte Oshwe — Équipe Bindja", "Volume (Ko)": 112, "Empreinte SHA-256": make_sha256_short("ISO-BE-05|DAP6.2|H340|2026-12-16"), "Statut Traçabilité": "Scellé (Chave et al.)"},
    {"Horodatage UTC": "2026-12-15 16:28:10", "Station Starlink": "Hub Nord — Base Isoko / Oshwe", "Type de Donnée": "Document Gouvernance PDF (CLIP Batito-Sud §7.1)", "Opérateur": "Coordination Concession 5220", "Volume (Ko)": 1540, "Empreinte SHA-256": make_sha256_short("DOC-7.1-CLIP|Batito-Sud|2026-12-15"), "Statut Traçabilité": "Scellé (Coffre-Fort)"},
    {"Horodatage UTC": "2026-12-14 11:09:33", "Station Starlink": "Hub Sud — Base Yuki / Axe Kasai", "Type de Donnée": "Vérification Alerte Radar RADD-2026-119", "Opérateur": "Coopérative Yuki-Ngolo — P. Kabongo", "Volume (Ko)": 1920, "Empreinte SHA-256": make_sha256_short("RADD-2026-119|Yuki|2026-12-14"), "Statut Traçabilité": "Scellé (Action terrain)"},
]

GOVERNANCE_DATA = [
    {"Prérequis": "§7.1 Structuration communautaire", "Situation actuelle": "Concession couverte par 1 groupement : Batito-Sud (32 villages). CLIP déjà existant pour la conservation.", "Écart à combler": "Identifier les clans, familles, ONG (cible 2/3) et groupements familiaux (cible 1/3) souhaitant intégrer PAY4FOREST.", "Pièces justificatives": "Carte de St Moulin, cartes des implantations humaines KFBS, CLIP signé.", "Statut": "En cours (70%)"},
    {"Prérequis": "§7.3 Droits d’usage fonciers collectifs", "Situation actuelle": "2 niveaux : concession forestière de conservation + espaces coutumiers sous contrôle des chefs de terre.", "Écart à combler": "Cartographie participative et collecte des titres coutumiers papier pour chaque parcelle contractée.", "Pièces justificatives": "Contrat de concession forestière, titres coutumiers des participants.", "Statut": "En cours (45%)"},
    {"Prérequis": "§7.4 Plan d’affectation des terres", "Situation actuelle": "Stratification du sol disponible. Pression agricole sur brûlis au Sud (Kasai) et makala au Nord (Lukénie).", "Écart à combler": "Déployer bois-énergie au Nord, agroforesterie (palmier, cacao, manioc) et itinéraires durables au Sud.", "Pièces justificatives": "Shapefile de stratification du sol (211 283 ha SIG / 126 231 ha forêt).", "Statut": "Validé (85%)"},
]

GOVERNANCE_DOCS = [
    {"Référence": "DOC-7.1-CLIP", "Titre du Document": "Accord CLIP signé — Groupement Batito-Sud (Conservation 5220)", "Catégorie": "§7.1 Structuration communautaire", "Date": "2025-11-18", "Statut": "Archivé & Vérifié", "Contenu_Resume": "PROJET ISOKO MODELE - CONCESSION 5220\nDOCUMENT : Accord de Consentement Libre, Informe et Prealable (CLIP)\nTERRITOIRE : Oshwe | SECTEUR : Lukenie | GROUPEMENT : Batito-Sud (32 villages)\nOBJET : Validation communautaire des activites de conservation et PAY4FOREST.\nSTATUT : Signe par les chefs coutumiers et representants communautaires.\n[Document de demonstration pour audit investisseur]"},
    {"Référence": "DOC-7.3-FONCIER", "Titre du Document": "Modèle de Titre Coutumier & Contrat Individuel / Familial", "Catégorie": "§7.3 Droits d'usage fonciers", "Date": "2026-04-02", "Statut": "Modèle Validé", "Contenu_Resume": "PROJET ISOKO MODELE - CONCESSION 5220\nDOCUMENT : Attestation d'Usage Foncier Coutumier (Parcelle PAY4FOREST)\nCLAUSES : Reconnaissance des limites GPS Garmin inReach Mini 3 par le Chef de Terre,\nengagement sans double comptage, repartition PSE par jalons (30% / 30% / 40%).\n[Modele de demonstration pour audit investisseur]"},
    {"Référence": "DOC-7.3-PV-CARTO", "Titre du Document": "PV de Cartographie Participative — Limites Clans & Villages", "Catégorie": "§7.3 Droits d'usage fonciers", "Date": "2026-05-14", "Statut": "En cours de déploiement", "Contenu_Resume": "PROJET ISOKO MODELE - CONCESSION 5220\nDOCUMENT : Proces-Verbal de Cartographie Participative\nZONES : Axe Nord (Oshwe, Isoko, Bindja, Nongenzale) & Axe Sud (Yuki, Yuki-Kengendu)\nREFERENCE ADMINISTRATIVE : Carte de Saint Moulin + Implantation KFBS.\n[Document de demonstration pour audit investisseur]"},
]


# ==============================================================================
# LIENS EXTERNES & GEOJSON (INCLUANT LIMITES CONCESSION 5220)
# ==============================================================================
def gmaps_link(lat, lon):
    return f"https://www.google.com/maps?q={lat},{lon}" if (lat is not None and lon is not None) else ""


def sentinel_link(lat, lon, zoom=15):
    return f"https://browser.dataspace.copernicus.eu/?zoom={zoom}&lat={lat}&lng={lon}" if (lat is not None and lon is not None) else ""


def gfw_link(lat, lon, zoom=13):
    if lat is None or lon is None:
        return "https://www.globalforestwatch.org/map/"
    payload = json.dumps({"center": {"lat": round(lat, 5), "lng": round(lon, 5)}, "zoom": zoom})
    b64 = base64.b64encode(payload.encode("utf-8")).decode("utf-8")
    return f"https://www.globalforestwatch.org/map/?map={b64}"


def circle_to_geojson_coords(lat, lon, radius_m=450, num_pts=28):
    d_lat = radius_m / 111132.954
    d_lon = radius_m / (111320.0 * math.cos(math.radians(lat)))
    ring = [[round(lon + d_lon * math.cos(2.0 * math.pi * i / num_pts), 6), round(lat + d_lat * math.sin(2.0 * math.pi * i / num_pts), 6)] for i in range(num_pts)]
    ring.append(ring[0])
    return [ring]


def latlon_poly_to_geojson_coords(coords):
    ring = [[round(c[1], 6), round(c[0], 6)] for c in coords]
    if ring and ring[0] != ring[-1]:
        ring.append(ring[0])
    # Garante sentido anti-horário (RFC 7946) exigido pelo Global Forest Watch
    signed_area = sum(
        (ring[i + 1][0] - ring[i][0]) * (ring[i + 1][1] + ring[i][1])
        for i in range(len(ring) - 1)
    )
    if signed_area > 0:
        ring.reverse()
    return [ring]


def build_single_geojson(name, geometry_coords, properties=None):
    fc = {"type": "FeatureCollection", "features": [{"type": "Feature", "properties": properties or {"name": name}, "geometry": {"type": "Polygon", "coordinates": geometry_coords}}]}
    return json.dumps(fc, ensure_ascii=False, indent=2).encode("utf-8")

def build_single_kml(name, coords_latlon):
    ring = list(coords_latlon)
    if ring and ring[0] != ring[-1]:
        ring.append(ring[0])
    coord_str = " ".join(f"{round(c[1], 6)},{round(c[0], 6)},0" for c in ring)
    kml = f"""<?xml version="1.0" encoding="UTF-8"?>
<kml xmlns="http://www.opengis.net/kml/2.2">
  <Document>
    <Placemark>
      <name>{name}</name>
      <Polygon>
        <outerBoundaryIs>
          <LinearRing>
            <coordinates>{coord_str}</coordinates>
          </LinearRing>
        </outerBoundaryIs>
      </Polygon>
    </Placemark>
  </Document>
</kml>"""
    return kml.encode("utf-8")


def build_all_zones_geojson(inreach_records, radar_alerts, overlap_conflict):
    features = [
        {
            "type": "Feature",
            "properties": {"name": "Limite Officielle — Concession 5220 Isoko (211 283 ha)", "type": "Concession Forestière"},
            "geometry": {"type": "Polygon", "coordinates": latlon_poly_to_geojson_coords(CONCESSION_OUTLINE)},
        }
    ]
    for rec in inreach_records:
        if rec.get("Coords") and len(rec["Coords"]) >= 3:
            features.append({"type": "Feature", "properties": {"name": rec["Nom"], "type": rec["Activité"], "surface_ha": rec["Surface (ha)"]}, "geometry": {"type": "Polygon", "coordinates": latlon_poly_to_geojson_coords(rec["Coords"])}})
    for al in radar_alerts:
        features.append({"type": "Feature", "properties": {"name": f"ALERTE {al['ID Alerte']} - {al['Zone']}", "type": "Alerte Radar RADD"}, "geometry": {"type": "Polygon", "coordinates": circle_to_geojson_coords(al["Latitude"], al["Longitude"], radius_m=450)}})
    features.append({"type": "Feature", "properties": {"name": overlap_conflict["Nom"], "type": "Chevauchement Bloqué"}, "geometry": {"type": "Polygon", "coordinates": latlon_poly_to_geojson_coords(overlap_conflict["Coords"])}})
    return json.dumps({"type": "FeatureCollection", "features": features}, ensure_ascii=False, indent=2).encode("utf-8")


# ==============================================================================
# ALLOMÉTRIE CHAVE ET AL. (2014)
# ==============================================================================
def compute_chave_allometry(rho_g_cm3, dap_cm, height_m, trees_per_ha, survival_pct=100.0, root_ratio=0.24):
    if rho_g_cm3 <= 0 or dap_cm <= 0 or height_m <= 0 or trees_per_ha <= 0:
        return 0.0, 0.0, 0.0, 0.0
    agb_tree_kg = 0.0673 * ((rho_g_cm3 * (dap_cm ** 2) * height_m) ** 0.976)
    living_trees_ha = trees_per_ha * (survival_pct / 100.0)
    agb_ha_t = (agb_tree_kg * living_trees_ha) / 1000.0
    bgb_ha_t = agb_ha_t * root_ratio
    tco2e_ha = (agb_ha_t + bgb_ha_t) * 0.47 * (44.0 / 12.0)
    return round(agb_tree_kg, 2), round(agb_ha_t, 2), round(bgb_ha_t, 2), round(tco2e_ha, 2)


def enrich_biometric_df(df_bio):
    df = df_bio.copy()
    agb_t_l, agb_h_l, bgb_h_l, co2_h_l = [], [], [], []
    for _, row in df.iterrows():
        agb_t, agb_h, bgb_h, co2_h = compute_chave_allometry(
            float(row["Densité bois ρ (g/cm³)"]), float(row["DAP M+12 (cm)"]),
            float(row["Hauteur M+12 (cm)"]) / 100.0, float(row["Arbres plantés/ha"]), float(row["Taux survie (%)"])
        )
        agb_t_l.append(agb_t); agb_h_l.append(agb_h); bgb_h_l.append(bgb_h); co2_h_l.append(co2_h)
    df["AGB/arbre (kg)"] = agb_t_l
    df["AGB (t/ha)"] = agb_h_l
    df["BGB Racines (t/ha)"] = bgb_h_l
    df["Stock Mesuré (tCO2e/ha)"] = co2_h_l
    return df


# ==============================================================================
# GÉNÉRATEUR D'IMAGES DE DÉMONSTRATION
# ==============================================================================
@st.cache_data
def generate_demo_photo_bytes(title, subtitle, gps_text, date_text, theme="nursery"):
    w, h = 640, 400
    img = Image.new("RGB", (w, h), color=(30, 60, 40))
    draw = ImageDraw.Draw(img)
    palettes = {
        "nursery": ((135, 195, 235), (92, 64, 51), (46, 125, 50)),
        "agro": ((145, 205, 230), (105, 82, 48), (27, 94, 32)),
        "agri": ((160, 210, 240), (130, 95, 55), (156, 204, 101)),
        "rna": ((130, 185, 220), (65, 95, 50), (56, 142, 60)),
    }
    sky, ground, accent = palettes.get(theme, palettes["rna"])
    draw.rectangle([0, 0, w, 175], fill=sky)
    draw.rectangle([0, 175, w, h], fill=ground)
    for x in range(-10, w + 20, 36):
        draw.ellipse([x, 120, x + 55, 195], fill=(24, 78, 38))
        draw.ellipse([x + 15, 135, x + 65, 200], fill=(35, 100, 48))
    if theme == "nursery":
        for row in range(4):
            y = 210 + row * 34
            draw.rectangle([30, y + 12, w - 30, y + 26], fill=(55, 42, 34))
            for col in range(14):
                x = 45 + col * 40
                draw.ellipse([x, y - 6, x + 22, y + 16], fill=accent)
    elif theme == "agro":
        for x in [90, 240, 400, 540]:
            draw.rectangle([x, 170, x + 14, 290], fill=(78, 52, 46))
            draw.ellipse([x - 42, 115, x + 56, 205], fill=accent)
        for x in range(60, w - 40, 75):
            draw.ellipse([x, 265, x + 36, 305], fill=(104, 159, 56))
    elif theme == "agri":
        for i in range(6):
            y = 195 + i * 26
            draw.line([(20, y), (w - 20, y)], fill=accent, width=10)
    else:
        for x in range(40, w - 30, 55):
            y = 220 + (x % 3) * 28
            draw.rectangle([x + 8, y + 10, x + 12, y + 40], fill=(93, 64, 55))
            draw.ellipse([x - 10, y - 10, x + 30, y + 24], fill=accent)
    draw.rectangle([0, 0, w, 44], fill=(15, 76, 129))
    draw.text((16, 14), f"PROJET ISOKO MODELE  |  {title}", fill=(255, 255, 255))
    draw.rectangle([0, h - 68, w, h], fill=(18, 22, 26))
    draw.text((16, h - 56), f"{subtitle}", fill=(200, 230, 201))
    draw.text((16, h - 32), f"GPS EXIF: {gps_text}   |   Date: {date_text}   |   [IMAGE DEMO]", fill=(255, 213, 79))
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=88)
    return buf.getvalue()


def bytes_to_b64(img_bytes):
    return base64.b64encode(img_bytes).decode("utf-8")


# ==============================================================================
# CONTRÔLE ANTI-CHEVAUCHEMENT (SHAPELY)
# ==============================================================================
def check_polygon_overlap(new_coords, existing_records):
    if not new_coords or len(new_coords) < 3:
        return False, None, 0.0
    try:
        new_poly = ShapelyPolygon([(c[1], c[0]) for c in new_coords])
        if not new_poly.is_valid:
            new_poly = new_poly.buffer(0)
        if new_poly.area == 0:
            return False, None, 0.0
        for rec in existing_records:
            ex_coords = rec.get("Coords", [])
            if ex_coords and len(ex_coords) >= 3:
                ex_poly = ShapelyPolygon([(c[1], c[0]) for c in ex_coords])
                if not ex_poly.is_valid:
                    ex_poly = ex_poly.buffer(0)
                if new_poly.intersects(ex_poly):
                    overlap_pct = round((new_poly.intersection(ex_poly).area / new_poly.area) * 100.0, 2)
                    if overlap_pct > 0.01:
                        return True, rec["Nom"], overlap_pct
    except Exception:
        return False, None, 0.0
    return False, None, 0.0


# ==============================================================================
# INITIALISATION DE LA SESSION
# ==============================================================================
def init_session():
    if st.session_state.get("data_version") != DATA_VERSION:
        st.session_state.data_version = DATA_VERSION
        st.session_state.current_page = "dashboard_pse"
        st.session_state.map_center = [-3.68, 19.58]
        st.session_state.map_zoom = 9
        st.session_state.map_focus_label = "Vue globale — Concession 5220 - Isoko"
        st.session_state.activities_df = pd.DataFrame(DEFAULT_ACTIVITIES)
        st.session_state.inreach_records = list(DEMO_INREACH_POINTS)
        st.session_state.biometric_df = pd.DataFrame(DEFAULT_BIOMETRIC_TRACKING)
        st.session_state.teams_df = pd.DataFrame(DEFAULT_TEAMS_DATA)
        st.session_state.gov_docs = list(GOVERNANCE_DOCS)
        st.session_state.starlink_logs = list(DEFAULT_STARLINK_LOGS)
        st.session_state.chats = {
            "Équipe Implémentation Nord (Garmin Mini 3 #01)": [
                {"sender": "Terrain", "time": "08:15", "msg": "Relevé périmétrique Pépinière Isoko terminé. Batterie Mini 3 à 92%."}
            ],
            "Équipe Audit MRV Sud (Garmin Mini 3 #02)": [
                {"sender": "Terrain", "time": "09:40", "msg": "Mesures DAP/Hauteur (Tier 3) finalisées sur la placette ISO-AGF-02."}
            ],
            "Direction Technique KFBS (Kinshasa / Oshwe)": [
                {"sender": "Base", "time": "10:05", "msg": "Relais Starlink actif. En attente des tracés GPX pour validation Shapely."}
            ],
        }
        st.session_state.photo_records = [
            {"Fichier": "demo_pepiniere_oshwe.jpg", "Activité": "Pépinière communautaire (Bois-énergie / Agroforesterie)", "Opérateur": "ONG Forêt Verte Oshwe — Jean-Paul M.", "Espèce": "Acacia auriculiformis (H: 38 cm à M+3)", "Latitude": -3.4335, "Longitude": 19.5080, "Date EXIF": "2026-07-05 08:55:14", "Appareil": "Samsung Galaxy XCover6 Pro (Démo)", "Statut": "Preuve Géolocalisée Validée", "Commentaire": "Pépinière communautaire (terre ferme) : 120 000 plants prêts.", "Lien Carte": gmaps_link(-3.4335, 19.5080), "ImageBytes": generate_demo_photo_bytes("PEPINIERE OSHWE / ISOKO (NORD)", "Operateur: Jean-Paul M. | Acacia (38 cm)", "-3.4335, 19.5080", "2026-07-05 08:55", "nursery")},
            {"Fichier": "demo_cacao_yuki.jpg", "Activité": "Agroforesterie", "Opérateur": "Groupement Familial Yuki — Maman Marie K.", "Espèce": "Theobroma cacao (H: 110 cm à M+6)", "Latitude": -3.9500, "Longitude": 19.5180, "Date EXIF": "2026-11-10 14:15:33", "Appareil": "Android Rugged Field (Démo)", "Statut": "Preuve Géolocalisée Validée", "Commentaire": "Parcelle agroforestière manioc-cacao sous ombrage (Sud).", "Lien Carte": gmaps_link(-3.9500, 19.5180), "ImageBytes": generate_demo_photo_bytes("AGROFORESTERIE YUKI (SUD)", "Operateur: Maman Marie K. | Cacao (110 cm)", "-3.9500, 19.5180", "2026-11-10 14:15", "agro")},
            {"Fichier": "demo_agri_durable_yuki.jpg", "Activité": "Agriculture libre de déforestation", "Opérateur": "Coopérative Yuki-Ngolo — P. Kabongo", "Espèce": "Manioc + Leucaena (H: 150 cm à M+6)", "Latitude": -3.9260, "Longitude": 19.4780, "Date EXIF": "2026-12-01 10:22:08", "Appareil": "Samsung Galaxy A55 (Démo)", "Statut": "Preuve Géolocalisée Validée", "Commentaire": "Culture stabilisée sans brûlis sur plateau (Est Yuki).", "Lien Carte": gmaps_link(-3.9260, 19.4780), "ImageBytes": generate_demo_photo_bytes("AGRICULTURE SANS BRULIS (SUD)", "Operateur: P. Kabongo | Manioc + Haies vives", "-3.9260, 19.4780", "2026-12-01 10:22", "agri")},
            {"Fichier": "demo_rna_yuki_kengendu.jpg", "Activité": "Régénération naturelle assistée", "Opérateur": "ONG Développement Durable Mai-Ndombe", "Espèce": "Millettia laurentii / Wenge (H: 88 cm à M+3)", "Latitude": -3.8880, "Longitude": 19.5230, "Date EXIF": "2026-11-08 15:40:19", "Appareil": "Xiaomi Redmi Note 13 (Démo)", "Statut": "Preuve Géolocalisée Validée", "Commentaire": "Suivi de la repousse forestière naturelle à Yuki-Kengendu.", "Lien Carte": gmaps_link(-3.8880, 19.5230), "ImageBytes": generate_demo_photo_bytes("REGENERATION NATURELLE (RNA)", "Operateur: ONG Mai-Ndombe | Wenge (88 cm)", "-3.8880, 19.5230", "2026-11-08 15:40", "rna")},
        ]


init_session()


# ==============================================================================
# UTILITAIRES EXIF, INREACH, SURFACE & EXCEL (POLICE 12, COLONNES COMPACTES)
# ==============================================================================
def _convert_to_degrees(value):
    return float(value[0]) + (float(value[1]) / 60.0) + (float(value[2]) / 3600.0)


def extract_exif_gps(image_file):
    try:
        img = Image.open(image_file)
        exif_raw = img._getexif()
        if not exif_raw:
            return None, None, "Inconnu", "Inconnu"
        exif = {ExifTags.TAGS.get(k, k): v for k, v in exif_raw.items()}
        date_taken = str(exif.get("DateTimeOriginal", exif.get("DateTime", "Non renseignée")))
        device = f"{exif.get('Make', '')} {exif.get('Model', '')}".strip() or "Android / Inconnu"
        gps_info = exif.get("GPSInfo")
        if not gps_info:
            return None, None, date_taken, device
        gps_tags = {ExifTags.GPSTAGS.get(k, k): v for k, v in gps_info.items()}
        if "GPSLatitude" in gps_tags and "GPSLongitude" in gps_tags:
            lat = _convert_to_degrees(gps_tags["GPSLatitude"])
            if gps_tags.get("GPSLatitudeRef", "N") == "S":
                lat = -lat
            lon = _convert_to_degrees(gps_tags["GPSLongitude"])
            if gps_tags.get("GPSLongitudeRef", "E") == "W":
                lon = -lon
            return round(lat, 6), round(lon, 6), date_taken, device
        return None, None, date_taken, device
    except Exception:
        return None, None, "Erreur lecture EXIF", "Inconnu"


def is_inside_concession(lat, lon):
    return (lat is not None and lon is not None and BOUNDS["lat_min"] <= lat <= BOUNDS["lat_max"] and BOUNDS["lon_min"] <= lon <= BOUNDS["lon_max"])


def polygon_area_ha(coords):
    if len(coords) < 3:
        return 0.0
    lat0 = sum(c[0] for c in coords) / len(coords)
    pts = [(c[1] * 111320.0 * math.cos(math.radians(lat0)), c[0] * 111132.954) for c in coords]
    area_m2 = sum(pts[i][0] * pts[(i + 1) % len(pts)][1] - pts[(i + 1) % len(pts)][0] * pts[i][1] for i in range(len(pts)))
    return round(abs(area_m2) / 2.0 / 10000.0, 2)


def parse_inreach_file(uploaded_file):
    name = uploaded_file.name.lower()
    coords = []
    if name.endswith(".gpx"):
        tree = ET.parse(uploaded_file)
        for elem in tree.getroot().iter():
            if elem.tag.split("}")[-1] in ("trkpt", "wpt", "rtept"):
                coords.append([float(elem.attrib["lat"]), float(elem.attrib["lon"])])
    elif name.endswith(".kml"):
        tree = ET.parse(uploaded_file)
        for elem in tree.getroot().iter():
            if elem.tag.split("}")[-1] == "coordinates" and elem.text:
                for token in elem.text.strip().split():
                    parts = token.split(",")
                    if len(parts) >= 2:
                        coords.append([float(parts[1]), float(parts[0])])
    elif name.endswith(".csv"):
        df = pd.read_csv(uploaded_file)
        lat_col = next((c for c in df.columns if "lat" in c.lower()), None)
        lon_col = next((c for c in df.columns if "lon" in c.lower()), None)
        if lat_col and lon_col:
            for _, row in df[[lat_col, lon_col]].dropna().iterrows():
                coords.append([float(row[lat_col]), float(row[lon_col])])
    return coords


def style_worksheet(ws, title_text, title_note=None, header_color="0F4C81", add_totals=False, numeric_cols=None, header_notes=None, link_cols=None):
    ws.insert_rows(1, 2)
    max_col = ws.max_column
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    title_cell = ws.cell(row=1, column=1, value=title_text)
    title_cell.font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    title_cell.fill = PatternFill(start_color="0F4C81", end_color="0F4C81", fill_type="solid")
    title_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if title_note:
        t_comment = Comment(title_note, "Projet Isoko Modèle")
        t_comment.width, t_comment.height = 420, 120
        title_cell.comment = t_comment
    ws.row_dimensions[1].height = 38
    ws.row_dimensions[2].height = 8

    header_fill = PatternFill(start_color=header_color, end_color=header_color, fill_type="solid")
    zebra_fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
    total_fill = PatternFill(start_color="E3F2FD", end_color="E3F2FD", fill_type="solid")
    thin_side = Side(style="thin", color="CFD8DC")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    header_row = 3
    ws.row_dimensions[header_row].height = 42
    link_col_map = {}

    for col in range(1, max_col + 1):
        cell = ws.cell(row=header_row, column=col)
        h_text = str(cell.value or "")
        cell.font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
        if link_cols and h_text in link_cols:
            link_col_map[col] = link_cols[h_text]
        if header_notes:
            for key_prefix, note_text in header_notes.items():
                if h_text.startswith(key_prefix):
                    comment = Comment(note_text, "Projet Isoko Modèle")
                    comment.width, comment.height = 360, 125
                    cell.comment = comment
                    break

    data_end_row = ws.max_row
    for row in range(header_row + 1, data_end_row + 1):
        max_lines = 1
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)
            cell.font = Font(name="Calibri", size=12, color="1F2937")
            cell.border = border
            if row % 2 == 0:
                cell.fill = zebra_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            if col in link_col_map and cell.value and str(cell.value).startswith("http"):
                url = str(cell.value)
                cell.value = link_col_map[col]
                cell.hyperlink = url
                cell.font = Font(name="Calibri", size=12, color="0563C1", underline="single")
            elif isinstance(cell.value, (int, float)):
                header_val = str(ws.cell(row=header_row, column=col).value or "")
                if "USD" in header_val or "$" in header_val:
                    cell.number_format = '#,##0 "USD"'
                elif "%" in header_val and "Part" not in header_val and "Survie" not in header_val and "survie" not in header_val:
                    cell.number_format = "0.0%"
                elif any(k in header_val for k in ("Facteur", "Surface (ha)", "NDVI", "ρ", "DAP", "AGB", "BGB", "Stock Mesuré")):
                    cell.number_format = "#,##0.00"
                elif "Latitude" in header_val or "Longitude" in header_val:
                    cell.number_format = "0.0000"
                else:
                    cell.number_format = "#,##0"
            else:
                text_len = len(str(cell.value or ""))
                if text_len > 22:
                    max_lines = max(max_lines, math.ceil(text_len / 22))
        ws.row_dimensions[row].height = max(30, min(max_lines * 18 + 12, 115))

    if add_totals and numeric_cols:
        tot_row = data_end_row + 1
        ws.row_dimensions[tot_row].height = 32
        tot_lbl = ws.cell(row=tot_row, column=1, value="TOTAL")
        tot_lbl.font = Font(name="Calibri", size=12, bold=True)
        tot_lbl.alignment = Alignment(horizontal="center", vertical="center")
        for col in range(1, max_col + 1):
            c = ws.cell(row=tot_row, column=col)
            c.fill = total_fill
            c.border = border
            c.alignment = Alignment(horizontal="center", vertical="center")
            if col in numeric_cols:
                col_letter = get_column_letter(col)
                c.value = f"=SUM({col_letter}{header_row+1}:{col_letter}{data_end_row})"
                c.font = Font(name="Calibri", size=12, bold=True)
                header_val = str(ws.cell(row=header_row, column=col).value or "")
                c.number_format = '#,##0 "USD"' if ("$" in header_val or "USD" in header_val) else "#,##0"

    for col in range(1, max_col + 1):
        col_letter = get_column_letter(col)
        max_len = max((len(str(ws.cell(row=r, column=col).value or "")) for r in range(header_row, ws.max_row + 1) if not str(ws.cell(row=r, column=col).value or "").startswith("=")), default=12)
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 13), 26)
    ws.freeze_panes = f"A{header_row + 1}"


def build_activities_excel(df_act, taux_realisation, horizon_ans, allocation_pse, part_ong, buffer_pct):
    output = io.BytesIO()
    df_s = pd.DataFrame({
        "ID": df_act["ID"],
        "Activité PAY4FOREST": df_act["Activité PAY4FOREST"],
        "Zone Géographique": df_act["Zone"],
        "Villages Ciblés": df_act["Villages"],
        "Date Lancement (T0)": df_act["Date début"],
        "Surface Cible Totale (ha)": df_act["Superficie cible (ha)"],
        "Surface Validée Terrain (ha)": df_act["Superficie validée (ha)"],
        "Avancement Terrain (%)": [(v / c) if c > 0 else 0.0 for v, c in zip(df_act["Superficie validée (ha)"], df_act["Superficie cible (ha)"])],
        f"Surface Simulée ({taux_realisation}%) (ha)": df_act["Superficie cible (ha)"] * (taux_realisation / 100.0),
        "Facteur Carbone (tCO2e/ha/an)": df_act["Facteur CO2 (tCO2e/ha/an)"],
    })
    df_s[f"CO2 Net Annuel (-{buffer_pct}% buffer)"] = df_s[f"Surface Simulée ({taux_realisation}%) (ha)"] * df_act["Facteur CO2 (tCO2e/ha/an)"] * (1 - buffer_pct / 100.0)
    df_s[f"CO2 Net Cumulé {horizon_ans} ans (tCO2e)"] = df_s[f"CO2 Net Annuel (-{buffer_pct}% buffer)"] * horizon_ans
    df_s[f"Rémunération PSE Totale ({allocation_pse} USD/ha)"] = df_s[f"Surface Simulée ({taux_realisation}%) (ha)"] * allocation_pse
    df_s[f"Part ONG ({part_ong}%) (USD)"] = df_s[f"Rémunération PSE Totale ({allocation_pse} USD/ha)"] * (part_ong / 100.0)
    df_s[f"Part Familles ({100 - part_ong}%) (USD)"] = df_s[f"Rémunération PSE Totale ({allocation_pse} USD/ha)"] * ((100 - part_ong) / 100.0)
    df_s["Arbres & Plants Estimés"] = (df_s[f"Surface Simulée ({taux_realisation}%) (ha)"] * df_act["Arbres/ha"]).astype(int)

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_s.to_excel(writer, sheet_name="Synthese_Activites_PSE", index=False)
        style_worksheet(writer.sheets["Synthese_Activites_PSE"], f"PROJET ISOKO MODÈLE (5220) — SYNTHÈSE ACTIVITÉS & PSE ({allocation_pse} USD/ha)", header_color="0F4C81", add_totals=True, numeric_cols=[6, 7, 9, 11, 12, 13, 14, 15, 16])
    output.seek(0)
    return output


def build_excel_export(df_act, inreach_list, photo_list, bio_df, starlink_logs, teams_df, horizon_ans, allocation_pse, part_ong, buffer_pct):
    output = io.BytesIO()
    df_export = df_act.copy()
    df_export["CO2 net annuel (tCO2e/an)"] = df_export["Superficie cible (ha)"] * df_export["Facteur CO2 (tCO2e/ha/an)"] * (1 - buffer_pct / 100.0)
    df_export[f"CO2 net cumulé {horizon_ans} ans (tCO2e)"] = df_export["CO2 net annuel (tCO2e/an)"] * horizon_ans
    df_export[f"Rémunération PSE Totale ({allocation_pse} USD/ha)"] = df_export["Superficie cible (ha)"] * allocation_pse
    df_export[f"Part ONG ({part_ong}%) (USD)"] = df_export[f"Rémunération PSE Totale ({allocation_pse} USD/ha)"] * (part_ong / 100.0)
    df_export[f"Part Familles ({100 - part_ong}%) (USD)"] = df_export[f"Rémunération PSE Totale ({allocation_pse} USD/ha)"] * ((100 - part_ong) / 100.0)

    df_bio_enriched = enrich_biometric_df(bio_df)
    df_inreach = pd.DataFrame([{k: v for k, v in r.items() if k != "Coords"} for r in inreach_list])
    df_inreach["Lien Google Maps"] = [gmaps_link(r.get("Latitude"), r.get("Longitude")) for r in inreach_list]
    df_inreach["Lien Sentinel (Copernicus)"] = [sentinel_link(r.get("Latitude"), r.get("Longitude")) for r in inreach_list]
    df_photos = pd.DataFrame([{k: v for k, v in p.items() if k != "ImageBytes"} for p in photo_list])
    df_timeline = pd.DataFrame(TIMELINE_PHASES).drop(columns=["Début", "Fin"])

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_export.to_excel(writer, sheet_name="Activites_PAY4FOREST", index=False)
        df_bio_enriched.to_excel(writer, sheet_name="Suivi_Croissance_Terrain", index=False)
        df_inreach.to_excel(writer, sheet_name="Preuves_Garmin_inReach", index=False)
        df_photos.to_excel(writer, sheet_name="Preuves_Photos_EXIF", index=False)
        pd.DataFrame(starlink_logs).to_excel(writer, sheet_name="Journal_Starlink_Tracabilite", index=False)
        teams_df.to_excel(writer, sheet_name="Equipes_Effectifs", index=False)
        df_timeline.to_excel(writer, sheet_name="Calendrier_5_Ans", index=False)
        pd.DataFrame(MAKALA_TRANSITION_AGR).to_excel(writer, sheet_name="Transition_Makala_AGR", index=False)
        pd.DataFrame(GOVERNANCE_DATA).to_excel(writer, sheet_name="Gouvernance_Prerequis", index=False)

        style_worksheet(writer.sheets["Activites_PAY4FOREST"], f"PROJET ISOKO MODÈLE (5220) — SYNTHÈSE PAY4FOREST & PSE ({allocation_pse} USD/ha)", add_totals=True, numeric_cols=[6, 7, 10, 11, 12, 13, 14])
        style_worksheet(writer.sheets["Suivi_Croissance_Terrain"], "SUIVI BIOMÉTRIQUE & ALLOMÉTRIE (CHAVE ET AL., 2014)")
        style_worksheet(writer.sheets["Preuves_Garmin_inReach"], "PARCELLES GARMIN INREACH MINI 3 (0% CHEVAUCHEMENT SHAPELY)", add_totals=True, numeric_cols=[7], link_cols={"Lien Google Maps": "📍 Google Maps", "Lien Sentinel (Copernicus)": "🛰️ Copernicus Sentinel"})
        style_worksheet(writer.sheets["Preuves_Photos_EXIF"], "JOURNAL DES PREUVES PHOTOGRAPHIQUES ANDROID (EXIF GPS)", link_cols={"Lien Carte": "📍 Google Maps"})
        style_worksheet(writer.sheets["Journal_Starlink_Tracabilite"], "JOURNAL DES TRANSMISSIONS STARLINK (EMPREINTES SHA-256)")
        style_worksheet(writer.sheets["Equipes_Effectifs"], "ORGANIGRAMME & EFFECTIFS (SÉGRÉGATION IMPLÉMENTATION / MRV)", add_totals=True, numeric_cols=[3])
        style_worksheet(writer.sheets["Calendrier_5_Ans"], "CHRONOGRAMME OPÉRATIONNEL & CONTRÔLE MRV (5 ANS)")
        style_worksheet(writer.sheets["Transition_Makala_AGR"], "PLAN DE TRANSITION MAKALA & AGR (ANNÉES 1 À 5)")
        style_worksheet(writer.sheets["Gouvernance_Prerequis"], "MATRICE DE GOUVERNANCE & PRÉREQUIS (§7.1 – §7.4)")
    output.seek(0)
    return output


# ==============================================================================
# BARRE LATÉRALE — 6 MENUS CONSOLIDÉS
# ==============================================================================
MENU_ITEMS = [
    ("dashboard_pse", "1. 📊 Tableau de Bord & PSE", "Vue bailleur consolidée : 25 000 ha, rémunération directe PSE (ONG + familles), impact tCO₂e et simulateur dynamique par jalons (J0, M+6, M+12)."),
    ("map", "2. 🗺️ SIG, Satellite & Radar", "Triangulation terrain/satellite : carte Concession 5220, 4 alertes Radar Sentinel-1 RADD, exemple de chevauchement bloqué (Shapely) et exports GeoJSON pour Copernicus/GFW."),
    ("ops_mrv", "3. 🌱 Opérations, Biométrie & Équipes", "Planification 25 000 ha, calculatrice allométrique Chave et al. (Tier 3), transition Makala (AGR), organigramme (48 permanents) et chronogramme 5 ans."),
    ("field", "4. 📸 Collecte Terrain (inReach & EXIF)", "Import de tracés Garmin inReach Mini 3 avec contrôle anti-chevauchement Shapely et upload/galerie de photos Android EXIF."),
    ("starlink_comms", "5. 📡 Starlink & Communications", "Stations relais Starlink solaires, registre cryptographique SHA-256 et hub de messagerie bidirectionnelle Garmin inReach Mini 3."),
    ("governance", "6. 📑 Gouvernance & Exports", "Matrice §7.1–§7.4, coffre-fort documentaire (CLIP, titres coutumiers) et exports Excel formatés (9 onglets + Synthèse)."),
]

with st.sidebar:
    st.title("🌳 Projet Isoko Modèle")
    st.caption("Concession 5220 • Mai-Ndombe (RDC) | KFBS")
    st.markdown("---")

    for key, label, tooltip in MENU_ITEMS:
        btn_type = "primary" if st.session_state.current_page == key else "secondary"
        if st.button(label, key=f"nav_{key}", use_container_width=True, type=btn_type, help=tooltip):
            st.session_state.current_page = key
            st.rerun()

    st.markdown("---")
    st.subheader("⚙️ Paramètres PSE & Climat", help="Ajustez ces paramètres pour recalculer dynamiquement les surfaces, les tonnes de CO₂e et les enveloppes PSE sur toute la plateforme.")
    taux_realisation = st.slider("Taux de réalisation (%)", 10, 100, 100, step=5, help="Pourcentage d'atteinte de la cible des 25 000 ha. Formule : Surface Simulée = Surface Cible × (Taux / 100).")
    allocation_pse = st.slider("Allocation PSE (USD / ha)", 50, 500, 150, step=10, help="Rémunération directe versée aux communautés (ONG + familles) par hectare vérifié. Formule : PSE = Surface × Allocation.")
    part_ong = st.slider("Part ONG (%)", 0, 100, 67, help="Ventilation cible : 2/3 ONG locales, 1/3 groupements familiaux. Part Familles = 100% − Part ONG.")
    st.caption(f"ONG : **{part_ong}%** | Familles : **{100 - part_ong}%**")
    buffer_pct = st.slider("Buffer Risque Climatique (%)", 10, 30, 20, step=5, help="Réserve de sécurité standard (15–20%) appliquée aux volumes physiques tCO₂e. Formule : CO₂ Net = CO₂ Brut × (1 − Buffer/100).")
    horizon_ans = st.slider("Horizon climatique (ans)", 1, 20, 10, help="Durée de suivi des tonnes de CO₂e séquestrées ou évitées. Formule : Cumul = CO₂ Net Annuel × Horizon.")

    st.markdown("---")
    if st.button("🔄 Réinitialiser la démo", use_container_width=True):
        st.session_state.clear()
        st.rerun()

page = st.session_state.current_page

# ==============================================================================
# CALCULS GLOBAUX
# ==============================================================================
df_act = st.session_state.activities_df.copy()
df_act["Surface simulée (ha)"] = df_act["Superficie cible (ha)"] * (taux_realisation / 100.0)
df_act["CO2 brut annuel (tCO2e/an)"] = df_act["Surface simulée (ha)"] * df_act["Facteur CO2 (tCO2e/ha/an)"]
df_act["CO2 net annuel (tCO2e/an)"] = df_act["CO2 brut annuel (tCO2e/an)"] * (1 - buffer_pct / 100.0)
df_act["CO2 net cumulé (tCO2e)"] = df_act["CO2 net annuel (tCO2e/an)"] * horizon_ans
df_act["Rémunération PSE (USD)"] = df_act["Surface simulée (ha)"] * allocation_pse
df_act["Arbres estimés"] = (df_act["Surface simulée (ha)"] * df_act["Arbres/ha"]).astype(int)

total_simule = df_act["Surface simulée (ha)"].sum()
total_valide = df_act["Superficie validée (ha)"].sum()
total_co2_brut_cumul = df_act["CO2 brut annuel (tCO2e/an)"].sum() * horizon_ans
total_co2_net_an = df_act["CO2 net annuel (tCO2e/an)"].sum()
total_co2_net_cumul = df_act["CO2 net cumulé (tCO2e)"].sum()
total_buffer_cumul = total_co2_brut_cumul - total_co2_net_cumul
total_arbres = df_act["Arbres estimés"].sum()

pse_total_simule = total_simule * allocation_pse
pse_total_valide = total_valide * allocation_pse
pse_ong_simule = pse_total_simule * (part_ong / 100.0)
pse_fam_simule = pse_total_simule * ((100 - part_ong) / 100.0)
cout_par_tco2 = (pse_total_simule / total_co2_net_cumul) if total_co2_net_cumul > 0 else 0.0


# ==============================================================================
# MENU 1 : TABLEAU DE BORD & SIMULATEUR PSE PAR JALONS
# ==============================================================================
if page == "dashboard_pse":
    st.title(
        "Tableau de Bord Bailleur & Paiements PSE",
        help="Système MRV Audit-Ready (Tier 3) orienté Paiements pour Services Environnementaux (PSE) sur la Concession 5220 - Isoko : financement direct aux communautés locales conditionné aux preuves terrain transmises via Starlink et vérifiées par Sentinel-1/2.",
    )

    tab_dash, tab_pse = st.tabs(["📊 Synthèse Bailleur & Climat", "💶 Paiements PSE par Jalons"])

    with tab_dash:
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Superficie Simulée", f"{total_simule:,.0f} ha".replace(",", " "), f"{total_valide:,.0f} ha validés".replace(",", " "), help="Formule : ∑(Surface Cible × Taux de réalisation %). Contrôle anti-chevauchement Shapely (0% double comptage).")
        c2.metric("Rémunération PSE", f"{pse_total_simule:,.0f} USD".replace(",", " "), f"{pse_total_valide:,.0f} USD engagés".replace(",", " "), help="Formule : Surface Simulée (ha) × Allocation PSE (USD/ha). Enveloppe directe versée aux ONG et familles.")
        c3.metric(f"Impact Climat ({horizon_ans} ans)", f"{total_co2_net_cumul:,.0f} tCO₂e".replace(",", " "), f"-{buffer_pct}% buffer".replace(",", " "), help="Formule : ∑(Surface × Facteur CO₂) × (1 − Buffer%) × Horizon (ans).")
        c4.metric("Coût-Efficacité PSE", f"{cout_par_tco2:.2f} USD/t", f"Base : {allocation_pse} USD/ha", help="Formule : Rémunération PSE Totale (USD) / Impact Climatique Net Cumulé (tCO₂e).")

        p1, p2, p3 = st.columns(3)
        p1.metric(f"Part ONG Locales ({part_ong}%)", f"{pse_ong_simule:,.0f} USD".replace(",", " "), f"{pse_total_valide * (part_ong / 100.0):,.0f} USD validés".replace(",", " "), help="Formule : Rémunération PSE Totale × (Part ONG % / 100).")
        p2.metric(f"Part Familles ({100 - part_ong}%)", f"{pse_fam_simule:,.0f} USD".replace(",", " "), f"{pse_total_valide * ((100 - part_ong) / 100.0):,.0f} USD validés".replace(",", " "), help="Formule : Rémunération PSE Totale × ((100 − Part ONG %) / 100).")
        p3.metric("Arbres & Plants Mobilisés", f"{total_arbres:,.0f}".replace(",", " "), "Survie moy. : 91,5%", help="Formule : ∑(Surface Simulée (ha) × Densité cible d'arbres/ha).")

        col_g1, col_g2 = st.columns(2)
        with col_g1:
            df_zone = df_act[df_act["Surface simulée (ha)"] > 0].groupby(["Zone", "Activité PAY4FOREST"], as_index=False)["Rémunération PSE (USD)"].sum()
            fig_zone = px.bar(df_zone, x="Zone", y="Rémunération PSE (USD)", color="Activité PAY4FOREST", barmode="stack", text_auto=".2s", title="Rémunération PSE par Zone & Activité (USD)", color_discrete_sequence=px.colors.qualitative.Safe)
            fig_zone.update_layout(height=360, legend_title_text="")
            st.plotly_chart(fig_zone, use_container_width=True)

        with col_g2:
            annees = list(range(1, horizon_ans + 1))
            fig_co2 = go.Figure()
            fig_co2.add_trace(go.Scatter(x=annees, y=[(total_co2_brut_cumul / horizon_ans) * a for a in annees], mode="lines", name="CO₂ Brut", line=dict(color="#90A4AE", width=2, dash="dash")))
            fig_co2.add_trace(go.Scatter(x=annees, y=[total_co2_net_an * a for a in annees], mode="lines+markers", fill="tozeroy", name=f"CO₂ Net (-{buffer_pct}%)", line=dict(color="#0F4C81", width=3)))
            fig_co2.update_layout(title=f"Impact Climatique Cumulé ({horizon_ans} ans)", xaxis_title="Année", yaxis_title="tCO₂e", height=360, legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))
            st.plotly_chart(fig_co2, use_container_width=True)

        with st.expander("📋 Fiche Synthétique — Concession 5220 - Isoko"):
            info_cols = st.columns(3)
            for idx, (k, v) in enumerate(CONCESSION_INFO.items()):
                info_cols[idx % 3].markdown(f"**{k} :** {v}")

    with tab_pse:
        st.subheader(
            "Simulateur de Décaissement Conditionnel par Jalons",
            help="Formule par jalon : Montant = Enveloppe PSE Active × (Part Jalon % / 100). Décaissement conditionné aux preuves MRV vérifiées (Garmin inReach Mini 3, Photos EXIF Starlink, Allométrie et Satellite).",
        )
        cj1, cj2, cj3 = st.columns(3)
        pct_j1 = cj1.slider("Jalon 1 — Délimitation & Plantation J0 (%)", 10, 60, 30, step=5, help="Part versée au démarrage après délimitation GPS Garmin inReach Mini 3 (0% chevauchement) et dépôt du titre coutumier.")
        pct_j2 = cj2.slider("Jalon 2 — Reprise & Entretien M+6 (%)", 10, 90 - pct_j1, min(30, 90 - pct_j1), step=5, help="Part libérée à 6 mois après réception des photos Android EXIF via Starlink prouvant un taux de survie > 80%.")
        pct_j3 = 100 - pct_j1 - pct_j2
        cj3.metric("Jalon 3 — Consolidation M+12", f"{pct_j3}%", "Solde automatique", help="Formule : 100% − Jalon 1% − Jalon 2%. Part finale garantie uniquement après validation satellitaire (0 alerte RADD) et allométrie Chave et al.")

        mode_pse = st.radio("Base de calcul :", [f"Cible globale simulée ({total_simule:,.0f} ha)".replace(",", " "), f"Surfaces validées terrain ({total_valide:,.0f} ha)".replace(",", " ")], horizontal=True, help="Choisissez si le tableau simule l'enveloppe totale ou uniquement les hectares déjà validés sur le terrain.")
        enveloppe_active = pse_total_simule if "Cible" in mode_pse else pse_total_valide

        pse_rows = [
            {"Jalon": "Jalon 1 — Délimitation & Plantation (J0)", "Part (%)": pct_j1, "Montant Total (USD)": round(enveloppe_active * pct_j1 / 100.0), f"Part ONG ({part_ong}%)": round(enveloppe_active * pct_j1 / 100.0 * part_ong / 100.0), f"Part Familles ({100 - part_ong}%)": round(enveloppe_active * pct_j1 / 100.0 * (100 - part_ong) / 100.0), "Preuve MRV Exigée": "Polygone inReach Mini 3 (0% chevauchement) + Titre coutumier", "Statut": "Validé sur 3 730 ha"},
            {"Jalon": "Jalon 2 — Reprise & Entretien (M+6)", "Part (%)": pct_j2, "Montant Total (USD)": round(enveloppe_active * pct_j2 / 100.0), f"Part ONG ({part_ong}%)": round(enveloppe_active * pct_j2 / 100.0 * part_ong / 100.0), f"Part Familles ({100 - part_ong}%)": round(enveloppe_active * pct_j2 / 100.0 * (100 - part_ong) / 100.0), "Preuve MRV Exigée": "Photos Android EXIF via Starlink + Taux de survie > 80%", "Statut": "En cours (Survie moy. 91,5%)"},
            {"Jalon": "Jalon 3 — Consolidation & Satellite (M+12)", "Part (%)": pct_j3, "Montant Total (USD)": round(enveloppe_active * pct_j3 / 100.0), f"Part ONG ({part_ong}%)": round(enveloppe_active * pct_j3 / 100.0 * part_ong / 100.0), f"Part Familles ({100 - part_ong}%)": round(enveloppe_active * pct_j3 / 100.0 * (100 - part_ong) / 100.0), "Preuve MRV Exigée": "0 alerte Radar Sentinel-1 RADD + Allométrie Chave et al.", "Statut": "Programmé (T4 2027)"},
        ]
        st.dataframe(pd.DataFrame(pse_rows), use_container_width=True, hide_index=True)


# ==============================================================================
# MENU 2 : SIG, SATELLITE & RADAR (4 ALERTES RADD + LIMITES CONCESSION 5220)
# ==============================================================================
elif page == "map":
    st.title(
        "Cartographie SIG, Satellite & Radar",
        help="Croisement indépendant des relevés Garmin inReach Mini 3 + Photos EXIF (transmis via Starlink) avec Sentinel-1 RADD (Radar anti-nuages 10 m) et Sentinel-2 NDVI. Pour afficher les limites exactes de la Concession 5220 dans Global Forest Watch : téléchargez « Limites (.geojson) » puis importez-le dans GFW (onglet ANALYSE → Dessiner ou importer une forme → Importer un fichier).",
    )

    c_sat1, c_sat2, c_sat3 = st.columns(3)
    c_sat1.metric("Alertes RADD (Blocs validés)", "0 alerte", "Intégrité 100%", help="Blocs contractualisés ayant passé l'audit MRV (0% chevauchement Shapely). « 0 alerte » confirme l'absence de coupe illégale ou brûlis — condition requise pour le Jalon 3.")
    c_sat2.metric("Alertes RADD (Périphérie)", f"{len(DEMO_RADAR_ALERTS)} alertes", "Patrouilles activées", help="Zones hors parcelles contractualisées. Prouve la détection radar Sentinel-1 en temps réel des pressions (Nord, Sud, Est, Ouest) pour dépêcher les patrouilles.")
    c_sat3.metric("NDVI Moyen Sentinel-2", "0,71", "+0,04 vs T0", help="Formule NDVI = (PIR − Rouge) / (PIR + Rouge). Forêt dense : 0,80–0,86 ; plantation jeune : 0,55–0,65 (An 1) vers 0,75–0,80 (Ans 3–5).")

    st.markdown("**⚠️ Alertes Radar Sentinel-1 RADD (Périphérie)**")
    alert_cols = st.columns(len(DEMO_RADAR_ALERTS))
    for idx, al in enumerate(DEMO_RADAR_ALERTS):
        with alert_cols[idx]:
            with st.container(border=True):
                st.markdown(f"**⚠️ {al['ID Alerte']}** — {al['Zone']}", help=f"Problème : {al['Problème Détecté']} | Action : {al['Action Terrain']}")
                st.caption(f"{al['Surface Perturbée (ha)']} ha | {al['Date Détection']}")
                if st.button("📍 Localiser", key=f"loc_al_{idx}", use_container_width=True):
                    st.session_state.map_center = [al["Latitude"], al["Longitude"]]
                    st.session_state.map_zoom = 14
                    st.session_state.map_focus_label = f"Zoom Alerte : {al['ID Alerte']}"
                    st.rerun()
                st.link_button("🛰️ Copernicus Sentinel", sentinel_link(al["Latitude"], al["Longitude"], zoom=15), use_container_width=True)
                st.link_button("🌲 Global Forest Watch", gfw_link(al["Latitude"], al["Longitude"], zoom=14), use_container_width=True, help="Dans GFW : onglet ANALYSE → Dessiner ou importer une forme → Importer le fichier .geojson ci-dessous.")
                st.download_button("📐 Zone (.geojson)", data=build_single_geojson(al["ID Alerte"], circle_to_geojson_coords(al["Latitude"], al["Longitude"], 450), {"name": al["ID Alerte"]}), file_name=f"{al['ID Alerte']}.geojson", mime="application/geo+json", key=f"dl_geo_al_{idx}", use_container_width=True, help="Téléchargez ce .geojson puis importez-le dans Copernicus (icône pentagone ⬠ → Upload) ou Global Forest Watch (Analyse → Upload).")

    _, _, ov_pct = check_polygon_overlap(DEMO_OVERLAP_CONFLICT["Coords"], st.session_state.inreach_records)
    ca_ov, ca_glob = st.columns(2)
    with ca_ov:
        with st.container(border=True):
            st.markdown("**🚫 Conflit Shapely (Démo)**", help=f"{DEMO_OVERLAP_CONFLICT['Motif']} Formule : Chevauchement % = (Aire Intersection / Aire Nouveau Polygone) × 100.")
            st.caption(f"Chevauchement : **{ov_pct}%** (PSE bloqué)")
            b1, b2, b3, b4 = st.columns(4)
            if b1.button("📍 Localiser", key="loc_overlap", use_container_width=True):
                st.session_state.map_center = [DEMO_OVERLAP_CONFLICT["Latitude"], DEMO_OVERLAP_CONFLICT["Longitude"]]
                st.session_state.map_zoom = 13
                st.session_state.map_focus_label = f"Zoom Conflit Shapely ({ov_pct}%)"
                st.rerun()
            b2.link_button("🛰️ Sentinel", sentinel_link(DEMO_OVERLAP_CONFLICT["Latitude"], DEMO_OVERLAP_CONFLICT["Longitude"], zoom=14), use_container_width=True)
            b3.link_button("🌲 GFW", gfw_link(DEMO_OVERLAP_CONFLICT["Latitude"], DEMO_OVERLAP_CONFLICT["Longitude"], zoom=13), use_container_width=True)
            b4.download_button("📐 .geojson", data=build_single_geojson(DEMO_OVERLAP_CONFLICT["Nom"], latlon_poly_to_geojson_coords(DEMO_OVERLAP_CONFLICT["Coords"])), file_name="Conflit_Shapely.geojson", mime="application/geo+json", key="dl_geo_ov", use_container_width=True)

    with ca_glob:
        with st.container(border=True):
            st.markdown("**🌍 Concession 5220 — Vue Globale & Exports GeoJSON**", help="Pour afficher les limites de la Concession 5220 sur Global Forest Watch : 1) Téléchargez « Limites » ou « Tout ». 2) Ouvrez GFW. 3) Cliquez sur ANALYSE → Dessiner ou importer une forme → Importer le fichier.")
            st.caption("Périmètre officiel : 211 283 ha (Mai-Ndombe)")
            g1, g2, g3, g4 = st.columns(4)
            if g1.button("🔄 Vue globale", key="reset_map_view", use_container_width=True):
                st.session_state.map_center, st.session_state.map_zoom, st.session_state.map_focus_label = [-3.68, 19.58], 9, "Vue globale — Concession 5220"
                st.rerun()
            g2.link_button("🌲 GFW", gfw_link(-3.68, 19.58, zoom=10), use_container_width=True, help="Ouvre Global Forest Watch centré sur Isoko.")
            g3.download_button(
    "📐 Limites (.kml)",
    data=build_single_kml("Concession 5220 - Isoko", CONCESSION_OUTLINE),
    file_name="Limites_Concession_5220_Isoko.kml",
    mime="application/vnd.google-earth.kml+xml",
    key="dl_kml_concession",
    use_container_width=True,
    help="Périmètre officiel de la Concession 5220 au format KML (compatible Global Forest Watch & Google Earth).",
)
            g4.download_button("📦 Tout", data=build_all_zones_geojson(st.session_state.inreach_records, DEMO_RADAR_ALERTS, DEMO_OVERLAP_CONFLICT), file_name="Isoko_Concession_et_Zones.geojson", mime="application/geo+json", key="dl_geo_all", use_container_width=True, help="Limites 5220 + parcelles inReach + 4 alertes Radar RADD.")

    chk1, chk2 = st.columns(2)
    show_radar = chk1.checkbox("🛰️ Couche Alertes Radar Sentinel-1 RADD", value=True, help="Affiche ou masque les 4 cercles d'alertes radar Sentinel-1 en périphérie.")
    show_overlap = chk2.checkbox("🚫 Exemple Chevauchement Bloqué (Shapely)", value=True, help="Affiche ou masque le polygone de démonstration rejeté par Shapely.")

    m = folium.Map(location=st.session_state.map_center, zoom_start=st.session_state.map_zoom, tiles=None)
    folium.TileLayer(tiles="https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}", attr="Esri Satellite", name="Vue Satellite (Esri)").add_to(m)
    folium.TileLayer("OpenStreetMap", name="Carte Routière (OSM)").add_to(m)
    folium.Polygon(locations=CONCESSION_OUTLINE, color="#FF9800", weight=3, fill=True, fill_color="#FF9800", fill_opacity=0.05, dash_array="8, 6", tooltip="Limite Concession 5220 - Isoko (211 283 ha)").add_to(m)

    for rec in st.session_state.inreach_records:
        style = ACTIVITY_STYLES.get(rec["Activité"], {"hex": "#2E7D32", "pin_color": "green", "icon": "leaf"})
        popup_html = (
            f"<div style='font-family:sans-serif; width:290px;'>"
            f"<h4 style='margin:0 0 6px 0; color:{style['hex']};'>{rec['Nom']}</h4>"
            f"<b>Activité :</b> {rec['Activité']}<br><b>Surface :</b> {rec['Surface (ha)']} ha | <b>NDVI :</b> {rec.get('NDVI Sentinel-2', 0.70)}<br>"
            f"<b>Statut :</b> {rec['Statut']}<br><hr style='margin:6px 0;'>"
            f"<a href='{gmaps_link(rec['Latitude'], rec['Longitude'])}' target='_blank'>📍 Google Maps</a> | "
            f"<a href='{sentinel_link(rec['Latitude'], rec['Longitude'], 14)}' target='_blank'>🛰️ Copernicus Sentinel</a></div>"
        )
        if rec["Coords"] and len(rec["Coords"]) >= 3:
            folium.Polygon(locations=rec["Coords"], color=style["hex"], weight=3, fill=True, fill_color=style["hex"], fill_opacity=0.42, popup=folium.Popup(popup_html, max_width=320), tooltip=f"{rec['Nom']} ({rec['Surface (ha)']} ha)").add_to(m)
        folium.Marker(location=[rec["Latitude"], rec["Longitude"]], popup=folium.Popup(popup_html, max_width=320), tooltip=f"{rec['Nom']} — {rec['Surface (ha)']} ha", icon=folium.Icon(color=style["pin_color"], icon=style["icon"], prefix="fa")).add_to(m)

    if show_overlap:
        ov_html = f"<div style='font-family:sans-serif; width:270px;'><h4 style='color:#B71C1C; margin:0;'>🚫 Conflit Shapely ({ov_pct}%)</h4>{DEMO_OVERLAP_CONFLICT['Motif']}</div>"
        folium.Polygon(locations=DEMO_OVERLAP_CONFLICT["Coords"], color="#D32F2F", weight=3, dash_array="6, 6", fill=True, fill_color="#EF5350", fill_opacity=0.45, popup=folium.Popup(ov_html, max_width=300)).add_to(m)
        folium.Marker(location=[DEMO_OVERLAP_CONFLICT["Latitude"], DEMO_OVERLAP_CONFLICT["Longitude"]], popup=folium.Popup(ov_html, max_width=300), icon=folium.Icon(color="darkred", icon="ban", prefix="fa")).add_to(m)

    if show_radar:
        for al in DEMO_RADAR_ALERTS:
            al_html = f"<div style='font-family:sans-serif; width:280px;'><h4 style='color:#D32F2F; margin:0;'>🛰️ {al['ID Alerte']}</h4><b>Zone :</b> {al['Zone']}<br><b>Problème :</b> {al['Problème Détecté']}<br><b>Action :</b> {al['Action Terrain']}</div>"
            folium.Circle(location=[al["Latitude"], al["Longitude"]], radius=450, color="#D32F2F", weight=2, dash_array="5, 5", fill=True, fill_color="#FF1744", fill_opacity=0.28, popup=folium.Popup(al_html, max_width=300)).add_to(m)
            folium.Marker(location=[al["Latitude"], al["Longitude"]], popup=folium.Popup(al_html, max_width=300), tooltip=f"⚠️ {al['ID Alerte']} ({al['Surface Perturbée (ha)']} ha)", icon=folium.Icon(color="red", icon="exclamation-triangle", prefix="fa")).add_to(m)

    for ph in st.session_state.photo_records:
        if ph["Latitude"] is not None and ph["Longitude"] is not None:
            img_tag = f"<img src='data:image/jpeg;base64,{bytes_to_b64(ph['ImageBytes'])}' style='width:100%; border-radius:6px; margin-bottom:6px;'/>" if ph.get("ImageBytes") else ""
            p_html = f"<div style='font-family:sans-serif; width:250px;'>{img_tag}<b>📸 {ph['Fichier']}</b><br>{ph.get('Espèce', '-')}<br>{ph['Date EXIF']}</div>"
            folium.Marker(location=[ph["Latitude"], ph["Longitude"]], popup=folium.Popup(p_html, max_width=280), tooltip=f"📸 {ph['Fichier']}", icon=folium.Icon(color="lightblue", icon="camera", prefix="fa")).add_to(m)

    folium.LayerControl().add_to(m)
    st_folium(m, width=None, height=520)

    df_reg = pd.DataFrame([{k: v for k, v in r.items() if k != "Coords"} for r in st.session_state.inreach_records])
    df_reg["Copernicus Sentinel"] = [sentinel_link(r["Latitude"], r["Longitude"], zoom=14) for r in st.session_state.inreach_records]
    st.dataframe(df_reg, use_container_width=True, column_config={"Copernicus Sentinel": st.column_config.LinkColumn("Satellite", display_text="🛰️ Ouvrir")})


# ==============================================================================
# MENU 3 : OPÉRATIONS, BIOMÉTRIE (TIER 3) & ÉQUIPES (5 ANS)
# ==============================================================================
elif page == "ops_mrv":
    st.title(
        "Opérations, Biométrie (Tier 3) & Équipes",
        help="Gestion des 25 000 ha, calculatrice allométrique exacte Chave et al. (2014), plan de transition Makala (Années 1–5), organigramme des 48 permanents (ségrégation Implémentation/MRV) et chronogramme pluriannuel.",
    )
    tab_plan, tab_bio, tab_agr, tab_teams = st.tabs(["📋 Planification (25 000 ha)", "🌱 Biométrie & Allométrie", "🔥 Transition Makala", "👥 Équipes & Calendrier 5 ans"])

    with tab_plan:
        edited_df = st.data_editor(st.session_state.activities_df, use_container_width=True, num_rows="fixed", disabled=["ID", "Activité PAY4FOREST", "Zone", "Villages"])
        if st.button("💾 Appliquer les modifications", type="primary"):
            st.session_state.activities_df = edited_df
            st.rerun()
        for _, row in df_act[df_act["Superficie cible (ha)"] > 0].iterrows():
            pct = min(row["Superficie validée (ha)"] / row["Superficie cible (ha)"], 1.0)
            st.progress(pct, text=f"{row['ID']} — {row['Activité PAY4FOREST']} ({row['Zone']}) : {row['Superficie validée (ha)']:,.0f} / {row['Superficie cible (ha)']:,.0f} ha ({pct*100:.1f}%)".replace(",", " "))

    with tab_bio:
        st.subheader(
            "Calculatrice Allométrique — Chave et al. (2014)",
            help="Équation pantropicale IPCC Tier 3 :\n• AGB_arbre (kg) = 0,0673 × (ρ × DAP² × H)^0,976\n• AGB_ha (t/ha) = (AGB_arbre × Densité × Survie%) / 1000\n• BGB_ha (t/ha) = 0,24 × AGB_ha (racines)\n• Stock Brut (tCO₂e/ha) = (AGB_ha + BGB_ha) × 0,47 × (44/12)\n• Stock Net = Stock Brut × (1 − Buffer%).",
        )
        with st.container(border=True):
            cc1, cc2, cc3 = st.columns(3)
            espece_sim = cc1.selectbox("Essence mesurée", list(SPECIES_WOOD_DENSITY.keys()), help="Sélectionne automatiquement la densité basale du bois ρ (Global Wood Density Database).")
            rho_sim = cc2.number_input("Densité bois ρ (g/cm³)", 0.15, 1.10, float(SPECIES_WOOD_DENSITY[espece_sim]), 0.02, help="Masse volumique anhydre du bois sec (g/cm³). Plus le bois est dense, plus la biomasse stockée par m³ est élevée.")
            dap_sim = cc3.number_input("DAP moyen à 1,30 m (cm)", 1.0, 150.0, 10.0, 0.5, help="Diamètre à Hauteur de Poitrine (1,30 m du sol) mesuré au ruban dendrométrique en centimètres.")
            cc4, cc5, cc6 = st.columns(3)
            h_sim = cc4.number_input("Hauteur totale H (m)", 0.5, 50.0, 8.0, 0.5, help="Hauteur totale moyenne des arbres mesurée au clinomètre ou télémètre laser (en mètres).")
            dens_sim = cc5.number_input("Densité (arbres / ha)", 10, 2500, 1100, 50, help="Nombre initial de plants mis en terre par hectare (ex. : 1 100 pour bois-énergie, 250 pour agroforesterie).")
            surv_sim = cc6.slider("Taux de survie (%)", 20, 100, 91, 1, help="Pourcentage d'arbres vivants constaté lors de l'inventaire terrain (M+6 ou M+12). Conditionne le déblocage du Jalon 2 (> 80%) et ajuste le nombre réel d'arbres vivants/ha dans le calcul de biomasse.")

            agb_tree, agb_ha, bgb_ha, co2_ha_brut = compute_chave_allometry(rho_sim, dap_sim, h_sim, dens_sim, surv_sim)
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("AGB / arbre", f"{agb_tree:.2f} kg", help="Above-Ground Biomass (Biomasse Aérienne par arbre). Formule : 0,0673 × (ρ × DAP² × H)^0,976.")
            m2.metric("AGB totale", f"{agb_ha:.2f} t/ha", f"+ {bgb_ha:.2f} t/ha BGB", help="Formule AGB_ha = (AGB_arbre × Densité × Survie%) / 1000. BGB (racines) = 0,24 × AGB_ha.")
            m3.metric("Stock Brut", f"{co2_ha_brut:.2f} tCO₂e/ha", help="Formule : (AGB_ha + BGB_ha) × 0,47 × (44 / 12). 0,47 = fraction carbone du bois sec ; 44/12 = conversion C vers CO₂.")
            m4.metric(f"Stock Net (-{buffer_pct}%)", f"{round(co2_ha_brut * (1 - buffer_pct / 100.0), 2):.2f} tCO₂e/ha", help=f"Formule : Stock Brut × (1 − {buffer_pct}/100). Volume net retenu après réserve de risque climatique.")

        edited_bio = st.data_editor(st.session_state.biometric_df, use_container_width=True, num_rows="fixed", disabled=["Code Parcelle", "Activité", "Zone", "Opérateur (ONG / Famille)", "Espèce principale"])
        if st.button("💾 Recalculer les stocks (Chave et al.)", type="primary"):
            st.session_state.biometric_df = edited_bio
            st.rerun()

        bio_enriched = enrich_biometric_df(st.session_state.biometric_df)
        st.dataframe(bio_enriched[["Code Parcelle", "Espèce principale", "DAP M+12 (cm)", "Hauteur M+12 (cm)", "AGB/arbre (kg)", "AGB (t/ha)", "Stock Mesuré (tCO2e/ha)"]], use_container_width=True, hide_index=True)

        bio_melt = st.session_state.biometric_df.melt(id_vars=["Code Parcelle", "Espèce principale"], value_vars=["Hauteur J0 (cm)", "Hauteur M+3 (cm)", "Hauteur M+6 (cm)", "Hauteur M+12 (cm)"], var_name="Étape", value_name="Hauteur (cm)")
        fig_growth = px.line(bio_melt, x="Étape", y="Hauteur (cm)", color="Code Parcelle", markers=True, title="Croissance des Parcelles Permanentes (cm)")
        fig_growth.update_layout(height=320)
        st.plotly_chart(fig_growth, use_container_width=True)

    with tab_agr:
        st.subheader("Plan de Transition Makala (AGR Années 1–5)", help="Les plantations d'Acacia nécessitent 4 à 6 ans avant la première coupe. Ces AGR sécurisent les revenus locaux dès l'Année 1 pour empêcher tout prélèvement en forêt naturelle.")
        st.dataframe(pd.DataFrame(MAKALA_TRANSITION_AGR), use_container_width=True, hide_index=True)

    with tab_teams:
        df_t = st.session_state.teams_df
        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Permanents Totaux", f"{int(df_t['Effectif'].sum())} agents", help="Total des agents permanents déployés sur la Concession 5220 (Nord & Sud).")
        k2.metric("Implémentation", f"{int(df_t[df_t['Pôle'].str.contains('Implémentation')]['Effectif'].sum())} agents", help="Équipes techniques chargées des pépinières, plantations, agroforesterie et patrouilles.")
        k3.metric("Contrôle MRV", f"{int(df_t[df_t['Pôle'].str.contains('Contrôle')]['Effectif'].sum())} agents", help="Ségrégation stricte : l'équipe MRV ne participe jamais à la plantation et audite de manière indépendante.")
        k4.metric("Opérateurs Locaux", "250 – 400", "ONG (2/3) & Familles (1/3)", help="Main-d'œuvre communautaire rémunérée directement via les jalons PSE.")

        df_time = pd.DataFrame(TIMELINE_PHASES)
        fig_gantt = px.timeline(df_time, x_start="Début", x_end="Fin", y="Phase", color="Objectif Surfaces", title="Chronogramme Pluriannuel (2026–2030)", color_discrete_sequence=px.colors.qualitative.Set2)
        fig_gantt.update_yaxes(autorange="reversed")
        fig_gantt.update_layout(height=320, yaxis_title="")
        st.plotly_chart(fig_gantt, use_container_width=True)

        st.subheader("Ségrégation des Fonctions (Audit Bailleur)", help="Matrice garantissant qu'aucun agent d'implémentation ne valide ses propres parcelles.")
        st.dataframe(pd.DataFrame(SEGREGATION_MATRIX), use_container_width=True, hide_index=True)
        with st.expander("📋 Tableau détaillé des 48 postes (Modifiable)"):
            edited_teams = st.data_editor(st.session_state.teams_df, use_container_width=True, num_rows="fixed", disabled=["Pôle", "Fonction", "Affectation", "Mission Principale"])
            if st.button("💾 Mettre à jour les effectifs"):
                st.session_state.teams_df = edited_teams
                st.rerun()


# ==============================================================================
# MENU 4 : COLLECTE TERRAIN (GARMIN INREACH MINI 3 & PHOTOS EXIF)
# ==============================================================================
elif page == "field":
    st.title(
        "Collecte Terrain & Contrôle Anti-Fraude",
        help="Import de tracés Garmin inReach Mini 3 avec contrôle mathématique anti-chevauchement (Shapely) et enregistrement automatique dans le journal Starlink (SHA-256). Formule surface : méthode du lacet (Shoelace) projetée en mètres. Galerie de preuves photographiques Android avec extraction GPS EXIF.",
    )
    tab_inreach, tab_photos = st.tabs(["📡 Import Garmin inReach Mini 3 (Shapely)", "📱 Photos Android (EXIF)"])

    with tab_inreach:
        col1, col2 = st.columns(2)
        nom_parcelle = col1.text_input("Nom de la parcelle", "Nouvelle Parcelle Isoko", help="Identifiant unique du bloc ou de la pépinière.")
        act_choice = col2.selectbox("Activité PAY4FOREST", list(ACTIVITY_STYLES.keys()), help="Catégorie d'activité déterminant la couleur sur la carte et le facteur CO₂.")
        zone_choice = col1.selectbox("Zone", ["Nord concession", "Sud concession", "Centre concession"], help="Secteur géographique d'affectation (détermine le Hub Starlink de rattachement).")
        op_parcelle = col2.text_input("Opérateur (ONG / Famille)", "ONG Forêt Verte Oshwe", help="Entité bénéficiaire du paiement PSE.")
        desc_parcelle = st.text_input("Description terrain", "Périmètre relevé au Garmin inReach Mini 3.")
        inreach_file = st.file_uploader("Fichier Garmin inReach (.gpx, .kml, .csv)", type=["gpx", "kml", "csv"], help="Exportez le tracé depuis Garmin Explore au format GPX, KML ou CSV.")

        if inreach_file is not None:
            coords = parse_inreach_file(inreach_file)
            if coords:
                area_ha = polygon_area_ha(coords) if len(coords) >= 3 else 0.0
                lat_c, lon_c = round(sum(c[0] for c in coords) / len(coords), 6), round(sum(c[1] for c in coords) / len(coords), 6)
                has_overlap, overlap_name, overlap_pct = check_polygon_overlap(coords, st.session_state.inreach_records)

                if has_overlap:
                    st.error(f"🚫 BLOCAGE ANTI-DOUBLE COMPTAGE : Chevauchement de **{overlap_pct}%** avec **{overlap_name}**.")
                else:
                    statut = "Validé (0% chevauchement Shapely)" if is_inside_concession(lat_c, lon_c) else "Alerte : Hors Concession 5220"
                    st.success(f"✅ Contrôle Shapely OK (0% chevauchement) | {len(coords)} points | Surface : **{area_ha} ha**")
                    if st.button("✅ Enregistrer sur la carte & Sceller SHA-256", type="primary"):
                        now_utc = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")
                        st.session_state.inreach_records.append({"Nom": nom_parcelle, "Activité": act_choice, "Zone": zone_choice, "Type": "Polygone + Pin (inReach Mini 3)", "Latitude": lat_c, "Longitude": lon_c, "Surface (ha)": area_ha, "Date": datetime.now().strftime("%Y-%m-%d"), "Opérateur": op_parcelle, "Statut": statut, "NDVI Sentinel-2": 0.70, "Alertes Radar RADD": "0 alerte", "Description": desc_parcelle, "Coords": coords if len(coords) >= 3 else []})
                        st.session_state.starlink_logs.insert(0, {"Horodatage UTC": now_utc, "Station Starlink": "Hub Nord — Base Isoko / Oshwe" if "Nord" in zone_choice else "Hub Sud — Base Yuki / Axe Kasai", "Type de Donnée": f"Polygone inReach Mini 3 ({nom_parcelle} — {area_ha} ha)", "Opérateur": op_parcelle, "Volume (Ko)": max(12, int(len(coords) * 2)), "Empreinte SHA-256": make_sha256_short(f"{nom_parcelle}|{lat_c}|{lon_c}|{now_utc}"), "Statut Traçabilité": "Scellé (0% chevauchement)"})
                        st.success("Tracé validé et journalisé via Starlink !")
            else:
                st.error("Aucune coordonnée GPS valide trouvée.")

    with tab_photos:
        c_p1, c_p2 = st.columns(2)
        p_act = c_p1.selectbox("Activité documentée", st.session_state.activities_df["Activité PAY4FOREST"].unique(), key="photo_act")
        p_op = c_p2.text_input("Opérateur", "ONG Forêt Verte Oshwe")
        p_esp = c_p1.text_input("Espèce & Hauteur", "Acacia auriculiformis (H: 45 cm)")
        p_comment = c_p2.text_input("Observation", "Plantation conforme au protocole.")
        photo_file = st.file_uploader("Photo originale Android (.jpg / .jpeg)", type=["jpg", "jpeg"], help="La photo originale conserve les métadonnées EXIF (GPS + Date/Heure + Modèle d'appareil) vérifiées automatiquement.")

        if photo_file is not None:
            img_bytes = photo_file.getvalue()
            lat, lon, date_exif, device = extract_exif_gps(io.BytesIO(img_bytes))
            col_img, col_meta = st.columns([1, 2])
            col_img.image(img_bytes, caption=photo_file.name, use_container_width=True)
            statut_ph = "Preuve Géolocalisée Validée" if is_inside_concession(lat, lon) else ("Alerte : Hors Concession" if lat is not None else "GPS EXIF manquant")
            col_meta.markdown(f"**Statut :** {statut_ph} | **GPS :** `{lat}, {lon}` | **Date :** `{date_exif}` | **Appareil :** `{device}`")
            if col_meta.button("📥 Ajouter & Sceller SHA-256", type="primary"):
                now_utc = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")
                st.session_state.photo_records.append({"Fichier": photo_file.name, "Activité": p_act, "Opérateur": p_op, "Espèce": p_esp, "Latitude": lat, "Longitude": lon, "Date EXIF": date_exif, "Appareil": device, "Statut": statut_ph, "Commentaire": p_comment, "Lien Carte": gmaps_link(lat, lon), "ImageBytes": img_bytes})
                st.session_state.starlink_logs.insert(0, {"Horodatage UTC": now_utc, "Station Starlink": "Hub Nord — Base Isoko / Oshwe", "Type de Donnée": f"Photo EXIF ({photo_file.name})", "Opérateur": p_op, "Volume (Ko)": max(100, int(len(img_bytes) / 1024)), "Empreinte SHA-256": hashlib.sha256(img_bytes).hexdigest()[:16].upper(), "Statut Traçabilité": "Scellé (Cloud MRV)"})
                st.rerun()

        cols = st.columns(2)
        for idx, ph in enumerate(st.session_state.photo_records):
            with cols[idx % 2]:
                with st.container(border=True):
                    if ph.get("ImageBytes"):
                        st.image(ph["ImageBytes"], use_container_width=True)
                    st.markdown(f"**{ph['Fichier']}** — *{ph['Activité']}*")
                    st.caption(f"👤 {ph.get('Opérateur', '-')} | 🌱 {ph.get('Espèce', '-')} | 📍 `{ph['Latitude']}, {ph['Longitude']}`")
                    if ph.get("Lien Carte"):
                        st.markdown(f"[📍 Google Maps]({ph['Lien Carte']}) | [🛰️ Copernicus Sentinel]({sentinel_link(ph['Latitude'], ph['Longitude'], 15)})")


# ==============================================================================
# MENU 5 : STARLINK, TRAÇABILITÉ SHA-256 & COMMUNICATIONS INREACH MINI 3
# ==============================================================================
elif page == "starlink_comms":
    st.title(
        "Starlink, Traçabilité SHA-256 & Communications",
        help="Synchronisation satellitaire via terminaux Starlink solaires (Oshwe, Isoko, Yuki) avec scellement cryptographique SHA-256 horodaté (UTC) et messagerie bidirectionnelle Garmin inReach Mini 3.",
    )
    tab_sl, tab_chat = st.tabs(["📡 Relais Starlink & Journal SHA-256", "💬 Hub Chat Garmin inReach Mini 3"])

    with tab_sl:
        st.dataframe(pd.DataFrame(STARLINK_HUBS), use_container_width=True, hide_index=True)

        with st.expander("⚡ Simuler une transmission Starlink en direct"):
            cs1, cs2 = st.columns(2)
            hub_sim = cs1.selectbox("Station Starlink", [h["Station Relais"] for h in STARLINK_HUBS])
            type_sim = cs2.selectbox("Type de preuve", ["Photos Android EXIF (M+6)", "Polygone Garmin inReach Mini 3", "Relevé Biométrique PSP", "Titre Coutumier (§7.3)"])
            op_sim = cs1.text_input("Opérateur", "ONG Forêt Verte Oshwe — Jean-Paul M.")
            vol_sim = cs2.number_input("Volume (Ko)", 20, 15000, 1250, step=50)
            if st.button("📡 Envoyer & Sceller SHA-256", type="primary"):
                now_utc = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")
                new_log = {"Horodatage UTC": now_utc, "Station Starlink": hub_sim, "Type de Donnée": type_sim, "Opérateur": op_sim, "Volume (Ko)": int(vol_sim), "Empreinte SHA-256": make_sha256_short(f"{now_utc}|{hub_sim}|{type_sim}|{op_sim}"), "Statut Traçabilité": "Scellé (Sync Live)"}
                st.session_state.starlink_logs.insert(0, new_log)
                st.rerun()

        st.dataframe(pd.DataFrame(st.session_state.starlink_logs), use_container_width=True, hide_index=True)

    with tab_chat:
        with st.expander("📘 Procédure technique : Comment connecter les Garmin inReach Mini 3 au Chat ?"):
            st.markdown(
                "1. **Compte Garmin Explore Professional :** Activez un forfait satellitaire Iridium pour chaque **Garmin inReach Mini 3** et associez son numéro **IMEI** unique à son équipe (ex. : *Implémentation Nord #01*, *Audit MRV Sud #02*).\n"
                "2. **Activation de l'API IPC (InReach Portal Connect) :** Dans le portail Garmin Professional, générez les identifiants API (envoi *Outbound*) et renseignez l'URL de réception (*Webhook Inbound*) du portail Isoko.\n"
                "3. **Base → Terrain :** Lorsque vous envoyez un message ci-dessous, le portail transmet la requête par HTTPS à l'API Garmin, qui l'achemine via la constellation satellitaire **Iridium** directement sur l'écran du Garmin inReach Mini 3 sélectionné.\n"
                "4. **Terrain → Base :** Lorsque l'équipe répond depuis la forêt sur son Garmin, le message transite par Iridium → Garmin Explore → Webhook, et s'affiche automatiquement dans le canal de l'opérateur avec horodatage UTC."
            )

        canal = st.selectbox("Canal opérateur (Garmin inReach Mini 3)", list(st.session_state.chats.keys()), help="Sélectionnez le terminal Garmin inReach Mini 3 ciblé. Autonomie continue assurée par power banks 20 000 mAh et stations photovoltaïques.")
        for msg in st.session_state.chats[canal]:
            with st.chat_message("assistant" if msg["sender"] == "Terrain" else "user"):
                st.write(f"**{msg['sender']} ({msg['time']}) :** {msg['msg']}")
        new_msg = st.chat_input(f"Envoyer un message satellite vers : {canal}")
        if new_msg:
            st.session_state.chats[canal].append({"sender": "Base", "time": datetime.now().strftime("%H:%M"), "msg": new_msg})
            st.rerun()


# ==============================================================================
# MENU 6 : GOUVERNANCE, COFFRE-FORT & EXPORTS EXCEL
# ==============================================================================
elif page == "governance":
    st.title(
        "Gouvernance, Coffre-Fort & Exports Audit",
        help="Suivi des prérequis sociaux et fonciers (§7.1–§7.4), consultation des pièces justificatives (CLIP, titres coutumiers) et génération des rapports Excel formatés (police 12, colonnes compactes) pour les bailleurs.",
    )
    st.dataframe(pd.DataFrame(GOVERNANCE_DATA), use_container_width=True, hide_index=True)

    st.subheader("🔐 Coffre-Fort Documentaire", help="Archive centralisée des pièces justificatives exigées par les bailleurs (CLIP signé, titres coutumiers, PV de cartographie).")
    for doc in st.session_state.gov_docs:
        with st.expander(f"📄 {doc['Référence']} — {doc['Titre du Document']} ({doc['Statut']})"):
            st.code(doc["Contenu_Resume"], language="text")
            st.download_button(f"⬇️ Télécharger ({doc['Référence']}.txt)", data=doc["Contenu_Resume"].encode("utf-8"), file_name=f"{doc['Référence']}.txt", mime="text/plain", key=f"dl_{doc['Référence']}")

    new_doc = st.file_uploader("Déposer une pièce justificative (PDF / Image)", type=["pdf", "png", "jpg"])
    if new_doc is not None:
        st.success(f"Document **{new_doc.name}** chargé dans la session.")

    st.subheader("📤 Exports Excel Formatés (Police 12, Colonnes Compactes)")
    c_exp1, c_exp2 = st.columns(2)
    c_exp1.download_button(
        "📊 Rapport d'Audit Complet — 9 Onglets (.xlsx)",
        data=build_excel_export(st.session_state.activities_df, st.session_state.inreach_records, st.session_state.photo_records, st.session_state.biometric_df, st.session_state.starlink_logs, st.session_state.teams_df, horizon_ans, allocation_pse, part_ong, buffer_pct),
        file_name=f"Projet_Isoko_Modele_Audit_v4_2_{datetime.now().strftime('%Y%m%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )
    c_exp2.download_button(
        "📋 Tableau Synthétique des Activités (.xlsx)",
        data=build_activities_excel(st.session_state.activities_df, taux_realisation, horizon_ans, allocation_pse, part_ong, buffer_pct),
        file_name=f"Projet_Isoko_Activites_v4_2_{datetime.now().strftime('%Y%m%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )