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
    page_title="Projet Isoko Modèle — MRV & PSE Concession 5220 (v3.8)",
    page_icon="🌳",
    layout="wide",
    initial_sidebar_state="expanded",
)

DATA_VERSION = "v15"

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
    "Connectivité Terrain": "Terminaux Starlink (Oshwe, Isoko Nord, Yuki Sud) + Garmin inReach",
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
    [-3.410, 19.475],
    [-3.420, 19.560],
    [-3.410, 19.680],
    [-3.425, 19.795],
    [-3.530, 19.835],
    [-3.680, 19.845],
    [-3.770, 19.810],
    [-3.780, 19.650],
    [-3.820, 19.575],
    [-3.950, 19.555],
    [-4.000, 19.530],
    [-3.975, 19.460],
    [-3.925, 19.415],
    [-3.830, 19.440],
    [-3.760, 19.405],
    [-3.620, 19.440],
    [-3.490, 19.460],
]

ACTIVITY_STYLES = {
    "Pépinière communautaire (Bois-énergie / Agroforesterie)": {
        "hex": "#FF6F00",
        "pin_color": "orange",
        "icon": "seedling",
    },
    "Boisement ou reboisement à vocation bois-énergie": {
        "hex": "#1B5E20",
        "pin_color": "darkgreen",
        "icon": "tree",
    },
    "Agroforesterie": {
        "hex": "#0277BD",
        "pin_color": "blue",
        "icon": "leaf",
    },
    "Agriculture libre de déforestation": {
        "hex": "#F9A825",
        "pin_color": "beige",
        "icon": "tractor",
    },
    "Régénération naturelle assistée": {
        "hex": "#6A1B9A",
        "pin_color": "purple",
        "icon": "spa",
    },
    "Conservation forestière": {
        "hex": "#00695C",
        "pin_color": "cadetblue",
        "icon": "shield-alt",
    },
}

DEFAULT_ACTIVITIES = [
    {
        "ID": "ACT-01",
        "Activité PAY4FOREST": "Agriculture libre de déforestation",
        "Zone": "Sud concession",
        "Villages": "Yuki, Yukikengendu, Yuki Ngolo, Yuki Kangonda",
        "Date début": "2026-06-15",
        "Superficie cible (ha)": 2000,
        "Superficie validée (ha)": 320,
        "Facteur CO2 (tCO2e/ha/an)": 4.5,
        "Arbres/ha": 50,
    },
    {
        "ID": "ACT-02",
        "Activité PAY4FOREST": "Agroforesterie",
        "Zone": "Sud concession",
        "Villages": "Yuki, Yukikengendu, Yuki Ngolo, Yuki Kangonda",
        "Date début": "2026-05-10",
        "Superficie cible (ha)": 9000,
        "Superficie validée (ha)": 1150,
        "Facteur CO2 (tCO2e/ha/an)": 8.5,
        "Arbres/ha": 250,
    },
    {
        "ID": "ACT-03",
        "Activité PAY4FOREST": "Agroforesterie",
        "Zone": "Nord concession",
        "Villages": "Oshwe, Iyembe, et ses environs",
        "Date début": "2026-07-01",
        "Superficie cible (ha)": 2500,
        "Superficie validée (ha)": 400,
        "Facteur CO2 (tCO2e/ha/an)": 8.5,
        "Arbres/ha": 250,
    },
    {
        "ID": "ACT-04",
        "Activité PAY4FOREST": "Agroforesterie",
        "Zone": "Nord concession",
        "Villages": "Isoko, Bindja, Lisala, Nongenzale, Nongempela, Bisenge",
        "Date début": "2026-07-20",
        "Superficie cible (ha)": 1700,
        "Superficie validée (ha)": 280,
        "Facteur CO2 (tCO2e/ha/an)": 8.5,
        "Arbres/ha": 250,
    },
    {
        "ID": "ACT-05",
        "Activité PAY4FOREST": "Boisement ou reboisement à vocation bois-énergie",
        "Zone": "Nord concession",
        "Villages": "Isoko, Bindja, Lisala, Nongenzale, Nongempela, Bisenge",
        "Date début": "2026-04-12",
        "Superficie cible (ha)": 2500,
        "Superficie validée (ha)": 450,
        "Facteur CO2 (tCO2e/ha/an)": 14.0,
        "Arbres/ha": 1100,
    },
    {
        "ID": "ACT-06",
        "Activité PAY4FOREST": "Boisement ou reboisement à vocation bois-énergie",
        "Zone": "Nord concession",
        "Villages": "Oshwe, Iyembe, et ses environs",
        "Date début": "2026-04-25",
        "Superficie cible (ha)": 6500,
        "Superficie validée (ha)": 980,
        "Facteur CO2 (tCO2e/ha/an)": 14.0,
        "Arbres/ha": 1100,
    },
    {
        "ID": "ACT-07",
        "Activité PAY4FOREST": "Régénération naturelle assistée",
        "Zone": "Sud concession",
        "Villages": "Yuki, Yukikengendu, Yuki Ngolo, Yuki Kangonda",
        "Date début": "2026-08-05",
        "Superficie cible (ha)": 800,
        "Superficie validée (ha)": 150,
        "Facteur CO2 (tCO2e/ha/an)": 6.0,
        "Arbres/ha": 400,
    },
    {
        "ID": "ACT-08",
        "Activité PAY4FOREST": "Conservation forestière",
        "Zone": "Centre concession",
        "Villages": "Massif forestier central (Batito-Sud)",
        "Date début": "2026-03-01",
        "Superficie cible (ha)": 0,
        "Superficie validée (ha)": 0,
        "Facteur CO2 (tCO2e/ha/an)": 10.0,
        "Arbres/ha": 0,
    },
    {
        "ID": "ACT-09",
        "Activité PAY4FOREST": "Régénération naturelle non assistée",
        "Zone": "À définir",
        "Villages": "-",
        "Date début": "2026-09-01",
        "Superficie cible (ha)": 0,
        "Superficie validée (ha)": 0,
        "Facteur CO2 (tCO2e/ha/an)": 3.5,
        "Arbres/ha": 0,
    },
]

DEMO_INREACH_POINTS = [
    {
        "Nom": "Pépinière Communautaire — Axe Oshwe / Isoko",
        "Activité": "Pépinière communautaire (Bois-énergie / Agroforesterie)",
        "Zone": "Nord concession",
        "Type": "Polygone + Pin (inReach)",
        "Latitude": -3.4350,
        "Longitude": 19.5050,
        "Surface (ha)": 12.5,
        "Date": "2026-04-05",
        "Opérateur": "ONG Forêt Verte Oshwe (Resp. Jean-Paul M.)",
        "Statut": "Validé (0% chevauchement Shapely)",
        "NDVI Sentinel-2": 0.64,
        "Alertes Radar RADD": "0 alerte",
        "Description": "Périmètre clôturé en terre ferme près d'Isoko (capacité : 120 000 plants/an d'Acacia auriculiformis, cacao et essences locales).",
        "Coords": [
            [-3.4300, 19.4990],
            [-3.4300, 19.5110],
            [-3.4400, 19.5110],
            [-3.4400, 19.4990],
        ],
    },
    {
        "Nom": "Parcelle Pilote Makala Durable — Isoko / Bindja",
        "Activité": "Boisement ou reboisement à vocation bois-énergie",
        "Zone": "Nord concession",
        "Type": "Polygone + Pin (inReach)",
        "Latitude": -3.4520,
        "Longitude": 19.5620,
        "Surface (ha)": 45.2,
        "Date": "2026-04-12",
        "Opérateur": "ONG Forêt Verte Oshwe (Équipe Bindja)",
        "Statut": "Validé (0% chevauchement Shapely)",
        "NDVI Sentinel-2": 0.71,
        "Alertes Radar RADD": "0 alerte",
        "Description": "Plantation d'Acacia auriculiformis sur zone de savane/culture dégradée (Nord) pour produire du makala durable.",
        "Coords": [
            [-3.4450, 19.5530],
            [-3.4450, 19.5710],
            [-3.4590, 19.5710],
            [-3.4590, 19.5530],
        ],
    },
    {
        "Nom": "Bloc Bois-Énergie — Secteur Oshwe / Iyembe",
        "Activité": "Boisement ou reboisement à vocation bois-énergie",
        "Zone": "Nord concession",
        "Type": "Polygone + Pin (inReach)",
        "Latitude": -3.4750,
        "Longitude": 19.4950,
        "Surface (ha)": 85.0,
        "Date": "2026-04-25",
        "Opérateur": "ONG Action Climat Lukénie",
        "Statut": "Validé (0% chevauchement Shapely)",
        "NDVI Sentinel-2": 0.69,
        "Alertes Radar RADD": "0 alerte",
        "Description": "Reboisement bois-énergie en terre ferme (zone dégradée Nord-Ouest) réduisant la pression sur la forêt dense.",
        "Coords": [
            [-3.4670, 19.4850],
            [-3.4670, 19.5050],
            [-3.4830, 19.5050],
            [-3.4830, 19.4850],
        ],
    },
    {
        "Nom": "Bloc Agroforesterie Nord — Nongenzale",
        "Activité": "Agroforesterie",
        "Zone": "Nord concession",
        "Type": "Polygone + Pin (inReach)",
        "Latitude": -3.4550,
        "Longitude": 19.6550,
        "Surface (ha)": 38.5,
        "Date": "2026-07-20",
        "Opérateur": "Groupement Familial Nongenzale (Chef B. Ilunga)",
        "Statut": "Validé (0% chevauchement Shapely)",
        "NDVI Sentinel-2": 0.68,
        "Alertes Radar RADD": "0 alerte",
        "Description": "Association cultures vivrières (manioc, arachide) et arbres fertilitaires sur les terres agricoles du Nord-Est.",
        "Coords": [
            [-3.4470, 19.6450],
            [-3.4470, 19.6650],
            [-3.4630, 19.6650],
            [-3.4630, 19.6450],
        ],
    },
    {
        "Nom": "Bloc Agroforesterie Cacao & Palmier — Yuki Sud",
        "Activité": "Agroforesterie",
        "Zone": "Sud concession",
        "Type": "Polygone + Pin (inReach)",
        "Latitude": -3.9520,
        "Longitude": 19.5150,
        "Surface (ha)": 62.8,
        "Date": "2026-05-10",
        "Opérateur": "Groupement Familial Yuki (Maman Marie K.)",
        "Statut": "Validé (0% chevauchement Shapely)",
        "NDVI Sentinel-2": 0.74,
        "Alertes Radar RADD": "0 alerte",
        "Description": "Système agroforestier pérenne (cacao sous ombrage, palmier sélectionné et manioc) en terre ferme dans la zone Culture Sud.",
        "Coords": [
            [-3.9440, 19.5050],
            [-3.9440, 19.5250],
            [-3.9600, 19.5250],
            [-3.9600, 19.5050],
        ],
    },
    {
        "Nom": "Périmètre Agriculture Libre de Déforestation — Est Yuki",
        "Activité": "Agriculture libre de déforestation",
        "Zone": "Sud concession",
        "Type": "Polygone + Pin (inReach)",
        "Latitude": -3.9280,
        "Longitude": 19.4750,
        "Surface (ha)": 54.0,
        "Date": "2026-06-15",
        "Opérateur": "Coopérative Agricole Yuki-Ngolo (Resp. P. Kabongo)",
        "Statut": "Validé (0% chevauchement Shapely)",
        "NDVI Sentinel-2": 0.62,
        "Alertes Radar RADD": "0 alerte",
        "Description": "Itinéraire technique agricole durable sans brûlis sur plateau (à l'est de Yuki, hors zone inondable du Kasai).",
        "Coords": [
            [-3.9200, 19.4650],
            [-3.9200, 19.4850],
            [-3.9360, 19.4850],
            [-3.9360, 19.4650],
        ],
    },
    {
        "Nom": "Zone Régénération Naturelle Assistée (RNA) — Yuki-Kengendu",
        "Activité": "Régénération naturelle assistée",
        "Zone": "Sud concession",
        "Type": "Polygone + Pin (inReach)",
        "Latitude": -3.8900,
        "Longitude": 19.5200,
        "Surface (ha)": 32.4,
        "Date": "2026-08-05",
        "Opérateur": "ONG Développement Durable Mai-Ndombe",
        "Statut": "Validé (0% chevauchement Shapely)",
        "NDVI Sentinel-2": 0.77,
        "Alertes Radar RADD": "0 alerte",
        "Description": "Mise en défens participative en zone de transition forêt secondaire / culture au nord de Yuki-Kengendu.",
        "Coords": [
            [-3.8820, 19.5100],
            [-3.8820, 19.5300],
            [-3.8980, 19.5300],
            [-3.8980, 19.5100],
        ],
    },
    {
        "Nom": "Noyau de Conservation Forestière — Massif Central",
        "Activité": "Conservation forestière",
        "Zone": "Centre concession",
        "Type": "Polygone + Pin (inReach)",
        "Latitude": -3.6400,
        "Longitude": 19.6100,
        "Surface (ha)": 420.0,
        "Date": "2026-03-01",
        "Opérateur": "Équipe Conservation KFBS / Batito-Sud",
        "Statut": "Validé (Zone tampon biodiversité)",
        "NDVI Sentinel-2": 0.86,
        "Alertes Radar RADD": "0 alerte",
        "Description": "Forêt dense sempervirente intacte au cœur de la concession 5220 (habitat Bonobos et Éléphants de forêt).",
        "Coords": [
            [-3.6100, 19.5750],
            [-3.6100, 19.6450],
            [-3.6700, 19.6450],
            [-3.6700, 19.5750],
        ],
    },
]

# Exemple de polygone en conflit (chevauchement volontaire sur Parcelle Pilote Makala Durable)
DEMO_OVERLAP_CONFLICT = {
    "Nom": "Tentative Doublon (Rejetée) — Déclaration ONG Externe",
    "Parcelle_Conflit": "Parcelle Pilote Makala Durable — Isoko / Bindja",
    "Latitude": -3.4555,
    "Longitude": 19.5695,
    "Coords": [
        [-3.4500, 19.5620],
        [-3.4500, 19.5780],
        [-3.4620, 19.5780],
        [-3.4620, 19.5620],
    ],
    "Motif": "Chevauchement géométrique détecté par Shapely sur une parcelle déjà rémunérée en PSE. Enregistrement et décaissement bloqués automatiquement.",
}

DEMO_RADAR_ALERTS = [
    {
        "ID Alerte": "RADD-2026-114",
        "Zone": "Terre Ferme Nord (Forêt Sud-Bindja)",
        "Latitude": -3.4650,
        "Longitude": 19.6050,
        "Date Détection": "2026-11-14",
        "Surface Perturbée (ha)": 0.45,
        "Confiance": "Haute (Sentinel-1 Radar)",
        "Problème Détecté": "Ouverture illégale de canopée (coupe de bois pour charbon/makala) détectée par radar en forêt dense, hors zone autorisée.",
        "Action Terrain": "Patrouille communautaire dépêchée — coupe makala stoppée avant extension vers les blocs PSE.",
    },
    {
        "ID Alerte": "RADD-2026-119",
        "Zone": "Terre Ferme Sud (Plateau Est-Yuki)",
        "Latitude": -3.9320,
        "Longitude": 19.5350,
        "Date Détection": "2026-11-28",
        "Surface Perturbée (ha)": 0.30,
        "Confiance": "Haute (Sentinel-1 Radar)",
        "Problème Détecté": "Défrichement sur brûlis agricole détecté en lisière forestière (risque de feu vers les parcelles agroforestières).",
        "Action Terrain": "Vérification terrain en cours — sensibilisation agricole et rappel des règles sans brûlis.",
    },
]

DEFAULT_BIOMETRIC_TRACKING = [
    {
        "Code Parcelle": "ISO-BE-05",
        "Activité": "Boisement bois-énergie",
        "Zone": "Nord concession",
        "Opérateur (ONG / Famille)": "ONG Forêt Verte Oshwe — Équipe Bindja",
        "Espèce principale": "Acacia auriculiformis (Bois-énergie)",
        "Date plantation": "2026-04-12",
        "Densité bois ρ (g/cm³)": 0.60,
        "Arbres plantés/ha": 1100,
        "Taux survie (%)": 91,
        "Hauteur J0 (cm)": 35,
        "Hauteur M+3 (cm)": 95,
        "Hauteur M+6 (cm)": 185,
        "Hauteur M+12 (cm)": 340,
        "DAP M+12 (cm)": 6.2,
        "Observation terrain": "Croissance rapide confirmée sur sol sablonneux dégradé (Isoko).",
    },
    {
        "Code Parcelle": "ISO-BE-06",
        "Activité": "Boisement bois-énergie",
        "Zone": "Nord concession",
        "Opérateur (ONG / Famille)": "ONG Action Climat Lukénie — Oshwe",
        "Espèce principale": "Acacia auriculiformis (Bois-énergie)",
        "Date plantation": "2026-04-25",
        "Densité bois ρ (g/cm³)": 0.60,
        "Arbres plantés/ha": 1100,
        "Taux survie (%)": 92,
        "Hauteur J0 (cm)": 32,
        "Hauteur M+3 (cm)": 90,
        "Hauteur M+6 (cm)": 178,
        "Hauteur M+12 (cm)": 325,
        "DAP M+12 (cm)": 5.9,
        "Observation terrain": "Désherbage mécanique assuré par les cultures intercalaires.",
    },
    {
        "Code Parcelle": "ISO-AGF-02",
        "Activité": "Agroforesterie",
        "Zone": "Sud concession",
        "Opérateur (ONG / Famille)": "Groupement Familial Yuki — Maman Marie K.",
        "Espèce principale": "Theobroma cacao (Cacao sous ombrage)",
        "Date plantation": "2026-05-10",
        "Densité bois ρ (g/cm³)": 0.42,
        "Arbres plantés/ha": 250,
        "Taux survie (%)": 89,
        "Hauteur J0 (cm)": 40,
        "Hauteur M+3 (cm)": 65,
        "Hauteur M+6 (cm)": 110,
        "Hauteur M+12 (cm)": 175,
        "DAP M+12 (cm)": 3.8,
        "Observation terrain": "Association réussie avec manioc et arbres d'ombrage Inga.",
    },
    {
        "Code Parcelle": "ISO-AGF-04",
        "Activité": "Agroforesterie",
        "Zone": "Nord concession",
        "Opérateur (ONG / Famille)": "Groupement Familial Nongenzale — B. Ilunga",
        "Espèce principale": "Inga edulis (Arbre d'ombrage)",
        "Date plantation": "2026-07-20",
        "Densité bois ρ (g/cm³)": 0.52,
        "Arbres plantés/ha": 250,
        "Taux survie (%)": 93,
        "Hauteur J0 (cm)": 55,
        "Hauteur M+3 (cm)": 82,
        "Hauteur M+6 (cm)": 125,
        "Hauteur M+12 (cm)": 240,
        "DAP M+12 (cm)": 5.1,
        "Observation terrain": "Bon enracinement ; entretien mécanique sans brûlis.",
    },
    {
        "Code Parcelle": "ISO-AGR-01",
        "Activité": "Agriculture libre de déforestation",
        "Zone": "Sud concession",
        "Opérateur (ONG / Famille)": "Coopérative Yuki-Ngolo — P. Kabongo",
        "Espèce principale": "Leucaena leucocephala (Haies vives)",
        "Date plantation": "2026-06-15",
        "Densité bois ρ (g/cm³)": 0.56,
        "Arbres plantés/ha": 120,
        "Taux survie (%)": 96,
        "Hauteur J0 (cm)": 20,
        "Hauteur M+3 (cm)": 78,
        "Hauteur M+6 (cm)": 150,
        "Hauteur M+12 (cm)": 220,
        "DAP M+12 (cm)": 4.4,
        "Observation terrain": "Rendement manioc +35% sans défrichement de forêt primaire.",
    },
    {
        "Code Parcelle": "ISO-RNA-07",
        "Activité": "Régénération naturelle assistée",
        "Zone": "Sud concession",
        "Opérateur (ONG / Famille)": "ONG Développement Durable Mai-Ndombe",
        "Espèce principale": "Millettia laurentii (Wenge — RNA)",
        "Date plantation": "2026-08-05",
        "Densité bois ρ (g/cm³)": 0.78,
        "Arbres plantés/ha": 400,
        "Taux survie (%)": 88,
        "Hauteur J0 (cm)": 45,
        "Hauteur M+3 (cm)": 88,
        "Hauteur M+6 (cm)": 140,
        "Hauteur M+12 (cm)": 245,
        "DAP M+12 (cm)": 5.4,
        "Observation terrain": "Dégagement des lianes effectué ; protection anti-feux active.",
    },
]

MAKALA_TRANSITION_AGR = [
    {
        "Activité de Transition (AGR)": "Fours de carbonisation améliorés (Type Casamance)",
        "Zone cible": "Nord (Oshwe, Isoko, Bindja)",
        "Période": "Années 1 à 5",
        "Impact attendu": "Rendement énergétique doublé (de 12% à 25%) → -45% de bois prélevé en forêt naturelle.",
        "Bénéficiaires": "Charbonniers locaux (ONG & familles)",
        "Statut": "Déploiement pilote",
    },
    {
        "Activité de Transition (AGR)": "Cultures vivrières intercalaires (Manioc, Arachide, Niébé)",
        "Zone cible": "Nord (inter-rangs des plantations d'Acacia)",
        "Période": "Années 1 à 3",
        "Impact attendu": "Revenu immédiat dès le 6e mois tout en assurant le désherbage naturel des jeunes arbres.",
        "Bénéficiaires": "Groupements familiaux (1/3)",
        "Statut": "Actif",
    },
    {
        "Activité de Transition (AGR)": "Apiculture forestière & Produits Forestiers Non Ligneux (PFNL)",
        "Zone cible": "Nord & Périphérie Massif Central",
        "Période": "Années 1 à 5+",
        "Impact attendu": "Valorisation directe de la forêt debout (miel, chenilles, marantacées) sans abattage.",
        "Bénéficiaires": "Associations de femmes & PA (Oshwe)",
        "Statut": "En structuration",
    },
    {
        "Activité de Transition (AGR)": "Foyers améliorés domestiques (distribution communautaire)",
        "Zone cible": "32 villages (Batito-Sud)",
        "Période": "Années 1 à 4",
        "Impact attendu": "Réduction de 35% de la consommation domestique de bois-énergie par ménage.",
        "Bénéficiaires": "Ménages ruraux",
        "Statut": "Planifié",
    },
]

DEFAULT_TEAMS_DATA = [
    {
        "Pôle": "Coordination, PSE & Logistique",
        "Fonction": "Directeur de Projet",
        "Effectif": 1,
        "Affectation": "Base Oshwe / Kinshasa",
        "Mission Principale": "Pilotage global, relations bailleurs PAY4FOREST, autorités locales et validation budgétaire.",
    },
    {
        "Pôle": "Coordination, PSE & Logistique",
        "Fonction": "Coordinateur des Opérations (Nord / Sud)",
        "Effectif": 1,
        "Affectation": "Concession 5220 (Nord & Sud)",
        "Mission Principale": "Planification hebdomadaire terrain, suivi des objectifs d'hectares et encadrement des ONG locales.",
    },
    {
        "Pôle": "Coordination, PSE & Logistique",
        "Fonction": "Responsable Administratif & Paiements PSE",
        "Effectif": 1,
        "Affectation": "Base Oshwe / Isoko",
        "Mission Principale": "Trésorerie, contrats ONG (2/3) & familles (1/3), décaissement des jalons PSE après validation MRV.",
    },
    {
        "Pôle": "Coordination, PSE & Logistique",
        "Fonction": "Technicien Logistique, Solaire & Starlink",
        "Effectif": 1,
        "Affectation": "Bases Nord & Sud",
        "Mission Principale": "Maintenance des 3 terminaux Starlink (bases solaires 48V), parc motos/4x4 et intrants pépinières.",
    },
    {
        "Pôle": "Coordination, PSE & Logistique",
        "Fonction": "Chauffeurs / Pilotes Fluviaux",
        "Effectif": 2,
        "Affectation": "Axes Lukénie & Kasai",
        "Mission Principale": "Transport des plants, équipements et équipes entre Oshwe, Isoko, Bindja et Yuki.",
    },
    {
        "Pôle": "Implémentation — Bois-Énergie & Pépinières",
        "Fonction": "Ingénieur Forestier",
        "Effectif": 1,
        "Affectation": "Nord (9 000 ha)",
        "Mission Principale": "Supervision technique des plantations d'Acacia auriculiformis et suivi phytosanitaire.",
    },
    {
        "Pôle": "Implémentation — Bois-Énergie & Pépinières",
        "Fonction": "Techniciens Pépiniéristes",
        "Effectif": 3,
        "Affectation": "Pépinière Centrale Oshwe / Isoko",
        "Mission Principale": "Production de 120 000 à 500 000 plants/an (Acacia, cacao, essences locales) et gestion de l'irrigation.",
    },
    {
        "Pôle": "Implémentation — Bois-Énergie & Pépinières",
        "Fonction": "Moniteurs Forestiers Terrain",
        "Effectif": 8,
        "Affectation": "Nord (Isoko, Bindja, Oshwe, Iyembe)",
        "Mission Principale": "Encadrement direct des équipes communautaires (ONG & familles) lors du piquetage et de la plantation.",
    },
    {
        "Pôle": "Implémentation — Agroforesterie & Agri. Durable",
        "Fonction": "Ingénieurs Agronomes",
        "Effectif": 2,
        "Affectation": "1 Sud (Yuki) / 1 Nord (Oshwe)",
        "Mission Principale": "Déploiement des systèmes cacao/palmier/manioc et itinéraires agricoles sans brûlis (15 200 ha).",
    },
    {
        "Pôle": "Implémentation — Agroforesterie & Agri. Durable",
        "Fonction": "Vulgarisateurs Agricoles",
        "Effectif": 8,
        "Affectation": "4 Sud / 4 Nord",
        "Mission Principale": "Formation des groupements familiaux aux cultures intercalaires et pratiques agricoles durables.",
    },
    {
        "Pôle": "Implémentation — RNA, Conservation & Makala",
        "Fonction": "Technicien AGR & Efficacité Énergétique",
        "Effectif": 1,
        "Affectation": "Nord & 32 villages Batito-Sud",
        "Mission Principale": "Déploiement des fours Casamance, foyers améliorés, apiculture et filières PFNL (transition Années 1–5).",
    },
    {
        "Pôle": "Implémentation — RNA, Conservation & Makala",
        "Fonction": "Écogardes / Patrouilleurs Communautaires",
        "Effectif": 8,
        "Affectation": "Massif Central & Zone RNA (Sud)",
        "Mission Principale": "Surveillance anti-feux, entretien des pare-feux RNA et intervention rapide sur alertes Radar RADD.",
    },
    {
        "Pôle": "Contrôle Indépendant (MRV & Gouvernance)",
        "Fonction": "Spécialiste SIG, Satellite & MRV",
        "Effectif": 1,
        "Affectation": "Base Isoko / Plateforme Cloud",
        "Mission Principale": "Contrôle anti-chevauchement Shapely, analyse Sentinel-1/2, allométrie Chave et al. et audits bailleurs.",
    },
    {
        "Pôle": "Contrôle Indépendant (MRV & Gouvernance)",
        "Fonction": "Agents de Vérification MRV (Indépendants)",
        "Effectif": 6,
        "Affectation": "3 Nord / 3 Sud",
        "Mission Principale": "Relevés Garmin inReach, photos Android EXIF, mesures DAP/Hauteur (PSP) et envoi via Starlink.",
    },
    {
        "Pôle": "Contrôle Indépendant (MRV & Gouvernance)",
        "Fonction": "Agents Sociaux & Fonciers (§7.1 – §7.3)",
        "Effectif": 4,
        "Affectation": "Groupement Batito-Sud (32 villages)",
        "Mission Principale": "Suivi CLIP, cartographie participative, collecte des titres coutumiers et médiation communautaire.",
    },
]

SEGREGATION_MATRIX = [
    {
        "Activité PAY4FOREST": "Pépinière & Bois-Énergie (Nord)",
        "Équipe d'Implémentation": "Ing. Forestier + Pépiniéristes + Moniteurs + ONG",
        "Équipe de Contrôle Indépendant": "Agents MRV Nord + Spécialiste SIG",
        "Preuve Obligatoire pour Déblocage PSE": "Polygone inReach (0% chevauchement Shapely) + Photos EXIF Starlink + Survie > 80% (M+6).",
    },
    {
        "Activité PAY4FOREST": "Agroforesterie & Agri. sans Déforestation",
        "Équipe d'Implémentation": "Ing. Agronomes + Vulgarisateurs + Familles",
        "Équipe de Contrôle Indépendant": "Agents MRV Sud/Nord + Agents Fonciers",
        "Preuve Obligatoire pour Déblocage PSE": "Titre coutumier (§7.3) + Photos EXIF géolocalisées + Absence de brûlis (Sentinel-2).",
    },
    {
        "Activité PAY4FOREST": "RNA & Conservation Forestière",
        "Équipe d'Implémentation": "Technicien AGR + Écogardes communautaires",
        "Équipe de Contrôle Indépendant": "Spécialiste SIG & MRV + Agents MRV",
        "Preuve Obligatoire pour Déblocage PSE": "0 alerte Radar Sentinel-1 RADD + PV patrouille + Mesures DAP/Hauteur Chave et al. (M+12).",
    },
    {
        "Activité PAY4FOREST": "Plan de Transition Makala (AGR)",
        "Équipe d'Implémentation": "Technicien AGR & Énergie",
        "Équipe de Contrôle Indépendant": "Agents Sociaux + Responsable PSE",
        "Preuve Obligatoire pour Déblocage PSE": "PV de remise des fours Casamance + Photos EXIF d'utilisation effective transmises via Starlink.",
    },
]

TIMELINE_PHASES = [
    {
        "Phase": "Phase 0 : Préparation & Gouvernance",
        "Période": "Mois 1 – 3 (T1 An 1)",
        "Début": "2026-01-01",
        "Fin": "2026-03-31",
        "Objectif Surfaces": "Installation bases",
        "Actions d'Implémentation": "Installation bases solaires + 3 terminaux Starlink ; mise en place pépinière centrale (Oshwe/Isoko) ; recrutement des 48 permanents.",
        "Actions de Contrôle MRV & PSE": "Actualisation CLIP (§7.1), cartographie participative des clans et collecte des premiers titres coutumiers (§7.3).",
    },
    {
        "Phase": "Phase 1 : Déploiement Pilote",
        "Période": "Mois 4 – 12 (An 1)",
        "Début": "2026-04-01",
        "Fin": "2026-12-31",
        "Objectif Surfaces": "5 000 ha cumulés",
        "Actions d'Implémentation": "Plantations pilotes Bois-énergie (Nord) et Agroforesterie (Sud) ; distribution des premiers fours Casamance et cultures intercalaires.",
        "Actions de Contrôle MRV & PSE": "Relevés inReach + contrôle Shapely ; Paiement Jalon 1 (30%) à J0 et Jalon 2 (30%) à M+6 sur photos EXIF Starlink.",
    },
    {
        "Phase": "Phase 2 : Passage à l'Échelle",
        "Période": "Année 2 (2027)",
        "Début": "2027-01-01",
        "Fin": "2027-12-31",
        "Objectif Surfaces": "12 000 ha cumulés",
        "Actions d'Implémentation": "Extension pépinières Nord/Sud ; déploiement massif agriculture sans brûlis (axe Kasai) et blocs agroforestiers.",
        "Actions de Contrôle MRV & PSE": "1er audit biométrique M+12 (DAP/Hauteur Chave et al.) des blocs An 1 ; Paiement Jalon 3 (40%) après validation Sentinel-1 RADD.",
    },
    {
        "Phase": "Phase 3 : Vitesse de Croisière",
        "Période": "Année 3 (2028)",
        "Début": "2028-01-01",
        "Fin": "2028-12-31",
        "Objectif Surfaces": "20 000 ha cumulés",
        "Actions d'Implémentation": "Entretien des parcelles An 1–2 ; nouvelles plantations dans les villages périphériques ; consolidation apiculture & PFNL.",
        "Actions de Contrôle MRV & PSE": "Suivi continu NDVI (gain de biomasse) et Radar RADD ; audit indépendant à mi-parcours pour les bailleurs.",
    },
    {
        "Phase": "Phase 4 : Achèvement de la Cible",
        "Période": "Année 4 (2029)",
        "Début": "2029-01-01",
        "Fin": "2029-12-31",
        "Objectif Surfaces": "25 000 ha (100%)",
        "Actions d'Implémentation": "Dernières plantations clôturant les 13 200 ha Nord et 11 800 ha Sud ; structuration logistique de la filière makala durable.",
        "Actions de Contrôle MRV & PSE": "Validation spatiale intégrale des 25 000 ha sans double comptage ; inventaire biométrique complet des parcelles permanentes (PSP).",
    },
    {
        "Phase": "Phase 5 : Autonomie & 1re Récolte",
        "Période": "Année 5+ (2030)",
        "Début": "2030-01-01",
        "Fin": "2030-12-31",
        "Objectif Surfaces": "Exploitation durable",
        "Actions d'Implémentation": "1re coupe rotative durable d'Acacia (blocs An 1) substituant le bois de forêt naturelle ; montée en production cacao/palmier (Sud).",
        "Actions de Contrôle MRV & PSE": "Transition des financements PSE vers des revenus autonomes durables ; maintien de la veille satellitaire Starlink/RADD.",
    },
]

STARLINK_HUBS = [
    {
        "Station Relais": "Hub Nord — Base Isoko / Oshwe",
        "Terminal": "Starlink Standard (Alimentation Solaire 48V)",
        "Position GPS": "-3.4350, 19.5050",
        "Statut": "En ligne (Actif)",
        "Latence (ms)": 44,
        "Débit Montant (Mbps)": 22.5,
        "Dernière Sync (UTC)": "2026-12-17 09:42:18",
        "Paquets Transmis": 184,
    },
    {
        "Station Relais": "Hub Sud — Base Yuki / Axe Kasai",
        "Terminal": "Starlink Standard (Alimentation Solaire 48V)",
        "Position GPS": "-3.9520, 19.5150",
        "Statut": "En ligne (Actif)",
        "Latence (ms)": 48,
        "Débit Montant (Mbps)": 19.8,
        "Dernière Sync (UTC)": "2026-12-17 10:15:04",
        "Paquets Transmis": 142,
    },
    {
        "Station Relais": "Kit Mobile — Équipe Inventaire & Patrouilles",
        "Terminal": "Starlink Mini (Portable sur batterie LiFePO4)",
        "Position GPS": "-3.6400, 19.6100",
        "Statut": "Veille programmée (Sync quotidienne 18h)",
        "Latence (ms)": 52,
        "Débit Montant (Mbps)": 14.2,
        "Dernière Sync (UTC)": "2026-12-16 18:03:51",
        "Paquets Transmis": 67,
    },
]


def make_sha256_short(payload_str):
    return hashlib.sha256(payload_str.encode("utf-8")).hexdigest()[:16].upper()


DEFAULT_STARLINK_LOGS = [
    {
        "Horodatage UTC": "2026-12-17 10:15:04",
        "Station Starlink": "Hub Sud — Base Yuki / Axe Kasai",
        "Type de Donnée": "Photo Android EXIF (demo_cacao_yuki.jpg)",
        "Opérateur": "Groupement Familial Yuki — Maman Marie K.",
        "Volume (Ko)": 2840,
        "Empreinte SHA-256": make_sha256_short("demo_cacao_yuki.jpg|-3.9500|19.5180|2026-12-17"),
        "Statut Traçabilité": "Enregistré & Scellé (Cloud MRV)",
    },
    {
        "Horodatage UTC": "2026-12-17 09:42:18",
        "Station Starlink": "Hub Nord — Base Isoko / Oshwe",
        "Type de Donnée": "Polygone Garmin inReach (Parcelle Pilote Makala 45,2 ha)",
        "Opérateur": "ONG Forêt Verte Oshwe — Équipe Bindja",
        "Volume (Ko)": 48,
        "Empreinte SHA-256": make_sha256_short("Makala_Bindja|45.2|-3.4520|19.5620"),
        "Statut Traçabilité": "Enregistré & Scellé (0% chevauchement)",
    },
    {
        "Horodatage UTC": "2026-12-16 18:03:51",
        "Station Starlink": "Kit Mobile — Équipe Inventaire & Patrouilles",
        "Type de Donnée": "Relevé Biométrique PSP (ISO-BE-05 : DAP 6,2 cm, H 340 cm)",
        "Opérateur": "ONG Forêt Verte Oshwe — Équipe Bindja",
        "Volume (Ko)": 112,
        "Empreinte SHA-256": make_sha256_short("ISO-BE-05|DAP6.2|H340|2026-12-16"),
        "Statut Traçabilité": "Enregistré & Scellé (Chave et al. validé)",
    },
    {
        "Horodatage UTC": "2026-12-15 16:28:10",
        "Station Starlink": "Hub Nord — Base Isoko / Oshwe",
        "Type de Donnée": "Document Gouvernance PDF (CLIP Batito-Sud §7.1)",
        "Opérateur": "Coordination Concession 5220",
        "Volume (Ko)": 1540,
        "Empreinte SHA-256": make_sha256_short("DOC-7.1-CLIP|Batito-Sud|2026-12-15"),
        "Statut Traçabilité": "Enregistré & Scellé (Coffre-Fort)",
    },
    {
        "Horodatage UTC": "2026-12-14 11:09:33",
        "Station Starlink": "Hub Sud — Base Yuki / Axe Kasai",
        "Type de Donnée": "Vérification Alerte Radar RADD-2026-119 (Patrouille)",
        "Opérateur": "Coopérative Yuki-Ngolo — P. Kabongo",
        "Volume (Ko)": 1920,
        "Empreinte SHA-256": make_sha256_short("RADD-2026-119|Yuki|2026-12-14"),
        "Statut Traçabilité": "Enregistré & Scellé (Action terrain)",
    },
]

GOVERNANCE_DATA = [
    {
        "Prérequis": "§7.1 Structuration communautaire",
        "Situation actuelle": "Concession couverte par 1 groupement : Batito-Sud (32 villages). CLIP déjà existant pour la conservation.",
        "Écart à combler": "Identifier les clans, familles, ONG (cible 2/3) et groupements familiaux (cible 1/3) souhaitant intégrer PAY4FOREST.",
        "Pièces justificatives": "Carte de St Moulin, cartes des implantations humaines KFBS, CLIP signé.",
        "Statut": "En cours (70%)",
    },
    {
        "Prérequis": "§7.3 Droits d’usage fonciers collectifs",
        "Situation actuelle": "2 niveaux : concession forestière de conservation + espaces coutumiers sous contrôle des chefs de terre.",
        "Écart à combler": "Cartographie participative et collecte des titres coutumiers papier pour chaque parcelle contractée.",
        "Pièces justificatives": "Contrat de concession forestière, titres coutumiers des participants.",
        "Statut": "En cours (45%)",
    },
    {
        "Prérequis": "§7.4 Plan d’affectation des terres",
        "Situation actuelle": "Stratification du sol disponible. Pression agricole sur brûlis au Sud (Kasai) et makala au Nord (Lukénie).",
        "Écart à combler": "Déployer bois-énergie au Nord, agroforesterie (palmier, cacao, manioc) et itinéraires durables au Sud.",
        "Pièces justificatives": "Shapefile de stratification du sol (211 283 ha SIG / 126 231 ha forêt).",
        "Statut": "Validé (85%)",
    },
]

GOVERNANCE_DOCS = [
    {
        "Référence": "DOC-7.1-CLIP",
        "Titre du Document": "Accord CLIP signé — Groupement Batito-Sud (Conservation 5220)",
        "Catégorie": "§7.1 Structuration communautaire",
        "Date": "2025-11-18",
        "Statut": "Archivé & Vérifié",
        "Contenu_Resume": (
            "PROJET ISOKO MODELE - CONCESSION 5220\n"
            "DOCUMENT : Accord de Consentement Libre, Informe et Prealable (CLIP)\n"
            "TERRITOIRE : Oshwe | SECTEUR : Lukenie | GROUPEMENT : Batito-Sud (32 villages)\n"
            "OBJET : Validation communautaire des activites de conservation et PAY4FOREST.\n"
            "STATUT : Signe par les chefs coutumiers et representants communautaires.\n"
            "[Document de demonstration pour audit investisseur]"
        ),
    },
    {
        "Référence": "DOC-7.3-FONCIER",
        "Titre du Document": "Modèle de Titre Coutumier & Contrat Individuel / Familial",
        "Catégorie": "§7.3 Droits d'usage fonciers",
        "Date": "2026-04-02",
        "Statut": "Modèle Validé",
        "Contenu_Resume": (
            "PROJET ISOKO MODELE - CONCESSION 5220\n"
            "DOCUMENT : Attestation d'Usage Foncier Coutumier (Parcelle PAY4FOREST)\n"
            "CLAUSES : Reconnaissance des limites GPS Garmin inReach par le Chef de Terre,\n"
            "engagement sans double comptage, repartition PSE par jalons (30% / 30% / 40%).\n"
            "[Modele de demonstration pour audit investisseur]"
        ),
    },
    {
        "Référence": "DOC-7.3-PV-CARTO",
        "Titre du Document": "PV de Cartographie Participative — Limites Clans & Villages",
        "Catégorie": "§7.3 Droits d'usage fonciers",
        "Date": "2026-05-14",
        "Statut": "En cours de déploiement",
        "Contenu_Resume": (
            "PROJET ISOKO MODELE - CONCESSION 5220\n"
            "DOCUMENT : Proces-Verbal de Cartographie Participative\n"
            "ZONES : Axe Nord (Oshwe, Isoko, Bindja, Nongenzale) & Axe Sud (Yuki, Yuki-Kengendu)\n"
            "REFERENCE ADMINISTRATIVE : Carte de Saint Moulin + Implantation KFBS.\n"
            "[Document de demonstration pour audit investisseur]"
        ),
    },
]


# ==============================================================================
# LIENS EXTERNES (GOOGLE MAPS & COPERNICUS SENTINEL BROWSER)
# ==============================================================================
def gmaps_link(lat, lon):
    if lat is None or lon is None:
        return ""
    return f"https://www.google.com/maps?q={lat},{lon}"


def sentinel_link(lat, lon, zoom=15):
    if lat is None or lon is None:
        return ""
    return f"https://browser.dataspace.copernicus.eu/?zoom={zoom}&lat={lat}&lng={lon}"


def gfw_link(lat, lon, zoom=13):
    """Génère un lien direct vers Global Forest Watch centré sur la coordonnée (lat, lon)."""
    if lat is None or lon is None:
        return "https://www.globalforestwatch.org/map/"
    payload = json.dumps({"center": {"lat": round(lat, 5), "lng": round(lon, 5)}, "zoom": zoom})
    b64 = base64.b64encode(payload.encode("utf-8")).decode("utf-8")
    return f"https://www.globalforestwatch.org/map/?map={b64}"


def circle_to_geojson_coords(lat, lon, radius_m=450, num_pts=28):
    """Crée un polygone circulaire circonscrit (GeoJSON [lon, lat]) autour d'un point GPS."""
    d_lat = radius_m / 111132.954
    d_lon = radius_m / (111320.0 * math.cos(math.radians(lat)))
    ring = []
    for i in range(num_pts):
        ang = 2.0 * math.pi * i / num_pts
        ring.append([round(lon + d_lon * math.cos(ang), 6), round(lat + d_lat * math.sin(ang), 6)])
    ring.append(ring[0])
    return [ring]


def latlon_poly_to_geojson_coords(coords):
    """Convertit une liste [[lat, lon], ...] en anneau GeoJSON fermé [[[lon, lat], ...]]."""
    ring = [[round(c[1], 6), round(c[0], 6)] for c in coords]
    if ring and ring[0] != ring[-1]:
        ring.append(ring[0])
    return [ring]


def build_single_geojson(name, geometry_coords, properties=None):
    fc = {
        "type": "FeatureCollection",
        "features": [
            {
                "type": "Feature",
                "properties": properties or {"name": name},
                "geometry": {"type": "Polygon", "coordinates": geometry_coords},
            }
        ],
    }
    return json.dumps(fc, ensure_ascii=False, indent=2).encode("utf-8")


def build_all_zones_geojson(inreach_records, radar_alerts, overlap_conflict):
    features = []
    for rec in inreach_records:
        if rec.get("Coords") and len(rec["Coords"]) >= 3:
            features.append({
                "type": "Feature",
                "properties": {"name": rec["Nom"], "type": rec["Activité"], "surface_ha": rec["Surface (ha)"]},
                "geometry": {"type": "Polygon", "coordinates": latlon_poly_to_geojson_coords(rec["Coords"])},
            })
    for al in radar_alerts:
        features.append({
            "type": "Feature",
            "properties": {"name": f"ALERTE {al['ID Alerte']} - {al['Zone']}", "type": "Alerte Radar RADD"},
            "geometry": {"type": "Polygon", "coordinates": circle_to_geojson_coords(al["Latitude"], al["Longitude"], radius_m=450)},
        })
    features.append({
        "type": "Feature",
        "properties": {"name": overlap_conflict["Nom"], "type": "Chevauchement Bloqué"},
        "geometry": {"type": "Polygon", "coordinates": latlon_poly_to_geojson_coords(overlap_conflict["Coords"])},
    })
    return json.dumps({"type": "FeatureCollection", "features": features}, ensure_ascii=False, indent=2).encode("utf-8")


# ==============================================================================
# CALCULATEUR ALLOMÉTRIQUE EXACT — CHAVE ET AL. (2014) (IPCC TIER 3)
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
    agb_tree_list, agb_ha_list, bgb_ha_list, co2_ha_list = [], [], [], []
    for _, row in df.iterrows():
        h_m = float(row["Hauteur M+12 (cm)"]) / 100.0
        agb_t, agb_h, bgb_h, co2_h = compute_chave_allometry(
            rho_g_cm3=float(row["Densité bois ρ (g/cm³)"]),
            dap_cm=float(row["DAP M+12 (cm)"]),
            height_m=h_m,
            trees_per_ha=float(row["Arbres plantés/ha"]),
            survival_pct=float(row["Taux survie (%)"]),
        )
        agb_tree_list.append(agb_t)
        agb_ha_list.append(agb_h)
        bgb_ha_list.append(bgb_h)
        co2_ha_list.append(co2_h)
    df["AGB/arbre (kg)"] = agb_tree_list
    df["AGB (t/ha)"] = agb_ha_list
    df["BGB Racines (t/ha)"] = bgb_ha_list
    df["Stock Mesuré (tCO2e/ha)"] = co2_ha_list
    return df


# ==============================================================================
# GÉNÉRATEUR D'IMAGES DE DÉMONSTRATION (PREUVES TERRAIN FICTIVES)
# ==============================================================================
@st.cache_data
def generate_demo_photo_bytes(title, subtitle, gps_text, date_text, theme="nursery"):
    w, h = 640, 400
    img = Image.new("RGB", (w, h), color=(30, 60, 40))
    draw = ImageDraw.Draw(img)

    if theme == "nursery":
        sky, ground, accent = (135, 195, 235), (92, 64, 51), (46, 125, 50)
    elif theme == "agro":
        sky, ground, accent = (145, 205, 230), (105, 82, 48), (27, 94, 32)
    elif theme == "agri":
        sky, ground, accent = (160, 210, 240), (130, 95, 55), (156, 204, 101)
    else:
        sky, ground, accent = (130, 185, 220), (65, 95, 50), (56, 142, 60)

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

    draw.rectangle([0, 0, w, 44], fill=(15, 45, 25))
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
# CONTRÔLE MATHÉMATIQUE SANS DOUBLE COMPTAGE (SHAPELY)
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
                    inter_area = new_poly.intersection(ex_poly).area
                    overlap_pct = round((inter_area / new_poly.area) * 100.0, 2)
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
        st.session_state.current_page = st.session_state.get("current_page", "dashboard")
        st.session_state.map_center = [-3.68, 19.58]
        st.session_state.map_zoom = 9
        st.session_state.map_focus_label = "Vue globale — Concession 5220 - Isoko"
        st.session_state.activities_df = pd.DataFrame(DEFAULT_ACTIVITIES)
        st.session_state.inreach_records = list(DEMO_INREACH_POINTS)
        st.session_state.biometric_df = pd.DataFrame(DEFAULT_BIOMETRIC_TRACKING)
        st.session_state.teams_df = pd.DataFrame(DEFAULT_TEAMS_DATA)
        st.session_state.gov_docs = list(GOVERNANCE_DOCS)
        st.session_state.starlink_logs = list(DEFAULT_STARLINK_LOGS)
        st.session_state.photo_records = [
            {
                "Fichier": "demo_pepiniere_oshwe.jpg",
                "Activité": "Pépinière communautaire (Bois-énergie / Agroforesterie)",
                "Opérateur": "ONG Forêt Verte Oshwe — Jean-Paul M.",
                "Espèce": "Acacia auriculiformis (H: 38 cm à M+3)",
                "Latitude": -3.4335,
                "Longitude": 19.5080,
                "Date EXIF": "2026-07-05 08:55:14",
                "Appareil": "Samsung Galaxy XCover6 Pro (Démo)",
                "Statut": "Preuve Géolocalisée Validée",
                "Commentaire": "Pépinière communautaire (terre ferme) : 120 000 plants prêts.",
                "Lien Carte": gmaps_link(-3.4335, 19.5080),
                "ImageBytes": generate_demo_photo_bytes(
                    "PEPINIERE OSHWE / ISOKO (NORD)",
                    "Operateur: Jean-Paul M. | Acacia (38 cm)",
                    "-3.4335, 19.5080",
                    "2026-07-05 08:55",
                    "nursery",
                ),
            },
            {
                "Fichier": "demo_cacao_yuki.jpg",
                "Activité": "Agroforesterie",
                "Opérateur": "Groupement Familial Yuki — Maman Marie K.",
                "Espèce": "Theobroma cacao (H: 110 cm à M+6)",
                "Latitude": -3.9500,
                "Longitude": 19.5180,
                "Date EXIF": "2026-11-10 14:15:33",
                "Appareil": "Android Rugged Field (Démo)",
                "Statut": "Preuve Géolocalisée Validée",
                "Commentaire": "Parcelle agroforestière manioc-cacao sous ombrage (Sud).",
                "Lien Carte": gmaps_link(-3.9500, 19.5180),
                "ImageBytes": generate_demo_photo_bytes(
                    "AGROFORESTERIE YUKI (SUD)",
                    "Operateur: Maman Marie K. | Cacao (110 cm)",
                    "-3.9500, 19.5180",
                    "2026-11-10 14:15",
                    "agro",
                ),
            },
            {
                "Fichier": "demo_agri_durable_yuki.jpg",
                "Activité": "Agriculture libre de déforestation",
                "Opérateur": "Coopérative Yuki-Ngolo — P. Kabongo",
                "Espèce": "Manioc + Leucaena (H: 150 cm à M+6)",
                "Latitude": -3.9260,
                "Longitude": 19.4780,
                "Date EXIF": "2026-12-01 10:22:08",
                "Appareil": "Samsung Galaxy A55 (Démo)",
                "Statut": "Preuve Géolocalisée Validée",
                "Commentaire": "Culture stabilisée sans brûlis sur plateau (Est Yuki).",
                "Lien Carte": gmaps_link(-3.9260, 19.4780),
                "ImageBytes": generate_demo_photo_bytes(
                    "AGRICULTURE SANS BRULIS (SUD)",
                    "Operateur: P. Kabongo | Manioc + Haies vives",
                    "-3.9260, 19.4780",
                    "2026-12-01 10:22",
                    "agri",
                ),
            },
            {
                "Fichier": "demo_rna_yuki_kengendu.jpg",
                "Activité": "Régénération naturelle assistée",
                "Opérateur": "ONG Développement Durable Mai-Ndombe",
                "Espèce": "Millettia laurentii / Wenge (H: 88 cm à M+3)",
                "Latitude": -3.8880,
                "Longitude": 19.5230,
                "Date EXIF": "2026-11-08 15:40:19",
                "Appareil": "Xiaomi Redmi Note 13 (Démo)",
                "Statut": "Preuve Géolocalisée Validée",
                "Commentaire": "Suivi de la repousse forestière naturelle à Yuki-Kengendu.",
                "Lien Carte": gmaps_link(-3.8880, 19.5230),
                "ImageBytes": generate_demo_photo_bytes(
                    "REGENERATION NATURELLE (RNA)",
                    "Operateur: ONG Mai-Ndombe | Wenge (88 cm)",
                    "-3.8880, 19.5230",
                    "2026-11-08 15:40",
                    "rna",
                ),
            },
        ]


init_session()


# ==============================================================================
# FONCTIONS UTILITAIRES (EXIF ANDROID, GARMIN INREACH, SURFACE HA, EXCEL PRO)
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
    if lat is None or lon is None:
        return False
    return (
        BOUNDS["lat_min"] <= lat <= BOUNDS["lat_max"]
        and BOUNDS["lon_min"] <= lon <= BOUNDS["lon_max"]
    )


def polygon_area_ha(coords):
    if len(coords) < 3:
        return 0.0
    lat0 = sum(c[0] for c in coords) / len(coords)
    m_per_deg_lat = 111132.954
    m_per_deg_lon = 111320.0 * math.cos(math.radians(lat0))
    pts = [(c[1] * m_per_deg_lon, c[0] * m_per_deg_lat) for c in coords]
    area_m2 = 0.0
    for i in range(len(pts)):
        x1, y1 = pts[i]
        x2, y2 = pts[(i + 1) % len(pts)]
        area_m2 += x1 * y2 - x2 * y1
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


def style_worksheet(
    ws,
    title_text,
    title_note=None,
    header_color="1B5E20",
    add_totals=False,
    numeric_cols=None,
    header_notes=None,
    link_cols=None,
):
    """
    Formate un onglet Excel avec :
    - Titre principal centré + commentaire explicatif sur la cellule A1
    - Toutes les données centrées horizontalement et verticalement (wrap_text=True)
    - Liens hypertextes cliquables (Google Maps / Copernicus Sentinel)
    - Notes explicatives dans les en-têtes et ligne TOTAL dynamique
    """
    ws.insert_rows(1, 2)
    max_col = ws.max_column
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    title_cell = ws.cell(row=1, column=1, value=title_text)
    title_cell.font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    title_cell.fill = PatternFill(start_color="0D3B1E", end_color="0D3B1E", fill_type="solid")
    title_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if title_note:
        t_comment = Comment(title_note, "Projet Isoko Modèle")
        t_comment.width = 420
        t_comment.height = 120
        title_cell.comment = t_comment
    ws.row_dimensions[1].height = 34
    ws.row_dimensions[2].height = 8

    header_fill = PatternFill(start_color=header_color, end_color=header_color, fill_type="solid")
    zebra_fill = PatternFill(start_color="F1F8E9", end_color="F1F8E9", fill_type="solid")
    total_fill = PatternFill(start_color="DCEDC8", end_color="DCEDC8", fill_type="solid")
    thin_side = Side(style="thin", color="CFD8DC")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    header_row = 3
    ws.row_dimensions[header_row].height = 34
    link_col_map = {}

    for col in range(1, max_col + 1):
        cell = ws.cell(row=header_row, column=col)
        h_text = str(cell.value or "")
        cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

        if link_cols and h_text in link_cols:
            link_col_map[col] = link_cols[h_text]

        if header_notes:
            for key_prefix, note_text in header_notes.items():
                if h_text.startswith(key_prefix):
                    comment = Comment(note_text, "Projet Isoko Modèle")
                    comment.width = 360
                    comment.height = 125
                    cell.comment = comment
                    break

    data_end_row = ws.max_row
    for row in range(header_row + 1, data_end_row + 1):
        max_lines = 1
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)
            cell.font = Font(name="Calibri", size=10, color="212121")
            cell.border = border
            if row % 2 == 0:
                cell.fill = zebra_fill

            # Tout centrer au milieu (horizontal & vertical)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            if col in link_col_map and cell.value and str(cell.value).startswith("http"):
                url = str(cell.value)
                cell.value = link_col_map[col]
                cell.hyperlink = url
                cell.font = Font(name="Calibri", size=10, color="0563C1", underline="single")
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
                if text_len > 42:
                    max_lines = max(max_lines, math.ceil(text_len / 40))

        ws.row_dimensions[row].height = max(28, min(max_lines * 16 + 10, 88))

    if add_totals and numeric_cols:
        tot_row = data_end_row + 1
        ws.row_dimensions[tot_row].height = 28
        tot_lbl = ws.cell(row=tot_row, column=1, value="TOTAL")
        tot_lbl.font = Font(name="Calibri", size=11, bold=True)
        tot_lbl.alignment = Alignment(horizontal="center", vertical="center")
        for col in range(1, max_col + 1):
            c = ws.cell(row=tot_row, column=col)
            c.fill = total_fill
            c.border = border
            c.alignment = Alignment(horizontal="center", vertical="center")
            if col in numeric_cols:
                col_letter = get_column_letter(col)
                c.value = f"=SUM({col_letter}{header_row+1}:{col_letter}{data_end_row})"
                c.font = Font(name="Calibri", size=11, bold=True)
                header_val = str(ws.cell(row=header_row, column=col).value or "")
                c.number_format = '#,##0 "USD"' if ("$" in header_val or "USD" in header_val) else "#,##0"

    for col in range(1, max_col + 1):
        col_letter = get_column_letter(col)
        max_len = 0
        for row in range(header_row, ws.max_row + 1):
            val = ws.cell(row=row, column=col).value
            if val is not None and not str(val).startswith("="):
                max_len = max(max_len, len(str(val)))
        ws.column_dimensions[col_letter].width = min(max(max_len + 5, 16), 44)

    ws.freeze_panes = f"A{header_row + 1}"


def build_activities_excel(df_act, taux_realisation, horizon_ans, allocation_pse, part_ong, buffer_pct):
    """Génère un fichier Excel (.xlsx) propre et explicite pour le Tableau des Activités (remplace le CSV)."""
    output = io.BytesIO()
    df_s = pd.DataFrame()
    df_s["ID"] = df_act["ID"]
    df_s["Activité PAY4FOREST"] = df_act["Activité PAY4FOREST"]
    df_s["Zone Géographique"] = df_act["Zone"]
    df_s["Villages Ciblés"] = df_act["Villages"]
    df_s["Date Lancement (T0)"] = df_act["Date début"]
    df_s["Surface Cible Totale (ha)"] = df_act["Superficie cible (ha)"]
    df_s["Surface Validée Terrain (ha)"] = df_act["Superficie validée (ha)"]
    df_s["Avancement Terrain (%)"] = [
        (v / c) if c > 0 else 0.0
        for v, c in zip(df_act["Superficie validée (ha)"], df_act["Superficie cible (ha)"])
    ]
    df_s[f"Surface Simulée ({taux_realisation}%) (ha)"] = (
        df_act["Superficie cible (ha)"] * (taux_realisation / 100.0)
    )
    df_s["Facteur Carbone (tCO2e/ha/an)"] = df_act["Facteur CO2 (tCO2e/ha/an)"]
    df_s[f"CO2 Net Annuel (-{buffer_pct}% buffer)"] = (
        df_s[f"Surface Simulée ({taux_realisation}%) (ha)"]
        * df_act["Facteur CO2 (tCO2e/ha/an)"]
        * (1 - buffer_pct / 100.0)
    )
    df_s[f"CO2 Net Cumulé {horizon_ans} ans (tCO2e)"] = (
        df_s[f"CO2 Net Annuel (-{buffer_pct}% buffer)"] * horizon_ans
    )
    df_s[f"Rémunération PSE Totale ({allocation_pse} USD/ha)"] = (
        df_s[f"Surface Simulée ({taux_realisation}%) (ha)"] * allocation_pse
    )
    df_s[f"Part ONG ({part_ong}%) (USD)"] = (
        df_s[f"Rémunération PSE Totale ({allocation_pse} USD/ha)"] * (part_ong / 100.0)
    )
    df_s[f"Part Familles ({100 - part_ong}%) (USD)"] = (
        df_s[f"Rémunération PSE Totale ({allocation_pse} USD/ha)"] * ((100 - part_ong) / 100.0)
    )
    df_s["Arbres & Plants Estimés"] = (
        df_s[f"Surface Simulée ({taux_realisation}%) (ha)"] * df_act["Arbres/ha"]
    ).astype(int)

    notes_act = {
        "Surface Cible": "Objectif contractuel global sans double comptage (total 25 000 ha).",
        "Surface Validée": "Hectares déjà relevés au Garmin inReach et validés sans chevauchement.",
        "Avancement Terrain": "Ratio Surface Validée / Surface Cible.",
        "Surface Simulée": f"Surface projetée selon le curseur de réalisation ({taux_realisation}%).",
        "Facteur Carbone": "Taux moyen de séquestration/évitement (tCO2e/ha/an) — référence Bassin du Congo.",
        "CO2 Net Annuel": f"Impact climatique physique annuel net après déduction du buffer de {buffer_pct}%.",
        "CO2 Net Cumulé": f"Impact climatique physique net cumulé sur {horizon_ans} ans.",
        "Rémunération PSE": f"Enveloppe totale PSE destinée aux communautés ({allocation_pse} USD/ha).",
        "Part ONG": f"Montant direct destiné aux ONG locales partenaires ({part_ong}%).",
        "Part Familles": f"Montant direct destiné aux groupements familiaux ({100 - part_ong}%).",
    }

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_s.to_excel(writer, sheet_name="Synthese_Activites_PSE", index=False)
        style_worksheet(
            writer.sheets["Synthese_Activites_PSE"],
            f"PROJET ISOKO MODÈLE (5220) — TABLEAU SYNTHÉTIQUE DES ACTIVITÉS, CLIMAT & PSE ({allocation_pse} USD/ha)",
            title_note=(
                "OBJECTIF DE CET ONGLET :\n"
                "Synthèse complète et directement lisible de la planification des 25 000 ha, "
                "de l'avancement terrain, de l'impact climatique physique (tCO2e net) et de la "
                "rémunération PSE ventilée entre ONG locales et groupements familiaux."
            ),
            header_color="1B5E20",
            add_totals=True,
            numeric_cols=[6, 7, 9, 11, 12, 13, 14, 15, 16],
            header_notes=notes_act,
        )

    output.seek(0)
    return output


def build_excel_export(
    df_act,
    inreach_list,
    photo_list,
    bio_df,
    starlink_logs,
    teams_df,
    horizon_ans,
    allocation_pse,
    part_ong,
    buffer_pct,
):
    output = io.BytesIO()
    df_export = df_act.copy()
    df_export["CO2 net annuel (tCO2e/an)"] = (
        df_export["Superficie cible (ha)"]
        * df_export["Facteur CO2 (tCO2e/ha/an)"]
        * (1 - buffer_pct / 100.0)
    )
    df_export[f"CO2 net cumulé {horizon_ans} ans (tCO2e)"] = (
        df_export["CO2 net annuel (tCO2e/an)"] * horizon_ans
    )
    df_export[f"Rémunération PSE Totale ({allocation_pse} USD/ha)"] = (
        df_export["Superficie cible (ha)"] * allocation_pse
    )
    df_export[f"Part ONG ({part_ong}%) (USD)"] = (
        df_export[f"Rémunération PSE Totale ({allocation_pse} USD/ha)"] * (part_ong / 100.0)
    )
    df_export[f"Part Familles ({100 - part_ong}%) (USD)"] = (
        df_export[f"Rémunération PSE Totale ({allocation_pse} USD/ha)"] * ((100 - part_ong) / 100.0)
    )

    df_bio_enriched = enrich_biometric_df(bio_df)

    df_inreach = pd.DataFrame(
        [{k: v for k, v in r.items() if k != "Coords"} for r in inreach_list]
    )
    df_inreach["Lien Google Maps"] = [gmaps_link(r.get("Latitude"), r.get("Longitude")) for r in inreach_list]
    df_inreach["Lien Sentinel (Copernicus)"] = [sentinel_link(r.get("Latitude"), r.get("Longitude")) for r in inreach_list]

    df_photos = pd.DataFrame(
        [{k: v for k, v in p.items() if k != "ImageBytes"} for p in photo_list]
    )
    df_starlink = pd.DataFrame(starlink_logs)
    df_gov = pd.DataFrame(GOVERNANCE_DATA)
    df_agr = pd.DataFrame(MAKALA_TRANSITION_AGR)
    df_timeline = pd.DataFrame(TIMELINE_PHASES).drop(columns=["Début", "Fin"])

    notes_activites = {
        "Date début": "Date officielle de lancement (T0) servant de référence pour le suivi biométrique et les jalons PSE.",
        "Facteur CO2": "Taux moyen (tCO2e/ha/an) basé sur les références REDD+ Bassin du Congo et Chave et al. (2014).",
        "Arbres/ha": "Densité cible moyenne de plantation ou de régénération par hectare.",
        "CO2 net annuel": f"Impact climatique physique annuel net après déduction du Buffer de {buffer_pct}%.",
        "CO2 net cumulé": f"Impact climatique physique net cumulé sur {horizon_ans} ans (tCO2e).",
        "Rémunération PSE": f"Enveloppe totale PSE destinée aux populations locales ({allocation_pse} USD/ha).",
        "Part ONG": f"Part directe versée aux ONG locales partenaires ({part_ong}%).",
        "Part Familles": f"Part directe versée aux groupements familiaux ({100 - part_ong}%).",
    }

    notes_biometrie = {
        "Densité bois ρ": "Densité basale du bois sec (g/cm3) — Global Wood Density Database.",
        "DAP M+12": "Diamètre à Hauteur de Poitrine (1,30 m) mesuré en cm à M+12.",
        "AGB/arbre": "Biomasse aérienne par arbre (kg) — Chave et al. (2014) : 0.0673 * (ρ * DAP² * H)^0.976.",
        "AGB (t/ha)": "Biomasse aérienne extrapolée à l'hectare selon le taux de survie constaté.",
        "BGB Racines": "Biomasse souterraine (racines) estimée selon le ratio GIEC (0.24 × AGB).",
        "Stock Mesuré": "Stock exact de carbone (tCO2e/ha) = (AGB + BGB) × 0.47 × (44/12).",
    }

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_export.to_excel(writer, sheet_name="Activites_PAY4FOREST", index=False)
        df_bio_enriched.to_excel(writer, sheet_name="Suivi_Croissance_Terrain", index=False)
        df_inreach.to_excel(writer, sheet_name="Preuves_Garmin_inReach", index=False)
        df_photos.to_excel(writer, sheet_name="Preuves_Photos_EXIF", index=False)
        df_starlink.to_excel(writer, sheet_name="Journal_Starlink_Tracabilite", index=False)
        teams_df.to_excel(writer, sheet_name="Equipes_Effectifs", index=False)
        df_timeline.to_excel(writer, sheet_name="Calendrier_5_Ans", index=False)
        df_agr.to_excel(writer, sheet_name="Transition_Makala_AGR", index=False)
        df_gov.to_excel(writer, sheet_name="Gouvernance_Prerequis", index=False)

        style_worksheet(
            writer.sheets["Activites_PAY4FOREST"],
            f"PROJET ISOKO MODÈLE (5220) — SYNTHÈSE PAY4FOREST & RÉMUNÉRATION PSE ({allocation_pse} USD/ha)",
            title_note=(
                "SIGNIFICATION DE L'ONGLET :\n"
                "Planification des 25 000 ha par activité PAY4FOREST, calcul de l'impact climatique physique net "
                "(tCO2e) et ventilation de la rémunération PSE entre ONG locales et groupements familiaux."
            ),
            header_color="1B5E20",
            add_totals=True,
            numeric_cols=[6, 7, 10, 11, 12, 13, 14],
            header_notes=notes_activites,
        )
        style_worksheet(
            writer.sheets["Suivi_Croissance_Terrain"],
            "PROJET ISOKO MODÈLE — SUIVI BIOMÉTRIQUE & CALCUL ALLOMÉTRIQUE EXACT (CHAVE ET AL., 2014)",
            title_note=(
                "SIGNIFICATION DE L'ONGLET :\n"
                "Registre des parcelles permanentes (PSP) mesurant la croissance réelle (Hauteur, DAP, Survie) "
                "et calculant le stock exact de carbone (IPCC Tier 3) via l'équation de Chave et al. (2014)."
            ),
            header_color="2E7D32",
            header_notes=notes_biometrie,
        )
        style_worksheet(
            writer.sheets["Preuves_Garmin_inReach"],
            "PROJET ISOKO MODÈLE — PARCELLES GARMIN INREACH & CONTRÔLE SATELLITE (SHAPELY 0% CHEVAUCHEMENT)",
            title_note=(
                "SIGNIFICATION DE L'ONGLET :\n"
                "Inventaire géoréférencé des polygones relevés au Garmin inReach, validés sans chevauchement "
                "géométrique (Shapely), avec liens directs vers Google Maps et Copernicus Sentinel-1/2."
            ),
            header_color="0277BD",
            add_totals=True,
            numeric_cols=[7],
            link_cols={
                "Lien Google Maps": "📍 Ouvrir Google Maps",
                "Lien Sentinel (Copernicus)": "🛰️ Ouvrir Copernicus Sentinel",
            },
        )
        style_worksheet(
            writer.sheets["Preuves_Photos_EXIF"],
            "PROJET ISOKO MODÈLE — JOURNAL DES PREUVES PHOTOGRAPHIQUES ANDROID (EXIF GPS)",
            title_note=(
                "SIGNIFICATION DE L'ONGLET :\n"
                "Registre des photographies terrain prises sur Android avec extraction automatique des métadonnées "
                "EXIF (coordonnées GPS, date/heure exacte et modèle d'appareil) pour audit des jalons PSE."
            ),
            header_color="2E7D32",
            link_cols={"Lien Carte": "📍 Ouvrir Google Maps"},
        )
        style_worksheet(
            writer.sheets["Journal_Starlink_Tracabilite"],
            "PROJET ISOKO MODÈLE — JOURNAL DES TRANSMISSIONS SATELLITAIRES STARLINK (EMPREINTES SHA-256)",
            title_note=(
                "SIGNIFICATION DE L'ONGLET :\n"
                "Historique horodaté (UTC) de chaque transfert de preuves terrain effectué depuis les stations "
                "solaires Starlink (Oshwe, Isoko, Yuki), scellé par empreinte cryptographique SHA-256."
            ),
            header_color="1565C0",
        )
        style_worksheet(
            writer.sheets["Equipes_Effectifs"],
            "PROJET ISOKO MODÈLE — ORGANIGRAMME & EFFECTIFS (SÉGRÉGATION IMPLÉMENTATION / MRV)",
            title_note=(
                "SIGNIFICATION DE L'ONGLET :\n"
                "Dimensionnement des 48 agents permanents déployés sur les pôles Nord et Sud, garantissant "
                "la séparation stricte entre l'équipe d'implémentation et l'équipe de contrôle indépendant MRV."
            ),
            header_color="37474F",
            add_totals=True,
            numeric_cols=[3],
        )
        style_worksheet(
            writer.sheets["Calendrier_5_Ans"],
            "PROJET ISOKO MODÈLE — CHRONOGRAMME OPÉRATIONNEL & CONTRÔLE MRV (5 ANS)",
            title_note=(
                "SIGNIFICATION DE L'ONGLET :\n"
                "Phasage pluriannuel (2026–2030) de la montée en puissance de 0 à 25 000 ha, synchronisant "
                "les actions terrain, les audits biométriques et les décaissements PSE jusqu'à la 1re récolte."
            ),
            header_color="00695C",
        )
        style_worksheet(
            writer.sheets["Transition_Makala_AGR"],
            "PROJET ISOKO MODÈLE — PLAN DE TRANSITION MAKALA & AGR (ANNÉES 1 À 5)",
            title_note=(
                "SIGNIFICATION DE L'ONGLET :\n"
                "Activités Génératrices de Revenus (AGR) et fours améliorés Casamance sécurisant les revenus "
                "des communautés du Nord durant les 4 à 6 années de croissance des plantations d'Acacia."
            ),
            header_color="E65100",
        )
        style_worksheet(
            writer.sheets["Gouvernance_Prerequis"],
            "PROJET ISOKO MODÈLE — MATRICE DE GOUVERNANCE & PRÉREQUIS (§7.1 – §7.4)",
            title_note=(
                "SIGNIFICATION DE L'ONGLET :\n"
                "Suivi des prérequis sociaux et fonciers PAY4FOREST : structuration communautaire (§7.1 CLIP "
                "Batito-Sud), titres coutumiers (§7.3) et plan d'affectation des terres (§7.4)."
            ),
            header_color="455A64",
        )

    output.seek(0)
    return output


# ==============================================================================
# BARRE LATÉRALE (NAVIGATION + SIMULATEUR PSE & IMPACT CLIMATIQUE)
# ==============================================================================
MENU_ITEMS = [
    (
        "dashboard",
        "📊 Tableau de Bord & Rémunération PSE",
        "Vue bailleur : 25 000 ha, rémunération directe PSE aux populations (ONG + familles), impact tCO₂e et coût-efficacité.",
    ),
    (
        "map",
        "🗺️ SIG, inReach & Radar Satellite",
        "Carte Concession 5220 avec triangulation terrain/satellite, exemple de chevauchement bloqué, zoom alertes RADD et liens Copernicus Sentinel.",
    ),
    (
        "activities",
        "📋 Activités, Biométrie & Allométrie",
        "Ventilation 25 000 ha, calculatrice allométrique exacte Chave et al. (DAP, Hauteur, ρ) et plan de transition Makala.",
    ),
    (
        "pse",
        "💶 Paiements PSE par Jalons",
        "Simulateur dynamique de décaissement basé sur les résultats (jalons J0, M+6, M+12) pour ONG et groupements familiaux.",
    ),
    (
        "teams",
        "👥 Équipes & Calendrier (5 ans)",
        "Constitution des équipes (48 permanents + opérateurs locaux), ségrégation Implémentation/MRV et chronogramme pluriannuel.",
    ),
    (
        "starlink",
        "📡 Transmission Starlink & Traçabilité",
        "Architecture satellitaire Starlink en zones blanches (Oshwe, Isoko, Yuki) et registre horodaté SHA-256 de chaque preuve terrain.",
    ),
    (
        "field",
        "📸 Collecte Terrain (Anti-Chevauchement)",
        "Import Garmin inReach avec contrôle mathématique Shapely (blocage si chevauchement > 0%) et upload photos Android EXIF.",
    ),
    (
        "governance",
        "📑 Gouvernance, Coffre-Fort & Export",
        "Matrice §7.1–§7.4, coffre-fort documentaire (CLIP, titres coutumiers) et exports Excel formatés (9 onglets + Synthèse).",
    ),
]

with st.sidebar:
    st.title("🌳 Projet Isoko Modèle")
    st.caption("Concession 5220 — MRV & PSE (v3.8)")
    st.markdown("---")
    st.markdown("**Navigation** *(survolez un menu pour l'aide)*")

    for key, label, tooltip in MENU_ITEMS:
        btn_type = "primary" if st.session_state.current_page == key else "secondary"
        if st.button(label, key=f"nav_{key}", use_container_width=True, type=btn_type, help=tooltip):
            st.session_state.current_page = key
            st.rerun()

    st.markdown("---")
    st.subheader("⚙️ Paramètres Dynamiques (PSE & Climat)")
    taux_realisation = st.slider(
        "Taux de réalisation simulé (%)",
        10,
        100,
        100,
        step=5,
        help="Pourcentage d'atteinte de la cible des 25 000 ha.",
    )
    allocation_pse = st.slider(
        "Allocation PSE populations (USD / ha)",
        50,
        500,
        150,
        step=10,
        help="Rémunération directe versée aux communautés (ONG + familles) par hectare vérifié.",
    )
    part_ong = st.slider(
        "Répartition PSE — Part ONG (%)",
        0,
        100,
        67,
        help="Ventilation cible : 2/3 ONG locales, 1/3 groupements familiaux.",
    )
    st.caption(f"ONG : **{part_ong}%** | Groupements familiaux : **{100 - part_ong}%**")

    buffer_pct = st.slider(
        "Buffer de Risque Climatique (%)",
        10,
        30,
        20,
        step=5,
        help="Réserve de sécurité standard (15–20%) appliquée aux volumes physiques tCO₂e.",
    )
    horizon_ans = st.slider(
        "Horizon d'impact climatique (années)",
        1,
        20,
        10,
        help="Durée de suivi des tonnes de CO₂e séquestrées ou évitées.",
    )

    st.markdown("---")
    if st.button("🔄 Réinitialiser la session démo", use_container_width=True):
        st.session_state.clear()
        st.rerun()

page = st.session_state.current_page

# ==============================================================================
# CALCULS GLOBAUX (IMPACT PHYSIQUE CO2 & RÉMUNÉRATION PSE POPULATIONS)
# ==============================================================================
df_act = st.session_state.activities_df.copy()
df_act["Surface simulée (ha)"] = df_act["Superficie cible (ha)"] * (taux_realisation / 100.0)
df_act["CO2 brut annuel (tCO2e/an)"] = (
    df_act["Surface simulée (ha)"] * df_act["Facteur CO2 (tCO2e/ha/an)"]
)
df_act["CO2 net annuel (tCO2e/an)"] = df_act["CO2 brut annuel (tCO2e/an)"] * (1 - buffer_pct / 100.0)
df_act["CO2 net cumulé (tCO2e)"] = df_act["CO2 net annuel (tCO2e/an)"] * horizon_ans
df_act["Rémunération PSE (USD)"] = df_act["Surface simulée (ha)"] * allocation_pse
df_act["Arbres estimés"] = (df_act["Surface simulée (ha)"] * df_act["Arbres/ha"]).astype(int)

total_cible = df_act["Superficie cible (ha)"].sum()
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
# PAGE 1 : TABLEAU DE BORD & RÉMUNÉRATION PSE POPULATIONS
# ==============================================================================
if page == "dashboard":
    st.title("Projet Isoko Modèle — Tableau de Bord Bailleur & Impact PSE")
    st.markdown(
        "**Système MRV Audit-Ready (Tier 3)** orienté **Paiements pour Services Environnementaux (PSE)** "
        "sur la Concession 5220 - Isoko : financement direct aux communautés locales conditionné aux preuves "
        "terrain transmises via **Starlink** et vérifiées par **Sentinel-1/2**."
    )

    c1, c2, c3, c4 = st.columns(4)
    c1.metric(
        "Superficie Simulée (0% chevauchement)",
        f"{total_simule:,.0f} ha".replace(",", " "),
        f"{total_valide:,.0f} ha déjà validés terrain".replace(",", " "),
    )
    c2.metric(
        "Rémunération PSE Communautés",
        f"{pse_total_simule:,.0f} USD".replace(",", " "),
        f"{pse_total_valide:,.0f} USD engagés ({total_valide:,.0f} ha)".replace(",", " "),
    )
    c3.metric(
        f"Impact Climatique Net ({horizon_ans} ans)",
        f"{total_co2_net_cumul:,.0f} tCO₂e".replace(",", " "),
        f"-{buffer_pct}% buffer ({total_buffer_cumul:,.0f} t réservées)".replace(",", " "),
    )
    c4.metric(
        "Coût-Efficacité Climatique (PSE)",
        f"{cout_par_tco2:.2f} USD / tCO₂e",
        f"Base : {allocation_pse} USD / ha",
    )

    st.markdown("---")
    st.subheader("Répartition Directe de la Rémunération PSE aux Populations Locales")
    p1, p2, p3 = st.columns(3)
    p1.metric(
        f"Part ONG Locales ({part_ong}%)",
        f"{pse_ong_simule:,.0f} USD".replace(",", " "),
        f"{pse_total_valide * (part_ong / 100.0):,.0f} USD sur surfaces validées".replace(",", " "),
    )
    p2.metric(
        f"Part Groupements Familiaux ({100 - part_ong}%)",
        f"{pse_fam_simule:,.0f} USD".replace(",", " "),
        f"{pse_total_valide * ((100 - part_ong) / 100.0):,.0f} USD sur surfaces validées".replace(",", " "),
    )
    p3.metric(
        "Arbres & Plants Mobilisés",
        f"{total_arbres:,.0f}".replace(",", " "),
        "Taux survie moyen constaté : 91,5%",
    )

    st.markdown("---")
    col_g1, col_g2 = st.columns(2)

    with col_g1:
        st.subheader("Rémunération PSE par Zone & Activité (USD)")
        df_zone = (
            df_act[df_act["Surface simulée (ha)"] > 0]
            .groupby(["Zone", "Activité PAY4FOREST"], as_index=False)["Rémunération PSE (USD)"]
            .sum()
        )
        fig_zone = px.bar(
            df_zone,
            x="Zone",
            y="Rémunération PSE (USD)",
            color="Activité PAY4FOREST",
            barmode="stack",
            text_auto=".2s",
            color_discrete_sequence=px.colors.qualitative.Safe,
        )
        fig_zone.update_layout(height=380, legend_title_text="Activité")
        st.plotly_chart(fig_zone, use_container_width=True)

    with col_g2:
        st.subheader(f"Impact Climatique Physique Cumulé ({horizon_ans} ans)")
        annees = list(range(1, horizon_ans + 1))
        net_cumul = [total_co2_net_an * a for a in annees]
        brut_cumul = [(total_co2_brut_cumul / horizon_ans) * a for a in annees]
        fig_co2 = go.Figure()
        fig_co2.add_trace(
            go.Scatter(
                x=annees,
                y=brut_cumul,
                mode="lines",
                name="CO₂ Brut (avant buffer)",
                line=dict(color="#90A4AE", width=2, dash="dash"),
            )
        )
        fig_co2.add_trace(
            go.Scatter(
                x=annees,
                y=net_cumul,
                mode="lines+markers",
                fill="tozeroy",
                name=f"CO₂ Net Vérifié (-{buffer_pct}%)",
                line=dict(color="#2E7D32", width=3),
            )
        )
        fig_co2.update_layout(
            xaxis_title="Année",
            yaxis_title="Tonnes CO₂e cumulées",
            height=380,
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        )
        st.plotly_chart(fig_co2, use_container_width=True)

    st.markdown("---")
    st.subheader("Fiche Synthétique & Méthodologie — Concession 5220 - Isoko")
    info_cols = st.columns(3)
    for idx, (k, v) in enumerate(CONCESSION_INFO.items()):
        info_cols[idx % 3].markdown(f"**{k} :** {v}")


# ==============================================================================
# PAGE 2 : CARTOGRAPHIE SIG, GARMIN INREACH & TRIANGULATION SATELLITE
# ==============================================================================
elif page == "map":
    st.title("Cartographie SIG — Triangulation Terrain & Satellite")
    st.markdown(
        "Croisement indépendant des relevés **Garmin inReach** + **Photos EXIF** (transmis via **Starlink**) "
        "avec la veille satellitaire **Sentinel-1 RADD (Radar anti-nuages)** et l'indice **Sentinel-2 NDVI**. "
        "Chaque point et alerte peut être vérifié directement dans le portail officiel **Copernicus Sentinel**."
    )

    c_sat1, c_sat2, c_sat3 = st.columns(3)
    c_sat1.metric(
        "Alertes Radar RADD (Parcelles validées)",
        "0 alerte",
        "Intégrité 100% confirmée",
        help=(
            "Blocs et parcelles déjà contractualisés dans le programme PSE (bois-énergie, agroforesterie, "
            "agriculture sans brûlis, RNA et noyau de conservation) ayant passé l'audit MRV (polygone Garmin inReach, "
            "0% chevauchement Shapely et titre coutumier). « 0 alerte » confirme qu'aucune coupe illégale ni brûlis "
            "n'a été détecté par le radar Sentinel-1 à l'intérieur des zones rémunérées — condition requise pour "
            "libérer le Jalon 3 (M+12)."
        ),
    )
    c_sat2.metric(
        "Alertes Radar RADD (Périphérie)",
        f"{len(DEMO_RADAR_ALERTS)} alertes",
        "Patrouilles activées",
        help=(
            "Zones forestières situées en dehors des parcelles contractualisées (bordures de la concession ou zones "
            "tampons). Ces alertes prouvent que le radar Sentinel-1 détecte les pressions réelles à proximité (coupe "
            "makala au Nord, brûlis au Sud), permettant de dépêcher les patrouilles communautaires de manière "
            "préventive avant toute atteinte aux blocs PSE validés."
        ),
    )
    c_sat3.metric(
        "NDVI Moyen Sentinel-2 (Forêt & Blocs)",
        "0,71",
        "+0,04 vs T0 (gain biomasse)",
        help=(
            "Indice de végétation normalisé (0 à 1) mesuré par Sentinel-2. Une forêt dense intacte affiche 0,80–0,86 ; "
            "une plantation jeune progresse de ~0,55–0,65 (An 1) vers 0,75–0,80 (Ans 3–5), confirmant la reprise végétale."
        ),
    )

    # Explication technique de la perceptibilité satellitaire
    with st.expander("🛰️ Comment fonctionne la vérification satellitaire Sentinel-1 / Sentinel-2 sur Isoko ?"):
        st.markdown(
            "- **Sentinel-1 RADD (Radar SAR, résolution 10 m) :** Traverse 100% de la couverture nuageuse du Bassin du Congo. "
            "Détecte toute coupe ou défrichement dans la forêt dense dès **0,1 ha** (≈ 10 × 10 m) en quelques jours.\n"
            "- **Sentinel-2 NDVI (Optique multispectral, résolution 10 m) :** Mesure la vigueur de la biomasse (indice de 0 à 1). "
            "Forêt intacte : **0,80–0,86** | Plantation jeune d'Acacia (An 1) : **0,55–0,65** → montée progressive vers **0,75–0,80** aux Ans 3–5.\n"
            "- **Pourquoi trianguler Terrain + Satellite ?** La première année, de jeunes plants (1 à 3 m) ne se distinguent pas "
            "seuls d'une savane herbeuse depuis l'orbite. C'est la combinaison **inReach + Photos EXIF Starlink + Biométrie + Sentinel** "
            "qui garantit une preuve auditable à 100%."
        )

    # Panneau interactif : Redirection directe vers les alertes RADD et l'exemple de chevauchement
    st.subheader("🎯 Centre d'Alertes & Contrôle Anti-Chevauchement (Zoom Direct & Vérification Sentinel)")
    ca1, ca2, ca3, ca4 = st.columns([2, 2, 2, 1.4])

    for idx, al in enumerate(DEMO_RADAR_ALERTS):
        target_col = ca1 if idx == 0 else ca2
        with target_col:
            with st.container(border=True):
                st.markdown(f"**⚠️ {al['ID Alerte']}** — {al['Zone']}")
                st.caption(f"Surface perturbée : **{al['Surface Perturbée (ha)']} ha** | {al['Date Détection']}")
                st.caption(f"🔎 *Problème :* {al['Problème Détecté']}")
                if st.button(f"📍 Localiser {al['ID Alerte']}", key=f"loc_al_{idx}", use_container_width=True):
                    st.session_state.map_center = [al["Latitude"], al["Longitude"]]
                    st.session_state.map_zoom = 14
                    st.session_state.map_focus_label = f"Zoom Alerte Radar : {al['ID Alerte']} ({al['Zone']})"
                    st.rerun()
                st.link_button(
                    "🛰️ Ouvrir Copernicus Sentinel",
                    sentinel_link(al["Latitude"], al["Longitude"], zoom=15),
                    use_container_width=True,
                )
                st.link_button(
                    "🌲 Ouvrir Global Forest Watch",
                    gfw_link(al["Latitude"], al["Longitude"], zoom=14),
                    use_container_width=True,
                    help="Mode d'emploi Global Forest Watch (3 étapes) : 1) Téléchargez le fichier .geojson ci-dessous. 2) Ouvrez Global Forest Watch et cliquez sur l'onglet ANALYSE (ANALYSIS) à côté de Légende dans le panneau gauche. 3) Choisissez « Dessiner ou importer une forme » (Draw or upload shape) puis « Importer un fichier » (Upload) pour charger le .geojson et suivre la déforestation.",
                )
                al_geojson = build_single_geojson(
                    al["ID Alerte"],
                    circle_to_geojson_coords(al["Latitude"], al["Longitude"], radius_m=450),
                    {"name": al["ID Alerte"], "zone": al["Zone"], "probleme": al["Problème Détecté"]},
                )
                st.download_button(
                    "📐 Zone circonscrite (.geojson)",
                    data=al_geojson,
                    file_name=f"{al['ID Alerte']}_zone_copernicus.geojson",
                    mime="application/geo+json",
                    key=f"dl_geo_al_{idx}",
                    use_container_width=True,
                    help="Mode d'emploi Copernicus Browser (3 étapes) : 1) Cliquez ici pour télécharger le fichier .geojson. 2) Ouvrez Copernicus Sentinel avec le bouton ci-dessus. 3) Dans Copernicus, cliquez sur l'icône pentagone (⬠) en haut à droite (2e bouton sous 'i') puis sur Upload (↑) pour charger ce fichier : le périmètre exact de l'alerte s'affiche aussitôt sur l'image satellite.",
                )

    # Calcul exact du chevauchement de démonstration avec Shapely
    _, ov_name, ov_pct = check_polygon_overlap(DEMO_OVERLAP_CONFLICT["Coords"], st.session_state.inreach_records)
    with ca3:
        with st.container(border=True):
            st.markdown("**🚫 Exemple Chevauchement (Shapely)**")
            st.caption(f"Conflit : **{ov_pct}%** sur Makala Bindja (PSE bloqué)")
            if st.button("📍 Localiser le chevauchement", key="loc_overlap", use_container_width=True):
                st.session_state.map_center = [DEMO_OVERLAP_CONFLICT["Latitude"], DEMO_OVERLAP_CONFLICT["Longitude"]]
                st.session_state.map_zoom = 13
                st.session_state.map_focus_label = f"Zoom Conflit Anti-Double Comptage ({ov_pct}% chevauchement bloqué)"
                st.rerun()
            st.link_button(
                "🛰️ Ouvrir Copernicus Sentinel",
                sentinel_link(DEMO_OVERLAP_CONFLICT["Latitude"], DEMO_OVERLAP_CONFLICT["Longitude"], zoom=14),
                use_container_width=True,
            )
            st.link_button(
                "🌲 Ouvrir Global Forest Watch",
                gfw_link(DEMO_OVERLAP_CONFLICT["Latitude"], DEMO_OVERLAP_CONFLICT["Longitude"], zoom=13),
                use_container_width=True,
                help="Mode d'emploi Global Forest Watch (3 étapes) : 1) Téléchargez le fichier .geojson ci-dessous. 2) Dans Global Forest Watch, cliquez sur l'onglet ANALYSE (ANALYSIS) dans le panneau gauche. 3) Choisissez « Dessiner ou importer une forme » (Draw or upload shape) puis « Importer un fichier » (Upload) pour charger ce polygone.",
            )
            ov_geojson = build_single_geojson(
                DEMO_OVERLAP_CONFLICT["Nom"],
                latlon_poly_to_geojson_coords(DEMO_OVERLAP_CONFLICT["Coords"]),
                {"name": DEMO_OVERLAP_CONFLICT["Nom"], "conflit_pct": ov_pct},
            )
            st.download_button(
                "📐 Zone circonscrite (.geojson)",
                data=ov_geojson,
                file_name="Exemple_Chevauchement_Copernicus.geojson",
                mime="application/geo+json",
                key="dl_geo_ov",
                use_container_width=True,
                help="Mode d'emploi Copernicus Browser (3 étapes) : 1) Cliquez ici pour télécharger le fichier .geojson. 2) Ouvrez Copernicus Sentinel avec le bouton ci-dessus. 3) Dans Copernicus, cliquez sur l'icône pentagone (⬠) en haut à droite (2e bouton sous 'i') puis sur Upload (↑) pour charger ce fichier : le polygone en conflit s'affiche aussitôt sur l'image satellite.",
            )

    with ca4:
        with st.container(border=True):
            st.markdown("**🌍 Vue Globale**")
            st.caption("Concession 5220 entière")
            if st.button("🔄 Réinitialiser la vue", key="reset_map_view", use_container_width=True):
                st.session_state.map_center = [-3.68, 19.58]
                st.session_state.map_zoom = 9
                st.session_state.map_focus_label = "Vue globale — Concession 5220 - Isoko"
                st.rerun()
            all_geo = build_all_zones_geojson(
                st.session_state.inreach_records, DEMO_RADAR_ALERTS, DEMO_OVERLAP_CONFLICT
            )
            st.link_button(
                "🌲 Global Forest Watch (Isoko)",
                gfw_link(-3.68, 19.58, zoom=10),
                use_container_width=True,
                help="Mode d'emploi Global Forest Watch (3 étapes) : 1) Téléchargez « Toutes les zones (.geojson) » ci-dessous. 2) Dans Global Forest Watch, cliquez sur l'onglet ANALYSE (ANALYSIS) à côté de Légende dans le panneau gauche. 3) Choisissez « Dessiner ou importer une forme » (Draw or upload shape) puis « Importer un fichier » (Upload) pour importer toutes les zones et activer les alertes automatiques.",
            )
            st.download_button(
                "📦 Toutes les zones (.geojson)",
                data=all_geo,
                file_name="Projet_Isoko_Toutes_Zones_Copernicus.geojson",
                mime="application/geo+json",
                key="dl_geo_all",
                use_container_width=True,
                help="Mode d'emploi Copernicus Browser (3 étapes) : 1) Cliquez ici pour télécharger toutes les parcelles et alertes (.geojson). 2) Ouvrez Copernicus Browser. 3) Cliquez sur l'icône pentagone (⬠) en haut à droite (2e bouton sous 'i') puis sur Upload (↑) pour afficher simultanément toute la Concession 5220 sur l'image satellite.",
            )

    st.info(
        "💡 **Mode d'emploi — Importer la zone `.geojson` dans Copernicus & Global Forest Watch :**\n"
        "- **Copernicus Browser (Sentinel-1/2) :** Téléchargez le fichier **📐 Zone circonscrite (.geojson)** (ou **📦 Toutes les zones**), ouvrez Copernicus, puis cliquez sur l'icône **pentagone (⬠)** en haut à droite (2e bouton sous `i`) → **Upload (↑)**.\n"
        "- **Global Forest Watch (Déforestation & Alertes RADD) :** Téléchargez le même fichier **`.geojson`**, ouvrez **🌲 Global Forest Watch**, puis dans le panneau blanc à gauche :\n"
        "  1. Cliquez sur l'onglet **ANALYSE** (*ANALYSIS*, à côté de *Légende*).\n"
        "  2. Choisissez **« Dessiner ou importer une forme »** (*Draw or upload shape* / *Desenhar ou carregar forma*).\n"
        "  3. Cliquez sur **« Importer un fichier »** (*Upload* / *Carregar ficheiro*) et sélectionnez le `.geojson` : les polygones s'affichent immédiatement avec le calcul de perte forestière (2001–2025) et l'option **Enregistrer la zone** pour recevoir les alertes automatiques par e-mail."
    )
    chk1, chk2 = st.columns(2)
    show_radar = chk1.checkbox("🛰️ Afficher la couche d'alertes Radar Sentinel-1 RADD (périphérie)", value=True)
    show_overlap = chk2.checkbox("🚫 Afficher l'exemple de chevauchement bloqué (contrôle Shapely)", value=True)
    st.caption(f"Vue active : **{st.session_state.map_focus_label}** (Zoom {st.session_state.map_zoom})")

    m = folium.Map(
        location=st.session_state.map_center,
        zoom_start=st.session_state.map_zoom,
        tiles=None,
    )
    folium.TileLayer(
        tiles="https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}",
        attr="Esri Satellite",
        name="Vue Satellite (Esri)",
    ).add_to(m)
    folium.TileLayer("OpenStreetMap", name="Carte Routière (OSM)").add_to(m)

    folium.Polygon(
        locations=CONCESSION_OUTLINE,
        color="#FF9800",
        weight=3,
        fill=True,
        fill_color="#FF9800",
        fill_opacity=0.05,
        dash_array="8, 6",
        tooltip="Limite Concession 5220 - Isoko (211 283 ha SIG)",
    ).add_to(m)

    for rec in st.session_state.inreach_records:
        style = ACTIVITY_STYLES.get(
            rec["Activité"], {"hex": "#2E7D32", "pin_color": "green", "icon": "leaf"}
        )
        color = style["hex"]
        map_url = gmaps_link(rec["Latitude"], rec["Longitude"])
        sat_url = sentinel_link(rec["Latitude"], rec["Longitude"], zoom=14)
        popup_html = (
            f"<div style='font-family:sans-serif; width:300px;'>"
            f"<h4 style='margin:0 0 6px 0; color:{color};'>{rec['Nom']}</h4>"
            f"<b>Activité :</b> {rec['Activité']}<br>"
            f"<b>Opérateur :</b> {rec.get('Opérateur', '-')}<br>"
            f"<b>Surface :</b> <span style='color:#1B5E20; font-weight:bold;'>{rec['Surface (ha)']} ha</span><br>"
            f"<b>NDVI Sentinel-2 :</b> {rec.get('NDVI Sentinel-2', 0.70)} | <b>RADD :</b> {rec.get('Alertes Radar RADD', '0 alerte')}<br>"
            f"<b>Statut :</b> {rec['Statut']}<br>"
            f"<hr style='margin:6px 0;'>"
            f"<i style='font-size:12px;'>{rec.get('Description', '')}</i><br>"
            f"<a href='{map_url}' target='_blank' style='font-size:12px;'>📍 Ouvrir dans Google Maps</a><br>"
            f"<a href='{sat_url}' target='_blank' style='font-size:12px; color:#0D47A1; font-weight:bold;'>🛰️ Vérifier sur Copernicus Sentinel-1/2</a>"
            f"</div>"
        )
        if rec["Coords"] and len(rec["Coords"]) >= 3:
            folium.Polygon(
                locations=rec["Coords"],
                color=color,
                weight=3,
                fill=True,
                fill_color=color,
                fill_opacity=0.42,
                popup=folium.Popup(popup_html, max_width=330),
                tooltip=f"Limites : {rec['Nom']} ({rec['Surface (ha)']} ha)",
            ).add_to(m)

        folium.Marker(
            location=[rec["Latitude"], rec["Longitude"]],
            popup=folium.Popup(popup_html, max_width=330),
            tooltip=f"{rec['Nom']} — {rec['Surface (ha)']} ha",
            icon=folium.Icon(color=style["pin_color"], icon=style["icon"], prefix="fa"),
        ).add_to(m)

    if show_overlap:
        ov_sat_url = sentinel_link(DEMO_OVERLAP_CONFLICT["Latitude"], DEMO_OVERLAP_CONFLICT["Longitude"], zoom=14)
        ov_html = (
            f"<div style='font-family:sans-serif; width:290px;'>"
            f"<h4 style='margin:0 0 6px 0; color:#B71C1C;'>🚫 {DEMO_OVERLAP_CONFLICT['Nom']}</h4>"
            f"<b>Conflit détecté avec :</b> {DEMO_OVERLAP_CONFLICT['Parcelle_Conflit']}<br>"
            f"<b>Taux de chevauchement Shapely :</b> <span style='color:#D32F2F; font-weight:bold;'>{ov_pct}%</span><br>"
            f"<b>Décision système :</b> Rejet automatique — <b>Paiement PSE bloqué</b>.<br>"
            f"<hr style='margin:6px 0;'>"
            f"<i style='font-size:12px;'>{DEMO_OVERLAP_CONFLICT['Motif']}</i><br>"
            f"<a href='{ov_sat_url}' target='_blank' style='font-size:12px; color:#0D47A1; font-weight:bold;'>🛰️ Vérifier cette zone sur Copernicus Sentinel</a>"
            f"</div>"
        )
        folium.Polygon(
            locations=DEMO_OVERLAP_CONFLICT["Coords"],
            color="#D32F2F",
            weight=3,
            dash_array="6, 6",
            fill=True,
            fill_color="#EF5350",
            fill_opacity=0.45,
            popup=folium.Popup(ov_html, max_width=320),
            tooltip=f"🚫 Exemple Chevauchement Bloqué ({ov_pct}%)",
        ).add_to(m)
        folium.Marker(
            location=[DEMO_OVERLAP_CONFLICT["Latitude"], DEMO_OVERLAP_CONFLICT["Longitude"]],
            popup=folium.Popup(ov_html, max_width=320),
            tooltip=f"🚫 Conflit Shapely ({ov_pct}%) — PSE bloqué",
            icon=folium.Icon(color="darkred", icon="ban", prefix="fa"),
        ).add_to(m)

    if show_radar:
        for al in DEMO_RADAR_ALERTS:
            al_map_url = gmaps_link(al["Latitude"], al["Longitude"])
            al_sat_url = sentinel_link(al["Latitude"], al["Longitude"], zoom=15)
            al_html = (
                f"<div style='font-family:sans-serif; width:295px;'>"
                f"<h4 style='margin:0 0 6px 0; color:#D32F2F;'>🛰️ Alerte Radar {al['ID Alerte']}</h4>"
                f"<b>Zone (Terre ferme) :</b> {al['Zone']}<br>"
                f"<b>Problème détecté :</b> <span style='color:#B71C1C;'>{al['Problème Détecté']}</span><br>"
                f"<b>Surface perturbée :</b> {al['Surface Perturbée (ha)']} ha ({al['Date Détection']})<br>"
                f"<b>Action terrain :</b> {al['Action Terrain']}<br>"
                f"<hr style='margin:6px 0;'>"
                f"<a href='{al_map_url}' target='_blank' style='font-size:12px;'>📍 Ouvrir le pin exact sur Google Maps</a><br>"
                f"<a href='{al_sat_url}' target='_blank' style='font-size:12px; color:#0D47A1; font-weight:bold;'>🛰️ Centrer sur Copernicus Sentinel (point au centre)</a><br>"
                f"<a href='{gfw_link(al['Latitude'], al['Longitude'], zoom=14)}' target='_blank' style='font-size:12px; color:#1B5E20; font-weight:bold;'>🌲 Suivre sur Global Forest Watch (Déforestation)</a>"
                f"</div>"
            )
            # Cercle rouge visible matérialisant le périmètre de la perturbation détectée par radar
            folium.Circle(
                location=[al["Latitude"], al["Longitude"]],
                radius=450,
                color="#D32F2F",
                weight=2,
                dash_array="5, 5",
                fill=True,
                fill_color="#FF1744",
                fill_opacity=0.28,
                popup=folium.Popup(al_html, max_width=320),
                tooltip=f"⚠️ Zone perturbée ({al['Surface Perturbée (ha)']} ha) — {al['ID Alerte']}",
            ).add_to(m)
            folium.Marker(
                location=[al["Latitude"], al["Longitude"]],
                popup=folium.Popup(al_html, max_width=320),
                tooltip=f"🛰️ Alerte Radar RADD : {al['ID Alerte']} (Terre ferme)",
                icon=folium.Icon(color="red", icon="exclamation-triangle", prefix="fa"),
            ).add_to(m)

    for ph in st.session_state.photo_records:
        if ph["Latitude"] is not None and ph["Longitude"] is not None:
            img_tag = ""
            if ph.get("ImageBytes"):
                b64 = bytes_to_b64(ph["ImageBytes"])
                img_tag = f"<img src='data:image/jpeg;base64,{b64}' style='width:100%; border-radius:6px; margin-bottom:6px;'/>"
            map_url = ph.get("Lien Carte") or gmaps_link(ph["Latitude"], ph["Longitude"])
            sat_url = sentinel_link(ph["Latitude"], ph["Longitude"], zoom=15)
            p_html = (
                f"<div style='font-family:sans-serif; width:265px;'>"
                f"{img_tag}"
                f"<b>📸 {ph['Fichier']}</b><br>"
                f"<b>Opérateur :</b> {ph.get('Opérateur', '-')}<br>"
                f"<b>Espèce :</b> {ph.get('Espèce', '-')}<br>"
                f"<b>Date EXIF :</b> {ph['Date EXIF']}<br>"
                f"<a href='{map_url}' target='_blank' style='font-size:12px;'>📍 Voir sur Google Maps</a><br>"
                f"<a href='{sat_url}' target='_blank' style='font-size:12px; color:#0D47A1; font-weight:bold;'>🛰️ Vérifier sur Copernicus Sentinel</a>"
                f"</div>"
            )
            folium.Marker(
                location=[ph["Latitude"], ph["Longitude"]],
                popup=folium.Popup(p_html, max_width=295),
                tooltip=f"📸 Preuve photo : {ph['Fichier']}",
                icon=folium.Icon(color="lightblue", icon="camera", prefix="fa"),
            ).add_to(m)

    legend_html = """
    <div style="position: fixed; bottom: 25px; left: 25px; z-index:9999; background-color: rgba(255,255,255,0.93);
                padding: 10px 14px; border-radius: 8px; border: 1px solid #ccc; font-size: 12px; font-family: sans-serif;">
        <b>Légende — Concession 5220 Isoko</b><br>
        <span style="color:#FF9800;">┄</span> Limite Concession 5220<br>
        <span style="color:#FF6F00;">■</span> Pépinière communautaire (Nord)<br>
        <span style="color:#1B5E20;">■</span> Boisement / Bois-énergie (Nord)<br>
        <span style="color:#0277BD;">■</span> Agroforesterie (Nord & Sud)<br>
        <span style="color:#F9A825;">■</span> Agriculture libre de déforestation (Sud)<br>
        <span style="color:#6A1B9A;">■</span> Régénération naturelle assistée (Sud)<br>
        <span style="color:#00695C;">■</span> Conservation forestière (Centre)<br>
        <span style="color:#D32F2F;">▧</span> Exemple chevauchement bloqué (Shapely)<br>
        <span style="color:#0288D1;">📷</span> Photo Android (EXIF vérifié)<br>
        <span style="color:#D32F2F;">⚠️</span> Alerte Radar Sentinel-1 RADD
    </div>
    """
    m.get_root().html.add_child(folium.Element(legend_html))
    folium.LayerControl().add_to(m)
    st_folium(m, width=None, height=560)

    st.subheader("Registre Spatial & Liens Directs Sentinel")
    df_reg = pd.DataFrame(
        [{k: v for k, v in r.items() if k != "Coords"} for r in st.session_state.inreach_records]
    )
    df_reg["Copernicus Sentinel"] = [
        sentinel_link(r["Latitude"], r["Longitude"], zoom=14) for r in st.session_state.inreach_records
    ]
    st.dataframe(
        df_reg,
        use_container_width=True,
        column_config={
            "Copernicus Sentinel": st.column_config.LinkColumn("Vérification Satellite", display_text="🛰️ Ouvrir Sentinel")
        },
    )


# ==============================================================================
# PAGE 3 : ACTIVITÉS, BIOMÉTRIE ALLOMÉTRIQUE (CHAVE ET AL.) & TRANSITION MAKALA
# ==============================================================================
elif page == "activities":
    st.title("Activités PAY4FOREST, Allométrie (Tier 3) & Transition Makala")
    tab_plan, tab_bio, tab_agr = st.tabs(
        [
            "📋 Planification (25 000 ha)",
            "🌱 Biométrie & Calculatrice Allométrique (Chave et al.)",
            "🔥 Transition Makala (AGR Années 1–5)",
        ]
    )

    with tab_plan:
        edited_df = st.data_editor(
            st.session_state.activities_df,
            use_container_width=True,
            num_rows="fixed",
            disabled=["ID", "Activité PAY4FOREST", "Zone", "Villages"],
        )
        if st.button("💾 Appliquer les modifications à la simulation", type="primary"):
            st.session_state.activities_df = edited_df
            st.success("Paramètres mis à jour.")
            st.rerun()

        st.markdown("---")
        for _, row in df_act[df_act["Superficie cible (ha)"] > 0].iterrows():
            pct = min(row["Superficie validée (ha)"] / row["Superficie cible (ha)"], 1.0)
            st.markdown(
                f"**{row['ID']} — {row['Activité PAY4FOREST']}** ({row['Zone']} | Début : `{row['Date début']}`)"
            )
            st.progress(
                pct,
                text=f"{row['Superficie validée (ha)']:,.0f} ha / {row['Superficie cible (ha)']:,.0f} ha ({pct*100:.1f}%) — "
                f"PSE simulé : {row['Rémunération PSE (USD)']:,.0f} USD | CO₂ net : {row['CO2 net annuel (tCO2e/an)']:,.0f} t/an".replace(",", " "),
            )

    with tab_bio:
        st.subheader("Calculatrice Allométrique Interactive — Chave et al. (2014)")
        st.markdown(
            "Calculez le stock exact de carbone ($tCO_2e/ha$) d'une parcelle permanente (PSP) à partir des "
            "mesures physiques terrain (**DAP**, **Hauteur** et **Densité basale du bois $\\rho$**), sans recourir "
            "à un facteur moyen estimé."
        )
        st.latex(
            r"AGB_{\text{arbre (kg)}} = 0{,}0673 \times (\rho \cdot DAP^2 \cdot H)^{0{,}976} "
            r"\quad | \quad tCO_2e/\text{ha} = (AGB_{\text{ha}} + 0{,}24 \cdot AGB_{\text{ha}}) \times 0{,}47 \times \frac{44}{12}"
        )
        st.info(
            "📘 **Définitions clés (Norme GIEC / Chave et al., 2014) :**\n"
            "- **AGB (*Above-Ground Biomass* / Biomasse Aérienne) :** Masse sèche totale de toute la partie visible de l'arbre "
            "au-dessus du sol (tronc, branches, écorce et feuillage), exprimée en **kg/arbre** ou **t/ha**.\n"
            "- **BGB (*Below-Ground Biomass* / Biomasse Souterraine) :** Masse sèche du système racinaire, estimée à **24% de l'AGB** "
            "en forêt tropicale humide (ratio GIEC).\n"
            "- **Conversion en $tCO_2e$ :** Le bois sec contient ~**47%** de carbone pur, multiplié par **44/12 (≈ 3,667)** pour obtenir "
            "l'équivalent en dioxyde de carbone ($CO_2$)."
        )

        with st.container(border=True):
            cc1, cc2, cc3 = st.columns(3)
            espece_sim = cc1.selectbox(
                "Essence / Espèce mesurée",
                list(SPECIES_WOOD_DENSITY.keys()),
                help="Sélectionne automatiquement la densité basale du bois ρ (Global Wood Density Database).",
            )
            rho_sim = cc2.number_input(
                "Densité basale du bois ρ (g/cm³)",
                min_value=0.15,
                max_value=1.10,
                value=float(SPECIES_WOOD_DENSITY[espece_sim]),
                step=0.02,
                help="Masse volumique anhydre du bois selon l'espèce.",
            )
            dap_sim = cc3.number_input(
                "DAP moyen mesuré à 1,30 m (cm)",
                min_value=1.0,
                max_value=150.0,
                value=10.0,
                step=0.5,
            )

            cc4, cc5, cc6 = st.columns(3)
            h_sim = cc4.number_input(
                "Hauteur totale moyenne H (m)",
                min_value=0.5,
                max_value=50.0,
                value=8.0,
                step=0.5,
            )
            dens_sim = cc5.number_input(
                "Densité de plantation (arbres / ha)",
                min_value=10,
                max_value=2500,
                value=1100,
                step=50,
            )
            surv_sim = cc6.slider(
                "Taux de survie constaté (%)",
                min_value=20,
                max_value=100,
                value=91,
                step=1,
            )

            agb_tree, agb_ha, bgb_ha, co2_ha_brut = compute_chave_allometry(
                rho_sim, dap_sim, h_sim, dens_sim, surv_sim
            )
            co2_ha_net = round(co2_ha_brut * (1 - buffer_pct / 100.0), 2)

            m1, m2, m3, m4 = st.columns(4)
            m1.metric(
                "AGB / arbre (Biomasse aérienne)",
                f"{agb_tree:.2f} kg",
                help="Above-Ground Biomass : masse sèche du tronc, des branches et du feuillage d'un arbre moyen.",
            )
            m2.metric(
                "AGB totale (Biomasse aérienne)",
                f"{agb_ha:.2f} t/ha",
                f"+ {bgb_ha:.2f} t/ha racines (BGB)",
                help="Biomasse sèche aérienne extrapolée à l'hectare selon le taux de survie réel, plus la biomasse racinaire (BGB).",
            )
            m3.metric("Stock Brut Mesuré", f"{co2_ha_brut:.2f} tCO₂e/ha")
            m4.metric(f"Stock Net (-{buffer_pct}% buffer)", f"{co2_ha_net:.2f} tCO₂e/ha")

        st.markdown("---")
        st.subheader("Registre Biométrique des Parcelles Permanentes (Modifiable)")
        st.caption(
            "Modifiez le **DAP M+12 (cm)**, la **Hauteur M+12 (cm)**, la **densité ρ** ou le **taux de survie (%)** "
            "ci-dessous : le stock exact de $tCO_2e/ha$ (Chave et al.) se recalcule instantanément."
        )

        edited_bio = st.data_editor(
            st.session_state.biometric_df,
            use_container_width=True,
            num_rows="fixed",
            disabled=["Code Parcelle", "Activité", "Zone", "Opérateur (ONG / Famille)", "Espèce principale"],
        )
        if st.button("💾 Recalculer les stocks exacts (Chave et al.)", type="primary"):
            st.session_state.biometric_df = edited_bio
            st.success("Mesures biométriques enregistrées et stocks recalculés.")
            st.rerun()

        bio_enriched = enrich_biometric_df(st.session_state.biometric_df)
        st.subheader("Synthèse Allométrique Exacte par Parcelle (M+12)")
        st.dataframe(
            bio_enriched[
                [
                    "Code Parcelle",
                    "Opérateur (ONG / Famille)",
                    "Espèce principale",
                    "DAP M+12 (cm)",
                    "Hauteur M+12 (cm)",
                    "Densité bois ρ (g/cm³)",
                    "AGB/arbre (kg)",
                    "AGB (t/ha)",
                    "BGB Racines (t/ha)",
                    "Stock Mesuré (tCO2e/ha)",
                ]
            ],
            use_container_width=True,
            hide_index=True,
        )

        bio_melt = st.session_state.biometric_df.melt(
            id_vars=["Code Parcelle", "Espèce principale", "Opérateur (ONG / Famille)"],
            value_vars=["Hauteur J0 (cm)", "Hauteur M+3 (cm)", "Hauteur M+6 (cm)", "Hauteur M+12 (cm)"],
            var_name="Étape",
            value_name="Hauteur (cm)",
        )
        fig_growth = px.line(
            bio_melt,
            x="Étape",
            y="Hauteur (cm)",
            color="Code Parcelle",
            hover_data=["Espèce principale", "Opérateur (ONG / Famille)"],
            markers=True,
            title="Courbes de Croissance Mensuelle des Parcelles Permanentes (cm)",
        )
        fig_growth.update_layout(height=360)
        st.plotly_chart(fig_growth, use_container_width=True)

    with tab_agr:
        st.subheader("Réponse à la Période de Transition Makala (Nord — Années 1 à 5)")
        st.info(
            "Les plantations d'Acacia à vocation bois-énergie nécessitent 4 à 6 ans avant la première coupe. "
            "Ce programme d'Activités Génératrices de Revenus (AGR) et d'efficacité énergétique sécurise "
            "les revenus locaux dès l'Année 1 pour empêcher tout prélèvement en forêt naturelle."
        )
        st.dataframe(pd.DataFrame(MAKALA_TRANSITION_AGR), use_container_width=True, hide_index=True)


# ==============================================================================
# PAGE 4 : PAIEMENTS BASÉS SUR LES RÉSULTATS (PSE DYNAMIQUE PAR JALONS)
# ==============================================================================
elif page == "pse":
    st.title("Paiements pour Services Environnementaux (PSE) — Simulateur Dynamique")
    st.markdown(
        "Mécanisme de rémunération directe des populations locales conditionné aux **preuves MRV vérifiées** "
        "(Garmin inReach, Photos EXIF transmises via Starlink, Allométrie et Satellite). Ajustez les tranches "
        "de décaissement et l'allocation PSE pour simuler différents scénarios contractuels."
    )

    with st.container(border=True):
        st.markdown("**Ajustement dynamique des tranches de décaissement conditionnel (Total = 100%)**")
        cj1, cj2, cj3 = st.columns(3)

        with cj1:
            st.info(
                "📌 **Rôle du filtre J0 :** Définit la part versée au démarrage après délimitation GPS "
                "Garmin inReach (0% chevauchement) et dépôt du titre coutumier."
            )
            pct_j1 = st.slider("Jalon 1 — Délimitation & Plantation (J0) (%)", 10, 60, 30, step=5)

        with cj2:
            st.info(
                "📌 **Rôle du filtre M+6 :** Définit la part libérée à 6 mois après réception des photos "
                "Android EXIF via Starlink prouvant un taux de survie > 80%."
            )
            pct_j2 = st.slider(
                "Jalon 2 — Reprise & Entretien (M+6) (%)",
                10,
                90 - pct_j1,
                min(30, 90 - pct_j1),
                step=5,
            )

        with cj3:
            pct_j3 = 100 - pct_j1 - pct_j2
            st.info(
                "📌 **Solde automatique M+12 :** Part finale garantie uniquement après validation "
                "satellitaire (0 alerte Radar Sentinel-1 RADD) et allométrie Chave et al."
            )
            st.metric("Jalon 3 — Consolidation & Satellite (M+12)", f"{pct_j3}%", "Calculé automatiquement")

    mode_pse = st.radio(
        "Base de calcul affichée dans le tableau des tranches :",
        [
            f"Cible globale simulée ({total_simule:,.0f} ha)".replace(",", " "),
            f"Surfaces déjà validées terrain ({total_valide:,.0f} ha)".replace(",", " "),
        ],
        horizontal=True,
    )
    enveloppe_active = pse_total_simule if "Cible" in mode_pse else pse_total_valide
    ha_actif = total_simule if "Cible" in mode_pse else total_valide

    c1, c2, c3 = st.columns(3)
    c1.metric(
        "Enveloppe PSE Totale",
        f"{enveloppe_active:,.0f} USD".replace(",", " "),
        f"{ha_actif:,.0f} ha × {allocation_pse} USD/ha".replace(",", " "),
    )
    c2.metric(
        f"Part ONG Locales ({part_ong}%)",
        f"{enveloppe_active * (part_ong / 100.0):,.0f} USD".replace(",", " "),
    )
    c3.metric(
        f"Part Groupements Familiaux ({100 - part_ong}%)",
        f"{enveloppe_active * ((100 - part_ong) / 100.0):,.0f} USD".replace(",", " "),
    )

    st.markdown("---")
    st.subheader(f"Calendrier de Décaissement Conditionnel ({pct_j1}% / {pct_j2}% / {pct_j3}%)")
    pse_rows = [
        {
            "Jalon": "Jalon 1 — Délimitation & Plantation (J0)",
            "Part (%)": pct_j1,
            "Montant Total (USD)": round(enveloppe_active * pct_j1 / 100.0),
            f"Part ONG ({part_ong}%) (USD)": round(enveloppe_active * pct_j1 / 100.0 * part_ong / 100.0),
            f"Part Familles ({100 - part_ong}%) (USD)": round(enveloppe_active * pct_j1 / 100.0 * (100 - part_ong) / 100.0),
            "Preuve MRV Exigée": "Polygone Garmin inReach (0% chevauchement Shapely) + Titre coutumier",
            "Statut": "Validé sur 3 730 ha",
        },
        {
            "Jalon": "Jalon 2 — Reprise & Entretien (M+6)",
            "Part (%)": pct_j2,
            "Montant Total (USD)": round(enveloppe_active * pct_j2 / 100.0),
            f"Part ONG ({part_ong}%) (USD)": round(enveloppe_active * pct_j2 / 100.0 * part_ong / 100.0),
            f"Part Familles ({100 - part_ong}%) (USD)": round(enveloppe_active * pct_j2 / 100.0 * (100 - part_ong) / 100.0),
            "Preuve MRV Exigée": "Photos Android EXIF via Starlink + Taux de survie > 80%",
            "Statut": "En cours (Survie moy. 91,5%)",
        },
        {
            "Jalon": "Jalon 3 — Consolidation & Satellite (M+12)",
            "Part (%)": pct_j3,
            "Montant Total (USD)": round(enveloppe_active * pct_j3 / 100.0),
            f"Part ONG ({part_ong}%) (USD)": round(enveloppe_active * pct_j3 / 100.0 * part_ong / 100.0),
            f"Part Familles ({100 - part_ong}%) (USD)": round(enveloppe_active * pct_j3 / 100.0 * (100 - part_ong) / 100.0),
            "Preuve MRV Exigée": "0 alerte Radar Sentinel-1 RADD + Calcul Chave et al. vérifié",
            "Statut": "Programmé (T4 2027)",
        },
    ]
    st.dataframe(pd.DataFrame(pse_rows), use_container_width=True, hide_index=True)


# ==============================================================================
# PAGE 5 : ÉQUIPES, SÉGRÉGATION DES FONCTIONS & CHRONOGRAMME 5 ANS
# ==============================================================================
elif page == "teams":
    st.title("Organisation Opérationnelle — Équipes & Chronogramme (5 Ans)")
    st.markdown(
        "L'architecture opérationnelle de la Concession 5220 - Isoko (25 000 ha : **13 200 ha Nord** / "
        "**11 800 ha Sud**) repose sur la **ségrégation stricte des fonctions** : l'équipe qui plante et "
        "accompagne les communautés est totalement distincte de l'équipe **MRV indépendante** qui vérifie "
        "les résultats et autorise les paiements PSE."
    )

    df_t = st.session_state.teams_df
    total_perm = int(df_t["Effectif"].sum())
    eff_coord = int(df_t[df_t["Pôle"].str.contains("Coordination")]["Effectif"].sum())
    eff_impl = int(df_t[df_t["Pôle"].str.contains("Implémentation")]["Effectif"].sum())
    eff_mrv = int(df_t[df_t["Pôle"].str.contains("Contrôle")]["Effectif"].sum())

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Effectifs Permanents Totaux", f"{total_perm} agents", "Déploiement Nord & Sud")
    k2.metric("Implémentation Terrain", f"{eff_impl} agents", "Bois-énergie, Agroforesterie, RNA")
    k3.metric("Contrôle Indépendant (MRV)", f"{eff_mrv} agents", "inReach, EXIF, SIG & Foncier")
    k4.metric("Opérateurs Communautaires", "250 – 400", "ONG (2/3) & Familles (1/3) sous PSE")

    tab_org, tab_seg, tab_gantt = st.tabs(
        [
            "🏗️ Organigramme & Effectifs",
            "🛡️ Ségrégation Implémentation / MRV",
            "📅 Chronogramme Pluriannuel (5 Ans)",
        ]
    )

    with tab_org:
        col_chart, col_info = st.columns([3, 2])
        with col_chart:
            df_pole = df_t.groupby("Pôle", as_index=False)["Effectif"].sum()
            fig_team = px.bar(
                df_pole,
                x="Effectif",
                y="Pôle",
                orientation="h",
                text="Effectif",
                color="Pôle",
                title="Répartition des Effectifs Permanents par Pôle",
                color_discrete_sequence=px.colors.qualitative.Safe,
            )
            fig_team.update_layout(height=340, showlegend=False, yaxis_title="")
            st.plotly_chart(fig_team, use_container_width=True)

        with col_info:
            st.markdown("#### Principes de Dimensionnement")
            st.info(
                f"- **Coordination & Logistique ({eff_coord}) :** Gestion PSE, maintenance des bases solaires 48V et des 3 terminaux Starlink.\n"
                f"- **Implémentation ({eff_impl}) :** Encadrement technique des pépinières, plantations, agroforesterie sans brûlis et patrouilles.\n"
                f"- **Contrôle MRV ({eff_mrv}) :** Audit indépendant ne participant jamais à la plantation, garantissant l'impartialité des paiements PSE."
            )

        st.subheader("Tableau Détaillé des Postes et Effectifs (Modifiable)")
        edited_teams = st.data_editor(
            st.session_state.teams_df,
            use_container_width=True,
            num_rows="fixed",
            disabled=["Pôle", "Fonction", "Affectation", "Mission Principale"],
        )
        if st.button("💾 Mettre à jour les effectifs simulés", type="primary"):
            st.session_state.teams_df = edited_teams
            st.success("Effectifs mis à jour dans la session.")
            st.rerun()

    with tab_seg:
        st.subheader("Matrice de Ségrégation des Fonctions (Garantie d'Audit Bailleur)")
        st.markdown(
            "Pour prévenir tout conflit d'intérêt, aucun agent de terrain chargé de l'encadrement agricole "
            "ou forestier ne peut valider ses propres parcelles. Chaque décaissement PSE exige la validation "
            "de l'équipe MRV indépendante."
        )
        st.dataframe(pd.DataFrame(SEGREGATION_MATRIX), use_container_width=True, hide_index=True)

    with tab_gantt:
        st.subheader("Chronogramme Pluriannuel de Déploiement — Horizon 5 Ans (2026–2030)")
        df_time = pd.DataFrame(TIMELINE_PHASES)
        fig_gantt = px.timeline(
            df_time,
            x_start="Début",
            x_end="Fin",
            y="Phase",
            color="Objectif Surfaces",
            hover_data=["Période", "Actions d'Implémentation", "Actions de Contrôle MRV & PSE"],
            title="Phasage Opérationnel & Montée en Puissance (0 → 25 000 ha)",
            color_discrete_sequence=px.colors.qualitative.Set2,
        )
        fig_gantt.update_yaxes(autorange="reversed")
        fig_gantt.update_layout(height=360, xaxis_title="Horizon Temporel", yaxis_title="")
        st.plotly_chart(fig_gantt, use_container_width=True)

        st.subheader("Détail des Jalons d'Implémentation et de Contrôle MRV")
        st.dataframe(
            df_time[["Phase", "Période", "Objectif Surfaces", "Actions d'Implémentation", "Actions de Contrôle MRV & PSE"]],
            use_container_width=True,
            hide_index=True,
        )


# ==============================================================================
# PAGE 6 : TRANSMISSION STARLINK & TRAÇABILITÉ CLOUD
# ==============================================================================
elif page == "starlink":
    st.title("Transmission Satellitaire Starlink & Traçabilité Complète")
    st.markdown(
        "La Concession 5220 - Isoko (Territoire d'Oshwe / Mai-Ndombe) étant située en zone forestière isolée "
        "sans couverture cellulaire fiable, l'ensemble des preuves terrain est synchronisé via des **terminaux "
        "satellitaires Starlink alimentés par énergie solaire**. Chaque transmission est horodatée (UTC) et "
        "scellée par une **empreinte cryptographique SHA-256** garantissant l'inaltérabilité des données."
    )

    st.subheader("Chaîne de Traçabilité Terrain → Satellite → Audit Investisseur")
    s1, s2, s3, s4 = st.columns(4)
    with s1:
        with st.container(border=True):
            st.markdown("### 1️⃣ Collecte Terrain")
            st.caption("Garmin inReach (polygones GPX/KML), Smartphones Android (Photos EXIF GPS) & fiches biométriques (DAP/Hauteur).")
    with s2:
        with st.container(border=True):
            st.markdown("### 2️⃣ Relais Starlink")
            st.caption("Synchronisation haut débit depuis les bases solaires (Isoko Nord, Yuki Sud) ou le kit portable Starlink Mini.")
    with s3:
        with st.container(border=True):
            st.markdown("### 3️⃣ Scellement SHA-256")
            st.caption("Horodatage UTC serveur, contrôle anti-chevauchement Shapely et génération d'une empreinte numérique unique.")
    with s4:
        with st.container(border=True):
            st.markdown("### 4️⃣ Registre MRV & PSE")
            st.caption("Mise à jour immédiate de la carte, déclenchement des jalons PSE et archivage exportable pour les auditeurs.")

    st.markdown("---")
    st.subheader("Statut des Terminaux Starlink Déployés sur la Concession 5220")
    st.dataframe(pd.DataFrame(STARLINK_HUBS), use_container_width=True, hide_index=True)

    st.markdown("---")
    st.subheader("Registre Horodaté des Transmissions Starlink (Journal d'Audit)")

    with st.expander("⚡ Simuler une transmission Starlink en direct (Démonstration Investisseur)"):
        cs1, cs2 = st.columns(2)
        hub_sim = cs1.selectbox("Station Starlink émettrice", [h["Station Relais"] for h in STARLINK_HUBS])
        type_sim = cs2.selectbox(
            "Type de preuve transmise",
            [
                "Lot de Photos Android EXIF (Vérification M+6)",
                "Tracé Polygone Garmin inReach (Nouvelle parcelle)",
                "Relevé Biométrique PSP (DAP & Hauteur)",
                "Titre Coutumier Scanné (§7.3)",
            ],
        )
        op_sim = cs1.text_input("Opérateur terrain", "ONG Forêt Verte Oshwe — Jean-Paul M.")
        vol_sim = cs2.number_input("Volume du paquet (Ko)", 20, 15000, 1250, step=50)
        if st.button("📡 Envoyer & Sceller via Starlink maintenant", type="primary"):
            now_utc = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")
            raw_sig = f"{now_utc}|{hub_sim}|{type_sim}|{op_sim}|{vol_sim}"
            new_log = {
                "Horodatage UTC": now_utc,
                "Station Starlink": hub_sim,
                "Type de Donnée": type_sim,
                "Opérateur": op_sim,
                "Volume (Ko)": int(vol_sim),
                "Empreinte SHA-256": make_sha256_short(raw_sig),
                "Statut Traçabilité": "Enregistré & Scellé (Sync Live Starlink)",
            }
            st.session_state.starlink_logs.insert(0, new_log)
            st.success(
                f"Transmission Starlink reçue à {now_utc} UTC ! Empreinte SHA-256 générée : `{new_log['Empreinte SHA-256']}`"
            )
            st.rerun()

    st.dataframe(pd.DataFrame(st.session_state.starlink_logs), use_container_width=True, hide_index=True)


# ==============================================================================
# PAGE 7 : COLLECTE TERRAIN (ANTI-CHEVAUCHEMENT SHAPELY + PHOTOS EXIF)
# ==============================================================================
elif page == "field":
    st.title("Collecte Terrain & Contrôle Géométrique Anti-Fraude")
    tab_inreach, tab_photos = st.tabs(
        ["📡 Import Garmin inReach (Contrôle Shapely)", "📱 Galerie & Upload Photos Android (EXIF)"]
    )

    with tab_inreach:
        st.subheader("Importer un tracé Garmin inReach avec contrôle mathématique sans double comptage")
        st.info(
            "Chaque polygone importé est croisé mathématiquement (`Shapely`) avec toutes les parcelles existantes "
            "et enregistré automatiquement dans le **Journal Starlink** avec empreinte SHA-256."
        )
        col1, col2 = st.columns(2)
        nom_parcelle = col1.text_input("Nom de la parcelle / du bloc", "Nouvelle Parcelle Isoko")
        act_choice = col2.selectbox("Activité PAY4FOREST associée", list(ACTIVITY_STYLES.keys()))
        zone_choice = col1.selectbox("Zone", ["Nord concession", "Sud concession", "Centre concession"])
        op_parcelle = col2.text_input("Opérateur responsable (ONG / Famille)", "ONG Forêt Verte Oshwe")
        desc_parcelle = st.text_input("Description terrain", "Périmètre relevé au Garmin inReach.")
        inreach_file = st.file_uploader("Fichier Garmin inReach", type=["gpx", "kml", "csv"])

        if inreach_file is not None:
            coords = parse_inreach_file(inreach_file)
            if coords:
                area_ha = polygon_area_ha(coords) if len(coords) >= 3 else 0.0
                lat_c = round(sum(c[0] for c in coords) / len(coords), 6)
                lon_c = round(sum(c[1] for c in coords) / len(coords), 6)
                inside = is_inside_concession(lat_c, lon_c)
                has_overlap, overlap_name, overlap_pct = check_polygon_overlap(
                    coords, st.session_state.inreach_records
                )

                if has_overlap:
                    st.error(
                        f"🚫 BLOCAGE ANTI-DOUBLE COMPTAGE : Ce polygone chevauche **{overlap_name}** "
                        f"à hauteur de **{overlap_pct}%**. Enregistrement refusé."
                    )
                else:
                    statut = (
                        "Validé (0% chevauchement Shapely)"
                        if inside
                        else "Alerte : Hors emprise Concession 5220"
                    )
                    st.success(
                        f"✅ Contrôle Shapely OK (0% chevauchement) | {len(coords)} points | "
                        f"Surface : **{area_ha} ha** | Statut : **{statut}**"
                    )
                    if st.button("✅ Enregistrer ce tracé sur la carte", type="primary"):
                        now_utc = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")
                        st.session_state.inreach_records.append(
                            {
                                "Nom": nom_parcelle,
                                "Activité": act_choice,
                                "Zone": zone_choice,
                                "Type": "Polygone + Pin (inReach)" if len(coords) >= 3 else "Waypoint (inReach)",
                                "Latitude": lat_c,
                                "Longitude": lon_c,
                                "Surface (ha)": area_ha,
                                "Date": datetime.now().strftime("%Y-%m-%d"),
                                "Opérateur": op_parcelle,
                                "Statut": statut,
                                "NDVI Sentinel-2": 0.70,
                                "Alertes Radar RADD": "0 alerte",
                                "Description": desc_parcelle,
                                "Coords": coords if len(coords) >= 3 else [],
                            }
                        )
                        hub_name = (
                            "Hub Nord — Base Isoko / Oshwe"
                            if "Nord" in zone_choice
                            else "Hub Sud — Base Yuki / Axe Kasai"
                        )
                        st.session_state.starlink_logs.insert(
                            0,
                            {
                                "Horodatage UTC": now_utc,
                                "Station Starlink": hub_name,
                                "Type de Donnée": f"Polygone inReach ({nom_parcelle} — {area_ha} ha)",
                                "Opérateur": op_parcelle,
                                "Volume (Ko)": max(12, int(len(coords) * 2)),
                                "Empreinte SHA-256": make_sha256_short(f"{nom_parcelle}|{lat_c}|{lon_c}|{now_utc}"),
                                "Statut Traçabilité": "Enregistré & Scellé (0% chevauchement)",
                            },
                        )
                        st.success("Tracé validé, ajouté sur la carte et journalisé via Starlink !")
            else:
                st.error("Aucune coordonnée GPS valide trouvée dans ce fichier.")

    with tab_photos:
        st.subheader("Importer une photographie terrain (Android EXIF)")
        c_p1, c_p2 = st.columns(2)
        p_act = c_p1.selectbox(
            "Activité documentée",
            st.session_state.activities_df["Activité PAY4FOREST"].unique(),
            key="photo_act",
        )
        p_op = c_p2.text_input("Opérateur (ONG / Famille)", "ONG Forêt Verte Oshwe")
        p_esp = c_p1.text_input("Espèce & Hauteur mesurée", "Acacia auriculiformis (H: 45 cm)")
        p_comment = c_p2.text_input("Observation terrain", "Plantation / suivi conforme au protocole.")
        photo_file = st.file_uploader("Photo originale (.jpg / .jpeg)", type=["jpg", "jpeg"])

        if photo_file is not None:
            img_bytes = photo_file.getvalue()
            lat, lon, date_exif, device = extract_exif_gps(io.BytesIO(img_bytes))
            col_img, col_meta = st.columns([1, 2])
            col_img.image(img_bytes, caption=photo_file.name, use_container_width=True)

            if lat is not None and lon is not None:
                if is_inside_concession(lat, lon):
                    statut_ph = "Preuve Géolocalisée Validée"
                    col_meta.success(f"✅ {statut_ph}")
                else:
                    statut_ph = "Alerte : GPS hors Concession 5220"
                    col_meta.warning(f"⚠️ {statut_ph}")
            else:
                statut_ph = "Non vérifiée (GPS EXIF manquant)"
                col_meta.error(f"❌ {statut_ph}")

            link = gmaps_link(lat, lon)
            col_meta.markdown(
                f"- **Latitude :** `{lat}`\n"
                f"- **Longitude :** `{lon}`\n"
                f"- **Date de prise de vue :** `{date_exif}`\n"
                f"- **Appareil :** `{device}`\n"
                + (f"- **Carte :** [📍 Ouvrir dans Google Maps]({link})" if link else "")
            )

            if col_meta.button("📥 Ajouter cette preuve au registre", type="primary"):
                now_utc = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")
                st.session_state.photo_records.append(
                    {
                        "Fichier": photo_file.name,
                        "Activité": p_act,
                        "Opérateur": p_op,
                        "Espèce": p_esp,
                        "Latitude": lat,
                        "Longitude": lon,
                        "Date EXIF": date_exif,
                        "Appareil": device,
                        "Statut": statut_ph,
                        "Commentaire": p_comment,
                        "Lien Carte": link,
                        "ImageBytes": img_bytes,
                    }
                )
                st.session_state.starlink_logs.insert(
                    0,
                    {
                        "Horodatage UTC": now_utc,
                        "Station Starlink": "Hub Nord — Base Isoko / Oshwe",
                        "Type de Donnée": f"Photo Android EXIF ({photo_file.name})",
                        "Opérateur": p_op,
                        "Volume (Ko)": max(100, int(len(img_bytes) / 1024)),
                        "Empreinte SHA-256": hashlib.sha256(img_bytes).hexdigest()[:16].upper(),
                        "Statut Traçabilité": "Enregistré & Scellé (Cloud MRV)",
                    },
                )
                st.success("Preuve photographique enregistrée et scellée via Starlink !")
                st.rerun()

        st.markdown("---")
        st.subheader("🖼️ Galerie des Preuves Photographiques Vérifiées")
        cols = st.columns(2)
        for idx, ph in enumerate(st.session_state.photo_records):
            with cols[idx % 2]:
                with st.container(border=True):
                    if ph.get("ImageBytes"):
                        st.image(ph["ImageBytes"], use_container_width=True)
                    st.markdown(f"**{ph['Fichier']}** — *{ph['Activité']}*")
                    st.caption(
                        f"👤 {ph.get('Opérateur', '-')} | 🌱 {ph.get('Espèce', '-')}\n"
                        f"📍 GPS : `{ph['Latitude']}, {ph['Longitude']}` | 📅 {ph['Date EXIF']}"
                    )
                    link = ph.get("Lien Carte") or gmaps_link(ph["Latitude"], ph["Longitude"])
                    sat_u = sentinel_link(ph["Latitude"], ph["Longitude"], zoom=15)
                    st.markdown(
                        f"✅ **{ph['Statut']}** — {ph['Commentaire']}"
                        + (f"  \n[📍 Google Maps]({link})  |  [🛰️ Copernicus Sentinel]({sat_u})" if link else "")
                    )


# ==============================================================================
# PAGE 8 : GOUVERNANCE, COFFRE-FORT DOCUMENTAIRE & EXPORT INVESTISSEUR
# ==============================================================================
elif page == "governance":
    st.title("Gouvernance (§7.1–§7.4), Coffre-Fort Documentaire & Export")

    st.subheader("Matrice des Prérequis Sociaux & Fonciers")
    st.dataframe(pd.DataFrame(GOVERNANCE_DATA), use_container_width=True, hide_index=True)

    st.markdown("---")
    st.subheader("🔐 Coffre-Fort Documentaire (Pièces Justificatives Auditables)")
    st.markdown(
        "Consultez les pièces justificatives clés (CLIP signé, modèle de titre coutumier, PV de cartographie) "
        "ou déposez de nouveaux documents PDF pour les bailleurs."
    )

    for doc in st.session_state.gov_docs:
        with st.expander(f"📄 {doc['Référence']} — {doc['Titre du Document']} ({doc['Statut']})"):
            st.caption(f"Catégorie : {doc['Catégorie']} | Date : {doc['Date']}")
            st.code(doc["Contenu_Resume"], language="text")
            st.download_button(
                label=f"⬇️ Télécharger la fiche ({doc['Référence']}.txt)",
                data=doc["Contenu_Resume"].encode("utf-8"),
                file_name=f"{doc['Référence']}.txt",
                mime="text/plain",
                key=f"dl_{doc['Référence']}",
            )

    new_doc = st.file_uploader("Ajouter une pièce justificative (PDF / Image)", type=["pdf", "png", "jpg"])
    if new_doc is not None:
        st.success(f"Document **{new_doc.name}** chargé dans le coffre-fort de cette session de démonstration.")

    st.markdown("---")
    st.subheader("📤 Exports Excel Formatés (Centrés, Notes sur Titres & Liens Sentinel)")
    excel_audit_bytes = build_excel_export(
        st.session_state.activities_df,
        st.session_state.inreach_records,
        st.session_state.photo_records,
        st.session_state.biometric_df,
        st.session_state.starlink_logs,
        st.session_state.teams_df,
        horizon_ans,
        allocation_pse,
        part_ong,
        buffer_pct,
    )
    excel_act_bytes = build_activities_excel(
        st.session_state.activities_df,
        taux_realisation,
        horizon_ans,
        allocation_pse,
        part_ong,
        buffer_pct,
    )

    c_exp1, c_exp2 = st.columns(2)
    c_exp1.download_button(
        label="📊 Télécharger le Rapport d'Audit Complet — 9 Onglets (.xlsx)",
        data=excel_audit_bytes,
        file_name=f"Projet_Isoko_Modele_Audit_v3_8_{datetime.now().strftime('%Y%m%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )
    c_exp2.download_button(
        label="📋 Télécharger le Tableau Synthétique des Activités (.xlsx)",
        data=excel_act_bytes,
        file_name=f"Projet_Isoko_Tableau_Activites_v3_8_{datetime.now().strftime('%Y%m%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
