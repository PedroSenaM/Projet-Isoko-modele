import base64
import io
import math
import xml.etree.ElementTree as ET
from datetime import datetime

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
    page_title="Projet Isoko Modèle — MRV Concession 5220 (v2)",
    page_icon="🌳",
    layout="wide",
    initial_sidebar_state="expanded",
)

DATA_VERSION = "v5"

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
    "Référence allométrique": "Chave et al. (2014) — Forêts tropicales du Bassin du Congo",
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

DEMO_RADAR_ALERTS = [
    {
        "ID Alerte": "RADD-2026-114",
        "Latitude": -3.4180,
        "Longitude": 19.5950,
        "Date Détection": "2026-11-14",
        "Surface Perturbée (ha)": 0.45,
        "Confiance": "Haute (Sentinel-1 Radar)",
        "Action Terrain": "Patrouille communautaire dépêchée — coupe makala stoppée en bordure.",
    },
    {
        "ID Alerte": "RADD-2026-119",
        "Latitude": -3.9620,
        "Longitude": 19.4550,
        "Date Détection": "2026-11-28",
        "Surface Perturbée (ha)": 0.30,
        "Confiance": "Moyenne (Sentinel-1 Radar)",
        "Action Terrain": "Vérification en cours — sensibilisation brûlis agricole.",
    },
]

DEFAULT_BIOMETRIC_TRACKING = [
    {
        "Code Parcelle": "ISO-PEP-01",
        "Activité": "Pépinière communautaire (Bois-énergie / Agroforesterie)",
        "Zone": "Nord concession",
        "Opérateur (ONG / Famille)": "ONG Forêt Verte Oshwe — Jean-Paul M.",
        "Espèce principale": "Acacia auriculiformis (Plants en sachet)",
        "Date plantation / semis": "2026-04-05",
        "Hauteur J0 (cm)": 12,
        "Hauteur M+3 (cm)": 38,
        "Hauteur M+6 (cm)": 75,
        "Hauteur M+12 (cm)": 145,
        "Taux survie (%)": 94,
        "Observation terrain": "Plants vigoureux prêts pour repiquage en bloc bois-énergie.",
    },
    {
        "Code Parcelle": "ISO-BE-05",
        "Activité": "Boisement ou reboisement à vocation bois-énergie",
        "Zone": "Nord concession",
        "Opérateur (ONG / Famille)": "ONG Forêt Verte Oshwe — Équipe Bindja",
        "Espèce principale": "Acacia auriculiformis",
        "Date plantation / semis": "2026-04-12",
        "Hauteur J0 (cm)": 35,
        "Hauteur M+3 (cm)": 95,
        "Hauteur M+6 (cm)": 185,
        "Hauteur M+12 (cm)": 340,
        "Taux survie (%)": 91,
        "Observation terrain": "Croissance rapide confirmée sur sol sablonneux dégradé (Isoko).",
    },
    {
        "Code Parcelle": "ISO-AGF-02",
        "Activité": "Agroforesterie",
        "Zone": "Sud concession",
        "Opérateur (ONG / Famille)": "Groupement Familial Yuki — Maman Marie K.",
        "Espèce principale": "Theobroma cacao (Cacao) + Ombrage Inga",
        "Date plantation / semis": "2026-05-10",
        "Hauteur J0 (cm)": 40,
        "Hauteur M+3 (cm)": 65,
        "Hauteur M+6 (cm)": 110,
        "Hauteur M+12 (cm)": 175,
        "Taux survie (%)": 89,
        "Observation terrain": "Association réussie avec manioc en première année.",
    },
    {
        "Code Parcelle": "ISO-AGF-04",
        "Activité": "Agroforesterie",
        "Zone": "Nord concession",
        "Opérateur (ONG / Famille)": "Groupement Familial Nongenzale — B. Ilunga",
        "Espèce principale": "Elaeis guineensis (Palmier sélectionné) + Arachide",
        "Date plantation / semis": "2026-07-20",
        "Hauteur J0 (cm)": 55,
        "Hauteur M+3 (cm)": 82,
        "Hauteur M+6 (cm)": 125,
        "Hauteur M+12 (cm)": 210,
        "Taux survie (%)": 93,
        "Observation terrain": "Bon enracinement ; entretien mécanique sans brûlis.",
    },
    {
        "Code Parcelle": "ISO-AGR-01",
        "Activité": "Agriculture libre de déforestation",
        "Zone": "Sud concession",
        "Opérateur (ONG / Famille)": "Coopérative Yuki-Ngolo — P. Kabongo",
        "Espèce principale": "Manioc amélioré + Haies vives Leucaena",
        "Date plantation / semis": "2026-06-15",
        "Hauteur J0 (cm)": 20,
        "Hauteur M+3 (cm)": 78,
        "Hauteur M+6 (cm)": 150,
        "Hauteur M+12 (cm)": 220,
        "Taux survie (%)": 96,
        "Observation terrain": "Rendement manioc +35% sans défrichement de forêt primaire.",
    },
    {
        "Code Parcelle": "ISO-RNA-07",
        "Activité": "Régénération naturelle assistée",
        "Zone": "Sud concession",
        "Opérateur (ONG / Famille)": "ONG Développement Durable Mai-Ndombe",
        "Espèce principale": "Millettia laurentii (Wenge) & Musanga (Repousse)",
        "Date plantation / semis": "2026-08-05",
        "Hauteur J0 (cm)": 45,
        "Hauteur M+3 (cm)": 88,
        "Hauteur M+6 (cm)": 140,
        "Hauteur M+12 (cm)": 245,
        "Taux survie (%)": 88,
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

PSE_MILESTONES = [
    {
        "Jalon": "Jalon 1 — Délimitation & Plantation (J0)",
        "Part Paiement (%)": 30,
        "Preuve MRV Exigée": "Polygone Garmin inReach validé (0% chevauchement Shapely) + Titre coutumier",
        "Statut Vérification": "Validé sur 3 730 ha",
    },
    {
        "Jalon": "Jalon 2 — Reprise & Entretien (M+6)",
        "Part Paiement (%)": 30,
        "Preuve MRV Exigée": "Photos Android EXIF géolocalisées + Taux de survie biométrique > 80%",
        "Statut Vérification": "En cours (Survie moy. 91,8%)",
    },
    {
        "Jalon": "Jalon 3 — Consolidation & Satellite (M+12)",
        "Part Paiement (%)": 40,
        "Preuve MRV Exigée": "0 alerte Radar Sentinel-1 RADD + Hausse NDVI Sentinel-2 confirmée",
        "Statut Vérification": "Programmé (T4 2027)",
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


def gmaps_link(lat, lon):
    if lat is None or lon is None:
        return ""
    return f"https://www.google.com/maps?q={lat},{lon}"


# ==============================================================================
# CONTRÔLE MATHÉMATIQUE SANS DOUBLE COMPTAGE (SHAPELY)
# ==============================================================================
def check_polygon_overlap(new_coords, existing_records):
    """Vérifie mathématiquement si un nouveau polygone chevauche une parcelle existante."""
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
        st.session_state.activities_df = pd.DataFrame(DEFAULT_ACTIVITIES)
        st.session_state.inreach_records = list(DEMO_INREACH_POINTS)
        st.session_state.biometric_df = pd.DataFrame(DEFAULT_BIOMETRIC_TRACKING)
        st.session_state.gov_docs = list(GOVERNANCE_DOCS)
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
    header_color="1B5E20",
    add_totals=False,
    numeric_cols=None,
    header_notes=None,
    link_col_name=None,
):
    ws.insert_rows(1, 2)
    max_col = ws.max_column
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    title_cell = ws.cell(row=1, column=1, value=title_text)
    title_cell.font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    title_cell.fill = PatternFill(start_color="0D3B1E", end_color="0D3B1E", fill_type="solid")
    title_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 8

    header_fill = PatternFill(start_color=header_color, end_color=header_color, fill_type="solid")
    zebra_fill = PatternFill(start_color="F1F8E9", end_color="F1F8E9", fill_type="solid")
    total_fill = PatternFill(start_color="DCEDC8", end_color="DCEDC8", fill_type="solid")
    thin_side = Side(style="thin", color="CFD8DC")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    header_row = 3
    ws.row_dimensions[header_row].height = 30
    link_col_idx = None

    for col in range(1, max_col + 1):
        cell = ws.cell(row=header_row, column=col)
        h_text = str(cell.value or "")
        cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

        if link_col_name and h_text == link_col_name:
            link_col_idx = col

        if header_notes:
            for key_prefix, note_text in header_notes.items():
                if h_text.startswith(key_prefix):
                    comment = Comment(note_text, "Projet Isoko Modèle")
                    comment.width = 350
                    comment.height = 120
                    cell.comment = comment
                    break

    data_end_row = ws.max_row
    for row in range(header_row + 1, data_end_row + 1):
        ws.row_dimensions[row].height = 26
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)
            cell.font = Font(name="Calibri", size=10, color="212121")
            cell.border = border
            if row % 2 == 0:
                cell.fill = zebra_fill

            if link_col_idx and col == link_col_idx and cell.value and str(cell.value).startswith("http"):
                url = str(cell.value)
                cell.value = "Ouvrir sur la carte (Google Maps)"
                cell.hyperlink = url
                cell.font = Font(name="Calibri", size=10, color="0563C1", underline="single")
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif isinstance(cell.value, (int, float)):
                cell.alignment = Alignment(horizontal="right", vertical="center")
                header_val = str(ws.cell(row=header_row, column=col).value or "")
                if "USD" in header_val or "$" in header_val:
                    cell.number_format = '#,##0 "USD"'
                elif "Facteur" in header_val or "Surface (ha)" in header_val or "NDVI" in header_val:
                    cell.number_format = "#,##0.00"
                elif "Latitude" in header_val or "Longitude" in header_val:
                    cell.number_format = "0.0000"
                else:
                    cell.number_format = "#,##0"
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    if add_totals and numeric_cols:
        tot_row = data_end_row + 1
        ws.row_dimensions[tot_row].height = 26
        ws.cell(row=tot_row, column=1, value="TOTAL").font = Font(name="Calibri", size=11, bold=True)
        for col in range(1, max_col + 1):
            c = ws.cell(row=tot_row, column=col)
            c.fill = total_fill
            c.border = border
            if col in numeric_cols:
                col_letter = get_column_letter(col)
                c.value = f"=SUM({col_letter}{header_row+1}:{col_letter}{data_end_row})"
                c.font = Font(name="Calibri", size=11, bold=True)
                c.alignment = Alignment(horizontal="right", vertical="center")
                header_val = str(ws.cell(row=header_row, column=col).value or "")
                c.number_format = '#,##0 "USD"' if ("$" in header_val or "USD" in header_val) else "#,##0"

    for col in range(1, max_col + 1):
        col_letter = get_column_letter(col)
        max_len = 0
        for row in range(header_row, ws.max_row + 1):
            val = ws.cell(row=row, column=col).value
            if val is not None and not str(val).startswith("="):
                max_len = max(max_len, len(str(val)))
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 15), 48)

    ws.freeze_panes = f"A{header_row + 1}"


def build_excel_export(df_act, inreach_list, photo_list, bio_df, horizon_ans, prix_co2, buffer_pct):
    output = io.BytesIO()
    df_export = df_act.copy()
    df_export["CO2 brut annuel (tCO2e/an)"] = (
        df_export["Superficie cible (ha)"] * df_export["Facteur CO2 (tCO2e/ha/an)"]
    )
    df_export[f"CO2 net annuel (-{buffer_pct}% buffer)"] = (
        df_export["CO2 brut annuel (tCO2e/an)"] * (1 - buffer_pct / 100.0)
    )
    df_export[f"CO2 net cumulé {horizon_ans} ans (tCO2e)"] = (
        df_export[f"CO2 net annuel (-{buffer_pct}% buffer)"] * horizon_ans
    )
    df_export[f"Valeur nette estimée ({prix_co2:.0f} USD/t)"] = (
        df_export[f"CO2 net cumulé {horizon_ans} ans (tCO2e)"] * prix_co2
    )

    df_inreach = pd.DataFrame(
        [{k: v for k, v in r.items() if k != "Coords"} for r in inreach_list]
    )
    df_inreach["Lien Carte"] = [gmaps_link(r.get("Latitude"), r.get("Longitude")) for r in inreach_list]

    df_photos = pd.DataFrame(
        [{k: v for k, v in p.items() if k != "ImageBytes"} for p in photo_list]
    )
    df_gov = pd.DataFrame(GOVERNANCE_DATA)
    df_agr = pd.DataFrame(MAKALA_TRANSITION_AGR)

    notes_activites = {
        "Date début": (
            "Date officielle de lancement opérationnel de l'activité.\n"
            "Sert de référence T0 pour le suivi biométrique et les jalons PSE."
        ),
        "Facteur CO2": (
            "Taux moyen de séquestration ou d'évitement (tCO2e/ha/an), basé sur les équations "
            "allométriques tropicales (Chave et al., 2014) et références REDD+ Bassin du Congo."
        ),
        "Arbres/ha": "Densité cible moyenne de plantation ou de régénération par hectare.",
        "CO2 brut annuel": "Impact carbone théorique avant déduction de la réserve de risque (Superficie × Facteur CO2).",
        "CO2 net annuel": (
            f"Volume annuel commercialisable après déduction du Buffer de Risque/Permanence de {buffer_pct}% "
            "(couverture mortalité, incendies et fuites/leakage)."
        ),
        "CO2 net cumulé": f"Volume net cumulé sur {horizon_ans} ans après déduction du buffer de {buffer_pct}%.",
        "Valeur nette": f"Valorisation financière nette estimée sur {horizon_ans} ans à {prix_co2:.0f} USD/tCO2e.",
    }

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_export.to_excel(writer, sheet_name="Activites_PAY4FOREST", index=False)
        bio_df.to_excel(writer, sheet_name="Suivi_Croissance_Terrain", index=False)
        df_inreach.to_excel(writer, sheet_name="Preuves_Garmin_inReach", index=False)
        df_photos.to_excel(writer, sheet_name="Preuves_Photos_EXIF", index=False)
        df_agr.to_excel(writer, sheet_name="Transition_Makala_AGR", index=False)
        df_gov.to_excel(writer, sheet_name="Gouvernance_Prerequis", index=False)

        style_worksheet(
            writer.sheets["Activites_PAY4FOREST"],
            f"PROJET ISOKO MODÈLE (5220) — SYNTHÈSE PAY4FOREST & CARBONE NET (BUFFER {buffer_pct}%)",
            header_color="1B5E20",
            add_totals=True,
            numeric_cols=[6, 7, 10, 11, 12, 13],
            header_notes=notes_activites,
        )
        style_worksheet(
            writer.sheets["Suivi_Croissance_Terrain"],
            "PROJET ISOKO MODÈLE — SUIVI BIOMÉTRIQUE, OPÉRATEURS & ÉVOLUTION MENSUELLE",
            header_color="2E7D32",
        )
        style_worksheet(
            writer.sheets["Preuves_Garmin_inReach"],
            "PROJET ISOKO MODÈLE — PARCELLES GARMIN INREACH & CONTRÔLE SATELLITE (SHAPELY 0% CHEVAUCHEMENT)",
            header_color="0277BD",
            add_totals=True,
            numeric_cols=[7],
            link_col_name="Lien Carte",
        )
        style_worksheet(
            writer.sheets["Preuves_Photos_EXIF"],
            "PROJET ISOKO MODÈLE — JOURNAL DES PREUVES PHOTOGRAPHIQUES ANDROID (EXIF GPS)",
            header_color="2E7D32",
            link_col_name="Lien Carte",
        )
        style_worksheet(
            writer.sheets["Transition_Makala_AGR"],
            "PROJET ISOKO MODÈLE — PLAN DE TRANSITION MAKALA & AGR (ANNÉES 1 À 5)",
            header_color="E65100",
        )
        style_worksheet(
            writer.sheets["Gouvernance_Prerequis"],
            "PROJET ISOKO MODÈLE — MATRICE DE GOUVERNANCE & PRÉREQUIS (§7.1 – §7.4)",
            header_color="455A64",
        )

    output.seek(0)
    return output


# ==============================================================================
# BARRE LATÉRALE (NAVIGATION + SIMULATEUR AVEC BUFFER DE RISQUE)
# ==============================================================================
MENU_ITEMS = [
    (
        "dashboard",
        "📊 Tableau de Bord & Carbone Net",
        "Vue investisseur : 25 000 ha, CO₂ brut vs net après Buffer de Risque (15–20%), référence allométrique Chave et al.",
    ),
    (
        "map",
        "🗺️ SIG, inReach & Radar Satellite",
        "Carte Concession 5220 avec triangulation indépendante : polygones inReach, alertes Radar Sentinel-1 RADD et NDVI Sentinel-2.",
    ),
    (
        "activities",
        "📋 Activités, Biométrie & Transition",
        "Ventilation 25 000 ha, suivi biométrique par opérateur/espèce, et plan de transition Makala (AGR Années 1–5).",
    ),
    (
        "pse",
        "💶 Paiements PSE par Jalons",
        "Mécanisme de décaissement basé sur les résultats (30% J0, 30% M+6, 40% M+12) réparti entre ONG (2/3) et familles (1/3).",
    ),
    (
        "field",
        "📸 Collecte Terrain (Anti-Chevauchement)",
        "Import Garmin inReach avec contrôle mathématique Shapely (blocage si chevauchement > 0%) et upload photos Android EXIF.",
    ),
    (
        "governance",
        "📑 Gouvernance, Coffre-Fort & Export",
        "Matrice §7.1–§7.4, coffre-fort documentaire (CLIP, titres coutumiers) et export Excel d'audit complet.",
    ),
]

with st.sidebar:
    st.title("🌳 Projet Isoko Modèle")
    st.caption("Concession 5220 — MRV Audit-Ready (v2)")
    st.markdown("---")
    st.markdown("**Navigation** *(survolez un menu pour l'aide)*")

    for key, label, tooltip in MENU_ITEMS:
        btn_type = "primary" if st.session_state.current_page == key else "secondary"
        if st.button(label, key=f"nav_{key}", use_container_width=True, type=btn_type, help=tooltip):
            st.session_state.current_page = key
            st.rerun()

    st.markdown("---")
    st.subheader("⚙️ Simulateur Conservateur")
    taux_realisation = st.slider(
        "Taux de réalisation simulé (%)",
        10,
        100,
        100,
        step=5,
        help="Pourcentage d'atteinte de la cible des 25 000 ha.",
    )
    buffer_pct = st.slider(
        "Buffer de Risque / Permanence (%)",
        10,
        30,
        20,
        step=5,
        help="Réserve de sécurité standard (15–20%) couvrant mortalité, incendies et fuites (leakage).",
    )
    horizon_ans = st.slider(
        "Horizon du projet (années)",
        1,
        20,
        10,
        help="Durée de comptabilisation des crédits carbone.",
    )
    prix_co2 = st.number_input(
        "Prix indicatif carbone (USD / tCO₂e)",
        5.0,
        50.0,
        15.0,
        step=1.0,
        help="Prix moyen estimé par tonne de CO₂e nette.",
    )
    part_ong = st.slider(
        "Répartition PSE — Part ONG (%)",
        0,
        100,
        67,
        help="Ventilation cible : 2/3 ONG locales, 1/3 groupements familiaux.",
    )
    st.caption(f"ONG : **{part_ong}%** | Groupements familiaux : **{100 - part_ong}%**")

    st.markdown("---")
    if st.button("🔄 Réinitialiser la session démo", use_container_width=True):
        st.session_state.clear()
        st.rerun()

page = st.session_state.current_page

# ==============================================================================
# CALCULS GLOBAUX (BRUT VS NET APRÈS BUFFER)
# ==============================================================================
df_act = st.session_state.activities_df.copy()
df_act["Surface simulée (ha)"] = df_act["Superficie cible (ha)"] * (taux_realisation / 100.0)
df_act["CO2 brut annuel (tCO2e/an)"] = (
    df_act["Surface simulée (ha)"] * df_act["Facteur CO2 (tCO2e/ha/an)"]
)
df_act["CO2 net annuel (tCO2e/an)"] = df_act["CO2 brut annuel (tCO2e/an)"] * (1 - buffer_pct / 100.0)
df_act["CO2 net cumulé (tCO2e)"] = df_act["CO2 net annuel (tCO2e/an)"] * horizon_ans
df_act["Arbres estimés"] = (df_act["Surface simulée (ha)"] * df_act["Arbres/ha"]).astype(int)

total_cible = df_act["Superficie cible (ha)"].sum()
total_valide = df_act["Superficie validée (ha)"].sum()
total_co2_brut_cumul = df_act["CO2 brut annuel (tCO2e/an)"].sum() * horizon_ans
total_co2_net_an = df_act["CO2 net annuel (tCO2e/an)"].sum()
total_co2_net_cumul = df_act["CO2 net cumulé (tCO2e)"].sum()
total_buffer_cumul = total_co2_brut_cumul - total_co2_net_cumul
total_arbres = df_act["Arbres estimés"].sum()
valeur_carbone_nette = total_co2_net_cumul * prix_co2

# ==============================================================================
# PAGE 1 : TABLEAU DE BORD & CARBONE NET
# ==============================================================================
if page == "dashboard":
    st.title("Projet Isoko Modèle — Tableau de Bord Investisseur")
    st.markdown(
        "**Système MRV Audit-Ready** intégrant triangulation satellitaire (**Sentinel-1/2**), "
        "contrôle géométrique **sans double comptage (Shapely)**, **Buffer de Permanence ({0}%)** "
        "et équations allométriques de référence (*Chave et al., 2014*).".format(buffer_pct)
    )

    c1, c2, c3, c4 = st.columns(4)
    c1.metric(
        "Superficie Cible (0% chevauchement)",
        f"{total_cible:,.0f} ha".replace(",", " "),
        f"{total_valide:,.0f} ha validés terrain".replace(",", " "),
    )
    c2.metric(
        f"CO₂ Net Commercialisable ({horizon_ans} ans)",
        f"{total_co2_net_cumul:,.0f} tCO₂e".replace(",", " "),
        f"-{buffer_pct}% buffer ({total_buffer_cumul:,.0f} t réservées)".replace(",", " "),
    )
    c3.metric(
        "Valeur Carbone Nette Estimée",
        f"{valeur_carbone_nette:,.0f} USD".replace(",", " "),
        f"@ {prix_co2:.0f} USD / tCO₂e nette",
    )
    c4.metric(
        "Arbres & Plants Mobilisés",
        f"{total_arbres:,.0f}".replace(",", " "),
        f"Taux survie moyen : 91,8%",
    )

    st.markdown("---")
    col_g1, col_g2 = st.columns(2)

    with col_g1:
        st.subheader("Ventilation des Surfaces : Nord vs Sud")
        df_zone = (
            df_act[df_act["Superficie cible (ha)"] > 0]
            .groupby(["Zone", "Activité PAY4FOREST"], as_index=False)["Superficie cible (ha)"]
            .sum()
        )
        fig_zone = px.bar(
            df_zone,
            x="Zone",
            y="Superficie cible (ha)",
            color="Activité PAY4FOREST",
            barmode="stack",
            text_auto=True,
            color_discrete_sequence=px.colors.qualitative.Safe,
        )
        fig_zone.update_layout(height=380, legend_title_text="Activité")
        st.plotly_chart(fig_zone, use_container_width=True)

    with col_g2:
        st.subheader(f"Carbone Net vs Réserve Buffer ({horizon_ans} ans)")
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
                name=f"CO₂ Net Commercialisable (-{buffer_pct}%)",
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
        "Croisement indépendant des relevés **Garmin inReach** + **Photos EXIF** avec la veille satellitaire "
        "**Sentinel-1 RADD (Radar anti-nuages)** et l'indice de biomasse **Sentinel-2 NDVI**."
    )

    c_sat1, c_sat2, c_sat3 = st.columns(3)
    c_sat1.metric("Alertes Radar RADD (Parcelles validées)", "0 alerte", "Intégrité 100% confirmée")
    c_sat2.metric("Alertes Radar RADD (Périphérie)", f"{len(DEMO_RADAR_ALERTS)} alertes", "Patrouilles activées")
    c_sat3.metric("NDVI Moyen Sentinel-2 (Forêt & Blocs)", "0,71", "+0,04 vs T0 (gain biomasse)")

    show_radar = st.checkbox("🛰️ Afficher la couche d'alertes Radar Sentinel-1 RADD (périphérie)", value=True)

    m = folium.Map(location=[-3.68, 19.58], zoom_start=9, tiles=None)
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
        popup_html = (
            f"<div style='font-family:sans-serif; width:290px;'>"
            f"<h4 style='margin:0 0 6px 0; color:{color};'>{rec['Nom']}</h4>"
            f"<b>Activité :</b> {rec['Activité']}<br>"
            f"<b>Opérateur :</b> {rec.get('Opérateur', '-')}<br>"
            f"<b>Surface :</b> <span style='color:#1B5E20; font-weight:bold;'>{rec['Surface (ha)']} ha</span><br>"
            f"<b>NDVI Sentinel-2 :</b> {rec.get('NDVI Sentinel-2', 0.70)} | <b>RADD :</b> {rec.get('Alertes Radar RADD', '0 alerte')}<br>"
            f"<b>Statut :</b> {rec['Statut']}<br>"
            f"<hr style='margin:6px 0;'>"
            f"<i style='font-size:12px;'>{rec.get('Description', '')}</i><br>"
            f"<a href='{map_url}' target='_blank' style='font-size:12px;'>📍 Ouvrir dans Google Maps</a>"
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
                popup=folium.Popup(popup_html, max_width=320),
                tooltip=f"Limites : {rec['Nom']} ({rec['Surface (ha)']} ha)",
            ).add_to(m)

        folium.Marker(
            location=[rec["Latitude"], rec["Longitude"]],
            popup=folium.Popup(popup_html, max_width=320),
            tooltip=f"{rec['Nom']} — {rec['Surface (ha)']} ha",
            icon=folium.Icon(color=style["pin_color"], icon=style["icon"], prefix="fa"),
        ).add_to(m)

    if show_radar:
        for al in DEMO_RADAR_ALERTS:
            al_html = (
                f"<div style='font-family:sans-serif; width:250px;'>"
                f"<h4 style='margin:0 0 6px 0; color:#D32F2F;'>🛰️ Alerte {al['ID Alerte']}</h4>"
                f"<b>Capteur :</b> {al['Confiance']}<br>"
                f"<b>Date :</b> {al['Date Détection']}<br>"
                f"<b>Surface :</b> {al['Surface Perturbée (ha)']} ha<br>"
                f"<b>Action :</b> {al['Action Terrain']}"
                f"</div>"
            )
            folium.Marker(
                location=[al["Latitude"], al["Longitude"]],
                popup=folium.Popup(al_html, max_width=280),
                tooltip=f"🛰️ Alerte Radar RADD : {al['ID Alerte']}",
                icon=folium.Icon(color="red", icon="exclamation-triangle", prefix="fa"),
            ).add_to(m)

    for ph in st.session_state.photo_records:
        if ph["Latitude"] is not None and ph["Longitude"] is not None:
            img_tag = ""
            if ph.get("ImageBytes"):
                b64 = bytes_to_b64(ph["ImageBytes"])
                img_tag = f"<img src='data:image/jpeg;base64,{b64}' style='width:100%; border-radius:6px; margin-bottom:6px;'/>"
            map_url = ph.get("Lien Carte") or gmaps_link(ph["Latitude"], ph["Longitude"])
            p_html = (
                f"<div style='font-family:sans-serif; width:265px;'>"
                f"{img_tag}"
                f"<b>📸 {ph['Fichier']}</b><br>"
                f"<b>Opérateur :</b> {ph.get('Opérateur', '-')}<br>"
                f"<b>Espèce :</b> {ph.get('Espèce', '-')}<br>"
                f"<b>Date EXIF :</b> {ph['Date EXIF']}<br>"
                f"<a href='{map_url}' target='_blank' style='font-size:12px;'>📍 Voir sur Google Maps</a>"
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
        <span style="color:#0288D1;">📷</span> Photo Android (EXIF vérifié)<br>
        <span style="color:#D32F2F;">⚠️</span> Alerte Radar Sentinel-1 RADD
    </div>
    """
    m.get_root().html.add_child(folium.Element(legend_html))
    folium.LayerControl().add_to(m)
    st_folium(m, width=None, height=560)

    st.subheader("Registre Spatial & Indicateurs Satellitaires")
    st.dataframe(
        pd.DataFrame(
            [{k: v for k, v in r.items() if k != "Coords"} for r in st.session_state.inreach_records]
        ),
        use_container_width=True,
    )


# ==============================================================================
# PAGE 3 : ACTIVITÉS, BIOMÉTRIE & PLAN DE TRANSITION MAKALA (AGR)
# ==============================================================================
elif page == "activities":
    st.title("Activités PAY4FOREST, Biométrie & Transition Makala")
    tab_plan, tab_bio, tab_agr = st.tabs(
        [
            "📋 Planification (25 000 ha)",
            "🌱 Opérateurs & Croissance",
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
                f"CO₂ net : {row['CO2 net annuel (tCO2e/an)']:,.0f} tCO₂e/an".replace(",", " "),
            )

    with tab_bio:
        st.subheader("Traçabilité par Opérateur, Espèce & Évolution Mensuelle")
        bio_df = st.session_state.biometric_df
        st.dataframe(bio_df, use_container_width=True, hide_index=True)

        bio_melt = bio_df.melt(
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
# PAGE 4 : PAIEMENTS BASÉS SUR LES RÉSULTATS (PSE PAR JALONS)
# ==============================================================================
elif page == "pse":
    st.title("Paiements pour Services Environnementaux (PSE) par Jalons")
    st.markdown(
        "Mécanisme de décaissement conditionné aux **preuves MRV vérifiées** (inReach, Photos EXIF et Satellite), "
        "garantissant aux investisseurs que les fonds ne sont libérés qu'après constat de résultats réels."
    )

    budget_ha = st.number_input("Allocation PSE indicative par hectare validé (USD / ha)", 50, 500, 150, step=10)
    enveloppe_totale = total_valide * budget_ha
    enveloppe_ong = enveloppe_totale * (part_ong / 100.0)
    enveloppe_fam = enveloppe_totale * ((100 - part_ong) / 100.0)

    c1, c2, c3 = st.columns(3)
    c1.metric("Enveloppe PSE (Surfaces validées)", f"{enveloppe_totale:,.0f} USD".replace(",", " "), f"{total_valide:,.0f} ha × {budget_ha} USD")
    c2.metric(f"Part ONG locales ({part_ong}%)", f"{enveloppe_ong:,.0f} USD".replace(",", " "))
    c3.metric(f"Part Groupements familiaux ({100 - part_ong}%)", f"{enveloppe_fam:,.0f} USD".replace(",", " "))

    st.markdown("---")
    st.subheader("Calendrier de Décaissement Conditionnel (30% / 30% / 40%)")
    df_pse = pd.DataFrame(PSE_MILESTONES)
    df_pse["Montant Tranche (USD)"] = (enveloppe_totale * df_pse["Part Paiement (%)"] / 100.0).round(0).astype(int)
    st.dataframe(df_pse, use_container_width=True, hide_index=True)


# ==============================================================================
# PAGE 5 : COLLECTE TERRAIN (ANTI-CHEVAUCHEMENT SHAPELY + PHOTOS EXIF)
# ==============================================================================
elif page == "field":
    st.title("Collecte Terrain & Contrôle Géométrique Anti-Fraude")
    tab_inreach, tab_photos = st.tabs(
        ["📡 Import Garmin inReach (Contrôle Shapely)", "📱 Galerie & Upload Photos Android (EXIF)"]
    )

    with tab_inreach:
        st.subheader("Importer un tracé Garmin inReach avec contrôle mathématique sans double comptage")
        st.info(
            "Chaque polygone importé est croisé mathématiquement (`Shapely`) avec toutes les parcelles existantes. "
            "En cas de chevauchement (> 0%), l'enregistrement est **automatiquement bloqué**."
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
                        st.success("Tracé validé et ajouté sur la carte !")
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
                st.success("Preuve photographique enregistrée !")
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
                    st.markdown(
                        f"✅ **{ph['Statut']}** — {ph['Commentaire']}"
                        + (f"  \n[📍 Localiser cette photo sur la carte]({link})" if link else "")
                    )


# ==============================================================================
# PAGE 6 : GOUVERNANCE, COFFRE-FORT DOCUMENTAIRE & EXPORT INVESTISSEUR
# ==============================================================================
elif page == "governance":
    st.title("Gouvernance (§7.1–§7.4), Coffre-Fort Documentaire & Export")

    st.subheader("Matrice des Prérequis Sociaux & Fonciers")
    st.dataframe(pd.DataFrame(GOVERNANCE_DATA), use_container_width=True, hide_index=True)

    st.markdown("---")
    st.subheader("🔐 Coffre-Fort Documentaire (Pièces Justificatives Auditables)")
    st.markdown(
        "Consultez les pièces justificatives clés (CLIP signé, modèle de titre coutumier, PV de cartographie) "
        "ou déposez de nouveaux documents PDF pour les investisseurs."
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
    st.subheader("📤 Export du Dossier d'Audit Complet (Excel 6 Onglets & CSV)")
    excel_bytes = build_excel_export(
        st.session_state.activities_df,
        st.session_state.inreach_records,
        st.session_state.photo_records,
        st.session_state.biometric_df,
        horizon_ans,
        prix_co2,
        buffer_pct,
    )

    c_exp1, c_exp2 = st.columns(2)
    c_exp1.download_button(
        label="📊 Télécharger le Rapport d'Audit Complet (.xlsx)",
        data=excel_bytes,
        file_name=f"Projet_Isoko_Modele_Audit_v2_{datetime.now().strftime('%Y%m%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
    c_exp2.download_button(
        label="📄 Télécharger le Tableau des Activités (.csv)",
        data=df_act.to_csv(index=False).encode("utf-8"),
        file_name=f"Projet_Isoko_Activites_v2_{datetime.now().strftime('%Y%m%d')}.csv",
        mime="text/csv",
    )
```[cite: 29]
