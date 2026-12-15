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
from streamlit_folium import st_folium

# ==============================================================================
# CONFIGURATION DE LA PAGE
# ==============================================================================
st.set_page_config(
    page_title="Projet Isoko Modèle — MRV Concession 5220",
    page_icon="🌳",
    layout="wide",
    initial_sidebar_state="expanded",
)

DATA_VERSION = "v4"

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
}

# Emprise générale de contrôle GPS (Concession 5220 - Isoko)
BOUNDS = {"lat_min": -4.02, "lat_max": -3.38, "lon_min": 19.38, "lon_max": 19.86}

# Contour approximatif de la Concession 5220 d'après la carte de stratification PDF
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

# Coordonnées calibrées sur la terre ferme à l'intérieur de la Concession 5220 (hors rivière Kasai)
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
        "Statut": "Validé (Sans double comptage)",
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
        "Statut": "Validé (Sans double comptage)",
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
        "Statut": "Validé (Sans double comptage)",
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
        "Statut": "Validé (Sans double comptage)",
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
        "Statut": "Validé (Sans double comptage)",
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
        "Statut": "Validé (Sans double comptage)",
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
        "Statut": "Validé (Sans double comptage)",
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
        "Description": "Forêt dense sempervirente intacte au cœur de la concession 5220 (habitat Bonobos et Éléphants de forêt).",
        "Coords": [
            [-3.6100, 19.5750],
            [-3.6100, 19.6450],
            [-3.6700, 19.6450],
            [-3.6700, 19.5750],
        ],
    },
]

# Suivi biométrique détaillé par opérateur, espèce et évolution mensuelle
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
# INITIALISATION DE LA SESSION (AUTO-REFRESH SI VERSION MISE À JOUR)
# ==============================================================================
def init_session():
    if st.session_state.get("data_version") != DATA_VERSION:
        st.session_state.data_version = DATA_VERSION
        st.session_state.current_page = st.session_state.get("current_page", "dashboard")
        st.session_state.activities_df = pd.DataFrame(DEFAULT_ACTIVITIES)
        st.session_state.inreach_records = list(DEMO_INREACH_POINTS)
        st.session_state.biometric_df = pd.DataFrame(DEFAULT_BIOMETRIC_TRACKING)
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

        # Ajout des notes explicatives au survol dans Excel
        if header_notes:
            for key_prefix, note_text in header_notes.items():
                if h_text.startswith(key_prefix):
                    comment = Comment(note_text, "Projet Isoko Modèle")
                    comment.width = 340
                    comment.height = 115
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
                elif "Facteur" in header_val or "Surface (ha)" in header_val:
                    cell.number_format = "#,##0.0"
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


def build_excel_export(df_act, inreach_list, photo_list, bio_df, horizon_ans, prix_co2):
    output = io.BytesIO()
    df_export = df_act.copy()
    df_export["CO2 annuel cible (tCO2e/an)"] = (
        df_export["Superficie cible (ha)"] * df_export["Facteur CO2 (tCO2e/ha/an)"]
    )
    df_export[f"CO2 cumulé {horizon_ans} ans (tCO2e)"] = (
        df_export["CO2 annuel cible (tCO2e/an)"] * horizon_ans
    )
    df_export[f"Valeur carbone estimée ({prix_co2:.0f} USD/t)"] = (
        df_export[f"CO2 cumulé {horizon_ans} ans (tCO2e)"] * prix_co2
    )

    df_inreach = pd.DataFrame(
        [{k: v for k, v in r.items() if k != "Coords"} for r in inreach_list]
    )
    df_inreach["Lien Carte"] = [gmaps_link(r.get("Latitude"), r.get("Longitude")) for r in inreach_list]

    df_photos = pd.DataFrame(
        [{k: v for k, v in p.items() if k != "ImageBytes"} for p in photo_list]
    )
    df_gov = pd.DataFrame(GOVERNANCE_DATA)

    notes_activites = {
        "Date début": (
            "Date officielle de lancement opérationnel de l'activité sur la zone concernée.\n"
            "Sert de référence T0 pour le suivi pluriannuel et les audits MRV."
        ),
        "Facteur CO2": (
            "Taux moyen de séquestration ou d'évitement de carbone (en tonnes de CO2 équivalent "
            "par hectare et par an), calibré sur les références du Bassin du Congo (REDD+ / Agroforesterie)."
        ),
        "Arbres/ha": (
            "Densité cible moyenne de plantation ou de régénération (nombre d'arbres ou plants par hectare) "
            "selon l'itinéraire technique retenu."
        ),
        "CO2 annuel cible": (
            "Potentiel annuel d'impact carbone à pleine réalisation :\n"
            "Formule = Superficie cible (ha) × Facteur CO2 (tCO2e/ha/an)."
        ),
        "CO2 cumulé": (
            f"Volume total de crédits carbone générés sur l'horizon simulé de {horizon_ans} ans :\n"
            f"Formule = CO2 annuel cible × {horizon_ans} ans."
        ),
        "Valeur carbone": (
            f"Valorisation financière brute estimée sur {horizon_ans} ans au prix indicatif de {prix_co2:.0f} USD/tCO2e :\n"
            "Formule = CO2 cumulé × Prix unitaire carbone."
        ),
    }

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_export.to_excel(writer, sheet_name="Activites_PAY4FOREST", index=False)
        bio_df.to_excel(writer, sheet_name="Suivi_Croissance_Terrain", index=False)
        df_inreach.to_excel(writer, sheet_name="Preuves_Garmin_inReach", index=False)
        df_photos.to_excel(writer, sheet_name="Preuves_Photos_EXIF", index=False)
        df_gov.to_excel(writer, sheet_name="Gouvernance_Prerequis", index=False)

        style_worksheet(
            writer.sheets["Activites_PAY4FOREST"],
            "PROJET ISOKO MODÈLE (5220) — SYNTHÈSE DES ACTIVITÉS PAY4FOREST & IMPACT CARBONE",
            header_color="1B5E20",
            add_totals=True,
            numeric_cols=[6, 7, 10, 11, 12],
            header_notes=notes_activites,
        )
        style_worksheet(
            writer.sheets["Suivi_Croissance_Terrain"],
            "PROJET ISOKO MODÈLE — SUIVI BIOMÉTRIQUE, OPÉRATEURS & ÉVOLUTION MENSUELLE DES PLANTATIONS",
            header_color="2E7D32",
        )
        style_worksheet(
            writer.sheets["Preuves_Garmin_inReach"],
            "PROJET ISOKO MODÈLE — REGISTRE GÉORÉFÉRENCÉ GARMIN INREACH (SANS DOUBLE COMPTAGE)",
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
            writer.sheets["Gouvernance_Prerequis"],
            "PROJET ISOKO MODÈLE — MATRICE DE GOUVERNANCE & PRÉREQUIS (§7.1 – §7.4)",
            header_color="455A64",
        )

    output.seek(0)
    return output


# ==============================================================================
# BARRE LATÉRALE (NAVIGATION AVEC INFOBULLES AU SURVOL + SIMULATION)
# ==============================================================================
MENU_ITEMS = [
    (
        "dashboard",
        "📊 Tableau de Bord & Simulateur CO₂",
        "Vue exécutive pour investisseurs : KPIs des 25 000 ha, projections tCO₂e, valeur carbone et répartition Nord/Sud.",
    ),
    (
        "map",
        "🗺️ Cartographie SIG & Garmin inReach",
        "Carte interactive calée sur la Concession 5220 (terre ferme) : limites de la pépinière, blocs PAY4FOREST et photos géolocalisées.",
    ),
    (
        "activities",
        "📋 Activités & Suivi Biométrique",
        "Ventilation des 25 000 ha avec dates de lancement, suivi par opérateur, espèce, hauteur à J0 et évolution mensuelle (M+3, M+6, M+12).",
    ),
    (
        "field",
        "📸 Collecte Terrain (inReach & Photos)",
        "Importez des tracés Garmin inReach (.gpx/.kml/.csv) et des photos Android (.jpg) avec extraction EXIF et lien direct Google Maps.",
    ),
    (
        "governance",
        "📑 Gouvernance (§7.1–§7.4) & Export",
        "Suivi des prérequis sociaux/fonciers et téléchargement du rapport Excel avec notes explicatives au survol et liens cliquables.",
    ),
]

with st.sidebar:
    st.title("🌳 Projet Isoko Modèle")
    st.caption("Concession 5220 — Oshwe / Lukenie (RDC)")
    st.markdown("---")
    st.markdown("**Navigation** *(survolez un menu pour l'aide)*")

    for key, label, tooltip in MENU_ITEMS:
        btn_type = "primary" if st.session_state.current_page == key else "secondary"
        if st.button(label, key=f"nav_{key}", use_container_width=True, type=btn_type, help=tooltip):
            st.session_state.current_page = key
            st.rerun()

    st.markdown("---")
    st.subheader("⚙️ Paramètres de Simulation")
    taux_realisation = st.slider(
        "Taux de réalisation simulé (%)",
        10,
        100,
        100,
        step=5,
        help="Simule l'impact global selon le pourcentage d'atteinte de la cible des 25 000 ha.",
    )
    horizon_ans = st.slider(
        "Horizon du projet (années)",
        1,
        20,
        10,
        help="Durée de comptabilisation des crédits carbone (séquestration et évitement).",
    )
    prix_co2 = st.number_input(
        "Prix indicatif carbone (USD / tCO₂e)",
        5.0,
        50.0,
        15.0,
        step=1.0,
        help="Prix moyen estimé par tonne de CO₂e sur le marché volontaire ou PAY4FOREST.",
    )
    part_ong = st.slider(
        "Répartition bénéficiaires — Part ONG (%)",
        0,
        100,
        67,
        help="Ventilation cible entre ONG locales (2/3) et groupements familiaux (1/3).",
    )
    st.caption(f"ONG : **{part_ong}%** | Groupements familiaux : **{100 - part_ong}%**")

    st.markdown("---")
    if st.button("🔄 Réinitialiser la session démo", use_container_width=True):
        st.session_state.clear()
        st.rerun()

page = st.session_state.current_page

# ==============================================================================
# CALCULS GLOBAUX
# ==============================================================================
df_act = st.session_state.activities_df.copy()
df_act["Surface simulée (ha)"] = df_act["Superficie cible (ha)"] * (taux_realisation / 100.0)
df_act["CO2 annuel simulé (tCO2e/an)"] = (
    df_act["Surface simulée (ha)"] * df_act["Facteur CO2 (tCO2e/ha/an)"]
)
df_act["CO2 cumulé (tCO2e)"] = df_act["CO2 annuel simulé (tCO2e/an)"] * horizon_ans
df_act["Arbres estimés"] = (df_act["Surface simulée (ha)"] * df_act["Arbres/ha"]).astype(int)

total_cible = df_act["Superficie cible (ha)"].sum()
total_valide = df_act["Superficie validée (ha)"].sum()
total_co2_an = df_act["CO2 annuel simulé (tCO2e/an)"].sum()
total_co2_cumul = df_act["CO2 cumulé (tCO2e)"].sum()
total_arbres = df_act["Arbres estimés"].sum()
valeur_carbone = total_co2_cumul * prix_co2

# ==============================================================================
# PAGE 1 : TABLEAU DE BORD & SIMULATEUR CO2
# ==============================================================================
if page == "dashboard":
    st.title("Projet Isoko Modèle — Tableau de Bord Investisseur")
    st.markdown(
        "**Système MRV (Mesure, Rapportage et Vérification)** dédié à la transparence des activités "
        "PAY4FOREST sur la **Concession 5220 - Isoko** (Province du Mai-Ndombe, Territoire d'Oshwe, "
        "Secteur Lukenie, Groupement Batito-Sud)."
    )

    c1, c2, c3, c4 = st.columns(4)
    c1.metric(
        "Superficie Cible (sans double comptage)",
        f"{total_cible:,.0f} ha".replace(",", " "),
        f"{total_valide:,.0f} ha validés terrain".replace(",", " "),
    )
    c2.metric(
        f"Impact Carbone ({horizon_ans} ans)",
        f"{total_co2_cumul:,.0f} tCO₂e".replace(",", " "),
        f"{total_co2_an:,.0f} tCO₂e / an".replace(",", " "),
    )
    c3.metric(
        "Valeur Carbone Estimée",
        f"{valeur_carbone:,.0f} USD".replace(",", " "),
        f"@ {prix_co2:.0f} USD / tCO₂e",
    )
    c4.metric(
        "Arbres & Plants Mobilisés",
        f"{total_arbres:,.0f}".replace(",", " "),
        f"Taux simulé : {taux_realisation}%",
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
        st.subheader(f"Trajectoire Cumulée de Séquestration / Évitement ({horizon_ans} ans)")
        annees = list(range(1, horizon_ans + 1))
        co2_par_an = [total_co2_an * a for a in annees]
        fig_co2 = go.Figure()
        fig_co2.add_trace(
            go.Scatter(
                x=annees,
                y=co2_par_an,
                mode="lines+markers",
                fill="tozeroy",
                name="tCO₂e cumulées",
                line=dict(color="#2E7D32", width=3),
            )
        )
        fig_co2.update_layout(
            xaxis_title="Année",
            yaxis_title="Tonnes CO₂e cumulées",
            height=380,
        )
        st.plotly_chart(fig_co2, use_container_width=True)

    st.markdown("---")
    st.subheader("Fiche Synthétique de la Concession 5220 - Isoko")
    info_cols = st.columns(3)
    for idx, (k, v) in enumerate(CONCESSION_INFO.items()):
        info_cols[idx % 3].markdown(f"**{k} :** {v}")


# ==============================================================================
# PAGE 2 : CARTOGRAPHIE SIG & GARMIN INREACH
# ==============================================================================
elif page == "map":
    st.title("Cartographie Interactive — Suivi Spatial & Preuves Terrain")
    st.markdown(
        "Contour officiel indicatif de la **Concession 5220 - Isoko** (aligné sur la carte de stratification) "
        "avec toutes les activités positionnées en **terre ferme** (Partie Nord : 4 748 ha de zones dégradées ; "
        "Partie Sud : 11 808 ha ; Massif Central : conservation)."
    )

    m = folium.Map(location=[-3.68, 19.58], zoom_start=9, tiles=None)
    folium.TileLayer(
        tiles="https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}",
        attr="Esri Satellite",
        name="Vue Satellite (Esri)",
    ).add_to(m)
    folium.TileLayer("OpenStreetMap", name="Carte Routière (OSM)").add_to(m)

    # Contour de la Concession 5220 d'après la carte de stratification
    folium.Polygon(
        locations=CONCESSION_OUTLINE,
        color="#FF9800",
        weight=3,
        fill=True,
        fill_color="#FF9800",
        fill_opacity=0.05,
        dash_array="8, 6",
        tooltip="Limite Concession 5220 - Isoko (211 283 ha SIG / 126 231 ha forêt)",
    ).add_to(m)

    # Polygones + Pins pour CHAQUE activité
    for rec in st.session_state.inreach_records:
        style = ACTIVITY_STYLES.get(
            rec["Activité"], {"hex": "#2E7D32", "pin_color": "green", "icon": "leaf"}
        )
        color = style["hex"]
        desc = rec.get("Description", "Parcelle géorreferencée via Garmin inReach.")
        op = rec.get("Opérateur", "Non renseigné")
        map_url = gmaps_link(rec["Latitude"], rec["Longitude"])
        popup_html = (
            f"<div style='font-family:sans-serif; width:285px;'>"
            f"<h4 style='margin:0 0 6px 0; color:{color};'>{rec['Nom']}</h4>"
            f"<b>Activité :</b> {rec['Activité']}<br>"
            f"<b>Opérateur :</b> {op}<br>"
            f"<b>Zone :</b> {rec['Zone']}<br>"
            f"<b>Surface :</b> <span style='color:#1B5E20; font-weight:bold;'>{rec['Surface (ha)']} ha</span><br>"
            f"<b>Date lancement :</b> {rec['Date']}<br>"
            f"<b>Statut :</b> {rec['Statut']}<br>"
            f"<hr style='margin:6px 0;'>"
            f"<i style='font-size:12px;'>{desc}</i><br>"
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
                popup=folium.Popup(popup_html, max_width=315),
                tooltip=f"Limites : {rec['Nom']} ({rec['Surface (ha)']} ha)",
            ).add_to(m)

        folium.Marker(
            location=[rec["Latitude"], rec["Longitude"]],
            popup=folium.Popup(popup_html, max_width=315),
            tooltip=f"{rec['Nom']} — {rec['Surface (ha)']} ha",
            icon=folium.Icon(color=style["pin_color"], icon=style["icon"], prefix="fa"),
        ).add_to(m)

    # Photos Android géolocalisées avec aperçu image et lien Google Maps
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
                f"<b>Activité :</b> {ph['Activité']}<br>"
                f"<b>Opérateur :</b> {ph.get('Opérateur', '-')}<br>"
                f"<b>Espèce / Mesure :</b> {ph.get('Espèce', '-')}<br>"
                f"<b>Date EXIF :</b> {ph['Date EXIF']}<br>"
                f"<b>Statut :</b> <span style='color:#1B5E20; font-weight:bold;'>{ph['Statut']}</span><br>"
                f"<a href='{map_url}' target='_blank' style='font-size:12px;'>📍 Voir sur Google Maps</a>"
                f"</div>"
            )
            icon_color = "lightblue" if "Validée" in ph["Statut"] else "red"
            folium.Marker(
                location=[ph["Latitude"], ph["Longitude"]],
                popup=folium.Popup(p_html, max_width=295),
                tooltip=f"📸 Preuve photo : {ph['Fichier']}",
                icon=folium.Icon(color=icon_color, icon="camera", prefix="fa"),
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
        <span style="color:#0288D1;">📷</span> Photo terrain Android (EXIF vérifié)
    </div>
    """
    m.get_root().html.add_child(folium.Element(legend_html))
    folium.LayerControl().add_to(m)
    st_folium(m, width=None, height=580)

    st.subheader("Registre des Parcelles & Limites Garmin inReach")
    st.dataframe(
        pd.DataFrame(
            [{k: v for k, v in r.items() if k != "Coords"} for r in st.session_state.inreach_records]
        ),
        use_container_width=True,
    )


# ==============================================================================
# PAGE 3 : ACTIVITÉS PAY4FOREST & SUIVI BIOMÉTRIQUE (OPÉRATEURS / CROISSANCE)
# ==============================================================================
elif page == "activities":
    st.title("Activités PAY4FOREST & Suivi Biométrique Terrain")
    tab_plan, tab_bio = st.tabs(
        ["📋 Planification & Surfaces (25 000 ha)", "🌱 Traçabilité Opérateurs & Croissance des Arbres"]
    )

    with tab_plan:
        st.markdown(
            "Réplication exacte du tableau de ventilation de la Concession 5220 avec **date de démarrage** "
            "pour chaque bloc. Modifiez les facteurs CO₂ ou les surfaces validées pour simuler vos scénarios."
        )
        edited_df = st.data_editor(
            st.session_state.activities_df,
            use_container_width=True,
            num_rows="fixed",
            disabled=["ID", "Activité PAY4FOREST", "Zone", "Villages"],
        )
        if st.button("💾 Appliquer les modifications à la simulation", type="primary"):
            st.session_state.activities_df = edited_df
            st.success("Paramètres mis à jour pour votre session de simulation.")
            st.rerun()

        st.markdown("---")
        st.subheader("Avancement Terrain par Activité")
        for _, row in df_act[df_act["Superficie cible (ha)"] > 0].iterrows():
            pct = min(row["Superficie validée (ha)"] / row["Superficie cible (ha)"], 1.0)
            st.markdown(
                f"**{row['ID']} — {row['Activité PAY4FOREST']}** ({row['Zone']} | Début : `{row['Date début']}`)"
            )
            st.progress(
                pct,
                text=f"{row['Superficie validée (ha)']:,.0f} ha / {row['Superficie cible (ha)']:,.0f} ha ({pct*100:.1f}%) — "
                f"Potentiel : {row['CO2 annuel simulé (tCO2e/an)']:,.0f} tCO₂e/an".replace(",", " "),
            )

    with tab_bio:
        st.subheader("Suivi Détaillé par Opérateur, Espèce & Évolution Mensuelle")
        st.markdown(
            "Chaque parcelle est liée à un **opérateur identifié** (ONG ou groupement familial), "
            "une **espèce précise**, une **date de plantation (J0)** et des relevés périodiques de hauteur "
            "(**J0, M+3, M+6, M+12**) permettant aux investisseurs d'auditer la survie réelle des arbres."
        )

        bio_df = st.session_state.biometric_df
        st.dataframe(bio_df, use_container_width=True, hide_index=True)

        st.subheader("Courbes de Croissance Mensuelle (Hauteur moyenne en cm)")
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
        fig_growth.update_layout(height=380)
        st.plotly_chart(fig_growth, use_container_width=True)


# ==============================================================================
# PAGE 4 : COLLECTE TERRAIN (GARMIN INREACH & PHOTOS ANDROID)
# ==============================================================================
elif page == "field":
    st.title("Collecte Terrain & Vérification des Preuves")
    tab_inreach, tab_photos = st.tabs(
        ["📡 Import Garmin inReach (GPX / KML / CSV)", "📱 Galerie & Upload Photos Android (EXIF)"]
    )

    with tab_inreach:
        st.subheader("Importer un tracé ou waypoint Garmin inReach")
        st.info(
            "Importez un fichier `.gpx`, `.kml` ou `.csv` (export MapShare / Garmin Explore). "
            "Le système extrait automatiquement les coordonnées et calcule la surface en hectares."
        )
        col1, col2 = st.columns(2)
        nom_parcelle = col1.text_input("Nom de la parcelle / du bloc", "Nouvelle Parcelle Isoko")
        act_choice = col2.selectbox("Activité PAY4FOREST associée", list(ACTIVITY_STYLES.keys()))
        zone_choice = col1.selectbox("Zone", ["Nord concession", "Sud concession", "Centre concession"])
        op_parcelle = col2.text_input("Opérateur responsable (ONG / Famille)", "ONG Forêt Verte Oshwe")
        desc_parcelle = st.text_input("Explication / Description terrain", "Périmètre relevé au Garmin inReach.")
        inreach_file = st.file_uploader("Fichier Garmin inReach", type=["gpx", "kml", "csv"])

        if inreach_file is not None:
            coords = parse_inreach_file(inreach_file)
            if coords:
                area_ha = polygon_area_ha(coords) if len(coords) >= 3 else 0.0
                lat_c = round(sum(c[0] for c in coords) / len(coords), 6)
                lon_c = round(sum(c[1] for c in coords) / len(coords), 6)
                inside = is_inside_concession(lat_c, lon_c)
                statut = (
                    "Validé (Sans double comptage)"
                    if inside
                    else "Alerte : Hors emprise Concession 5220"
                )
                st.success(
                    f"{len(coords)} points extraits | Centre : ({lat_c}, {lon_c}) | "
                    f"Surface estimée : **{area_ha} ha** | Statut : **{statut}**"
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
                            "Description": desc_parcelle,
                            "Coords": coords if len(coords) >= 3 else [],
                        }
                    )
                    st.success("Tracé ajouté ! Consultez l'onglet Cartographie pour le visualiser.")
            else:
                st.error("Aucune coordonnée GPS valide trouvée dans ce fichier.")

    with tab_photos:
        st.subheader("Importer une photographie terrain (Android avec GPS activé)")
        st.info(
            "Les métadonnées EXIF (Latitude, Longitude, Date, Modèle du téléphone) sont extraites "
            "automatiquement et un lien direct vers la carte est généré."
        )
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
                st.success("Preuve photographique enregistrée dans la session !")
                st.rerun()

        st.markdown("---")
        st.subheader("🖼️ Galerie des Preuves Photographiques Vérifiées (Démo & Uploads)")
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
# PAGE 5 : GOUVERNANCE (§7.1–§7.4) & EXPORT INVESTISSEUR
# ==============================================================================
elif page == "governance":
    st.title("Gouvernance, Conformité & Export Audit Investisseur")
    st.markdown(
        "Suivi des prérequis sociaux et fonciers de la Concession 5220 - Isoko (Groupement Batito-Sud) "
        "et téléchargement du dossier d'audit Excel formaté (avec **notes explicatives au survol** "
        "et **liens cliquables vers la carte**)."
    )

    st.subheader("Matrice des Prérequis (§7.1, §7.3, §7.4)")
    st.dataframe(pd.DataFrame(GOVERNANCE_DATA), use_container_width=True, hide_index=True)

    st.markdown("---")
    st.subheader("📤 Export du Dossier d'Audit Professionnel (Excel & CSV)")
    st.markdown(
        "Le classeur Excel comprend **5 onglets formatés** : Activités PAY4FOREST (avec infobulles/notes "
        "sur chaque colonne de calcul), Suivi Biométrique & Opérateurs, Preuves Garmin inReach (avec liens carte), "
        "Preuves Photos EXIF (avec liens carte) et Gouvernance."
    )

    excel_bytes = build_excel_export(
        st.session_state.activities_df,
        st.session_state.inreach_records,
        st.session_state.photo_records,
        st.session_state.biometric_df,
        horizon_ans,
        prix_co2,
    )

    c_exp1, c_exp2 = st.columns(2)
    c_exp1.download_button(
        label="📊 Télécharger le Rapport Complet Formaté (.xlsx)",
        data=excel_bytes,
        file_name=f"Projet_Isoko_Modele_Audit_{datetime.now().strftime('%Y%m%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
    c_exp2.download_button(
        label="📄 Télécharger le Tableau des Activités (.csv)",
        data=df_act.to_csv(index=False).encode("utf-8"),
        file_name=f"Projet_Isoko_Activites_{datetime.now().strftime('%Y%m%d')}.csv",
        mime="text/csv",
    )
