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

BOUNDS = {"lat_min": -4.05, "lat_max": -3.25, "lon_min": 19.15, "lon_max": 20.05}

ACTIVITY_COLORS = {
    "Boisement ou reboisement à vocation bois-énergie": "#1B5E20",
    "Pépinière communautaire (Bois-énergie / Agroforesterie)": "#FF6F00",
    "Agroforesterie": "#0277BD",
    "Agriculture libre de déforestation": "#F9A825",
    "Régénération naturelle assistée": "#6A1B9A",
    "Conservation forestière": "#00695C",
}

DEFAULT_ACTIVITIES = [
    {
        "ID": "ACT-01",
        "Activité PAY4FOREST": "Agriculture libre de déforestation",
        "Zone": "Sud concession",
        "Villages": "Yuki, Yukikengendu, Yuki Ngolo, Yuki Kangonda",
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
        "Superficie cible (ha)": 0,
        "Superficie validée (ha)": 0,
        "Facteur CO2 (tCO2e/ha/an)": 3.5,
        "Arbres/ha": 0,
    },
]

DEMO_INREACH_POINTS = [
    {
        "Nom": "Pépinière Communautaire - Oshwe",
        "Activité": "Pépinière communautaire (Bois-énergie / Agroforesterie)",
        "Zone": "Nord concession",
        "Type": "Polygone délimité (inReach)",
        "Latitude": -3.3980,
        "Longitude": 19.4250,
        "Surface (ha)": 4.8,
        "Date": "2026-11-02",
        "Statut": "Validé (Sans double comptage)",
        "Description": "Périmètre clôturé de la pépinière centrale (capacité : 120 000 plants/an d'Acacia, cacao et espèces locales).",
        "Coords": [
            [-3.3955, 19.4220],
            [-3.3955, 19.4280],
            [-3.4005, 19.4280],
            [-3.4005, 19.4220],
        ],
    },
    {
        "Nom": "Parcelle Pilote Makala Durable - Isoko Nord",
        "Activité": "Boisement ou reboisement à vocation bois-énergie",
        "Zone": "Nord concession",
        "Type": "Polygone délimité (inReach)",
        "Latitude": -3.4120,
        "Longitude": 19.5280,
        "Surface (ha)": 45.2,
        "Date": "2026-10-12",
        "Statut": "Validé (Sans double comptage)",
        "Description": "Plantation d'espèces à croissance rapide (Acacia auriculiformis) sur terrain dégradé pour substituer le makala issu de la forêt naturelle.",
        "Coords": [
            [-3.406, 19.520],
            [-3.406, 19.536],
            [-3.418, 19.536],
            [-3.418, 19.520],
        ],
    },
    {
        "Nom": "Bloc Agroforesterie Nord - Bindja / Nongenzale",
        "Activité": "Agroforesterie",
        "Zone": "Nord concession",
        "Type": "Polygone délimité (inReach)",
        "Latitude": -3.4350,
        "Longitude": 19.6350,
        "Surface (ha)": 38.5,
        "Date": "2026-10-25",
        "Statut": "Validé (Sans double comptage)",
        "Description": "Association cultures vivrières et arbres fertilitaires/fruitiers gérée par des groupements familiaux locaux.",
        "Coords": [
            [-3.429, 19.627],
            [-3.429, 19.643],
            [-3.441, 19.643],
            [-3.441, 19.627],
        ],
    },
    {
        "Nom": "Bloc Agroforesterie Cacao & Palmier - Yuki Sud",
        "Activité": "Agroforesterie",
        "Zone": "Sud concession",
        "Type": "Polygone délimité (inReach)",
        "Latitude": -3.9150,
        "Longitude": 19.4750,
        "Surface (ha)": 62.8,
        "Date": "2026-10-18",
        "Statut": "Validé (Sans double comptage)",
        "Description": "Système agroforestier pérenne (cacao sous ombrage, palmier sélectionné et manioc) stabilisant les revenus agricoles au Sud.",
        "Coords": [
            [-3.908, 19.466],
            [-3.908, 19.484],
            [-3.922, 19.484],
            [-3.922, 19.466],
        ],
    },
    {
        "Nom": "Périmètre Agriculture Libre de Déforestation - Yuki",
        "Activité": "Agriculture libre de déforestation",
        "Zone": "Sud concession",
        "Type": "Polygone délimité (inReach)",
        "Latitude": -3.9450,
        "Longitude": 19.4150,
        "Surface (ha)": 54.0,
        "Date": "2026-11-05",
        "Statut": "Validé (Sans double comptage)",
        "Description": "Itinéraire technique agricole durable sans brûlis le long de l'axe Kasai, stoppant l'avancée du front agricole.",
        "Coords": [
            [-3.939, 19.406],
            [-3.939, 19.424],
            [-3.951, 19.424],
            [-3.951, 19.406],
        ],
    },
    {
        "Nom": "Zone Régénération Naturelle Assistée (RNA) - Yuki-Kengendu",
        "Activité": "Régénération naturelle assistée",
        "Zone": "Sud concession",
        "Type": "Polygone délimité (inReach)",
        "Latitude": -3.8850,
        "Longitude": 19.5350,
        "Surface (ha)": 32.4,
        "Date": "2026-11-08",
        "Statut": "Validé (Sans double comptage)",
        "Description": "Mise en défens participative et accompagnement de la repousse forestière naturelle sur anciennes jachères.",
        "Coords": [
            [-3.879, 19.527],
            [-3.879, 19.543],
            [-3.891, 19.543],
            [-3.891, 19.527],
        ],
    },
    {
        "Nom": "Noyau de Conservation Forestière - Massif Central",
        "Activité": "Conservation forestière",
        "Zone": "Centre concession",
        "Type": "Polygone de suivi (inReach)",
        "Latitude": -3.6500,
        "Longitude": 19.5500,
        "Surface (ha)": 420.0,
        "Date": "2026-11-10",
        "Statut": "Validé (Zone tampon biodiversité)",
        "Description": "Forêt dense intacte abritant Bonobos et Éléphants de forêt, protégée par les ceintures agroforestières Nord et Sud.",
        "Coords": [
            [-3.625, 19.520],
            [-3.625, 19.580],
            [-3.675, 19.580],
            [-3.675, 19.520],
        ],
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
    """Génère une image de démonstration réaliste avec bandeau GPS/EXIF intégré."""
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
# INITIALISATION DE LA SESSION (SANDBOX ISOLÉE PAR INVESTISSEUR)
# ==============================================================================
def init_session():
    if "current_page" not in st.session_state:
        st.session_state.current_page = "dashboard"
    if "activities_df" not in st.session_state:
        st.session_state.activities_df = pd.DataFrame(DEFAULT_ACTIVITIES)
    if "inreach_records" not in st.session_state:
        st.session_state.inreach_records = list(DEMO_INREACH_POINTS)
    if "photo_records" not in st.session_state:
        st.session_state.photo_records = [
            {
                "Fichier": "demo_pepiniere_oshwe.jpg",
                "Activité": "Boisement ou reboisement à vocation bois-énergie",
                "Latitude": -3.3982,
                "Longitude": 19.4252,
                "Date EXIF": "2026-11-02 08:55:14",
                "Appareil": "Samsung Galaxy XCover6 Pro (Démo)",
                "Statut": "Preuve Géolocalisée Validée",
                "Commentaire": "Pépinière communautaire d'Oshwe : 120 000 plants d'Acacia prêts pour la campagne.",
                "ImageBytes": generate_demo_photo_bytes(
                    "PEPINIERE OSHWE (NORD)",
                    "Plants d'Acacia - Programme Bois-Energie",
                    "-3.3982, 19.4252",
                    "2026-11-02 08:55",
                    "nursery",
                ),
            },
            {
                "Fichier": "demo_cacao_yuki.jpg",
                "Activité": "Agroforesterie",
                "Latitude": -3.9148,
                "Longitude": 19.4755,
                "Date EXIF": "2026-10-18 14:15:33",
                "Appareil": "Android Rugged Field (Démo)",
                "Statut": "Preuve Géolocalisée Validée",
                "Commentaire": "Parcelle agroforestière associée manioc-cacao sous ombrage (Sud).",
                "ImageBytes": generate_demo_photo_bytes(
                    "AGROFORESTERIE YUKI (SUD)",
                    "Association Cacao, Palmier & Manioc",
                    "-3.9148, 19.4755",
                    "2026-10-18 14:15",
                    "agro",
                ),
            },
            {
                "Fichier": "demo_agri_durable_yuki.jpg",
                "Activité": "Agriculture libre de déforestation",
                "Latitude": -3.9445,
                "Longitude": 19.4152,
                "Date EXIF": "2026-11-05 10:22:08",
                "Appareil": "Samsung Galaxy A55 (Démo)",
                "Statut": "Preuve Géolocalisée Validée",
                "Commentaire": "Culture stabilisée sans brûlis sur l'axe Kasai (Yuki).",
                "ImageBytes": generate_demo_photo_bytes(
                    "AGRICULTURE SANS BRULIS (SUD)",
                    "Itineraire technique durable - Axe Kasai",
                    "-3.9445, 19.4152",
                    "2026-11-05 10:22",
                    "agri",
                ),
            },
            {
                "Fichier": "demo_rna_yuki_kengendu.jpg",
                "Activité": "Régénération naturelle assistée",
                "Latitude": -3.8848,
                "Longitude": 19.5351,
                "Date EXIF": "2026-11-08 15:40:19",
                "Appareil": "Xiaomi Redmi Note 13 (Démo)",
                "Statut": "Preuve Géolocalisée Validée",
                "Commentaire": "Suivi de la repousse forestière naturelle à Yuki-Kengendu.",
                "ImageBytes": generate_demo_photo_bytes(
                    "REGENERATION NATURELLE (RNA)",
                    "Mise en defens et suivi de repousse",
                    "-3.8848, 19.5351",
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


def style_worksheet(ws, title_text, header_color="1B5E20", add_totals=False, numeric_cols=None):
    """Applique un formatage professionnel complet (couleurs, bordures, wrap text, largeurs auto)."""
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
    ws.row_dimensions[header_row].height = 28
    for col in range(1, max_col + 1):
        cell = ws.cell(row=header_row, column=col)
        cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    data_end_row = ws.max_row
    for row in range(header_row + 1, data_end_row + 1):
        ws.row_dimensions[row].height = 26
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)
            cell.font = Font(name="Calibri", size=10, color="212121")
            cell.border = border
            if row % 2 == 0:
                cell.fill = zebra_fill
            if isinstance(cell.value, (int, float)):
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
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 48)

    ws.freeze_panes = f"A{header_row + 1}"


def build_excel_export(df_act, inreach_list, photo_list, horizon_ans, prix_co2):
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
    df_photos = pd.DataFrame(
        [{k: v for k, v in p.items() if k != "ImageBytes"} for p in photo_list]
    )
    df_gov = pd.DataFrame(GOVERNANCE_DATA)

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_export.to_excel(writer, sheet_name="Activites_PAY4FOREST", index=False)
        df_inreach.to_excel(writer, sheet_name="Preuves_Garmin_inReach", index=False)
        df_photos.to_excel(writer, sheet_name="Preuves_Photos_EXIF", index=False)
        df_gov.to_excel(writer, sheet_name="Gouvernance_Prerequis", index=False)

        style_worksheet(
            writer.sheets["Activites_PAY4FOREST"],
            "PROJET ISOKO MODÈLE (5220) — SYNTHÈSE DES ACTIVITÉS PAY4FOREST & IMPACT CARBONE",
            header_color="1B5E20",
            add_totals=True,
            numeric_cols=[5, 6, 9, 10, 11],
        )
        style_worksheet(
            writer.sheets["Preuves_Garmin_inReach"],
            "PROJET ISOKO MODÈLE — REGISTRE GÉORÉFÉRENCÉ GARMIN INREACH (SANS DOUBLE COMPTAGE)",
            header_color="0277BD",
            add_totals=True,
            numeric_cols=[7],
        )
        style_worksheet(
            writer.sheets["Preuves_Photos_EXIF"],
            "PROJET ISOKO MODÈLE — JOURNAL DES PREUVES PHOTOGRAPHIQUES ANDROID (EXIF GPS)",
            header_color="2E7D32",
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
        "Carte interactive satellite avec les limites de la pépinière, les polygones de chaque activité PAY4FOREST et les photos géolocalisées.",
    ),
    (
        "activities",
        "📋 Suivi des Activités PAY4FOREST",
        "Tableau détaillé par village et par zone (Nord/Sud). Modifiez les facteurs CO₂ ou les hectares validés pour simuler des scénarios.",
    ),
    (
        "field",
        "📸 Collecte Terrain (inReach & Photos)",
        "Importez des tracés Garmin inReach (.gpx/.kml/.csv) et des photos Android (.jpg) avec extraction automatique des coordonnées GPS EXIF.",
    ),
    (
        "governance",
        "📑 Gouvernance (§7.1–§7.4) & Export",
        "Suivi des prérequis sociaux/fonciers (CLIP, titres coutumiers) et téléchargement du rapport d'audit Excel formaté.",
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
        "Visualisation complète des **limites de la pépinière d'Oshwe**, de l'ensemble des **blocs d'activités "
        "PAY4FOREST** (Nord, Centre et Sud) délimités via **Garmin inReach**, ainsi que des **preuves photographiques "
        "Android géolocalisées** (cliquez sur un polygone ou une caméra pour afficher les détails)."
    )

    m = folium.Map(location=[-3.66, 19.50], zoom_start=10, tiles=None)
    folium.TileLayer(
        tiles="https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}",
        attr="Esri Satellite",
        name="Vue Satellite (Esri)",
    ).add_to(m)
    folium.TileLayer("OpenStreetMap", name="Carte Routière (OSM)").add_to(m)

    folium.Rectangle(
        bounds=[[BOUNDS["lat_min"], BOUNDS["lon_min"]], [BOUNDS["lat_max"], BOUNDS["lon_max"]]],
        color="#FF9800",
        weight=2,
        fill=False,
        dash_array="6, 6",
        tooltip="Emprise indicative Concession 5220 - Isoko (211 283 ha SIG)",
    ).add_to(m)

    for rec in st.session_state.inreach_records:
        color = ACTIVITY_COLORS.get(rec["Activité"], "#2E7D32")
        desc = rec.get("Description", "Parcelle géorreferencée via Garmin inReach.")
        popup_html = (
            f"<div style='font-family:sans-serif; width:270px;'>"
            f"<h4 style='margin:0 0 6px 0; color:{color};'>{rec['Nom']}</h4>"
            f"<b>Activité :</b> {rec['Activité']}<br>"
            f"<b>Zone :</b> {rec['Zone']}<br>"
            f"<b>Surface :</b> <span style='color:#1B5E20; font-weight:bold;'>{rec['Surface (ha)']} ha</span><br>"
            f"<b>Date relevé :</b> {rec['Date']}<br>"
            f"<b>Statut :</b> {rec['Statut']}<br>"
            f"<hr style='margin:6px 0;'>"
            f"<i style='font-size:12px;'>{desc}</i>"
            f"</div>"
        )
        if rec["Coords"] and len(rec["Coords"]) >= 3:
            folium.Polygon(
                locations=rec["Coords"],
                color=color,
                weight=3,
                fill=True,
                fill_color=color,
                fill_opacity=0.40,
                popup=folium.Popup(popup_html, max_width=300),
                tooltip=f"{rec['Nom']} — {rec['Surface (ha)']} ha ({rec['Activité']})",
            ).add_to(m)
        else:
            folium.Marker(
                location=[rec["Latitude"], rec["Longitude"]],
                popup=folium.Popup(popup_html, max_width=300),
                tooltip=rec["Nom"],
                icon=folium.Icon(color="green", icon="leaf"),
            ).add_to(m)

    for ph in st.session_state.photo_records:
        if ph["Latitude"] is not None and ph["Longitude"] is not None:
            img_tag = ""
            if ph.get("ImageBytes"):
                b64 = bytes_to_b64(ph["ImageBytes"])
                img_tag = f"<img src='data:image/jpeg;base64,{b64}' style='width:100%; border-radius:6px; margin-bottom:6px;'/>"
            p_html = (
                f"<div style='font-family:sans-serif; width:260px;'>"
                f"{img_tag}"
                f"<b>📸 {ph['Fichier']}</b><br>"
                f"<b>Activité :</b> {ph['Activité']}<br>"
                f"<b>Date EXIF :</b> {ph['Date EXIF']}<br>"
                f"<b>Appareil :</b> {ph['Appareil']}<br>"
                f"<b>Statut :</b> <span style='color:#1B5E20; font-weight:bold;'>{ph['Statut']}</span><br>"
                f"<i style='font-size:12px;'>{ph['Commentaire']}</i>"
                f"</div>"
            )
            icon_color = "blue" if "Validée" in ph["Statut"] else "red"
            folium.Marker(
                location=[ph["Latitude"], ph["Longitude"]],
                popup=folium.Popup(p_html, max_width=290),
                tooltip=f"📸 Preuve photo : {ph['Fichier']}",
                icon=folium.Icon(color=icon_color, icon="camera"),
            ).add_to(m)

    legend_html = """
    <div style="position: fixed; bottom: 25px; left: 25px; z-index:9999; background-color: rgba(255,255,255,0.92);
                padding: 10px 14px; border-radius: 8px; border: 1px solid #ccc; font-size: 12px; font-family: sans-serif;">
        <b>Légende des Activités (5220)</b><br>
        <span style="color:#FF6F00;">■</span> Pépinière communautaire (Oshwe)<br>
        <span style="color:#1B5E20;">■</span> Boisement / Bois-énergie (Nord)<br>
        <span style="color:#0277BD;">■</span> Agroforesterie (Nord & Sud)<br>
        <span style="color:#F9A825;">■</span> Agriculture libre de déforestation (Sud)<br>
        <span style="color:#6A1B9A;">■</span> Régénération naturelle assistée (Sud)<br>
        <span style="color:#00695C;">■</span> Conservation forestière (Centre)<br>
        <span style="color:#1976D2;">📷</span> Photo terrain Android (EXIF vérifié)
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
# PAGE 3 : SUIVI DES ACTIVITÉS PAY4FOREST
# ==============================================================================
elif page == "activities":
    st.title("Suivi des Activités PAY4FOREST — Ventilation par Zone")
    st.markdown(
        "Réplication exacte du tableau de ventilation de la Concession 5220 (Total cible : **25 000 ha**, "
        "dont **13 200 ha au Nord** et **11 800 ha au Sud**). Modifiez les facteurs CO₂ ou les surfaces validées "
        "ci-dessous pour tester différents scénarios."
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
            f"**{row['ID']} — {row['Activité PAY4FOREST']}** ({row['Zone']} | {row['Villages']})"
        )
        st.progress(
            pct,
            text=f"{row['Superficie validée (ha)']:,.0f} ha / {row['Superficie cible (ha)']:,.0f} ha ({pct*100:.1f}%) — "
            f"Potentiel : {row['CO2 annuel simulé (tCO2e/an)']:,.0f} tCO₂e/an".replace(",", " "),
        )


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
        act_choice = col2.selectbox(
            "Activité PAY4FOREST associée",
            list(ACTIVITY_COLORS.keys()),
        )
        zone_choice = col1.selectbox("Zone", ["Nord concession", "Sud concession", "Centre concession"])
        desc_parcelle = col2.text_input("Explication / Description terrain", "Périmètre relevé au Garmin inReach.")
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
                            "Type": "Polygone délimité (inReach)" if len(coords) >= 3 else "Waypoint (inReach)",
                            "Latitude": lat_c,
                            "Longitude": lon_c,
                            "Surface (ha)": area_ha,
                            "Date": datetime.now().strftime("%Y-%m-%d"),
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
            "automatiquement. Les photos transmises via WhatsApp perdent leurs métadonnées GPS et "
            "seront signalées comme non vérifiées."
        )
        p_act = st.selectbox(
            "Activité documentée",
            st.session_state.activities_df["Activité PAY4FOREST"].unique(),
            key="photo_act",
        )
        p_comment = st.text_input("Observation terrain", "Plantation / suivi conforme au protocole.")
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

            col_meta.markdown(
                f"- **Latitude :** `{lat}`\n"
                f"- **Longitude :** `{lon}`\n"
                f"- **Date de prise de vue :** `{date_exif}`\n"
                f"- **Appareil :** `{device}`"
            )

            if col_meta.button("📥 Ajouter cette preuve au registre", type="primary"):
                st.session_state.photo_records.append(
                    {
                        "Fichier": photo_file.name,
                        "Activité": p_act,
                        "Latitude": lat,
                        "Longitude": lon,
                        "Date EXIF": date_exif,
                        "Appareil": device,
                        "Statut": statut_ph,
                        "Commentaire": p_comment,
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
                        f"📍 GPS : `{ph['Latitude']}, {ph['Longitude']}` | 📅 {ph['Date EXIF']} | 📱 {ph['Appareil']}"
                    )
                    st.markdown(f"✅ **{ph['Statut']}** — {ph['Commentaire']}")


# ==============================================================================
# PAGE 5 : GOUVERNANCE (§7.1–§7.4) & EXPORT INVESTISSEUR
# ==============================================================================
elif page == "governance":
    st.title("Gouvernance, Conformité & Export Audit Investisseur")
    st.markdown(
        "Suivi des prérequis sociaux et fonciers de la Concession 5220 - Isoko (Groupement Batito-Sud) "
        "et téléchargement du dossier d'audit Excel formaté."
    )

    st.subheader("Matrice des Prérequis (§7.1, §7.3, §7.4)")
    st.dataframe(pd.DataFrame(GOVERNANCE_DATA), use_container_width=True, hide_index=True)

    st.markdown("---")
    st.subheader("📤 Export du Dossier d'Audit Professionnel (Excel & CSV)")
    st.markdown(
        "Le fichier Excel généré inclut des **tableaux formatés avec couleurs, bordures, totaux automatiques "
        "et ajustement complet des colonnes** pour une présentation directe aux investisseurs."
    )

    excel_bytes = build_excel_export(
        st.session_state.activities_df,
        st.session_state.inreach_records,
        st.session_state.photo_records,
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
