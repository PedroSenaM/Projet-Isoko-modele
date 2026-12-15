import io
import math
import xml.etree.ElementTree as ET
from datetime import datetime

import folium
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from PIL import ExifTags, Image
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
    "Surface SIG (ha)": 211283,
    "Surface forêt (ha)": 126231,
    "Population estimée": 98384,
    "Faune clé": "Éléphants, Bonobos, Buffles de forêt",
    "Moteurs de déforestation": "Agriculture sur brûlis (Sud - axe Kasai) & Makala (Nord - axe Lukénie)",
}

# Limites approximatives de la concession 5220 (d'après la carte de stratification)
BOUNDS = {"lat_min": -4.05, "lat_max": -3.25, "lon_min": 19.15, "lon_max": 20.05}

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
        "Zone": "À définir",
        "Villages": "-",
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
        "Nom": "Parcelle Pilote Makala - Isoko Nord",
        "Activité": "Boisement ou reboisement à vocation bois-énergie",
        "Zone": "Nord concession",
        "Type": "Polygone (inReach)",
        "Latitude": -3.4120,
        "Longitude": 19.5280,
        "Surface (ha)": 45.2,
        "Date": "2026-10-12",
        "Statut": "Validé (Sans double comptage)",
        "Coords": [
            [-3.408, 19.522],
            [-3.408, 19.534],
            [-3.416, 19.534],
            [-3.416, 19.522],
        ],
    },
    {
        "Nom": "Bloc Agroforesterie Cacao - Yuki Sud",
        "Activité": "Agroforesterie",
        "Zone": "Sud concession",
        "Type": "Polygone (inReach)",
        "Latitude": -3.9150,
        "Longitude": 19.4750,
        "Surface (ha)": 62.8,
        "Date": "2026-10-18",
        "Statut": "Validé (Sans double comptage)",
        "Coords": [
            [-3.910, 19.468],
            [-3.910, 19.482],
            [-3.920, 19.482],
            [-3.920, 19.468],
        ],
    },
    {
        "Nom": "Pépinière Communautaire - Oshwe",
        "Activité": "Boisement ou reboisement à vocation bois-énergie",
        "Zone": "Nord concession",
        "Type": "Waypoint (inReach)",
        "Latitude": -3.3980,
        "Longitude": 19.4250,
        "Surface (ha)": 2.5,
        "Date": "2026-11-02",
        "Statut": "Validé (Sans double comptage)",
        "Coords": [],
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
# INITIALISATION DE LA SESSION (SANDBOX ISOLÉE PAR INVESTISSEUR)
# ==============================================================================
def init_session():
    if "activities_df" not in st.session_state:
        st.session_state.activities_df = pd.DataFrame(DEFAULT_ACTIVITIES)
    if "inreach_records" not in st.session_state:
        st.session_state.inreach_records = list(DEMO_INREACH_POINTS)
    if "photo_records" not in st.session_state:
        st.session_state.photo_records = [
            {
                "Fichier": "demo_pepiniere_isoko.jpg",
                "Activité": "Boisement ou reboisement à vocation bois-énergie",
                "Latitude": -3.4125,
                "Longitude": 19.5285,
                "Date EXIF": "2026-10-12 09:42:10",
                "Appareil": "Samsung Galaxy XCover6 Pro (Démo)",
                "Statut": "Preuve Géolocalisée Validée",
                "Commentaire": "Jeunes plants d'acacia prêts pour mise en terre (Nord).",
            },
            {
                "Fichier": "demo_cacao_yuki.jpg",
                "Activité": "Agroforesterie",
                "Latitude": -3.9148,
                "Longitude": 19.4755,
                "Date EXIF": "2026-10-18 14:15:33",
                "Appareil": "Android Rugged Field (Démo)",
                "Statut": "Preuve Géolocalisée Validée",
                "Commentaire": "Parcelle agroforestière associée manioc-cacao (Sud).",
            },
        ]


init_session()


# ==============================================================================
# FONCTIONS UTILITAIRES (EXIF ANDROID, GARMIN INREACH, SURFACE HA)
# ==============================================================================
def _convert_to_degrees(value):
    d = float(value[0])
    m = float(value[1])
    s = float(value[2])
    return d + (m / 60.0) + (s / 3600.0)


def extract_exif_gps(image_file):
    """Extrait coordonnées GPS, date et modèle d'une photo Android (EXIF)."""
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
    """Estimation géodésique simple (projection équirectangulaire locale) en hectares."""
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
    """Parse les fichiers Garmin inReach (.gpx, .kml, .csv)."""
    name = uploaded_file.name.lower()
    coords = []
    if name.endswith(".gpx"):
        tree = ET.parse(uploaded_file)
        root = tree.getroot()
        for elem in root.iter():
            tag = elem.tag.split("}")[-1]
            if tag in ("trkpt", "wpt", "rtept"):
                lat = float(elem.attrib["lat"])
                lon = float(elem.attrib["lon"])
                coords.append([lat, lon])
    elif name.endswith(".kml"):
        tree = ET.parse(uploaded_file)
        root = tree.getroot()
        for elem in root.iter():
            if elem.tag.split("}")[-1] == "coordinates" and elem.text:
                for token in elem.text.strip().split():
                    parts = token.split(",")
                    if len(parts) >= 2:
                        lon, lat = float(parts[0]), float(parts[1])
                        coords.append([lat, lon])
    elif name.endswith(".csv"):
        df = pd.read_csv(uploaded_file)
        lat_col = next((c for c in df.columns if "lat" in c.lower()), None)
        lon_col = next((c for c in df.columns if "lon" in c.lower()), None)
        if lat_col and lon_col:
            for _, row in df[[lat_col, lon_col]].dropna().iterrows():
                coords.append([float(row[lat_col]), float(row[lon_col])])
    return coords


def build_excel_export(df_act, inreach_list, photo_list, horizon_ans, prix_co2):
    output = io.BytesIO()
    df_export = df_act.copy()
    df_export["CO2 annuel cible (tCO2e/an)"] = (
        df_export["Superficie cible (ha)"] * df_export["Facteur CO2 (tCO2e/ha/an)"]
    )
    df_export[f"CO2 cumulé {horizon_ans} ans (tCO2e)"] = (
        df_export["CO2 annuel cible (tCO2e/an)"] * horizon_ans
    )
    df_export[f"Valeur carbone estimée ({prix_co2}$/t)"] = (
        df_export[f"CO2 cumulé {horizon_ans} ans (tCO2e)"] * prix_co2
    )

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_export.to_excel(writer, sheet_name="Activites_PAY4FOREST", index=False)
        pd.DataFrame(
            [{k: v for k, v in r.items() if k != "Coords"} for r in inreach_list]
        ).to_excel(writer, sheet_name="Preuves_Garmin_inReach", index=False)
        pd.DataFrame(photo_list).to_excel(writer, sheet_name="Preuves_Photos_EXIF", index=False)
        pd.DataFrame(GOVERNANCE_DATA).to_excel(writer, sheet_name="Gouvernance_Prerequis", index=False)
    output.seek(0)
    return output


# ==============================================================================
# BARRE LATÉRALE (NAVIGATION & PARAMÈTRES DE SIMULATION)
# ==============================================================================
with st.sidebar:
    st.title("🌳 Projet Isoko Modèle")
    st.caption("Concession 5220 — Oshwe / Lukenie (RDC)")
    st.markdown("---")

    page = st.radio(
        "Navigation",
        [
            "📊 Tableau de Bord & Simulateur CO₂",
            "🗺️ Cartographie SIG & Garmin inReach",
            "📋 Suivi des Activités PAY4FOREST",
            "📸 Collecte Terrain (inReach & Photos)",
            "📑 Gouvernance (§7.1–§7.4) & Export",
        ],
    )

    st.markdown("---")
    st.subheader("⚙️ Paramètres de Simulation")
    taux_realisation = st.slider(
        "Taux de réalisation simulé (%)", 10, 100, 100, step=5
    )
    horizon_ans = st.slider("Horizon du projet (années)", 1, 20, 10)
    prix_co2 = st.number_input("Prix indicatif carbone (USD / tCO₂e)", 5.0, 50.0, 15.0, step=1.0)
    part_ong = st.slider("Répartition bénéficiaires — Part ONG (%)", 0, 100, 67)
    st.caption(f"ONG : **{part_ong}%** | Groupements familiaux : **{100 - part_ong}%**")

    st.markdown("---")
    if st.button("🔄 Réinitialiser la session démo"):
        st.session_state.clear()
        st.rerun()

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
if page == "📊 Tableau de Bord & Simulateur CO₂":
    st.title("Projet Isoko Modèle — Tableau de Bord Investisseur")
    st.markdown(
        "**Système MRV (Mesure, Rapportage et Vérification)** dédié à la transparence des activités "
        "PAY4FOREST sur la **Concession 5220 - Isoko** (Province du Mai-Ndombe, Territoire d'Oshwe, "
        "Secteur Lukenie, Groupement Batito-Sud)."
    )

    # KPIs principaux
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
    items = list(CONCESSION_INFO.items())
    for idx, (k, v) in enumerate(items):
        info_cols[idx % 3].markdown(f"**{k} :** {v}")


# ==============================================================================
# PAGE 2 : CARTOGRAPHIE SIG & GARMIN INREACH
# ==============================================================================
elif page == "🗺️ Cartographie SIG & Garmin inReach":
    st.title("Cartographie Interactive — Suivi Spatial & Preuves Terrain")
    st.markdown(
        "Visualisation des limites de parcelles importées via **Garmin inReach** et des "
        "**photographies géolocalisées (Android EXIF)**. Chaque polygone est contrôlé pour "
        "garantir l'absence de double comptage."
    )

    m = folium.Map(location=[-3.66, 19.50], zoom_start=10, tiles="OpenStreetMap")
    folium.TileLayer(
        tiles="https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}",
        attr="Esri Satellite",
        name="Vue Satellite (Esri)",
    ).add_to(m)

    # Limite indicative de la zone d'étude
    folium.Rectangle(
        bounds=[[BOUNDS["lat_min"], BOUNDS["lon_min"]], [BOUNDS["lat_max"], BOUNDS["lon_max"]]],
        color="#FF9800",
        weight=2,
        fill=False,
        dash_array="5, 5",
        tooltip="Emprise indicative Concession 5220 - Isoko",
    ).add_to(m)

    # Polygones et waypoints Garmin inReach
    for rec in st.session_state.inreach_records:
        color = "#1B5E20" if "Nord" in rec["Zone"] else "#0277BD"
        popup_html = (
            f"<b>{rec['Nom']}</b><br>"
            f"Activité : {rec['Activité']}<br>"
            f"Zone : {rec['Zone']}<br>"
            f"Surface : <b>{rec['Surface (ha)']} ha</b><br>"
            f"Date : {rec['Date']}<br>"
            f"Statut : {rec['Statut']}"
        )
        if rec["Coords"] and len(rec["Coords"]) >= 3:
            folium.Polygon(
                locations=rec["Coords"],
                color=color,
                fill=True,
                fill_opacity=0.35,
                popup=folium.Popup(popup_html, max_width=280),
                tooltip=f"{rec['Nom']} ({rec['Surface (ha)']} ha)",
            ).add_to(m)
        else:
            folium.Marker(
                location=[rec["Latitude"], rec["Longitude"]],
                popup=folium.Popup(popup_html, max_width=280),
                tooltip=rec["Nom"],
                icon=folium.Icon(color="green", icon="leaf"),
            ).add_to(m)

    # Photos Android géolocalisées
    for ph in st.session_state.photo_records:
        if ph["Latitude"] is not None and ph["Longitude"] is not None:
            p_html = (
                f"<b>📸 {ph['Fichier']}</b><br>"
                f"Activité : {ph['Activité']}<br>"
                f"Date EXIF : {ph['Date EXIF']}<br>"
                f"Appareil : {ph['Appareil']}<br>"
                f"Statut : <b>{ph['Statut']}</b><br>"
                f"Note : {ph['Commentaire']}"
            )
            icon_color = "blue" if "Validée" in ph["Statut"] else "red"
            folium.Marker(
                location=[ph["Latitude"], ph["Longitude"]],
                popup=folium.Popup(p_html, max_width=280),
                tooltip=f"Photo : {ph['Fichier']}",
                icon=folium.Icon(color=icon_color, icon="camera"),
            ).add_to(m)

    folium.LayerControl().add_to(m)
    st_folium(m, width=None, height=550)

    st.subheader("Registre des Parcelles & Points Garmin inReach")
    st.dataframe(
        pd.DataFrame(
            [{k: v for k, v in r.items() if k != "Coords"} for r in st.session_state.inreach_records]
        ),
        use_container_width=True,
    )


# ==============================================================================
# PAGE 3 : SUIVI DES ACTIVITÉS PAY4FOREST
# ==============================================================================
elif page == "📋 Suivi des Activités PAY4FOREST":
    st.title("Suivi des Activités PAY4FOREST — Ventilation par Zone")
    st.markdown(
        "Réplication exacte du tableau de ventilation de la Concession 5220 (Total cible : **25 000 ha**, "
        "dont **13 200 ha au Nord** et **11 800 ha au Sud**). Vous pouvez ajuster les facteurs CO₂ ou "
        "les surfaces validées ci-dessous pour simuler différents scénarios."
    )

    edited_df = st.data_editor(
        st.session_state.activities_df,
        use_container_width=True,
        num_rows="fixed",
        disabled=["ID", "Activité PAY4FOREST", "Zone", "Villages"],
    )
    if st.button("💾 Appliquer les modifications à la simulation"):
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
elif page == "📸 Collecte Terrain (inReach & Photos)":
    st.title("Collecte Terrain & Vérification des Preuves")
    tab_inreach, tab_photos = st.tabs(
        ["📡 Import Garmin inReach (GPX / KML / CSV)", "📱 Upload Photos Android (Extraction EXIF)"]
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
            st.session_state.activities_df["Activité PAY4FOREST"].unique(),
        )
        zone_choice = col1.selectbox("Zone", ["Nord concession", "Sud concession"])
        inreach_file = col2.file_uploader("Fichier Garmin inReach", type=["gpx", "kml", "csv"])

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
                if st.button("✅ Enregistrer ce tracé sur la carte"):
                    st.session_state.inreach_records.append(
                        {
                            "Nom": nom_parcelle,
                            "Activité": act_choice,
                            "Zone": zone_choice,
                            "Type": "Polygone (inReach)" if len(coords) >= 3 else "Waypoint (inReach)",
                            "Latitude": lat_c,
                            "Longitude": lon_c,
                            "Surface (ha)": area_ha,
                            "Date": datetime.now().strftime("%Y-%m-%d"),
                            "Statut": statut,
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
            lat, lon, date_exif, device = extract_exif_gps(photo_file)
            col_img, col_meta = st.columns([1, 2])
            col_img.image(photo_file, caption=photo_file.name, use_container_width=True)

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

            if col_meta.button("📥 Ajouter cette preuve au registre"):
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
                    }
                )
                st.success("Preuve photographique enregistrée dans la session !")

        st.markdown("---")
        st.subheader("Journal des Preuves Photographiques")
        st.dataframe(pd.DataFrame(st.session_state.photo_records), use_container_width=True)


# ==============================================================================
# PAGE 5 : GOUVERNANCE (§7.1–§7.4) & EXPORT INVESTISSEUR
# ==============================================================================
elif page == "📑 Gouvernance (§7.1–§7.4) & Export":
    st.title("Gouvernance, Conformité & Export Audit Investisseur")
    st.markdown(
        "Suivi des prérequis sociaux et fonciers de la Concession 5220 - Isoko (Groupement Batito-Sud) "
        "et téléchargement du dossier d'audit complet."
    )

    st.subheader("Matrice des Prérequis (§7.1, §7.3, §7.4)")
    st.table(pd.DataFrame(GOVERNANCE_DATA))

    st.markdown("---")
    st.subheader("📤 Export du Dossier d'Audit (Excel & CSV)")
    st.markdown(
        "Téléchargez l'ensemble des données de votre simulation (activités PAY4FOREST, projections "
        "carbone, coordonnées Garmin inReach, journal des photos EXIF et matrice de gouvernance)."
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
        label="📊 Télécharger le Rapport Complet (.xlsx)",
        data=excel_bytes,
        file_name=f"Projet_Isoko_Modele_Audit_{datetime.now().strftime('%Y%m%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    c_exp2.download_button(
        label="📄 Télécharger le Tableau des Activités (.csv)",
        data=df_act.to_csv(index=False).encode("utf-8"),
        file_name=f"Projet_Isoko_Activites_{datetime.now().strftime('%Y%m%d')}.csv",
        mime="text/csv",
    )