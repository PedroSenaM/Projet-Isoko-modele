import streamlit as st
import pandas as pd
import numpy as np
import hashlib
import json
from datetime import datetime
from shapely.geometry import Polygon
from shapely.ops import transform
import pyproj

# ==============================================================================
# CONFIGURATION DE LA PAGE
# ==============================================================================
st.set_page_config(
    page_title="Isoko Modèle | KFBS MRV & PSE",
    page_icon="🌿",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ==============================================================================
# GESTION DES THÈMES (VISUEL 1, 2, 3) & CSS @MEDIA PRINT
# ==============================================================================
THEMES = {
    "Visuel 1 : Forêt & Institutionnel": {
        "bg": "#F4F7F5",
        "card_bg": "#FFFFFF",
        "text": "#1B2E22",
        "accent": "#1E5631",
        "border": "#D1E0D7"
    },
    "Visuel 2 : Corporate Clair": {
        "bg": "#FFFFFF",
        "card_bg": "#F8F9FA",
        "text": "#1F2937",
        "accent": "#0F4C81",
        "border": "#E5E7EB"
    },
    "Visuel 3 : Exécutif Sombre": {
        "bg": "#0E1117",
        "card_bg": "#1A1F29",
        "text": "#F3F4F6",
        "accent": "#10B981",
        "border": "#2D3748"
    }
}

with st.sidebar:
    st.markdown("<h2 style='text-align: center;'>🌿 ISOKO MODÈLE</h2>", unsafe_allow_html=True)
    st.markdown("<p style='text-align: center; font-size: 0.85em; opacity: 0.8;'>Concession 5220 • Mai-Ndombe (RDC)<br>Opérateur : KFBS</p>", unsafe_allow_html=True)
    st.divider()
    
    # Sélecteur de thème
    theme_choice = st.selectbox(
        "Apparence de l'interface",
        list(THEMES.keys()),
        help="Permet de basculer entre les trois chartes graphiques validées pour la présentation."
    )
    t = THEMES[theme_choice]

    # Navigation consolidée : exactement 6 menus
    menu = st.radio(
        "Navigation Principale",
        [
            "1. Gouvernance",
            "2. Simulation Financière & PSE",
            "3. Opérations & MRV",
            "4. Satellite & Radar",
            "5. Communications",
            "6. Traçabilité"
        ]
    )
    st.divider()
    st.caption("Système prêt pour export PDF (Ctrl+P / Cmd+P).")

# Injection CSS (Alignements centrés, cartes propres + @media print)
st.markdown(f"""
<style>
    .stApp {{
        background-color: {t['bg']};
        color: {t['text']};
    }}
    .main-header {{
        text-align: center;
        padding: 1rem 0;
        border-bottom: 2px solid {t['accent']};
        margin-bottom: 1.5rem;
    }}
    .kpi-card {{
        background-color: {t['card_bg']};
        border: 1px solid {t['border']};
        border-radius: 8px;
        padding: 1rem;
        text-align: center;
        box-shadow: 0 1px 3px rgba(0,0,0,0.05);
    }}
    .kpi-value {{
        font-size: 1.8rem;
        font-weight: 700;
        color: {t['accent']};
    }}
    .kpi-label {{
        font-size: 0.9rem;
        opacity: 0.85;
    }}

    /* Règles d'impression PDF optimisées */
    @media print {{
        [data-testid="stSidebar"],
        header[data-testid="stHeader"],
        .stButton,
        .stChatInput,
        .no-print {{
            display: none !important;
        }}
        .stApp, body {{
            background-color: #FFFFFF !important;
            color: #000000 !important;
        }}
        .block-container {{
            max-width: 100% !important;
            padding: 0.5cm !important;
        }}
        .kpi-card {{
            border: 1px solid #000000 !important;
            box-shadow: none !important;
            break-inside: avoid;
        }}
    }}
</style>
""", unsafe_allow_html=True)

# ==============================================================================
# INITIALISATION DE L'ÉTAT (SESSION STATE)
# ==============================================================================
if "existing_polygons" not in st.session_state:
    # Polygone existant de démonstration (Parcelle Pépinière Nord)
    st.session_state.existing_polygons = {
        "Pépinière_Nord_01": Polygon([
            (18.2500, -2.1500), (18.2515, -2.1500),
            (18.2515, -2.1512), (18.2500, -2.1512)
        ])
    }

if "audit_log" not in st.session_state:
    st.session_state.audit_log = []

if "chats" not in st.session_state:
    st.session_state.chats = {
        "Chef d'Équipe Implémentation (Garmin #01)": [
            {"sender": "Terrain", "time": "08:15", "msg": "Début du relevé périmétrique Pépinière Sud. Batterie Mini 3 à 92%."}
        ],
        "Auditeur MRV Terrain (Garmin #02)": [
            {"sender": "Terrain", "time": "09:40", "msg": "Mesures diamètres arbres (Tier 3) terminées sur la placette B4."}
        ],
        "Direction Technique KFBS (Kinshasa)": [
            {"sender": "Base", "time": "10:05", "msg": "Synchronisation Starlink confirmée. En attente du polygone GPX."}
        ]
    }

if "email_alerts" not in st.session_state:
    st.session_state.email_alerts = {
        "destinataire": "direction.technique@kfbs-rdc.com",
        "seuil_radd_ha": 1.5,
        "seuil_batterie_pct": 25,
        "actif": True
    }

# ==============================================================================
# FONCTIONS UTILITAIRES (SHAPELY & SHA-256)
# ==============================================================================
def compute_sha256(payload: dict) -> str:
    encoded = json.dumps(payload, sort_keys=True).encode("utf-8")
    return hashlib.sha256(encoded).hexdigest()

def validate_garmin_polygon(coords_list, area_min_ha=1.5, area_max_ha=2.5):
    """
    Convertit une liste de coordonnées (lon, lat) issues du Garmin inReach Mini 3
    en polygone Shapely, calcule la surface exacte en hectares (projection UTM 33S - EPSG:32733)
    et vérifie l'absence de superposition avec les parcelles existantes.
    """
    if len(coords_list) < 3:
        return None, 0.0, False, "Erreur : Minimum 3 points requis pour former un polygone."

    poly_wgs84 = Polygon(coords_list)
    if not poly_wgs84.is_valid:
        poly_wgs84 = poly_wgs84.buffer(0)

    # Reprojection WGS84 (EPSG:4326) -> UTM Zone 33S (EPSG:32733, Mai-Ndombe RDC)
    project = pyproj.Transformer.from_crs("EPSG:4326", "EPSG:32733", always_xy=True).transform
    poly_utm = transform(project, poly_wgs84)
    area_ha = poly_utm.area / 10000.0

    # Vérification de superposition
    for name, existing_poly in st.session_state.existing_polygons.items():
        if poly_wgs84.intersects(existing_poly):
            return poly_wgs84, area_ha, False, f"Rejeté : Superposition détectée avec la parcelle '{name}'."

    # Vérification des bornes de surface
    if not (area_min_ha <= area_ha <= area_max_ha):
        return poly_wgs84, area_ha, False, f"Hors tolérance : {area_ha:.2f} ha (attendu entre {area_min_ha} et {area_max_ha} ha)."

    return poly_wgs84, area_ha, True, f"Polygone validé ({area_ha:.2f} ha, aucune superposition)."

# ==============================================================================
# MENU 1 : GOUVERNANCE
# ==============================================================================
if menu == "1. Gouvernance":
    st.markdown("<div class='main-header'><h1>1. Gouvernance & Cadre Institutionnel</h1></div>", unsafe_allow_html=True)

    c1, c2, c3 = st.columns(3)
    with c1:
        st.markdown("<div class='kpi-card'><div class='kpi-value'>5220</div><div class='kpi-label'>Numéro de Concession (Mai-Ndombe)</div></div>", unsafe_allow_html=True)
    with c2:
        st.markdown("<div class='kpi-card'><div class='kpi-value'>KFBS</div><div class='kpi-label'>Opérateur Technique & MRV</div></div>", unsafe_allow_html=True)
    with c3:
        st.markdown("<div class='kpi-card'><div class='kpi-value'>100%</div><div class='kpi-label'>Conformité Documentaire</div></div>", unsafe_allow_html=True)

    st.write("")
    st.subheader("Répartition des Rôles & Documents Clés", help="Structure institutionnelle validée pour les bailleurs et les audits indépendants.")
    
    gov_data = pd.DataFrame([
        {"Entité": "KFBS (Direction Technique)", "Rôle Principal": "Implémentation, Capteurs, GPS Garmin, Starlink, MRV", "Statut": "Actif"},
        {"Entité": "Écogardes Locaux", "Rôle Principal": "Patrouilles, Relevés périmétriques, Pépinières", "Statut": "Formés"},
        {"Entité": "Auditeur Indépendant", "Rôle Principal": "Vérification SHA-256, Validation Tier 3 & Crédits", "Statut": "Planifié"}
    ])
    st.table(gov_data)

# ==============================================================================
# MENU 2 : SIMULATION FINANCIÈRE & PSE
# ==============================================================================
elif menu == "2. Simulation Financière & PSE":
    st.markdown("<div class='main-header'><h1>2. Simulation Financière & Modèle PSE</h1></div>", unsafe_allow_html=True)

    col_param, col_res = st.columns([1, 2])
    with col_param:
        st.subheader("Paramètres du Modèle", help="Ajustez les hypothèses pour recalculer les flux financiers en temps réel.")
        surface_ha = st.number_input("Surface sous conservation (ha)", min_value=1000, max_value=1000000, value=100000, step=5000)
        baseline_tco2 = st.slider("Baseline carbone (tCO₂e / ha)", min_value=40.0, max_value=150.0, value=80.0, step=5.0, help="Référence standard retenue : 80 tCO₂e/ha.")
        prix_carbone = st.slider("Prix unitaire (USD / tCO₂e)", min_value=5.0, max_value=40.0, value=12.0, step=1.0)
        part_communautes = st.slider("Part Communautés & PSE (%)", min_value=10, max_value=60, value=35)
        cout_op_ha = st.number_input("Coût opérationnel annuel (USD / ha)", min_value=0.5, max_value=15.0, value=2.5, step=0.5)

    stock_total = surface_ha * baseline_tco2
    revenu_brut = stock_total * prix_carbone
    budget_pse = revenu_brut * (part_communautes / 100.0)
    cout_op_total = surface_ha * cout_op_ha

    with col_res:
        st.subheader("Résultats Projetés")
        r1, r2, r3 = st.columns(3)
        r1.metric("Stock Carbone Total", f"{stock_total:,.0f} tCO₂e")
        r2.metric("Revenu Brut Estimé", f"${revenu_brut:,.0f}")
        r3.metric("Enveloppe PSE Communautés", f"${budget_pse:,.0f}")

        df_fin = pd.DataFrame({
            "Poste": ["Enveloppe PSE Communautés", "Coûts Opérationnels (An 1)", "Marge Technique & Réserve"],
            "Montant (USD)": [budget_pse, cout_op_total, max(0, revenu_brut - budget_pse - cout_op_total)]
        })
        st.bar_chart(df_fin.set_index("Poste"))

# ==============================================================================
# MENU 3 : OPÉRATIONS & MRV
# ==============================================================================
elif menu == "3. Opérations & MRV":
    st.markdown("<div class='main-header'><h1>3. Opérations de Terrain & Suivi MRV</h1></div>", unsafe_allow_html=True)

    st.subheader("Matrice d'Équipement par Équipe", help="Allocation matérielle standardisée (Autonomie continue via stations photovoltaïques et power banks).")
    equip_df = pd.DataFrame([
        {"Équipe": "Équipe Implémentation", "Terminal Satellitaire": "Garmin inReach Mini 3", "Énergie Mobile": "Power Bank 20 000 mAh (x2)", "Recharge Base": "Station Solaire Photovoltaïque"},
        {"Équipe": "Équipe Audit & MRV", "Terminal Satellitaire": "Garmin inReach Mini 3", "Énergie Mobile": "Power Bank 20 000 mAh (x2)", "Recharge Base": "Station Solaire + Starlink"}
    ])
    st.table(equip_df)

    st.subheader("Calculateur Allométrique Tier 3 (Équation de Chave)", help="Estimation rapide de la biomasse aérienne (AGB) d'un arbre échantillonné.")
    c1, c2, c3 = st.columns(3)
    rho = c1.number_input("Densité du bois (g/cm³)", 0.30, 1.10, 0.65, 0.05)
    dbh = c2.number_input("Diamètre à hauteur de poitrine - DHP (cm)", 10.0, 200.0, 45.0, 1.0)
    height = c3.number_input("Hauteur totale (m)", 5.0, 60.0, 28.0, 1.0)

    # Équation de Chave et al. (2014) : AGB = 0.0673 * (rho * D^2 * H)^0.976
    agb_kg = 0.0673 * ((rho * (dbh ** 2) * height) ** 0.976)
    co2_eq_kg = agb_kg * 0.47 * (44 / 12)
    st.success(f"Biomasse aérienne (AGB) : **{agb_kg:,.1f} kg** | Équivalent carbone séquestré : **{co2_eq_kg:,.1f} kg CO₂e**")

# ==============================================================================
# MENU 4 : SATELLITE & RADAR (INCLUANT VALIDATION SHAPELY & ALERTES)
# ==============================================================================
elif menu == "4. Satellite & Radar":
    st.markdown("<div class='main-header'><h1>4. Satellite, Radar & Validation Géométrique</h1></div>", unsafe_allow_html=True)

    tab1, tab2 = st.tabs(["Validation Polygone Garmin (Shapely)", "Alertes Sentinel / RADD & E-mail"])

    with tab1:
        st.subheader("Conversion des Points Garmin inReach Mini 3 en Polygone", help="Valide la surface en hectares (ex: pépinière de 2 ha) et bloque toute superposition.")
        parcel_name = st.text_input("Nom de la parcelle / pépinière", value="Pépinière_Sud_02")
        
        c_min, c_max = st.columns(2)
        min_ha = c_min.number_input("Surface minimale tolérée (ha)", 0.1, 50.0, 1.5, 0.1)
        max_ha = c_max.number_input("Surface maximale tolérée (ha)", 0.5, 100.0, 2.5, 0.1)

        default_coords = "18.2550, -2.1550\n18.2564, -2.1550\n18.2564, -2.1563\n18.2550, -2.1563"
        raw_coords = st.text_area("Coordonnées GPS extraites du Garmin (lon, lat par ligne)", value=default_coords, height=120)

        if st.button("Valider et Enregistrer le Polygone"):
            try:
                pts = []
                for line in raw_coords.strip().splitlines():
                    lon_s, lat_s = line.split(",")
                    pts.append((float(lon_s.strip()), float(lat_s.strip())))
                
                poly, area_ha, is_valid, msg = validate_garmin_polygon(pts, min_ha, max_ha)
                if is_valid:
                    st.session_state.existing_polygons[parcel_name] = poly
                    record = {
                        "timestamp": datetime.utcnow().isoformat() + "Z",
                        "type": "POLYGON_GARMIN",
                        "parcel": parcel_name,
                        "area_ha": round(area_ha, 4),
                        "points": pts
                    }
                    record["sha256"] = compute_sha256(record)
                    st.session_state.audit_log.append(record)
                    st.success(f"{msg} | Empreinte SHA-256 générée : `{record['sha256'][:16]}...`")
                else:
                    st.error(msg)
            except Exception as e:
                st.error(f"Format de coordonnées invalide : {e}")

    with tab2:
        st.subheader("Paramétrage des Alertes Automatiques par E-mail")
        dest = st.text_input("Adresse e-mail de notification", value=st.session_state.email_alerts["destinataire"])
        seuil_radd = st.slider("Seuil d'alerte déforestation Sentinel-1 RADD (ha)", 0.5, 10.0, st.session_state.email_alerts["seuil_radd_ha"], 0.5)
        seuil_bat = st.slider("Seuil d'alerte batterie Garmin inReach (%)", 10, 50, st.session_state.email_alerts["seuil_batterie_pct"], 5)
        actif = st.checkbox("Activer l'envoi automatique des alertes", value=st.session_state.email_alerts["actif"])

        if st.button("Enregistrer la configuration des alertes"):
            st.session_state.email_alerts.update({
                "destinataire": dest,
                "seuil_radd_ha": seuil_radd,
                "seuil_batterie_pct": seuil_bat,
                "actif": actif
            })
            st.success("Paramètres d'alertes mis à jour.")

# ==============================================================================
# MENU 5 : COMMUNICATIONS (HUB GARMIN INREACH MINI 3)
# ==============================================================================
elif menu == "5. Communications":
    st.markdown("<div class='main-header'><h1>5. Hub de Communications Bidirectionnelles</h1></div>", unsafe_allow_html=True)

    canal = st.selectbox("Sélectionner l'opérateur / canal Garmin inReach Mini 3", list(st.session_state.chats.keys()))
    
    for msg in st.session_state.chats[canal]:
        role = "assistant" if msg["sender"] == "Terrain" else "user"
        with st.chat_message(role):
            st.write(f"**{msg['sender']} ({msg['time']}) :** {msg['msg']}")

    new_msg = st.chat_input(f"Envoyer un message satellite vers : {canal}")
    if new_msg:
        now_str = datetime.now().strftime("%H:%M")
        st.session_state.chats[canal].append({"sender": "Base", "time": now_str, "msg": new_msg})
        st.rerun()

# ==============================================================================
# MENU 6 : TRAÇABILITÉ (SHA-256 & STARLINK)
# ==============================================================================
elif menu == "6. Traçabilité":
    st.markdown("<div class='main-header'><h1>6. Traçabilité Cryptographique (SHA-256)</h1></div>", unsafe_allow_html=True)

    st.info("Chaque polygone ou rapport transmis via Starlink est scellé par une empreinte SHA-256 horodatée, garantissant l'immutabilité des données pour les audits MRV.")

    if not st.session_state.audit_log:
        st.warning("Aucun enregistrement scellé pour le moment. Validez un polygone dans le menu '4. Satellite & Radar' pour générer une empreinte.")
    else:
        df_audit = pd.DataFrame([
            {
                "Horodatage (UTC)": r["timestamp"],
                "Type": r["type"],
                "Parcelle": r["parcel"],
                "Surface (ha)": r["area_ha"],
                "Empreinte SHA-256": r["sha256"]
            }
            for r in st.session_state.audit_log
        ])
        st.dataframe(df_audit, use_container_width=True)