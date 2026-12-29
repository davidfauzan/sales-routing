from pathlib import Path
import json
import re
import pandas as pd
import streamlit as st
import plotly.express as px

# ============================================================
# PAGE + THEME
# ============================================================
st.set_page_config(
    page_title="Salesman Routing Dashboard",
    page_icon="🌱",
    layout="wide",
    initial_sidebar_state="collapsed",
)

BASE_DIR = Path(__file__).parent
DATA_DIR = BASE_DIR / "data"
WORKBOOK = DATA_DIR / "salesman_routing.xlsx"
BOUNDARY_FILE = DATA_DIR / "rollout_boundaries.geojson"

GREEN = "#16834A"
DARK_GREEN = "#174B35"
LIME = "#A8CF27"
TEXT = "#263D31"
MUTED = "#718176"
BORDER = "#DFE9DC"
PALE = "#F3F8F0"
WHITE = "#FFFFFF"

st.html("""
<style>
:root, html, body, [data-testid="stApp"], [data-testid="stAppViewContainer"],
[data-testid="stMain"], [data-testid="stMainBlockContainer"] {
    color-scheme: light !important;
    background: #FFFFFF !important;
    color: #263D31 !important;
}
[data-testid="stHeader"], [data-testid="stToolbar"], [data-testid="stDeployButton"],
[data-testid="stMainMenu"], [data-testid="stDecoration"], footer {
    display: none !important;
}
.block-container {
    max-width: 1800px !important;
    width: 100% !important;
    padding: .8rem 1.1rem 1rem !important;
}
h1, h2, h3, h4, p, label, [data-testid="stWidgetLabel"] p {
    color: #263D31 !important;
}
.top-header {
    background: linear-gradient(105deg, #174B35 0%, #16834A 58%, #91BD32 100%);
    border-radius: 13px; padding: 19px 26px; color: white;
    display:flex; align-items:center; justify-content:space-between;
    margin-bottom:16px;
}
.top-kicker {font-size:11px; letter-spacing:1.2px; font-weight:800; color:#E8F5E9;}
.top-title {font-size:31px; line-height:1.15; font-weight:800; color:white;}
.top-subtitle {font-size:15px; color:#F1F8F1; margin-top:4px;}
.header-tag {border:1px solid rgba(255,255,255,.8); border-radius:10px;
    padding:8px 14px; color:white; font-size:11px; font-weight:800;}
.panel {
    border:1px solid #DFE9DC; border-radius:13px; padding:14px 16px;
    background:#FFFFFF; margin-bottom:12px;
}
.section-title {font-size:20px; line-height:1.2; font-weight:800;
    color:#263D31; margin:0 0 7px 0;}
.section-subtitle {font-size:13px; color:#718176; margin:0 0 10px 0;}
.kpi-card {background:#F3F8F0; border:1px solid #DCEBDD;
    border-radius:12px; padding:13px 16px; min-height:105px;}
.kpi-label {font-size:12px; font-weight:800; color:#174B35;}
.kpi-value {font-size:27px; line-height:1.2; font-weight:850;
    color:#16834A; margin:6px 0 3px;}
.kpi-foot {font-size:12px; color:#718176;}
div[data-testid="stDataFrame"], div[data-testid="stDataEditor"] {
    border:1px solid #DFE9DC; border-radius:10px; overflow:hidden;
}
[data-testid="stPlotlyChart"] {border:1px solid #DFE9DC; border-radius:12px; padding:4px;}
.stButton button {border-radius:9px; border:1px solid #A8CDA5;}
@media (max-width: 900px) {
 .top-title {font-size:22px;} .header-tag {display:none;}
}
</style>
""")

def money(value):
    return "Rp " + f"{int(round(value)):,.0f}".replace(",", ".")

def time_text(value):
    if pd.isna(value):
        return "—"
    if hasattr(value, "strftime"):
        return value.strftime("%H:%M")
    return str(value)

@st.cache_data
def load_routing_book(path, modified):
    low = pd.read_excel(path, sheet_name="SLS Routing LOW VALUE", header=None)
    high = pd.read_excel(path, sheet_name="SLS routing HIGH VALUE", header=None)
    return {"Low Value": low, "High Value": high}

def extract_template(sheet, sales_type):
    # Workbook structure: call plan header is row 12 (Excel row 12),
    # SE omzet is column H, SMIX omzet is column I.
    rows = []
    omzet_col = 7 if sales_type == "SE" else 8
    for idx in range(12, len(sheet)):
        name = sheet.iat[idx, 0] if idx < len(sheet) else None
        if pd.isna(name):
            continue
        name = str(name).strip()
        if name == "LUNCH BREAK":
            rows.append({
                "CALL PLAN": "LUNCH BREAK", "TYPE OUTLET": "—",
                "Dwell Time": time_text(sheet.iat[idx, 2]),
                "Travel Time": time_text(sheet.iat[idx, 3]),
                "CLOCK IN": time_text(sheet.iat[idx, 4]),
                "CLOCK OUT": time_text(sheet.iat[idx, 5]),
                "JARAK": "—", "OMZET": "—",
            })
            continue
        if not name.lower().startswith("outlet"):
            continue
        rows.append({
            "CALL PLAN": name,
            "TYPE OUTLET": str(sheet.iat[idx, 1]) if pd.notna(sheet.iat[idx, 1]) else "—",
            "Dwell Time": time_text(sheet.iat[idx, 2]),
            "Travel Time": time_text(sheet.iat[idx, 3]),
            "CLOCK IN": time_text(sheet.iat[idx, 4]),
            "CLOCK OUT": time_text(sheet.iat[idx, 5]),
            "JARAK": str(sheet.iat[idx, 6]) if pd.notna(sheet.iat[idx, 6]) else "—",
            "OMZET": money(sheet.iat[idx, omzet_col]) if pd.notna(sheet.iat[idx, omzet_col]) else money(0),
        })
    return pd.DataFrame(rows)

def extract_totals(sheet):
    # The source workbook stores per-sales-type totals in rows 40-43.
    # Excel row 40 = HOURS, row 41 = EC, row 42 = TARGET, row 43 = MONTH x HK.
    return {
        "SE": {
            "omzet": float(sheet.iat[39, 7] or 0),
            "ec": int(sheet.iat[40, 7] or 0),
            "target": float(sheet.iat[41, 7] or 0),
        },
        "SMIX": {
            "omzet": float(sheet.iat[39, 8] or 0),
            "ec": int(sheet.iat[40, 8] or 0),
            "target": float(sheet.iat[41, 8] or 0),
        },
    }

def build_dynamic_template(sheet, sales_type, seed, source_scheme):
    """Randomize eligible outlet types while respecting 8 productive hours."""
    import random
    from datetime import datetime

    base = extract_template(sheet, sales_type)
    allowed_types = {"C2", "C3"} if source_scheme == "Low Value" else {"B1", "B2", "C1", "C2", "C3"}

    def to_minutes(value):
        if pd.isna(value):
            return 0
        if hasattr(value, "hour") and hasattr(value, "minute"):
            return int(value.hour) * 60 + int(value.minute) + int(getattr(value, "second", 0)) / 60
        match = re.match(r"^(\\d{1,2}):(\\d{2})(?::(\\d{2}))?$", str(value).strip())
        return int(match.group(1)) * 60 + int(match.group(2)) + int(match.group(3) or 0) / 60 if match else 0

    def fmt_duration(minutes):
        total = int(round(minutes))
        return f"{total // 60:02d}:{total % 60:02d}"

    def fmt_clock(minutes):
        hour, minute = divmod(int(minutes), 60)
        return datetime(2000, 1, 1, hour % 24, minute).strftime("%I:%M %p")

    # Master catalogue: E = OMZET MIN, F = Dwell Time, G = TYPE OUTLET.
    catalogue = []
    for idx in range(1, min(9, len(sheet))):
        outlet_type = sheet.iat[idx, 6] if sheet.shape[1] > 6 else None
        omzet = sheet.iat[idx, 4] if sheet.shape[1] > 4 else None
        dwell = sheet.iat[idx, 5] if sheet.shape[1] > 5 else None
        if pd.notna(outlet_type) and str(outlet_type).strip() in allowed_types and pd.notna(omzet):
            catalogue.append({"type": str(outlet_type).strip(), "omzet": float(omzet), "dwell_min": to_minutes(dwell)})

    if not catalogue:
        return pd.DataFrame(), 0.0, 0

    outlet_rows = base[base["CALL PLAN"].str.startswith("Outlet", na=False)].reset_index(drop=True)
    if outlet_rows.empty:
        travel_pattern, distance_pattern = [10], ["1-2 km"]
    else:
        travel_pattern = [max(0, to_minutes(v)) for v in outlet_rows["Travel Time"]]
        distance_pattern = outlet_rows["JARAK"].fillna("1-2 km").astype(str).tolist()

    rng = random.Random(seed)
    # Workday 08:00-17:00. Lunch fixed 12:25-13:25.
    # Morning capacity 265 min + afternoon capacity 215 min = 480 min.
    segments = [{"start": 480, "capacity": 265}, {"start": 805, "capacity": 215}]
    result, total_omzet, outlet_number = [], 0.0, 0
    candidate_pool = []

    for i in range(1500):
        travel = travel_pattern[i % len(travel_pattern)]
        distance = distance_pattern[i % len(distance_pattern)]
        weights = [max(1.0, (item["omzet"] / max(1, item["dwell_min"] + travel)) ** 0.5) for item in catalogue]
        item = rng.choices(catalogue, weights=weights, k=1)[0]
        candidate_pool.append({**item, "travel_min": travel, "distance": distance})

    pool_index = 0
    min_possible = min(item["dwell_min"] + min(travel_pattern) for item in catalogue)
    for segment_index, segment in enumerate(segments):
        remaining, clock = segment["capacity"], segment["start"]
        while pool_index < len(candidate_pool) and remaining >= min_possible:
            item = candidate_pool[pool_index]
            pool_index += 1
            duration = item["dwell_min"] + item["travel_min"]
            if duration <= 0 or duration > remaining:
                continue
            outlet_number += 1
            clock_out = clock + duration
            result.append({
                "CALL PLAN": f"Outlet {outlet_number}",
                "TYPE OUTLET": item["type"],
                "Dwell Time": fmt_duration(item["dwell_min"]),
                "Travel Time": fmt_duration(item["travel_min"]),
                "CLOCK IN": fmt_clock(clock),
                "CLOCK OUT": fmt_clock(clock_out),
                "JARAK": item["distance"],
                "OMZET": money(item["omzet"]),
            })
            total_omzet += item["omzet"]
            remaining -= duration
            clock = clock_out

        if segment_index == 0:
            result.append({
                "CALL PLAN": "LUNCH BREAK", "TYPE OUTLET": "—",
                "Dwell Time": "00:00", "Travel Time": "01:00",
                "CLOCK IN": "12:25 PM", "CLOCK OUT": "01:25 PM",
                "JARAK": "—", "OMZET": "—",
            })

    return pd.DataFrame(result), total_omzet, outlet_number


# ============================================================
# LOAD SOURCE
# ============================================================
if not WORKBOOK.exists():
    st.error("File data/salesman_routing.xlsx belum ditemukan.")
    st.stop()

try:
    book = load_routing_book(str(WORKBOOK), WORKBOOK.stat().st_mtime)
except Exception as exc:
    st.error(f"Gagal membaca workbook routing: {exc}")
    st.stop()

# ============================================================
# HEADER
# ============================================================
st.html("""
<div class="top-header">
  <div>
    <div class="top-kicker">SALES OPERATIONS</div>
    <div class="top-title">Salesman Routing Dashboard</div>
    <div class="top-subtitle">Routing Plan, Sales Allocation &amp; Daily Revenue Simulation</div>
  </div>
  <div class="header-tag">ROUTING MODEL</div>
</div>
""")

# ============================================================
# GLOBAL ROUTING SCHEME
# ============================================================
left, right = st.columns([0.9, 2.2], gap="medium")
with left:
    st.markdown('<div class="section-title">Routing Configuration</div>', unsafe_allow_html=True)
    scheme = st.radio(
        "Routing Scheme",
        ["Low Value", "Low Value Dynamic", "High Value", "High Value Dynamic"],
        horizontal=True,
        key="routing_scheme",
    )
    st.info("Berlaku untuk semua kota.")

    st.markdown('<div class="section-title">Salesman Allocation per City</div>', unsafe_allow_html=True)
    st.markdown('<div class="section-subtitle">Pilih SE, SMIX, atau keduanya untuk setiap kota. Isi jumlah salesman pada tipe yang aktif.</div>', unsafe_allow_html=True)

    if "city_rows" not in st.session_state:
        st.session_state.city_rows = pd.DataFrame([
            {"City": "Bandung", "Region": "JABAR", "SE": 1, "SMIX": 1},
            {"City": "Kota Medan", "Region": "SUMBAGUT", "SE": 1, "SMIX": 1},
        ])

    edited = st.data_editor(
        st.session_state.city_rows,
        num_rows="dynamic",
        use_container_width=True,
        hide_index=True,
        column_config={
            "City": st.column_config.TextColumn("City", required=True),
            "Region": st.column_config.TextColumn("Region"),
            "SE": st.column_config.NumberColumn("SE Salesmen", min_value=0, step=1, format="%d"),
            "SMIX": st.column_config.NumberColumn("SMIX Salesmen", min_value=0, step=1, format="%d"),
        },
        key="city_allocation_editor",
    )
    st.session_state.city_rows = edited.copy()
    allocations = edited.copy()
    for col in ["SE", "SMIX"]:
        allocations[col] = pd.to_numeric(allocations[col], errors="coerce").fillna(0).clip(lower=0).astype(int)
    allocations["City"] = allocations["City"].fillna("").astype(str).str.strip()
    allocations = allocations[allocations["City"] != ""]

    total_se = int(allocations["SE"].sum()) if not allocations.empty else 0
    total_smix = int(allocations["SMIX"].sum()) if not allocations.empty else 0
    total_salesmen = total_se + total_smix
    st.markdown(
        f'<div class="kpi-card"><div class="kpi-label">TOTAL KOTA &nbsp; | &nbsp; TOTAL SE &nbsp; | &nbsp; TOTAL SMIX &nbsp; | &nbsp; TOTAL SALESMAN</div>'
        f'<div class="kpi-value">{len(allocations)} &nbsp; | &nbsp; {total_se} &nbsp; | &nbsp; {total_smix} &nbsp; | &nbsp; {total_salesmen}</div></div>',
        unsafe_allow_html=True,
    )

# ============================================================
# CALCULATIONS
# ============================================================
source_scheme = "Low Value" if scheme.startswith("Low Value") else "High Value"
sheet = book[source_scheme]
totals = extract_totals(sheet)
is_dynamic = scheme.endswith("Dynamic")

if is_dynamic:
    dynamic_seed = int(st.session_state.get("dynamic_seed", 20261229))
    dynamic_templates = {}
    dynamic_totals = {}
    dynamic_ec = {}
    for sales_type in ["SE", "SMIX"]:
        dynamic_templates[sales_type], dynamic_totals[sales_type], dynamic_ec[sales_type] = build_dynamic_template(
            sheet,
            sales_type,
            dynamic_seed + (0 if sales_type == "SE" else 1),
            source_scheme,
        )
    display_totals = {
        sales_type: {
            **totals[sales_type],
            "omzet": dynamic_totals[sales_type],
            "ec": dynamic_ec[sales_type],
        }
        for sales_type in ["SE", "SMIX"]
    }
else:
    dynamic_templates = {}
    display_totals = totals

daily_omzet = total_se * display_totals["SE"]["omzet"] + total_smix * display_totals["SMIX"]["omzet"]
daily_ec = total_se * display_totals["SE"]["ec"] + total_smix * display_totals["SMIX"]["ec"]

with right:
    st.markdown('<div class="section-title">Geographic Rollout</div>', unsafe_allow_html=True)
    st.markdown('<div class="section-subtitle">Sebaran kota yang dipilih pada simulasi routing.</div>', unsafe_allow_html=True)

    if BOUNDARY_FILE.exists():
        try:
            with open(BOUNDARY_FILE, "r", encoding="utf-8") as f:
                geo = json.load(f)
            # A generic map display. The GeoJSON should contain polygon features;
            # properties may include city/admin_area and region.
            feature_rows = []
            def normalize_city(value):
                value = str(value or "").strip().casefold()
                value = re.sub(r"^(kota|kabupaten|kab\\.)\\s+", "", value)
                return re.sub(r"\\s+", " ", value)

            selected_cities = {
                normalize_city(city) for city in allocations["City"].tolist()
            } if not allocations.empty else set()

            for feature in geo.get("features", []):
                props = feature.get("properties", {})
                city_name = str(props.get("KAB_KOTA", props.get("admin_area", props.get("city", props.get("name", ""))))).strip()
                region_name = str(props.get("PROVINSI", props.get("region", ""))).strip()
                is_open = normalize_city(city_name) in selected_cities
                feature_rows.append({"feature": feature, "city": city_name, "region": region_name,
                                     "status": "Kota Dipilih" if is_open else "Belum Dipilih"})
            map_geo = {"type": "FeatureCollection", "features": [x["feature"] for x in feature_rows]}
            map_df = pd.DataFrame([{"map_key": row["feature"].get("properties", {}).get("map_key", str(i)),
                                    "city": row["city"], "province": row["region"], "status": row["status"]}
                                   for i, row in enumerate(feature_rows)])
            if feature_rows and "map_key" in feature_rows[0]["feature"].get("properties", {}):
                fig = px.choropleth(
                    map_df, geojson=map_geo, locations="map_key",
                    featureidkey="properties.map_key", color="status",
                    hover_name="city",
                    color_discrete_map={"Kota Dipilih": GREEN, "Belum Dipilih": "#DDEBD7"},
                )
                fig.update_geos(fitbounds="locations", visible=False, bgcolor="rgba(0,0,0,0)")
                fig.update_layout(height=300, margin=dict(l=0, r=0, t=0, b=0),
                                  paper_bgcolor="white", plot_bgcolor="white",
                                  legend_title_text="")
                fig.update_traces(marker_line_color="#B7CFB2", marker_line_width=0.5)
                st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})
            else:
                st.warning("GeoJSON terbaca, tetapi belum memiliki properti map_key. Peta perlu disesuaikan dengan atribut batas wilayah.")
        except Exception as exc:
            st.warning(f"File batas wilayah belum bisa ditampilkan: {exc}")
    else:
        st.warning("Peta menunggu file rollout_boundaries.geojson. Upload satu paket shapefile (.shp, .shx, .dbf, .prj) atau GeoJSON, lalu kita sambungkan ke peta.")
    if not allocations.empty:
        st.write("**Kota dalam simulasi**")
        st.dataframe(allocations[["City", "Region", "SE", "SMIX"]], hide_index=True, use_container_width=True)

    # KPI cards
    k1, k2, k3 = st.columns(3, gap="small")
    kpis = [
        ("TOTAL OMZET (HARIAN)", money(daily_omzet), f"({total_se} × {money(display_totals['SE']['omzet'])}) + ({total_smix} × {money(display_totals['SMIX']['omzet'])})"),
        ("TOTAL EC (HARIAN)", f"{daily_ec:,}".replace(",", "."), f"({total_se} × {display_totals['SE']['ec']}) + ({total_smix} × {display_totals['SMIX']['ec']})"),
        ("TOTAL SALESMAN", str(total_salesmen), f"SE: {total_se}  |  SMIX: {total_smix}"),
    ]
    for col, (label, value, foot) in zip([k1, k2, k3], kpis):
        with col:
            st.markdown(
                f'<div class="kpi-card"><div class="kpi-label">{label}</div>'
                f'<div class="kpi-value">{value}</div><div class="kpi-foot">{foot}</div></div>',
                unsafe_allow_html=True,
            )

# ============================================================
# DAILY CALL PLAN TEMPLATE
# ============================================================
title_col, toggle_col = st.columns([3, 1.5], vertical_alignment="center")
with title_col:
    st.markdown('<div class="section-title">Daily Call Plan (Template)</div>', unsafe_allow_html=True)
    st.markdown('<div class="section-subtitle">Call plan standar per salesman sesuai kombinasi jenis sales dan routing scheme yang dipilih.</div>', unsafe_allow_html=True)
with toggle_col:
    available_types = []
    if total_se > 0: available_types.append("SE")
    if total_smix > 0: available_types.append("SMIX")
    if not available_types:
        available_types = ["SE", "SMIX"]
    selected_type = st.radio("Sales Type", available_types, horizontal=True, key="template_sales_type")
    if is_dynamic:
        if st.button("Acak Ulang Call Plan", key="rerandomize_dynamic"):
            st.session_state["dynamic_seed"] = int(st.session_state.get("dynamic_seed", 20261229)) + 1
            st.rerun()

if is_dynamic:
    template = dynamic_templates[selected_type]
else:
    template = extract_template(sheet, selected_type)
if not template.empty:
    st.dataframe(template, hide_index=True, use_container_width=True, height=min(610, 38 * (len(template) + 1)))
    selected_total = display_totals[selected_type]
    st.caption(
        f"Template {selected_type} · {len(template[template['CALL PLAN'] != 'LUNCH BREAK'])} outlet visits · "
        f"Omzet per salesman: {money(selected_total['omzet'])} · EC per salesman: {selected_total['ec']}"
    )
else:
    st.warning("Call plan tidak ditemukan pada sheet sumber.")

st.caption("Catatan: omzet dan EC harian dihitung dengan asumsi setiap salesman menjalankan satu call plan penuh per hari.")
