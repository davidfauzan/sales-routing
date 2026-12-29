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
