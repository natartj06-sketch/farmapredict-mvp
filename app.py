from pathlib import Path
import pandas as pd
import numpy as np
import plotly.graph_objects as go
import streamlit as st
from motor_datos import cargar_hojas_excel, procesar_datos_farmacia, ventas_mensuales

st.set_page_config(
    page_title="FarmaPredict — Gestión Inteligente de Inventario",
    page_icon="💊",
    layout="wide",
)

BASE_DIR = Path(__file__).resolve().parent

st.markdown(
    """
    <style>
        [data-testid="stHeader"], [data-testid="stToolbar"] {
            display: none !important;
        }
        .stApp {
            background-color: #f5f7f7;
            color: #0f172a;
        }
        [data-testid="stSidebar"] {
            background-color: #ffffff;
            border-right: 1px solid #e5e7eb;
        }
        [data-testid="stSidebar"] * {
            color: #1e293b;
        }
        [data-testid="stSidebarUserContent"] {
            display: flex;
            flex-direction: column;
            min-height: 94vh;
        }
        .fp-sidebar-bottom {
            margin-top: auto;
            padding-top: 24px;
        }
        .block-container {
            padding-top: 1.2rem;
            padding-bottom: 2rem;
            max-width: 1360px;
        }
        /* Marca FarmaPredict en sidebar */
        .fp-brand-box {
            display: flex;
            align-items: center;
            gap: 10px;
            margin-bottom: 18px;
            padding-top: 4px;
        }
        .fp-pill-badge {
            width: 42px;
            height: 42px;
            border-radius: 12px;
            background: linear-gradient(135deg, #0b7a62 0%, #0f6e78 100%);
            display: flex;
            align-items: center;
            justify-content: center;
            flex-shrink: 0;
            box-shadow: 0 4px 10px rgba(11, 122, 98, 0.22);
        }
        .fp-brand-name {
            font-size: 22px;
            font-weight: 800;
            line-height: 1.05;
            letter-spacing: -0.02em;
            color: #0f172a;
        }
        .fp-brand-accent {
            color: #0d7a63;
        }
        .fp-brand-sub {
            font-size: 10px;
            font-weight: 700;
            letter-spacing: 0.11em;
            color: #64748b;
            margin-top: 4px;
            text-transform: uppercase;
        }
        /* Top bar */
        .fp-topbar {
            display: flex;
            justify-content: space-between;
            align-items: center;
            background: #ffffff;
            border: 1px solid #e5e7eb;
            border-radius: 12px;
            padding: 10px 18px;
            margin-bottom: 20px;
            gap: 12px;
        }
        .fp-topbar-left {
            font-size: 14px;
            font-weight: 700;
            color: #0f172a;
        }
        .fp-topbar-right {
            display: flex;
            align-items: center;
            gap: 10px;
        }
        .fp-search-fake {
            background: #f8fafc;
            border: 1px solid #e2e8f0;
            border-radius: 8px;
            padding: 6px 12px;
            font-size: 12px;
            color: #64748b;
            min-width: 190px;
        }
        .fp-drog-pill {
            background: #f0fdf9;
            border: 1px solid #cceee5;
            border-radius: 10px;
            padding: 5px 12px;
            font-size: 12px;
            font-weight: 700;
            color: #0f172a;
            line-height: 1.2;
            text-align: right;
        }
        /* Ventana 1 */
        .fp-kicker {
            text-align: center;
            font-size: 11px;
            font-weight: 700;
            letter-spacing: 0.08em;
            color: #0d7a63;
            text-transform: uppercase;
        }
        .fp-title {
            text-align: center;
            font-size: 34px;
            font-weight: 800;
            color: #0f172a;
            margin: 4px 0 6px 0;
        }
        .fp-subtitle {
            text-align: center;
            font-size: 14px;
            color: #64748b;
            margin-bottom: 22px;
        }
        .stCheckbox label p, label {
            color: #1e293b !important;
            font-weight: 600;
        }
        .fp-dashed-box {
            border: 1.5px dashed #9bd6c6;
            background: #f7fcfa;
            border-radius: 14px;
            padding: 20px 16px 12px 16px;
            text-align: center;
            margin-bottom: 10px;
        }
        .fp-up-icon {
            width: 44px;
            height: 44px;
            margin: 0 auto 10px auto;
            border-radius: 10px;
            background: #e3f5ef;
            color: #0d7a63;
            display: flex;
            align-items: center;
            justify-content: center;
            font-size: 20px;
            font-weight: 700;
        }
        [data-testid="stFileUploaderDropzone"] {
            background-color: #ffffff !important;
            background: #ffffff !important;
            border: 1px solid #d1fae5 !important;
            border-radius: 12px !important;
            color: #0f172a !important;
        }
        [data-testid="stFileUploaderDropzone"] * {
            color: #0f172a !important;
            -webkit-text-fill-color: #0f172a !important;
        }
        [data-testid="stFileUploaderDropzone"] button {
            background-color: #f0fdf9 !important;
            color: #0d7a63 !important;
            -webkit-text-fill-color: #0d7a63 !important;
            border: 1px solid #99d5c5 !important;
            border-radius: 8px !important;
            font-weight: 600 !important;
        }
        /* Archivos adjuntos visibles en blanco con texto negro */
        [data-testid="stFileUploaderFile"],
        [data-testid="stFileUploaderFile"] > div,
        [data-testid="stFileUploader"] ul li,
        [data-testid="stFileUploader"] ul li > div {
            background-color: #ffffff !important;
            background: #ffffff !important;
            color: #0f172a !important;
            border: 1px solid #cbd5e1 !important;
            border-radius: 10px !important;
        }
        [data-testid="stFileUploaderFile"] *,
        [data-testid="stFileUploader"] ul li * {
            color: #0f172a !important;
            -webkit-text-fill-color: #0f172a !important;
        }
        [data-testid="stFileUploaderFile"] small,
        [data-testid="stFileUploader"] ul li small {
            color: #475569 !important;
            -webkit-text-fill-color: #475569 !important;
        }
        [data-testid="stFileUploaderFile"] button,
        [data-testid="stFileUploader"] ul li button {
            background-color: #f1f5f9 !important;
            color: #0f172a !important;
            -webkit-text-fill-color: #0f172a !important;
            border-radius: 999px !important;
        }
        [data-testid="stFileUploaderFile"] svg,
        [data-testid="stFileUploader"] ul li svg,
        [data-testid="stFileUploaderFile"] svg path,
        [data-testid="stFileUploader"] ul li svg path {
            fill: #0f172a !important;
            color: #0f172a !important;
            stroke: #0f172a !important;
        }
        .fp-security {
            text-align: center;
            font-size: 11px;
            color: #0d7a63;
            margin-top: 10px;
        }
        .fp-compat {
            text-align: center;
            margin-top: 22px;
            color: #64748b;
        }
        .fp-compat-title {
            font-size: 10px;
            font-weight: 700;
            letter-spacing: 0.08em;
            color: #64748b;
        }
        .fp-compat-logos {
            display: flex;
            justify-content: center;
            gap: 28px;
            margin-top: 8px;
            font-size: 14px;
            font-weight: 700;
            color: #475569;
        }
        /* Botones sidebar */
        [data-testid="stSidebar"] div.stButton > button {
            background-color: #ffffff;
            color: #334155;
            border: 1px solid transparent;
            border-radius: 10px;
            text-align: left;
            font-weight: 600;
            justify-content: flex-start;
        }
        [data-testid="stSidebar"] div.stButton > button:hover {
            background-color: #ecfdf5;
            color: #0d7a63;
            border-color: #a7f3d0;
        }
        /* Botones secundarios en main */
        [data-testid="stMain"] button[kind="secondary"],
        [data-testid="stMain"] [data-testid="stBaseButton-secondary"] {
            background-color: #ffffff !important;
            color: #0f172a !important;
            border: 1px solid #d1d5db !important;
            border-radius: 10px !important;
            font-weight: 600 !important;
        }
        [data-testid="stMain"] button[kind="secondary"] *,
        [data-testid="stMain"] [data-testid="stBaseButton-secondary"] * {
            color: #0f172a !important;
        }
        [data-testid="stMain"] button[kind="secondary"]:hover,
        [data-testid="stMain"] [data-testid="stBaseButton-secondary"]:hover {
            background-color: #f0fdf9 !important;
            color: #0d7a63 !important;
            border-color: #0d7a63 !important;
        }
        [data-testid="stMain"] button[kind="secondary"]:hover *,
        [data-testid="stMain"] [data-testid="stBaseButton-secondary"]:hover * {
            color: #0d7a63 !important;
        }
        /* Botón primario verde esmeralda */
        [data-testid="stMain"] button[kind="primary"],
        [data-testid="stMain"] [data-testid="stBaseButton-primary"],
        .stButton > button[kind="primary"] {
            background: linear-gradient(90deg, #0b7a62 0%, #0e8d72 100%) !important;
            background-color: #0b7a62 !important;
            color: #ffffff !important;
            border: none !important;
            border-radius: 10px !important;
            padding: 0.65rem 1.2rem !important;
            font-weight: 700 !important;
        }
        [data-testid="stMain"] button[kind="primary"]:hover,
        [data-testid="stMain"] [data-testid="stBaseButton-primary"]:hover,
        .stButton > button[kind="primary"]:hover {
            background: linear-gradient(90deg, #09634f 0%, #0b735d 100%) !important;
            background-color: #09634f !important;
            color: #ffffff !important;
        }
        [data-testid="stMain"] button[kind="primary"] *,
        [data-testid="stMain"] [data-testid="stBaseButton-primary"] * {
            color: #ffffff !important;
        }
        /* Tarjetas superiores Ventana 2 */
        .fp-top-card {
            background: #ffffff;
            border: 1px solid #e5e7eb;
            border-radius: 16px;
            padding: 18px 20px;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.03);
        }
        .fp-card-head {
            display: flex;
            justify-content: space-between;
            align-items: flex-start;
            gap: 8px;
        }
        .fp-card-kicker {
            font-size: 10px;
            font-weight: 700;
            letter-spacing: 0.06em;
            color: #64748b;
            text-transform: uppercase;
        }
        .fp-card-sub {
            font-size: 13px;
            font-weight: 700;
            color: #1e293b;
            margin-top: 2px;
        }
        .fp-badge-warn {
            background: #fef2f2;
            color: #dc2626;
            font-size: 11px;
            font-weight: 600;
            padding: 3px 9px;
            border-radius: 999px;
        }
        .fp-badge-agot {
            background: #fefce8;
            color: #b45309;
            font-size: 11px;
            font-weight: 600;
            padding: 3px 9px;
            border-radius: 999px;
        }
        .fp-card-num {
            font-size: 28px;
            font-weight: 800;
            color: #0f172a;
            margin-top: 12px;
        }
        .fp-card-unit {
            font-size: 13px;
            font-weight: 500;
            color: #64748b;
        }
        .fp-prog-track {
            width: 100%;
            height: 4px;
            background: #f1f5f9;
            border-radius: 999px;
            margin: 12px 0 10px 0;
            overflow: hidden;
        }
        .fp-card-foot {
            font-size: 11px;
            font-weight: 600;
        }
        .fp-chart-header-row {
            display: flex;
            align-items: center;
            gap: 10px;
            margin-bottom: 2px;
        }
        .fp-chart-icon-box {
            width: 34px;
            height: 34px;
            border-radius: 10px;
            background: #f0fdf9;
            border: 1px solid #cceee5;
            color: #0d7a63;
            display: flex;
            align-items: center;
            justify-content: center;
            font-size: 16px;
            font-weight: 800;
            flex-shrink: 0;
        }
        .fp-top-row {
            margin-bottom: 14px;
        }
        .fp-top-title {
            display: flex;
            justify-content: space-between;
            font-size: 13px;
            font-weight: 700;
            color: #0f172a;
            margin-bottom: 5px;
        }
        .fp-top-bar-bg {
            width: 100%;
            height: 6px;
            background: #e2e8f0;
            border-radius: 999px;
            overflow: hidden;
        }
        .fp-top-bar-fill {
            height: 100%;
            background: #0d7a63;
            border-radius: 999px;
        }
        .fp-tip-box {
            background: #f2fbf8;
            border: 1px solid #d5efe7;
            border-radius: 10px;
            padding: 10px 12px;
            font-size: 11px;
            color: #0f5143;
            margin-top: 12px;
        }
        /* Tabla Semáforo en blanco con badges de color */
        .fp-sem-wrap {
            background: #ffffff;
            border: 1px solid #e5e7eb;
            border-radius: 16px;
            padding: 18px 22px;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.03);
        }
        .fp-sem-head {
            display: grid;
            grid-template-columns: 1.5fr 1.1fr 0.9fr;
            padding: 10px 12px;
            border-bottom: 1px solid #e5e7eb;
            font-size: 11px;
            font-weight: 700;
            letter-spacing: 0.05em;
            color: #64748b;
            text-transform: uppercase;
        }
        .fp-sem-row {
            display: grid;
            grid-template-columns: 1.5fr 1.1fr 0.9fr;
            align-items: center;
            padding: 14px 12px;
            background: #ffffff;
            border-bottom: 1px solid #f1f5f9;
            gap: 12px;
        }
        .fp-sem-row:last-child {
            border-bottom: none;
        }
        .fp-prod-cell {
            display: flex;
            align-items: center;
            gap: 12px;
        }
        .fp-pill-crit {
            background: #fee2e2;
            color: #dc2626;
            font-size: 11px;
            font-weight: 700;
            padding: 4px 10px;
            border-radius: 999px;
            white-space: nowrap;
        }
        .fp-pill-prev {
            background: #fef3c7;
            color: #b45309;
            font-size: 11px;
            font-weight: 700;
            padding: 4px 10px;
            border-radius: 999px;
            white-space: nowrap;
        }
        .fp-pill-sal {
            background: #d1fae5;
            color: #047857;
            font-size: 11px;
            font-weight: 700;
            padding: 4px 10px;
            border-radius: 999px;
            white-space: nowrap;
        }
        .fp-prod-name {
            font-size: 14px;
            font-weight: 700;
            color: #0f172a;
        }
        .fp-prod-sub {
            font-size: 11px;
            color: #64748b;
            margin-top: 2px;
        }
        .fp-vence-main {
            font-size: 13px;
            font-weight: 700;
            color: #0f172a;
        }
        .fp-vence-sub {
            font-size: 11px;
            color: #64748b;
            margin-top: 2px;
        }
        .fp-und-val {
            font-size: 14px;
            font-weight: 800;
            color: #0f172a;
            text-align: right;
        }
        .fp-und-sub {
            font-size: 11px;
            color: #64748b;
            text-align: right;
            margin-top: 2px;
        }
        /* Ventana 3: Sugerido de Pedido */
        .fp-pedido-banner {
            background: linear-gradient(90deg, #09735d 0%, #0d826a 55%, #0a6d75 100%);
            border-radius: 14px;
            padding: 18px 24px;
            color: #ffffff;
            display: flex;
            justify-content: space-between;
            align-items: center;
            gap: 16px;
            margin-bottom: 18px;
            box-shadow: 0 4px 14px rgba(9, 115, 93, 0.16);
        }
        .fp-banner-left {
            display: flex;
            align-items: center;
            gap: 14px;
        }
        .fp-banner-icon {
            width: 40px;
            height: 40px;
            border-radius: 10px;
            background: rgba(255, 255, 255, 0.16);
            display: flex;
            align-items: center;
            justify-content: center;
            font-size: 18px;
            flex-shrink: 0;
        }
        .fp-banner-kicker {
            font-size: 10px;
            font-weight: 700;
            letter-spacing: 0.08em;
            color: #a7f3d0;
            text-transform: uppercase;
        }
        .fp-banner-title {
            font-size: 18px;
            font-weight: 800;
            color: #ffffff;
            margin-top: 1px;
        }
        .fp-banner-sub {
            font-size: 12px;
            color: #d1fae5;
            margin-top: 2px;
        }
        .fp-banner-stats {
            display: flex;
            align-items: center;
            gap: 24px;
            text-align: left;
        }
        .fp-banner-divider {
            width: 1px;
            height: 36px;
            background: rgba(255, 255, 255, 0.25);
        }
        .fp-banner-stat-lbl {
            font-size: 10px;
            font-weight: 700;
            letter-spacing: 0.06em;
            color: #a7f3d0;
            text-transform: uppercase;
        }
        .fp-banner-stat-val {
            font-size: 22px;
            font-weight: 800;
            color: #ffffff;
            line-height: 1.15;
        }
        .fp-pedido-card {
            background: #ffffff;
            border: 1px solid #e5e7eb;
            border-radius: 16px;
            padding: 20px 22px;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.03);
        }
        .fp-ped-head {
            display: grid;
            grid-template-columns: 1.7fr 0.9fr 1.2fr 1.2fr 0.8fr;
            padding: 10px 10px;
            border-bottom: 1px solid #e5e7eb;
            font-size: 10px;
            font-weight: 700;
            letter-spacing: 0.05em;
            color: #64748b;
            text-transform: uppercase;
        }
        .fp-ped-row {
            display: grid;
            grid-template-columns: 1.7fr 0.9fr 1.2fr 1.2fr 0.8fr;
            align-items: center;
            padding: 14px 10px;
            background: #ffffff;
            border-bottom: 1px solid #f1f5f9;
            gap: 10px;
        }
        .fp-ped-row:last-child {
            border-bottom: none;
        }
        .fp-med-box {
            width: 36px;
            height: 36px;
            border-radius: 10px;
            background: #f0fdf9;
            border: 1px solid #d1fae5;
            display: flex;
            align-items: center;
            justify-content: center;
            font-size: 15px;
            flex-shrink: 0;
        }
        .fp-proy-bar-bg {
            width: 68px;
            height: 4px;
            background: #e2e8f0;
            border-radius: 999px;
            overflow: hidden;
            display: inline-block;
            vertical-align: middle;
            margin-left: 8px;
        }
        .fp-proy-bar-fill {
            height: 100%;
            background: #1d4ed8;
            border-radius: 999px;
        }
        .fp-sug-box {
            display: inline-block;
            border: 1px solid #a7f3d0;
            background: #f7fcfa;
            border-radius: 8px;
            padding: 3px 9px;
            font-size: 13px;
            font-weight: 800;
            color: #0d7a63;
        }
        .fp-sug-sub {
            font-size: 10px;
            color: #0d7a63;
            font-weight: 600;
            margin-top: 3px;
        }
        .fp-st-crit {
            background: #fee2e2;
            color: #dc2626;
            font-size: 11px;
            font-weight: 700;
            padding: 3px 10px;
            border-radius: 999px;
            display: inline-block;
        }
        .fp-st-bajo {
            background: #fef3c7;
            color: #b45309;
            font-size: 11px;
            font-weight: 700;
            padding: 3px 10px;
            border-radius: 999px;
            display: inline-block;
        }
        .fp-st-est {
            background: #e0f2fe;
            color: #0369a1;
            font-size: 11px;
            font-weight: 700;
            padding: 3px 10px;
            border-radius: 999px;
            display: inline-block;
        }
        .fp-ped-foot {
            display: flex;
            justify-content: space-between;
            align-items: center;
            padding-top: 14px;
            margin-top: 4px;
            border-top: 1px solid #e5e7eb;
            font-size: 12px;
            color: #64748b;
        }
        .fp-total-pill {
            background: #e6f7f2;
            color: #0d7a63;
            font-weight: 800;
            font-size: 13px;
            padding: 4px 10px;
            border-radius: 8px;
            margin-left: 8px;
        }
        .fp-listo-card {
            background: #ffffff;
            border: 1px solid #e5e7eb;
            border-radius: 14px;
            padding: 16px 22px;
            margin-top: 14px;
            display: flex;
            justify-content: space-between;
            align-items: center;
            gap: 12px;
        }
        /* Buscador en blanco con texto negro */
        [data-testid="stTextInput"] input {
            background-color: #ffffff !important;
            background: #ffffff !important;
            color: #0f172a !important;
            -webkit-text-fill-color: #0f172a !important;
            border: 1px solid #cbd5e1 !important;
            border-radius: 10px !important;
        }
        [data-testid="stTextInput"] input::placeholder {
            color: #334155 !important;
            -webkit-text-fill-color: #334155 !important;
            opacity: 1 !important;
        }
        /* Selectbox en blanco con texto negro */
        .stSelectbox,
        [data-testid="stSelectbox"],
        [data-testid="stSelectbox"] > div,
        [data-testid="stSelectbox"] [data-baseweb="select"],
        [data-testid="stSelectbox"] [data-baseweb="select"] > div,
        [data-testid="stSelectbox"] [data-baseweb="select"] > div > div {
            background-color: #ffffff !important;
            background: #ffffff !important;
            color: #0f172a !important;
            -webkit-text-fill-color: #0f172a !important;
            border-color: #cbd5e1 !important;
            border-radius: 10px !important;
        }
        .stSelectbox *,
        [data-testid="stSelectbox"] *,
        [data-testid="stSelectbox"] [data-baseweb="select"] span,
        [data-testid="stSelectbox"] [data-baseweb="select"] div,
        [data-testid="stSelectbox"] [data-baseweb="select"] input {
            color: #0f172a !important;
            -webkit-text-fill-color: #0f172a !important;
        }
        .stSelectbox svg,
        [data-testid="stSelectbox"] svg,
        [data-testid="stSelectbox"] [data-baseweb="select"] svg,
        [data-testid="stSelectbox"] [data-baseweb="select"] svg path {
            fill: #0f172a !important;
            color: #0f172a !important;
        }
        /* Menú desplegable en blanco con letras negras */
        div[data-baseweb="popover"],
        div[data-baseweb="popover"] > div,
        div[data-baseweb="popover"] ul[role="listbox"],
        div[data-baseweb="popover"] ul[role="listbox"] li {
            background-color: #ffffff !important;
            background: #ffffff !important;
            color: #0f172a !important;
            -webkit-text-fill-color: #0f172a !important;
        }
        div[data-baseweb="popover"] ul[role="listbox"] li:hover,
        div[data-baseweb="popover"] ul[role="listbox"] li[aria-selected="true"] {
            background-color: #ecfdf5 !important;
            color: #0d7a63 !important;
            -webkit-text-fill-color: #0d7a63 !important;
        }
        .st-emotion-cache-1v4vopr {
            background-color: #ffffff;
        }
        .st-emotion-cache-1bf6p46 {
            background-color: #ffffff;
        }
        .st-emotion-cache-1avfcta {
            background-color: #ffffff;
        }
    </style>
    """,
    unsafe_allow_html=True,
)

# --- ESTADO DE SESIÓN ---
if "pagina_actual" not in st.session_state:
    st.session_state.pagina_actual = "carga"
if "subvista_riesgo" not in st.session_state:
    st.session_state.subvista_riesgo = "ventas"
if "filtro_semaforo_tab" not in st.session_state:
    st.session_state.filtro_semaforo_tab = "Todos"
if "nombre_drogueria" not in st.session_state:
    st.session_state.nombre_drogueria = "Droguería"
if "sede_drogueria" not in st.session_state:
    st.session_state.sede_drogueria = "Sede principal"
if "datos_cargados" not in st.session_state:
    st.session_state.datos_cargados = False


def identificar_archivos(archivos):
    df_inv = None
    df_vta = None
    nombre_detectado = None

    for item in archivos:
        nombre = item.name if hasattr(item, "name") else Path(item).name
        nombre_low = nombre.lower()

        if nombre_detectado is None and "_" in nombre:
            posible = nombre.split("_", 1)[1].rsplit(".", 1)[0].replace("_", " ").strip()
            if posible and posible.lower() not in {"farmacia", "inventario", "ventas"}:
                nombre_detectado = posible

        hojas = cargar_hojas_excel(item)
        for hoja_nom, df_h in hojas.items():
            h_low = hoja_nom.lower()
            cols_low = {str(c).strip().lower() for c in df_h.columns}
            if "inventario" in h_low or "inventario" in nombre_low or {"stock_actual", "fecha_vencimiento"}.issubset(cols_low):
                if df_inv is None or "inventario" in h_low:
                    df_inv = df_h
            if "ventas" in h_low or "ventas" in nombre_low or {"total_venta_cop", "id_venta"}.intersection(cols_low):
                if df_vta is None or "ventas" in h_low:
                    df_vta = df_h

    return df_inv, df_vta, nombre_detectado


# --- SIDEBAR ---
with st.sidebar:
    st.markdown(
        """<div class='fp-brand-box'>
            <div class='fp-pill-badge'>
                <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="#ffffff" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">
                    <path d="m10.5 20.5 10-10a4.95 4.95 0 1 0-7-7l-10 10a4.95 4.95 0 1 0 7 7Z"/>
                    <path d="m8.5 8.5 7 7"/>
                </svg>
            </div>
            <div>
                <div class='fp-brand-name'>Farma<span class='fp-brand-accent'>Predict</span></div>
                <div class='fp-brand-sub'>INVENTARIO INTELIGENTE</div>
            </div>
        </div>""",
        unsafe_allow_html=True,
    )
    st.markdown("**ESPACIO DE TRABAJO**")

    if st.button("⬆️  Cargar datos", use_container_width=True):
        st.session_state.pagina_actual = "carga"
        st.rerun()

    if st.button("⊞  Dashboard de Riesgo", use_container_width=True):
        if st.session_state.datos_cargados:
            st.session_state.pagina_actual = "riesgo"
            st.rerun()
        else:
            st.warning("Primero procesa los datos en Cargar datos.")

    if st.button("🛒  Sugerido de compras", use_container_width=True):
        if st.session_state.datos_cargados:
            st.session_state.pagina_actual = "compras"
            st.rerun()
        else:
            st.warning("Primero procesa los datos en Cargar datos.")

    estado_label = "Datos actualizados" if st.session_state.datos_cargados else "Sin procesar aún"
    st.markdown(
        f"""<div class='fp-sidebar-bottom'>
            <div style='background:#f8fafc;border:1px solid #e2e8f0;border-radius:12px;padding:10px 12px;margin-bottom:14px;'>
                <div style='font-size:12px;font-weight:700;color:#0f172a;'>↻ {estado_label}</div>
                <div style='font-size:11px;color:#64748b;'>{st.session_state.nombre_drogueria}</div>
            </div>
            <div style='font-size:12px;color:#64748b;margin-bottom:14px;'>? Centro de ayuda</div>
            <div style='font-size:14px;font-weight:700;color:#0f172a;line-height:1.25;'>
                {st.session_state.nombre_drogueria}<br>
                <span style='font-size:12px;font-weight:500;color:#64748b;'>{st.session_state.sede_drogueria}</span>
            </div>
        </div>""",
        unsafe_allow_html=True,
    )

# --- TOP BAR ---
titulos_top = {
    "carga": "Carga de datos",
    "riesgo": "Dashboard de Riesgo",
    "compras": "Sugerido de compras",
}
titulo_top = titulos_top.get(st.session_state.pagina_actual, "FarmaPredict")

st.markdown(
    f"""<div class='fp-topbar'>
        <div class='fp-topbar-left'>{titulo_top}</div>
        <div class='fp-topbar-right'>
            <div class='fp-search-fake'>🔍 Buscar productos... &nbsp;&nbsp; ⌘K</div>
            <div class='fp-drog-pill'>
                + {st.session_state.nombre_drogueria}<br>
                <span style='font-weight:500;color:#475569;font-size:11px;'>{st.session_state.sede_drogueria}</span>
            </div>
        </div>
    </div>""",
    unsafe_allow_html=True,
)

# ==============================================================================
# VENTANA 1: CARGA DE DATOS
# ==============================================================================
if st.session_state.pagina_actual == "carga":
    st.markdown("<div class='fp-kicker'>✨ ANÁLISIS INTELIGENTE DE INVENTARIO</div>", unsafe_allow_html=True)
    st.markdown("<div class='fp-title'>Carga de Inventario y Ventas</div>", unsafe_allow_html=True)
    st.markdown("<div class='fp-subtitle'>Convierte tus datos de ventas e inventario en decisiones claras para tu farmacia.</div>", unsafe_allow_html=True)

    _, col_mid, _ = st.columns([1, 2.2, 1])
    with col_mid:
        st.markdown(
            """<div class='fp-dashed-box'>
                <div class='fp-up-icon'>⇪</div>
                <div style='font-size:16px;font-weight:700;color:#0f172a;'>Arrastra aquí tus archivos Excel o CSV</div>
                <!-- <div style='font-size:12px;color:#64748b;margin-top:2px;'>exportados desde tu software POS</div> -->
                <div style='font-size:11px;color:#94a3b8;margin-top:8px;'>Formatos admitidos: .XLSX, .XLS y .CSV</div>
            </div>""",
            unsafe_allow_html=True,
        )

        archivos_subidos = st.file_uploader(
            "Seleccionar archivos",
            type=["xlsx", "xls", "csv"],
            accept_multiple_files=True,
            label_visibility="collapsed",
        )

        archivos_carpeta = sorted([
            p for p in BASE_DIR.iterdir()
            if p.suffix.lower() in {".xlsx", ".xls", ".csv"} and not p.name.startswith("sugerido_")
        ])
        usar_carpeta = False
        if archivos_carpeta:
            usar_carpeta = st.checkbox(
                f"Cargar desde carpeta del proyecto ({', '.join(p.name for p in archivos_carpeta)})",
                value=not bool(archivos_subidos),
            )

        if st.button("✨ Procesar y Analizar Datos  →", type="primary", use_container_width=True):
            fuente = archivos_subidos if archivos_subidos else (archivos_carpeta if usar_carpeta else [])
            if not fuente:
                st.warning("Sube tus archivos o activa los archivos de la carpeta del proyecto.")
            else:
                df_inv, df_vta, nom_det = identificar_archivos(fuente)
                if df_inv is None:
                    st.error("No se encontró una hoja o archivo de inventario válido.")
                else:
                    st.session_state.df_inv_raw = df_inv
                    st.session_state.df_vta_raw = df_vta
                    if nom_det:
                        st.session_state.nombre_drogueria = nom_det
                    st.session_state.datos_cargados = True
                    st.session_state.pagina_actual = "riesgo"
                    st.rerun()

        st.markdown(
            "<div class='fp-security'>✓ Tus datos son procesados de forma segura y confidencial.</div>",
            unsafe_allow_html=True,
        )

        st.markdown(
            """<div class='fp-compat'>
                <div class='fp-compat-title'>COMPATIBLE CON</div>
                <div class='fp-compat-logos'>
                    <span>pymes+</span>
                    <span>⊞ Excel</span>
                    <span>Loggro</span>
                    <span>Alegra</span>
                </div>
                <div style='font-size:11px;color:#94a3b8;margin-top:4px;'>y otros sistemas de facturación</div>
            </div>""",
            unsafe_allow_html=True,
        )

# ==============================================================================
# VENTANA 2: DASHBOARD DE RIESGO
# ==============================================================================
elif st.session_state.pagina_actual == "riesgo":
    df_inv_raw = st.session_state.get("df_inv_raw")
    df_vta_raw = st.session_state.get("df_vta_raw")

    if df_inv_raw is None:
        st.warning("No hay datos cargados. Regresa a Cargar datos.")
        st.stop()

    df_proc = procesar_datos_farmacia(df_inv_raw, df_vta_raw)

    c_saludo, c_btn = st.columns([3.2, 1])
    with c_saludo:
        st.markdown(
            "<div style='font-size:10px;font-weight:700;letter-spacing:0.08em;color:#0d7a63;text-transform:uppercase;'>ESTADO DE INVENTARIO</div>",
            unsafe_allow_html=True,
        )
        st.markdown(
            "<div style='font-size:32px;font-weight:800;color:#0f172a;line-height:1.15;'>Este es el estado de tu inventario</div>",
            unsafe_allow_html=True,
        )
        st.markdown(
            "<div style='font-size:13px;color:#64748b;margin-top:2px;'>Revisa rotación, vencimientos y productos críticos antes de comprar.</div>",
            unsafe_allow_html=True,
        )
    with c_btn:
        st.markdown("<div style='height:18px;'></div>", unsafe_allow_html=True)
        if st.button("🛒  Ver sugerido de compras →", type="primary", use_container_width=True):
            st.session_state.pagina_actual = "compras"
            st.rerun()

    st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)

    total_prod = len(df_proc)
    if "Valor_Riesgo_COP" in df_proc.columns:
        if "Días_Vencer" in df_proc.columns:
            valor_riesgo = float(df_proc.loc[df_proc["Días_Vencer"] <= 30, "Valor_Riesgo_COP"].sum())
        else:
            valor_riesgo = float(df_proc["Valor_Riesgo_COP"].sum())
    else:
        valor_riesgo = 0.0

    unid_menos_30 = int(df_proc.loc[df_proc["Días_Vencer"] <= 30, "Stock_Actual"].sum()) if "Días_Vencer" in df_proc.columns else 0

    crit_stock = df_proc[df_proc["Estado_Stock_Calc"].isin(["Crítico / Agotado", "Crítico", "Agotado"])] if "Estado_Stock_Calc" in df_proc.columns else df_proc[df_proc["Sugerido_Pedido"] > 0]
    agotados_cnt = int((df_proc["Stock_Actual"] <= 0).sum()) if "Stock_Actual" in df_proc.columns else 0

    t1, t2, t3 = st.columns(3)
    with t1:
        st.markdown(
            f"""<div class='fp-top-card'>
                <div class='fp-card-head'>
                    <div>
                        <div class='fp-card-kicker'>TOTAL ANALIZADO</div>
                        <div class='fp-card-sub'>Medicamentos</div>
                    </div>
                    <span style='font-size:12px;font-weight:700;color:#0d7a63;'>📦</span>
                </div>
                <div class='fp-card-num'>{total_prod:,} <span class='fp-card-unit'>lotes / ítems</span></div>
                <div class='fp-prog-track'><div style='width:80%;height:100%;background:#1d4ed8;'></div></div>
                <div class='fp-card-foot' style='color:#0d7a63;'>✓ Inventario procesado correctamente</div>
            </div>""",
            unsafe_allow_html=True,
        )
    with t2:
        st.markdown(
            f"""<div class='fp-top-card'>
                <div class='fp-card-head'>
                    <div>
                        <div class='fp-card-kicker'>VENCIMIENTOS</div>
                        <div class='fp-card-sub'>Valor en riesgo</div>
                    </div>
                    <span class='fp-badge-warn'>Requiere atención</span>
                </div>
                <div class='fp-card-num'>${valor_riesgo:,.0f} <span class='fp-card-unit'>COP</span></div>
                <div class='fp-prog-track'><div style='width:65%;height:100%;background:#dc2626;'></div></div>
                <div class='fp-card-foot' style='color:#dc2626;'>🕒 {unid_menos_30:,} unidades vencen en ≤ 30 días</div>
            </div>""",
            unsafe_allow_html=True,
        )
    with t3:
        st.markdown(
            f"""<div class='fp-top-card'>
                <div class='fp-card-head'>
                    <div>
                        <div class='fp-card-kicker'>DESABASTECIMIENTO</div>
                        <div class='fp-card-sub'>Productos críticos</div>
                    </div>
                    <span class='fp-badge-agot'>{agotados_cnt} agotados</span>
                </div>
                <div class='fp-card-num'>{len(crit_stock)} <span class='fp-card-unit'>productos</span></div>
                <div class='fp-prog-track'><div style='width:55%;height:100%;background:#d97706;'></div></div>
                <div class='fp-card-foot' style='color:#d97706;'>↗ Demanda proyectada supera el stock</div>
            </div>""",
            unsafe_allow_html=True,
        )

    st.markdown("<div style='height:14px;'></div>", unsafe_allow_html=True)

    alertas_cnt = int(df_proc["Estado_Vencimiento"].isin(["Crítico", "Preventivo"]).sum()) if "Estado_Vencimiento" in df_proc.columns else 0
    s1, s2, _ = st.columns([1.4, 1.8, 3])
    with s1:
        tipo_btn_v = "primary" if st.session_state.subvista_riesgo == "ventas" else "secondary"
        if st.button("📈 Analítica de ventas", type=tipo_btn_v, use_container_width=True):
            st.session_state.subvista_riesgo = "ventas"
            st.rerun()
    with s2:
        tipo_btn_s = "primary" if st.session_state.subvista_riesgo == "semaforo" else "secondary"
        if st.button(f"⚠️ Semáforo de vencimientos ({alertas_cnt})", type=tipo_btn_s, use_container_width=True):
            st.session_state.subvista_riesgo = "semaforo"
            st.rerun()

    st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)

    if st.session_state.subvista_riesgo == "ventas":
        col_izq, col_der = st.columns([1.45, 1])

        with col_izq:
            df_mes_full = ventas_mensuales(df_vta_raw)

            if not df_mes_full.empty:
                df_graf = df_mes_full.tail(6).reset_index(drop=True)
                n_meses = len(df_graf)
                opciones_mes = list(df_graf["Mes_Clave"])
                indice_defecto = len(opciones_mes) - 1

                c_tit, c_sel = st.columns([2.2, 1.1])
                with c_tit:
                    st.markdown(
                        f"""<div class='fp-chart-header-row'>
                            <div class='fp-chart-icon-box'>📈</div>
                            <div>
                                <div style='font-size:17px;font-weight:800;color:#0f172a;line-height:1.15;'>Comportamiento de Ventas</div>
                                <div style='font-size:12px;color:#64748b;'>{n_meses} {'mes registrado' if n_meses == 1 else 'meses registrados'}</div>
                            </div>
                        </div>""",
                        unsafe_allow_html=True,
                    )
                with c_sel:
                    mes_sel = st.selectbox(
                        "Mes",
                        options=opciones_mes,
                        index=indice_defecto,
                        key="sel_mes_comportamiento",
                        label_visibility="collapsed",
                    )

                idx_actual = opciones_mes.index(mes_sel)
                fila_act = df_graf.iloc[idx_actual]
                monto_mes = float(fila_act["Total_COP"])
                titulo_mes = str(fila_act["Mes_Titulo"])

                if monto_mes >= 1_000_000:
                    monto_fmt = f"${monto_mes / 1_000_000:,.1f}M".replace(",", ".")
                else:
                    monto_fmt = f"${monto_mes:,.0f}"

                if idx_actual > 0:
                    prev_val = float(df_graf.iloc[idx_actual - 1]["Total_COP"])
                    if prev_val > 0:
                        var_pct = ((monto_mes - prev_val) / prev_val) * 100
                        signo = "+" if var_pct > 0 else ""
                        var_txt = f"{signo}{var_pct:.1f}% vs. mes anterior".replace(".", ",")
                        var_color = "#0d7a63" if var_pct >= 0 else "#dc2626"
                    else:
                        var_txt = "Sin base mes anterior"
                        var_color = "#64748b"
                else:
                    var_txt = "Primer mes registrado"
                    var_color = "#64748b"

                st.markdown(
                    f"""<div style='margin-top:8px;'>
                        <div style='font-size:10px;font-weight:700;letter-spacing:0.06em;color:#64748b;'>VENTAS EN {titulo_mes}</div>
                        <div style='display:flex;justify-content:space-between;align-items:baseline;gap:12px;margin-top:2px;'>
                            <div>
                                <span style='font-size:30px;font-weight:800;color:#0f172a;letter-spacing:-0.02em;'>{monto_fmt}</span>
                                <span style='font-size:12px;font-weight:600;color:#64748b;margin-left:4px;'>COP</span>
                            </div>
                            <div style='font-size:12px;font-weight:700;color:{var_color};'>📈 {var_txt}</div>
                        </div>
                    </div>""",
                    unsafe_allow_html=True,
                )

                fig_line = go.Figure()
                fig_line.add_trace(
                    go.Scatter(
                        x=df_graf["Mes_Corto"],
                        y=df_graf["Total_COP"],
                        mode="lines+markers",
                        line=dict(color="#0d7a63", width=3),
                        marker=dict(
                            color="#ffffff",
                            line=dict(color="#0d7a63", width=3),
                            size=9,
                        ),
                        fill="tozeroy",
                        fillcolor="rgba(13, 122, 99, 0.11)",
                        hovertemplate="<b>%{x}</b><br>Ventas: $%{y:,.0f} COP<extra></extra>",
                    )
                )

                fig_line.update_layout(
                    height=280,
                    margin=dict(l=10, r=14, t=12, b=10),
                    paper_bgcolor="#ffffff",
                    plot_bgcolor="#ffffff",
                    showlegend=False,
                    xaxis=dict(
                        title=dict(text="Mes", font=dict(color="#475569", size=12)),
                        type="category",
                        categoryorder="array",
                        categoryarray=list(df_graf["Mes_Corto"]),
                        showline=True,
                        linecolor="#cbd5e1",
                        linewidth=1.2,
                        ticks="outside",
                        tickcolor="#cbd5e1",
                        showgrid=False,
                        tickfont=dict(color="#334155", size=12),
                    ),
                    yaxis=dict(
                        title=dict(text="Ventas (COP)", font=dict(color="#475569", size=12)),
                        showline=True,
                        linecolor="#cbd5e1",
                        linewidth=1.2,
                        ticks="outside",
                        tickcolor="#cbd5e1",
                        tickformat="$,.0f",
                        rangemode="tozero",
                        showgrid=True,
                        gridcolor="#e2e8f0",
                        gridwidth=1,
                        tickfont=dict(color="#334155", size=11),
                    ),
                )
                st.plotly_chart(fig_line, use_container_width=True)
            else:
                st.markdown("#### Comportamiento de Ventas")
                st.info("No hay datos de ventas mensuales disponibles.")

        with col_der:
            st.markdown("#### Top 5 Medicamentos")
            st.caption("Mayor rotación en unidades vendidas")

            top5 = (
                df_proc.groupby("Producto", as_index=False)["Unidades_Vendidas"]
                .sum()
                .sort_values("Unidades_Vendidas", ascending=False)
                .head(5)
            )

            max_und = max(float(top5["Unidades_Vendidas"].max()), 1.0) if not top5.empty else 1.0
            for idx, (_, row) in enumerate(top5.iterrows(), start=1):
                und_val = int(row["Unidades_Vendidas"])
                pct_w = min(100, round((und_val / max_und) * 100))
                st.markdown(
                    f"""<div class='fp-top-row'>
                        <div class='fp-top-title'>
                            <span>{idx}. {row['Producto']}</span>
                            <span>{und_val:,} und</span>
                        </div>
                        <div class='fp-top-bar-bg'>
                            <div class='fp-top-bar-fill' style='width:{pct_w}%;'></div>
                        </div>
                    </div>""",
                    unsafe_allow_html=True,
                )

            st.markdown(
                "<div class='fp-tip-box'>✨ Garantizar stock en estos ítems previene quiebres de caja e insatisfacción del cliente.</div>",
                unsafe_allow_html=True,
            )

    else:
        st.markdown("#### Semáforo de vencimientos")
        st.caption("Prioriza los medicamentos según su fecha de caducidad.")

        cnt_todos = len(df_proc)
        cnt_crit = int((df_proc["Estado_Vencimiento"] == "Crítico").sum())
        cnt_prev = int((df_proc["Estado_Vencimiento"] == "Preventivo").sum())
        cnt_sal = int((df_proc["Estado_Vencimiento"] == "Saludable").sum())

        b1, b2, b3, b4, _ = st.columns([1.1, 1.7, 1.7, 1.3, 2.2])
        with b1:
            if st.button(
                f"Todos ({cnt_todos})",
                type="primary" if st.session_state.filtro_semaforo_tab == "Todos" else "secondary",
                use_container_width=True,
            ):
                st.session_state.filtro_semaforo_tab = "Todos"
                st.rerun()
        with b2:
            if st.button(
                f"🔴 Próximos a vencer ({cnt_crit})",
                type="primary" if st.session_state.filtro_semaforo_tab == "Crítico" else "secondary",
                use_container_width=True,
            ):
                st.session_state.filtro_semaforo_tab = "Crítico"
                st.rerun()
        with b3:
            if st.button(
                f"🟠 Alerta preventiva ({cnt_prev})",
                type="primary" if st.session_state.filtro_semaforo_tab == "Preventivo" else "secondary",
                use_container_width=True,
            ):
                st.session_state.filtro_semaforo_tab = "Preventivo"
                st.rerun()
        with b4:
            if st.button(
                f"🟢 Saludable ({cnt_sal})",
                type="primary" if st.session_state.filtro_semaforo_tab == "Saludable" else "secondary",
                use_container_width=True,
            ):
                st.session_state.filtro_semaforo_tab = "Saludable"
                st.rerun()

        st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)

        tab_sel = st.session_state.filtro_semaforo_tab
        df_sem = df_proc.copy() if tab_sel == "Todos" else df_proc[df_proc["Estado_Vencimiento"] == tab_sel].copy()

        filas_html = []
        for _, r in df_sem.iterrows():
            estado = str(r.get("Estado_Vencimiento", "Saludable"))
            if estado == "Crítico":
                pill_cls = "fp-pill-crit"
                accion_txt = "Atención inmediata"
            elif estado == "Preventivo":
                pill_cls = "fp-pill-prev"
                accion_txt = "Planificar salida"
            else:
                pill_cls = "fp-pill-sal"
                accion_txt = "Sin riesgo"

            prod_nom = str(r.get("Producto", "Producto"))
            lote_txt = str(r.get("Lote", ""))
            dias_v = r.get("Días_Vencer", "")
            dias_str = f"Vence en {int(dias_v)} días" if pd.notna(dias_v) and str(dias_v) != "" else str(r.get("Fecha_Vencimiento_Fmt", ""))
            stock_val = int(r.get("Stock_Actual", 0)) if pd.notna(r.get("Stock_Actual", 0)) else 0
            riesgo_val = float(r.get("Valor_Riesgo_COP", 0.0)) if pd.notna(r.get("Valor_Riesgo_COP", 0.0)) else 0.0

            filas_html.append(
                f"""<div class='fp-sem-row'>
                    <div class='fp-prod-cell'>
                        <span class='{pill_cls}'>• {estado}</span>
                        <div>
                            <div class='fp-prod-name'>{prod_nom}</div>
                            <div class='fp-prod-sub'>Lote {lote_txt}</div>
                        </div>
                    </div>
                    <div>
                        <div class='fp-vence-main'>{dias_str}</div>
                        <div class='fp-vence-sub'>{accion_txt}</div>
                    </div>
                    <div>
                        <div class='fp-und-val'>{stock_val:,} und.</div>
                        <div class='fp-und-sub'>${riesgo_val:,.0f} COP</div>
                    </div>
                </div>"""
            )

        cuerpo_filas = "".join(filas_html) if filas_html else "<div style='padding:18px;color:#64748b;font-size:13px;'>No hay medicamentos en esta categoría.</div>"

        st.markdown(
            f"""<div class='fp-sem-wrap'>
                <div class='fp-sem-head'>
                    <div>PRODUCTO</div>
                    <div>FECHA DE VENCIMIENTO</div>
                    <div style='text-align:right;'>UNIDADES EN RIESGO</div>
                </div>
                {cuerpo_filas}
                <div style='font-size:11px;color:#64748b;padding-top:12px;border-top:1px solid #e5e7eb;margin-top:4px;'>
                    <span style='color:#dc2626;font-weight:700;'>● Rojo</span> · Menos de 30 días &nbsp;&nbsp;&nbsp;
                    <span style='color:#d97706;font-weight:700;'>● Amarillo</span> · 31 a 90 días &nbsp;&nbsp;&nbsp;
                    <span style='color:#0d7a63;font-weight:700;'>● Verde</span> · Más de 90 días
                </div>
            </div>""",
            unsafe_allow_html=True,
        )

# ==============================================================================
# VENTANA 3: SUGERIDO DE PEDIDO PARA EL MES
# ==============================================================================
elif st.session_state.pagina_actual == "compras":
    df_inv_raw = st.session_state.get("df_inv_raw")
    df_vta_raw = st.session_state.get("df_vta_raw")

    if df_inv_raw is None:
        st.warning("No hay datos cargados. Regresa a Cargar datos.")
        st.stop()

    h_left, h_right = st.columns([3.4, 1.1])
    with h_left:
        st.markdown(
            "<div style='font-size:10px;font-weight:700;letter-spacing:0.08em;color:#0d7a63;text-transform:uppercase;'>✨ ANALÍTICA PREDICTIVA</div>",
            unsafe_allow_html=True,
        )
        st.markdown(
            "<div style='font-size:32px;font-weight:800;color:#0f172a;line-height:1.15;'>Sugerido de Pedido para el Mes</div>",
            unsafe_allow_html=True,
        )
        st.markdown(
            "<div style='font-size:13px;color:#64748b;margin-top:2px;'>Recomendaciones calculadas a partir de las ventas registradas, el comportamiento de los productos y los niveles actuales de inventario.</div>",
            unsafe_allow_html=True,
        )
    with h_right:
        st.markdown("<div style='height:18px;'></div>", unsafe_allow_html=True)
        opcion_proy = st.selectbox(
            "Periodo de proyección",
            options=["Proyección 30 días", "Proyección 45 días", "Proyección 15 días"],
            index=0,
            label_visibility="collapsed",
        )

    mapa_dias = {
        "Proyección 15 días": 15,
        "Proyección 30 días": 30,
        "Proyección 45 días": 45,
    }
    dias_cob_sel = mapa_dias.get(opcion_proy, 30)

    df_proc = procesar_datos_farmacia(df_inv_raw, df_vta_raw, dias_cobertura=dias_cob_sel).copy()

    def clasificar_reposicion(row):
        stock = float(row.get("Stock_Actual", 0) or 0)
        stock_min = float(row.get("Stock_Mínimo", 0) or 0)
        est_venc = str(row.get("Estado_Vencimiento", ""))
        dem = float(row.get("Venta_Proyectada", 0) or 0)
        sug = float(row.get("Sugerido_Pedido", 0) or 0)
        dias_cob = float(row.get("Días_Cobertura", 999) or 999)

        # Crítico: agotados, lotes próximos a vencer (<= 30 días) o por debajo del stock mínimo
        if stock <= 0 or est_venc == "Crítico" or stock <= stock_min or dias_cob <= 7:
            return "Crítico"
        # Bajo: unidades bajas respecto a la demanda proyectada o requiere pedido
        if sug > 0 or dias_cob <= 20 or (dem > 0 and stock <= dem):
            return "Bajo"
        return "Estable"

    df_proc["Estado_Reposicion"] = df_proc.apply(clasificar_reposicion, axis=1)

    st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)

    # Incluye agotados, críticos (incluidos próximos a vencer) y bajos que requieren reposición
    df_sugeridos = df_proc[
        (df_proc["Sugerido_Pedido"] > 0)
        | (df_proc["Estado_Reposicion"].isin(["Crítico", "Bajo"]))
    ].copy()

    # Si un producto crítico por vencimiento o agotado quedó con sugerido 0 porque no tenía ventas ni mínimo, asegurar mínimo de reposición
    df_sugeridos["Sugerido_Pedido"] = np.where(
        (df_sugeridos["Sugerido_Pedido"] <= 0) & (df_sugeridos["Estado_Reposicion"] == "Crítico"),
        np.maximum(df_sugeridos["Stock_Mínimo"], np.maximum(df_sugeridos["Stock_Actual"], 1)),
        df_sugeridos["Sugerido_Pedido"],
    ).astype(int)
    df_sugeridos["Inversión_Sugerida_COP"] = df_sugeridos["Sugerido_Pedido"] * df_sugeridos["Costo_Unitario_COP"]

    inversion_est = float(df_sugeridos["Inversión_Sugerida_COP"].sum()) if "Inversión_Sugerida_COP" in df_sugeridos.columns else 0.0
    total_refs_sug = len(df_sugeridos)

    st.markdown(
        f"""<div class='fp-pedido-banner'>
            <div class='fp-banner-left'>
                <div class='fp-banner-icon'>✨</div>
                <div>
                    <div class='fp-banner-kicker'>PROYECCIÓN INTELIGENTE</div>
                    <div class='fp-banner-title'>Tu pedido recomendado está listo</div>
                    <div class='fp-banner-sub'>Analizamos tus ventas para ayudarte a comprar lo justo antes de desabastecerte.</div>
                </div>
            </div>
            <div class='fp-banner-stats'>
                <div>
                    <div class='fp-banner-stat-lbl'>INVERSIÓN ESTIMADA</div>
                    <div class='fp-banner-stat-val'>${inversion_est:,.0f} <span style='font-size:12px;font-weight:600;color:#d1fae5;'>COP</span></div>
                </div>
                <div class='fp-banner-divider'></div>
                <div>
                    <div class='fp-banner-stat-lbl'>PRODUCTOS SUGERIDOS</div>
                    <div class='fp-banner-stat-val'>{total_refs_sug} <span style='font-size:12px;font-weight:600;color:#d1fae5;'>referencias</span></div>
                </div>
            </div>
        </div>""",
        unsafe_allow_html=True,
    )

    d_top1, d_top2, d_top3 = st.columns([2.2, 1.3, 1.1])
    with d_top1:
        st.markdown(
            "<div style='font-size:18px;font-weight:800;color:#0f172a;'>Detalle del pedido</div>"
            "<div style='font-size:12px;color:#64748b;'>Revisa las cantidades sugeridas antes de exportar para tu distribuidor.</div>",
            unsafe_allow_html=True,
        )
    with d_top2:
        buscar_med = st.text_input(
            "Buscar producto",
            placeholder="🔍 Buscar producto",
            label_visibility="collapsed",
        )
    with d_top3:
        estado_filtro = st.selectbox(
            "Estado",
            options=["Todos los estados", "Crítico", "Bajo", "Estable"],
            label_visibility="collapsed",
        )

    st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)

    df_filt = df_sugeridos.copy()
    if estado_filtro != "Todos los estados":
        df_filt = df_filt[df_filt["Estado_Reposicion"] == estado_filtro]
    if buscar_med.strip() and "Producto" in df_filt.columns:
        df_filt = df_filt[df_filt["Producto"].astype(str).str.contains(buscar_med.strip(), case=False, na=False)]

    orden_est = {"Crítico": 0, "Bajo": 1, "Estable": 2}
    df_filt["_ord"] = df_filt["Estado_Reposicion"].map(orden_est).fillna(3)
    df_filt = df_filt.sort_values(["_ord", "Sugerido_Pedido"], ascending=[True, False]).drop(columns=["_ord"])

    max_proy = max(float(df_filt["Venta_Proyectada"].max()), 1.0) if ("Venta_Proyectada" in df_filt.columns and not df_filt.empty) else 1.0

    filas_ped = []
    for _, row in df_filt.iterrows():
        prod = str(row.get("Producto", "Medicamento"))
        cod = str(row.get("ID_Producto", ""))
        lote = str(row.get("Lote", ""))
        motivo_venc = " · Próximo a vencer" if str(row.get("Estado_Vencimiento", "")) == "Crítico" else ""
        sub_txt = (
            " · ".join([x for x in [f"Cód. {cod}" if cod else "", f"Lote {lote}" if lote else ""] if x])
            or "Presentación farmacia"
        ) + motivo_venc

        stock_u = int(row.get("Stock_Actual", 0) or 0)
        proy_u = int(round(float(row.get("Venta_Proyectada", 0) or 0)))
        sug_u = int(round(float(row.get("Sugerido_Pedido", 0) or 0)))
        inv_u = float(row.get("Inversión_Sugerida_COP", 0) or 0)
        est_nom = str(row.get("Estado_Reposicion", "Bajo"))

        pct_proy = min(100, max(12, round((proy_u / max_proy) * 100))) if proy_u > 0 else 8

        if est_nom == "Crítico":
            badge_html = "<span class='fp-st-crit'>Crítico</span>"
        elif est_nom == "Bajo":
            badge_html = "<span class='fp-st-bajo'>Bajo</span>"
        else:
            badge_html = "<span class='fp-st-est'>Estable</span>"

        filas_ped.append(
            f"""<div class='fp-ped-row'>
                <div class='fp-prod-cell'>
                    <div class='fp-med-box'>💊</div>
                    <div>
                        <div class='fp-prod-name'>{prod}</div>
                        <div class='fp-prod-sub'>{sub_txt}</div>
                    </div>
                </div>
                <div>
                    <span style='font-size:14px;font-weight:800;color:#0f172a;'>{stock_u:,}</span>
                    <span style='font-size:12px;color:#64748b;'> unidades</span>
                </div>
                <div>
                    <span style='font-size:14px;font-weight:800;color:#0f172a;'>{proy_u:,}</span>
                    <span style='font-size:12px;color:#64748b;'> unidades</span>
                    <span class='fp-proy-bar-bg'><span class='fp-proy-bar-fill' style='width:{pct_proy}%;'></span></span>
                </div>
                <div>
                    <span class='fp-sug-box'>{sug_u:,}</span>
                    <span style='font-size:12px;color:#64748b;margin-left:4px;'>unidades</span>
                    <div class='fp-sug-sub'>${inv_u:,.0f} COP</div>
                </div>
                <div>{badge_html}</div>
            </div>"""
        )

    cuerpo_ped = "".join(filas_ped) if filas_ped else "<div style='padding:18px;color:#64748b;font-size:13px;'>No hay productos que coincidan con el filtro seleccionado.</div>"
    total_und_mostrar = int(df_filt["Sugerido_Pedido"].sum()) if ("Sugerido_Pedido" in df_filt.columns and not df_filt.empty) else 0
    total_cop_mostrar = float(df_filt["Inversión_Sugerida_COP"].sum()) if ("Inversión_Sugerida_COP" in df_filt.columns and not df_filt.empty) else 0.0

    st.markdown(
        f"""<div class='fp-pedido-card'>
            <div class='fp-ped-head'>
                <div>PRODUCTO</div>
                <div>STOCK ACTUAL</div>
                <div>VENTA PROYECTADA DEL MES </div>
                <div>SUGERIDO DE COMPRA RECOMENDADO</div>
                <div>ESTADO</div>
            </div>
            {cuerpo_ped}
            <div class='fp-ped-foot'>
                <div>Mostrando <strong>{len(df_filt)}</strong> de <strong>{total_refs_sug}</strong> productos sugeridos</div>
                <div>
                    Inversión filtrada: <strong style='color:#0f172a;'>${total_cop_mostrar:,.0f} COP</strong>
                    &nbsp;·&nbsp; Total de unidades a pedir <span class='fp-total-pill'>{total_und_mostrar:,}</span>
                </div>
            </div>
        </div>""",
        unsafe_allow_html=True,
    )

    st.markdown(
        """<div class='fp-listo-card'>
            <div style='display:flex;align-items:center;gap:12px;'>
                <div style='width:34px;height:34px;border-radius:999px;background:#ecfdf5;color:#0d7a63;display:flex;align-items:center;justify-content:center;font-weight:800;'>✓</div>
                <div>
                    <div style='font-size:14px;font-weight:800;color:#0f172a;'>Pedido revisado y listo</div>
                    <div style='font-size:12px;color:#64748b;'>Puedes exportarlo para compartir con tu distribuidor.</div>
                </div>
            </div>
        </div>""",
        unsafe_allow_html=True,
    )

    st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
    _, col_exp = st.columns([3.2, 1.3])
    with col_exp:
        csv_pedido = df_filt.to_csv(index=False).encode("utf-8-sig")
        st.download_button(
            "⬇ Exportar Pedido en CSV  →",
            data=csv_pedido,
            file_name="sugerido_pedido_farmapredict.csv",
            mime="text/csv",
            type="primary",
            use_container_width=True,
        )