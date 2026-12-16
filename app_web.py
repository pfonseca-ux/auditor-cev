import io
import os
import re
import zipfile
import rarfile
import openpyxl
import pandas as pd
from pypdf import PdfReader
import streamlit as st

# ==========================================
# 1. CONFIGURACIÓN DE PÁGINA (PRIMERA LÍNEA)
# ==========================================
if os.path.exists("sobresalir.svg"):
    icono_app = "sobresalir.svg"
elif os.path.exists("sobresalir.png"):
    icono_app = "sobresalir.png"
else:
    icono_app = "🏠"

st.set_page_config(
    page_title="Auditor de Planillas CEV",
    page_icon=icono_app,
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ==========================================
# 2. ESTILOS VISUALES Y CONTROL DE TEXTOS
# ==========================================
st.markdown(
    """
<style>
    @import url('https://fonts.googleapis.com/css2?family=Montserrat:wght@400;500;600;700;800&display=swap');

    html, body, .stMarkdown, p, label, h1, h2, h3, h4 {
        font-family: 'Montserrat', sans-serif !important;
    }

    /* Ocultar barra superior y menú de Streamlit */
    header[data-testid="stHeader"] {
        display: none !important;
    }

    /* Ocultar indicador de ejecución ("Stop") */
    [data-testid="stStatusWidget"] {
        display: none !important;
    }

    /* Ocultar pie de página e insignias flotantes */
    footer,
    [class*="viewerBadge"],
    [data-testid="stManageAppButton"],
    #manage-app-button,
    button[id*="manage-app"] {
        display: none !important;
        visibility: hidden !important;
    }

    /* Encabezados */
    h1 {
        color: #0b3c61 !important;
        font-weight: 800 !important;
        letter-spacing: -0.5px;
        font-size: 2.1rem !important;
        margin: 0 !important;
        padding-top: 5px !important;
    }

    h3 {
        color: #1e3a8a !important;
        font-weight: 600 !important;
        font-size: 1.25rem !important;
        margin-top: 0.5rem !important;
    }

    /* Caja contenedora del Uploader */
    [data-testid="stFileUploaderDropzone"] {
        background-color: #ffffff !important;
        border: 2px dashed #00529B !important;
        border-radius: 12px !important;
        padding: 18px 24px !important;
        box-shadow: 0 4px 12px rgba(0, 82, 155, 0.05);
    }

    /* Botón 'Subir' */
    [data-testid="stFileUploaderDropzone"] button {
        font-size: 0 !important;
        position: relative !important;
        padding: 8px 24px !important;
        border-radius: 8px !important;
    }
    [data-testid="stFileUploaderDropzone"] button * {
        display: none !important;
    }
    [data-testid="stFileUploaderDropzone"] button::after {
        content: 'Subir' !important;
        font-size: 14px !important;
        font-weight: 600 !important;
        font-family: 'Montserrat', sans-serif !important;
        color: #1e293b !important;
        display: inline-block !important;
        visibility: visible !important;
    }

    /* Reemplazo de texto al lado del botón por 'Tamaño máx. de archivo 2GB, .zip - .rar' */
    [data-testid="stFileUploaderDropzone"] button + span,
    [data-testid="stFileUploaderDropzoneInstructions"] > span {
        font-size: 0 !important;
        line-height: 0 !important;
        color: transparent !important;
        visibility: hidden !important;
    }
    [data-testid="stFileUploaderDropzone"] button + span::after,
    [data-testid="stFileUploaderDropzoneInstructions"] > span::after {
        content: "Tamaño máx. de archivo 2GB, .zip - .rar" !important;
        font-size: 14px !important;
        font-weight: 500 !important;
        font-family: 'Montserrat', sans-serif !important;
        color: #64748b !important;
        visibility: visible !important;
        display: inline-block !important;
        margin-left: 12px !important;
        vertical-align: middle !important;
    }

    /* Limpieza cuando el archivo ya está subido */
    [data-testid="stFileUploaderDropzone"]:has([data-testid="stFileUploaderFile"]) [data-testid="stFileUploaderDropzoneInstructions"],
    [data-testid="stFileUploaderDropzone"]:has([data-testid="stFileUploaderFile"]) button:not([data-testid="stFileUploaderFile"] button) {
        display: none !important;
    }

    /* Pastilla del archivo cargado */
    [data-testid="stFileUploaderFile"] small {
        font-size: 12px !important;
        visibility: visible !important;
        color: #64748b !important;
    }
    [data-testid="stFileUploaderFile"] small::after {
        content: "" !important;
        display: none !important;
    }

    [data-testid="stFileUploaderFile"] button {
        font-size: initial !important;
        padding: 4px 8px !important;
        background: transparent !important;
        border: none !important;
    }
    [data-testid="stFileUploaderFile"] button * {
        display: inline-block !important;
    }
    [data-testid="stFileUploaderFile"] button::after {
        content: "" !important;
        display: none !important;
    }

    /* Botón Auditar */
    .stButton > button {
        background: linear-gradient(135deg, #00529B 0%, #003366 100%) !important;
        color: #ffffff !important;
        font-weight: 600 !important;
        border-radius: 8px !important;
        border: none !important;
        padding: 10px 24px !important;
        box-shadow: 0 4px 10px rgba(0, 51, 102, 0.25) !important;
        transition: transform 0.2s ease, box-shadow 0.2s ease !important;
    }
    .stButton > button:hover {
        transform: translateY(-2px);
        box-shadow: 0 6px 14px rgba(0, 51, 102, 0.35) !important;
    }

    /* Tarjetas de métricas */
    [data-testid="stMetric"] {
        background-color: #ffffff;
        border-radius: 10px;
        padding: 16px 20px;
        border: 1px solid #e2e8f0;
        box-shadow: 0 2px 8px rgba(0, 0, 0, 0.04);
    }
</style>
""",
    unsafe_allow_html=True,
)

# ==========================================
# 3. FUNCIONES DE PROCESAMIENTO Y AUDITORÍA
# ==========================================
def normalizar_rol(rol_crudo):
    """Extrae y estandariza el formato MANZANA-PREDIO."""
    if not rol_crudo:
        return None
    texto = str(rol_crudo).strip()

    match = re.search(r"\b(\d{1,6})\s*[-–]\s*(\d{1,5})\b", texto)
    if match:
        return f"{int(match.group(1))}-{int(match.group(2))}"

    limpio = re.sub(r"[^\d\-–]", "", texto).replace("–", "-")
    partes = limpio.split("-")
    if len(partes) == 2 and partes[0].isdigit() and partes[1].isdigit():
        return f"{int(partes[0])
