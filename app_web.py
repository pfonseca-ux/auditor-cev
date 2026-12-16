import io
import os
import re
import tempfile
import unicodedata
import zipfile
from collections import Counter
from unrar.cffi import rarfile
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

    header[data-testid="stHeader"] {
        display: none !important;
    }

    [data-testid="stStatusWidget"] {
        display: none !important;
    }

    footer,
    [class*="viewerBadge"],
    [data-testid="stManageAppButton"],
    #manage-app-button,
    button[id*="manage-app"] {
        display: none !important;
        visibility: hidden !important;
    }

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

    [data-testid="stFileUploaderDropzone"] {
        background-color: #ffffff !important;
        border: 2px dashed #00529B !important;
        border-radius: 12px !important;
        padding: 18px 24px !important;
        box-shadow: 0 4px 12px rgba(0, 82, 155, 0.05);
    }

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

    [data-testid="stFileUploaderDropzone"]:has([data-testid="stFileUploaderFile"]) [data-testid="stFileUploaderDropzoneInstructions"],
    [data-testid="stFileUploaderDropzone"]:has([data-testid="stFileUploaderFile"]) button:not([data-testid="stFileUploaderFile"] button) {
        display: none !important;
    }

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
# 3. FUNCIONES DE UTILIDAD Y AUDITORÍA
# ==========================================
def normalizar_texto(texto):
    if not texto:
        return ""
    nfd = unicodedata.normalize("NFD", str(texto).strip())
    sin_tildes = "".join(c for c in nfd if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", sin_tildes).strip().lower()


def extraer_numero_vivienda(texto):
    if not texto:
        return None
    m_esp = re.search(r"(?:casa|depto|departamento|vivienda|lote|unidad)\s*[-_#°º]?\s*(\d{1,4})\b", normalizar_texto(texto))
    if m_esp:
        return str(int(m_esp.group(1)))
    nums = re.findall(r"\b(\d{1,4})\b", str(texto))
    if len(nums) > 1 and nums[0] in ("01", "1", "02", "2"):
        return str(int(nums[1]))
    return str(int(nums[0])) if nums else None


def normalizar_rol(rol_crudo):
    if not rol_crudo:
        return None
    texto = str(rol_crudo).strip()
    match = re.search(r"\b(\d{1,6})\s*[-–]\s*(\d{1,5})\b", texto)
    if match:
        manzana = int(match.group(1))
        predio = int(match.group(2))
        return f"{manzana}-{predio}"

    limpio = re.sub(r"[^\d\-–]", "", texto).replace("–", "-")
    partes = limpio.split("-")
    if len(partes) == 2 and partes[0].isdigit() and partes[1].isdigit():
        manzana = int(partes[0])
        predio = int(partes[1])
        return f"{manzana}-{predio}"
    return None


def extraer_roles_sii(pdf_bytes):
    roles_encontrados = set()
    try:
        lector = PdfReader(io.BytesIO(pdf_bytes))
        texto_completo = ""
        for pagina in lector.pages:
            texto_pagina = pagina.extract_text()
            if texto_pagina:
                texto_completo += " " + texto_pagina

        coincidencias = re.findall(r"\b\d{1,6}\s*[-–]\s*\d{1,5}\b", texto_completo)
        for c in coincidencias:
            rol_norm = normalizar_rol(c)
            if rol_norm:
                roles_encontrados.add(rol_norm)
    except Exception as e:
        st.warning(f"Aviso al leer PDF del SII: {e}")
    return roles_encontrados


def buscar_valores_fila(fila, idx_inicio, max_saltos=8, palabras_prohibidas=None):
    """Recoge los valores no vacíos a la derecha de la etiqueta (útil para Tipo de Calificación que tiene 2 celdas)."""
    if palabras_prohibidas is None:
        palabras_prohibidas = []
    encontrados = []
    for j in range(idx_inicio + 1, min(idx_inicio + max_saltos + 1, len(fila))):
        val = fila[j]
        if val is not None:
            s_val = str(val).strip()
            if s_val and s_val.lower() != "none":
                s_norm = normalizar_texto(s_val)
                if not any(p in s_norm for p in palabras_prohibidas):
                    if s_val not in encontrados:
                        encontrados.append(s_val)
    return encontrados


def auditar_planilla_excel(excel_bytes, ruta_archivo):
    nombre_base = os.path.basename(ruta_archivo)
    num_archivo = extraer_numero_vivienda(nombre_base)

    datos = {
        "archivo": ruta_archivo,
        "nombre_base": nombre_base,
        "tipo_calificacion": "No detectado",
        "region": "No detectada",
        "comuna": "No detectada",
        "identificacion": "No detectada",
        "rol": None,
        "evaluador": "No detectado",
        "rol_evaluador": "No detectado",
        "rut_evaluador": "No detectado",
        "solicitado_por": "No detectado",
        "rut_mandante": "No detectado",
        "errores": [],
    }

    try:
        wb = openpyxl.load_workbook(io.BytesIO(excel_bytes), data_only=True, read_only=True)

        hojas_ordenadas = []
        for nombre in wb.sheetnames:
            nombre_u = nombre.upper()
            if any(k in nombre_u for k in ["CEV", "PBTD", "GENERAL", "PROYECTO", "FICHA", "DATOS"]):
                hojas_ordenadas.insert(0, wb[nombre])
            else:
                hojas_ordenadas.append(wb[nombre])

        for hoja in hojas_ordenadas:
            for fila in hoja.iter_rows(max_row=60, values_only=True):
                for i, celda in enumerate(fila):
                    if celda is None:
                        continue
                    texto_raw = str(celda).strip()
                    texto_norm = normalizar_texto(texto_raw)

                    # 1. Tipo de Calificación (puede traer 2 celdas: ej. "Calificación" y "Vivienda nueva")
                    if datos["tipo_calificacion"] == "No detectado" and texto_norm.startswith("tipo de calificacion"):
                        vals = buscar_valores_fila(fila, i, max_saltos=8, palabras_prohibidas=["tipo de calificacion"])
                        if vals:
                            datos["tipo_calificacion"] = " - ".join(vals[:2])

                    # 2. Región
                    elif datos["region"] == "No detectada" and texto_norm == "region":
                        vals = buscar_valores_fila(fila, i, max_saltos=6, palabras_prohibidas=["region", "comuna", "zona"])
                        if vals:
                            datos["region"] = vals[0]

                    # 3. Comuna
                    elif datos["comuna"] == "No detectada" and texto_norm == "comuna":
                        vals = buscar_valores_fila(fila, i, max_saltos=6, palabras_prohibidas=["comuna", "region", "zona"])
                        if vals:
                            datos["comuna"] = vals[0]

                    # 4. Identificación de la vivienda
                    elif datos["identificacion"] == "No detectada" and "identificacion de la" in texto_norm:
                        vals = buscar_valores_fila(fila, i, max_saltos=8, palabras_prohibidas=["identificacion"])
                        if vals:
                            datos["identificacion"] = vals[0]

                    # 5. Rol vivienda (evitando confundir con "Rol registro de Evaluadores")
                    elif not datos["rol"] and (
                        texto_norm in ("rol vivienda", "rol", "rol sii", "rol de avaluo")
                        or (texto_norm.startswith("rol") and "evaluador" not in texto_norm and "registro" not in texto_norm)
                    ):
                        vals = buscar_valores_fila(fila, i, max_saltos=6)
                        if vals:
                            posible_rol = normalizar_rol(vals[0])
                            if posible_rol:
                                datos["rol"] = posible_rol

                    # 6. Evaluador energético
                    elif datos["evaluador"] == "No detectado" and "evaluador energetico" in texto_norm:
                        vals = buscar_valores_fila(fila, i, max_saltos=6, palabras_prohibidas=["evaluador"])
                        if vals:
                            datos["evaluador"] = vals[0]

                    # 7. Rol registro de Evaluadores
                    elif datos["rol_evaluador"] == "No detectado" and "rol registro de evaluador" in texto_norm:
                        vals = buscar_valores_fila(fila, i, max_saltos=6, palabras_prohibidas=["rol registro"])
                        if vals:
                            datos["rol_evaluador"] = vals[0]

                    # 8. RUT Evaluador
                    elif datos["rut_evaluador"] == "No detectado" and "rut evaluador" in texto_norm:
                        vals = buscar_valores_fila(fila, i, max_saltos=6, palabras_prohibidas=["rut evaluador"])
                        if vals:
                            datos["rut_evaluador"] = vals[0]

                    # 9. Solicitado por
                    elif datos["solicitado_por"] == "No detectado" and texto_norm.startswith("solicitado por"):
                        vals = buscar_valores_fila(fila, i, max_saltos=6, palabras_prohibidas=["solicitado por"])
                        if vals:
                            datos["solicitado_por"] = vals[0]

                    # 10. RUT Mandante
                    elif datos["rut_mandante"] == "No detectado" and "rut mandante" in texto_norm:
                        vals = buscar_valores_fila(fila, i, max_saltos=6, palabras_prohibidas=["rut mandante"])
                        if vals:
                            datos["rut_mandante"] = vals[0]

        wb.close()

        # Validaciones de campos obligatorios por planilla
        if datos["tipo_calificacion"] == "No detectado":
            datos["errores"].append("Falta 'Tipo de Calificación'.")
        if datos["region"] == "No detectada":
            datos["errores"].append("Falta 'Región'.")
        if datos["comuna"] == "No detectada":
            datos["errores"].append("Falta 'Comuna'.")

        if datos["identificacion"] == "No detectada":
            datos["errores"].append("Falta 'Identificación de la vivienda'.")
        elif num_archivo:
            num_interior = extraer_numero_vivienda(datos["identificacion"])
            if num_interior and num_interior != num_archivo:
                datos["errores"].append(
                    f"Desfase vivienda: archivo dice '{num_archivo}' pero interior dice '{datos['identificacion']}'."
                )

        if not datos["rol"]:
            datos["errores"].append("Falta 'Rol vivienda'.")

        if datos["evaluador"] == "No detectado":
            datos["errores"].append("Falta 'Evaluador energético'.")
        if datos["rol_evaluador"] == "No detectado":
            datos["errores"].append("Falta 'Rol registro de Evaluadores'.")
        if datos["rut_evaluador"] == "No detectado":
            datos["errores"].append("Falta 'RUT Evaluador'.")

        if datos["solicitado_por"] == "No detectado":
            datos["errores"].append("Falta 'Solicitado por'.")
        if datos["rut_mandante"] == "No detectado":
            datos["errores"].append("Falta 'RUT Mandante'.")

    except Exception as e:
        datos["errores"].append(f"Archivo ilegible o dañado ({str(e)}).")

    return datos


def generar_excel_reporte(df_resultados):
    salida = io.BytesIO()
    with pd.ExcelWriter(salida, engine="openpyxl") as writer:
        df_resultados.to_excel(writer, index=False, sheet_name="Auditoria_CEV")
        hoja = writer.sheets["Auditoria_CEV"]

        for col in hoja.columns:
            longitud_maxima = max(len(str(celda.value or "")) for celda in col)
            nombre_columna = col[0].column_letter
            hoja.column_dimensions[nombre_columna].width = min(max(longitud_maxima + 4, 15), 55)

    return salida.getvalue()


# ==========================================
# 4. INTERFAZ DE USUARIO
# ==========================================
if os.path.exists("sobresalir.svg"):
    col_logo, col_titulo = st.columns([0.06, 0.94])
    with col_logo:
        st.image("sobresalir.svg", width=55)
    with col_titulo:
        st.title("Auditor de Planillas - Plataforma Evaluadores CEV")
elif os.path.exists("sobresalir.png"):
    col_logo, col_titulo = st.columns([0.06, 0.94])
    with col_logo:
        st.image("sobresalir.png", width=55)
    with col_titulo:
        st.title("Auditor de Planillas - Plataforma Evaluadores CEV")
else:
    st.title("🏠 Auditor de Planillas - Plataforma Evaluadores CEV")

st.markdown("### Control previo para carga masiva en el Sistema de Calificación Energética de Viviendas")
st.markdown(
    "Auditoría de parámetros fijos del proyecto: Tipo de Calificación, Región/Comuna, "
    "Identificación, ROL Vivienda (vs. SII), datos del Evaluador y datos del Mandante."
)

archivo_comprimido = st.file_uploader(
    "📁 Sube aquí el paquete del proyecto (.ZIP o .RAR) con las planillas oficiales y el Certificado SII",
    type=["zip", "rar"],
    help="El archivo comprimido puede contener carpetas, subcarpetas, archivos .xlsx, .xlsm y el PDF del SII.",
)

if archivo_comprimido is not None:
    if st.button("🚀 Auditar Lote de Planillas CEV"):
        with st.spinner("Procesando paquete comprimido y auditando parámetros..."):
            roles_sii = set()
            planillas_datos = []
            archivos_excel = []
            archivo_pdf_sii = None

            es_rar = archivo_comprimido.name.lower().endswith(".rar")
            sufijo = ".rar" if es_rar else ".zip"

            try:
                with tempfile.TemporaryDirectory() as carpeta_temp:
                    ruta_paquete = os.path.join(carpeta_temp, f"paquete{sufijo}")
                    with open(ruta_paquete, "wb") as f:
                        f.write(archivo_comprimido.getvalue())

                    if es_rar:
                        rf = rarfile.RarFile(ruta_paquete)
                        for info in rf.infolist():
                            nombre_interno = info.filename
                            if nombre_interno.endswith("/") or nombre_interno.endswith("\\"):
                                continue
                            if "__MACOSX" in nombre_interno or "/.~" in nombre_interno or os.path.basename(nombre_interno).startswith("~"):
                                continue

                            nombre_lower = nombre_interno.lower()
                            if "reporte_auditoria" in nombre_lower:
                                continue

                            if nombre_lower.endswith(".pdf") and any(
                                palabra in nombre_lower for palabra in ["sii", "rol", "certificado"]
                            ):
                                archivo_pdf_sii = rf.read(nombre_interno)
                            elif nombre_lower.endswith((".xlsx", ".xlsm")):
                                archivos_excel.append((nombre_interno, rf.read(nombre_interno)))
                    else:
                        with zipfile.ZipFile(ruta_paquete, "r") as zf:
                            for info in zf.infolist():
                                if info.is_dir() or info.filename.endswith("/"):
                                    continue
                                nombre_interno = info.filename
                                if "__MACOSX" in nombre_interno or "/.~" in nombre_interno or os.path.basename(nombre_interno).startswith("~"):
                                    continue

                                nombre_lower = nombre_interno.lower()
                                if "reporte_auditoria" in nombre_lower:
                                    continue

                                if nombre_lower.endswith(".pdf") and any(
                                    palabra in nombre_lower for palabra in ["sii", "rol", "certificado"]
                                ):
                                    archivo_pdf_sii = zf.read(nombre_interno)
                                elif nombre_lower.endswith((".xlsx", ".xlsm")):
                                    archivos_excel.append((nombre_interno, zf.read(nombre_interno)))
            except Exception as e:
                st.error(f"No se pudo descomprimir el archivo: {e}")

            if archivo_pdf_sii:
                roles_sii = extraer_roles_sii(archivo_pdf_sii)

            for nombre_archivo, contenido_bytes in archivos_excel:
                datos = auditar_planilla_excel(contenido_bytes, nombre_archivo)
                planillas_datos.append(datos)

        if not planillas_datos:
            st.error("No se encontraron planillas Excel (.xlsx / .xlsm) válidas dentro del paquete subido.")
        else:
            # =========================================================
            # AUDITORÍA DE CONSISTENCIA DEL PROYECTO (PARÁMETROS FIJOS)
            # =========================================================
            def valor_predominante(campo, ignorar):
                vals = [p[campo] for p in planillas_datos if p[campo] and p[campo] != ignorar]
                return Counter(vals).most_common(1)[0][0] if vals else None

            conteo_roles = Counter(p["rol"] for p in planillas_datos if p["rol"])
            conteo_ident = Counter(normalizar_texto(p["identificacion"]) for p in planillas_datos if p["identificacion"] != "No detectada")

            tipo_calif_base = valor_predominante("tipo_calificacion", "No detectado")
            region_base = valor_predominante("region", "No detectada")
            comuna_base = valor_predominante("comuna", "No detectada")
            evaluador_base = valor_predominante("evaluador", "No detectado")
            rol_eval_base = valor_predominante("rol_evaluador", "No detectado")
            rut_eval_base = valor_predominante("rut_evaluador", "No detectado")
            mandante_base = valor_predominante("solicitado_por", "No detectado")
            rut_mandante_base = valor_predominante("rut_mandante", "No detectado")

            filas_resumen = []
            total_aprobadas = 0
            total_observadas = 0

            for p in planillas_datos:
                errores = list(p["errores"])

                # 1. ROL Vivienda (duplicados y cruce SII)
                if p["rol"]:
                    if conteo_roles[p["rol"]] > 1:
                        errores.append(f"ROL duplicado en lote ({conteo_roles[p['rol']]} planillas con ROL {p['rol']}).")
                    if roles_sii and p["rol"] not in roles_sii:
                        errores.append(f"ROL {p['rol']} no figura en el Certificado SII.")

                # 2. Identificación duplicada
                ident_norm = normalizar_texto(p["identificacion"])
                if p["identificacion"] != "No detectada" and conteo_ident[ident_norm] > 1:
                    errores.append(f"Identificación '{p['identificacion']}' repetida en {conteo_ident[ident_norm]} planillas.")

                # 3. Consistencia de parámetros fijos del proyecto
                chequeos_fijos = [
                    ("tipo_calificacion", tipo_calif_base, "No detectado", "Tipo de Calificación"),
                    ("region", region_base, "No detectada", "Región"),
                    ("comuna", comuna_base, "No detectada", "Comuna"),
                    ("evaluador", evaluador_base, "No detectado", "Evaluador energético"),
                    ("rol_evaluador", rol_eval_base, "No detectado", "Rol registro Evaluadores"),
                    ("rut_evaluador", rut_eval_base, "No detectado", "RUT Evaluador"),
                    ("solicitado_por", mandante_base, "No detectado", "Solicitado por"),
                    ("rut_mandante", rut_mandante_base, "No detectado", "RUT Mandante"),
                ]

                for clave, val_proyecto, val_vacio, etiqueta in chequeos_fijos:
                    if val_proyecto and p[clave] != val_vacio:
                        if normalizar_texto(p[clave]) != normalizar_texto(val_proyecto):
                            errores.append(f"{etiqueta} ('{p[clave]}') difiere del lote ('{val_proyecto}').")

                estado = "❌ Observado" if errores else "✅ Listo para CEV"
                if errores:
                    total_observadas += 1
                else:
                    total_aprobadas += 1

                filas_resumen.append(
                    {
                        "Archivo": p["nombre_base"],
                        "Identificación": p["identificacion"],
                        "ROL Vivienda": p["rol"] if p["rol"] else "No detectado",
                        "Tipo Calificación": p["tipo_calificacion"],
                        "Región / Comuna": f"{p['region']} / {p['comuna']}",
                        "Evaluador": f"{p['evaluador']} (Rol: {p['rol_evaluador']} | RUT: {p['rut_evaluador']})",
                        "Mandante": f"{p['solicitado_por']} (RUT: {p['rut_mandante']})",
                        "Estado": estado,
                        "Detalle Observaciones": " | ".join(errores) if errores else "Sin inconsistencias detectadas",
                    }
                )

            df_resultados = pd.DataFrame(filas_resumen)

            st.write("")
            col1, col2, col3, col4 = st.columns(4)
            col1.metric("Total Planillas", len(planillas_datos))
            col2.metric("Listas para CEV", total_aprobadas)
            col3.metric("Con Observaciones", total_observadas)
            col4.metric("Roles en Certificado SII", len(roles_sii) if roles_sii else "Sin PDF SII")

            st.write("")
            excel_descargable = generar_excel_reporte(df_resultados)
            st.download_button(
                label="📥 Descargar Reporte de Auditoría (.xlsx)",
                data=excel_descargable,
                file_name="Reporte_Auditoria_CEV.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

            st.write("")
            st.dataframe(df_resultados, use_container_width=True)
