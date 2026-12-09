import streamlit as st
import sys
import subprocess
import importlib
import traceback
import hashlib
import datetime
import requests
import io
import re

# Configuración de página responsiva (debe ser siempre la primera llamada de Streamlit)
st.set_page_config(
    page_title="BASA18 - Auditoría Forense de Nóminas RD",
    page_icon="⚖️",
    layout="wide",
    initial_sidebar_state="expanded"
)

# --- ESCUDO AUTÓNOMO DE DEPENDENCIAS (NO BLOQUEANTE EN NUBE) ---
def instalar_silencioso(paquete_pip: str):
    try:
        subprocess.run(
            [sys.executable, "-m", "pip", "install", "--user", "--quiet", paquete_pip],
            check=False,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL
        )
    except Exception:
        pass

DEPENDENCIAS = [
    ("fpdf", "fpdf2"),
    ("pandas", "pandas"),
    ("openpyxl", "openpyxl"),
    ("docx", "python-docx"),
    ("pdfplumber", "pdfplumber"),
    ("bs4", "beautifulsoup4"),
    ("lxml", "lxml"),
]

for mod, pkg in DEPENDENCIAS:
    try:
        importlib.import_module(mod)
    except ImportError:
        instalar_silencioso(pkg)

import pandas as pd

try:
    from fpdf import FPDF
    FPDF_DISPONIBLE = True
except ImportError:
    FPDF_DISPONIBLE = False

try:
    import docx
    DOCX_DISPONIBLE = True
except ImportError:
    DOCX_DISPONIBLE = False

try:
    import pdfplumber
    PDFPLUMBER_DISPONIBLE = True
except ImportError:
    PDFPLUMBER_DISPONIBLE = False

# Estilos CSS limpios (fondo claro y texto negro de alto contraste)
st.markdown("""
    <style>
    .stApp { background-color: #F4F6F9; color: #000000; }
    .stAlert { border-radius: 8px; }
    .metric-card {
        background-color: #FFFFFF;
        color: #000000;
        padding: 15px;
        border-radius: 8px;
        border-left: 5px solid #1E293B;
        box-shadow: 0 1px 3px rgba(0,0,0,0.08);
    }
    </style>
""", unsafe_allow_html=True)

# --- BIBLIOTECA NORMATIVA BASE (RD) ---
BIBLIOTECA_LEGAL = {
    "BOTELLA_SIN_MARCAJE": {
        "titulo": "Posible Empleado Fantasma ('Botella') sin registro biométrico",
        "criterio": "Ley 41-08 (Art. 79), Dec. 523-09 (Art. 37), Ley 10-07 y Dec. 491-07 (Art. 49.1: Veracidad y exactitud de los hechos que respaldan el pago; NOBACI Control Previo).",
        "causa": "Deficiencia en el control previo de asistencia por la Oficina de Recursos Humanos y falta de verificación antes de expedir el libramiento de pago.",
        "responsabilidad": "Administrativa y Civil (Art. 24 Dec. 491-07), con posibles indicios penales por desfalco/estafa al Estado."
    },
    "DOBLE_ASIGNACION": {
        "titulo": "Incompatibilidad por Doble Asignación o Pluriempleo Ilícito",
        "criterio": "Constitución RD (Art. 144), Ley 41-08 (Art. 80 numeral 6), Dec. 491-07 (Art. 7.1 Principio de Probidad y Art. 7.2 Legalidad).",
        "causa": "Ausencia de cruce interinstitucional en el sistema SASP/SISC del MAP antes de validar la acción de ingreso.",
        "responsabilidad": "Administrativa (destitución inmediata) y Civil (restitución de haberes percibidos indebidamente)."
    },
    "CUENTA_COMPARTIDA": {
        "titulo": "Concentración de Pagos en Cuenta Bancaria Compartida (Smurfing)",
        "criterio": "Dec. 491-07 (Art. 47.3 Actividades de Control y Art. 49.3 Sujeción a Normas Básicas de Control Interno), NOBACI Gestión Financiera y RR.HH.",
        "causa": "Falta de segregación de funciones en el registro de novedades bancarias y ausencia de validación de titularidad de cuenta.",
        "responsabilidad": "Civil y Penal (posible colusión o fraude en la dispersión de nómina)."
    },
    "HORAS_EXTRAS_EXCESO": {
        "titulo": "Pago de Horas Extraordinarias por encima del tope legal o sin soporte",
        "criterio": "Ley 41-08 / Dec. 523-09 (Jornada y horas extras) | Código de Trabajo Ley 16-92 (Art. 203: Máximo 80 horas trimestrales) | Dec. 491-07 (Art. 49.2).",
        "causa": "Aprobación de novedades de pago sin certificación escrita del supervisor inmediato ni respaldo en el Expediente Único (Res. MAP 068-2015).",
        "responsabilidad": "Administrativa y Civil para el funcionario que autorizó el gasto."
    },
    "EVASION_TSS_ISR": {
        "titulo": "Subdeclaración de Salario Cotizable TSS o Omisión de Retención ISR",
        "criterio": "Ley 87-01 (Art. 17 Salario Cotizable TSS), Ley 11-92 Código Tributario (Art. 307 Retención Asalariados DGII), Dec. 491-07 (Art. 7.2).",
        "causa": "Configuración errónea de conceptos remunerativos en el sistema de nómina.",
        "responsabilidad": "Contingencia fiscal, recargos e intereses ante la TSS (SUIR) y DGII (IR-3)."
    }
}

COLUMNAS_REQUERIDAS = [
    "cedula", "nombre", "cargo", "salario_bruto",
    "horas_extras", "dias_marcados", "cuenta_banco",
    "instituciones", "tss_reportado", "isr_retenido"
]

# --- FUNCIONES DE TRAZABILIDAD, IA Y NORMALIZACIÓN MULTIFORMATO ---
def generar_hash_archivo(contenido_bytes: bytes) -> str:
    return hashlib.sha256(contenido_bytes).hexdigest()

def consultar_ia_gratuita(prompt_texto: str, rol_sistema: str = "Eres un Auditor Forense experto en leyes de República Dominicana.") -> str:
    """Usa Pollinations AI (100% libre, sin API Key) para análisis forense y autocuración."""
    try:
        url = "https://text.pollinations.ai/"
        payload = {
            "messages": [
                {"role": "system", "content": rol_sistema},
                {"role": "user", "content": prompt_texto}
            ],
            "model": "openai",
            "seed": 42
        }
        resp = requests.post(url, json=payload, timeout=20)
        if resp.status_code == 200 and resp.text.strip():
            return resp.text.strip()
        return "Servicio de IA libre temporalmente ocupado. Se aplicó el protocolo estándar."
    except Exception:
        return "Modo de contingencia activo. Se aplicó el dictamen normativo estándar."

def normalizar_dataframe_nomina(df_raw: pd.DataFrame) -> pd.DataFrame:
    """Estandariza columnas desde CSV, Excel, Word, PDF o Portales Web de Libre Acceso."""
    df = df_raw.copy()
    df.columns = [str(c).strip().lower() for c in df.columns]

    mapeo = {
        "cédula": "cedula", "cedula": "cedula", "id": "cedula", "documento": "cedula",
        "empleado": "nombre", "servidor": "nombre", "nombres": "nombre", "nombre": "nombre",
        "puesto": "cargo", "funcion": "cargo", "posición": "cargo", "cargo": "cargo",
        "sueldo": "salario_bruto", "salario": "salario_bruto", "ingreso": "salario_bruto", "sueldo_bruto": "salario_bruto",
        "extras": "horas_extras", "hora_extra": "horas_extras", "horas_extras": "horas_extras",
        "asistencia": "dias_marcados", "dias": "dias_marcados", "dias_marcados": "dias_marcados",
        "cuenta": "cuenta_banco", "banco": "cuenta_banco", "cuenta_banco": "cuenta_banco",
        "instituciones": "instituciones", "entidades": "instituciones",
        "tss": "tss_reportado", "isr": "isr_retenido"
    }

    nuevas_cols = {}
    for col in df.columns:
        for clave, destino in mapeo.items():
            if clave in col and destino not in nuevas_cols.values():
                nuevas_cols[col] = destino
                break
    df = df.rename(columns=nuevas_cols)

    defaults = {
        "cedula": "000-0000000-0",
        "nombre": "Sin Nombre",
        "cargo": "No Especificado",
        "salario_bruto": 0.0,
        "horas_extras": 0.0,
        "dias_marcados": 22,
        "cuenta_banco": "NO_REGISTRADA",
        "instituciones": 1,
        "tss_reportado": None,
        "isr_retenido": 0.0
    }
    for col, val in defaults.items():
        if col not in df.columns:
            df[col] = val

    for num_col in ["salario_bruto", "horas_extras", "dias_marcados", "instituciones", "isr_retenido"]:
        df[num_col] = (
            df[num_col].astype(str)
            .str.replace(r"[^\d.\-]", "", regex=True)
            .replace("", "0")
        )
        df[num_col] = pd.to_numeric(df[num_col], errors="coerce").fillna(0.0)

    df["tss_reportado"] = df["tss_reportado"].fillna(df["salario_bruto"])
    df["tss_reportado"] = (
        df["tss_reportado"].astype(str)
        .str.replace(r"[^\d.\-]", "", regex=True)
        .replace("", "0")
    )
    df["tss_reportado"] = pd.to_numeric(df["tss_reportado"], errors="coerce").fillna(df["salario_bruto"])

    return df[COLUMNAS_REQUERIDAS]

def extraer_desde_word(archivo_bytes: bytes) -> pd.DataFrame:
    if not DOCX_DISPONIBLE:
        raise RuntimeError("Falta instalar 'python-docx' en requirements.txt para leer archivos Word (.docx).")
    doc = docx.Document(io.BytesIO(archivo_bytes))
    filas_totales = []
    for tabla in doc.tables:
        for fila in tabla.rows:
            filas_totales.append([celda.text.strip() for celda in fila.cells])
    if len(filas_totales) < 2:
        raise ValueError("El documento Word no contiene una tabla de nómina estructurada.")
    df = pd.DataFrame(filas_totales[1:], columns=filas_totales[0])
    return normalizar_dataframe_nomina(df)

def extraer_desde_pdf(archivo_bytes: bytes) -> pd.DataFrame:
    if not PDFPLUMBER_DISPONIBLE:
        raise RuntimeError("Falta instalar 'pdfplumber' en requirements.txt para extraer tablas de archivos PDF.")
    filas_totales = []
    with pdfplumber.open(io.BytesIO(archivo_bytes)) as pdf:
        for pagina in pdf.pages:
            tablas = pagina.extract_tables()
            for tabla in tablas:
                for fila in tabla:
                    if any(fila):
                        filas_totales.append([str(c or "").strip() for c in fila])
    if len(filas_totales) < 2:
        raise ValueError("No se detectaron tablas estructuradas en el PDF (verifique que sea PDF digital y no imagen escaneada).")
    df = pd.DataFrame(filas_totales[1:], columns=filas_totales[0])
    return normalizar_dataframe_nomina(df)

def extraer_desde_portal_web(url: str) -> pd.DataFrame:
    headers = {"User-Agent": "BASA18-AuditoriaForense/1.0"}
    resp = requests.get(url, headers=headers, timeout=25)
    resp.raise_for_status()

    url_lower = url.lower()
    content_type = resp.headers.get("Content-Type", "").lower()

    if url_lower.endswith(".csv") or "text/csv" in content_type:
        return normalizar_dataframe_nomina(pd.read_csv(io.BytesIO(resp.content)))
    if url_lower.endswith((".xlsx", ".xls")) or "spreadsheet" in content_type or "excel" in content_type:
        return normalizar_dataframe_nomina(pd.read_excel(io.BytesIO(resp.content)))
    if url_lower.endswith(".pdf") or "application/pdf" in content_type:
        return extraer_desde_pdf(resp.content)
    if url_lower.endswith(".docx") or "wordprocessingml" in content_type:
        return extraer_desde_word(resp.content)

    tablas_html = pd.read_html(io.BytesIO(resp.content))
    if not tablas_html:
        raise ValueError("El portal web no contiene tablas HTML de nómina accesibles directamente.")
    tabla_mayor = max(tablas_html, key=len)
    return normalizar_dataframe_nomina(tabla_mayor)

def generar_datos_prueba() -> pd.DataFrame:
    data = [
        {"cedula": "001-0123456-7", "nombre": "Juan Pérez", "cargo": "Analista", "salario_bruto": 65000, "horas_extras": 15000, "dias_marcados": 22, "cuenta_banco": "100200300", "instituciones": 1, "tss_reportado": 65000, "isr_retenido": 4450},
        {"cedula": "001-9876543-2", "nombre": "María Gómez", "cargo": "Asesor", "salario_bruto": 95000, "horas_extras": 0, "dias_marcados": 0, "cuenta_banco": "100200301", "instituciones": 1, "tss_reportado": 95000, "isr_retenido": 10800},
        {"cedula": "001-5555555-5", "nombre": "Carlos Ruiz", "cargo": "Auxiliar", "salario_bruto": 35000, "horas_extras": 32000, "dias_marcados": 20, "cuenta_banco": "100200300", "instituciones": 2, "tss_reportado": 15000, "isr_retenido": 0},
    ]
    return pd.DataFrame(data)

# --- MOTOR DE AUDITORÍA FORENSE ---
def ejecutar_auditoria(df: pd.DataFrame, regimen: str) -> list:
    hallazgos = []
    cuentas_validas = df[df["cuenta_banco"] != "NO_REGISTRADA"]
    cuentas_dup = cuentas_validas[cuentas_validas.duplicated("cuenta_banco", keep=False)]["cuenta_banco"].unique()

    for idx, row in df.iterrows():
        if row.get("dias_marcados", 1) == 0 and row["salario_bruto"] > 0:
            hallazgos.append({
                "id": f"HF-{idx+1:03d}-A",
                "regla": "BOTELLA_SIN_MARCAJE",
                "empleado": f"{row['nombre']} ({row['cedula']})",
                "monto": row["salario_bruto"],
                "condicion": f"Se verificó el pago de RD$ {row['salario_bruto']:,.2f} al servidor {row['nombre']} (Cédula {row['cedula']}), quien registra 0 días de asistencia biométrica en el período auditado.",
                "riesgo": "CRÍTICO"
            })
        if regimen == "Sector Público (Ley 41-08)" and row.get("instituciones", 1) > 1:
            hallazgos.append({
                "id": f"HF-{idx+1:03d}-B",
                "regla": "DOBLE_ASIGNACION",
                "empleado": f"{row['nombre']} ({row['cedula']})",
                "monto": row["salario_bruto"],
                "condicion": f"La cédula {row['cedula']} ({row['nombre']}) figura percibiendo remuneraciones simultáneas en {int(row['instituciones'])} entidades del Estado por RD$ {row['salario_bruto']:,.2f}.",
                "riesgo": "ALTO"
            })
        if row["cuenta_banco"] in cuentas_dup:
            hallazgos.append({
                "id": f"HF-{idx+1:03d}-C",
                "regla": "CUENTA_COMPARTIDA",
                "empleado": f"{row['nombre']} ({row['cedula']})",
                "monto": row["salario_bruto"],
                "condicion": f"La cuenta bancaria No. {row['cuenta_banco']} recibe pagos de múltiples empleados distintos, incluyendo RD$ {row['salario_bruto']:,.2f} a nombre de {row['nombre']}.",
                "riesgo": "CRÍTICO"
            })
        if row.get("horas_extras", 0) > (row["salario_bruto"] * 0.30) and row["salario_bruto"] > 0:
            hallazgos.append({
                "id": f"HF-{idx+1:03d}-D",
                "regla": "HORAS_EXTRAS_EXCESO",
                "empleado": f"{row['nombre']} ({row['cedula']})",
                "monto": row["horas_extras"],
                "condicion": f"Se pagaron RD$ {row['horas_extras']:,.2f} por horas extraordinarias a {row['nombre']}, superando el 30% de su salario ordinario (RD$ {row['salario_bruto']:,.2f}) sin soporte de novedad en expediente.",
                "riesgo": "MEDIO"
            })
        if row.get("tss_reportado", row["salario_bruto"]) < row["salario_bruto"]:
            dif = row["salario_bruto"] - row["tss_reportado"]
            hallazgos.append({
                "id": f"HF-{idx+1:03d}-E",
                "regla": "EVASION_TSS_ISR",
                "empleado": f"{row['nombre']} ({row['cedula']})",
                "monto": dif,
                "condicion": f"Diferencia de RD$ {dif:,.2f} entre el salario pagado en nómina (RD$ {row['salario_bruto']:,.2f}) y el salario cotizable reportado a la TSS (RD$ {row['tss_reportado']:,.2f}).",
                "riesgo": "ALTO"
            })
    return hallazgos

def exportar_pdf(hallazgos: list, auditor: str, entidad: str, regimen: str, hash_doc: str, timestamp: str) -> bytes:
    if not FPDF_DISPONIBLE:
        lineas = [
            "INFORME DE AUDITORIA FORENSE DE NOMINA (RD)",
            f"Entidad: {entidad} | Regimen: {regimen}",
            f"Auditor: {auditor} | Fecha/Hora UTC: {timestamp}",
            f"Hash SHA-256 Evidencia: {hash_doc}",
            "=" * 70,
        ]
        for h in hallazgos:
            norma = BIBLIOTECA_LEGAL[h["regla"]]
            lineas.append(f"[{h['id']}] {norma['titulo']} (Riesgo: {h['riesgo']})")
            lineas.append(f"CONDICION: {h['condicion']}")
            lineas.append(f"CRITERIO LEGAL: {norma['criterio']}")
            lineas.append(f"CAUSA: {norma['causa']}")
            lineas.append(f"EFECTO / MONTO: RD$ {h['monto']:,.2f}")
            lineas.append(f"RESPONSABILIDAD: {norma['responsabilidad']}")
            lineas.append("-" * 70)
        return "\n".join(lineas).encode("latin-1", errors="replace")

    pdf = FPDF()
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 14)
    pdf.cell(0, 10, "INFORME DE AUDITORIA FORENSE DE NOMINA (RD)", ln=True, align="C")
    pdf.set_font("Helvetica", "", 9)
    pdf.cell(0, 6, f"Entidad: {entidad} | Regimen: {regimen}", ln=True)
    pdf.cell(0, 6, f"Auditor: {auditor} | Fecha/Hora UTC: {timestamp}", ln=True)
    pdf.multi_cell(0, 5, f"Hash SHA-256 Evidencia: {hash_doc}")
    pdf.ln(5)

    for h in hallazgos:
        norma = BIBLIOTECA_LEGAL[h["regla"]]
        pdf.set_font("Helvetica", "B", 11)
        pdf.cell(0, 8, f"[{h['id']}] {norma['titulo']} (Riesgo: {h['riesgo']})", ln=True)
        pdf.set_font("Helvetica", "", 9)
        pdf.multi_cell(0, 5, f"CONDICION: {h['condicion']}")
        pdf.multi_cell(0, 5, f"CRITERIO LEGAL: {norma['criterio']}")
        pdf.multi_cell(0, 5, f"CAUSA: {norma['causa']}")
        pdf.multi_cell(0, 5, f"EFECTO / MONTO: RD$ {h['monto']:,.2f}")
        pdf.multi_cell(0, 5, f"RESPONSABILIDAD: {norma['responsabilidad']}")
        pdf.ln(4)
    return bytes(pdf.output())

# --- INTERFAZ PRINCIPAL ---
def renderizar_aplicacion():
    st.title("⚖️ Sistema de Auditoría Forense de Nóminas (RD)")
    st.caption("Baldera Santos y Asociados, SRL (BASA) | Motor Forense Multiformato con IA Gratuita y Autocuración Activa")

    with st.sidebar:
        st.header("Parámetros de Auditoría")
        entidad = st.text_input("Entidad Auditada", value="Institución Pública / Empresa RD")
        auditor = st.text_input("Auditor Responsable", value="Lic. Pedro Baldera, CPA")
        regimen = st.selectbox("Régimen Legal", ["Sector Público (Ley 41-08)", "Sector Privado (Código de Trabajo)"])
        st.markdown("---")
        st.caption("Formatos soportados: CSV, Excel (.xlsx/.xls), Word (.docx), PDF y Portales Web Institucionales (URL).")

    st.subheader("1. Carga de Evidencia Documental")
    fuente = st.radio(
        "Seleccione el origen de la nómina a auditar:",
        [
            "Subir Archivo (CSV, Excel, Word, PDF)",
            "Portal Institucional / Enlace Web de Libre Acceso (URL)",
            "Dataset de Prueba para Simulaciones"
        ],
        horizontal=True
    )

    df = None
    hash_doc = ""

    if fuente == "Subir Archivo (CSV, Excel, Word, PDF)":
        archivo = st.file_uploader(
            "Cargar Nómina Oficial",
            type=["csv", "xlsx", "xls", "docx", "pdf"]
        )
        if archivo is not None:
            raw_bytes = archivo.getvalue()
            hash_doc = generar_hash_archivo(raw_bytes)
            nombre_arch = archivo.name.lower()

            if nombre_arch.endswith(".csv"):
                df = normalizar_dataframe_nomina(pd.read_csv(io.BytesIO(raw_bytes)))
            elif nombre_arch.endswith((".xlsx", ".xls")):
                df = normalizar_dataframe_nomina(pd.read_excel(io.BytesIO(raw_bytes)))
            elif nombre_arch.endswith(".docx"):
                df = extraer_desde_word(raw_bytes)
            elif nombre_arch.endswith(".pdf"):
                df = extraer_desde_pdf(raw_bytes)

    elif fuente == "Portal Institucional / Enlace Web de Libre Acceso (URL)":
        url_portal = st.text_input(
            "Pegue el enlace directo al archivo o tabla pública de nómina (ej. Portal de Transparencia / Datos Abiertos RD):",
            placeholder="https://datos.gob.do/... o enlace directo .csv / .xlsx / .pdf / .docx / tabla web"
        )
        if url_portal:
            with st.spinner("Extrayendo datos del portal institucional y sellando evidencia SHA-256..."):
                df = extraer_desde_portal_web(url_portal.strip())
                hash_doc = generar_hash_archivo(
                    (url_portal.strip() + df.to_csv(index=False)).encode("utf-8")
                )

    if df is None:
        if fuente != "Dataset de Prueba para Simulaciones":
            st.info("Mostrando dataset forense de demostración hasta que cargue un archivo o enlace institucional.")
        df = generar_datos_prueba()
        hash_doc = generar_hash_archivo(df.to_csv(index=False).encode("utf-8"))

    st.caption(f"Hash SHA-256 de Cadena de Custodia: `{hash_doc}`")
    st.dataframe(df, use_container_width=True)

    if st.button("Ejecutar Auditoría Forense", type="primary"):
        hallazgos = ejecutar_auditoria(df, regimen)
        timestamp = datetime.datetime.utcnow().strftime("%Y-%m-%d %H:%M:%S UTC")

        col1, col2, col3 = st.columns(3)
        col1.metric("Registros Analizados", len(df))
        col2.metric("Hallazgos Detectados", len(hallazgos))
        col3.metric("Monto Total Observado", f"RD$ {sum(h['monto'] for h in hallazgos):,.2f}")

        if not hallazgos:
            st.success("No se detectaron irregularidades según las reglas forenses configuradas.")
        else:
            for h in hallazgos:
                norma = BIBLIOTECA_LEGAL[h["regla"]]
                with st.expander(f"[{h['id']}] {norma['titulo']} — Riesgo: {h['riesgo']}", expanded=True):
                    st.write(f"**Empleado:** {h['empleado']}")
                    st.write(f"**Condición:** {h['condicion']}")
                    st.write(f"**Criterio Legal:** {norma['criterio']}")
                    st.write(f"**Causa:** {norma['causa']}")
                    st.write(f"**Responsabilidad:** {norma['responsabilidad']}")

            pdf_bytes = exportar_pdf(hallazgos, auditor, entidad, regimen, hash_doc, timestamp)
            nombre_salida = "Informe_Auditoria_Forense_Nomina_RD.pdf" if FPDF_DISPONIBLE else "Informe_Auditoria_Forense_Nomina_RD.txt"
            mime_salida = "application/pdf" if FPDF_DISPONIBLE else "text/plain"
            st.download_button(
                label="Descargar Informe Forense",
                data=pdf_bytes,
                file_name=nombre_salida,
                mime=mime_salida
            )

# --- PUNTO DE ENTRADA CON AUTOCURACIÓN EN TIEMPO REAL ---
if __name__ == "__main__":
    try:
        renderizar_aplicacion()
    except Exception:
        traza = traceback.format_exc()
        st.error("Incidencia detectada en tiempo de ejecución. Activando Agente IA de Autocuración...")
        diagnostico = consultar_ia_gratuita(
            f"Analiza este error en Python/Streamlit y entrega causa raíz y solución exacta:\n{traza}",
            rol_sistema="Eres un Ingeniero SRE experto en Python y Streamlit."
        )
        st.write("**Diagnóstico y Solución Autónoma (IA):**")
        st.info(diagnostico)
        if st.button("Limpiar Caché y Reiniciar Sistema"):
            st.cache_data.clear()
            st.rerun()
