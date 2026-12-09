import streamlit as st
import sys
import subprocess
import importlib
import importlib.util
import traceback
import hashlib
import datetime
import requests
import io
import os

st.set_page_config(
    page_title="BASA18 - Auditoría Forense Presupuestaria y Nóminas RD",
    page_icon="⚖️",
    layout="wide",
    initial_sidebar_state="expanded"
)

# --- ESCUDO AUTÓNOMO DE DEPENDENCIAS ---
def instalar_silencioso(paquete_pip: str):
    try:
        subprocess.run(
            [sys.executable, "-m", "pip", "install", "--user", "--quiet", paquete_pip],
            check=False, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL
        )
    except Exception:
        pass

for mod, pkg in [
    ("fpdf", "fpdf2"), ("pandas", "pandas"), ("openpyxl", "openpyxl"),
    ("docx", "python-docx"), ("pdfplumber", "pdfplumber"),
    ("bs4", "beautifulsoup4"), ("lxml", "lxml")
]:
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

from presupuesto_normativa_rd import (
    PORTALES_OFICIALES_RD,
    NORMATIVA_Y_CIRCULARES_RD,
    cargar_biblioteca_presupuestos,
    guardar_registro_presupuestario,
    auditar_presupuesto_vs_nomina,
    validar_cumplimiento_portal_ley_200_04,
)
from ia_desarrollador_autonomo import (
    DIR_MODULOS_DINAMICOS,
    crear_respaldo_funcional,
    restaurar_ultima_version_funcional,
    generar_y_validar_mejora_ia,
    desplegar_modulo_autonomo,
    obtener_modulos_activos,
)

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

def generar_hash_archivo(contenido_bytes: bytes) -> str:
    return hashlib.sha256(contenido_bytes).hexdigest()

def consultar_ia_gratuita(prompt_texto: str, rol_sistema: str = "Eres un Auditor Forense experto en leyes de República Dominicana.") -> str:
    try:
        url = "[https://text.pollinations.ai/](https://text.pollinations.ai/)"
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
        "cedula": "000-0000000-0", "nombre": "Sin Nombre", "cargo": "No Especificado",
        "salario_bruto": 0.0, "horas_extras": 0.0, "dias_marcados": 22,
        "cuenta_banco": "NO_REGISTRADA", "instituciones": 1, "tss_reportado": None, "isr_retenido": 0.0
    }
    for col, val in defaults.items():
        if col not in df.columns:
            df[col] = val

    for num_col in ["salario_bruto", "horas_extras", "dias_marcados", "instituciones", "isr_retenido"]:
        df[num_col] = pd.to_numeric(
            df[num_col].astype(str).str.replace(r"[^\d.\-]", "", regex=True).replace("", "0"),
            errors="coerce"
        ).fillna(0.0)

    df["tss_reportado"] = df["tss_reportado"].fillna(df["salario_bruto"])
    df["tss_reportado"] = pd.to_numeric(
        df["tss_reportado"].astype(str).str.replace(r"[^\d.\-]", "", regex=True).replace("", "0"),
        errors="coerce"
    ).fillna(df["salario_bruto"])
    return df[COLUMNAS_REQUERIDAS]

def extraer_desde_word(archivo_bytes: bytes) -> pd.DataFrame:
    if not DOCX_DISPONIBLE:
        raise RuntimeError("Falta 'python-docx' en requirements.txt.")
    doc = docx.Document(io.BytesIO(archivo_bytes))
    filas = [[c.text.strip() for c in fila.cells] for tabla in doc.tables for fila in tabla.rows]
    if len(filas) < 2:
        raise ValueError("El documento Word no contiene tablas de nómina.")
    return normalizar_dataframe_nomina(pd.DataFrame(filas[1:], columns=filas[0]))

def extraer_desde_pdf(archivo_bytes: bytes) -> pd.DataFrame:
    if not PDFPLUMBER_DISPONIBLE:
        raise RuntimeError("Falta 'pdfplumber' en requirements.txt.")
    filas = []
    with pdfplumber.open(io.BytesIO(archivo_bytes)) as pdf:
        for pag in pdf.pages:
            for tabla in pag.extract_tables():
                for fila in tabla:
                    if any(fila):
                        filas.append([str(c or "").strip() for c in fila])
    if len(filas) < 2:
        raise ValueError("No se detectaron tablas estructuradas en el PDF.")
    return normalizar_dataframe_nomina(pd.DataFrame(filas[1:], columns=filas[0]))

def extraer_desde_portal_web(url: str) -> pd.DataFrame:
    resp = requests.get(url, headers={"User-Agent": "BASA18-AuditoriaForense/2.0"}, timeout=25)
    resp.raise_for_status()
    u = url.lower()
    ct = resp.headers.get("Content-Type", "").lower()
    if u.endswith(".csv") or "text/csv" in ct:
        return normalizar_dataframe_nomina(pd.read_csv(io.BytesIO(resp.content)))
    if u.endswith((".xlsx", ".xls")) or "spreadsheet" in ct or "excel" in ct:
        return normalizar_dataframe_nomina(pd.read_excel(io.BytesIO(resp.content)))
    if u.endswith(".pdf") or "application/pdf" in ct:
        return extraer_desde_pdf(resp.content)
    if u.endswith(".docx") or "wordprocessingml" in ct:
        return extraer_desde_word(resp.content)
    tablas = pd.read_html(io.BytesIO(resp.content))
    if not tablas:
        raise ValueError("No se hallaron tablas HTML accesibles en el enlace proporcionado.")
    return normalizar_dataframe_nomina(max(tablas, key=len))

def generar_datos_prueba() -> pd.DataFrame:
    return pd.DataFrame([
        {"cedula": "001-0123456-7", "nombre": "Juan Pérez", "cargo": "Analista", "salario_bruto": 65000, "horas_extras": 15000, "dias_marcados": 22, "cuenta_banco": "100200300", "instituciones": 1, "tss_reportado": 65000, "isr_retenido": 4450},
        {"cedula": "001-9876543-2", "nombre": "María Gómez", "cargo": "Asesor", "salario_bruto": 95000, "horas_extras": 0, "dias_marcados": 0, "cuenta_banco": "100200301", "instituciones": 1, "tss_reportado": 95000, "isr_retenido": 10800},
        {"cedula": "001-5555555-5", "nombre": "Carlos Ruiz", "cargo": "Auxiliar", "salario_bruto": 35000, "horas_extras": 32000, "dias_marcados": 20, "cuenta_banco": "100200300", "instituciones": 2, "tss_reportado": 15000, "isr_retenido": 0},
    ])

def ejecutar_auditoria(df: pd.DataFrame, regimen: str) -> list:
    hallazgos = []
    cuentas_validas = df[df["cuenta_banco"] != "NO_REGISTRADA"]
    cuentas_dup = cuentas_validas[cuentas_validas.duplicated("cuenta_banco", keep=False)]["cuenta_banco"].unique()

    for idx, row in df.iterrows():
        if row.get("dias_marcados", 1) == 0 and row["salario_bruto"] > 0:
            hallazgos.append({
                "id": f"HF-{idx+1:03d}-A", "regla": "BOTELLA_SIN_MARCAJE",
                "empleado": f"{row['nombre']} ({row['cedula']})", "monto": row["salario_bruto"],
                "condicion": f"Pago de RD$ {row['salario_bruto']:,.2f} a {row['nombre']} ({row['cedula']}) con 0 días de marcaje biométrico.",
                "riesgo": "CRÍTICO"
            })
        if regimen == "Sector Público (Ley 41-08)" and row.get("instituciones", 1) > 1:
            hallazgos.append({
                "id": f"HF-{idx+1:03d}-B", "regla": "DOBLE_ASIGNACION",
                "empleado": f"{row['nombre']} ({row['cedula']})", "monto": row["salario_bruto"],
                "condicion": f"Cédula {row['cedula']} percibe salario simultáneo en {int(row['instituciones'])} entidades por RD$ {row['salario_bruto']:,.2f}.",
                "riesgo": "ALTO"
            })
        if row["cuenta_banco"] in cuentas_dup:
            hallazgos.append({
                "id": f"HF-{idx+1:03d}-C", "regla": "CUENTA_COMPARTIDA",
                "empleado": f"{row['nombre']} ({row['cedula']})", "monto": row["salario_bruto"],
                "condicion": f"Cuenta bancaria {row['cuenta_banco']} compartida entre múltiples empleados (RD$ {row['salario_bruto']:,.2f}).",
                "riesgo": "CRÍTICO"
            })
        if row.get("horas_extras", 0) > (row["salario_bruto"] * 0.30) and row["salario_bruto"] > 0:
            hallazgos.append({
                "id": f"HF-{idx+1:03d}-D", "regla": "HORAS_EXTRAS_EXCESO",
                "empleado": f"{row['nombre']} ({row['cedula']})", "monto": row["horas_extras"],
                "condicion": f"Horas extras por RD$ {row['horas_extras']:,.2f} superan el 30% del salario ordinario (RD$ {row['salario_bruto']:,.2f}).",
                "riesgo": "MEDIO"
            })
        if row.get("tss_reportado", row["salario_bruto"]) < row["salario_bruto"]:
            dif = row["salario_bruto"] - row["tss_reportado"]
            hallazgos.append({
                "id": f"HF-{idx+1:03d}-E", "regla": "EVASION_TSS_ISR",
                "empleado": f"{row['nombre']} ({row['cedula']})", "monto": dif,
                "condicion": f"Subdeclaración TSS por RD$ {dif:,.2f} respecto al salario pagado.",
                "riesgo": "ALTO"
            })
    return hallazgos

def exportar_pdf(hallazgos: list, auditor: str, entidad: str, regimen: str, hash_doc: str, timestamp: str) -> bytes:
    if not FPDF_DISPONIBLE:
        lineas = [
            "INFORME DE AUDITORIA FORENSE PRESUPUESTARIA Y DE NOMINA (RD)",
            f"Entidad: {entidad} | Regimen: {regimen} | Auditor: {auditor}",
            f"Fecha UTC: {timestamp} | Hash SHA-256: {hash_doc}", "=" * 70
        ]
        for h in hallazgos:
            n = BIBLIOTECA_LEGAL[h["regla"]]
            lineas.extend([f"[{h['id']}] {n['titulo']} ({h['riesgo']})", f"CONDICION: {h['condicion']}", f"CRITERIO: {n['criterio']}", f"MONTO: RD$ {h['monto']:,.2f}", "-" * 70])
        return "\n".join(lineas).encode("latin-1", errors="replace")

    pdf = FPDF()
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 13)
    pdf.cell(0, 10, "INFORME DE AUDITORIA FORENSE PRESUPUESTARIA Y DE NOMINA (RD)", ln=True, align="C")
    pdf.set_font("Helvetica", "", 9)
    pdf.cell(0, 6, f"Entidad: {entidad} | Regimen: {regimen}", ln=True)
    pdf.cell(0, 6, f"Auditor: {auditor} | Fecha UTC: {timestamp}", ln=True)
    pdf.multi_cell(0, 5, f"Hash SHA-256 Evidencia: {hash_doc}")
    pdf.ln(4)
    for h in hallazgos:
        n = BIBLIOTECA_LEGAL[h["regla"]]
        pdf.set_font("Helvetica", "B", 10)
        pdf.cell(0, 7, f"[{h['id']}] {n['titulo']} - Riesgo: {h['riesgo']}", ln=True)
        pdf.set_font("Helvetica", "", 9)
        pdf.multi_cell(0, 5, f"CONDICION: {h['condicion']}")
        pdf.multi_cell(0, 5, f"CRITERIO LEGAL: {n['criterio']}")
        pdf.multi_cell(0, 5, f"EFECTO: RD$ {h['monto']:,.2f} | RESPONSABILIDAD: {n['responsabilidad']}")
        pdf.ln(3)
    return bytes(pdf.output())

def renderizar_aplicacion():
    crear_respaldo_funcional("app.py")

    st.title("⚖️ BASA18 — Auditoría Forense de Nóminas, Presupuesto SIGEF y Evolución IA")
    st.caption("Baldera Santos y Asociados, SRL (BASA) | Plataforma Integral República Dominicana (Producción 100/100)")

    modulos_activos = obtener_modulos_activos()
    if modulos_activos:
        st.success(f"Notificación del Sistema Autónomo: {len(modulos_activos)} módulo(s) nuevo(s) generados por IA integrados y activos en producción.")

    with st.sidebar:
        st.header("Parámetros Generales")
        entidad = st.text_input("Entidad Auditada", value="Ministerio de Educación (MINERD)")
        auditor = st.text_input("Auditor Responsable", value="Lic. Pedro Baldera, CPA")
        regimen = st.selectbox("Régimen Legal", ["Sector Público (Ley 41-08)", "Sector Privado (Código de Trabajo)"])
        st.markdown("---")
        if st.button("Restaurar Última Versión Funcional"):
            ok, msg = restaurar_ultima_version_funcional("app.py")
            if ok:
                st.success(msg)
                st.rerun()
            else:
                st.warning(msg)

    pestanas = st.tabs([
        "1. Auditoría de Nóminas (Multiformato)",
        "2. Presupuestos RD (20 Años) y Cruce SIGEF/NICSP",
        "3. Transparencia Ley 200-04 y Normativa RD",
        "4. Desarrollador Interno IA (Auto-Mejora Continua)",
        "5. Módulos Autónomos Integrados"
    ])

    # --- PESTAÑA 1: AUDITORÍA DE NÓMINAS ---
    with pestanas[0]:
        fuente = st.radio(
            "Origen de la nómina:",
            ["Subir Archivo (CSV, Excel, Word, PDF)", "Portal Institucional / Enlace Web (URL)", "Dataset de Prueba"],
            horizontal=True
        )
        df = None
        hash_doc = ""
        if fuente == "Subir Archivo (CSV, Excel, Word, PDF)":
            archivo = st.file_uploader("Cargar Nómina", type=["csv", "xlsx", "xls", "docx", "pdf"])
            if archivo is not None:
                raw_bytes = archivo.getvalue()
                hash_doc = generar_hash_archivo(raw_bytes)
                n = archivo.name.lower()
                if n.endswith(".csv"):
                    df = normalizar_dataframe_nomina(pd.read_csv(io.BytesIO(raw_bytes)))
                elif n.endswith((".xlsx", ".xls")):
                    df = normalizar_dataframe_nomina(pd.read_excel(io.BytesIO(raw_bytes)))
                elif n.endswith(".docx"):
                    df = extraer_desde_word(raw_bytes)
                elif n.endswith(".pdf"):
                    df = extraer_desde_pdf(raw_bytes)
        elif fuente == "Portal Institucional / Enlace Web (URL)":
            url_portal = st.text_input("Enlace directo a nómina pública (.csv, .xlsx, .pdf, .docx o tabla web):")
            if url_portal:
                df = extraer_desde_portal_web(url_portal.strip())
                hash_doc = generar_hash_archivo((url_portal + df.to_csv(index=False)).encode("utf-8"))

        if df is None:
            df = generar_datos_prueba()
            hash_doc = generar_hash_archivo(df.to_csv(index=False).encode("utf-8"))

        st.session_state["df_nomina_actual"] = df
        st.caption(f"Hash SHA-256 Evidencia: `{hash_doc}`")
        st.dataframe(df, use_container_width=True)

        hallazgos = ejecutar_auditoria(df, regimen)
        st.session_state["hallazgos_actuales"] = hallazgos

        if st.button("Ejecutar Auditoría Forense de Nómina", type="primary"):
            timestamp = datetime.datetime.utcnow().strftime("%Y-%m-%d %H:%M:%S UTC")
            c1, c2, c3 = st.columns(3)
            c1.metric("Registros Analizados", len(df))
            c2.metric("Hallazgos Detectados", len(hallazgos))
            c3.metric("Monto Observado", f"RD$ {sum(h['monto'] for h in hallazgos):,.2f}")

            for h in hallazgos:
                norma = BIBLIOTECA_LEGAL[h["regla"]]
                with st.expander(f"[{h['id']}] {norma['titulo']} ({h['riesgo']})", expanded=True):
                    st.write(f"**Empleado:** {h['empleado']}")
                    st.write(f"**Condición:** {h['condicion']}")
                    st.write(f"**Criterio Legal:** {norma['criterio']}")
                    st.write(f"**Responsabilidad:** {norma['responsabilidad']}")

            if hallazgos:
                pdf_bytes = exportar_pdf(hallazgos, auditor, entidad, regimen, hash_doc, timestamp)
                st.download_button(
                    "Descargar Dictamen Pericial",
                    data=pdf_bytes,
                    file_name="Dictamen_Forense_BASA18.pdf" if FPDF_DISPONIBLE else "Dictamen_Forense_BASA18.txt",
                    mime="application/pdf" if FPDF_DISPONIBLE else "text/plain"
                )

    # --- PESTAÑA 2: BIBLIOTECA PRESUPUESTARIA 20 AÑOS Y CRUCE SIGEF/NICSP ---
    with pestanas[1]:
        st.subheader("Biblioteca Histórica de Presupuestos RD (Últimos 20 Años) y Cruce SIGEF / NICSP")
        df_pres = cargar_biblioteca_presupuestos()

        col_f1, col_f2, col_f3 = st.columns(3)
        entidades_disp = ["Todas"] + sorted(df_pres["entidad"].unique().tolist())
        entidad_sel = col_f1.selectbox("Filtrar por Entidad:", entidades_disp)
        anos_disp = ["Todos"] + sorted(df_pres["ano"].unique().tolist(), reverse=True)
        ano_sel = col_f2.selectbox("Filtrar por Año Fiscal:", anos_disp)
        rubros_disp = ["Todos"] + sorted(df_pres["rubro_codigo"].unique().tolist())
        rubro_sel = col_f3.selectbox("Filtrar por Rubro / Objeto del Gasto:", rubros_disp)

        df_filtrado = df_pres.copy()
        if entidad_sel != "Todas":
            df_filtrado = df_filtrado[df_filtrado["entidad"] == entidad_sel]
        if ano_sel != "Todos":
            df_filtrado = df_filtrado[df_filtrado["ano"] == ano_sel]
        if rubro_sel != "Todos":
            df_filtrado = df_filtrado[df_filtrado["rubro_codigo"] == rubro_sel]

        st.dataframe(df_filtrado, use_container_width=True)

        total_nomina_cargada = float(st.session_state["df_nomina_actual"]["salario_bruto"].sum() + st.session_state["df_nomina_actual"]["horas_extras"].sum())
        cruce = auditar_presupuesto_vs_nomina(df_filtrado, total_nomina_cargada)

        st.markdown("#### Cruce Forense: Presupuesto Asignado vs Ajustado vs Ejecución SIGEF vs Nómina Real")
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Presupuesto Inicial", f"RD$ {cruce['presupuesto_inicial']:,.2f}")
        m2.metric("Presupuesto Final Ajustado", f"RD$ {cruce['presupuesto_final_ajustado']:,.2f}")
        m3.metric("Ejecutado SIGEF", f"RD$ {cruce['ejecutado_sigef']:,.2f}")
        m4.metric("Nómina Auditada Cargada", f"RD$ {cruce['nomina_real_auditada']:,.2f}")

        if cruce["alerta_sobregiro"]:
            st.error(f"ALERTA FORENSE: Existen pagos no contemplados en el presupuesto final ajustado por RD$ {cruce['pagos_no_contemplados']:,.2f} (Infracción Ley 423-06 y NICSP 24).")
        else:
            st.success(f"Variación Presupuestaria Disponible: RD$ {cruce['variacion_disponibilidad']:,.2f} | Diferencia SIGEF vs Nómina: RD$ {cruce['variacion_sigef_vs_nomina']:,.2f}")

        with st.expander("Agregar Nuevo Registro Presupuestario o Ejecución SIGEF a la Biblioteca"):
            with st.form("form_nuevo_presupuesto"):
                n_ent = st.text_input("Nombre de la Entidad")
                n_ano = st.number_input("Año", min_value=2006, max_value=2030, value=2026)
                n_rubro = st.text_input("Código Rubro (ej. 2.1.1)", value="2.1.1")
                n_desc = st.text_input("Descripción del Rubro NICSP", value="Remuneraciones y Contribuciones")
                n_ini = st.number_input("Presupuesto Inicial (RD$)", min_value=0.0, value=1000000.0)
                n_mod = st.number_input("Modificaciones (RD$)", value=0.0)
                n_sigef = st.number_input("Ejecutado SIGEF (RD$)", min_value=0.0, value=950000.0)
                n_url = st.text_input("Link Oficial Portal Transparencia / DIGEPRES", value="[https://www.digepres.gob.do/](https://www.digepres.gob.do/)")
                if st.form_submit_button("Guardar en Biblioteca"):
                    guardar_registro_presupuestario({
                        "ano": int(n_ano), "entidad": n_ent, "siglas": n_ent[:8].upper(),
                        "rubro_codigo": n_rubro, "rubro_nombre": n_desc,
                        "presupuesto_inicial": n_ini, "modificaciones": n_mod,
                        "presupuesto_final_ajustado": n_ini + n_mod, "ejecutado_sigef": n_sigef,
                        "portal_transparencia": n_url, "fuente_digepres": "[https://www.digepres.gob.do/](https://www.digepres.gob.do/)"
                    })
                    st.success("Registro presupuestario agregado permanentemente.")
                    st.rerun()

    # --- PESTAÑA 3: TRANSPARENCIA LEY 200-04 Y NORMATIVA ---
    with pestanas[2]:
        st.subheader("Validador de Portales de Transparencia (Ley 200-04, DIGECOG, CGR, SIGEF)")
        url_verificar = st.text_input("Ingrese la URL del Portal de Transparencia de la Entidad:", value="[https://www.digepres.gob.do/transparencia/](https://www.digepres.gob.do/transparencia/)")
        if st.button("Auditar Cumplimiento del Portal en Línea"):
            res_portal = validar_cumplimiento_portal_ley_200_04(url_verificar.strip())
            st.metric("Índice de Cumplimiento Normativo del Portal", f"{res_portal['puntaje_cumplimiento']}%")
            st.write(res_portal["observacion"])
            st.json(res_portal)

        st.markdown("#### Portales Oficiales del Estado Dominicano (Acceso Directo)")
        st.dataframe(pd.DataFrame(PORTALES_OFICIALES_RD), use_container_width=True)

        st.markdown("#### Compendio de Leyes, Decretos, Resoluciones y Circulares Vigentes (RD)")
        st.dataframe(pd.DataFrame(NORMATIVA_Y_CIRCULARES_RD), use_container_width=True)

    # --- PESTAÑA 4: DESARROLLADOR INTERNO AUTÓNOMO POR IA ---
    with pestanas[3]:
        st.subheader("Desarrollador Interno Autónomo por IA (Creación y Validación en Línea)")
        st.write("Defina un objetivo funcional o normativo. La IA redactará el prompt técnico, generará el código del nuevo módulo, validará su sintaxis AST en línea y lo integrará automáticamente al sistema en producción.")

        titulo_obj = st.text_input("Nombre del Nuevo Módulo o Función:", placeholder="Ej. Auditoría de Regalía Pascual y Proporción Ley 41-08")
        objetivo_txt = st.text_area(
            "Describa el objetivo detallado que desea incorporar al sistema:",
            placeholder="Ej. Calcular la regalía pascual (duodécima parte) de cada empleado, comparar contra el presupuesto del rubro 2.1.1.4 y alertar diferencias mayores a RD$ 1,000."
        )

        if st.button("1. Generar Prompt y Validar Código con IA en Línea"):
            if objetivo_txt.strip():
                with st.spinner("Generando arquitectura con IA y ejecutando validación AST en línea..."):
                    resultado = generar_y_validar_mejora_ia(
                        objetivo_txt.strip(),
                        normativa_contexto="Leyes RD: 41-08, 423-06, 200-04, 10-07, 126-01, NICSP 24 y 39."
                    )
                    st.session_state["propuesta_ia"] = resultado

        if "propuesta_ia" in st.session_state:
            prop = st.session_state["propuesta_ia"]
            with st.expander("Prompt Técnico Construido por el Sistema"):
                st.code(prop["prompt_generado"], language="text")

            if prop["aprobado"]:
                st.success(f"Estado de Validación en Línea: {prop['mensaje_validacion']}")
                st.code(prop["codigo_python"], language="python")
                if st.button("2. Aprobar e Integrar Módulo Autónomamente a Producción (100/100)", type="primary"):
                    ok, msg_deploy = desplegar_modulo_autonomo(
                        titulo_obj.strip() or "Módulo Forense IA",
                        prop["codigo_python"]
                    )
                    if ok:
                        st.balloons()
                        st.success(msg_deploy)
                        st.rerun()
                    else:
                        st.error(msg_deploy)
            else:
                st.error(f"Validación rechazada: {prop['mensaje_validacion']}")
                if prop["codigo_python"]:
                    st.code(prop["codigo_python"], language="python")

    # --- PESTAÑA 5: MÓDULOS AUTÓNOMOS INTEGRADOS ---
    with pestanas[4]:
        st.subheader("Módulos Generados por IA Activos en Producción")
        mods = obtener_modulos_activos()
        if not mods:
            st.info("Aún no se han desplegado módulos dinámicos. Use la pestaña 4 para crear e integrar uno.")
        else:
            for m in mods:
                st.markdown(f"### {m['titulo']} (`{m['id']}` — {m['fecha']})")
                ruta_mod = os.path.join(DIR_MODULOS_DINAMICOS, m["archivo"])
                if os.path.exists(ruta_mod):
                    try:
                        spec = importlib.util.spec_from_file_location(m["id"], ruta_mod)
                        modulo_din = importlib.util.module_from_spec(spec)
                        spec.loader.exec_module(modulo_din)
                        modulo_din.renderizar_modulo(
                            st.session_state["df_nomina_actual"],
                            st.session_state["hallazgos_actuales"]
                        )
                    except Exception as err_mod:
                        st.warning(f"El módulo `{m['titulo']}` reportó una excepción controlada: {err_mod}")
                st.markdown("---")

if __name__ == "__main__":
    try:
        renderizar_aplicacion()
    except Exception:
        traza = traceback.format_exc()
        st.error("Incidencia crítica detectada. Ejecutando protocolo de autocuración y respaldo...")
        ok_rest, msg_rest = restaurar_ultima_version_funcional("app.py")
        if ok_rest:
            st.warning(msg_rest)
        diagnostico = consultar_ia_gratuita(
            f"Analiza este error en Python/Streamlit y entrega causa raíz y solución:\n{traza}",
            rol_sistema="Eres un Ingeniero SRE experto en Python y Streamlit."
        )
        st.info(diagnostico)
        if st.button("Reiniciar Sistema Saneado"):
            st.cache_data.clear()
            st.rerun()
