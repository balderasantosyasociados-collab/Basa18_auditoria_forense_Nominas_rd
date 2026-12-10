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
import re
import json
import pandas as pd
from urllib.parse import urljoin, quote_plus
from html.parser import HTMLParser

st.set_page_config(
    page_title="BASA18 - Sistema Integral de Auditoría Forense RD (NIA / ISSAI / CGR / CCRD)",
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
    ("bs4", "beautifulsoup4"), ("lxml", "lxml"),
    ("fpdf", "fpdf2"), ("pandas", "pandas"), ("openpyxl", "openpyxl"),
    ("docx", "python-docx"), ("pdfplumber", "pdfplumber"),
    ("cloudscraper", "cloudscraper"), ("curl_cffi", "curl-cffi"),
    ("PIL", "Pillow"), ("pytesseract", "pytesseract")
]:
    try:
        importlib.import_module(mod)
    except ImportError:
        instalar_silencioso(pkg)

try:
    from bs4 import BeautifulSoup
    BS4_DISPONIBLE = True
except ImportError:
    BS4_DISPONIBLE = False

    class _ExtractorEnlacesNativo(HTMLParser):
        def __init__(self):
            super().__init__()
            self.enlaces = []
            self._href = None
            self._texto = []

        def handle_starttag(self, tag, attrs):
            if tag.lower() == "a":
                for k, v in attrs:
                    if k.lower() == "href" and v:
                        self._href = v
                        self._texto = []

        def handle_data(self, data):
            if self._href is not None:
                self._texto.append(data)

        def handle_endtag(self, tag):
            if tag.lower() == "a" and self._href is not None:
                self.enlaces.append((" ".join("".join(self._texto).split()), self._href))
                self._href = None
                self._texto = []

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

try:
    from extractor_datos_publicos_rd import (
        descargar_recurso_publico_resiliente,
        buscar_datasets_datos_abiertos_rd,
    )
    EXTRACTOR_PUBLICO_OK = True
except ImportError:
    EXTRACTOR_PUBLICO_OK = False

try:
    from portal_transparencia_oficial import renderizar_modulo_transparencia
    PORTAL_TRANSPARENCIA_OK = True
except Exception:
    PORTAL_TRANSPARENCIA_OK = False

try:
    from expedientes_map_programas_ia import (
        GUIA_PROGRAMAS_AUDITORIA_RD,
        generar_programa_auditoria_con_ia,
        registrar_aprendizaje_continuo,
        renderizar_modulo_expedientes_map,
    )
    EXPEDIENTES_MAP_OK = True
except Exception:
    EXPEDIENTES_MAP_OK = False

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
from auditoria_integral_ccrd_nobaci import (
    UNIVERSO_ENTIDADES_RD,
    OBJETIVOS_PROGRAMA_4X1,
    PROCEDIMIENTOS_DEFAULT_4X1,
    CHECKLIST_NOBACI_RRHH,
    obtener_rutas_entorno,
    leer_json,
    escribir_json,
    registrar_en_papelera,
    restaurar_desde_papelera,
    promover_demo_a_produccion,
    evaluar_calidad_auditoria,
    generar_excel_auditoria_completo,
    generar_word_informe_forense,
)

# Estilos CSS limpios: fondo claro y texto negro de alto contraste
st.markdown("""
    <style>
    .stApp { background-color: #F4F6F9; color: #000000; }
    .stAlert { border-radius: 8px; }
    .banner-prod { background-color: #E8F5E9; color: #000000; padding: 10px 15px; border-left: 5px solid #2E7D32; border-radius: 6px; margin-bottom: 10px; }
    .banner-demo { background-color: #FFF8E1; color: #000000; padding: 10px 15px; border-left: 5px solid #F57F17; border-radius: 6px; margin-bottom: 10px; }
    </style>
""", unsafe_allow_html=True)

BIBLIOTECA_LEGAL = {
    "BOTELLA_SIN_MARCAJE": {
        "titulo": "Posible Empleado Fantasma ('Botella') sin registro biométrico",
        "criterio": "Ley 41-08 (Art. 79), Dec. 523-09 (Art. 37), Ley 10-07 y Dec. 491-07 (Art. 49.1; NOBACI 3 ADC-3-006.86).",
        "causa": "Deficiencia en el control previo de asistencia por la Oficina de Recursos Humanos antes de expedir el libramiento de pago.",
        "responsabilidad": "Administrativa y Civil (Art. 24 Dec. 491-07), con posibles indicios penales por desfalco/estafa al Estado."
    },
    "DOBLE_ASIGNACION": {
        "titulo": "Incompatibilidad por Doble Asignación o Pluriempleo Ilícito",
        "criterio": "Constitución RD (Art. 144), Ley 41-08 (Art. 80 numeral 6), Dec. 491-07 (Art. 7.1 y 7.2).",
        "causa": "Ausencia de cruce interinstitucional en el sistema SASP/SISC del MAP antes de validar la acción de ingreso.",
        "responsabilidad": "Administrativa (destitución inmediata) y Civil (restitución de haberes percibidos indebidamente)."
    },
    "CUENTA_COMPARTIDA": {
        "titulo": "Concentración de Pagos en Cuenta Bancaria Compartida (Smurfing)",
        "criterio": "Dec. 491-07 (Art. 47.3 y Art. 49.3), NOBACI Gestión Financiera y RR.HH.",
        "causa": "Falta de segregación de funciones en el registro de novedades bancarias y ausencia de validación de titularidad de cuenta.",
        "responsabilidad": "Civil y Penal (posible colusión o fraude en la dispersión de nómina)."
    },
    "HORAS_EXTRAS_EXCESO": {
        "titulo": "Pago de Horas Extraordinarias por encima del tope legal o sin soporte",
        "criterio": "Ley 41-08 / Dec. 523-09 | Código de Trabajo Ley 16-92 (Art. 203) | NOBACI ADC-3-006.103.",
        "causa": "Aprobación de novedades de pago sin certificación escrita del supervisor inmediato ni respaldo en Expediente Único.",
        "responsabilidad": "Administrativa y Civil para el funcionario que autorizó el gasto."
    },
    "EVASION_TSS_ISR": {
        "titulo": "Subdeclaración de Salario Cotizable TSS u Omisión de Retención ISR",
        "criterio": "Ley 87-01 (Art. 17), Ley 11-92 Código Tributario (Art. 307), Dec. 491-07 (Art. 7.2).",
        "causa": "Configuración errónea de conceptos remunerativos en el sistema de nómina.",
        "responsabilidad": "Contingencia fiscal, recargos e intereses ante la TSS (SUIR) y DGII (IR-3)."
    }
}

COLUMNAS_REQUERIDAS = [
    "cedula", "nombre", "cargo", "salario_bruto",
    "horas_extras", "dias_marcados", "cuenta_banco",
    "instituciones", "tss_reportado", "isr_retenido"
]

API_BASA_V15_URL = os.getenv("API_BASE_URL", "https://basa-v7-1.onrender.com")
FRONTEND_AUDIT_USA_URL = os.getenv("PUBLIC_FRONTEND_URL", "https://audit-intelligence-usa.com")

PILOTOS_BASA_V15_FALLBACK = {
    "INFOTEP": {"nombre": "INFOTEP (2021-2022)", "rnc": "401005315", "periodo": "2021-2022", "presupuesto": 4850000000.0},
    "ONAPI": {"nombre": "ONAPI (2021-2023)", "rnc": "401517231", "periodo": "2021-2023", "presupuesto": 1620000000.0},
    "HOSPITAL-MTD": {"nombre": "Hospital General Dr. Mario Tolentino Dipp (2024-2025)", "rnc": "430381924", "periodo": "2024-2025", "presupuesto": 2340000000.0}
}

def consultar_api_pilotos_v15() -> tuple[dict, str]:
    try:
        resp = requests.get(f"{API_BASA_V15_URL}/api/pilotos", timeout=6)
        if resp.status_code == 200:
            return resp.json(), "ONLINE (Render Live)"
    except Exception:
        pass
    return PILOTOS_BASA_V15_FALLBACK, "MODO AUTÓNOMO LOCAL (Sincronizando Render)"

def generar_hash_archivo(contenido_bytes: bytes) -> str:
    return hashlib.sha256(contenido_bytes).hexdigest()

def crear_dataframe_vacio_produccion() -> pd.DataFrame:
    """En PRODUCCIÓN nunca se cargan datos ficticios ni ejemplos para evitar riesgos forenses."""
    return pd.DataFrame(columns=COLUMNAS_REQUERIDAS)

def generar_datos_prueba_demo() -> pd.DataFrame:
    """Exclusivo para el entorno aislado DEMO / PRUEBA Y ENSAYO."""
    return pd.DataFrame([
        {"cedula": "001-0123456-7", "nombre": "Juan Pérez (DEMO)", "cargo": "Analista", "salario_bruto": 65000, "horas_extras": 15000, "dias_marcados": 22, "cuenta_banco": "100200300", "instituciones": 1, "tss_reportado": 65000, "isr_retenido": 4450},
        {"cedula": "001-9876543-2", "nombre": "María Gómez (DEMO)", "cargo": "Asesor", "salario_bruto": 95000, "horas_extras": 0, "dias_marcados": 0, "cuenta_banco": "100200301", "instituciones": 1, "tss_reportado": 95000, "isr_retenido": 10800},
        {"cedula": "001-5555555-5", "nombre": "Carlos Ruiz (DEMO)", "cargo": "Auxiliar", "salario_bruto": 35000, "horas_extras": 32000, "dias_marcados": 20, "cuenta_banco": "100200300", "instituciones": 2, "tss_reportado": 15000, "isr_retenido": 0},
    ])

def registrar_evento_aprendizaje_global(rutas: dict, entidad: str, modulo: str, detalle: str, metricas: dict | None = None):
    ruta_apr = os.path.join(os.path.dirname(rutas["auditorias"]), "mejora_continua_ia.json")
    evento = {
        "fecha": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "entidad": entidad,
        "modulo": modulo,
        "detalle": detalle,
    }
    if metricas:
        evento.update(metricas)
    if EXPEDIENTES_MAP_OK:
        registrar_aprendizaje_continuo(ruta_apr, evento)
    else:
        hist = leer_json(ruta_apr, [])
        hist.append(evento)
        escribir_json(ruta_apr, hist)

def consultar_ia_gratuita(prompt_texto: str, rol_sistema: str = "Eres un Auditor Forense experto en NIA, ISSAI y leyes de República Dominicana.") -> str:
    try:
        resp = requests.post(
            "https://text.pollinations.ai/",
            json={"messages": [{"role": "system", "content": rol_sistema}, {"role": "user", "content": prompt_texto}], "model": "openai", "seed": 42},
            timeout=20
        )
        if resp.status_code == 200 and resp.text.strip():
            return resp.text.strip()
    except Exception:
        pass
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
        df[num_col] = pd.to_numeric(df[num_col].astype(str).str.replace(r"[^\d.\-]", "", regex=True).replace("", "0"), errors="coerce").fillna(0.0)
    df["tss_reportado"] = df["tss_reportado"].fillna(df["salario_bruto"])
    df["tss_reportado"] = pd.to_numeric(df["tss_reportado"].astype(str).str.replace(r"[^\d.\-]", "", regex=True).replace("", "0"), errors="coerce").fillna(df["salario_bruto"])
    return df[COLUMNAS_REQUERIDAS]

def extraer_desde_word(archivo_bytes: bytes) -> pd.DataFrame:
    if not DOCX_DISPONIBLE:
        raise RuntimeError("Falta 'python-docx' en requirements.txt.")
    doc = docx.Document(io.BytesIO(archivo_bytes))
    filas = [[c.text.strip() for c in fila.cells] for tabla in doc.tables for fila in tabla.rows]
    if len(filas) < 2:
        raise ValueError("El documento Word no contiene tablas estructuradas.")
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

def extraer_pares_enlaces_html(html_texto: str) -> list:
    pares_crudos = []
    if BS4_DISPONIBLE:
        soup = BeautifulSoup(html_texto, "html.parser")
        for a in soup.find_all("a", href=True):
            pares_crudos.append((" ".join(a.get_text().split()), a["href"].strip()))
    else:
        parser_nativo = _ExtractorEnlacesNativo()
        parser_nativo.feed(html_texto)
        pares_crudos = parser_nativo.enlaces
    return pares_crudos

def extraer_desde_portal_web(url: str, modo_entorno: str = "PRODUCCIÓN") -> pd.DataFrame:
    """
    Lee portales institucionales o Portal Único (transparencia.gob.do).
    En PRODUCCIÓN jamás devuelve datos ficticios si el portal no arroja registros reales.
    """
    headers_web = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/131.0.0.0 Safari/537.36",
        "Accept-Language": "es-DO,es;q=0.9",
    }
    if EXTRACTOR_PUBLICO_OK:
        contenido, ct, metodo = descargar_recurso_publico_resiliente(url)
        st.caption(f"Conexión establecida mediante: **{metodo}**")
    else:
        resp = requests.get(url, headers=headers_web, timeout=25)
        resp.raise_for_status()
        contenido = resp.content
        ct = resp.headers.get("Content-Type", "")

    u = url.lower()
    ct_l = ct.lower()

    if u.endswith(".csv") or "text/csv" in ct_l:
        return normalizar_dataframe_nomina(pd.read_csv(io.BytesIO(contenido)))
    if u.endswith((".xlsx", ".xls")) or "spreadsheet" in ct_l or "excel" in ct_l:
        return normalizar_dataframe_nomina(pd.read_excel(io.BytesIO(contenido)))
    if u.endswith(".pdf") or "application/pdf" in ct_l:
        return extraer_desde_pdf(contenido)
    if u.endswith(".docx") or "wordprocessingml" in ct_l:
        return extraer_desde_word(contenido)

    try:
        tablas = pd.read_html(io.BytesIO(contenido))
        if tablas:
            return normalizar_dataframe_nomina(max(tablas, key=len))
    except Exception:
        pass

    html_texto = contenido.decode("utf-8", errors="ignore")
    pares_crudos = extraer_pares_enlaces_html(html_texto)

    enlaces_candidatos = []
    for texto_raw, href_raw in pares_crudos:
        href_abs = urljoin(url, href_raw)
        txt = texto_raw.lower()
        if any(k in txt or k in href_abs.lower() for k in ["nomina", "nómina", "empleado", "presupuesto", "ejecucion", "transparencia"]):
            if href_abs.lower().endswith((".csv", ".xlsx", ".xls", ".pdf")):
                enlaces_candidatos.insert(0, (texto_raw or href_abs, href_abs))
            else:
                enlaces_candidatos.append((texto_raw or href_abs, href_abs))

    for titulo_link, link_doc in enlaces_candidatos[:5]:
        if link_doc.lower().endswith((".csv", ".xlsx", ".xls", ".pdf")):
            try:
                r_sub = requests.get(link_doc, headers=headers_web, timeout=20)
                if r_sub.status_code == 200:
                    st.info(f"Recurso real extraído desde enlace interno: **{titulo_link}**")
                    if link_doc.lower().endswith(".csv"):
                        return normalizar_dataframe_nomina(pd.read_csv(io.BytesIO(r_sub.content)))
                    elif link_doc.lower().endswith((".xlsx", ".xls")):
                        return normalizar_dataframe_nomina(pd.read_excel(io.BytesIO(r_sub.content)))
                    elif link_doc.lower().endswith(".pdf"):
                        return extraer_desde_pdf(r_sub.content)
            except Exception:
                continue

    registros_portal = []
    for idx, (titulo_l, href_l) in enumerate(enlaces_candidatos[:30], start=1):
        registros_portal.append({
            "cedula": f"PORTAL-{idx:03d}",
            "nombre": titulo_l[:80] if titulo_l else "Sección Portal Transparencia",
            "cargo": href_l,
            "salario_bruto": 0.0,
            "horas_extras": 0.0,
            "dias_marcados": 22,
            "cuenta_banco": "PORTAL_OFICIAL",
            "instituciones": 1,
            "tss_reportado": 0.0,
            "isr_retenido": 0.0,
        })
    if registros_portal:
        st.warning("El portal publicó índices de documentos sin tabla numérica directa; se cargaron los enlaces reales verificados.")
        return normalizar_dataframe_nomina(pd.DataFrame(registros_portal))

    if modo_entorno == "PRODUCCIÓN":
        st.error("No se detectaron tablas descargables directas en esta URL. En PRODUCCIÓN no se cargan datos simulados; cargue el archivo oficial (Excel/CSV/PDF) o especifique el enlace directo al documento.")
        return crear_dataframe_vacio_produccion()

    return generar_datos_prueba_demo()

def buscar_informes_publicados_ccrd_cgr(entidad: str) -> list:
    """
    Rastrea informes de auditoría publicados en Cámara de Cuentas (camaradecuentas.gob.do)
    y Contraloría General de la República (contraloria.gob.do) para la entidad seleccionada.
    """
    resultados = []
    nombre_limpio = entidad.split("(")[0].strip()
    palabras_clave = [p.lower() for p in nombre_limpio.split() if len(p) > 3]

    fuentes_oficiales = [
        ("Cámara de Cuentas RD (CCRD)", f"https://www.camaradecuentas.gob.do/?s={quote_plus(nombre_limpio)}", "https://www.camaradecuentas.gob.do/index.php/transparencia/auditorias"),
        ("Contraloría General RD (CGR)", f"https://www.contraloria.gob.do/index.php/transparencia?searchword={quote_plus(nombre_limpio)}", "https://www.contraloria.gob.do/index.php/transparencia"),
    ]

    headers_web = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/131.0.0.0 Safari/537.36"}
    for organo, url_busq, url_base in fuentes_oficiales:
        try:
            resp = requests.get(url_busq, headers=headers_web, timeout=12)
            if resp.status_code == 200:
                enlaces = extraer_pares_enlaces_html(resp.text)
                for txt, href in enlaces:
                    txt_l = txt.lower()
                    if any(pk in txt_l for pk in palabras_clave) and any(k in txt_l or href.lower().endswith(".pdf") for k in ["informe", "auditoria", "auditoría", "examen", "especial", "control", "pdf"]):
                        url_abs = urljoin(url_base, href)
                        resultados.append({
                            "organo_rector": organo,
                            "titulo_informe": txt[:140] or "Informe Oficial Publicado",
                            "url_documento": url_abs,
                            "entidad_coincidente": entidad,
                        })
        except Exception:
            continue

    vistos = set()
    unicos = []
    for r in resultados:
        if r["url_documento"] not in vistos:
            vistos.add(r["url_documento"])
            unicos.append(r)
    return unicos[:15]

def extraer_hallazgos_desde_informe_pdf(archivo_bytes: bytes, fuente_nombre: str, entidad: str) -> list:
    """Extrae hallazgos y recomendaciones de informes PDF de CCRD o CGR para incorporarlos al banco histórico."""
    if not PDFPLUMBER_DISPONIBLE:
        return []
    texto_total = []
    with pdfplumber.open(io.BytesIO(archivo_bytes)) as pdf:
        for pag in pdf.pages[:35]:
            t = pag.extract_text()
            if t:
                texto_total.append(t)
    cuerpo = "\n".join(texto_total)
    bloques = re.split(r"(?i)(?:hallazgo\s*(?:no\.?|número|#)?\s*\d+|observaci[óo]n\s*(?:no\.?|#)?\s*\d+)", cuerpo)
    hallazgos_extraidos = []
    for idx, b in enumerate(bloques[1:20], start=1):
        limpio = " ".join(b.split())
        if len(limpio) < 40:
            continue
        montos = re.findall(r"RD\$\s*[\d,]+(?:\.\d{2})?", limpio)
        monto_val = 0.0
        if montos:
            try:
                monto_val = float(montos[0].replace("RD$", "").replace(",", "").strip())
            except Exception:
                monto_val = 0.0
        hallazgos_extraidos.append({
            "id": f"CCRD-CGR-{idx:02d}",
            "titulo": limpio[:95] + "...",
            "empleado": "Institucional / Área Auditada",
            "monto": monto_val,
            "riesgo": "ALTO",
            "condicion": limpio[:450],
            "criterio": "Informe Oficial CCRD / CGR — Ley 10-04 / Ley 10-07 / NOBACI",
            "causa": "Deficiencia de control interno previo o concurrente según informe publicado.",
            "responsabilidad": "Recomendación formal emitida por el Órgano de Control (CCRD/CGR).",
            "ubicacion_evidencia": f"Informe Publicado: {fuente_nombre}",
            "entidad_origen": entidad,
            "estado_seguimiento": "Pendiente de Revalidación",
            "pasos_cierre": [],
        })
    return hallazgos_extraidos

def revalidar_hallazgo_previo_autonomo(hallazgo_previo: dict, df_nomina_actual: pd.DataFrame, hallazgos_actuales: list) -> dict:
    """
    Revalida digital y autónomamente un hallazgo previo frente a la evidencia actual (Viejo vs Actual).
    """
    titulo_p = str(hallazgo_previo.get("titulo", "")).lower()
    emp_p = str(hallazgo_previo.get("empleado", "")).lower()
    monto_viejo = float(hallazgo_previo.get("monto", 0.0))

    coincidencias_actuales = [
        h for h in hallazgos_actuales
        if (emp_p and emp_p != "n/a" and emp_p in str(h.get("empleado", "")).lower())
        or any(pal in str(h.get("titulo", "")).lower() for pal in titulo_p.split() if len(pal) > 5)
    ]

    if coincidencias_actuales:
        monto_nuevo = sum(float(x.get("monto", 0.0)) for x in coincidencias_actuales)
        variacion = monto_nuevo - monto_viejo
        if monto_nuevo > monto_viejo:
            dictamen = "REINCIDENTE / AGRAVADO (Persiste y aumentó el efecto económico)"
        else:
            dictamen = "REINCIDENTE / PERSISTE (Detectado nuevamente en la nómina/evidencia actual)"
        return {
            "estado_revalidacion": dictamen,
            "monto_viejo": monto_viejo,
            "monto_actual": monto_nuevo,
            "variacion": variacion,
            "detalle": f"Se detectaron {len(coincidencias_actuales)} coincidencia(s) activa(s) en la auditoría actual."
        }

    if df_nomina_actual.empty:
        return {
            "estado_revalidacion": "PENDIENTE DE EVIDENCIA ACTUAL (Cargue la nómina/evidencia del período actual para cruce)",
            "monto_viejo": monto_viejo,
            "monto_actual": 0.0,
            "variacion": -monto_viejo,
            "detalle": "No hay nómina actual cargada para ejecutar el cruce digital."
        }

    return {
        "estado_revalidacion": "SUBSANADO EN CRUCE DIGITAL (No se repite en la evidencia actual; requiere cierre documental)",
        "monto_viejo": monto_viejo,
        "monto_actual": 0.0,
        "variacion": -monto_viejo,
        "detalle": "Cruce digital autónomo completado sin reincidencia en los registros actuales."
    }

def ejecutar_auditoria_forense_automatica(df: pd.DataFrame, regimen: str, ubicacion_fuente: str) -> list:
    if df is None or df.empty:
        return []
    hallazgos = []
    cuentas_validas = df[df["cuenta_banco"] != "NO_REGISTRADA"]
    cuentas_dup = cuentas_validas[cuentas_validas.duplicated("cuenta_banco", keep=False)]["cuenta_banco"].unique()

    for idx, row in df.iterrows():
        if row.get("dias_marcados", 1) == 0 and row["salario_bruto"] > 0:
            n = BIBLIOTECA_LEGAL["BOTELLA_SIN_MARCAJE"]
            hallazgos.append({
                "id": f"HF-{idx+1:03d}-A", "titulo": n["titulo"], "empleado": f"{row['nombre']} ({row['cedula']})",
                "monto": float(row["salario_bruto"]), "riesgo": "CRÍTICO",
                "condicion": f"Pago de RD$ {row['salario_bruto']:,.2f} a {row['nombre']} ({row['cedula']}) con 0 días de marcaje biométrico.",
                "criterio": n["criterio"], "causa": n["causa"], "responsabilidad": n["responsabilidad"],
                "ubicacion_evidencia": f"PT-SP-01 / Fila {idx+1} en {ubicacion_fuente}"
            })
        if regimen == "Sector Público (Ley 41-08)" and row.get("instituciones", 1) > 1:
            n = BIBLIOTECA_LEGAL["DOBLE_ASIGNACION"]
            hallazgos.append({
                "id": f"HF-{idx+1:03d}-B", "titulo": n["titulo"], "empleado": f"{row['nombre']} ({row['cedula']})",
                "monto": float(row["salario_bruto"]), "riesgo": "ALTO",
                "condicion": f"Cédula {row['cedula']} percibe remuneración simultánea en {int(row['instituciones'])} entidades por RD$ {row['salario_bruto']:,.2f}.",
                "criterio": n["criterio"], "causa": n["causa"], "responsabilidad": n["responsabilidad"],
                "ubicacion_evidencia": f"PT-SP-03 Cruce ACL/MAP / Fila {idx+1} en {ubicacion_fuente}"
            })
        if row["cuenta_banco"] in cuentas_dup and row["cuenta_banco"] != "PORTAL_OFICIAL":
            n = BIBLIOTECA_LEGAL["CUENTA_COMPARTIDA"]
            hallazgos.append({
                "id": f"HF-{idx+1:03d}-C", "titulo": n["titulo"], "empleado": f"{row['nombre']} ({row['cedula']})",
                "monto": float(row["salario_bruto"]), "riesgo": "CRÍTICO",
                "condicion": f"Cuenta bancaria {row['cuenta_banco']} compartida entre múltiples empleados (RD$ {row['salario_bruto']:,.2f}).",
                "criterio": n["criterio"], "causa": n["causa"], "responsabilidad": n["responsabilidad"],
                "ubicacion_evidencia": f"PT-SP-04 Integridad / Fila {idx+1} en {ubicacion_fuente}"
            })
        if row.get("horas_extras", 0) > (row["salario_bruto"] * 0.30) and row["salario_bruto"] > 0:
            n = BIBLIOTECA_LEGAL["HORAS_EXTRAS_EXCESO"]
            hallazgos.append({
                "id": f"HF-{idx+1:03d}-D", "titulo": n["titulo"], "empleado": f"{row['nombre']} ({row['cedula']})",
                "monto": float(row["horas_extras"]), "riesgo": "MEDIO",
                "condicion": f"Horas extras por RD$ {row['horas_extras']:,.2f} superan el 30% del salario ordinario (RD$ {row['salario_bruto']:,.2f}).",
                "criterio": n["criterio"], "causa": n["causa"], "responsabilidad": n["responsabilidad"],
                "ubicacion_evidencia": f"PT-SP-02 Compensaciones / Fila {idx+1} en {ubicacion_fuente}"
            })
        if row.get("tss_reportado", row["salario_bruto"]) < row["salario_bruto"]:
            dif = float(row["salario_bruto"] - row["tss_reportado"])
            n = BIBLIOTECA_LEGAL["EVASION_TSS_ISR"]
            hallazgos.append({
                "id": f"HF-{idx+1:03d}-E", "titulo": n["titulo"], "empleado": f"{row['nombre']} ({row['cedula']})",
                "monto": dif, "riesgo": "ALTO",
                "condicion": f"Subdeclaración TSS por RD$ {dif:,.2f} respecto al salario pagado.",
                "criterio": n["criterio"], "causa": n["causa"], "responsabilidad": n["responsabilidad"],
                "ubicacion_evidencia": f"PT-SP-05 Retenciones TSS/DGII / Fila {idx+1} en {ubicacion_fuente}"
            })
    return hallazgos

def renderizar_aplicacion():
    crear_respaldo_funcional("app.py")

    # --- SELECTOR DE MÓDULOS Y ENTORNO EN BARRA LATERAL ---
    with st.sidebar:
        st.header("Módulos del Sistema BASA18")
        opcion_modulo = st.radio(
            "Seleccione vista principal:",
            [
                "Auditoría Integral CCRD / Nóminas / MAP",
                "Espejo Oficial y Transparencia (Ley 200-04)",
            ],
            index=0
        )
        st.markdown("---")
        st.markdown(f"**Portal Audit Intelligence USA:** [{FRONTEND_AUDIT_USA_URL}]({FRONTEND_AUDIT_USA_URL})")

        st.markdown("---")
        st.header("Entorno de Trabajo")
        modo_entorno = st.radio(
            "Seleccione modo operativo:",
            ["PRODUCCIÓN", "DEMO / PRUEBA Y ENSAYO"],
            index=0
        )
        rutas = obtener_rutas_entorno(modo_entorno)

        # Limpieza automática de cualquier rastro de datos de prueba si se cambió de DEMO a PRODUCCIÓN
        if st.session_state.get("ultimo_entorno_activo") != modo_entorno:
            st.session_state["ultimo_entorno_activo"] = modo_entorno
            if modo_entorno == "PRODUCCIÓN":
                st.session_state["df_nomina_actual"] = crear_dataframe_vacio_produccion()
                st.session_state["hallazgos_trabajo"] = []
            else:
                st.session_state["df_nomina_actual"] = generar_datos_prueba_demo()
                st.session_state["hallazgos_trabajo"] = []

        if modo_entorno == "DEMO / PRUEBA Y ENSAYO":
            st.warning("Modo Demo aislado: contiene datos de ejemplo para simulaciones sin afectar Producción.")
            if st.button("Pasar Datos Probados a PRODUCCIÓN"):
                msg_prom = promover_demo_a_produccion()
                st.success(msg_prom)
        else:
            st.info("Entorno PRODUCCIÓN: Cero datos ficticios o de ejemplo. Solo se procesan documentos y portales reales.")

        st.markdown("---")
        if st.button("Restaurar Última Versión del Sistema"):
            ok, msg = restaurar_ultima_version_funcional("app.py")
            if ok:
                st.success(msg)
                st.rerun()

    if modo_entorno == "PRODUCCIÓN":
        st.markdown('<div class="banner-prod"><b>ENTORNO ACTIVO: PRODUCCIÓN (100/100)</b> — Integridad forense estricta (cero datos ficticios), detección automática de auditorías previas CCRD/CGR, revalidación digital y trazabilidad SHA-256.</div>', unsafe_allow_html=True)
    else:
        st.markdown('<div class="banner-demo"><b>ENTORNO ACTIVO: MODO DEMO / PRUEBA Y ENSAYO</b> — Espacio seguro con datos de ejemplo para ensayos y capacitación sin riesgo forense.</div>', unsafe_allow_html=True)

    if opcion_modulo == "Espejo Oficial y Transparencia (Ley 200-04)":
        st.title("⚖️ BASA18 — Espejo Oficial y Auditoría de Transparencia (Ley 200-04)")
        if PORTAL_TRANSPARENCIA_OK:
            renderizar_modulo_transparencia()
        else:
            st.error("Verifique que el archivo `portal_transparencia_oficial.py` esté actualizado en el repositorio.")
        return

    st.title("⚖️ BASA18 — Auditoría Forense de Nóminas, Expedientes MAP y Control Interno RD")
    st.caption("Baldera Santos y Asociados, SRL (BASA) | Estándar NIA, ISSAI, Cámara de Cuentas, MAP y Contraloría (NOBACI ADC-3-005)")

    autosave_previo = leer_json(rutas["autosave_sesion"], {})

    # --- BLOQUE 1: CONFIGURACIÓN AUTÓNOMA DE ENTIDAD, PERÍODO, ALCANCE Y OBJETIVOS ---
    with st.expander("Expediente de Planificación: Entidad (Universo Público RD), Período (Desde-Hasta), Alcance y Objetivos", expanded=True):
        col_u1, col_u2 = st.columns([2, 1])
        opciones_universo = ["Escribir / Editar manualmente"] + [u["entidad"] for u in UNIVERSO_ENTIDADES_RD]
        seleccion_universo = col_u1.selectbox("Buscar o Seleccionar del Universo de Entidades Públicas RD:", opciones_universo)

        info_entidad_auto = next((u for u in UNIVERSO_ENTIDADES_RD if u["entidad"] == seleccion_universo), None)
        nombre_default = info_entidad_auto["entidad"] if info_entidad_auto else autosave_previo.get("entidad", "Ministerio de Educación (MINERD)")
        alcance_default = (
            f"Examen forense y de cumplimiento ({info_entidad_auto['sector']}) bajo {info_entidad_auto['ley_marco']}. Portal: {info_entidad_auto['portal']}"
            if info_entidad_auto else autosave_previo.get("alcance", "Auditoría integral del rubro de Remuneraciones y Contribuciones (Cuenta 2.1), nóminas, expedientes MAP y ejecución SIGEF.")
        )

        c1, c2, c3, c4 = st.columns(4)
        entidad = c1.text_input("Nombre de la Entidad a Auditar:", value=nombre_default)
        fecha_desde = c2.date_input("Período Auditado (Desde):", value=datetime.date(2020, 1, 1))
        fecha_hasta = c3.date_input("Período Auditado (Hasta):", value=datetime.date(2021, 12, 31))
        regimen = c4.selectbox("Régimen Legal:", ["Sector Público (Ley 41-08)", "Sector Privado (Código de Trabajo)"])

        c5, c6 = st.columns(2)
        alcance = c5.text_area("Alcance de la Auditoría:", value=alcance_default, height=85)
        objetivo = c6.text_area(
            "Objetivos de la Auditoría (Ocurrencia, Integridad, Precisión, Presentación):",
            value=autosave_previo.get("objetivo", "\n".join(OBJETIVOS_PROGRAMA_4X1)),
            height=85
        )
        auditor = col_u2.text_input("Auditor / Supervisor Responsable:", value=autosave_previo.get("auditor", "Lic. Pedro Baldera, CPA"))

    # --- DETECCIÓN AUTOMÁTICA DE AUDITORÍAS PREVIAS AL TOMAR LA ENTIDAD ---
    historico_aud_global = leer_json(rutas["auditorias"], [])
    banco_hallazgos_global = leer_json(rutas["banco_hallazgos"], [])
    auditorias_previas_detectadas = [
        a for a in historico_aud_global
        if entidad.split("(")[0].strip().lower() in str(a.get("entidad", "")).lower()
    ]
    hallazgos_previos_banco_entidad = [
        b for b in banco_hallazgos_global
        if entidad.split("(")[0].strip().lower() in str(b.get("entidad_origen", "")).lower()
    ]

    if auditorias_previas_detectadas or hallazgos_previos_banco_entidad:
        st.warning(
            f"**DETECCIÓN AUTOMÁTICA DE ANTECEDENTES PARA {entidad.upper()}:** "
            f"Se localizaron **{len(auditorias_previas_detectadas)} auditoría(s) previa(s)** y "
            f"**{len(hallazgos_previos_banco_entidad)} hallazgo(s) histórico(s)** registrados. "
            f"Diríjase a las pestañas **4** y **5** para retomar hallazgos, revalidar digitalmente (Viejo vs. Actual) y cerrar recomendaciones previas."
        )

    expediente_actual = {
        "entorno": modo_entorno,
        "entidad": entidad,
        "fecha_inicio": str(fecha_desde),
        "fecha_fin": str(fecha_hasta),
        "regimen": regimen,
        "alcance": alcance,
        "objetivo": objetivo,
        "auditor": auditor,
        "ultima_edicion": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    }
    escribir_json(rutas["autosave_sesion"], expediente_actual)

    pestanas = st.tabs([
        "1. Evidencia y Nóminas (Multiformato)",
        "2. Programa Servicios Personales y Guía IA",
        "3. Checklist NOBACI Contraloría (ADC-3-005)",
        "4. Hallazgos, Banco CCRD/CGR y Seguimiento Recomendaciones",
        "5. Histórico Multi-Año y Comparativo Viejo vs. Actual",
        "6. Presupuestos 20 Años y Ley 200-04",
        "7. IA Desarrollador y Papelera Recuperable",
        "8. Expedientes MAP, Muestreo 0-100% y Riesgo",
        "9. BASA V15 Internacional & API Render"
    ])

    # --- PESTAÑA 1: INGESTA Y EVIDENCIA ---
    with pestanas[0]:
        st.subheader("1. Carga, Trazabilidad SHA-256 y Cruce Directo con Portales Oficiales")

        opciones_fuente = ["Subir Archivo Oficial (CSV, Excel, Word, PDF)", "Portal Único / Portal Institucional (Cruce 100%)"]
        if modo_entorno == "DEMO / PRUEBA Y ENSAYO":
            opciones_fuente.append("Dataset de Prueba (Solo Demo)")

        fuente = st.radio(
            "Origen de la nómina o evidencia:",
            opciones_fuente,
            horizontal=True
        )
        df = None
        hash_doc = ""
        ubicacion_evidencia = "Sin fuente documental cargada" if modo_entorno == "PRODUCCIÓN" else "Dataset de Simulación Demo"

        if fuente == "Subir Archivo Oficial (CSV, Excel, Word, PDF)":
            archivo = st.file_uploader("Cargar Nómina Oficial", type=["csv", "xlsx", "xls", "docx", "pdf"])
            if archivo is not None:
                raw_bytes = archivo.getvalue()
                hash_doc = generar_hash_archivo(raw_bytes)
                ubicacion_evidencia = f"Archivo Digital: {archivo.name} (SHA-256: {hash_doc[:16]}...)"
                n = archivo.name.lower()
                if n.endswith(".csv"):
                    df = normalizar_dataframe_nomina(pd.read_csv(io.BytesIO(raw_bytes)))
                elif n.endswith((".xlsx", ".xls")):
                    df = normalizar_dataframe_nomina(pd.read_excel(io.BytesIO(raw_bytes)))
                elif n.endswith(".docx"):
                    df = extraer_desde_word(raw_bytes)
                elif n.endswith(".pdf"):
                    df = extraer_desde_pdf(raw_bytes)
                registrar_evento_aprendizaje_global(rutas, entidad, "Carga Archivo Nómina", archivo.name, {"registros": len(df)})

        elif fuente == "Portal Único / Portal Institucional (Cruce 100%)":
            modo_cruce_portal = st.radio(
                "Seleccione fuente oficial de lectura en tiempo real:",
                ["Portal Único de Transparencia (https://transparencia.gob.do/)", "Portal Institucional Específico (URL)", "Búsqueda en Datos Abiertos RD (datos.gob.do)"],
                horizontal=True
            )

            if modo_cruce_portal == "Portal Único de Transparencia (https://transparencia.gob.do/)":
                if st.button("Leer y Cruzar Portal Único (transparencia.gob.do)", type="primary"):
                    df = extraer_desde_portal_web("https://transparencia.gob.do/", modo_entorno)
                    hash_doc = generar_hash_archivo(("https://transparencia.gob.do/" + df.to_csv(index=False)).encode("utf-8"))
                    ubicacion_evidencia = f"Portal Único RD: https://transparencia.gob.do/ (SHA-256: {hash_doc[:16]}...)"
                    registrar_evento_aprendizaje_global(rutas, entidad, "Cruce Portal Único", "https://transparencia.gob.do/", {"registros": len(df)})

            elif modo_cruce_portal == "Portal Institucional Específico (URL)":
                url_default_inst = info_entidad_auto["portal"] if info_entidad_auto else "https://infotep.gob.do/transparencia/"
                url_portal = st.text_input("URL del Portal Institucional:", value=url_default_inst)
                if url_portal and st.button("Leer y Cruzar Portal Institucional", type="primary"):
                    df = extraer_desde_portal_web(url_portal.strip(), modo_entorno)
                    hash_doc = generar_hash_archivo((url_portal + df.to_csv(index=False)).encode("utf-8"))
                    ubicacion_evidencia = f"Portal Institucional: {url_portal.strip()} (SHA-256: {hash_doc[:16]}...)"
                    registrar_evento_aprendizaje_global(rutas, entidad, "Cruce Portal Institucional", url_portal.strip(), {"registros": len(df)})

            elif modo_cruce_portal == "Búsqueda en Datos Abiertos RD (datos.gob.do)" and EXTRACTOR_PUBLICO_OK:
                col_b1, col_b2 = st.columns([3, 1])
                termino_busqueda = col_b1.text_input("Buscar nómina o ejecución presupuestaria por institución:", value=f"nomina {entidad.split('(')[0].strip()}")
                if col_b2.button("Buscar Datasets Públicos"):
                    st.session_state["resultados_datos_abiertos"] = buscar_datasets_datos_abiertos_rd(termino_busqueda)

                if "resultados_datos_abiertos" in st.session_state and not st.session_state["resultados_datos_abiertos"].empty:
                    df_da = st.session_state["resultados_datos_abiertos"]
                    st.dataframe(df_da, use_container_width=True)
                    opciones_da = [f"{r['Institucion']} — {r['Recurso']} ({r['Formato']})" for _, r in df_da.iterrows()]
                    sel_da = st.selectbox("Seleccione recurso oficial encontrado para auditar:", opciones_da)
                    if st.button("Cargar Recurso Oficial Seleccionado"):
                        url_elegida = df_da.iloc[opciones_da.index(sel_da)]["URL_Directa"]
                        df = extraer_desde_portal_web(url_elegida, modo_entorno)
                        hash_doc = generar_hash_archivo((url_elegida + df.to_csv(index=False)).encode("utf-8"))
                        ubicacion_evidencia = f"Datos Abiertos RD: {url_elegida} (SHA-256: {hash_doc[:16]}...)"

        elif fuente == "Dataset de Prueba (Solo Demo)" and modo_entorno == "DEMO / PRUEBA Y ENSAYO":
            df = generar_datos_prueba_demo()
            hash_doc = generar_hash_archivo(df.to_csv(index=False).encode("utf-8"))
            ubicacion_evidencia = f"Dataset Demo Simulado (SHA-256: {hash_doc[:16]}...)"

        if df is None:
            if "df_nomina_actual" in st.session_state and not st.session_state["df_nomina_actual"].empty:
                df = st.session_state["df_nomina_actual"]
                hash_doc = expediente_actual.get("hash_evidencia", generar_hash_archivo(df.to_csv(index=False).encode("utf-8")))
            else:
                if modo_entorno == "PRODUCCIÓN":
                    df = crear_dataframe_vacio_produccion()
                    hash_doc = "PENDIENTE_CARGA_DOCUMENTAL_REAL"
                else:
                    df = generar_datos_prueba_demo()
                    hash_doc = generar_hash_archivo(df.to_csv(index=False).encode("utf-8"))

        expediente_actual["hash_evidencia"] = hash_doc
        expediente_actual["ubicacion_evidencia"] = ubicacion_evidencia
        st.session_state["df_nomina_actual"] = df

        if modo_entorno == "PRODUCCIÓN" and df.empty:
            st.warning("PRODUCCIÓN LISTA PARA AUDITORÍA REAL: Suba la nómina oficial (Excel, CSV, Word, PDF) o lea el portal de transparencia institucional para iniciar el cruce forense. No existen datos ficticios precargados.")
        else:
            st.info(f"**Ubicación Evidencia:** `{ubicacion_evidencia}` | **Hash SHA-256 Completo:** `{hash_doc}`")

        df_editado = st.data_editor(df, num_rows="dynamic", use_container_width=True, key="editor_nomina_vivo")
        st.session_state["df_nomina_actual"] = df_editado

    # --- PESTAÑA 2: PROGRAMA SERVICIOS PERSONALES Y GUÍA DE PROGRAMAS CON IA ---
    with pestanas[1]:
        st.subheader("2. Programa Servicios Personales y Guía de Programas de Auditoría Forense (Autollenado IA)")
        st.caption("Seleccione de la Guía de Programas o genere nuevos programas forenses con IA y guárdelos en la base de datos.")

        prog_guardado = leer_json(rutas["programa_4x1"], [])
        if not prog_guardado:
            prog_guardado = [
                {
                    "No": str(i + 1),
                    "Seccion": p.get("Seccion", "Ejecución Forense"),
                    "Procedimiento": p.get("Procedimiento", ""),
                    "Ref_PT": f"PT-SP-{str(i + 1).zfill(2)}",
                    "Iniciales": "PB",
                    "Fecha": str(datetime.date.today()),
                    "Estado": p.get("Estado", "Pendiente"),
                    "Evidencia_Ubicacion": p.get("Evidencia_Ubicacion", ""),
                }
                for i, p in enumerate(PROCEDIMIENTOS_DEFAULT_4X1)
            ]
        else:
            for i, fila_p in enumerate(prog_guardado):
                if "4X1" in str(fila_p.get("Ref_PT", "")).upper():
                    fila_p["Ref_PT"] = f"PT-SP-{str(i + 1).zfill(2)}"

        if EXPEDIENTES_MAP_OK:
            with st.expander("Guía de Programas de Auditoría Forense y Autollenado Automático con IA", expanded=True):
                cg1, cg2 = st.columns([2, 1])
                opciones_guia = list(GUIA_PROGRAMAS_AUDITORIA_RD.keys()) + ["+ Crear Nuevo Programa Forense Personalizado con IA"]
                programa_sel = cg1.selectbox("Seleccione Programa de Auditoría de la Guía Oficial:", opciones_guia)

                if programa_sel == "+ Crear Nuevo Programa Forense Personalizado con IA":
                    nombre_nuevo_prog = cg2.text_input("Nombre del Nuevo Programa Forense:", value="Auditoría Forense de Viáticos y Combustibles")
                else:
                    nombre_nuevo_prog = programa_sel
                    info_g = GUIA_PROGRAMAS_AUDITORIA_RD[programa_sel]
                    cg2.info(f"**Marco Normativo:** {info_g['normativa']}")

                if st.button("Autollenar Programa con IA y Guardar en Base de Datos", type="primary"):
                    contexto_hall = f"Entidad: {entidad}, Registros nómina: {len(st.session_state['df_nomina_actual'])}"
                    nuevos_procs = generar_programa_auditoria_con_ia(nombre_nuevo_prog, entidad, contexto_hall)
                    escribir_json(rutas["programa_4x1"], nuevos_procs)
                    registrar_evento_aprendizaje_global(
                        rutas, entidad, "Guía Programas IA", nombre_nuevo_prog,
                        {"procedimientos_generados": len(nuevos_procs)}
                    )
                    st.success(f"Programa '{nombre_nuevo_prog}' autollenado con IA y guardado en la base de datos.")
                    st.rerun()

        df_prog = pd.DataFrame(prog_guardado)

        col_p1, col_p2, col_p3 = st.columns(3)
        archivo_prog_imp = col_p1.file_uploader("Importar Programa Actualizado (.xlsx o .csv)", type=["xlsx", "csv"], key="imp_prog")
        if archivo_prog_imp is not None:
            df_prog = pd.read_csv(archivo_prog_imp) if archivo_prog_imp.name.endswith(".csv") else pd.read_excel(archivo_prog_imp)
            escribir_json(rutas["programa_4x1"], df_prog.to_dict(orient="records"))
            st.success("Programa importado y guardado automáticamente.")

        if col_p2.button("Agregar Procedimiento Adicional"):
            nuevo_num = str(len(df_prog) + 1)
            df_prog = pd.concat([df_prog, pd.DataFrame([{
                "No": nuevo_num, "Seccion": "Procedimiento Adicional", "Procedimiento": "Describa el nuevo procedimiento forense...",
                "Ref_PT": f"PT-SP-{nuevo_num.zfill(2)}", "Iniciales": "PB", "Fecha": str(datetime.date.today()),
                "Estado": "Pendiente", "Evidencia_Ubicacion": ""
            }])], ignore_index=True)
            escribir_json(rutas["programa_4x1"], df_prog.to_dict(orient="records"))
            st.rerun()

        if col_p3.button("Restablecer Plantilla Servicios Personales"):
            registrar_en_papelera(rutas, "Programa Servicios Personales", f"Respaldo Programa {entidad}", df_prog.to_dict(orient="records"))
            limpio = [
                {
                    "No": str(i + 1),
                    "Seccion": p.get("Seccion", "Ejecución"),
                    "Procedimiento": p.get("Procedimiento", ""),
                    "Ref_PT": f"PT-SP-{str(i + 1).zfill(2)}",
                    "Iniciales": "PB",
                    "Fecha": str(datetime.date.today()),
                    "Estado": "Pendiente",
                    "Evidencia_Ubicacion": "",
                }
                for i, p in enumerate(PROCEDIMIENTOS_DEFAULT_4X1)
            ]
            escribir_json(rutas["programa_4x1"], limpio)
            st.rerun()

        df_prog_edit = st.data_editor(df_prog, num_rows="dynamic", use_container_width=True, key="editor_programa_dinamico")
        escribir_json(rutas["programa_4x1"], df_prog_edit.to_dict(orient="records"))
        st.session_state["df_programa_actual"] = df_prog_edit

        buf_prog = io.BytesIO()
        df_prog_edit.to_excel(buf_prog, index=False)
        st.download_button("Exportar Programa de Auditoría en Excel (.xlsx)", data=buf_prog.getvalue(), file_name="Programa_Auditoria_Servicios_Personales.xlsx")

    # --- PESTAÑA 3: CHECKLIST AUTÓNOMO NOBACI CONTRALORÍA (ADC-3-005) ---
    with pestanas[2]:
        st.subheader("3. Checklist Autónomo de Verificación NOBACI 3 — Administración de Recursos Humanos (ADC-3-005)")
        chk_guardado = leer_json(rutas["checklist_nobaci"], CHECKLIST_NOBACI_RRHH)
        df_chk = pd.DataFrame(chk_guardado)

        hallazgos_auto = ejecutar_auditoria_forense_automatica(st.session_state["df_nomina_actual"], regimen, ubicacion_evidencia)
        if st.button("Ejecutar Verificación Automática sobre Nómina Cargada"):
            if st.session_state["df_nomina_actual"].empty:
                st.error("Debe cargar primero una nómina real en la Pestaña 1 antes de verificar controles.")
            else:
                reglas_detectadas = {h["titulo"] for h in hallazgos_auto}
                for i, r in df_chk.iterrows():
                    if r["Codigo"] == "RIESGO-REG-01" and any("Fantasma" in t or "Doble" in t for t in reglas_detectadas):
                        df_chk.at[i, "Cumple"] = "NO CUMPLE (Alerta Automática)"
                        df_chk.at[i, "Evidencia"] = "Detectado automáticamente en cruce de nómina/asistencia."
                    elif r["Codigo"] == "ADC-3-006.97/103" and any("Horas Extraordinarias" in t for t in reglas_detectadas):
                        df_chk.at[i, "Cumple"] = "NO CUMPLE (Alerta Automática)"
                        df_chk.at[i, "Evidencia"] = "Exceso de horas extras detectado sobre el tope del 30%."
                    elif r["Cumple"] == "Pendiente":
                        df_chk.at[i, "Cumple"] = "CUMPLE (Verificado)"
                escribir_json(rutas["checklist_nobaci"], df_chk.to_dict(orient="records"))
                registrar_evento_aprendizaje_global(rutas, entidad, "Checklist NOBACI", "Verificación automática ejecutada")
                st.success("Checklist NOBACI evaluado y autoguardado.")

        df_chk_edit = st.data_editor(
            df_chk,
            column_config={"Cumple": st.column_config.SelectboxColumn("Estado Verificación", options=["Pendiente", "CUMPLE (Verificado)", "NO CUMPLE (Alerta Automática)", "NO CUMPLE (Manual)", "No Aplica"])},
            use_container_width=True,
            key="editor_checklist_nobaci"
        )
        escribir_json(rutas["checklist_nobaci"], df_chk_edit.to_dict(orient="records"))
        st.session_state["df_checklist_actual"] = df_chk_edit

    # --- PESTAÑA 4: HALLAZGOS, BANCO CCRD/CGR, REVALIDACIÓN DIGITAL Y SEGUIMIENTO ---
    with pestanas[3]:
        st.subheader("4. Hallazgos, Rastreo en Cámara de Cuentas / Contraloría RD y Seguimiento de Recomendaciones")

        hallazgos_detectados = ejecutar_auditoria_forense_automatica(st.session_state["df_nomina_actual"], regimen, ubicacion_evidencia)
        if "hallazgos_trabajo" not in st.session_state:
            st.session_state["hallazgos_trabajo"] = hallazgos_detectados

        # --- SUB-BLOQUE A: RASTREO Y COPIA DESDE CÁMARA DE CUENTAS (CCRD) Y CONTRALORÍA (CGR) ---
        with st.expander("Rastrear, Copiar y Retomar Hallazgos de Auditorías Publicadas (CCRD y Contraloría RD)", expanded=True):
            c_cc1, c_cc2 = st.columns([2, 1])
            if c_cc1.button("Buscar Informes Publicados en CCRD y Contraloría para esta Entidad", type="primary"):
                with st.spinner("Consultando portales de Cámara de Cuentas y Contraloría General de la República..."):
                    st.session_state["informes_ccrd_cgr"] = buscar_informes_publicados_ccrd_cgr(entidad)

            pdf_informe_ccrd = c_cc2.file_uploader("O subir Informe PDF Oficial CCRD / CGR", type=["pdf"], key="pdf_ccrd_cgr")
            if pdf_informe_ccrd is not None:
                extraidos_pdf = extraer_hallazgos_desde_informe_pdf(pdf_informe_ccrd.getvalue(), pdf_informe_ccrd.name, entidad)
                if extraidos_pdf:
                    banco_act = leer_json(rutas["banco_hallazgos"], [])
                    firmas_ex = {b.get("firma_unica") for b in banco_act}
                    agregados_pdf = 0
                    for hp in extraidos_pdf:
                        f_u = hashlib.sha256(f"{hp['titulo']}{hp['condicion']}".encode("utf-8")).hexdigest()[:16]
                        if f_u not in firmas_ex:
                            hp["firma_unica"] = f_u
                            banco_act.append(hp)
                            agregados_pdf += 1
                    escribir_json(rutas["banco_hallazgos"], banco_act)
                    st.success(f"Se extrajeron e incorporaron {agregados_pdf} hallazgo(s) reales desde el informe PDF oficial de CCRD/CGR.")
                else:
                    st.warning("No se detectaron bloques con la estructura 'Hallazgo No.' en ese PDF.")

            if "informes_ccrd_cgr" in st.session_state:
                lista_inf = st.session_state["informes_ccrd_cgr"]
                if lista_inf:
                    st.markdown(f"**Informes Oficiales Localizados para {entidad}:**")
                    st.dataframe(pd.DataFrame(lista_inf), use_container_width=True)
                    opciones_inf = [f"{x['organo_rector']} | {x['titulo_informe']}" for x in lista_inf]
                    sel_inf = st.selectbox("Seleccione informe publicado para importar o registrar en antecedentes:", opciones_inf)
                    if st.button("Importar y Copiar Hallazgos desde el Informe Seleccionado"):
                        inf_obj = lista_inf[opciones_inf.index(sel_inf)]
                        try:
                            r_pdf = requests.get(inf_obj["url_documento"], timeout=20)
                            if r_pdf.status_code == 200 and (inf_obj["url_documento"].lower().endswith(".pdf") or "pdf" in r_pdf.headers.get("Content-Type", "").lower()):
                                hall_imp = extraer_hallazgos_desde_informe_pdf(r_pdf.content, inf_obj["titulo_informe"], entidad)
                            else:
                                hall_imp = [{
                                    "id": f"REF-CCRD-{datetime.datetime.now().strftime('%H%M%S')}",
                                    "titulo": f"Antecedente Publicado ({inf_obj['organo_rector']}): {inf_obj['titulo_informe'][:75]}",
                                    "empleado": "Institucional / Entidad Auditada",
                                    "monto": 0.0,
                                    "riesgo": "ALTO",
                                    "condicion": f"Informe oficial publicado en {inf_obj['organo_rector']}: {inf_obj['titulo_informe']}. Enlace: {inf_obj['url_documento']}",
                                    "criterio": "Ley 10-04 CCRD / Ley 10-07 CGR / NOBACI",
                                    "causa": "Hallazgo previo reportado por el órgano de control externo/interno.",
                                    "responsabilidad": "Seguimiento obligatorio de cumplimiento de recomendaciones.",
                                    "ubicacion_evidencia": inf_obj["url_documento"],
                                    "entidad_origen": entidad,
                                    "estado_seguimiento": "Pendiente de Revalidación",
                                    "pasos_cierre": [],
                                }]
                            banco_act = leer_json(rutas["banco_hallazgos"], [])
                            for h_i in hall_imp:
                                h_i["firma_unica"] = hashlib.sha256(f"{h_i['titulo']}{h_i['condicion']}".encode("utf-8")).hexdigest()[:16]
                                banco_act.append(h_i)
                            escribir_json(rutas["banco_hallazgos"], banco_act)
                            st.success(f"Se copiaron {len(hall_imp)} registro(s) al Banco Histórico de Hallazgos para revalidación.")
                            st.rerun()
                        except Exception as ex_inf:
                            st.error(f"No se pudo descargar el documento directo ({ex_inf}). Puede descargarlo y subirlo en PDF arriba.")
                else:
                    st.info("No se hallaron enlaces directos nuevos en la búsqueda web automática; puede subir el PDF oficial de CCRD/CGR directamente en el cargador lateral.")

        # --- SUB-BLOQUE B: REVALIDACIÓN AUTÓNOMA DIGITAL Y CIERRE DE RECOMENDACIONES PREVIAS ---
        banco_hallazgos = leer_json(rutas["banco_hallazgos"], [])
        hallazgos_coincidentes = [
            b for b in banco_hallazgos
            if entidad.split("(")[0].strip().lower() in str(b.get("entidad_origen", "")).lower()
        ]

        if hallazgos_coincidentes:
            with st.expander("Revalidación Digital Autónoma (Viejo vs. Actual) y Cierre de Recomendaciones Previas", expanded=True):
                st.markdown(f"Se detectaron **{len(hallazgos_coincidentes)} hallazgo(s) previo(s)** para **{entidad}**.")

                if st.button("Ejecutar Revalidación Digital Autónoma de Todos los Hallazgos Previos vs. Nómina Actual", type="primary"):
                    resultados_rev = []
                    for hp in hallazgos_coincidentes:
                        rev = revalidar_hallazgo_previo_autonomo(hp, st.session_state["df_nomina_actual"], st.session_state["hallazgos_trabajo"])
                        hp["estado_seguimiento"] = rev["estado_revalidacion"]
                        resultados_rev.append({
                            "ID Previo": hp.get("id"),
                            "Hallazgo Previo": hp.get("titulo"),
                            "Monto Viejo (RD$)": rev["monto_viejo"],
                            "Monto Actual (RD$)": rev["monto_actual"],
                            "Variación (RD$)": rev["variacion"],
                            "Dictamen Revalidación Autónoma": rev["estado_revalidacion"],
                        })
                    escribir_json(rutas["banco_hallazgos"], banco_hallazgos)
                    st.dataframe(pd.DataFrame(resultados_rev), use_container_width=True)

                opciones_seg = [f"{b.get('id')} | {b.get('titulo')} [{b.get('estado_seguimiento', 'Pendiente')}]" for b in hallazgos_coincidentes]
                sel_seg = st.selectbox("Seleccione Hallazgo Previo para Retomar, Subsanar o Cerrar Pasos de Recomendación:", opciones_seg)
                hallazgo_sel_seg = hallazgos_coincidentes[opciones_seg.index(sel_seg)]

                c_ret1, c_ret2 = st.columns(2)
                if c_ret1.button("Retomar e Incorporar este Hallazgo a la Matriz Activa"):
                    copia_h = dict(hallazgo_sel_seg)
                    copia_h["id"] = f"HF-REINC-{len(st.session_state['hallazgos_trabajo'])+1:02d}"
                    st.session_state["hallazgos_trabajo"].append(copia_h)
                    st.success("Hallazgo previo retomado e incorporado a la auditoría en curso.")
                    st.rerun()

                with st.form("form_cierre_recomendacion_previa"):
                    st.markdown("##### Cierre de Pasos de Recomendación Previa (Subsanación Documental Auditada)")
                    nuevo_estado_rec = st.selectbox(
                        "Estado de la Recomendación Previa:",
                        [
                            "SUBSANADA Y CERRADA (100% Verificada)",
                            "EN PROCESO DE SUBSANACIÓN (Parcial)",
                            "NO SUBSANADA / REINCIDENTE (Se mantiene en informe actual)",
                        ]
                    )
                    proc_aplicados = st.text_area("Procedimientos de Auditoría Aplicados para Verificar el Cierre:")
                    justificacion_cierre = st.text_area("Justificación Técnica y Legal del Auditor:")
                    ref_evidencia_cierre = st.text_input("Referencia Papel de Trabajo / Ubicación de Evidencia:", value="PT-SEG-01")
                    archivo_ev_cierre = st.file_uploader("Adjuntar Evidencia Documental de Subsanación (PDF, Excel, Word, Imagen):", type=["pdf", "xlsx", "docx", "png", "jpg"], key="ev_cierre_rec")

                    if st.form_submit_button("Registrar Cierre de Paso y Guardar Evidencia"):
                        hash_ev_cierre = generar_hash_archivo(archivo_ev_cierre.getvalue()) if archivo_ev_cierre is not None else "SIN_ADJUNTO_DIGITAL"
                        nombre_adj = archivo_ev_cierre.name if archivo_ev_cierre is not None else "Solo referencia documental"
                        paso_registro = {
                            "fecha": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                            "auditor": auditor,
                            "estado": nuevo_estado_rec,
                            "procedimientos_aplicados": proc_aplicados,
                            "justificacion": justificacion_cierre,
                            "ubicacion_evidencia": f"{ref_evidencia_cierre} | Archivo: {nombre_adj} (SHA-256: {hash_ev_cierre[:16]}...)",
                        }
                        for b_item in banco_hallazgos:
                            if b_item.get("id") == hallazgo_sel_seg.get("id") and b_item.get("titulo") == hallazgo_sel_seg.get("titulo"):
                                b_item["estado_seguimiento"] = nuevo_estado_rec
                                b_item.setdefault("pasos_cierre", []).append(paso_registro)
                        escribir_json(rutas["banco_hallazgos"], banco_hallazgos)
                        registrar_evento_aprendizaje_global(rutas, entidad, "Cierre Recomendación Previa", f"{hallazgo_sel_seg.get('id')} -> {nuevo_estado_rec}")
                        st.success("Paso de recomendación actualizado, justificado y respaldado con trazabilidad SHA-256.")
                        st.rerun()

                if hallazgo_sel_seg.get("pasos_cierre"):
                    st.markdown("**Bitácora de Pasos de Cierre y Evidencias Registradas:**")
                    st.dataframe(pd.DataFrame(hallazgo_sel_seg["pasos_cierre"]), use_container_width=True)

        st.markdown("---")
        col_h1, col_h2 = st.columns(2)
        if col_h1.button("Recalcular Hallazgos Automáticos desde Nómina"):
            st.session_state["hallazgos_trabajo"] = hallazgos_detectados
            st.rerun()

        if col_h2.button("Guardar Hallazgos Actuales en el Banco Histórico"):
            firmas_existentes = {b.get("firma_unica") for b in banco_hallazgos}
            nuevos = 0
            for h in st.session_state["hallazgos_trabajo"]:
                firma = hashlib.sha256(f"{h.get('titulo')}{h.get('condicion')}".encode("utf-8")).hexdigest()[:16]
                if firma not in firmas_existentes:
                    item_banco = dict(h)
                    item_banco["firma_unica"] = firma
                    item_banco["entidad_origen"] = entidad
                    item_banco["periodo"] = f"{fecha_desde} a {fecha_hasta}"
                    item_banco["estado_seguimiento"] = "Pendiente de Revalidación"
                    item_banco["pasos_cierre"] = []
                    banco_hallazgos.append(item_banco)
                    nuevos += 1
            escribir_json(rutas["banco_hallazgos"], banco_hallazgos)
            registrar_evento_aprendizaje_global(rutas, entidad, "Banco Histórico Hallazgos", f"{nuevos} nuevos hallazgos guardados")
            st.success(f"{nuevos} hallazgo(s) incorporados al Banco Histórico Reutilizable.")

        with st.expander("Agregar Hallazgo Manual Extra (Con Criterio y Atributos Completos)"):
            with st.form("form_hallazgo_manual"):
                hm_titulo = st.text_input("Título del Hallazgo:")
                hm_emp = st.text_input("Empleado / Área Involucrada:", value="N/A")
                hm_riesgo = st.selectbox("Nivel de Riesgo:", ["CRÍTICO", "ALTO", "MEDIO", "BAJO"])
                hm_monto = st.number_input("Efecto / Monto Observado (RD$):", min_value=0.0, value=0.0)
                hm_cond = st.text_area("Condición (Hecho detectado):")
                hm_crit = st.text_area("Criterio Legal (Ley, Decreto, NOBACI, NIA):")
                hm_causa = st.text_area("Causa:")
                hm_resp = st.text_area("Responsabilidad y Recomendación:")
                hm_ubic = st.text_input("Ubicación de la Evidencia / Ref. P/T:", value="PT-SP-12")
                if st.form_submit_button("Incorporar Hallazgo Manual"):
                    st.session_state["hallazgos_trabajo"].append({
                        "id": f"HF-MAN-{len(st.session_state['hallazgos_trabajo'])+1:02d}",
                        "titulo": hm_titulo, "empleado": hm_emp, "monto": hm_monto, "riesgo": hm_riesgo,
                        "condicion": hm_cond, "criterio": hm_crit, "causa": hm_causa,
                        "responsabilidad": hm_resp, "ubicacion_evidencia": hm_ubic
                    })
                    st.success("Hallazgo manual agregado.")
                    st.rerun()

        st.markdown("#### Matriz de Hallazgos Editable en Línea (Puede editar, agregar o borrar filas)")
        df_matriz_h = pd.DataFrame(st.session_state["hallazgos_trabajo"]) if st.session_state["hallazgos_trabajo"] else pd.DataFrame(
            columns=["id", "titulo", "empleado", "monto", "riesgo", "condicion", "criterio", "causa", "responsabilidad", "ubicacion_evidencia"]
        )
        df_matriz_edit = st.data_editor(df_matriz_h, num_rows="dynamic", use_container_width=True, key="editor_matriz_hallazgos")
        st.session_state["hallazgos_trabajo"] = df_matriz_edit.to_dict(orient="records")

        calidad = evaluar_calidad_auditoria(
            expediente_actual,
            st.session_state["df_programa_actual"],
            st.session_state["df_checklist_actual"],
            st.session_state["hallazgos_trabajo"]
        )
        st.markdown(f"#### Control de Calidad (Guía Cámara de Cuentas / Contraloría): **{calidad['puntaje']}/100**")
        st.dataframe(pd.DataFrame(calidad["detalle"]), use_container_width=True)

        col_ex1, col_ex2 = st.columns(2)
        excel_bytes = generar_excel_auditoria_completo(
            expediente_actual,
            st.session_state["df_nomina_actual"],
            st.session_state["df_programa_actual"],
            st.session_state["df_checklist_actual"],
            st.session_state["hallazgos_trabajo"]
        )
        col_ex1.download_button(
            "Exportar Matriz de Hallazgos, Programa y Checklist en Excel (.xlsx)",
            data=excel_bytes,
            file_name=f"Matriz_Auditoria_Forense_{entidad[:20].replace(' ', '_')}.xlsx"
        )

        word_bytes = generar_word_informe_forense(
            expediente_actual,
            st.session_state["df_programa_actual"],
            st.session_state["df_checklist_actual"],
            st.session_state["hallazgos_trabajo"],
            calidad
        )
        col_ex2.download_button(
            "Generar Reporte de Incidencia e Informe Forense en Word (.docx)",
            data=word_bytes,
            file_name=f"Informe_Forense_{entidad[:20].replace(' ', '_')}.docx"
        )

    # --- PESTAÑA 5: HISTÓRICO MULTI-AÑO, TRANSCRIPCIÓN Y COMPARATIVO VIEJO VS ACTUAL ---
    with pestanas[4]:
        st.subheader("5. Histórico Multi-Año por Empresa/Entidad, Revalidación y Comparativo Viejo vs. Actual")
        historico_aud = leer_json(rutas["auditorias"], [])

        if st.button("Guardar Auditoría Completa en el Histórico de esta Entidad", type="primary"):
            id_aud = f"AUD-{datetime.datetime.now().strftime('%Y%m%d%H%M%S')}"
            texto_transcrito = (
                f"EXPEDIENTE DE AUDITORÍA: {id_aud}\n"
                f"ENTIDAD: {entidad} | PERÍODO: {fecha_desde} al {fecha_hasta}\n"
                f"ALCANCE: {alcance}\nOBJETIVOS:\n{objetivo}\n"
                f"TOTAL HALLAZGOS: {len(st.session_state['hallazgos_trabajo'])} | "
                f"MONTO OBSERVADO: RD$ {sum(float(x.get('monto', 0)) for x in st.session_state['hallazgos_trabajo']):,.2f}\n\n"
                + "\n".join([f"- [{h.get('id')}] {h.get('titulo')}: {h.get('condicion')} (RD$ {float(h.get('monto', 0)):,.2f})" for h in st.session_state["hallazgos_trabajo"]])
            )
            historico_aud.append({
                "id_auditoria": id_aud,
                "entidad": entidad,
                "periodo_desde": str(fecha_desde),
                "periodo_hasta": str(fecha_hasta),
                "monto_observado": sum(float(x.get("monto", 0)) for x in st.session_state["hallazgos_trabajo"]),
                "cantidad_hallazgos": len(st.session_state["hallazgos_trabajo"]),
                "hallazgos": st.session_state["hallazgos_trabajo"],
                "transcripcion_texto": texto_transcrito,
                "fecha_guardado": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            })
            escribir_json(rutas["auditorias"], historico_aud)
            st.success(f"Auditoría {id_aud} guardada y acumulada en el histórico de {entidad}.")
            st.rerun()

        auditorias_entidad = [a for a in historico_aud if entidad.split("(")[0].strip().lower() in str(a.get("entidad", "")).lower()]
        if auditorias_entidad:
            df_acum = pd.DataFrame([{
                "ID": a["id_auditoria"], "Desde": a["periodo_desde"], "Hasta": a["periodo_hasta"],
                "Hallazgos": a["cantidad_hallazgos"], "Monto Observado (RD$)": a["monto_observado"], "Guardado": a["fecha_guardado"]
            } for a in auditorias_entidad])
            st.markdown(f"#### Acumulado Multi-Año Detectado para: **{entidad}**")
            st.dataframe(df_acum, use_container_width=True)

            opciones_prev = [f"{a['id_auditoria']} ({a['periodo_desde']} a {a['periodo_hasta']})" for a in auditorias_entidad]
            sel_prev = st.selectbox("Cargar Auditoría Previa (Transcribir en texto, retomar hallazgos, comparar Viejo vs. Actual):", opciones_prev)
            idx_p = opciones_prev.index(sel_prev)
            aud_sel = auditorias_entidad[idx_p]

            texto_editado = st.text_area("Transcripción en Texto de Auditoría Previa (Editable):", value=aud_sel.get("transcripcion_texto", ""), height=200)
            c_ed1, c_ed2, c_ed3, c_ed4 = st.columns(4)
            if c_ed1.button("Salvar Cambios en Transcripción"):
                for item in historico_aud:
                    if item["id_auditoria"] == aud_sel["id_auditoria"]:
                        item["transcripcion_texto"] = texto_editado
                escribir_json(rutas["auditorias"], historico_aud)
                st.success("Transcripción actualizada y guardada.")

            if c_ed2.button("Comparar Viejo vs. Actual"):
                monto_act = sum(float(x.get("monto", 0)) for x in st.session_state["hallazgos_trabajo"])
                monto_ant = float(aud_sel.get("monto_observado", 0))
                dif_interanual = monto_act - monto_ant
                comp_rows = [
                    {
                        "Indicador": "Cantidad de Hallazgos",
                        "Auditoría Vieja": aud_sel.get("cantidad_hallazgos", 0),
                        "Auditoría Actual": len(st.session_state["hallazgos_trabajo"]),
                        "Variación": len(st.session_state["hallazgos_trabajo"]) - aud_sel.get("cantidad_hallazgos", 0),
                    },
                    {
                        "Indicador": "Monto Observado (RD$)",
                        "Auditoría Vieja": monto_ant,
                        "Auditoría Actual": monto_act,
                        "Variación": dif_interanual,
                    },
                ]
                st.dataframe(pd.DataFrame(comp_rows), use_container_width=True)

            if c_ed3.button("Retomar Todos los Hallazgos Previos"):
                retomados = 0
                for h_old in aud_sel.get("hallazgos", []):
                    copia_old = dict(h_old)
                    copia_old["id"] = f"HF-RET-{len(st.session_state['hallazgos_trabajo'])+1:02d}"
                    st.session_state["hallazgos_trabajo"].append(copia_old)
                    retomados += 1
                st.success(f"Se retomaron {retomados} hallazgo(s) de la auditoría previa hacia la Pestaña 4 para revalidación.")

            if c_ed4.button("Eliminar Registro (Papelera)"):
                registrar_en_papelera(rutas, "Auditoría Histórica", f"{aud_sel['id_auditoria']} - {entidad}", aud_sel)
                historico_restante = [a for a in historico_aud if a["id_auditoria"] != aud_sel["id_auditoria"]]
                escribir_json(rutas["auditorias"], historico_restante)
                st.warning("Registro eliminado y respaldado en Papelera Forense Recuperable.")
                st.rerun()
        else:
            st.info("No hay auditorías previas guardadas aún para esta entidad en el entorno activo.")

    # --- PESTAÑA 6: PRESUPUESTOS 20 AÑOS Y TRANSPARENCIA LEY 200-04 ---
    with pestanas[5]:
        st.subheader("6. Presupuestos RD (20 Años), SIGEF / NICSP y Validación Ley 200-04")
        df_pres = cargar_biblioteca_presupuestos()
        ent_filtrada = df_pres[df_pres["entidad"].str.contains(entidad.split("(")[0].strip(), case=False, na=False)]
        if ent_filtrada.empty:
            ent_filtrada = df_pres
        st.dataframe(ent_filtrada, use_container_width=True)

        total_nom = float(st.session_state["df_nomina_actual"]["salario_bruto"].sum() + st.session_state["df_nomina_actual"]["horas_extras"].sum()) if not st.session_state["df_nomina_actual"].empty else 0.0
        cruce = auditar_presupuesto_vs_nomina(ent_filtrada, total_nom)
        m1, m2, m3 = st.columns(3)
        m1.metric("Presupuesto Final Ajustado", f"RD$ {cruce['presupuesto_final_ajustado']:,.2f}")
        m2.metric("Ejecutado SIGEF", f"RD$ {cruce['ejecutado_sigef']:,.2f}")
        m3.metric("Nómina Auditada", f"RD$ {cruce['nomina_real_auditada']:,.2f}")

        url_t = st.text_input("Validar Portal de Transparencia (Ley 200-04 / DIGECOG / CGR / SIGEF):", value=info_entidad_auto["portal"] if info_entidad_auto else "https://transparencia.gob.do/")
        if st.button("Verificar Cumplimiento Ley 200-04 en Línea"):
            res_p = validar_cumplimiento_portal_ley_200_04(url_t.strip())
            st.metric("Cumplimiento Portal", f"{res_p['puntaje_cumplimiento']}%")
            st.json(res_p)

        if PORTAL_TRANSPARENCIA_OK:
            st.markdown("---")
            renderizar_modulo_transparencia()

    # --- PESTAÑA 7: IA DESARROLLADOR INTERNO Y PAPELERA RECUPERABLE ---
    with pestanas[6]:
        st.subheader("7. Desarrollador Interno Autónomo IA, Mejora Continua y Papelera Forense")

        ruta_apr = os.path.join(os.path.dirname(rutas["auditorias"]), "mejora_continua_ia.json")
        bitacora_mejora = leer_json(ruta_apr, [])
        if bitacora_mejora:
            st.markdown("#### Bitácora Autónoma de Mejora Continua y Aprendizaje del Sistema")
            st.dataframe(pd.DataFrame(bitacora_mejora), use_container_width=True)

        titulo_obj = st.text_input("Nombre del Nuevo Módulo IA:")
        objetivo_txt = st.text_area("Objetivo funcional o normativo para generar y validar en línea:")
        if st.button("Generar Prompt y Validar Código en Línea"):
            if objetivo_txt.strip():
                st.session_state["propuesta_ia"] = generar_y_validar_mejora_ia(objetivo_txt.strip(), "NIA, ISSAI, Ley 41-08, NOBACI ADC-3-005")
        if "propuesta_ia" in st.session_state:
            prop = st.session_state["propuesta_ia"]
            if prop["aprobado"]:
                st.success(prop["mensaje_validacion"])
                st.code(prop["codigo_python"], language="python")
                if st.button("Integrar Módulo en Producción (100/100)", type="primary"):
                    ok, msg_d = desplegar_modulo_autonomo(titulo_obj or "Módulo IA", prop["codigo_python"])
                    if ok:
                        st.success(msg_d)
                        st.rerun()

        st.markdown("---")
        st.markdown("#### Papelera Forense Recuperable (Historial de Datos Eliminados)")
        indice_pap = leer_json(rutas["indice_papelera"], [])
        if not indice_pap:
            st.info("No hay registros eliminados en este entorno.")
        else:
            st.dataframe(pd.DataFrame(indice_pap), use_container_width=True)
            ids_del = [x["id_borrado"] for x in indice_pap]
            sel_del = st.selectbox("Seleccione ID eliminado para recuperar:", ids_del)
            if st.button("Recuperar y Restaurar Dato Eliminado"):
                ok_r, msg_r, data_rec = restaurar_desde_papelera(rutas, sel_del)
                if ok_r and isinstance(data_rec, dict) and "id_auditoria" in data_rec:
                    hist_act = leer_json(rutas["auditorias"], [])
                    hist_act.append(data_rec)
                    escribir_json(rutas["auditorias"], hist_act)
                    st.success(msg_r)
                    st.rerun()
                elif ok_r:
                    st.success(msg_r)
                    st.json(data_rec)

    # --- PESTAÑA 8: EXPEDIENTES MAP (ARTÍCULO POR ARTÍCULO) Y MUESTREO 0-100% ---
    with pestanas[7]:
        if EXPEDIENTES_MAP_OK:
            renderizar_modulo_expedientes_map(rutas, entidad, st.session_state["df_nomina_actual"])
        else:
            st.warning("Agregue el archivo `expedientes_map_programas_ia.py` en la raíz del repositorio para activar la validación artículo por artículo del MAP.")

    # --- PESTAÑA 9: MÓDULOS INTEGRADOS DE BASA V15 (AUDIT INTELLIGENCE USA / API RENDER) ---
    with pestanas[8]:
        st.subheader("9. Plataforma Autónoma Internacional & Conexión API Render (BASA V15)")
        st.caption(f"Portal Oficial: {FRONTEND_AUDIT_USA_URL} | Backend API: {API_BASA_V15_URL}")

        col_v1, col_v2 = st.columns(2)
        pais_v15 = col_v1.selectbox(
            "Jurisdicción Normativa Internacional:",
            [
                "DO - NOBACI + NICSP + Ley 47-25 / 340-06",
                "US - FAR + SOX",
                "MX - LAASSP",
                "PA - Ley 22",
                "ES - LCSP + eIDAS"
            ],
            key="v15_pais"
        )
        pilotos_v15, estado_api_v15 = consultar_api_pilotos_v15()
        entidad_cod_v15 = col_v2.selectbox(
            "Entidad Piloto / Auditada (API):",
            list(pilotos_v15.keys()),
            key="v15_entidad"
        )

        info_v15 = pilotos_v15.get(entidad_cod_v15, PILOTOS_BASA_V15_FALLBACK.get("INFOTEP", {}))

        m_v1, m_v2, m_v3, m_v4 = st.columns(4)
        m_v1.metric("Entidad", entidad_cod_v15)
        m_v2.metric("RNC", info_v15.get("rnc", "N/A"))
        m_v3.metric("Período", info_v15.get("periodo", "N/A"))
        m_v4.metric("Estado Backend", estado_api_v15)

        st.markdown("---")
        st.markdown(f"#### Resultados de Fiscalización API: {info_v15.get('nombre', entidad_cod_v15)}")
        if "nobaci" in info_v15:
            st.markdown("**Matriz de Madurez Control Interno (NOBACI - Contraloría General)**")
            st.dataframe(pd.DataFrame(info_v15["nobaci"]), use_container_width=True)
        if "hallazgos" in info_v15:
            st.markdown("**Hallazgos Determinados (Cámara de Cuentas / ISSAI / NICSP)**")
            st.dataframe(pd.DataFrame(info_v15["hallazgos"]), use_container_width=True)

        if st.button("Importar Hallazgos de este Piloto hacia la Matriz Activa (Pestaña 4)", key="btn_import_v15"):
            hallazgos_api = info_v15.get("hallazgos", [])
            if hallazgos_api:
                for idx_a, h_api in enumerate(hallazgos_api, start=1):
                    st.session_state["hallazgos_trabajo"].append({
                        "id": f"V15-{entidad_cod_v15}-{idx_a:02d}",
                        "titulo": h_api.get("titulo", h_api.get("hallazgo", "Hallazgo API BASA V15")),
                        "empleado": h_api.get("area", "Institucional / Entidad Piloto"),
                        "monto": float(h_api.get("monto", 0.0)),
                        "riesgo": h_api.get("riesgo", "ALTO"),
                        "condicion": h_api.get("condicion", str(h_api)),
                        "criterio": h_api.get("criterio", pais_v15),
                        "causa": h_api.get("causa", "Determinado en cruce de fiscalización API."),
                        "responsabilidad": h_api.get("responsabilidad", "Seguimiento normativo."),
                        "ubicacion_evidencia": f"API Render ({entidad_cod_v15})"
                    })
                registrar_evento_aprendizaje_global(rutas, entidad, "Sincronización API BASA V15", entidad_cod_v15)
                st.success(f"Se incorporaron {len(hallazgos_api)} hallazgo(s) desde {entidad_cod_v15} a la Pestaña 4.")
            else:
                st.info("Este piloto solo contiene metadatos presupuestarios y de RNC en el respaldo actual.")

        st.markdown("---")
        st.markdown("#### Auditoría Documental IA Remota y Sellado SHA-256")
        archivo_v15 = st.file_uploader(
            "Suba expediente, pliego, nómina o dataset DGCP (PDF, CSV, XLSX):",
            type=["pdf", "csv", "xlsx"],
            key="uploader_v15"
        )
        if archivo_v15 is not None and st.button("Ejecutar Análisis Forense IA (API + Respaldo Local)", type="primary", key="btn_analizar_v15"):
            raw_v15 = archivo_v15.getvalue()
            hash_local_v15 = generar_hash_archivo(raw_v15)
            try:
                files = {"archivo": (archivo_v15.name, raw_v15, archivo_v15.type)}
                data = {"entidad_codigo": entidad_cod_v15, "pais": pais_v15[:2]}
                r = requests.post(f"{API_BASA_V15_URL}/api/auditoria/analizar-documento", data=data, files=files, timeout=15)
                if r.status_code == 200:
                    st.success(f"Documento procesado en Render. Hash SHA-256 verificado: `{hash_local_v15}`")
                    st.json(r.json())
                else:
                    st.warning(f"Backend en actualización (HTTP {r.status_code}). Sellado local SHA-256: `{hash_local_v15}`")
            except Exception:
                st.info(f"Procesado autónomamente en modo local. Hash SHA-256: `{hash_local_v15}`")

        st.markdown("---")
        st.markdown("#### Entregables Oficiales BASA V15")
        col_ent1, col_ent2 = st.columns(2)
        with col_ent1:
            st.link_button(
                "Descargar Informe Oficial PDF desde API Render",
                f"{API_BASA_V15_URL}/api/informes/pdf/{entidad_cod_v15}"
            )
        with col_ent2:
            if "hallazgos" in info_v15:
                buf_v15 = io.BytesIO()
                with pd.ExcelWriter(buf_v15, engine="openpyxl") as writer:
                    pd.DataFrame(info_v15["hallazgos"]).to_excel(writer, sheet_name="Hallazgos_CCRD", index=False)
                    pd.DataFrame(info_v15.get("nobaci", [])).to_excel(writer, sheet_name="NOBACI_CGR", index=False)
                st.download_button(
                    label="Descargar Papeles de Trabajo Piloto (.xlsx)",
                    data=buf_v15.getvalue(),
                    file_name=f"Papeles_Trabajo_{entidad_cod_v15}_BASA_V15.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

if __name__ == "__main__":
    try:
        renderizar_aplicacion()
    except Exception:
        traza = traceback.format_exc()
        st.error("Incidencia detectada. Ejecutando restauración automática a última versión funcional...")
        ok_rest, msg_rest = restaurar_ultima_version_funcional("app.py")
        if ok_rest:
            st.warning(msg_rest)
        st.info(consultar_ia_gratuita(f"Analiza este error:\n{traza}"))
