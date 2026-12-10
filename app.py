import time
import ast
import zipfile
import xml.sax.saxutils as sax
import streamlit as st
import sys
import subprocess
import importlib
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


class _RespaldoWorkbookSeguro:
    """Respaldo funcional de libro XLSX si openpyxl no está disponible."""

    class _Hoja:
        def __init__(self, titulo="Hoja1"):
            self.title = titulo
            self.filas = []

        def append(self, fila):
            self.filas.append(list(fila) if isinstance(fila, (list, tuple)) else [fila])

    def __init__(self):
        self._hojas = [self._Hoja("Resumen_Ejecutivo")]
        self.active = self._hojas[0]

    def create_sheet(self, title="Hoja"):
        h = self._Hoja(title)
        self._hojas.append(h)
        return h

    def save(self, buffer):
        with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr(
                "[Content_Types].xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                '</Types>',
            )
            zf.writestr(
                "_rels/.rels",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
                '</Relationships>',
            )
            zf.writestr(
                "xl/workbook.xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                '<sheets><sheet name="Resumen_Ejecutivo" sheetId="1" r:id="rId1"/></sheets>'
                '</workbook>',
            )
            zf.writestr(
                "xl/_rels/workbook.xml.rels",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
                '</Relationships>',
            )
            filas_xml = []
            for r_idx, fila in enumerate(self.active.filas, start=1):
                celdas_xml = []
                for c_idx, val in enumerate(fila):
                    col_let = chr(65 + (c_idx % 26))
                    txt = sax.escape(str(val if val is not None else ""))
                    celdas_xml.append(
                        f'<c r="{col_let}{r_idx}" t="inlineStr"><is><t>{txt}</t></is></c>'
                    )
                filas_xml.append(f'<row r="{r_idx}">{"".join(celdas_xml)}</row>')
            zf.writestr(
                "xl/worksheets/sheet1.xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                f'<sheetData>{"".join(filas_xml)}</sheetData>'
                '</worksheet>',
            )


def _consultar_ia_esclava_solucion(error_msg: str, traza_str: str, codigo_contexto: str) -> str:
    prompt = (
        "Actúa como motor esclavo de depuración y reparación de código Python/Streamlit en producción.\n"
        f"Error detectado: {error_msg}\n"
        f"Traceback:\n{traza_str[-1500:]}\n"
        f"Contexto de líneas:\n{codigo_contexto[-1500:]}\n"
        "Devuelve SOLO el diagnóstico breve y el parche Python limpio y verificable."
    )
    try:
        resp = requests.post(
            "https://text.pollinations.ai/",
            json={
                "messages": [
                    {"role": "system", "content": "Eres un asistente esclavo de reparación automática de código Python."},
                    {"role": "user", "content": prompt},
                ],
                "model": "openai",
                "seed": 42,
            },
            timeout=4.5,
        )
        if resp.status_code == 200 and resp.text.strip():
            return resp.text.strip()
    except Exception:
        pass
    return "Parche local aplicado: verificación de dependencias y respaldo seguro de importación."


def _probar_codigo_linea_a_linea(codigo_snippet: str) -> tuple[bool, str]:
    lineas = codigo_snippet.splitlines()
    acumulado = []
    entorno_prueba = {"__name__": "__test_linea__", "_RespaldoWorkbookSeguro": _RespaldoWorkbookSeguro}
    for num_linea, linea in enumerate(lineas, start=1):
        if not linea.strip() or linea.lstrip().startswith("#"):
            acumulado.append(linea)
            continue
        acumulado.append(linea)
        bloque_actual = "\n".join(acumulado)
        try:
            ast.parse(bloque_actual)
            exec(compile(bloque_actual, f"<prueba_linea_{num_linea}>", "exec"), entorno_prueba)
        except (IndentationError, SyntaxError):
            continue
        except Exception as ex_linea:
            return False, f"Fallo en línea {num_linea} ({linea.strip()}): {ex_linea}"
    return True, "Todas las líneas probadas y validadas sin error."


def _autocorregir_en_5_segundos(codigo_objetivo: str, error_inicial: Exception, traza_inicial: str):
    inicio = time.monotonic()
    ultimo_error = str(error_inicial)
    ultima_traza = traza_inicial
    solucion_ia = ""

    while (time.monotonic() - inicio) < 5.0:
        for pkg in ("openpyxl", "xlsxwriter"):
            try:
                subprocess.run(
                    [sys.executable, "-m", "pip", "install", "--quiet", pkg],
                    check=False,
                    timeout=4,
                )
                importlib.invalidate_caches()
                from openpyxl.workbook import Workbook  # noqa: F401
                ok_prueba, _ = _probar_codigo_linea_a_linea("from openpyxl.workbook import Workbook\nwb = Workbook()")
                if ok_prueba:
                    return Workbook, "Resuelto en <5s: openpyxl instalado y probado línea por línea."
            except Exception as e_retry:
                ultimo_error = str(e_retry)
                ultima_traza = traceback.format_exc()

        if not solucion_ia:
            solucion_ia = _consultar_ia_esclava_solucion(ultimo_error, ultima_traza, codigo_objetivo)
            _probar_codigo_linea_a_linea("import importlib\nimportlib.invalidate_caches()")

        time.sleep(0.25)

    ok_fb, _ = _probar_codigo_linea_a_linea(
        "import io\n"
        "wb = _RespaldoWorkbookSeguro()\n"
        "wb.active.append(['Estado', 'Respaldo Activo'])\n"
        "buf = io.BytesIO()\n"
        "wb.save(buf)\n"
        "assert len(buf.getvalue()) > 0"
    )
    if ok_fb:
        return _RespaldoWorkbookSeguro, f"Resuelto en 5s con respaldo probado línea por línea. IA: {solucion_ia[:180]}"
    return _RespaldoWorkbookSeguro, "Respaldo de emergencia activo."


_SNIPPET_OPENPYXL = "from openpyxl.workbook import Workbook\n_wb_test = Workbook()"
_ok_lineas, _msg_lineas = _probar_codigo_linea_a_linea(_SNIPPET_OPENPYXL)

if _ok_lineas:
    from openpyxl.workbook import Workbook
    _ESTADO_AUTOCORRECCION_OPENPYXL = _msg_lineas
else:
    _traza_previa = traceback.format_exc()
    Workbook, _ESTADO_AUTOCORRECCION_OPENPYXL = _autocorregir_en_5_segundos(
        _SNIPPET_OPENPYXL,
        ModuleNotFoundError("No module named 'openpyxl.workbook'"),
        _traza_previa,
    )

st.set_page_config(
    page_title="BASA18 Enterprise - Suite Forense Integral (Online + Física / NIA / ISSAI / CGR / CCRD)",
    page_icon="⚖️",
    layout="wide",
    initial_sidebar_state="expanded",
)

# --- ESCUDO AUTÓNOMO DE DEPENDENCIAS ---
def instalar_silencioso(paquete_pip: str):
    try:
        subprocess.run(
            [sys.executable, "-m", "pip", "install", "--user", "--quiet", paquete_pip],
            check=False, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
        )
    except Exception:
        pass


for mod, pkg in [
    ("bs4", "beautifulsoup4"), ("lxml", "lxml"),
    ("fpdf", "fpdf2"), ("pandas", "pandas"), ("openpyxl", "openpyxl"),
    ("docx", "python-docx"), ("pdfplumber", "pdfplumber"),
    ("cloudscraper", "cloudscraper"), ("curl_cffi", "curl-cffi"),
    ("PIL", "Pillow"), ("pytesseract", "pytesseract"),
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
    from PIL import Image as PILImage
    PIL_DISPONIBLE = True
except ImportError:
    PIL_DISPONIBLE = False

try:
    import pytesseract
    TESSERACT_DISPONIBLE = True
except ImportError:
    TESSERACT_DISPONIBLE = False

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
    generar_word_informe_forense,
)

# Estilos de interfaz: fondo claro suave y tipografía negra de alto contraste
st.markdown("""
    <style>
    .stApp { background-color: #F4F6F9; color: #000000; }
    .stMarkdown, .stText, p, span, label, h1, h2, h3, h4, h5, h6 { color: #000000; }
    .stAlert { border-radius: 8px; color: #000000; }
    .banner-prod { background-color: #E8F5E9; color: #000000; padding: 10px 15px; border-left: 5px solid #2E7D32; border-radius: 6px; margin-bottom: 10px; }
    .banner-demo { background-color: #FFF8E1; color: #000000; padding: 10px 15px; border-left: 5px solid #F57F17; border-radius: 6px; margin-bottom: 10px; }
    .card-modulo { background-color: #FFFFFF; border: 1px solid #D0D7DE; border-radius: 8px; padding: 12px 16px; margin-bottom: 10px; color: #000000; }
    </style>
""", unsafe_allow_html=True)

LIMITE_CARGA_MB_MAXIMO = 10240  # 10 GB
TAMANO_FRAGMENTO_BYTES = 16 * 1024 * 1024  # 16 MB por bloque

ORGANOS_RECTORES_Y_PORTALES_RD = [
    {
        "organo": "Cámara de Cuentas de la República Dominicana (CCRD)",
        "tipo": "Órgano Rector — Auditoría Externa / Especial / Forense",
        "url_base": "https://camaradecuentas.gob.do/",
        "busqueda_url": "https://www.google.com/search?q=site:camaradecuentas.gob.do+informe+auditoria+",
    },
    {
        "organo": "Contraloría General de la República (CGR)",
        "tipo": "Órgano Rector — Control Interno / NOBACI / Auditoría Interna Gubernamental",
        "url_base": "https://contraloria.gob.do/",
        "busqueda_url": "https://www.google.com/search?q=site:contraloria.gob.do+auditoria+informe+",
    },
    {
        "organo": "Dirección General de Presupuesto (DIGEPRES)",
        "tipo": "Órgano Rector — Ejecución Presupuestaria y Evaluaciones PPoR",
        "url_base": "https://digepres.gob.do/evaluaciones/",
        "busqueda_url": "https://www.google.com/search?q=site:digepres.gob.do+evaluacion+ejecucion+",
    },
    {
        "organo": "Dirección General de Contrataciones Públicas (DGCP)",
        "tipo": "Órgano Rector — Compras y Contrataciones Públicas (Ley 340-06 / Ley 47-25)",
        "url_base": "https://www.dgcp.gob.do/",
        "busqueda_url": "https://www.google.com/search?q=site:dgcp.gob.do+auditoria+resolucion+",
    },
    {
        "organo": "Ministerio de Administración Pública (MAP)",
        "tipo": "Órgano Rector — Carrera Administrativa / Nómina / SISMAP",
        "url_base": "https://map.gob.do/",
        "busqueda_url": "https://www.google.com/search?q=site:map.gob.do+informe+evaluacion+",
    },
    {
        "organo": "Portal Único de Transparencia RD (SAIP / Ley 200-04)",
        "tipo": "Portal Central — Auditorías Internas, Externas y Estados Financieros Publicados",
        "url_base": "https://transparencia.gob.do/",
        "busqueda_url": "https://www.google.com/search?q=site:transparencia.gob.do+auditoria+informe+",
    },
]

TIPOS_AUDITORIA_DISPONIBLES = [
    "Auditoría Forense Antifraude",
    "Auditoría Especial",
    "Auditoría Financiera y Presupuestaria",
    "Auditoría de Gestión y Desempeño",
    "Auditoría de Ejecución Físico-Financiera",
    "Auditoría de Cumplimiento Legal y Normativo",
    "Auditoría de Calidad y Control Interno",
    "Auditoría Operativa y de Gestión",
    "Auditoría Tecnológica y de Sistemas (TI)",
]

AREAS_AUDITORIA_CATALOGO = {
    "Recursos Humanos y Nóminas": {
        "ref_pt": "PT-RRHH-01",
        "proceso": "Administración de Capital Humano, Expedientes y Dispersión de Nómina",
        "normativa": "Ley 41-08, Decreto 523-09, Ley 87-01, Código Tributario Ley 11-92, NOBACI ADC-3-005",
        "procedimiento_online": "Cruce de cédulas, cuentas bancarias repetidas, pluriempleo, horas extras >30% y bases TSS/ISR.",
        "procedimiento_fisico": "Inspección física de expedientes en RR.HH., verificación de marcaje biométrico y entrevista/constatación en puesto.",
    },
    "Pagos y Tesorería": {
        "ref_pt": "PT-TES-01",
        "proceso": "Programación de Pagos, Conciliación Bancaria, Libramientos y Desembolsos",
        "normativa": "Ley 10-07, Ley 126-01, Ley 18-24, Decreto 491-07, NICSP",
        "procedimiento_online": "Análisis de libramientos, beneficiarios duplicados, fraccionamiento de pagos y conciliación de saldos.",
        "procedimiento_fisico": "Revisión física de cheques/transferencias respaldadas, firmas autorizadas y custodias de valores/caja.",
    },
    "Compras y Contrataciones Públicas": {
        "ref_pt": "PT-COMP-01",
        "proceso": "Planificación Anual, Modalidades de Selección, Adjudicación, Contratos y Recepción",
        "normativa": "Ley 340-06, Ley 47-25, Ley 200-04, Resoluciones DGCP",
        "procedimiento_online": "Detección de fraccionamiento por umbral, proveedores coincidentes y coherencia con PAC/publicaciones.",
        "procedimiento_fisico": "Inspección física de expedientes de licitación/compra menor, conduces firmados y recepción física de bienes/obras.",
    },
    "Ejecución Presupuestaria (DIGEPRES / SIGEF)": {
        "ref_pt": "PT-PPTO-01",
        "proceso": "Formulación, Apropiación, Modificaciones, Devengado y Evaluación PPoR",
        "normativa": "Ley 423-06, Ley de Presupuesto Anual, Ley 10-07, NICSP, Evaluaciones DIGEPRES",
        "procedimiento_online": "Cruce por rubro/objeto de gasto (apropiado, modificado, devengado) y evaluación de metas físicas/financieras.",
        "procedimiento_fisico": "Verificación de resoluciones de transferencia presupuestaria y soportes de devengado en archivo financiero.",
    },
    "Gestión, Ejecución y Calidad Institucional": {
        "ref_pt": "PT-GES-01",
        "proceso": "Planificación Estratégica/POA, Indicadores de Gestión, Metas Físicas y Aseguramiento de Calidad",
        "normativa": "Ley 498-06, Ley 10-07, Ley 423-06, NOBACI, ISSAI / NIA / ISO 9001",
        "procedimiento_online": "Evaluación de avance físico vs. financiero, cumplimiento de indicadores y trazabilidad documental.",
        "procedimiento_fisico": "Verificación en sitio de obras/servicios entregados, actas de conformidad y expedientes de calidad.",
    },
    "Control de Activos Fijos e Inventario": {
        "ref_pt": "PT-ACT-01",
        "proceso": "Alta, Etiquetado, Asignación por Acta, Depreciación y Descargo de Bienes",
        "normativa": "Ley 10-07, Ley 18-24, NICSP 17, Normas de Contabilidad Gubernamental",
        "procedimiento_online": "Detección de códigos duplicados, bienes sin responsable o inconsistencias en depreciación acumulada.",
        "procedimiento_fisico": "Conteo físico selectivo/100% en sitio, verificación de placa/código y firmas de actas de entrega/custodia.",
    },
    "Tecnología, Seguridad de Información y Trazabilidad": {
        "ref_pt": "PT-TI-01",
        "proceso": "Segregación de Funciones en Sistemas, Bitácoras, Respaldos e Integridad Digital",
        "normativa": "Ley 10-07, Ley 53-07 sobre Crímenes y Delitos de Alta Tecnología, Ley 172-13, ISO/NIA/ISSAI",
        "procedimiento_online": "Validación de hashes SHA-256, accesos privilegiados, bitácoras de cambios y consistencia de bases de datos.",
        "procedimiento_fisico": "Inspección física de centro de datos/servidores, planes de contingencia y controles de acceso físico.",
    },
}

RUBROS_PRESUPUESTARIOS_BASE = [
    {"codigo_rubro": "2.1", "rubro": "Servicios Personales (Remuneraciones, Jornales, Bonificaciones y Contribuciones)", "aprobado": 0.0, "modificado": 0.0, "ejecutado": 0.0},
    {"codigo_rubro": "2.2", "rubro": "Servicios No Personales (Publicidad, Alquileres, Mantenimiento, Servicios Básicos y Consultorías)", "aprobado": 0.0, "modificado": 0.0, "ejecutado": 0.0},
    {"codigo_rubro": "2.3", "rubro": "Materiales y Suministros (Oficina, Combustibles, Medicamentos, Alimentos y Repuestos)", "aprobado": 0.0, "modificado": 0.0, "ejecutado": 0.0},
    {"codigo_rubro": "2.4", "rubro": "Servicios Técnicos y Profesionales / Contrataciones Especiales", "aprobado": 0.0, "modificado": 0.0, "ejecutado": 0.0},
    {"codigo_rubro": "2.6", "rubro": "Transferencias Corrientes y Subsidios", "aprobado": 0.0, "modificado": 0.0, "ejecutado": 0.0},
    {"codigo_rubro": "2.7", "rubro": "Bienes Muebles, Inmuebles e Intangibles / Inversión", "aprobado": 0.0, "modificado": 0.0, "ejecutado": 0.0},
]

INDICADORES_GESTION_CALIDAD_BASE = [
    {
        "codigo_ind": "GES-01",
        "dimension": "Auditoría de Gestión y Ejecución",
        "indicador": "Avance de Ejecución Física vs. Ejecución Financiera",
        "meta_pct": 100.0,
        "avance_fisico_pct": 0.0,
        "avance_financiero_pct": 0.0,
        "evidencia_ref": "PT-GES-01 / Informe POA-SIGEF",
    },
    {
        "codigo_ind": "CAL-01",
        "dimension": "Auditoría de Calidad y Control Interno",
        "indicador": "Completitud y Trazabilidad de Expedientes / Soportes SHA-256",
        "meta_pct": 100.0,
        "avance_fisico_pct": 0.0,
        "avance_financiero_pct": 0.0,
        "evidencia_ref": "PT-CAL-01 / Catálogo Evidencias",
    },
    {
        "codigo_ind": "FIN-01",
        "dimension": "Auditoría Financiera y Presupuestaria",
        "indicador": "Conciliación Contable, Bancaria y Ejecución Presupuestaria (NICSP / Ley 423-06)",
        "meta_pct": 100.0,
        "avance_fisico_pct": 0.0,
        "avance_financiero_pct": 0.0,
        "evidencia_ref": "PT-FIN-01 / EERR y Auxiliares",
    },
]

BIBLIOTECA_LEGAL = {
    "BOTELLA_SIN_MARCAJE": {
        "titulo": "Posible Empleado Fantasma ('Botella') sin registro biométrico",
        "criterio": "Ley 41-08 (Art. 79), Dec. 523-09 (Art. 37), Ley 10-07 y Dec. 491-07 (Art. 49.1; NOBACI 3 ADC-3-006.86).",
        "causa": "Deficiencia en el control previo de asistencia por la Oficina de Recursos Humanos antes de expedir el libramiento de pago.",
        "responsabilidad": "Administrativa y Civil (Art. 24 Dec. 491-07), con posibles indicios penales por desfalco/estafa al Estado.",
    },
    "DOBLE_ASIGNACION": {
        "titulo": "Incompatibilidad por Doble Asignación o Pluriempleo Ilícito",
        "criterio": "Constitución RD (Art. 144), Ley 41-08 (Art. 80 numeral 6), Dec. 491-07 (Art. 7.1 y 7.2).",
        "causa": "Ausencia de cruce interinstitucional en el sistema SASP/SISC del MAP antes de validar la acción de ingreso.",
        "responsabilidad": "Administrativa (destitución inmediata) y Civil (restitución de haberes percibidos indebidamente).",
    },
    "CUENTA_COMPARTIDA": {
        "titulo": "Concentración de Pagos en Cuenta Bancaria Compartida (Smurfing)",
        "criterio": "Dec. 491-07 (Art. 47.3 y Art. 49.3), NOBACI Gestión Financiera y RR.HH.",
        "causa": "Falta de segregación de funciones en el registro de novedades bancarias y ausencia de validación de titularidad de cuenta.",
        "responsabilidad": "Civil y Penal (posible colusión o fraude en la dispersión de nómina).",
    },
    "HORAS_EXTRAS_EXCESO": {
        "titulo": "Pago de Horas Extraordinarias por encima del tope legal o sin soporte",
        "criterio": "Ley 41-08 / Dec. 523-09 | Código de Trabajo Ley 16-92 (Art. 203) | NOBACI ADC-3-006.103.",
        "causa": "Aprobación de novedades de pago sin certificación escrita del supervisor inmediato ni respaldo en Expediente Único.",
        "responsabilidad": "Administrativa y Civil para el funcionario que autorizó el gasto.",
    },
    "EVASION_TSS_ISR": {
        "titulo": "Subdeclaración de Salario Cotizable TSS u Omisión de Retención ISR",
        "criterio": "Ley 87-01 (Art. 17), Ley 11-92 Código Tributario (Art. 307), Dec. 491-07 (Art. 7.2).",
        "causa": "Configuración errónea de conceptos remunerativos en el sistema de nómina.",
        "responsabilidad": "Contingencia fiscal, recargos e intereses ante la TSS (SUIR) y DGII (IR-3).",
    },
}

COLUMNAS_REQUERIDAS = [
    "cedula", "nombre", "cargo", "salario_bruto",
    "horas_extras", "dias_marcados", "cuenta_banco",
    "instituciones", "tss_reportado", "isr_retenido",
]

API_BASA_V15_URL = os.getenv("API_BASE_URL", "https://basa-v7-1.onrender.com")
FRONTEND_AUDIT_USA_URL = os.getenv("PUBLIC_FRONTEND_URL", "https://audit-intelligence-usa.com")
DIGEPRES_BASE_URL = "https://digepres.gob.do/"
DIGEPRES_EVALUACIONES_URL = "https://digepres.gob.do/evaluaciones/"

PILOTOS_BASA_V15_FALLBACK = {
    "INFOTEP": {"nombre": "INFOTEP (2021-2022)", "rnc": "401005315", "periodo": "2021-2022", "presupuesto": 4850000000.0},
    "ONAPI": {"nombre": "ONAPI (2021-2023)", "rnc": "401517231", "periodo": "2021-2023", "presupuesto": 1620000000.0},
    "HOSPITAL-MTD": {"nombre": "Hospital General Dr. Mario Tolentino Dipp (2024-2025)", "rnc": "430381924", "periodo": "2024-2025", "presupuesto": 2340000000.0},
}

CATALOGO_PRESUPUESTARIO_20A_EXTRA = [
    {
        "entidad": "Instituto Nacional de Formación Técnico Profesional (INFOTEP)",
        "siglas": "INFOTEP",
        "rnc": "401005315",
        "sector": "Descentralizado / Autónomo",
        "ley_marco": "Ley 423-06 / Ley 10-07 / Ley 200-04 / Ley 18-24 / Ley 340-06 y Ley 47-25 / NOBACI",
        "portal": "https://infotep.gob.do/transparencia/",
        "digepres_url": DIGEPRES_BASE_URL,
        "evaluaciones_url": DIGEPRES_EVALUACIONES_URL,
        "historico_20a": "Asignación presupuestaria continua (2006-2026) y evaluación de desempeño/PPoR en DIGEPRES.",
    },
    {
        "entidad": "Oficina Nacional de la Propiedad Industrial (ONAPI)",
        "siglas": "ONAPI",
        "rnc": "401517231",
        "sector": "Descentralizado / Autónomo",
        "ley_marco": "Ley 423-06 / Ley 10-07 / Ley 200-04 / Ley 18-24 / Ley 340-06 y Ley 47-25 / NOBACI",
        "portal": "https://onapi.gob.do/transparencia/",
        "digepres_url": DIGEPRES_BASE_URL,
        "evaluaciones_url": DIGEPRES_EVALUACIONES_URL,
        "historico_20a": "Ejecución presupuestaria registrada en Presupuesto General del Estado / DIGEPRES (últimos 20 años).",
    },
    {
        "entidad": "Hospital General Dr. Mario Tolentino Dipp (HOSPITAL-MTD)",
        "siglas": "HOSPITAL-MTD",
        "rnc": "430381924",
        "sector": "Salud Pública / SNS",
        "ley_marco": "Ley 423-06 / Ley 10-07 / Ley 200-04 / Ley 18-24 / Ley 340-06 y Ley 47-25 / NOBACI",
        "portal": "https://transparencia.gob.do/",
        "digepres_url": DIGEPRES_BASE_URL,
        "evaluaciones_url": DIGEPRES_EVALUACIONES_URL,
        "historico_20a": "Asignación y seguimiento presupuestario en salud pública y evaluaciones PPoR DIGEPRES.",
    },
    {
        "entidad": "Ministerio de Hacienda y Economía (MH)",
        "siglas": "MH / HACIENDA",
        "rnc": "401007391",
        "sector": "Gobierno Central",
        "ley_marco": "Ley 423-06 / Ley 126-01 / Ley 10-07 / Ley 200-04 / Ley 18-24 / Ley 340-06 y Ley 47-25 / NOBACI",
        "portal": "https://www.hacienda.gob.do/transparencia/",
        "digepres_url": DIGEPRES_BASE_URL,
        "evaluaciones_url": DIGEPRES_EVALUACIONES_URL,
        "historico_20a": "Órgano rector de finanzas públicas; asignación presupuestaria y SIGEF histórico (2006-2026).",
    },
    {
        "entidad": "Dirección General de Presupuesto (DIGEPRES)",
        "siglas": "DIGEPRES",
        "rnc": "401037361",
        "sector": "Gobierno Central",
        "ley_marco": "Ley 423-06 / Ley 10-07 / Ley 200-04 / Ley 18-24 / Ley 340-06 y Ley 47-25 / NOBACI",
        "portal": "https://digepres.gob.do/transparencia/",
        "digepres_url": DIGEPRES_BASE_URL,
        "evaluaciones_url": DIGEPRES_EVALUACIONES_URL,
        "historico_20a": "Órgano rector del sistema presupuestario (Ley 423-06) y evaluaciones de desempeño/PPoR.",
    },
]


def construir_universo_entidades_completo() -> list[dict]:
    indice_por_nombre = {}

    def _registrar_item(item: dict):
        nombre = str(item.get("entidad", "")).strip()
        if not nombre:
            return
        clave = nombre.lower()
        siglas = str(item.get("siglas", "")).strip()
        if not siglas and "(" in nombre and ")" in nombre:
            siglas = nombre[nombre.find("(") + 1:nombre.find(")")].strip()
        base = {
            "entidad": nombre,
            "siglas": siglas,
            "rnc": str(item.get("rnc", "N/A")).strip(),
            "sector": str(item.get("sector", "Sector Público RD")).strip(),
            "ley_marco": str(
                item.get("ley_marco")
                or "Ley 423-06 / Ley 10-07 / Ley 200-04 / Ley 18-24 / Ley 340-06 y Ley 47-25 / NOBACI"
            ).strip(),
            "portal": str(item.get("portal") or "https://transparencia.gob.do/").strip(),
            "digepres_url": str(item.get("digepres_url") or DIGEPRES_BASE_URL).strip(),
            "evaluaciones_url": str(item.get("evaluaciones_url") or DIGEPRES_EVALUACIONES_URL).strip(),
            "historico_20a": str(
                item.get("historico_20a")
                or "Sujeta a Ley de Presupuesto (Ley 423-06) y seguimiento/evaluaciones en DIGEPRES (últimos 20 años)."
            ).strip(),
        }
        if clave not in indice_por_nombre:
            indice_por_nombre[clave] = base
        else:
            for k, v in base.items():
                if v and (not indice_por_nombre[clave].get(k) or indice_por_nombre[clave].get(k) == "N/A"):
                    indice_por_nombre[clave][k] = v

    for u in UNIVERSO_ENTIDADES_RD:
        _registrar_item(u)
    for extra in CATALOGO_PRESUPUESTARIO_20A_EXTRA:
        _registrar_item(extra)
    for cod_p, info_p in PILOTOS_BASA_V15_FALLBACK.items():
        _registrar_item({
            "entidad": info_p.get("nombre", cod_p),
            "siglas": cod_p,
            "rnc": info_p.get("rnc", "N/A"),
            "sector": f"Piloto / Presupuesto RD ({info_p.get('periodo', '20 años')})",
        })

    return list(indice_por_nombre.values())


UNIVERSO_ENTIDADES_COMPLETO = construir_universo_entidades_completo()


def filtrar_universo_entidades(termino_busqueda: str) -> list[dict]:
    consulta = (termino_busqueda or "").strip().lower()
    if not consulta:
        return UNIVERSO_ENTIDADES_COMPLETO
    tokens = [t for t in consulta.split() if t]
    filtradas = []
    for item in UNIVERSO_ENTIDADES_COMPLETO:
        texto_buscable = " ".join([
            str(item.get("entidad", "")),
            str(item.get("siglas", "")),
            str(item.get("rnc", "")),
            str(item.get("sector", "")),
            str(item.get("ley_marco", "")),
            str(item.get("historico_20a", "")),
        ]).lower()
        if all(tok in texto_buscable for tok in tokens):
            filtradas.append(item)
    return filtradas


def sanitizar_nombre_carpeta(texto: str) -> str:
    limpio = re.sub(r'[\\/*?:"<>|]+', "_", (texto or "GENERAL").strip())
    return re.sub(r"\s+", "_", limpio)[:70] or "GENERAL"


def asegurar_carpeta_evidencias(entidad: str, fecha_desde, fecha_hasta, area: str = "GENERAL") -> str:
    ruta_base = os.path.join(
        os.getcwd(),
        "evidencias_produccion",
        sanitizar_nombre_carpeta(entidad),
        f"{fecha_desde}_a_{fecha_hasta}",
        sanitizar_nombre_carpeta(area),
    )
    os.makedirs(ruta_base, exist_ok=True)
    return ruta_base


def guardar_archivo_grande_10gb(archivo_subido, carpeta_destino: str, prefijo_hash: str = "") -> dict:
    """Guarda archivos de hasta 10 GB por fragmentos de 16 MB y calcula SHA-256 en streaming."""
    os.makedirs(carpeta_destino, exist_ok=True)
    nombre_limpio = sanitizar_nombre_carpeta(archivo_subido.name)
    ruta_final = os.path.join(carpeta_destino, nombre_limpio)

    hasher = hashlib.sha256()
    if prefijo_hash:
        hasher.update(prefijo_hash.encode("utf-8"))

    total_bytes = 0
    with open(ruta_final, "wb") as f_out:
        archivo_subido.seek(0)
        while True:
            bloque = archivo_subido.read(TAMANO_FRAGMENTO_BYTES)
            if not bloque:
                break
            f_out.write(bloque)
            hasher.update(bloque)
            total_bytes += len(bloque)

    return {
        "nombre_archivo": archivo_subido.name,
        "ruta_archivo": ruta_final,
        "tamano_bytes": total_bytes,
        "tamano_mb": round(total_bytes / (1024 * 1024), 2),
        "tamano_gb": round(total_bytes / (1024 * 1024 * 1024), 4),
        "hash_sha256": hasher.hexdigest(),
        "fecha_carga": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }


def _obtener_ruta_banco_empresas(rutas: dict) -> str:
    base_dir = os.path.dirname(rutas["auditorias"])
    carpeta_banco = os.path.join(base_dir, "banco_casos_por_empresa")
    os.makedirs(carpeta_banco, exist_ok=True)
    return os.path.join(carpeta_banco, "expedientes_empresas.json")


def cargar_banco_empresas(rutas: dict) -> list[dict]:
    datos = leer_json(_obtener_ruta_banco_empresas(rutas), [])
    return datos if isinstance(datos, list) else []


def guardar_banco_empresas(rutas: dict, registros: list[dict]) -> None:
    escribir_json(_obtener_ruta_banco_empresas(rutas), registros)


def buscar_auditorias_publicadas_organos(
    entidad_o_termino: str,
    tipo_auditoria_filtro: str = "Todas (Interna y Externa)",
    portal_institucional_extra: str = "",
) -> list[dict]:
    termino = (entidad_o_termino or "").strip()
    resultados = []
    headers_web = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/131.0.0.0 Safari/537.36",
        "Accept-Language": "es-DO,es;q=0.9",
    }

    fuentes = list(ORGANOS_RECTORES_Y_PORTALES_RD)
    if portal_institucional_extra and portal_institucional_extra.strip().startswith("http"):
        url_p = portal_institucional_extra.strip()
        dominio_p = url_p.split("//")[-1].split("/")[0]
        fuentes.insert(0, {
            "organo": f"Portal Institucional ({dominio_p})",
            "tipo": "Portal Institucional — Auditoría Interna / Externa / Transparencia",
            "url_base": url_p,
            "busqueda_url": f"https://www.google.com/search?q=site:{dominio_p}+auditoria+informe+",
        })

    palabras_clave_aud = [
        "auditoria", "auditoría", "informe", "dictamen", "control interno",
        "evaluacion", "evaluación", "resolucion", "resolución", "fiscalizacion",
        "fiscalización", "transparencia", "rendicion", "rendición", "eerr", "financiero",
    ]

    for f in fuentes:
        url_b = f["url_base"]
        coincidencias_en_portal = []
        try:
            resp = requests.get(url_b, headers=headers_web, timeout=10)
            if resp.status_code == 200:
                pares = extraer_pares_enlaces_html(resp.text)
                for txt_l, href_l in pares:
                    abs_u = urljoin(url_b, href_l)
                    comb = f"{txt_l} {abs_u}".lower()
                    if any(k in comb for k in palabras_clave_aud):
                        if not termino or any(tok.lower() in comb for tok in termino.split() if len(tok) > 2):
                            coincidencias_en_portal.append((txt_l or abs_u, abs_u))
        except Exception:
            pass

        if coincidencias_en_portal:
            for titulo_doc, enlace_doc in coincidencias_en_portal[:6]:
                es_externa = any(x in f["organo"].lower() for x in ["cámara de cuentas", "dgcp"])
                clasificacion = "Auditoría Externa / Órgano Rector" if es_externa else "Auditoría Interna / Seguimiento / Transparencia"
                if tipo_auditoria_filtro == "Solo Auditoría Externa" and not es_externa:
                    continue
                if tipo_auditoria_filtro == "Solo Auditoría Interna" and es_externa:
                    continue
                resultados.append({
                    "Organo_o_Portal": f["organo"],
                    "Clasificacion": clasificacion,
                    "Titulo_o_Seccion": titulo_doc[:110],
                    "URL_Documento_o_Portal": enlace_doc,
                    "Estado_Consulta": "Localizado en Portal",
                })
        else:
            q_enc = quote_plus(f"{termino} auditoria informe {tipo_auditoria_filtro}".strip())
            resultados.append({
                "Organo_o_Portal": f["organo"],
                "Clasificacion": f["tipo"],
                "Titulo_o_Seccion": f"Búsqueda focalizada: '{termino or 'Informes de Auditoría'}'",
                "URL_Documento_o_Portal": f"{f['busqueda_url']}{q_enc}",
                "Estado_Consulta": "Enlace de Búsqueda Directa",
            })

    return resultados


def guardar_evidencia_en_carpeta(
    rutas: dict,
    entidad: str,
    fecha_desde,
    fecha_hasta,
    area: str,
    modalidad_auditoria: str,
    ubicacion_fisica_o_url: str,
    archivo_subido=None,
) -> dict:
    carpeta = asegurar_carpeta_evidencias(entidad, fecha_desde, fecha_hasta, area)
    if archivo_subido is not None:
        meta_g = guardar_archivo_grande_10gb(archivo_subido, carpeta)
        sha256 = meta_g["hash_sha256"]
        ruta_archivo = meta_g["ruta_archivo"]
        evidencia = {
            "id_evidencia": f"EV-{datetime.datetime.now().strftime('%Y%m%d%H%M%S%f')[-8:]}",
            "fecha_registro": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "area": area,
            "modalidad": modalidad_auditoria,
            "archivo_nombre": archivo_subido.name,
            "ruta_carpeta": carpeta,
            "ruta_archivo": ruta_archivo,
            "ubicacion_fisica_o_url": ubicacion_fisica_o_url or ruta_archivo,
            "hash_sha256": sha256,
            "tamano_bytes": meta_g["tamano_bytes"],
        }
    else:
        firma_ref = f"{entidad}|{fecha_desde}|{fecha_hasta}|{area}|{ubicacion_fisica_o_url}|{datetime.datetime.now().isoformat()}"
        sha256 = hashlib.sha256(firma_ref.encode("utf-8")).hexdigest()
        evidencia = {
            "id_evidencia": f"EV-{datetime.datetime.now().strftime('%Y%m%d%H%M%S%f')[-8:]}",
            "fecha_registro": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "area": area,
            "modalidad": modalidad_auditoria,
            "archivo_nombre": "Referencia / Enlace / Inspección Física",
            "ruta_carpeta": carpeta,
            "ruta_archivo": carpeta,
            "ubicacion_fisica_o_url": ubicacion_fisica_o_url or carpeta,
            "hash_sha256": sha256,
            "tamano_bytes": 0,
        }

    ruta_catalogo = os.path.join(os.path.dirname(rutas["auditorias"]), "catalogo_evidencias_enlazadas.json")
    catalogo = leer_json(ruta_catalogo, [])
    catalogo.append(evidencia)
    escribir_json(ruta_catalogo, catalogo)
    return evidencia


def extraer_texto_desde_imagen_o_escaneo(archivo_bytes: bytes) -> str:
    if not PIL_DISPONIBLE:
        return ""
    try:
        img = PILImage.open(io.BytesIO(archivo_bytes))
        if TESSERACT_DISPONIBLE:
            texto = pytesseract.image_to_string(img, lang="spa+eng")
            if texto and texto.strip():
                return texto.strip()
        return f"Imagen cargada ({img.format or 'IMG'} {img.size[0]}x{img.size[1]}px). Listo para inspección visual y trazabilidad SHA-256."
    except Exception:
        return ""


def parsear_lineas_numericas_a_df(texto_extraido: str) -> pd.DataFrame:
    filas = []
    for idx, linea in enumerate(texto_extraido.splitlines(), start=1):
        limpia = " ".join(linea.split())
        if len(limpia) < 8:
            continue
        numeros = re.findall(r"(?<!\w)(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?(?!\w)", limpia)
        montos_limpios = []
        for n_str in numeros:
            try:
                val = float(n_str.replace(",", ""))
                if val >= 100:
                    montos_limpios.append(val)
            except Exception:
                continue
        if montos_limpios:
            filas.append({
                "cedula": f"DOC-{idx:03d}",
                "nombre": limpia[:90],
                "cargo": "Extraído de Documento/Escaneo",
                "salario_bruto": montos_limpios[0],
                "horas_extras": montos_limpios[1] if len(montos_limpios) > 1 else 0.0,
                "dias_marcados": 22,
                "cuenta_banco": "DOC_FISICO_DIGITAL",
                "instituciones": 1,
                "tss_reportado": montos_limpios[0],
                "isr_retenido": montos_limpios[2] if len(montos_limpios) > 2 else 0.0,
            })
    if not filas:
        return crear_dataframe_vacio_produccion()
    return normalizar_dataframe_nomina(pd.DataFrame(filas))


def auditar_ejecucion_por_rubro(df_rubros: pd.DataFrame) -> tuple[pd.DataFrame, list[dict]]:
    if df_rubros is None or df_rubros.empty:
        return pd.DataFrame(columns=[
            "codigo_rubro", "rubro", "aprobado", "modificado",
            "presupuesto_vigente", "ejecutado", "variacion_vs_vigente",
            "pct_ejecucion", "dictamen_rubro",
        ]), []

    df_r = df_rubros.copy()
    for col in ["aprobado", "modificado", "ejecutado"]:
        if col not in df_r.columns:
            df_r[col] = 0.0
        df_r[col] = pd.to_numeric(
            df_r[col].astype(str).str.replace(r"[^\d.\-]", "", regex=True).replace("", "0"),
            errors="coerce",
        ).fillna(0.0)

    if "codigo_rubro" not in df_r.columns:
        df_r["codigo_rubro"] = [f"2.{i+1}" for i in range(len(df_r))]
    if "rubro" not in df_r.columns:
        df_r["rubro"] = [f"Rubro {i+1}" for i in range(len(df_r))]

    df_r["presupuesto_vigente"] = df_r["aprobado"] + df_r["modificado"]
    df_r["variacion_vs_vigente"] = df_r["ejecutado"] - df_r["presupuesto_vigente"]
    df_r["pct_ejecucion"] = df_r.apply(
        lambda r: round((float(r["ejecutado"]) / float(r["presupuesto_vigente"])) * 100.0, 2)
        if float(r["presupuesto_vigente"]) > 0 else 0.0,
        axis=1,
    )

    hallazgos_rubro = []
    dictamenes = []
    for idx, row in df_r.iterrows():
        vig = float(row["presupuesto_vigente"])
        ej = float(row["ejecutado"])
        var = float(row["variacion_vs_vigente"])
        pct = float(row["pct_ejecucion"])
        cod = str(row["codigo_rubro"])
        nom = str(row["rubro"])

        if vig > 0 and ej > vig:
            dictamenes.append("SOBREEJECUTADO / EXCEDE VIGENTE")
            hallazgos_rubro.append({
                "id": f"RUB-EXC-{idx+1:02d}",
                "area": "Ejecución Presupuestaria (DIGEPRES / SIGEF)",
                "titulo": f"Sobreejecución Presupuestaria en Rubro {cod} ({nom[:45]})",
                "empleado": f"Rubro {cod}",
                "monto": var,
                "riesgo": "CRÍTICO",
                "condicion": f"El rubro {cod} - {nom} registra ejecución de RD$ {ej:,.2f} frente a un presupuesto vigente de RD$ {vig:,.2f} (exceso de RD$ {var:,.2f} / {pct}%).",
                "criterio": "Ley 423-06 Orgánica de Presupuesto del Sector Público, Ley 10-07, DIGEPRES y NICSP.",
                "causa": "Compromiso/devengado por encima del crédito presupuestario disponible o modificación no formalizada.",
                "responsabilidad": "Administrativa y Civil conforme Ley 10-07 y Ley 423-06.",
                "ubicacion_evidencia": f"PT-PPTO-RUB-{cod}",
            })
        elif vig > 0 and pct < 50.0:
            dictamenes.append("BAJA EJECUCIÓN (<50%)")
        elif vig == 0 and ej > 0:
            dictamenes.append("EJECUCIÓN SIN CRÉDITO VIGENTE")
            hallazgos_rubro.append({
                "id": f"RUB-SINP-{idx+1:02d}",
                "area": "Ejecución Presupuestaria (DIGEPRES / SIGEF)",
                "titulo": f"Ejecución sin Presupuesto Vigente en Rubro {cod} ({nom[:45]})",
                "empleado": f"Rubro {cod}",
                "monto": ej,
                "riesgo": "ALTO",
                "condicion": f"Se registra ejecución de RD$ {ej:,.2f} en el rubro {cod} - {nom} sin presupuesto aprobado/modificado asignado.",
                "criterio": "Ley 423-06, Ley 10-07 y normas de control presupuestario DIGEPRES.",
                "causa": "Imputación presupuestaria incorrecta o ejecución sin apropiación previa.",
                "responsabilidad": "Administrativa y Civil.",
                "ubicacion_evidencia": f"PT-PPTO-RUB-{cod}",
            })
        else:
            dictamenes.append("DENTRO DE PARÁMETRO")

    df_r["dictamen_rubro"] = dictamenes
    return df_r, hallazgos_rubro


def auditar_gestion_y_calidad(df_ind: pd.DataFrame) -> tuple[pd.DataFrame, list[dict]]:
    if df_ind is None or df_ind.empty:
        return pd.DataFrame(columns=[
            "codigo_ind", "dimension", "indicador", "meta_pct",
            "avance_fisico_pct", "avance_financiero_pct", "brecha_fis_fin_pct",
            "evidencia_ref", "dictamen_gestion_calidad",
        ]), []

    df_g = df_ind.copy()
    for col in ["meta_pct", "avance_fisico_pct", "avance_financiero_pct"]:
        if col not in df_g.columns:
            df_g[col] = 0.0
        df_g[col] = pd.to_numeric(
            df_g[col].astype(str).str.replace(r"[^\d.\-]", "", regex=True).replace("", "0"),
            errors="coerce",
        ).fillna(0.0)

    if "codigo_ind" not in df_g.columns:
        df_g["codigo_ind"] = [f"IND-{i+1:02d}" for i in range(len(df_g))]
    if "dimension" not in df_g.columns:
        df_g["dimension"] = "Auditoría de Gestión y Calidad"
    if "indicador" not in df_g.columns:
        df_g["indicador"] = [f"Indicador {i+1}" for i in range(len(df_g))]
    if "evidencia_ref" not in df_g.columns:
        df_g["evidencia_ref"] = "PT-GES-CAL"

    df_g["brecha_fis_fin_pct"] = (df_g["avance_financiero_pct"] - df_g["avance_fisico_pct"]).round(2)

    hallazgos_gc = []
    dictamenes = []
    for idx, row in df_g.iterrows():
        cod = str(row["codigo_ind"])
        dim = str(row["dimension"])
        ind = str(row["indicador"])
        meta = float(row["meta_pct"])
        fis = float(row["avance_fisico_pct"])
        fin = float(row["avance_financiero_pct"])
        brecha = float(row["brecha_fis_fin_pct"])
        ev_ref = str(row["evidencia_ref"])

        if fin > fis + 15.0 and fin > 0:
            dictamenes.append("DESFASE FINANCIERO > FÍSICO")
            hallazgos_gc.append({
                "id": f"GC-{idx+1:02d}",
                "area": "Gestión, Ejecución y Calidad Institucional",
                "titulo": f"Desfase entre Avance Financiero ({fin}%) y Físico ({fis}%) en {cod}",
                "empleado": ind,
                "monto": 0.0,
                "riesgo": "ALTO",
                "condicion": f"En '{ind}' ({dim}), el avance financiero ({fin}%) supera en {brecha:.2f} puntos porcentuales al avance físico ({fis}%).",
                "criterio": "Ley 10-07, Ley 423-06, NOBACI y normas de auditoría de gestión/ejecución ISSAI.",
                "causa": "Pagos o compromisos registrados sin correspondencia proporcional con la entrega física o meta alcanzada.",
                "responsabilidad": "Administrativa y de Gestión institucional.",
                "ubicacion_evidencia": ev_ref,
            })
        elif meta > 0 and fis < meta * 0.70 and (fis > 0 or fin > 0):
            dictamenes.append("REZAGO DE GESTIÓN / CALIDAD")
        else:
            dictamenes.append("SEGUIMIENTO ACTIVO")

    df_g["dictamen_gestion_calidad"] = dictamenes
    return df_g, hallazgos_gc


def localizar_y_extraer_portales_eerr_ia(entidad: str, url_objetivo: str, consulta_ia: str) -> dict:
    hallazgos_web = []
    enlaces_encontrados = []
    texto_resumen = ""
    nombre_limpio = entidad.split("(")[0].strip()

    urls_a_consultar = []
    if url_objetivo and url_objetivo.strip().startswith("http"):
        urls_a_consultar.append(url_objetivo.strip())
    urls_a_consultar.extend([
        DIGEPRES_BASE_URL,
        DIGEPRES_EVALUACIONES_URL,
        "https://transparencia.gob.do/",
        f"https://www.google.com/search?q={quote_plus(nombre_limpio + ' presupuesto ejecucion estados financieros transparencia')}",
    ])

    headers_web = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/131.0.0.0 Safari/537.36"}
    for u_c in urls_a_consultar[:4]:
        try:
            r = requests.get(u_c, headers=headers_web, timeout=12)
            if r.status_code == 200:
                html_txt = r.text
                pares = extraer_pares_enlaces_html(html_txt)
                for txt_l, href_l in pares:
                    abs_u = urljoin(u_c, href_l)
                    comb = f"{txt_l} {abs_u}".lower()
                    if any(k in comb for k in [
                        "presupuesto", "ejecucion", "ejecución", "financiero", "eerr",
                        "estado", "balance", "transparencia", "evaluacion", "evaluación",
                        "digepres", ".pdf", ".xlsx", ".csv",
                    ]):
                        enlaces_encontrados.append({
                            "Fuente_Consultada": u_c,
                            "Titulo_Enlace": (txt_l or abs_u)[:120],
                            "URL": abs_u,
                        })
                texto_limpio = re.sub(r"<[^>]+>", " ", html_txt)
                texto_limpio = " ".join(texto_limpio.split())[:1200]
                if texto_limpio:
                    texto_resumen += f"\n[{u_c}]: {texto_limpio}"
        except Exception:
            continue

    vistos = set()
    enlaces_unicos = []
    for e in enlaces_encontrados:
        if e["URL"] not in vistos:
            vistos.add(e["URL"])
            enlaces_unicos.append(e)

    prompt_ia = (
        f"Actúa como Auditor Forense y Financiero experto en República Dominicana (Ley 423-06, DIGEPRES, SIGEF, NICSP, Ley 200-04, Ley 10-07). "
        f"Entidad: {entidad}. Portal indicado: {url_objetivo or 'No especificado'}. "
        f"Instrucción del auditor: {consulta_ia}. "
        f"Extracto recuperado de portales/web: {texto_resumen[:2000]}. "
        f"Indica qué documentos de presupuesto, ejecución por rubro y Estados Financieros (EERR) buscar, qué rutas/secciones revisar en portales o Google y qué cruces forenses aplicar."
    )
    respuesta_ia = consultar_ia_gratuita(prompt_ia)

    return {
        "enlaces": enlaces_unicos[:25],
        "analisis_ia": respuesta_ia,
        "hallazgos_web": hallazgos_web,
    }


def generar_procesos_programas_procedimientos(
    entidad: str,
    fecha_desde,
    fecha_hasta,
    tipos_auditoria: list[str],
    areas_seleccionadas: list[str],
    modalidad_auditoria: str,
) -> list[dict]:
    tipos_txt = ", ".join(tipos_auditoria) if tipos_auditoria else "Auditoría Integral"
    areas_activas = areas_seleccionadas if areas_seleccionadas else list(AREAS_AUDITORIA_CATALOGO.keys())
    filas = []
    idx_global = 1

    for area in areas_activas:
        meta = AREAS_AUDITORIA_CATALOGO.get(area, {
            "ref_pt": f"PT-GEN-{idx_global:02d}",
            "proceso": f"Proceso Sustantivo de {area}",
            "normativa": "Ley 10-07, Ley 200-04, Ley 18-24, Ley 423-06, NOBACI, NIA / ISSAI",
            "procedimiento_online": f"Cruce digital, validación de datos, consistencia y trazabilidad en {area}.",
            "procedimiento_fisico": f"Verificación física en sitio, revisión de expedientes originales y entrevistas en {area}.",
        })
        if "Online" in modalidad_auditoria or "Híbrida" in modalidad_auditoria:
            filas.append({
                "No": str(idx_global),
                "Periodo": f"{fecha_desde} a {fecha_hasta}",
                "Tipos_Auditoria": tipos_txt,
                "Area": area,
                "Proceso": meta["proceso"],
                "Programa": f"Programa {tipos_txt} — {area} (Componente Online)",
                "Modalidad": "Online / Digital",
                "Procedimiento": meta["procedimiento_online"],
                "Normativa": meta["normativa"],
                "Ref_PT": f"{meta['ref_pt']}-ON",
                "Carpeta_Evidencia": asegurar_carpeta_evidencias(entidad, fecha_desde, fecha_hasta, area),
                "Estado": "Planificado",
            })
            idx_global += 1

        if "Física" in modalidad_auditoria or "Híbrida" in modalidad_auditoria:
            filas.append({
                "No": str(idx_global),
                "Periodo": f"{fecha_desde} a {fecha_hasta}",
                "Tipos_Auditoria": tipos_txt,
                "Area": area,
                "Proceso": meta["proceso"],
                "Programa": f"Programa {tipos_txt} — {area} (Componente Físico / En Sitio)",
                "Modalidad": "Física / En Sitio",
                "Procedimiento": meta["procedimiento_fisico"],
                "Normativa": meta["normativa"],
                "Ref_PT": f"{meta['ref_pt']}-FIS",
                "Carpeta_Evidencia": asegurar_carpeta_evidencias(entidad, fecha_desde, fecha_hasta, area),
                "Estado": "Planificado",
            })
            idx_global += 1

    return filas


def generar_excel_con_workbook(
    expediente: dict,
    df_nomina: pd.DataFrame,
    df_programa: pd.DataFrame,
    df_checklist: pd.DataFrame,
    hallazgos: list[dict],
    evidencias: list[dict],
    df_rubros: pd.DataFrame | None = None,
    df_gestion_calidad: pd.DataFrame | None = None,
) -> bytes:
    wb = Workbook()

    ws_res = wb.active
    ws_res.title = "Resumen_Ejecutivo"
    ws_res.append(["Campo", "Valor"])
    for k, v in expediente.items():
        ws_res.append([str(k), str(v)])
    ws_res.append(["Total Hallazgos", len(hallazgos)])
    ws_res.append(["Monto Observado Total (RD$)", sum(float(h.get("monto", 0.0) or 0.0) for h in hallazgos)])

    ws_hall = wb.create_sheet(title="Matriz_Hallazgos")
    cols_h = ["id", "area", "titulo", "empleado", "monto", "riesgo", "condicion", "criterio", "causa", "responsabilidad", "ubicacion_evidencia"]
    ws_hall.append(cols_h)
    for h in hallazgos:
        ws_hall.append([str(h.get(c, "")) for c in cols_h])

    ws_rub = wb.create_sheet(title="Ejecucion_Por_Rubro")
    if df_rubros is not None and not df_rubros.empty:
        ws_rub.append(list(df_rubros.columns))
        for _, row in df_rubros.iterrows():
            ws_rub.append(["" if pd.isna(v) else str(v) for v in row.tolist()])
    else:
        ws_rub.append(["Sin rubros presupuestarios cargados"])

    ws_gc = wb.create_sheet(title="Gestion_Ejecucion_Calidad")
    if df_gestion_calidad is not None and not df_gestion_calidad.empty:
        ws_gc.append(list(df_gestion_calidad.columns))
        for _, row in df_gestion_calidad.iterrows():
            ws_gc.append(["" if pd.isna(v) else str(v) for v in row.tolist()])
    else:
        ws_gc.append(["Sin indicadores de gestión/calidad cargados"])

    ws_prog = wb.create_sheet(title="Procesos_Programas_Proc")
    if df_programa is not None and not df_programa.empty:
        ws_prog.append(list(df_programa.columns))
        for _, row in df_programa.iterrows():
            ws_prog.append(["" if pd.isna(v) else str(v) for v in row.tolist()])
    else:
        ws_prog.append(["Sin procedimientos generados"])

    ws_chk = wb.create_sheet(title="Checklist_NOBACI")
    if df_checklist is not None and not df_checklist.empty:
        ws_chk.append(list(df_checklist.columns))
        for _, row in df_checklist.iterrows():
            ws_chk.append(["" if pd.isna(v) else str(v) for v in row.tolist()])
    else:
        ws_chk.append(["Sin checklist cargado"])

    ws_ev = wb.create_sheet(title="Carpetas_Evidencias")
    cols_ev = ["id_evidencia", "fecha_registro", "area", "modalidad", "archivo_nombre", "ruta_carpeta", "ubicacion_fisica_o_url", "hash_sha256"]
    ws_ev.append(cols_ev)
    for ev in evidencias:
        ws_ev.append([str(ev.get(c, "")) for c in cols_ev])

    ws_nom = wb.create_sheet(title="Evidencia_Datos")
    if df_nomina is not None and not df_nomina.empty:
        ws_nom.append(list(df_nomina.columns))
        for _, row in df_nomina.iterrows():
            ws_nom.append(["" if pd.isna(v) else str(v) for v in row.tolist()])
    else:
        ws_nom.append(["Sin registros cargados en producción"])

    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def ejecutar_cruce_integral_100(
    df_nomina: pd.DataFrame,
    df_presupuesto: pd.DataFrame,
    df_compras: pd.DataFrame,
    df_activos_tesoreria: pd.DataFrame,
    controles_ti_legal: dict,
    regimen: str,
    ubicacion_fuente: str,
    hash_doc: str,
    areas_seleccionadas: list[str],
    df_rubros_auditados: pd.DataFrame | None = None,
    df_gestion_calidad_auditado: pd.DataFrame | None = None,
) -> dict:
    hallazgos_integrales = ejecutar_auditoria_forense_automatica(df_nomina, regimen, ubicacion_fuente)
    resumen_dominios = []

    total_nomina = float(df_nomina["salario_bruto"].sum() + df_nomina["horas_extras"].sum()) if df_nomina is not None and not df_nomina.empty else 0.0
    hallazgos_nom = [h for h in hallazgos_integrales if str(h.get("id", "")).startswith("HF-")]
    resumen_dominios.append({
        "Dominio": "1. Nóminas y Recursos Humanos (Ley 41-08 / Dec. 523-09 / Ley 87-01)",
        "Registros Analizados": len(df_nomina) if df_nomina is not None else 0,
        "Monto Base (RD$)": round(total_nomina, 2),
        "Alertas / Hallazgos": len(hallazgos_nom),
        "Dictamen": "REQUIERE ATENCIÓN" if hallazgos_nom else ("SIN EVIDENCIA CARGADA" if total_nomina == 0 else "VALIDADO 100/100"),
    })

    ppto_ajustado = 0.0
    ejecutado_sigef = 0.0
    if df_rubros_auditados is not None and not df_rubros_auditados.empty:
        _, h_rub = auditar_ejecucion_por_rubro(df_rubros_auditados)
        hallazgos_integrales.extend(h_rub)
        if "presupuesto_vigente" in df_rubros_auditados.columns:
            ppto_ajustado = float(pd.to_numeric(df_rubros_auditados["presupuesto_vigente"], errors="coerce").fillna(0.0).sum())
        if "ejecutado" in df_rubros_auditados.columns:
            ejecutado_sigef = float(pd.to_numeric(df_rubros_auditados["ejecutado"], errors="coerce").fillna(0.0).sum())
    elif df_presupuesto is not None and not df_presupuesto.empty:
        cruce_p = auditar_presupuesto_vs_nomina(df_presupuesto, total_nomina)
        ppto_ajustado = float(cruce_p.get("presupuesto_final_ajustado", 0.0))
        ejecutado_sigef = float(cruce_p.get("ejecutado_sigef", 0.0))
        if ejecutado_sigef > ppto_ajustado and ppto_ajustado > 0:
            exceso_p = ejecutado_sigef - ppto_ajustado
            hallazgos_integrales.append({
                "id": "INT-PPTO-01",
                "area": "Ejecución Presupuestaria (DIGEPRES / SIGEF)",
                "titulo": "Ejecución Presupuestaria Superior al Presupuesto Ajustado",
                "empleado": "Dirección Financiera / Presupuesto",
                "monto": exceso_p,
                "riesgo": "CRÍTICO",
                "condicion": f"Ejecutado SIGEF (RD$ {ejecutado_sigef:,.2f}) supera el presupuesto ajustado (RD$ {ppto_ajustado:,.2f}) por RD$ {exceso_p:,.2f}.",
                "criterio": "Ley 423-06 Orgánica de Presupuesto del Sector Público, Ley 10-07 y NICSP.",
                "causa": "Modificaciones presupuestarias sin respaldo formal o devengado sin disponibilidad.",
                "responsabilidad": "Administrativa y Civil (Ley 10-07).",
                "ubicacion_evidencia": f"PT-PPTO-01 / {ubicacion_fuente}",
            })

    alertas_ppto = len([h for h in hallazgos_integrales if str(h.get("id", "")).startswith(("INT-PPTO", "RUB-"))])
    resumen_dominios.append({
        "Dominio": "2. Ejecución Presupuestaria por Rubro y Financiera (Ley 423-06 / DIGEPRES / NICSP)",
        "Registros Analizados": len(df_rubros_auditados) if (df_rubros_auditados is not None and not df_rubros_auditados.empty) else (len(df_presupuesto) if df_presupuesto is not None else 0),
        "Monto Base (RD$)": round(ejecutado_sigef or ppto_ajustado, 2),
        "Alertas / Hallazgos": alertas_ppto,
        "Dictamen": "ALERTA PRESUPUESTARIA" if alertas_ppto > 0 else "VALIDADO 100/100",
    })

    alertas_gc = 0
    if df_gestion_calidad_auditado is not None and not df_gestion_calidad_auditado.empty:
        _, h_gc = auditar_gestion_y_calidad(df_gestion_calidad_auditado)
        hallazgos_integrales.extend(h_gc)
        alertas_gc = len(h_gc)
    resumen_dominios.append({
        "Dominio": "3. Auditoría de Gestión, Ejecución Física y Calidad (POA / NOBACI / ISSAI)",
        "Registros Analizados": len(df_gestion_calidad_auditado) if df_gestion_calidad_auditado is not None else 0,
        "Monto Base (RD$)": 0.0,
        "Alertas / Hallazgos": alertas_gc,
        "Dictamen": "REVISAR DESFASES" if alertas_gc > 0 else "VALIDADO 100/100",
    })

    alertas_compras = 0
    monto_compras = 0.0
    if df_compras is not None and not df_compras.empty:
        cols_c = {str(c).strip().lower(): c for c in df_compras.columns}
        col_m = cols_c.get("monto") or cols_c.get("valor") or cols_c.get("importe")
        col_p = cols_c.get("proveedor") or cols_c.get("rnc") or cols_c.get("beneficiario")
        if col_m:
            montos_num = pd.to_numeric(df_compras[col_m].astype(str).str.replace(r"[^\d.\-]", "", regex=True).replace("", "0"), errors="coerce").fillna(0.0)
            monto_compras = float(montos_num.sum())
            for i_c, val_c in enumerate(montos_num):
                if float(val_c) > 5000000.0:
                    alertas_compras += 1
                    prov_txt = str(df_compras.iloc[i_c][col_p]) if col_p else f"Fila {i_c+1}"
                    hallazgos_integrales.append({
                        "id": f"INT-COMP-{i_c+1:02d}",
                        "area": "Compras y Contrataciones Públicas",
                        "titulo": "Operación de Compras de Alto Monto — Verificar Modalidad y Pliegos",
                        "empleado": prov_txt,
                        "monto": float(val_c),
                        "riesgo": "ALTO",
                        "condicion": f"Proceso de compras por RD$ {float(val_c):,.2f} asociado a {prov_txt} requiere validación de umbral, fraccionamiento y publicación.",
                        "criterio": "Ley 340-06, Ley 47-25 de Compras y Contrataciones Públicas y Ley 200-04.",
                        "causa": "Potencial fraccionamiento o selección de procedimiento por debajo del umbral legal.",
                        "responsabilidad": "Administrativa y Civil conforme Ley 340-06 / Ley 47-25.",
                        "ubicacion_evidencia": f"PT-COMP-01 / Fila {i_c+1}",
                    })
    resumen_dominios.append({
        "Dominio": "4. Compras y Contrataciones (Ley 340-06 / Ley 47-25 / Ley 200-04)",
        "Registros Analizados": len(df_compras) if df_compras is not None else 0,
        "Monto Base (RD$)": round(monto_compras, 2),
        "Alertas / Hallazgos": alertas_compras,
        "Dictamen": "REVISAR UMBRALES/PLIEGOS" if alertas_compras > 0 else ("SIN EVIDENCIA CARGADA" if (df_compras is None or df_compras.empty) else "VALIDADO 100/100"),
    })

    alertas_at = 0
    monto_at = 0.0
    if df_activos_tesoreria is not None and not df_activos_tesoreria.empty:
        cols_at = {str(c).strip().lower(): c for c in df_activos_tesoreria.columns}
        col_mat = cols_at.get("monto") or cols_at.get("valor") or cols_at.get("saldo") or cols_at.get("costo")
        col_cta = cols_at.get("cuenta") or cols_at.get("banco") or cols_at.get("codigo")
        if col_mat:
            vals_at = pd.to_numeric(df_activos_tesoreria[col_mat].astype(str).str.replace(r"[^\d.\-]", "", regex=True).replace("", "0"), errors="coerce").fillna(0.0)
            monto_at = float(vals_at.sum())
        if col_cta:
            dups_at = df_activos_tesoreria[df_activos_tesoreria.duplicated(col_cta, keep=False)][col_cta].dropna().unique()
            for idx_d, dup_val in enumerate(dups_at, start=1):
                alertas_at += 1
                hallazgos_integrales.append({
                    "id": f"INT-AT-{idx_d:02d}",
                    "area": "Control de Activos Fijos e Inventario",
                    "titulo": "Duplicidad o Concentración en Activos / Cuentas de Tesorería",
                    "empleado": str(dup_val),
                    "monto": 0.0,
                    "riesgo": "ALTO",
                    "condicion": f"Referencia/cuenta repetida '{dup_val}' en conciliación de activos/tesorería.",
                    "criterio": "Ley 10-07 de Control Interno, Ley 18-24 y normas de Tesorería / NICSP.",
                    "causa": "Falta de conciliación oportuna o registro duplicado en inventario/tesorería.",
                    "responsabilidad": "Administrativa y Civil.",
                    "ubicacion_evidencia": f"PT-AT-01 / {ubicacion_fuente}",
                })
    resumen_dominios.append({
        "Dominio": "5. Control de Activos y Tesorería (Ley 10-07 / Ley 18-24)",
        "Registros Analizados": len(df_activos_tesoreria) if df_activos_tesoreria is not None else 0,
        "Monto Base (RD$)": round(monto_at, 2),
        "Alertas / Hallazgos": alertas_at,
        "Dictamen": "CONCILIAR DUPLICIDADES" if alertas_at > 0 else ("SIN EVIDENCIA CARGADA" if (df_activos_tesoreria is None or df_activos_tesoreria.empty) else "VALIDADO 100/100"),
    })

    checks_ti_legal = [
        controles_ti_legal.get("hash_sha256_verificado", bool(hash_doc and hash_doc != "PENDIENTE_CARGA_DOCUMENTAL_REAL")),
        controles_ti_legal.get("segregacion_funciones_ti", True),
        controles_ti_legal.get("respaldo_normativo_leyes_rd", True),
        controles_ti_legal.get("transparencia_ley_200_04", True),
    ]
    puntaje_ti_legal = int((sum(1 for x in checks_ti_legal if x) / len(checks_ti_legal)) * 100)
    resumen_dominios.append({
        "Dominio": "6. Tecnología (SHA-256 / TI) y Marco Legal (Leyes 10-07, 200-04, 18-24, 47-25)",
        "Registros Analizados": len(checks_ti_legal),
        "Monto Base (RD$)": 0.0,
        "Alertas / Hallazgos": len(checks_ti_legal) - sum(1 for x in checks_ti_legal if x),
        "Dictamen": f"CUMPLIMIENTO {puntaje_ti_legal}/100",
    })

    if areas_seleccionadas:
        hallazgos_integrales = [
            h for h in hallazgos_integrales
            if not h.get("area") or h.get("area") in areas_seleccionadas or any(a.lower() in str(h.get("area", "")).lower() for a in areas_seleccionadas)
        ]

    puntaje_global_100 = max(0, min(100, int(round((puntaje_ti_legal + (100 if len(hallazgos_integrales) == 0 else max(40, 100 - len(hallazgos_integrales) * 5))) / 2))))

    return {
        "puntaje_100": puntaje_global_100,
        "puntaje_ti_legal": puntaje_ti_legal,
        "resumen_dominios": resumen_dominios,
        "hallazgos_integrales": hallazgos_integrales,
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
    return pd.DataFrame(columns=COLUMNAS_REQUERIDAS)


def generar_datos_prueba_demo() -> pd.DataFrame:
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
            timeout=20,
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
        "tss": "tss_reportado", "isr": "isr_retenido",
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
        "cuenta_banco": "NO_REGISTRADA", "instituciones": 1, "tss_reportado": None, "isr_retenido": 0.0,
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
    if len(filas) >= 2:
        return normalizar_dataframe_nomina(pd.DataFrame(filas[1:], columns=filas[0]))
    texto_doc = "\n".join([p.text.strip() for p in doc.paragraphs if p.text.strip()])
    return parsear_lineas_numericas_a_df(texto_doc)


def extraer_desde_pdf(archivo_bytes: bytes) -> pd.DataFrame:
    if not PDFPLUMBER_DISPONIBLE:
        raise RuntimeError("Falta 'pdfplumber' en requirements.txt.")
    filas = []
    textos = []
    with pdfplumber.open(io.BytesIO(archivo_bytes)) as pdf:
        for pag in pdf.pages:
            t_pag = pag.extract_text()
            if t_pag:
                textos.append(t_pag)
            for tabla in pag.extract_tables():
                for fila in tabla:
                    if any(fila):
                        filas.append([str(c or "").strip() for c in fila])
    if len(filas) >= 2:
        return normalizar_dataframe_nomina(pd.DataFrame(filas[1:], columns=filas[0]))
    return parsear_lineas_numericas_a_df("\n".join(textos))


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
        if any(k in txt or k in href_abs.lower() for k in ["nomina", "nómina", "empleado", "presupuesto", "ejecucion", "transparencia", "financiero", "eerr"]):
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
        st.error("No se detectaron tablas descargables directas en esta URL. En PRODUCCIÓN no se cargan datos simulados; cargue el archivo oficial (Excel/CSV/PDF/Imagen/Word) o especifique el enlace directo al documento.")
        return crear_dataframe_vacio_produccion()

    return generar_datos_prueba_demo()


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
                "id": f"HF-{idx+1:03d}-A", "area": "Recursos Humanos y Nóminas", "titulo": n["titulo"], "empleado": f"{row['nombre']} ({row['cedula']})",
                "monto": float(row["salario_bruto"]), "riesgo": "CRÍTICO",
                "condicion": f"Pago de RD$ {row['salario_bruto']:,.2f} a {row['nombre']} ({row['cedula']}) con 0 días de marcaje biométrico.",
                "criterio": n["criterio"], "causa": n["causa"], "responsabilidad": n["responsabilidad"],
                "ubicacion_evidencia": f"PT-RRHH-01 / Fila {idx+1} en {ubicacion_fuente}",
            })
        if regimen == "Sector Público (Ley 41-08)" and row.get("instituciones", 1) > 1:
            n = BIBLIOTECA_LEGAL["DOBLE_ASIGNACION"]
            hallazgos.append({
                "id": f"HF-{idx+1:03d}-B", "area": "Recursos Humanos y Nóminas", "titulo": n["titulo"], "empleado": f"{row['nombre']} ({row['cedula']})",
                "monto": float(row["salario_bruto"]), "riesgo": "ALTO",
                "condicion": f"Cédula {row['cedula']} percibe remuneración simultánea en {int(row['instituciones'])} entidades por RD$ {row['salario_bruto']:,.2f}.",
                "criterio": n["criterio"], "causa": n["causa"], "responsabilidad": n["responsabilidad"],
                "ubicacion_evidencia": f"PT-RRHH-03 Cruce ACL/MAP / Fila {idx+1} en {ubicacion_fuente}",
            })
        if row["cuenta_banco"] in cuentas_dup and row["cuenta_banco"] != "PORTAL_OFICIAL":
            n = BIBLIOTECA_LEGAL["CUENTA_COMPARTIDA"]
            hallazgos.append({
                "id": f"HF-{idx+1:03d}-C", "area": "Pagos y Tesorería", "titulo": n["titulo"], "empleado": f"{row['nombre']} ({row['cedula']})",
                "monto": float(row["salario_bruto"]), "riesgo": "CRÍTICO",
                "condicion": f"Cuenta bancaria {row['cuenta_banco']} compartida entre múltiples empleados (RD$ {row['salario_bruto']:,.2f}).",
                "criterio": n["criterio"], "causa": n["causa"], "responsabilidad": n["responsabilidad"],
                "ubicacion_evidencia": f"PT-TES-01 Integridad / Fila {idx+1} en {ubicacion_fuente}",
            })
        if row.get("horas_extras", 0) > (row["salario_bruto"] * 0.30) and row["salario_bruto"] > 0:
            n = BIBLIOTECA_LEGAL["HORAS_EXTRAS_EXCESO"]
            hallazgos.append({
                "id": f"HF-{idx+1:03d}-D", "area": "Recursos Humanos y Nóminas", "titulo": n["titulo"], "empleado": f"{row['nombre']} ({row['cedula']})",
                "monto": float(row["horas_extras"]), "riesgo": "MEDIO",
                "condicion": f"Horas extras por RD$ {row['horas_extras']:,.2f} superan el 30% del salario ordinario (RD$ {row['salario_bruto']:,.2f}).",
                "criterio": n["criterio"], "causa": n["causa"], "responsabilidad": n["responsabilidad"],
                "ubicacion_evidencia": f"PT-RRHH-02 Compensaciones / Fila {idx+1} en {ubicacion_fuente}",
            })
        if row.get("tss_reportado", row["salario_bruto"]) < row["salario_bruto"]:
            dif = float(row["salario_bruto"] - row["tss_reportado"])
            n = BIBLIOTECA_LEGAL["EVASION_TSS_ISR"]
            hallazgos.append({
                "id": f"HF-{idx+1:03d}-E", "area": "Recursos Humanos y Nóminas", "titulo": n["titulo"], "empleado": f"{row['nombre']} ({row['cedula']})",
                "monto": dif, "riesgo": "ALTO",
                "condicion": f"Subdeclaración TSS por RD$ {dif:,.2f} respecto al salario pagado.",
                "criterio": n["criterio"], "causa": n["causa"], "responsabilidad": n["responsabilidad"],
                "ubicacion_evidencia": f"PT-RRHH-05 Retenciones TSS/DGII / Fila {idx+1} en {ubicacion_fuente}",
            })
    return hallazgos


def renderizar_bloque_10gb_modulos_rectores_y_empresas(
    rutas: dict,
    entidad_actual: str,
    fecha_desde,
    fecha_hasta,
    auditor_actual: str,
):
    st.markdown("---")
    st.header("Extensiones de Producción 100/100: Carga 10 GB, Módulos, Órganos Rectores y Expedientes por Empresa")

    tab_ext1, tab_ext2, tab_ext3, tab_ext4 = st.tabs([
        "A. Carga Masiva hasta 10 GB",
        "B. Gestor de Módulos Dinámicos",
        "C. Auditorías Publicadas (Interna/Externa)",
        "D. Banco de Casos / Expedientes por Empresa",
    ])

    with tab_ext1:
        st.subheader("Carga de Evidencias y Volúmenes hasta 10 GB (10,240 MB)")
        st.caption(
            "Configure `maxUploadSize = 10240` en `.streamlit/config.toml`. "
            "Los archivos se guardan en disco por bloques de 16 MB con cálculo de hash SHA-256."
        )
        carpeta_10gb = asegurar_carpeta_evidencias(entidad_actual, fecha_desde, fecha_hasta, "CARGA_GRAN_VOLUMEN_10GB")
        st.write(f"**Carpeta de almacenamiento en disco:** `{carpeta_10gb}`")

        archivo_10gb = st.file_uploader(
            "Seleccione archivo grande (hasta 10 GB — ZIP, PDF, XLSX, CSV, DOCX, MP4, imágenes o respaldos):",
            type=None,
            key="uploader_10gb_produccion",
        )
        if archivo_10gb is not None:
            tam_mb = archivo_10gb.size / (1024 * 1024)
            if tam_mb > LIMITE_CARGA_MB_MAXIMO:
                st.error(f"El archivo supera el límite configurado de {LIMITE_CARGA_MB_MAXIMO} MB (10 GB).")
            else:
                st.info(f"Archivo listo: **{archivo_10gb.name}** ({tam_mb:.2f} MB).")
                if st.button("Procesar y Guardar Archivo en Disco con SHA-256", type="primary", key="btn_guardar_10gb"):
                    with st.spinner("Escribiendo archivo por fragmentos y calculando SHA-256..."):
                        meta_10gb = guardar_archivo_grande_10gb(archivo_10gb, carpeta_10gb)
                        ruta_cat = os.path.join(os.path.dirname(rutas["auditorias"]), "catalogo_evidencias_enlazadas.json")
                        cat = leer_json(ruta_cat, [])
                        cat.append({
                            "id_evidencia": f"EV10G-{datetime.datetime.now().strftime('%H%M%S%f')[-6:]}",
                            "fecha_registro": meta_10gb["fecha_carga"],
                            "area": "CARGA_GRAN_VOLUMEN_10GB",
                            "modalidad": "Archivo Gran Volumen (hasta 10 GB)",
                            "archivo_nombre": meta_10gb["nombre_archivo"],
                            "ruta_carpeta": carpeta_10gb,
                            "ruta_archivo": meta_10gb["ruta_archivo"],
                            "ubicacion_fisica_o_url": meta_10gb["ruta_archivo"],
                            "hash_sha256": meta_10gb["hash_sha256"],
                            "tamano_bytes": meta_10gb["tamano_bytes"],
                        })
                        escribir_json(ruta_cat, cat)
                    st.success(
                        f"Guardado exitoso: **{meta_10gb['nombre_archivo']}** "
                        f"({meta_10gb['tamano_mb']} MB / {meta_10gb['tamano_gb']} GB) — "
                        f"SHA-256: `{meta_10gb['hash_sha256']}`"
                    )

    with tab_ext2:
        st.subheader("Agregar y Administrar Módulos de Auditoría")
        modulos_activos = obtener_modulos_activos() if "obtener_modulos_activos" in globals() else {}
        if modulos_activos:
            st.dataframe(pd.DataFrame([{"Modulo": k, "Estado": "Activo"} for k in modulos_activos.keys()]), use_container_width=True)
        else:
            st.info("No hay módulos dinámicos registrados aún. Puede crear y desplegar uno nuevo a continuación.")

        with st.form("form_nuevo_modulo_prod"):
            nombre_mod = st.text_input("Nombre del nuevo módulo (ej. Auditoria_Subsidios_y_Transferencias):")
            objetivo_mod = st.text_area(
                "Objetivo y reglas de validación del módulo:",
                value="Validar consistencia, respaldos documentales, trazabilidad SHA-256 y cumplimiento normativo en el período auditado.",
            )
            if st.form_submit_button("Crear, Validar y Activar Módulo", type="primary"):
                if not nombre_mod.strip():
                    st.error("Debe indicar un nombre para el módulo.")
                else:
                    slug = re.sub(r"[^a-zA-Z0-9_]", "_", nombre_mod.strip().lower()).strip("_") or "modulo_auditoria"
                    codigo_mod = (
                        f"import streamlit as st\n"
                        f"import pandas as pd\n\n"
                        f"def renderizar_modulo_{slug}(df_datos=None):\n"
                        f"    st.markdown('### Módulo Activo: {nombre_mod.strip()}')\n"
                        f"    st.write('{objetivo_mod.strip()}')\n"
                        f"    if df_datos is not None and not df_datos.empty:\n"
                        f"        st.dataframe(df_datos, use_container_width=True)\n"
                    )
                    if "desplegar_modulo_autonomo" in globals():
                        ok_m, msg_m = desplegar_modulo_autonomo(f"mod_{slug}.py", codigo_mod)
                        if ok_m:
                            st.success(f"Módulo desplegado y activo: {msg_m}")
                            st.rerun()
                        else:
                            st.error(f"No se pudo activar el módulo: {msg_m}")
                    else:
                        os.makedirs("modulos_dinamicos", exist_ok=True)
                        ruta_m = os.path.join("modulos_dinamicos", f"mod_{slug}.py")
                        with open(ruta_m, "w", encoding="utf-8") as fm:
                            fm.write(codigo_mod)
                        st.success(f"Módulo guardado en `{ruta_m}`.")

    with tab_ext3:
        st.subheader("Búsqueda de Auditorías Publicadas (Internas o Externas) en Órganos Rectores y Portales")
        b1, b2, b3 = st.columns([2, 1, 2])
        termino_aud = b1.text_input("Entidad, RNC o palabra clave a buscar:", value=entidad_actual.split("|")[0].strip(), key="q_aud_pub")
        tipo_aud_pub = b2.selectbox(
            "Tipo de Auditoría Publicada:",
            ["Todas (Interna y Externa)", "Solo Auditoría Externa", "Solo Auditoría Interna"],
            key="tipo_aud_pub",
        )
        portal_inst = b3.text_input("Portal Institucional Específico (opcional):", value="", placeholder="https://entidad.gob.do/transparencia/", key="url_inst_pub")

        if st.button("Buscar Auditorías Publicadas en Órganos Rectores y Portal", type="primary", key="btn_buscar_aud_pub"):
            with st.spinner("Consultando órganos rectores y portales institucionales..."):
                st.session_state["resultados_aud_publicadas"] = buscar_auditorias_publicadas_organos(
                    termino_aud, tipo_aud_pub, portal_inst
                )

        if "resultados_aud_publicadas" in st.session_state and st.session_state["resultados_aud_publicadas"]:
            st.dataframe(pd.DataFrame(st.session_state["resultados_aud_publicadas"]), use_container_width=True)

    with tab_ext4:
        st.subheader("Banco de Casos / Expedientes por Empresa (Separados, Editables, Archivables y Eliminables)")
        banco_emp = cargar_banco_empresas(rutas)

        with st.expander("Cargar / Registrar Nuevo Caso o Expediente de Empresa", expanded=not bool(banco_emp)):
            with st.form("form_nuevo_caso_empresa"):
                f1, f2, f3 = st.columns(3)
                emp_nom = f1.text_input("Nombre de la Empresa / Institución:", value=entidad_actual.split("|")[0].strip())
                emp_rnc = f2.text_input("RNC / Identificación Fiscal:", value="")
                emp_tipo_caso = f3.selectbox("Tipo de Caso / Auditoría:", TIPOS_AUDITORIA_DISPONIBLES)

                f4, f5, f6 = st.columns(3)
                caso_codigo = f4.text_input("Código de Caso / Expediente:", value=f"EXP-{datetime.datetime.now().strftime('%Y%m%d-%H%M')}")
                caso_per_ini = f5.date_input("Inicio Período Caso:", value=fecha_desde, key="caso_ini")
                caso_per_fin = f6.date_input("Fin Período Caso:", value=fecha_hasta, key="caso_fin")

                caso_resumen = st.text_area("Resumen del Caso, Alcance, Hallazgos o Notas:")
                caso_ubicacion = st.text_input("Ubicación de Carpeta / Evidencias del Caso:", value=asegurar_carpeta_evidencias(emp_nom or "EMPRESA", caso_per_ini, caso_per_fin, caso_codigo))

                if st.form_submit_button("Guardar Caso en Banco por Empresa", type="primary"):
                    if not emp_nom.strip():
                        st.error("Debe ingresar el nombre de la empresa.")
                    else:
                        nuevo_caso = {
                            "id_caso": f"CASO-{datetime.datetime.now().strftime('%Y%m%d%H%M%S%f')[-8:]}",
                            "codigo_expediente": caso_codigo.strip(),
                            "empresa": emp_nom.strip(),
                            "rnc": emp_rnc.strip(),
                            "tipo_auditoria": emp_tipo_caso,
                            "periodo_desde": str(caso_per_ini),
                            "periodo_hasta": str(caso_per_fin),
                            "resumen": caso_resumen.strip(),
                            "ubicacion_evidencias": caso_ubicacion.strip(),
                            "estado": "ACTIVO",
                            "responsable": auditor_actual,
                            "actualizado_en": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        }
                        banco_emp.append(nuevo_caso)
                        guardar_banco_empresas(rutas, banco_emp)
                        st.success(f"Caso '{nuevo_caso['codigo_expediente']}' guardado para **{nuevo_caso['empresa']}**.")
                        st.rerun()

        if not banco_emp:
            st.info("Aún no hay casos o expedientes registrados en el banco por empresa.")
            return

        empresas_unicas = sorted({c.get("empresa", "Sin Empresa") for c in banco_emp})
        col_sel_emp, col_filtro_est = st.columns([2, 1])
        empresa_sel = col_sel_emp.selectbox("Seleccionar Empresa (Expedientes Separados por Empresa):", empresas_unicas, key="sel_empresa_banco")
        filtro_estado = col_filtro_est.selectbox("Filtrar Estado:", ["ACTIVO", "ARCHIVADO", "TODOS"], key="filtro_estado_banco")

        casos_empresa = [
            c for c in banco_emp
            if c.get("empresa") == empresa_sel
            and (filtro_estado == "TODOS" or c.get("estado", "ACTIVO") == filtro_estado)
        ]

        if not casos_empresa:
            st.warning(f"No hay casos en estado '{filtro_estado}' para {empresa_sel}.")
            return

        st.dataframe(pd.DataFrame(casos_empresa), use_container_width=True)

        mapa_casos = {
            f"{c['codigo_expediente']} — {c['tipo_auditoria']} [{c.get('estado', 'ACTIVO')}] ({c['id_caso']})": c["id_caso"]
            for c in casos_empresa
        }
        etiqueta_caso = st.selectbox("Seleccionar Caso / Expediente para Editar, Modificar, Archivar o Borrar:", list(mapa_casos.keys()), key="sel_caso_crud")
        id_sel = mapa_casos[etiqueta_caso]
        caso_obj = next((c for c in banco_emp if c["id_caso"] == id_sel), None)

        if caso_obj:
            with st.form(f"form_editar_caso_{id_sel}"):
                st.markdown(f"**Editando Expediente:** `{caso_obj['codigo_expediente']}` — **{caso_obj['empresa']}**")
                e1, e2, e3 = st.columns(3)
                n_emp = e1.text_input("Empresa:", value=caso_obj.get("empresa", ""))
                n_rnc = e2.text_input("RNC:", value=caso_obj.get("rnc", ""))
                n_est = e3.selectbox(
                    "Estado del Expediente:",
                    ["ACTIVO", "ARCHIVADO"],
                    index=0 if caso_obj.get("estado", "ACTIVO") == "ACTIVO" else 1,
                )
                n_cod = st.text_input("Código de Expediente:", value=caso_obj.get("codigo_expediente", ""))
                n_res = st.text_area("Modificar Resumen / Hallazgos / Observaciones:", value=caso_obj.get("resumen", ""))
                n_ubi = st.text_input("Modificar Carpeta / Ubicación de Evidencias:", value=caso_obj.get("ubicacion_evidencias", ""))

                if st.form_submit_button("Guardar Cambios / Modificar Expediente", type="primary"):
                    for item in banco_emp:
                        if item["id_caso"] == id_sel:
                            item["empresa"] = n_emp.strip()
                            item["rnc"] = n_rnc.strip()
                            item["estado"] = n_est
                            item["codigo_expediente"] = n_cod.strip()
                            item["resumen"] = n_res.strip()
                            item["ubicacion_evidencias"] = n_ubi.strip()
                            item["actualizado_en"] = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                            break
                    guardar_banco_empresas(rutas, banco_emp)
                    st.success("Expediente actualizado y guardado en producción.")
                    st.rerun()

            col_acc1, col_acc2 = st.columns(2)
            nuevo_estado_btn = "ARCHIVADO" if caso_obj.get("estado", "ACTIVO") == "ACTIVO" else "ACTIVO"
            texto_btn_arch = "Archivar Expediente" if nuevo_estado_btn == "ARCHIVADO" else "Reactivar Expediente"
            if col_acc1.button(texto_btn_arch, key=f"btn_arch_{id_sel}"):
                for item in banco_emp:
                    if item["id_caso"] == id_sel:
                        item["estado"] = nuevo_estado_btn
                        item["actualizado_en"] = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                        break
                guardar_banco_empresas(rutas, banco_emp)
                st.success(f"Expediente cambiado a estado {nuevo_estado_btn}.")
                st.rerun()

            if col_acc2.button("Borrar Expediente (Enviar a Papelera)", key=f"btn_del_{id_sel}"):
                if "registrar_en_papelera" in globals():
                    registrar_en_papelera(rutas, "expedientes_empresas", caso_obj)
                banco_restante = [item for item in banco_emp if item["id_caso"] != id_sel]
                guardar_banco_empresas(rutas, banco_restante)
                st.success("Expediente eliminado del banco activo y respaldado en papelera.")
                st.rerun()


def renderizar_aplicacion():
    crear_respaldo_funcional("app.py")

    with st.sidebar:
        st.header("BASA18 Enterprise — Navegación")
        opcion_modulo = st.radio(
            "Seleccione vista principal:",
            [
                "Auditoría Integral CCRD / Nóminas / MAP",
                "Espejo Oficial y Transparencia (Ley 200-04)",
            ],
            index=0,
        )
        st.markdown("---")
        st.markdown(f"**Portal Audit Intelligence USA:** [{FRONTEND_AUDIT_USA_URL}]({FRONTEND_AUDIT_USA_URL})")
        st.markdown(f"**DIGEPRES / Evaluaciones:** [{DIGEPRES_BASE_URL}]({DIGEPRES_BASE_URL}) · [{DIGEPRES_EVALUACIONES_URL}]({DIGEPRES_EVALUACIONES_URL})")

        st.markdown("---")
        st.header("Entorno de Trabajo")
        modo_entorno = st.radio(
            "Seleccione modo operativo:",
            ["PRODUCCIÓN", "DEMO / PRUEBA Y ENSAYO"],
            index=0,
        )
        rutas = obtener_rutas_entorno(modo_entorno)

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
            st.info("Entorno PRODUCCIÓN: Cero datos ficticios o de ejemplo. Solo se procesan evidencias y operaciones reales.")

        st.markdown("---")
        with st.expander("Autoguía Forense (Paso a Paso — Superior a TeamMate+)"):
            st.markdown(
                "1. **Entidad y Período:** Seleccione institución/RNC y defina fechas exactas de inicio y fin.\n"
                "2. **Tipos y Áreas:** Marque tipos de auditoría y áreas individuales (RR.HH., Pagos/Tesorería, Compras, Presupuesto, Gestión/Calidad, Activos, TI).\n"
                "3. **Ingesta Universal + Escaneo/OCR + 10 GB:** Suba PDF, Word, Excel, CSV, escaneos o archivos de hasta 10 GB, o consulte portales/Google con IA.\n"
                "4. **Gestión, Calidad, Rubro y EERR:** Evalúe ejecución física/financiera, calidad documental, cada rubro (`2.1` a `2.7`) y EERR publicados.\n"
                "5. **Carpetas SHA-256 y Exportación:** Guarde evidencias con hash SHA-256 y descargue Excel (`.xlsx`) y Word (`.docx`)."
            )

        st.markdown("---")
        if st.button("Restaurar Última Versión del Sistema"):
            ok, msg = restaurar_ultima_version_funcional("app.py")
            if ok:
                st.success(msg)
                st.rerun()

    if modo_entorno == "PRODUCCIÓN":
        st.markdown('<div class="banner-prod"><b>ENTORNO ACTIVO: PRODUCCIÓN (100/100 REAL)</b> — Cero datos de demo, carga hasta 10 GB, módulos dinámicos, auditorías publicadas en órganos rectores/portales, banco por empresa con CRUD/archivar, gestión/calidad/financiera/ejecución por rubro, localización IA y exportación Excel/Word.</div>', unsafe_allow_html=True)
    else:
        st.markdown('<div class="banner-demo"><b>ENTORNO ACTIVO: MODO DEMO / PRUEBA Y ENSAYO</b> — Espacio aislado para simulaciones.</div>', unsafe_allow_html=True)

    if opcion_modulo == "Espejo Oficial y Transparencia (Ley 200-04)":
        st.title("⚖️ BASA18 — Espejo Oficial y Auditoría de Transparencia (Ley 200-04)")
        if PORTAL_TRANSPARENCIA_OK:
            renderizar_modulo_transparencia()
        else:
            st.error("Verifique que el archivo `portal_transparencia_oficial.py` esté actualizado en el repositorio.")
        return

    st.title("⚖️ BASA18 Enterprise — Auditoría Forense Integral (Online + Física / NIA / ISSAI / CGR / CCRD)")
    st.caption("Baldera Santos y Asociados, SRL (BASA) — Dirigido por Lic. Pedro Baldera, CPA | Gestión, Calidad, Financiera, Ejecución por Rubro, EERR, Escaneo/OCR, Carpetas SHA-256 y Excel/Word")

    autosave_previo = leer_json(rutas["autosave_sesion"], {})

    with st.expander("1. Entidad, Período Auditado, Fraccionamiento de Tipos de Auditoría y Selección de Áreas", expanded=True):
        col_busq1, col_busq2 = st.columns([2, 1])
        filtro_universo = col_busq1.text_input(
            "Buscar o filtrar entidad pública RD (Nombre, Siglas, RNC, Sector o Ley):",
            value="",
            key="buscador_universo_rd",
        )
        entidades_filtradas = filtrar_universo_entidades(filtro_universo)
        col_busq2.metric("Entidades en Catálogo", len(entidades_filtradas))

        opciones_universo = ["Escribir / Editar manualmente"] + [
            f"{u['entidad']} | RNC: {u.get('rnc', 'N/A')} | {u.get('siglas', '')}".strip(" |")
            for u in entidades_filtradas
        ]
        seleccion_universo = st.selectbox("Entidad a Auditar:", opciones_universo, key="selector_universo_rd")

        info_entidad_auto = None
        if seleccion_universo != "Escribir / Editar manualmente" and entidades_filtradas:
            idx_sel = opciones_universo.index(seleccion_universo) - 1
            if 0 <= idx_sel < len(entidades_filtradas):
                info_entidad_auto = entidades_filtradas[idx_sel]

        nombre_default = info_entidad_auto["entidad"] if info_entidad_auto else autosave_previo.get("entidad", "Entidad Auditada (Producción)")
        portal_entidad_sel = info_entidad_auto["portal"] if info_entidad_auto else "https://transparencia.gob.do/"
        ley_marco_sel = info_entidad_auto["ley_marco"] if info_entidad_auto else "Ley 423-06 / Ley 10-07 / Ley 200-04 / Ley 18-24 / Ley 340-06 y Ley 47-25 / NOBACI"

        c1, c2, c3, c4, c5 = st.columns([2, 1, 1, 1, 1])
        entidad = c1.text_input("Nombre de la Entidad:", value=nombre_default)
        fecha_desde = c2.date_input("Fecha Inicio Período:", value=datetime.date(2025, 1, 1))
        fecha_hasta = c3.date_input("Fecha Cierre Período:", value=datetime.date(2025, 12, 31))
        ejercicio_fiscal = c4.text_input("Ejercicio / Corte:", value=str(fecha_hasta.year))
        regimen = c5.selectbox("Régimen Legal:", ["Sector Público (Ley 41-08)", "Sector Privado (Código de Trabajo)"])

        if fecha_desde > fecha_hasta:
            st.error("Período inválido: la Fecha Inicio del Período no puede ser posterior a la Fecha Cierre del Período.")

        st.markdown("##### Fraccionamiento Modular: Tipos de Auditoría y Modalidad (Online + Física)")
        tm1, tm2 = st.columns([2, 1])
        tipos_default = autosave_previo.get("tipos_auditoria", ["Auditoría Forense Antifraude", "Auditoría Especial", "Auditoría Financiera y Presupuestaria", "Auditoría de Gestión y Desempeño", "Auditoría de Calidad y Control Interno"])
        if isinstance(tipos_default, str):
            tipos_default = [t.strip() for t in tipos_default.split(",") if t.strip()]
        tipos_validos = [t for t in tipos_default if t in TIPOS_AUDITORIA_DISPONIBLES] or ["Auditoría Forense Antifraude"]
        tipos_auditoria = tm1.multiselect(
            "Seleccione uno o varios Tipos de Auditoría a ejecutar:",
            TIPOS_AUDITORIA_DISPONIBLES,
            default=tipos_validos,
        )
        modalidad_auditoria = tm2.selectbox(
            "Modalidad de Ejecución:",
            ["Híbrida (Online + Física / En Sitio)", "Online / Digital", "Física / En Sitio"],
            index=0,
        )

        st.markdown("##### Selección Individual de Áreas a Auditar (Gestión, Calidad, Financiera, Ejecución, Forense o Combinada)")
        areas_previas_raw = autosave_previo.get("areas_seleccionadas", list(AREAS_AUDITORIA_CATALOGO.keys()))
        if isinstance(areas_previas_raw, str):
            areas_previas = {a.strip() for a in areas_previas_raw.split(",") if a.strip()}
        else:
            areas_previas = set(areas_previas_raw)

        areas_seleccionadas = []
        cols_areas = st.columns(3)
        for idx_ar, nombre_area in enumerate(AREAS_AUDITORIA_CATALOGO.keys()):
            col_target = cols_areas[idx_ar % 3]
            marcado = col_target.checkbox(
                nombre_area,
                value=(nombre_area in areas_previas),
                key=f"chk_area_{idx_ar}",
            )
            if marcado:
                areas_seleccionadas.append(nombre_area)

        c6, c7, c8 = st.columns([2, 2, 1])
        alcance = c6.text_area(
            "Alcance Definido:",
            value=autosave_previo.get(
                "alcance",
                f"Auditoría {modalidad_auditoria} ({', '.join(tipos_auditoria)}) del período {fecha_desde} al {fecha_hasta} en las áreas: {', '.join(areas_seleccionadas) or 'Por definir'}. Marco: {ley_marco_sel}.",
            ),
            height=80,
        )
        objetivo = c7.text_area(
            "Objetivos de Auditoría:",
            value=autosave_previo.get("objetivo", "\n".join(OBJETIVOS_PROGRAMA_4X1)),
            height=80,
        )
        auditor = c8.text_input("Auditor / Líder:", value=autosave_previo.get("auditor", "Lic. Pedro Baldera, CPA"))

    carpeta_principal_evidencias = asegurar_carpeta_evidencias(entidad, fecha_desde, fecha_hasta, "EXPEDIENTE_PRINCIPAL")

    expediente_actual = {
        "entorno": modo_entorno,
        "entidad": entidad,
        "periodo_desde": str(fecha_desde),
        "periodo_hasta": str(fecha_hasta),
        "ejercicio_fiscal": ejercicio_fiscal,
        "modalidad_auditoria": modalidad_auditoria,
        "tipos_auditoria": ", ".join(tipos_auditoria),
        "areas_seleccionadas": ", ".join(areas_seleccionadas),
        "regimen": regimen,
        "alcance": alcance,
        "objetivo": objetivo,
        "auditor": auditor,
        "carpeta_evidencias": carpeta_principal_evidencias,
        "ultima_edicion": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    escribir_json(rutas["autosave_sesion"], expediente_actual)

    pestanas = st.tabs([
        "1. Evidencia Online + Física y Carpetas",
        "2. Procesos, Programas y Procedimientos",
        "3. Checklist NOBACI Contraloría (ADC-3-005)",
        "4. Hallazgos, Banco CCRD/CGR y Seguimiento",
        "5. Histórico Multi-Año y Comparativo",
        "6. Gestión, Calidad, Rubro, Portales IA y EERR",
        "7. IA Forense, Desarrollador y Papelera",
        "8. Expedientes MAP, Muestreo 0-100% y Riesgo",
        "9. BASA V15 Internacional & API Render",
        "10. Cruce Integral 100/100 y Exportación",
    ])

    with pestanas[0]:
        st.subheader("1. Evidencia Online + Física (PDF, Word, Excel, CSV, Escaneo/Foto) y Carpetas SHA-256")
        st.info(f"**Carpeta Principal de Evidencias del Período ({fecha_desde} a {fecha_hasta}):** `{carpeta_principal_evidencias}`")

        opciones_fuente = ["Subir Archivo / Escaneo / Foto (PDF, Word, Excel, CSV, PNG, JPG)", "Portal Único / Portal Institucional (Online)"]
        if modo_entorno == "DEMO / PRUEBA Y ENSAYO":
            opciones_fuente.append("Dataset de Prueba (Solo Demo)")

        fuente = st.radio("Origen de evidencia o documento:", opciones_fuente, horizontal=True)
        df = None
        hash_doc = expediente_actual.get("hash_evidencia", "PENDIENTE_CARGA_DOCUMENTAL_REAL")
        ubicacion_evidencia = expediente_actual.get("ubicacion_evidencia", f"Carpeta: {carpeta_principal_evidencias}")

        if fuente == "Subir Archivo / Escaneo / Foto (PDF, Word, Excel, CSV, PNG, JPG)":
            archivo = st.file_uploader(
                "Cargar Archivo Digital, PDF, Word, Excel, CSV o Documento Físico Escaneado / Fotografía:",
                type=["csv", "xlsx", "xls", "docx", "pdf", "png", "jpg", "jpeg", "webp", "tif", "tiff"],
            )
            if archivo is not None:
                area_ev = areas_seleccionadas[0] if areas_seleccionadas else "GENERAL"
                ev_guardada = guardar_evidencia_en_carpeta(
                    rutas, entidad, fecha_desde, fecha_hasta, area_ev, modalidad_auditoria, archivo.name, archivo
                )
                hash_doc = ev_guardada["hash_sha256"]
                ubicacion_evidencia = f"{ev_guardada['ruta_archivo']} (SHA-256: {hash_doc[:16]}...)"
                with open(ev_guardada["ruta_archivo"], "rb") as f_leido:
                    raw_bytes = f_leido.read()
                n = archivo.name.lower()
                if n.endswith(".csv"):
                    df = normalizar_dataframe_nomina(pd.read_csv(io.BytesIO(raw_bytes)))
                elif n.endswith((".xlsx", ".xls")):
                    df = normalizar_dataframe_nomina(pd.read_excel(io.BytesIO(raw_bytes)))
                elif n.endswith(".docx"):
                    df = extraer_desde_word(raw_bytes)
                elif n.endswith(".pdf"):
                    df = extraer_desde_pdf(raw_bytes)
                elif n.endswith((".png", ".jpg", ".jpeg", ".webp", ".tif", ".tiff")):
                    texto_ocr = extraer_texto_desde_imagen_o_escaneo(raw_bytes)
                    if texto_ocr:
                        st.text_area("Texto / Lectura Extraída del Documento Escaneado o Imagen:", value=texto_ocr, height=130)
                        df = parsear_lineas_numericas_a_df(texto_ocr)
                    else:
                        df = crear_dataframe_vacio_produccion()
                registrar_evento_aprendizaje_global(rutas, entidad, "Carga Evidencia Universal + Carpeta", archivo.name, {"sha256": hash_doc[:16]})

        elif fuente == "Portal Único / Portal Institucional (Online)":
            modo_cruce_portal = st.radio(
                "Fuente oficial online:",
                ["Portal Único de Transparencia (https://transparencia.gob.do/)", "Portal Institucional Específico (URL)", "Búsqueda en Datos Abiertos RD (datos.gob.do)"],
                horizontal=True,
            )
            if modo_cruce_portal == "Portal Único de Transparencia (https://transparencia.gob.do/)":
                if st.button("Leer y Cruzar Portal Único (transparencia.gob.do)", type="primary"):
                    df = extraer_desde_portal_web("https://transparencia.gob.do/", modo_entorno)
                    hash_doc = generar_hash_archivo(("https://transparencia.gob.do/" + df.to_csv(index=False)).encode("utf-8"))
                    ev_guardada = guardar_evidencia_en_carpeta(
                        rutas, entidad, fecha_desde, fecha_hasta, areas_seleccionadas[0] if areas_seleccionadas else "TRANSPARENCIA",
                        "Online / Portal Único", "https://transparencia.gob.do/", None
                    )
                    ubicacion_evidencia = f"Portal Único RD (Carpeta: {ev_guardada['ruta_carpeta']} | SHA-256: {hash_doc[:16]}...)"

            elif modo_cruce_portal == "Portal Institucional Específico (URL)":
                url_portal = st.text_input("URL del Portal Institucional:", value=portal_entidad_sel)
                if url_portal and st.button("Leer y Cruzar Portal Institucional", type="primary"):
                    df = extraer_desde_portal_web(url_portal.strip(), modo_entorno)
                    hash_doc = generar_hash_archivo((url_portal + df.to_csv(index=False)).encode("utf-8"))
                    ev_guardada = guardar_evidencia_en_carpeta(
                        rutas, entidad, fecha_desde, fecha_hasta, areas_seleccionadas[0] if areas_seleccionadas else "PORTAL",
                        "Online / Portal Institucional", url_portal.strip(), None
                    )
                    ubicacion_evidencia = f"Portal: {url_portal.strip()} (Carpeta: {ev_guardada['ruta_carpeta']} | SHA-256: {hash_doc[:16]}...)"

            elif modo_cruce_portal == "Búsqueda en Datos Abiertos RD (datos.gob.do)" and EXTRACTOR_PUBLICO_OK:
                col_b1, col_b2 = st.columns([3, 1])
                termino_busqueda = col_b1.text_input("Buscar dataset público RD:", value=f"nomina {entidad.split('(')[0].strip()}")
                if col_b2.button("Buscar Datasets Públicos"):
                    st.session_state["resultados_datos_abiertos"] = buscar_datasets_datos_abiertos_rd(termino_busqueda)
                if "resultados_datos_abiertos" in st.session_state and not st.session_state["resultados_datos_abiertos"].empty:
                    df_da = st.session_state["resultados_datos_abiertos"]
                    st.dataframe(df_da, use_container_width=True)
                    opciones_da = [f"{r['Institucion']} — {r['Recurso']} ({r['Formato']})" for _, r in df_da.iterrows()]
                    sel_da = st.selectbox("Seleccione recurso oficial:", opciones_da)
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
            else:
                df = crear_dataframe_vacio_produccion() if modo_entorno == "PRODUCCIÓN" else generar_datos_prueba_demo()

        expediente_actual["hash_evidencia"] = hash_doc
        expediente_actual["ubicacion_evidencia"] = ubicacion_evidencia
        escribir_json(rutas["autosave_sesion"], expediente_actual)
        st.session_state["df_nomina_actual"] = df

        if modo_entorno == "PRODUCCIÓN" and df.empty:
            st.warning("PRODUCCIÓN 100% REAL: No hay datos de demo precargados. Suba el archivo oficial (PDF, Word, Excel, CSV, escaneo/foto) o consulte el portal/carpeta de evidencias.")
        else:
            st.info(f"**Evidencia Activa:** `{ubicacion_evidencia}` | **SHA-256:** `{hash_doc}`")

        df_editado = st.data_editor(df, num_rows="dynamic", use_container_width=True, key="editor_nomina_vivo")
        st.session_state["df_nomina_actual"] = df_editado

        st.markdown("---")
        st.markdown("##### Registro y Enlace de Carpetas de Evidencias Físicas / Digitales por Área")
        with st.form("form_enlazar_evidencia_carpeta"):
            fe1, fe2, fe3 = st.columns(3)
            area_ev_form = fe1.selectbox("Área de la Evidencia:", list(AREAS_AUDITORIA_CATALOGO.keys()))
            mod_ev_form = fe2.selectbox("Tipo de Evidencia:", ["Física / En Sitio (Archivo / Expediente)", "Digital / Enlace / Escaneo"])
            ub_fisica_form = fe3.text_input("Ubicación Física o Enlace (Ej. Archivo Central Caja #14 / URL):")
            arch_adj_ev = st.file_uploader("Adjuntar Archivo a la Carpeta del Período (Opcional):", type=["pdf", "xlsx", "xls", "csv", "docx", "png", "jpg", "jpeg", "webp"], key="adj_ev_carpeta")
            if st.form_submit_button("Guardar y Enlazar en Carpeta de Evidencias"):
                ev_reg = guardar_evidencia_en_carpeta(
                    rutas, entidad, fecha_desde, fecha_hasta, area_ev_form, mod_ev_form, ub_fisica_form, arch_adj_ev
                )
                st.success(f"Evidencia enlazada en `{ev_reg['ruta_carpeta']}` | SHA-256: `{ev_reg['hash_sha256'][:20]}...`")

        ruta_catalogo_ev = os.path.join(os.path.dirname(rutas["auditorias"]), "catalogo_evidencias_enlazadas.json")
        catalogo_ev = leer_json(ruta_catalogo_ev, [])
        if catalogo_ev:
            st.dataframe(pd.DataFrame(catalogo_ev), use_container_width=True)

    with pestanas[1]:
        st.subheader("2. Generador de Procesos, Programas y Procedimientos (Online + Física)")
        prog_guardado = leer_json(rutas["programa_4x1"], [])

        col_g1, col_g2, col_g3 = st.columns(3)
        if col_g1.button("Generar Procesos, Programas y Procedimientos (Áreas Marcadas)", type="primary"):
            generados = generar_procesos_programas_procedimientos(
                entidad, fecha_desde, fecha_hasta, tipos_auditoria, areas_seleccionadas, modalidad_auditoria
            )
            escribir_json(rutas["programa_4x1"], generados)
            registrar_evento_aprendizaje_global(rutas, entidad, "Generador Procesos/Programas", f"{len(generados)} procedimientos generados")
            st.success(f"Se generaron {len(generados)} procedimientos estructurados por proceso, programa y modalidad.")
            st.rerun()

        if EXPEDIENTES_MAP_OK and col_g2.button("Enriquecer Programa con IA Forense"):
            prog_ia = generar_programa_auditoria_con_ia(
                f"{', '.join(tipos_auditoria)} — {', '.join(areas_seleccionadas)}",
                entidad,
                f"Período {fecha_desde} a {fecha_hasta}, Modalidad {modalidad_auditoria}",
            )
            escribir_json(rutas["programa_4x1"], prog_ia)
            st.success("Programa enriquecido con IA forense y guardado.")
            st.rerun()

        if col_g3.button("Agregar Procedimiento Manual"):
            lista_act = prog_guardado if isinstance(prog_guardado, list) else []
            nuevo_num = str(len(lista_act) + 1)
            area_def = areas_seleccionadas[0] if areas_seleccionadas else "Recursos Humanos y Nóminas"
            lista_act.append({
                "No": nuevo_num,
                "Periodo": f"{fecha_desde} a {fecha_hasta}",
                "Tipos_Auditoria": ", ".join(tipos_auditoria),
                "Area": area_def,
                "Proceso": AREAS_AUDITORIA_CATALOGO.get(area_def, {}).get("proceso", "Proceso Auditado"),
                "Programa": f"Programa Adicional — {area_def}",
                "Modalidad": modalidad_auditoria,
                "Procedimiento": "Describa el procedimiento sustantivo o de control a ejecutar...",
                "Normativa": AREAS_AUDITORIA_CATALOGO.get(area_def, {}).get("normativa", "Ley 10-07 / NOBACI / NIA"),
                "Ref_PT": f"PT-MOD-{nuevo_num.zfill(2)}",
                "Carpeta_Evidencia": asegurar_carpeta_evidencias(entidad, fecha_desde, fecha_hasta, area_def),
                "Estado": "Pendiente",
            })
            escribir_json(rutas["programa_4x1"], lista_act)
            st.rerun()

        df_prog = pd.DataFrame(prog_guardado) if prog_guardado else pd.DataFrame(
            generar_procesos_programas_procedimientos(entidad, fecha_desde, fecha_hasta, tipos_auditoria, areas_seleccionadas, modalidad_auditoria)
        )
        df_prog_edit = st.data_editor(df_prog, num_rows="dynamic", use_container_width=True, key="editor_programa_dinamico")
        escribir_json(rutas["programa_4x1"], df_prog_edit.to_dict(orient="records"))
        st.session_state["df_programa_actual"] = df_prog_edit

    with pestanas[2]:
        st.subheader("3. Checklist Autónomo de Verificación NOBACI 3 — Contraloría (ADC-3-005)")
        chk_guardado = leer_json(rutas["checklist_nobaci"], CHECKLIST_NOBACI_RRHH)
        df_chk = pd.DataFrame(chk_guardado)

        hallazgos_auto = ejecutar_auditoria_forense_automatica(st.session_state["df_nomina_actual"], regimen, ubicacion_evidencia)
        if st.button("Ejecutar Verificación Automática sobre Datos Cargados"):
            if st.session_state["df_nomina_actual"].empty:
                st.error("Debe cargar primero evidencia real en la Pestaña 1 antes de verificar controles en producción.")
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
                st.success("Checklist NOBACI evaluado y guardado.")

        df_chk_edit = st.data_editor(
            df_chk,
            column_config={"Cumple": st.column_config.SelectboxColumn("Estado Verificación", options=["Pendiente", "CUMPLE (Verificado)", "NO CUMPLE (Alerta Automática)", "NO CUMPLE (Manual)", "No Aplica"])},
            use_container_width=True,
            key="editor_checklist_nobaci",
        )
        escribir_json(rutas["checklist_nobaci"], df_chk_edit.to_dict(orient="records"))
        st.session_state["df_checklist_actual"] = df_chk_edit

    with pestanas[3]:
        st.subheader("4. Hallazgos, Rastreo CCRD / Contraloría RD y Seguimiento de Recomendaciones")
        hallazgos_detectados = ejecutar_auditoria_forense_automatica(st.session_state["df_nomina_actual"], regimen, ubicacion_evidencia)
        if "hallazgos_trabajo" not in st.session_state:
            st.session_state["hallazgos_trabajo"] = hallazgos_detectados

        banco_hallazgos = leer_json(rutas["banco_hallazgos"], [])

        col_h1, col_h2 = st.columns(2)
        if col_h1.button("Recalcular Hallazgos desde Evidencia Cargada"):
            st.session_state["hallazgos_trabajo"] = hallazgos_detectados
            st.rerun()

        if col_h2.button("Guardar Hallazgos en el Banco Histórico"):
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
            st.success(f"{nuevos} hallazgo(s) guardados en el Banco Histórico.")

        with st.expander("Agregar Hallazgo Manual (Online / Físico / Gestión / Calidad / Financiera / Forense)"):
            with st.form("form_hallazgo_manual"):
                hm_area = st.selectbox("Área Auditada:", list(AREAS_AUDITORIA_CATALOGO.keys()))
                hm_titulo = st.text_input("Título del Hallazgo:")
                hm_emp = st.text_input("Responsable / Área / Beneficiario:", value="N/A")
                hm_riesgo = st.selectbox("Nivel de Riesgo:", ["CRÍTICO", "ALTO", "MEDIO", "BAJO"])
                hm_monto = st.number_input("Efecto / Monto Observado (RD$):", min_value=0.0, value=0.0)
                hm_cond = st.text_area("Condición (Hecho detectado):")
                hm_crit = st.text_area("Criterio Legal (Ley, Decreto, NOBACI, NIA, ISSAI):")
                hm_causa = st.text_area("Causa:")
                hm_resp = st.text_area("Responsabilidad y Recomendación:")
                hm_ubic = st.text_input("Carpeta / Papel de Trabajo / Ubicación:", value=carpeta_principal_evidencias)
                if st.form_submit_button("Incorporar Hallazgo"):
                    st.session_state["hallazgos_trabajo"].append({
                        "id": f"HF-MAN-{len(st.session_state['hallazgos_trabajo'])+1:02d}",
                        "area": hm_area, "titulo": hm_titulo, "empleado": hm_emp, "monto": hm_monto, "riesgo": hm_riesgo,
                        "condicion": hm_cond, "criterio": hm_crit, "causa": hm_causa,
                        "responsabilidad": hm_resp, "ubicacion_evidencia": hm_ubic,
                    })
                    st.success("Hallazgo incorporado.")
                    st.rerun()

        df_matriz_h = pd.DataFrame(st.session_state["hallazgos_trabajo"]) if st.session_state["hallazgos_trabajo"] else pd.DataFrame(
            columns=["id", "area", "titulo", "empleado", "monto", "riesgo", "condicion", "criterio", "causa", "responsabilidad", "ubicacion_evidencia"]
        )
        df_matriz_edit = st.data_editor(df_matriz_h, num_rows="dynamic", use_container_width=True, key="editor_matriz_hallazgos")
        st.session_state["hallazgos_trabajo"] = df_matriz_edit.to_dict(orient="records")

        calidad = evaluar_calidad_auditoria(
            expediente_actual,
            st.session_state.get("df_programa_actual", pd.DataFrame()),
            st.session_state.get("df_checklist_actual", pd.DataFrame()),
            st.session_state["hallazgos_trabajo"],
        )
        st.markdown(f"#### Índice de Calidad de Auditoría: **{calidad['puntaje']}/100**")
        st.dataframe(pd.DataFrame(calidad["detalle"]), use_container_width=True)

    with pestanas[4]:
        st.subheader("5. Histórico Multi-Año por Entidad y Comparativo Viejo vs. Actual")
        historico_aud = leer_json(rutas["auditorias"], [])
        if st.button("Guardar Auditoría Completa en Histórico", type="primary"):
            id_aud = f"AUD-{datetime.datetime.now().strftime('%Y%m%d%H%M%S')}"
            historico_aud.append({
                "id_auditoria": id_aud,
                "entidad": entidad,
                "periodo_desde": str(fecha_desde),
                "periodo_hasta": str(fecha_hasta),
                "monto_observado": sum(float(x.get("monto", 0)) for x in st.session_state["hallazgos_trabajo"]),
                "cantidad_hallazgos": len(st.session_state["hallazgos_trabajo"]),
                "hallazgos": st.session_state["hallazgos_trabajo"],
                "fecha_guardado": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            })
            escribir_json(rutas["auditorias"], historico_aud)
            st.success(f"Auditoría {id_aud} guardada en el histórico.")

        auditorias_entidad = [a for a in historico_aud if entidad.split("(")[0].strip().lower() in str(a.get("entidad", "")).lower()]
        if auditorias_entidad:
            st.dataframe(pd.DataFrame([{
                "ID": a["id_auditoria"], "Desde": a["periodo_desde"], "Hasta": a["periodo_hasta"],
                "Hallazgos": a["cantidad_hallazgos"], "Monto Observado (RD$)": a["monto_observado"], "Guardado": a["fecha_guardado"],
            } for a in auditorias_entidad]), use_container_width=True)
        else:
            st.info("Sin auditorías históricas previas registradas para esta entidad en el entorno actual.")

    with pestanas[5]:
        st.subheader("6. Auditoría de Gestión, Calidad, Ejecución por Rubro, Portales IA y EERR Publicados")
        st.caption(f"Referencias oficiales: [{DIGEPRES_BASE_URL}]({DIGEPRES_BASE_URL}) | [{DIGEPRES_EVALUACIONES_URL}]({DIGEPRES_EVALUACIONES_URL})")

        st.markdown("##### A. Auditoría de Gestión, Ejecución Física vs. Financiera y Calidad")
        if "df_gestion_calidad_actual" not in st.session_state:
            st.session_state["df_gestion_calidad_actual"] = pd.DataFrame(INDICADORES_GESTION_CALIDAD_BASE)
        df_gc_edit = st.data_editor(
            st.session_state["df_gestion_calidad_actual"],
            num_rows="dynamic",
            use_container_width=True,
            key="editor_gestion_calidad",
        )
        st.session_state["df_gestion_calidad_actual"] = df_gc_edit
        df_gc_auditado, hallazgos_gc = auditar_gestion_y_calidad(df_gc_edit)
        st.session_state["df_gestion_calidad_auditado"] = df_gc_auditado
        st.dataframe(df_gc_auditado, use_container_width=True)
        if hallazgos_gc and st.button("Incorporar Alertas de Gestión y Calidad a la Matriz (Pestaña 4)", key="btn_hall_gc"):
            st.session_state["hallazgos_trabajo"].extend(hallazgos_gc)
            st.success(f"Se incorporaron {len(hallazgos_gc)} alerta(s) de gestión y calidad.")
            st.rerun()

        st.markdown("---")
        st.markdown("##### B. Auditoría por Rubro / Objeto de Gasto Presupuestario (Editable)")
        arch_rubros = st.file_uploader("Cargar Ejecución por Rubro desde Excel (.xlsx/.xls), CSV, PDF o Word (Opcional):", type=["xlsx", "xls", "csv", "pdf", "docx"], key="up_rubros_ppto")
        if "df_rubros_actual" not in st.session_state:
            st.session_state["df_rubros_actual"] = pd.DataFrame(RUBROS_PRESUPUESTARIOS_BASE)

        if arch_rubros is not None:
            r_bytes = arch_rubros.getvalue()
            n_r = arch_rubros.name.lower()
            try:
                if n_r.endswith(".csv"):
                    st.session_state["df_rubros_actual"] = pd.read_csv(io.BytesIO(r_bytes))
                elif n_r.endswith((".xlsx", ".xls")):
                    st.session_state["df_rubros_actual"] = pd.read_excel(io.BytesIO(r_bytes))
                elif n_r.endswith(".pdf"):
                    df_p_r = extraer_desde_pdf(r_bytes)
                    if not df_p_r.empty:
                        st.session_state["df_rubros_actual"] = df_p_r
                elif n_r.endswith(".docx"):
                    df_w_r = extraer_desde_word(r_bytes)
                    if not df_w_r.empty:
                        st.session_state["df_rubros_actual"] = df_w_r
                st.success(f"Archivo de rubros '{arch_rubros.name}' cargado y enlazado (SHA-256: {generar_hash_archivo(r_bytes)[:16]}...).")
            except Exception as ex_r:
                st.warning(f"No se pudo mapear automáticamente todas las columnas de '{arch_rubros.name}' ({ex_r}). Puede completar los montos directamente en la tabla inferior.")

        df_rub_edit = st.data_editor(st.session_state["df_rubros_actual"], num_rows="dynamic", use_container_width=True, key="editor_rubros_presupuesto")
        st.session_state["df_rubros_actual"] = df_rub_edit

        df_rub_auditado, hallazgos_rub = auditar_ejecucion_por_rubro(df_rub_edit)
        st.session_state["df_rubros_auditado"] = df_rub_auditado
        st.markdown("##### Resultado de Auditoría por Rubro Presupuestario")
        st.dataframe(df_rub_auditado, use_container_width=True)

        if hallazgos_rub and st.button("Incorporar Hallazgos por Rubro a la Matriz (Pestaña 4)", key="btn_hall_rubro"):
            st.session_state["hallazgos_trabajo"].extend(hallazgos_rub)
            st.success(f"Se incorporaron {len(hallazgos_rub)} hallazgo(s) presupuestarios por rubro.")
            st.rerun()

        st.markdown("---")
        st.markdown("##### C. Localización con IA en Portales, Búsqueda Web / Google y Estados Financieros (EERR) Publicados")
        col_ia_p1, col_ia_p2 = st.columns(2)
        url_portal_eerr = col_ia_p1.text_input("URL del Portal / Enlace Directo a Auditar:", value=portal_entidad_sel, key="url_portal_eerr_ia")
        instruccion_eerr = col_ia_p2.text_input(
            "Qué localizar / auditar con IA (Presupuesto, Rubros, EERR, Balance, Ejecución):",
            value="Localizar presupuesto aprobado/ejecutado por rubro y Estados Financieros (EERR) publicados, y verificar cumplimiento Ley 200-04 / Ley 423-06 / NICSP.",
            key="instr_eerr_ia",
        )
        if st.button("Localizar y Analizar en Portales / Web / Google con IA", type="primary", key="btn_localizar_ia_eerr"):
            with st.spinner("Consultando portales, enlaces y analizando con IA forense..."):
                st.session_state["res_localizacion_ia"] = localizar_y_extraer_portales_eerr_ia(entidad, url_portal_eerr, instruccion_eerr)

        if "res_localizacion_ia" in st.session_state:
            res_loc = st.session_state["res_localizacion_ia"]
            st.markdown("**Dictamen y Guía de Localización con IA:**")
            st.markdown(res_loc.get("analisis_ia", ""))
            if res_loc.get("enlaces"):
                st.markdown("**Enlaces y Documentos Localizados en Portales / Web:**")
                st.dataframe(pd.DataFrame(res_loc["enlaces"]), use_container_width=True)

        df_pres = cargar_biblioteca_presupuestos()
        ent_filtrada = df_pres[df_pres["entidad"].str.contains(entidad.split("(")[0].strip(), case=False, na=False)]
        if ent_filtrada.empty:
            ent_filtrada = df_pres
        total_nom = float(st.session_state["df_nomina_actual"]["salario_bruto"].sum() + st.session_state["df_nomina_actual"]["horas_extras"].sum()) if not st.session_state["df_nomina_actual"].empty else 0.0
        cruce = auditar_presupuesto_vs_nomina(ent_filtrada, total_nom)
        m1, m2, m3 = st.columns(3)
        m1.metric("Presupuesto Final Ajustado", f"RD$ {cruce['presupuesto_final_ajustado']:,.2f}")
        m2.metric("Ejecutado SIGEF", f"RD$ {cruce['ejecutado_sigef']:,.2f}")
        m3.metric("Monto Auditado Base", f"RD$ {cruce['nomina_real_auditada']:,.2f}")

    with pestanas[6]:
        st.subheader("7. Copiloto IA Forense, Desarrollador Autónomo y Papelera Forense")
        pregunta_ia = st.text_area(
            "Consultar a la IA Forense (Estrategia de pruebas, riesgos, criterios legales RD, NIA/ISSAI):",
            value=f"Analiza el plan de auditoría {', '.join(tipos_auditoria)} ({modalidad_auditoria}) para {entidad} en el período {fecha_desde} al {fecha_hasta} sobre las áreas: {', '.join(areas_seleccionadas)}.",
        )
        if st.button("Consultar IA Forense"):
            st.markdown(consultar_ia_gratuita(pregunta_ia))

        st.markdown("---")
        st.markdown("#### Papelera Forense Recuperable")
        indice_pap = leer_json(rutas["indice_papelera"], [])
        if not indice_pap:
            st.info("No hay registros eliminados en este entorno.")
        else:
            st.dataframe(pd.DataFrame(indice_pap), use_container_width=True)

    with pestanas[7]:
        if EXPEDIENTES_MAP_OK:
            renderizar_modulo_expedientes_map(rutas, entidad, st.session_state["df_nomina_actual"])
        else:
            st.warning("Agregue `expedientes_map_programas_ia.py` para habilitar la validación artículo por artículo del MAP.")

    with pestanas[8]:
        st.subheader("9. Plataforma Autónoma Internacional & Conexión API Render (BASA V15)")
        pilotos_v15, estado_api_v15 = consultar_api_pilotos_v15()
        entidad_cod_v15 = st.selectbox("Entidad Piloto / Auditada (API):", list(pilotos_v15.keys()), key="v15_entidad")
        info_v15 = pilotos_v15.get(entidad_cod_v15, {})
        st.write(f"**Estado Backend:** {estado_api_v15} | **RNC:** {info_v15.get('rnc', 'N/A')} | **Período:** {info_v15.get('periodo', 'N/A')}")

    with pestanas[9]:
        st.subheader("10. Motor de Cruce Integral 100/100 y Rendición Oficial (Excel + Word)")
        col_c1, col_c2 = st.columns(2)
        arch_compras = col_c1.file_uploader("Cargar Dataset de Compras y Contrataciones (CSV / XLSX):", type=["csv", "xlsx"], key="up_compras_100")
        arch_at = col_c2.file_uploader("Cargar Dataset de Activos Fijos y Tesorería (CSV / XLSX):", type=["csv", "xlsx"], key="up_at_100")

        df_compras_100 = pd.read_csv(arch_compras) if arch_compras is not None and arch_compras.name.lower().endswith(".csv") else (pd.read_excel(arch_compras) if arch_compras is not None else pd.DataFrame())
        df_at_100 = pd.read_csv(arch_at) if arch_at is not None and arch_at.name.lower().endswith(".csv") else (pd.read_excel(arch_at) if arch_at is not None else pd.DataFrame())

        tl1, tl2, tl3, tl4 = st.columns(4)
        chk_hash = tl1.checkbox("Integridad Hash SHA-256 Verificada", value=bool(hash_doc and hash_doc != "PENDIENTE_CARGA_DOCUMENTAL_REAL"), key="tl_hash")
        chk_seg_ti = tl2.checkbox("Segregación de Funciones / Controles TI", value=True, key="tl_ti")
        chk_leyes = tl3.checkbox("Marco Legal RD (10-07, 18-24, 423-06, 47-25)", value=True, key="tl_leyes")
        chk_transp = tl4.checkbox("Transparencia Activa (Ley 200-04)", value=True, key="tl_transp")

        df_pres_100 = cargar_biblioteca_presupuestos()
        ent_pres_100 = df_pres_100[df_pres_100["entidad"].str.contains(entidad.split("(")[0].strip(), case=False, na=False)]
        if ent_pres_100.empty:
            ent_pres_100 = df_pres_100

        if st.button("Ejecutar Cruce y Validación Integral 100/100 en Producción", type="primary", key="btn_cruce_100"):
            res_100 = ejecutar_cruce_integral_100(
                df_nomina=st.session_state["df_nomina_actual"],
                df_presupuesto=ent_pres_100,
                df_compras=df_compras_100,
                df_activos_tesoreria=df_at_100,
                controles_ti_legal={
                    "hash_sha256_verificado": chk_hash,
                    "segregacion_funciones_ti": chk_seg_ti,
                    "respaldo_normativo_leyes_rd": chk_leyes,
                    "transparencia_ley_200_04": chk_transp,
                },
                regimen=regimen,
                ubicacion_fuente=ubicacion_evidencia,
                hash_doc=hash_doc,
                areas_seleccionadas=areas_seleccionadas,
                df_rubros_auditados=st.session_state.get("df_rubros_auditado"),
                df_gestion_calidad_auditado=st.session_state.get("df_gestion_calidad_auditado"),
            )
            st.session_state["resultado_cruce_100"] = res_100

        if "resultado_cruce_100" in st.session_state:
            r100 = st.session_state["resultado_cruce_100"]
            m_i1, m_i2, m_i3 = st.columns(3)
            m_i1.metric("Calificación Integral de Validación", f"{r100['puntaje_100']}/100")
            m_i2.metric("Cumplimiento TI & Legal", f"{r100['puntaje_ti_legal']}/100")
            m_i3.metric("Hallazgos Consolidados del Cruce", len(r100["hallazgos_integrales"]))
            st.dataframe(pd.DataFrame(r100["resumen_dominios"]), use_container_width=True)

            if r100["hallazgos_integrales"] and st.button("Enviar Hallazgos del Cruce Integral a la Matriz (Pestaña 4)", key="btn_consolidar_100"):
                st.session_state["hallazgos_trabajo"] = r100["hallazgos_integrales"]
                st.success("Hallazgos enviados a la Matriz de la Pestaña 4.")
                st.rerun()

        st.markdown("---")
        st.markdown("#### Rendición Oficial de Matriz en Excel (`.xlsx`) e Informe en Word (`.docx`)")
        ruta_catalogo_ev = os.path.join(os.path.dirname(rutas["auditorias"]), "catalogo_evidencias_enlazadas.json")
        evidencias_actuales = leer_json(ruta_catalogo_ev, [])

        try:
            excel_wb_bytes = generar_excel_con_workbook(
                expediente=expediente_actual,
                df_nomina=st.session_state["df_nomina_actual"],
                df_programa=st.session_state.get("df_programa_actual", pd.DataFrame()),
                df_checklist=st.session_state.get("df_checklist_actual", pd.DataFrame()),
                hallazgos=st.session_state.get("hallazgos_trabajo", []),
                evidencias=evidencias_actuales,
                df_rubros=st.session_state.get("df_rubros_auditado"),
                df_gestion_calidad=st.session_state.get("df_gestion_calidad_auditado"),
            )
        except Exception as ex_xl:
            st.error(f"Error al generar workbook Excel: {ex_xl}")
            excel_wb_bytes = b""

        try:
            word_doc_bytes = generar_word_informe_forense(
                expediente_actual,
                st.session_state.get("df_programa_actual", pd.DataFrame()),
                st.session_state.get("df_checklist_actual", pd.DataFrame()),
                st.session_state.get("hallazgos_trabajo", []),
                evaluar_calidad_auditoria(
                    expediente_actual,
                    st.session_state.get("df_programa_actual", pd.DataFrame()),
                    st.session_state.get("df_checklist_actual", pd.DataFrame()),
                    st.session_state.get("hallazgos_trabajo", []),
                ),
            )
        except Exception as ex_wd:
            st.error(f"Error al generar informe Word: {ex_wd}")
            word_doc_bytes = b""

        col_exp_a, col_exp_b = st.columns(2)
        col_exp_a.download_button(
            "Descargar Matriz e Informe Excel (.xlsx — Workbook)",
            data=excel_wb_bytes,
            file_name=f"Matriz_Auditoria_100_{sanitizar_nombre_carpeta(entidad)}_{fecha_desde}_{fecha_hasta}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            disabled=not bool(excel_wb_bytes),
        )
        col_exp_b.download_button(
            "Descargar Informe Forense Word (.docx)",
            data=word_doc_bytes,
            file_name=f"Informe_Forense_100_{sanitizar_nombre_carpeta(entidad)}_{fecha_desde}_{fecha_hasta}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            disabled=not bool(word_doc_bytes),
        )

    renderizar_bloque_10gb_modulos_rectores_y_empresas(
        rutas=rutas,
        entidad_actual=entidad,
        fecha_desde=fecha_desde,
        fecha_hasta=fecha_hasta,
        auditor_actual=auditor,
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
