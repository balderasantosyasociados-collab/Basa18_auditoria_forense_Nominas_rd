import io
import re
import pandas as pd
import requests
from bs4 import BeautifulSoup
import docx
import pdfplumber

COLUMNAS_REQUERIDAS = [
    "cedula", "nombre", "cargo", "salario_bruto",
    "horas_extras", "dias_marcados", "cuenta_banco",
    "instituciones", "tss_reportado", "isr_retenido"
]

def normalizar_dataframe_nomina(df_raw: pd.DataFrame) -> pd.DataFrame:
    """Estandariza columnas desde cualquier formato (CSV, Excel, Word, PDF o Web)."""
    df = df_raw.copy()
    df.columns = [str(c).strip().lower() for c in df.columns]

    mapeo = {
        "cédula": "cedula", "id": "cedula", "documento": "cedula",
        "empleado": "nombre", "servidor": "nombre", "nombres": "nombre",
        "puesto": "cargo", "funcion": "cargo", "posición": "cargo",
        "sueldo": "salario_bruto", "salario": "salario_bruto", "ingreso": "salario_bruto", "sueldo_bruto": "salario_bruto",
        "extras": "horas_extras", "hora_extra": "horas_extras",
        "asistencia": "dias_marcados", "dias": "dias_marcados",
        "cuenta": "cuenta_banco", "banco": "cuenta_banco",
        "tss": "tss_reportado", "isr": "isr_retenido"
    }

    nuevas_cols = {}
    for col in df.columns:
        for clave, destino in mapeo.items():
            if clave in col and destino not in nuevas_cols.values():
                nuevas_cols[col] = destino
                break
    df = df.rename(columns=nuevas_cols)

    # Completar columnas forenses faltantes con valores por defecto auditables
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

    # Limpieza numérica de montos (elimina RD$, comas y espacios)
    for num_col in ["salario_bruto", "horas_extras", "dias_marcados", "instituciones", "isr_retenido"]:
        df[num_col] = (
            df[num_col].astype(str)
            .str.replace(r"[^\d.\-]", "", regex=True)
            .replace("", "0")
            .astype(float)
        )

    df["tss_reportado"] = df["tss_reportado"].fillna(df["salario_bruto"])
    df["tss_reportado"] = (
        df["tss_reportado"].astype(str)
        .str.replace(r"[^\d.\-]", "", regex=True)
        .replace("", "0")
        .astype(float)
    )
    return df[COLUMNAS_REQUERIDAS]


def extraer_desde_word(archivo_bytes: bytes) -> pd.DataFrame:
    """Extrae tablas de nómina desde documentos Microsoft Word (.docx)."""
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
    """Extrae tablas de nómina desde archivos PDF nativos."""
    filas_totales = []
    with pdfplumber.open(io.BytesIO(archivo_bytes)) as pdf:
        for pagina in pdf.pages:
            tablas = pagina.extract_tables()
            for tabla in tablas:
                for fila in tabla:
                    if any(fila):
                        filas_totales.append([str(c or "").strip() for c in fila])
    if len(filas_totales) < 2:
        raise ValueError("No se detectaron tablas estructuradas en el PDF (verifique que no sea imagen escaneada).")
    df = pd.DataFrame(filas_totales[1:], columns=filas_totales[0])
    return normalizar_dataframe_nomina(df)


def extraer_desde_portal_web(url: str) -> pd.DataFrame:
    """Extrae nóminas desde enlaces directos (CSV/XLSX/PDF) o tablas HTML en portales de libre acceso."""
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

    # Si es una página HTML de portal de transparencia institucional, extrae la tabla principal
    tablas_html = pd.read_html(io.BytesIO(resp.content))
    if not tablas_html:
        raise ValueError("El portal web no contiene tablas HTML de nómina accesibles directamente.")
    tabla_mayor = max(tablas_html, key=len)
    return normalizar_dataframe_nomina(tabla_mayor)
