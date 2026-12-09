import streamlit as st
from ai_self_healer import ejecutar_autocuracion

st.set_page_config(
    page_title="BASA18 - Auditoría Forense de Nóminas RD",
    layout="wide",
)

def iniciar_sistema():
    # Importaciones críticas protegidas dentro del flujo principal
    from fpdf import FPDF
    import pandas as pd

    # ==========================================================
    # AQUÍ VA TODO EL CÓDIGO ACTUAL DE TU APLICACIÓN BASA18
    # ==========================================================
    st.title("BASA18 - Sistema de Auditoría Forense de Nóminas RD")
    st.success("Sistema operando al 100/100 con Agente de Autocuración IA activo.")

if __name__ == "__main__":
    try:
        iniciar_sistema()
    except Exception as error_critico:
        ejecutar_autocuracion(error_critico, contexto_modulo="app.py")
        
import pandas as pd
import hashlib
import datetime
import requests
import io
from fpdf import FPDF

# Configuración de página responsiva (Celular y PC)
st.set_page_config(
    page_title="Auditoría Forense Nómina RD",
    page_icon="⚖️",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# Estilos CSS para mejorar visualización en móviles
st.markdown("""
    <style>
    .stAlert {border-radius: 10px;}
    .metric-card {background-color: #f0f2f6; padding: 15px; border-radius: 10px; border-left: 5px solid #003876;}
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

# --- FUNCIONES DE TRAZABILIDAD Y FORENSE ---
def generar_hash_archivo(contenido_bytes):
    return hashlib.sha256(contenido_bytes).hexdigest()

def consultar_ia_gratuita(prompt_texto):
    """Usa Pollinations AI (100% libre, sin API Key) para análisis forense enriquecido."""
    try:
        url = "https://pollinations.ai"
        payload = {
            "messages": [
                {"role": "system", "content": "Eres un Auditor Forense experto en leyes de República Dominicana (Ley 41-08, Dec. 523-09, Ley 10-07, Dec. 491-07, Código de Trabajo, TSS, DGII). Redacta de forma técnica, concisa y objetiva."},
                {"role": "user", "content": prompt_texto}
            ],
            "model": "openai",
            "seed": 42
        }
        resp = requests.post(url, json=payload, timeout=20)
        if resp.status_code == 200:
            return resp.text
        return "Nota: Servicio de IA libre temporalmente ocupado. Se aplicó el dictamen normativo estándar."
    except Exception:
        return "Nota: Modo offline activo. Se aplicó el dictamen normativo estándar de la biblioteca."

def generar_datos_prueba():
    data = [
        {"cedula": "001-0123456-7", "nombre": "Juan Pérez", "cargo": "Analista", "salario_bruto": 65000, "horas_extras": 15000, "dias_marcados": 22, "cuenta_banco": "100200300", "instituciones": 1, "tss_reportado": 65000, "isr_retenido": 4450},
        {"cedula": "001-9876543-2", "nombre": "María Gómez", "cargo": "Asesor", "salario_bruto": 95000, "horas_extras": 0, "dias_marcados": 0, "cuenta_banco": "100200301", "instituciones": 1, "tss_reportado": 95000, "isr_retenido": 10800},
        {"cedula": "001-5555555-5", "nombre": "Carlos Ruiz", "cargo": "Auxiliar", "salario_bruto": 35000, "horas_extras": 32000, "dias_marcados": 20, "cuenta_banco": "100200300", "instituciones": 2, "tss_reportado": 15000, "isr_retenido": 0},
    ]
    return pd.DataFrame(data)

def ejecutar_auditoria(df, regimen):
    hallazgos = []
    # Detectar cuentas duplicadas
    cuentas_dup = df[df.duplicated('cuenta_banco', keep=False)]['cuenta_banco'].unique()

    for idx, row in df.iterrows():
        # Regla 1: Empleado Fantasma (Sin marcaje biométrico)
        if row.get('dias_marcados', 1) == 0 and row['salario_bruto'] > 0:
            hallazgos.append({
                "id": f"HF-{idx+1:03d}-A",
                "regla": "BOTELLA_SIN_MARCAJE",
                "empleado": f"{row['nombre']} ({row['cedula']})",
                "monto": row['salario_bruto'],
                "condicion": f"Se verificó el pago de RD$ {row['salario_bruto']:,.2f} al servidor {row['nombre']} (Cédula {row['cedula']}), quien registra 0 días de asistencia biométrica en el período auditado.",
                "riesgo": "CRÍTICO"
            })
        # Regla 2: Doble asignación (Solo sector público)
        if regimen == "Sector Público (Ley 41-08)" and row.get('instituciones', 1) > 1:
            hallazgos.append({
                "id": f"HF-{idx+1:03d}-B",
                "regla": "DOBLE_ASIGNACION",
                "empleado": f"{row['nombre']} ({row['cedula']})",
                "monto": row['salario_bruto'],
                "condicion": f"La cédula {row['cedula']} ({row['nombre']}) figura percibiendo remuneraciones simultáneas en {row['instituciones']} entidades del Estado por RD$ {row['salario_bruto']:,.2f}.",
                "riesgo": "ALTO"
            })
        # Regla 3: Cuenta bancaria compartida
        if row['cuenta_banco'] in cuentas_dup:
            hallazgos.append({
                "id": f"HF-{idx+1:03d}-C",
                "regla": "CUENTA_COMPARTIDA",
                "empleado": f"{row['nombre']} ({row['cedula']})",
                "monto": row['salario_bruto'],
                "condicion": f"La cuenta bancaria No. {row['cuenta_banco']} recibe pagos de múltiples empleados distintos, incluyendo RD$ {row['salario_bruto']:,.2f} a nombre de {row['nombre']}.",
                "riesgo": "CRÍTICO"
            })
        # Regla 4: Horas extras excesivas (>30% salario sin justificación)
        if row.get('horas_extras', 0) > (row['salario_bruto'] * 0.30):
            hallazgos.append({
                "id": f"HF-{idx+1:03d}-D",
                "regla": "HORAS_EXTRAS_EXCESO",
                "empleado": f"{row['nombre']} ({row['cedula']})",
                "monto": row['horas_extras'],
                "condicion": f"Se pagaron RD$ {row['horas_extras']:,.2f} por horas extraordinarias a {row['nombre']}, superando el 30% de su salario ordinario (RD$ {row['salario_bruto']:,.2f}) sin soporte de novedad en expediente.",
                "riesgo": "MEDIO"
            })
        # Regla 5: Evasión TSS / ISR
        if row.get('tss_reportado', row['salario_bruto']) < row['salario_bruto']:
            dif = row['salario_bruto'] - row['tss_reportado']
            hallazgos.append({
                "id": f"HF-{idx+1:03d}-E",
                "regla": "EVASION_TSS_ISR",
                "empleado": f"{row['nombre']} ({row['cedula']})",
                "monto": dif,
                "condicion": f"Diferencia de RD$ {dif:,.2f} entre el salario pagado en nómina (RD$ {row['salario_bruto']:,.2f}) y el salario cotizable reportado a la TSS (RD$ {row['tss_reportado']:,.2f}).",
                "riesgo": "ALTO"
            })
    return hallazgos

def exportar_pdf(hallazgos, auditor, entidad, regimen, hash_doc, timestamp):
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
        norma = BIBLIOTECA_LEGAL[h['regla']]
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

# --- INTERFAZ DE USUARIO ---
st.title("⚖️ Sistema de Auditoría Forense de Nóminas (RD)")
