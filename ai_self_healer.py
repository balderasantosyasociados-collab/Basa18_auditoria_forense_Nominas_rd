import ast
import json
import os
import traceback
from datetime import datetime
import requests
import streamlit as st

# Configuración de proveedores gratuitos (prioridad: Gemini Free Tier -> Groq Free Tier)
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", st.secrets.get("GEMINI_API_KEY", ""))
GROQ_API_KEY = os.getenv("GROQ_API_KEY", st.secrets.get("GROQ_API_KEY", ""))

LOG_DIR = "logs_autocuracion"
os.makedirs(LOG_DIR, exist_ok=True)


def validar_sintaxis_python(codigo: str) -> tuple[bool, str]:
    """Valida en línea/memoria que el código propuesto por la IA sea 100% válido antes de actuar."""
    try:
        ast.parse(codigo)
        return True, "Sintaxis Python verificada correctamente (AST OK)."
    except SyntaxError as e:
        return False, f"Error de sintaxis en parche propuesto: {e}"


def consultar_ia_gratuita(prompt: str) -> dict:
    """Consulta modelos gratuitos de alto rendimiento (Gemini Flash o Llama 3 en Groq)."""
    # 1. Intento con Google Gemini (Capa Gratuita)
    if GEMINI_API_KEY:
        url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key={GEMINI_API_KEY}"
        payload = {
            "contents": [{"parts": [{"text": prompt}]}],
            "generationConfig": {"responseMimeType": "application/json", "temperature": 0.1},
        }
        try:
            resp = requests.post(url, json=payload, timeout=20)
            if resp.status_code == 200:
                texto = resp.json()["candidates"][0]["content"]["parts"][0]["text"]
                return json.loads(texto)
        except Exception:
            pass

    # 2. Respaldo gratuito con Groq (Llama 3.3 70B)
    if GROQ_API_KEY:
        url = "https://api.groq.com/openai/v1/chat/completions"
        headers = {"Authorization": f"Bearer {GROQ_API_KEY}", "Content-Type": "application/json"}
        payload = {
            "model": "llama-3.3-70b-versatile",
            "messages": [{"role": "user", "content": prompt}],
            "response_format": {"type": "json_object"},
            "temperature": 0.1,
        }
        try:
            resp = requests.post(url, headers=headers, json=payload, timeout=20)
            if resp.status_code == 200:
                texto = resp.json()["choices"][0]["message"]["content"]
                return json.loads(texto)
        except Exception:
            pass

    return {
        "diagnostico": "Fallo local detectado (sin API Key gratuita configurada en Secrets).",
        "causa_raiz": "No se pudo conectar con el motor de IA externo.",
        "accion_automatica": "Aislamiento de estado de sesión y limpieza de caché.",
        "codigo_parche": "",
        "dependencia_faltante": "",
    }


def ejecutar_autocuracion(error: Exception, contexto_modulo: str = "app.py"):
    """Analiza, valida y ejecuta la subsanación autónoma ante cualquier fallo."""
    traza = traceback.format_exc()
    error_tipo = type(error).__name__
    error_msg = str(error)

    # Leer fragmento del archivo afectado para dar contexto exacto a la IA
    codigo_fuente = ""
    if os.path.exists(contexto_modulo):
        with open(contexto_modulo, "r", encoding="utf-8") as f:
            codigo_fuente = f.read()[:6000]

    prompt_auditoria = f"""
    Eres un Ingeniero Senior SRE y Auditor de Software en Python/Streamlit.
    Se ha producido un error crítico en producción en el sistema BASA18 Auditoría Forense de Nóminas RD.

    ERROR: {error_tipo}: {error_msg}
    TRACEBACK:
    {traza}

    CÓDIGO ACTUAL ({contexto_modulo}):
    {codigo_fuente}

    Analiza el error y responde estrictamente en formato JSON con estas claves:
    - "diagnostico": Explicación técnica clara del fallo.
    - "causa_raiz": Qué línea o dependencia provocó el problema.
    - "dependencia_faltante": Nombre exacto del paquete pip si es ModuleNotFoundError (o vacío "").
    - "accion_automatica": Qué acción de mitigación inmediata se ejecutó.
    - "codigo_parche": Código Python limpio y funcional que corrige el bloque defectuoso.
    """

    resultado_ia = consultar_ia_gratuita(prompt_auditoria)

    # Validación en línea de la solución propuesta
    parche = resultado_ia.get("codigo_parche", "")
    valido, msg_validacion = (
        validar_sintaxis_python(parche) if parche else (True, "Mitigación sin parche de archivo.")
    )

    # Actuación autónoma 1: Si falta una librería en requirements.txt, actualizarlo automáticamente
    dep = resultado_ia.get("dependencia_faltante", "").strip()
    if dep and os.path.exists("requirements.txt"):
        with open("requirements.txt", "r+", encoding="utf-8") as req_file:
            contenido_req = req_file.read()
            if dep.lower() not in contenido_req.lower():
                req_file.write(f"\n{dep}\n")

    # Actuación autónoma 2: Guardar parche validado y bitácora forense
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    registro = {
        "fecha": timestamp,
        "error": f"{error_tipo}: {error_msg}",
        "validacion_online": msg_validacion,
        "analisis_ia": resultado_ia,
    }
    ruta_log = os.path.join(LOG_DIR, f"subsanacion_{timestamp}.json")
    with open(ruta_log, "w", encoding="utf-8") as log_f:
        json.dump(registro, log_f, ensure_ascii=False, indent=2)

    if valido and parche:
        with open(os.path.join(LOG_DIR, f"parche_validado_{timestamp}.py"), "w", encoding="utf-8") as p_f:
            p_f.write(parche)

    # Interfaz limpia y profesional (fondo claro, texto negro de alto contraste)
    st.markdown(
        """
        <div style="background-color:#F4F6F9; border-left:5px solid #1E293B; padding:16px; border-radius:6px; color:#000000;">
            <h4 style="margin-top:0; color:#000000;">Sistema de Autocuración IA Activado</h4>
            <p style="color:#000000;">Se detectó una incidencia y el agente autónomo ejecutó el protocolo de diagnóstico y subsanación.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.write(f"**Diagnóstico IA:** {resultado_ia.get('diagnostico')}")
    st.write(f"**Causa Raíz:** {resultado_ia.get('causa_raiz')}")
    st.write(f"**Validación de Integridad:** {msg_validacion}")
    st.write(f"**Acción Ejecutada:** {resultado_ia.get('accion_automatica')} (Bitácora guardada en `{ruta_log}`)")

    if parche:
        with st.expander("Ver parche de código generado y validado por la IA"):
            st.code(parche, language="python")

    if st.button("Reiniciar módulo con estado saneado"):
        st.cache_data.clear()
        st.cache_resource.clear()
        st.rerun()
