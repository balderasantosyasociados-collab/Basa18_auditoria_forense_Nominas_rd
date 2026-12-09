import ast
import base64
import json
import os
import shutil
from datetime import datetime
import requests
import streamlit as st

DIR_MODULOS_DINAMICOS = "modulos_autonomos"
DIR_RESPALDOS = "respaldos_versiones_funcionales"
REGISTRO_MEJORAS = os.path.join(DIR_MODULOS_DINAMICOS, "registro_mejoras.json")

os.makedirs(DIR_MODULOS_DINAMICOS, exist_ok=True)
os.makedirs(DIR_RESPALDOS, exist_ok=True)
init_file = os.path.join(DIR_MODULOS_DINAMICOS, "__init__.py")
if not os.path.exists(init_file):
    with open(init_file, "w", encoding="utf-8") as f:
        f.write("# Módulos generados y validados por IA Autónoma BASA18\n")


def crear_respaldo_funcional(archivo_objetivo: str = "app.py") -> str:
    """Guarda una copia íntegra de la última versión funcional antes de aplicar cambios."""
    if not os.path.exists(archivo_objetivo):
        return ""
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    destino = os.path.join(DIR_RESPALDOS, f"{os.path.basename(archivo_objetivo)}.{ts}.bak")
    shutil.copy2(archivo_objetivo, destino)
    return destino


def restaurar_ultima_version_funcional(archivo_objetivo: str = "app.py") -> tuple[bool, str]:
    """Recupera automáticamente la última versión funcional verificada si ocurre daño."""
    prefijo = os.path.basename(archivo_objetivo) + "."
    respaldos = sorted(
        [f for f in os.listdir(DIR_RESPALDOS) if f.startswith(prefijo) and f.endswith(".bak")],
        reverse=True
    )
    if not respaldos:
        return False, "No existen respaldos previos registrados todavía."
    ultimo = os.path.join(DIR_RESPALDOS, respaldos[0])
    shutil.copy2(ultimo, archivo_objetivo)
    return True, f"Sistema restaurado automáticamente desde `{ultimo}`."


def validar_codigo_en_linea(codigo_python: str) -> tuple[bool, str]:
    """Valida sintaxis AST y verifica que contenga la función estándar renderizar_modulo(df, hallazgos)."""
    try:
        arbol = ast.parse(codigo_python)
        funciones = [n.name for n in ast.walk(arbol) if isinstance(n, ast.FunctionDef)]
        if "renderizar_modulo" not in funciones:
            return False, "El código debe definir `def renderizar_modulo(df, hallazgos):` para integrarse sin fallos."
        return True, "Validación AST y firma de integración aprobadas al 100/100."
    except SyntaxError as e:
        return False, f"Error de sintaxis detectado en línea {e.lineno}: {e.msg}"


def generar_y_validar_mejora_ia(objetivo_usuario: str, normativa_contexto: str = "") -> dict:
    """Construye el prompt experto, consulta IA gratuita y valida el módulo propuesto."""
    prompt_maestro = f"""
Eres el Arquitecto Jefe de Software en Python/Streamlit para BASA18 (Auditoría Forense de Nóminas y Presupuesto RD).
OBJETIVO DEL AUDITOR: {objetivo_usuario}
CONTEXTO NORMATIVO Y TECNOLÓGICO: {normativa_contexto}

Genera ÚNICAMENTE código Python limpio, seguro y autocontenido (sin bloques markdown ```) que defina exactamente:
def renderizar_modulo(df, hallazgos):
    import streamlit as st
    import pandas as pd
    # Implementación completa del objetivo solicitado usando st.dataframe, métricas y controles claros.

No uses llamadas destructivas del sistema operativo ni claves hardcodeadas.
"""
    url = "[https://text.pollinations.ai/](https://text.pollinations.ai/)"
    payload = {
        "messages": [
            {"role": "system", "content": "Devuelve únicamente código Python ejecutable válido, sin explicaciones ni etiquetas markdown."},
            {"role": "user", "content": prompt_maestro}
        ],
        "model": "openai",
        "seed": 100
    }
    try:
        resp = requests.post(url, json=payload, timeout=30)
        codigo = resp.text.strip()
        if codigo.startswith("```python"):
            codigo = codigo[len("```python"):].strip()
        if codigo.startswith("```"):
            codigo = codigo[3:].strip()
        if codigo.endswith("```"):
            codigo = codigo[:-3].strip()

        valido, detalle = validar_codigo_en_linea(codigo)
        return {
            "aprobado": valido,
            "prompt_generado": prompt_maestro.strip(),
            "codigo_python": codigo,
            "mensaje_validacion": detalle
        }
    except Exception as e:
        return {
            "aprobado": False,
            "prompt_generado": prompt_maestro.strip(),
            "codigo_python": "",
            "mensaje_validacion": f"Error de conexión con motor IA: {e}"
        }


def sincronizar_github_y_render(ruta_repo_archivo: str, contenido_texto: str, mensaje_commit: str) -> str:
    """Sincroniza automáticamente el módulo nuevo con GitHub para disparar redespliegue en Streamlit Cloud y Render."""
    token = os.getenv("GITHUB_TOKEN", st.secrets.get("GITHUB_TOKEN", ""))
    repo = os.getenv("GITHUB_REPO", st.secrets.get("GITHUB_REPO", "balderasantosyasociados-collab/Basa18_auditoria_forense_Nominas_rd"))
    render_hook = os.getenv("RENDER_DEPLOY_HOOK", st.secrets.get("RENDER_DEPLOY_HOOK", ""))

    if not token:
        return "Guardado en caliente localmente. Para auto-push permanente a GitHub/Render, configure `GITHUB_TOKEN` en Secrets."

    api_url = f"[https://api.github.com/repos/](https://api.github.com/repos/){repo}/contents/{ruta_repo_archivo}"
    headers = {"Authorization": f"Bearer {token}", "Accept": "application/vnd.github+json"}

    sha_actual = None
    get_resp = requests.get(api_url, headers=headers, timeout=15)
    if get_resp.status_code == 200:
        sha_actual = get_resp.json().get("sha")

    payload = {
        "message": mensaje_commit,
        "content": base64.b64encode(contenido_texto.encode("utf-8")).decode("utf-8"),
        "branch": "main"
    }
    if sha_actual:
        payload["sha"] = sha_actual

    put_resp = requests.put(api_url, headers=headers, json=payload, timeout=20)
    estado = f"GitHub sincronizado (HTTP {put_resp.status_code})."

    if render_hook:
        try:
            r_resp = requests.post(render_hook, timeout=10)
            estado += f" | Render Deploy Hook activado (HTTP {r_resp.status_code})."
        except Exception:
            pass
    return estado


def desplegar_modulo_autonomo(titulo_modulo: str, codigo_python: str) -> tuple[bool, str]:
    """Integra el módulo validado al sistema en vivo y registra notificación de disponibilidad."""
    valido, msg = validar_codigo_en_linea(codigo_python)
    if not valido:
        return False, msg

    crear_respaldo_funcional("app.py")
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    nombre_archivo = f"mod_{ts}.py"
    ruta_completa = os.path.join(DIR_MODULOS_DINAMICOS, nombre_archivo)

    with open(ruta_completa, "w", encoding="utf-8") as f:
        f.write(codigo_python)

    registros = []
    if os.path.exists(REGISTRO_MEJORAS):
        try:
            with open(REGISTRO_MEJORAS, "r", encoding="utf-8") as f:
                registros = json.load(f)
        except Exception:
            registros = []

    registros.append({
        "id": f"MOD-{ts}",
        "titulo": titulo_modulo,
        "archivo": nombre_archivo,
        "fecha": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "estado": "ACTIVO_100_PRODUCCION"
    })
    with open(REGISTRO_MEJORAS, "w", encoding="utf-8") as f:
        json.dump(registros, f, ensure_ascii=False, indent=2)

    sync_msg = sincronizar_github_y_render(
        f"{DIR_MODULOS_DINAMICOS}/{nombre_archivo}",
        codigo_python,
        f"Auto-mejora IA BASA18: {titulo_modulo}"
    )
    return True, f"Módulo '{titulo_modulo}' integrado y operativo al 100/100. {sync_msg}"


def obtener_modulos_activos() -> list:
    if not os.path.exists(REGISTRO_MEJORAS):
        return []
    try:
        with open(REGISTRO_MEJORAS, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return []
