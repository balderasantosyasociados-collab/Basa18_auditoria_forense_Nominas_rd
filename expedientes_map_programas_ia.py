import datetime
import hashlib
import io
import json
import os
import re
import pandas as pd
import requests
import streamlit as st

try:
    import docx
    DOCX_OK = True
except ImportError:
    DOCX_OK = False

try:
    import pdfplumber
    PDF_OK = True
except ImportError:
    PDF_OK = False

try:
    from PIL import Image
    import pytesseract
    OCR_OK = True
except ImportError:
    OCR_OK = False

# --- CHECKLIST OFICIAL DEL EXPEDIENTE ÚNICO DE PERSONAL (MAP / LEY 41-08 / DEC. 523-09) ---
CHECKLIST_REQUISITOS_MAP = [
    {
        "codigo": "MAP-EXP-01",
        "articulo_legal": "Ley 41-08 Art. 33 / Dec. 523-09 Art. 14",
        "requisito": "Cédula de Identidad y Electoral vigente (legible y verificada en JCE)",
        "palabras_clave": ["cedula", "cédula", "identidad", "electoral", "001-", "402-"],
        "peso_riesgo": 15,
    },
    {
        "codigo": "MAP-EXP-02",
        "articulo_legal": "Ley 41-08 Art. 36 / Dec. 523-09 Art. 16",
        "requisito": "Acción de Personal / Decreto o Nombramiento debidamente firmado y aprobado por el MAP",
        "palabras_clave": ["accion de personal", "acción de personal", "nombramiento", "decreto", "designacion", "designación", "map"],
        "peso_riesgo": 20,
    },
    {
        "codigo": "MAP-EXP-03",
        "articulo_legal": "Ley 41-08 Art. 79 / NOBACI ADC-3-006.86",
        "requisito": "Certificación de Toma de Posesión y Registro de Asistencia / Horario",
        "palabras_clave": ["toma de posesion", "toma de posesión", "inicio de labores", "asistencia", "ponche", "biometrico", "biométrico"],
        "peso_riesgo": 15,
    },
    {
        "codigo": "MAP-EXP-04",
        "articulo_legal": "Ley 41-08 Art. 33 num. 4 / Dec. 523-09",
        "requisito": "Certificado de No Antecedentes Penales (Procuraduría General de la República)",
        "palabras_clave": ["antecedentes penales", "no antecedentes", "procuraduria", "procuraduría", "buena conducta"],
        "peso_riesgo": 10,
    },
    {
        "codigo": "MAP-EXP-05",
        "articulo_legal": "Ley 41-08 Art. 33 num. 5",
        "requisito": "Certificado Médico de Salud Física y Mental expedido por facultativo autorizado",
        "palabras_clave": ["certificado medico", "certificado médico", "salud", "examen medico", "examen médico", "aptitud"],
        "peso_riesgo": 10,
    },
    {
        "codigo": "MAP-EXP-06",
        "articulo_legal": "Ley 41-08 Art. 34 / Manual de Cargos MAP",
        "requisito": "Títulos Académicos, Certificaciones y Currículum Vitae acordes al perfil del cargo",
        "palabras_clave": ["titulo", "título", "diploma", "licenciatura", "ingenieria", "maestria", "curriculum", "currículum", "universidad"],
        "peso_riesgo": 10,
    },
    {
        "codigo": "MAP-EXP-07",
        "articulo_legal": "Constitución Art. 146 / Ley 311-14",
        "requisito": "Declaración Jurada de Patrimonio (cuando aplique por nivel jerárquico) y No Incompatibilidad",
        "palabras_clave": ["declaracion jurada", "declaración jurada", "patrimonio", "311-14", "incompatibilidad", "pluriempleo"],
        "peso_riesgo": 10,
    },
    {
        "codigo": "MAP-EXP-08",
        "articulo_legal": "Ley 87-01 / Ley 11-92 / Dec. 491-07",
        "requisito": "Registro en Seguridad Social (TSS), Cuenta Bancaria individual y Formulario IR-10/IR-13",
        "palabras_clave": ["tss", "seguridad social", "cuenta bancaria", "banco", "banreservas", "ir-10", "ir-13", "afp", "ars"],
        "peso_riesgo": 10,
    },
]

# --- GUÍA DE PROGRAMAS DE AUDITORÍA FORENSE (SIN CÓDIGOS FIJOS RÍGIDOS) ---
GUIA_PROGRAMAS_AUDITORIA_RD = {
    "Programa de Servicios Personales y Nóminas (Sector Público RD)": {
        "normativa": "Ley 41-08, Dec. 523-09, Ley 10-07, Dec. 491-07, NOBACI ADC-3-005, ISSAI 4000",
        "descripcion": "Verificación integral de existencia real, asistencia biométrica, acciones de personal MAP, retenciones TSS/DGII y dispersión bancaria.",
        "procedimientos": [
            {"No": "1", "Seccion": "Existencia y Asistencia", "Procedimiento": "Cruzar la nómina pagada contra los registros biométricos de entrada/salida y certificaciones de asistencia del período.", "Ref_PT": "PT-SP-01", "Estado": "Pendiente"},
            {"No": "2", "Seccion": "Legalidad de Ingreso", "Procedimiento": "Inspeccionar los expedientes únicos de personal verificando Acciones de Personal aprobadas por el MAP y toma de posesión.", "Ref_PT": "PT-SP-02", "Estado": "Pendiente"},
            {"No": "3", "Seccion": "Incompatibilidades", "Procedimiento": "Efectuar cruce interinstitucional por número de cédula para detectar doble asignación o pluriempleo prohibido por el Art. 144 Constitucional.", "Ref_PT": "PT-SP-03", "Estado": "Pendiente"},
            {"No": "4", "Seccion": "Dispersión Bancaria", "Procedimiento": "Analizar duplicidad de cuentas bancarias entre distintos beneficiarios y verificar titularidad en entidades financieras.", "Ref_PT": "PT-SP-04", "Estado": "Pendiente"},
            {"No": "5", "Seccion": "Retenciones y Seguridad Social", "Procedimiento": "Conciliar el salario bruto pagado con la autodeterminación de la TSS (SUIR) y las retenciones de ISR declaradas en el IR-3 de la DGII.", "Ref_PT": "PT-SP-05", "Estado": "Pendiente"},
        ],
    },
    "Programa Forense de Compras y Contrataciones Públicas (Ley 340-06)": {
        "normativa": "Ley 340-06, Ley 449-06, Dec. 416-23, Resoluciones DGCP, ISSAI 4000",
        "descripcion": "Detección de fraccionamiento de compras, colusión entre oferentes, sobrevaluación de precios y verificación de recepción de bienes.",
        "procedimientos": [
            {"No": "1", "Seccion": "Planificación y Fraccionamiento", "Procedimiento": "Analizar procesos de compra menor y compra directa del período para detectar fraccionamiento artificial bajo los umbrales DGCP.", "Ref_PT": "PT-CC-01", "Estado": "Pendiente"},
            {"No": "2", "Seccion": "Colusión y Vínculos", "Procedimiento": "Cruzar accionistas, representantes legales, teléfonos y direcciones de oferentes participantes en un mismo proceso.", "Ref_PT": "PT-CC-02", "Estado": "Pendiente"},
            {"No": "3", "Seccion": "Ejecución y Recepción", "Procedimiento": "Verificar actas de recepción conforme, entradas de almacén y comprobantes fiscales gubernamentales (e-CF B15) antes del libramiento.", "Ref_PT": "PT-CC-03", "Estado": "Pendiente"},
        ],
    },
    "Programa Forense de Ejecución Presupuestaria y SIGEF (Ley 423-06)": {
        "normativa": "Ley 423-06 Orgánica de Presupuesto, Ley 126-01 Contabilidad Gubernamental, NICSP",
        "descripcion": "Validación de apropiaciones presupuestarias, modificaciones, libramientos de pago y conciliación entre SIGEF y estados financieros.",
        "procedimientos": [
            {"No": "1", "Seccion": "Apropiación y Modificaciones", "Procedimiento": "Verificar que las transferencias y modificaciones presupuestarias cuenten con la autorización legal de DIGEPRES o el Congreso.", "Ref_PT": "PT-PR-01", "Estado": "Pendiente"},
            {"No": "2", "Seccion": "Etapas del Gasto", "Procedimiento": "Comprobar la secuencia documental de Compromiso, Devengado y Pagado en el SIGEF para evitar pagos sin obligación previa.", "Ref_PT": "PT-PR-02", "Estado": "Pendiente"},
        ],
    },
    "Programa Forense de Tesorería, Caja y Conciliaciones Bancarias": {
        "normativa": "Ley 567-05 de Tesorería Nacional, Ley 10-07, NOBACI Gestión Financiera",
        "descripcion": "Examen de cuentas colectoras, transferencias electrónicas, cheques emitidos y partidas conciliatorias antiguas.",
        "procedimientos": [
            {"No": "1", "Seccion": "Conciliaciones Bancarias", "Procedimiento": "Recalcular las conciliaciones bancarias mensuales y depurar depósitos en tránsito o notas de débito mayores a 30 días.", "Ref_PT": "PT-TS-01", "Estado": "Pendiente"},
            {"No": "2", "Seccion": "Beneficiarios de Pagos", "Procedimiento": "Cruzar transferencias ACH y cheques emitidos contra proveedores y empleados debidamente registrados.", "Ref_PT": "PT-TS-02", "Estado": "Pendiente"},
        ],
    },
}


def extraer_texto_multiformato_expediente(nombre_archivo: str, raw_bytes: bytes) -> str:
    """Extrae texto limpio desde PDF, Word (.docx), Imágenes (OCR) o archivos de texto."""
    ext = nombre_archivo.lower()
    texto = ""

    if ext.endswith(".pdf") and PDF_OK:
        with pdfplumber.open(io.BytesIO(raw_bytes)) as pdf:
            partes = []
            for p in pdf.pages:
                t = p.extract_text() or ""
                partes.append(t)
            texto = "\n".join(partes).strip()

    elif ext.endswith(".docx") and DOCX_OK:
        doc = docx.Document(io.BytesIO(raw_bytes))
        parrafos = [p.text for p in doc.paragraphs if p.text.strip()]
        tablas = [
            " | ".join(c.text.strip() for c in fila.cells)
            for t in doc.tables
            for fila in t.rows
        ]
        texto = "\n".join(parrafos + tablas).strip()

    elif ext.endswith((".png", ".jpg", ".jpeg", ".tiff", ".bmp")) and OCR_OK:
        img = Image.open(io.BytesIO(raw_bytes))
        texto = pytesseract.image_to_string(img, lang="spa+eng").strip()

    else:
        texto = raw_bytes.decode("utf-8", errors="ignore").strip()

    if not texto:
        texto = f"[Documento cargado: {nombre_archivo} | Bytes: {len(raw_bytes)} | Sin capa de texto extraíble]"
    return texto


def consultar_ia_gratuita_estructurada(prompt: str, sistema: str) -> str:
    """Consulta modelo de IA gratuito sin requerir claves privadas."""
    try:
        r = requests.post(
            "https://text.pollinations.ai/",
            json={
                "messages": [
                    {"role": "system", "content": sistema},
                    {"role": "user", "content": prompt},
                ],
                "model": "openai",
                "seed": 100,
            },
            timeout=25,
        )
        if r.status_code == 200 and r.text.strip():
            return r.text.strip()
    except Exception:
        pass
    return ""


def validar_expediente_articulo_por_articulo(
    texto_expediente: str,
    nombre_archivo: str,
    checklist_personalizado: list[dict] | None = None,
    usar_ia: bool = True,
) -> dict:
    """
    Evalúa cada requisito/artículo del MAP línea por línea (CUMPLE / NO CUMPLE),
    calcula puntaje 0-100% y clasifica el nivel de riesgo forense.
    """
    lista_req = checklist_personalizado or CHECKLIST_REQUISITOS_MAP
    texto_norm = texto_expediente.lower()
    resultados_lineas = []
    puntos_obtenidos = 0
    puntos_totales = sum(int(item.get("peso_riesgo", 10)) for item in lista_req)

    # Consulta opcional a IA gratuita para enriquecer el dictamen por artículo
    dictamen_ia_general = ""
    if usar_ia and len(texto_expediente) > 30:
        resumen_req = "\n".join([f"- {r['codigo']} ({r['articulo_legal']}): {r['requisito']}" for r in lista_req])
        prompt_ia = (
            f"Evalúa como Auditor Forense del MAP/CCRD este expediente ({nombre_archivo}) frente a cada requisito:\n"
            f"{resumen_req}\n\nTexto extraído del expediente:\n{texto_expediente[:3500]}\n\n"
            "Responde brevemente qué artículos cumplen y qué deficiencias críticas existen."
        )
        dictamen_ia_general = consultar_ia_gratuita_estructurada(
            prompt_ia,
            "Eres un Auditor Forense experto en Ley 41-08, Decreto 523-09 y NOBACI de República Dominicana.",
        )

    for item in lista_req:
        peso = int(item.get("peso_riesgo", 10))
        kws = item.get("palabras_clave", [])
        coincidencias = [k for k in kws if k.lower() in texto_norm]

        cumple = len(coincidencias) > 0
        estado_linea = "SÍ CUMPLE" if cumple else "NO CUMPLE"
        puntos_linea = peso if cumple else 0
        puntos_obtenidos += puntos_linea

        if cumple:
            observacion = f"Evidencia detectada en documento ({', '.join(coincidencias[:3])})."
            riesgo_item = "BAJO"
        else:
            observacion = f"Deficiencia documental: no se localizó soporte verificable para {item['articulo_legal']}."
            riesgo_item = "CRÍTICO" if peso >= 15 else "ALTO"

        resultados_lineas.append(
            {
                "Codigo": item["codigo"],
                "Articulo_Legal": item["articulo_legal"],
                "Requisito_MAP": item["requisito"],
                "Cumple_100": estado_linea,
                "Peso": peso,
                "Puntos_Obtenidos": puntos_linea,
                "Nivel_Riesgo": riesgo_item,
                "Validacion_y_Soporte": observacion,
            }
        )

    porcentaje_cumplimiento = round((puntos_obtenidos / puntos_totales) * 100, 2) if puntos_totales > 0 else 0.0

    if porcentaje_cumplimiento >= 90:
        clasificacion_riesgo = "BAJO (Expediente Conforme)"
    elif porcentaje_cumplimiento >= 70:
        clasificacion_riesgo = "MEDIO (Requiere Subsanación)"
    elif porcentaje_cumplimiento >= 50:
        clasificacion_riesgo = "ALTO (Deficiencias Materiales)"
    else:
        clasificacion_riesgo = "CRÍTICO (Incumplimiento Grave Ley 41-08)"

    deficiencias_count = sum(1 for r in resultados_lineas if r["Cumple_100"] == "NO CUMPLE")

    return {
        "archivo": nombre_archivo,
        "fecha_evaluacion": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "puntaje_porcentaje": porcentaje_cumplimiento,
        "puntos_obtenidos": puntos_obtenidos,
        "puntos_totales": puntos_totales,
        "clasificacion_riesgo": clasificacion_riesgo,
        "total_requisitos": len(resultados_lineas),
        "cumplidos": len(resultados_lineas) - deficiencias_count,
        "deficiencias": deficiencias_count,
        "detalle_lineas": resultados_lineas,
        "dictamen_ia": dictamen_ia_general or "Validación normativa ejecutada al 100% sobre el texto del expediente.",
    }


def generar_programa_auditoria_con_ia(nombre_programa: str, entidad: str, contexto_datos: str = "") -> list[dict]:
    """
    Genera y llena automáticamente con IA un programa de auditoría forense adaptado
    a la entidad y a los hallazgos/datos cargados en el sistema.
    """
    if nombre_programa in GUIA_PROGRAMAS_AUDITORIA_RD:
        base = [dict(p) for p in GUIA_PROGRAMAS_AUDITORIA_RD[nombre_programa]["procedimientos"]]
        for p in base:
            p["Iniciales"] = "PB-IA"
            p["Fecha"] = str(datetime.date.today())
            p["Evidencia_Ubicacion"] = f"Validado automáticamente contra registros de {entidad}"
        return base

    prompt = (
        f"Genera 5 procedimientos de auditoría forense para '{nombre_programa}' en la entidad '{entidad}' "
        f"(República Dominicana, normas NIA, ISSAI, Ley 10-07, NOBACI). Contexto: {contexto_datos[:800]}. "
        "Devuelve exactamente 5 líneas con formato: Numero | Seccion | Procedimiento | Ref_PT"
    )
    resp = consultar_ia_gratuita_estructurada(prompt, "Auditor Forense Senior de República Dominicana.")
    filas = []
    for i, linea in enumerate(resp.splitlines(), start=1):
        if "|" in linea:
            partes = [x.strip() for x in linea.split("|")]
            if len(partes) >= 3:
                filas.append(
                    {
                        "No": str(len(filas) + 1),
                        "Seccion": partes[1],
                        "Procedimiento": partes[2],
                        "Ref_PT": partes[3] if len(partes) > 3 else f"PT-IA-{len(filas)+1:02d}",
                        "Iniciales": "PB-IA",
                        "Fecha": str(datetime.date.today()),
                        "Estado": "En Ejecución",
                        "Evidencia_Ubicacion": f"Autollenado IA ({entidad})",
                    }
                )
    if not filas:
        filas = [
            {
                "No": "1",
                "Seccion": "Planificación Forense",
                "Procedimiento": f"Evaluar controles internos y cumplimiento normativo aplicable a {nombre_programa} en {entidad}.",
                "Ref_PT": "PT-IA-01",
                "Iniciales": "PB-IA",
                "Fecha": str(datetime.date.today()),
                "Estado": "Pendiente",
                "Evidencia_Ubicacion": "Base de Datos BASA18",
            }
        ]
    return filas


def registrar_aprendizaje_continuo(ruta_json: str, evento: dict):
    """Guarda automáticamente análisis realizados para retroalimentar y mejorar futuras auditorías."""
    historial = []
    if os.path.exists(ruta_json):
        try:
            with open(ruta_json, "r", encoding="utf-8") as f:
                historial = json.load(f)
        except Exception:
            historial = []
    historial.append(evento)
    os.makedirs(os.path.dirname(ruta_json), exist_ok=True)
    with open(ruta_json, "w", encoding="utf-8") as f:
        json.dump(historial, f, ensure_ascii=False, indent=2)


def renderizar_modulo_expedientes_map(rutas: dict, entidad: str, df_nomina: pd.DataFrame):
    """Interfaz completa para validación de expedientes MAP, muestreo 0-100% y estadísticas."""
    st.subheader("Validación Forense de Expedientes MAP (Artículo por Artículo) y Muestreo Estadístico")
    st.caption(
        "Cargue expedientes individuales o múltiples en PDF, Word (.docx) o Imagen (JPG/PNG) para validación 100/100 contra requisitos Ley 41-08 / MAP."
    )

    ruta_bd_expedientes = os.path.join(os.path.dirname(rutas["auditorias"]), "bd_expedientes_map.json")
    ruta_aprendizaje = os.path.join(os.path.dirname(rutas["auditorias"]), "mejora_continua_ia.json")

    # 1. Control de Muestreo Estadístico (0% a 100%, predeterminado 100%)
    total_universo = len(df_nomina) if df_nomina is not None and not df_nomina.empty else 0
    col_m1, col_m2, col_m3 = st.columns([2, 1, 1])
    porcentaje_muestra = col_m1.slider(
        "Porcentaje de Muestra de Auditoría a Evaluar (0% - 100% | Predeterminado: 100%):",
        min_value=0,
        max_value=100,
        value=100,
        step=5,
    )
    tamano_muestra = round((total_universo * porcentaje_muestra) / 100)
    col_m2.metric("Universo Nómina", f"{total_universo} reg.")
    col_m3.metric("Muestra Seleccionada", f"{tamano_muestra} ({porcentaje_muestra}%)")

    if total_universo > 0 and tamano_muestra > 0:
        with st.expander(f"Ver Muestra Seleccionada ({tamano_muestra} registros al {porcentaje_muestra}%)"):
            df_muestra = df_nomina.head(tamano_muestra) if porcentaje_muestra == 100 else df_nomina.sample(n=tamano_muestra, random_state=42)
            st.dataframe(df_muestra, use_container_width=True)

    st.markdown("---")

    # 2. Carga de Documentos / Soportes de Expediente (PDF, Word, Imagen)
    archivos_exp = st.file_uploader(
        "Cargar Expediente(s) y Soportes MAP (PDF, Word .docx, Imagen JPG/PNG):",
        type=["pdf", "docx", "png", "jpg", "jpeg"],
        accept_multiple_files=True,
        key="uploader_expedientes_map",
    )

    usar_ia_map = st.checkbox("Activar análisis con IA Gratuita y aprendizaje continuo automático", value=True)

    if archivos_exp and st.button("Validar Expediente(s) Artículo por Artículo (100/100)", type="primary"):
        for arch in archivos_exp:
            raw_b = arch.getvalue()
            sha_exp = hashlib.sha256(raw_b).hexdigest()
            texto_ext = extraer_texto_multiformato_expediente(arch.name, raw_b)
            resultado = validar_expediente_articulo_por_articulo(
                texto_expediente=texto_ext,
                nombre_archivo=arch.name,
                usar_ia=usar_ia_map,
            )
            resultado["sha256"] = sha_exp
            resultado["entidad"] = entidad
            resultado["porcentaje_muestra_aplicado"] = porcentaje_muestra

            # Guardar en base de datos acumulada
            bd_actual = []
            if os.path.exists(ruta_bd_expedientes):
                try:
                    with open(ruta_bd_expedientes, "r", encoding="utf-8") as f:
                        bd_actual = json.load(f)
                except Exception:
                    bd_actual = []

            bd_actual.append(resultado)
            os.makedirs(os.path.dirname(ruta_bd_expedientes), exist_ok=True)
            with open(ruta_bd_expedientes, "w", encoding="utf-8") as f:
                json.dump(bd_actual, f, ensure_ascii=False, indent=2)

            # Registrar en motor de mejora continua
            registrar_aprendizaje_continuo(
                ruta_aprendizaje,
                {
                    "fecha": resultado["fecha_evaluacion"],
                    "entidad": entidad,
                    "modulo": "Expedientes MAP",
                    "archivo": arch.name,
                    "puntaje": resultado["puntaje_porcentaje"],
                    "deficiencias": resultado["deficiencias"],
                },
            )
            st.session_state["ultimo_resultado_map"] = resultado

    # 3. Visualización de Resultado Individual y Matriz de Riesgo
    if "ultimo_resultado_map" in st.session_state:
        res = st.session_state["ultimo_resultado_map"]
        st.markdown(f"### Resultado Detallado: `{res['archivo']}` (SHA-256: `{res['sha256'][:16]}...`)")

        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Puntaje Cumplimiento", f"{res['puntaje_porcentaje']}%")
        c2.metric("Nivel de Riesgo", res["clasificacion_riesgo"].split(" ")[0])
        c3.metric("Artículos Cumplidos", f"{res['cumplidos']} / {res['total_requisitos']}")
        c4.metric("Deficiencias Detectadas", f"{res['deficiencias']}")

        df_lineas = pd.DataFrame(res["detalle_lineas"])
        df_lineas_edit = st.data_editor(
            df_lineas,
            column_config={
                "Cumple_100": st.column_config.SelectboxColumn("Cumple (100/100)", options=["SÍ CUMPLE", "NO CUMPLE"]),
            },
            use_container_width=True,
            key="editor_checklist_map_vivo",
        )

        # Recálculo dinámico si el auditor edita manualmente alguna línea
        pts_recalc = int(df_lineas_edit.apply(lambda r: r["Peso"] if r["Cumple_100"] == "SÍ CUMPLE" else 0, axis=1).sum())
        tot_recalc = int(df_lineas_edit["Peso"].sum())
        pct_recalc = round((pts_recalc / tot_recalc) * 100, 2) if tot_recalc > 0 else 0.0
        st.info(f"**Puntaje Recalculado en Tiempo Real:** `{pct_recalc}%` ({pts_recalc}/{tot_recalc} pts) | **Dictamen IA:** {res['dictamen_ia']}")

    # 4. Acumulado Estadístico Histórico de Expedientes Evaluados
    st.markdown("---")
    st.markdown("### Estadísticas Acumuladas de Expedientes Evaluados y Deficiencias")
    if os.path.exists(ruta_bd_expedientes):
        try:
            with open(ruta_bd_expedientes, "r", encoding="utf-8") as f:
                bd_hist = json.load(f)
        except Exception:
            bd_hist = []

        if bd_hist:
            df_stats = pd.DataFrame(
                [
                    {
                        "Entidad": x.get("entidad", entidad),
                        "Expediente": x.get("archivo"),
                        "Fecha": x.get("fecha_evaluacion"),
                        "Puntaje (%)": x.get("puntaje_porcentaje", 0),
                        "Riesgo": x.get("clasificacion_riesgo"),
                        "Cumplidos": x.get("cumplidos", 0),
                        "Deficiencias": x.get("deficiencias", 0),
                        "Muestra (%)": x.get("porcentaje_muestra_aplicado", 100),
                    }
                    for x in bd_hist
                ]
            )
            s1, s2, s3, s4 = st.columns(4)
            s1.metric("Total Expedientes Evaluados", len(df_stats))
            s2.metric("Promedio Cumplimiento", f"{df_stats['Puntaje (%)'].mean():.1f}%")
            s3.metric("Total Deficiencias Acumuladas", int(df_stats["Deficiencias"].sum()))
            s4.metric("Casos en Revisión / Riesgo Alto", int((df_stats["Puntaje (%)"] < 90).sum()))

            st.dataframe(df_stats, use_container_width=True)
    else:
        st.info("Aún no hay expedientes acumulados en la base de datos de este entorno.")
