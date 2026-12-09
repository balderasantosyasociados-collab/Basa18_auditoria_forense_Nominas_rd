import io
import json
import os
import shutil
from datetime import datetime
import pandas as pd

try:
    import docx
    from docx.shared import Pt, RGBColor
    DOCX_OK = True
except ImportError:
    DOCX_OK = False

try:
    import openpyxl
    XLSX_OK = True
except ImportError:
    XLSX_OK = False

# --- UNIVERSO DE ENTIDADES PÚBLICAS RD (AUTOCOMPLETADO AUTÓNOMO) ---
UNIVERSO_ENTIDADES_RD = [
    {"entidad": "Ministerio de Educación (MINERD)", "siglas": "MINERD", "sector": "Gobierno Central", "ley_marco": "Ley 41-08, Ley 66-97, Ley 423-06, NOBACI ADC-3-005", "portal": "https://www.ministeriodeeducacion.gob.do/transparencia"},
    {"entidad": "Ministerio de Salud Pública y Asistencia Social (MISPAS)", "siglas": "MISPAS", "sector": "Gobierno Central", "ley_marco": "Ley 41-08, Ley 42-01, Ley 423-06, NOBACI ADC-3-005", "portal": "https://www.msp.gob.do/web/?page_id=6948"},
    {"entidad": "Ministerio de Obras Públicas y Comunicaciones (MOPC)", "siglas": "MOPC", "sector": "Gobierno Central", "ley_marco": "Ley 41-08, Ley 340-06, Ley 423-06, NOBACI ADC-3-005", "portal": "https://www.mopc.gob.do/transparencia/"},
    {"entidad": "Ministerio de Hacienda", "siglas": "MH", "sector": "Gobierno Central", "ley_marco": "Ley 494-06, Ley 423-06, Ley 126-01, Ley 10-07", "portal": "https://www.hacienda.gob.do/transparencia/"},
    {"entidad": "Ministerio de Administración Pública (MAP)", "siglas": "MAP", "sector": "Gobierno Central", "ley_marco": "Ley 41-08, Dec. 523-09, Dec. 525-09, Dec. 527-09", "portal": "https://map.gob.do/transparencia/"},
    {"entidad": "Contraloría General de la República (CGR)", "siglas": "CGR", "sector": "Gobierno Central", "ley_marco": "Ley 10-07, Dec. 491-07, NOBACI ADC-3-005", "portal": "https://www.contraloria.gob.do/transparencia/"},
    {"entidad": "Cámara de Cuentas de la República Dominicana (CCRD)", "siglas": "CCRD", "sector": "Órgano Constitucional", "ley_marco": "Ley 18-24, Ley 10-04, ISSAI, NIA", "portal": "https://www.camaradecuentas.gob.do/"},
    {"entidad": "Ayuntamiento del Distrito Nacional (ADN)", "siglas": "ADN", "sector": "Gobierno Local", "ley_marco": "Ley 176-07, Ley 41-08, Ley 10-07, NOBACI ADC-3-005", "portal": "https://adn.gob.do/transparencia/"},
    {"entidad": "Instituto Nacional de Aguas Potables y Alcantarillados (INAPA)", "siglas": "INAPA", "sector": "Descentralizada", "ley_marco": "Ley 41-08, Ley 10-07, NOBACI ADC-3-005", "portal": "https://inapa.gob.do/transparencia/"},
    {"entidad": "Seguro Nacional de Salud (SENASA)", "siglas": "SENASA", "sector": "Seguridad Social", "ley_marco": "Ley 87-01, Ley 41-08, NOBACI ADC-3-005", "portal": "https://www.arssenasa.gob.do/transparencia/"}
]

# --- PROGRAMA OFICIAL 4-X1-01-002: RUBRO DE REMUNERACIONES Y CONTRIBUCIONES ---
OBJETIVOS_PROGRAMA_4X1 = [
    "Ocurrencia: Comprobar que los gastos por servicios personales contabilizados representan transacciones efectivamente realizadas y que corresponden a los fines propios de la entidad.",
    "Integridad: Verificar la integridad de los documentos que sustentan los gastos contabilizados.",
    "Precisión y Realización: Asegurar que todos los gastos se encuentren registrados por los montos correctos, correspondan al período revisado y no incluyan transacciones de períodos anteriores o posteriores.",
    "Presentación y Revelación: Comprobar que los gastos estén adecuadamente contabilizados y presentados en los estados e informes, de acuerdo con las normativas vigentes (NICSP / DIGECOG)."
]

PROCEDIMIENTOS_DEFAULT_4X1 = [
    {"No": "1", "Seccion": "Cédula Sumaria y Materialidad", "Procedimiento": "Prepare una cédula sumaria de los gastos por Remuneraciones y Contribuciones y verifique que el monto obtenido coincida con el presentado en Ejecuciones Presupuestarias y el reporte dinámico del gasto (SIGEF). Seleccione cuentas según materialidad y juicio profesional.", "Ref_PT": "PT-4X1-01", "Iniciales": "PB", "Fecha": "2026-12-09", "Estado": "Pendiente", "Evidencia_Ubicacion": ""},
    {"No": "2", "Seccion": "Nóminas Documentales y Digitales", "Procedimiento": "Solicite todas las nóminas documentales y digitales del período auditado. Cerciórese de su revisión y aprobación por funcionarios autorizados. Compare el monto de las nóminas contra la ejecución presupuestaria e indague diferencias.", "Ref_PT": "PT-4X1-02", "Iniciales": "PB", "Fecha": "2026-12-09", "Estado": "Pendiente", "Evidencia_Ubicacion": ""},
    {"No": "3", "Seccion": "Novedades de Recursos Humanos", "Procedimiento": "Obtenga de Recursos Humanos la relación de nombramientos, renuncias, suspensiones, jubilaciones y contratos ocurridos durante el período auditado (inclusiones, exclusiones y novedades).", "Ref_PT": "PT-4X1-03", "Iniciales": "PB", "Fecha": "2026-12-09", "Estado": "Pendiente", "Evidencia_Ubicacion": ""},
    {"No": "4", "Seccion": "Expedientes de Personal (Prueba de Cumplimiento)", "Procedimiento": "Seleccione muestra de ingresos del período y compruebe en expedientes: A) Solicitud empleo, B) Certificado médico apto, C) Preparación académica, D) No antecedentes penales, E) Cédula, F) Nombramiento/contrato, G) Inducción, H) Acciones vacaciones/licencias, I) Currículo Vitae, J) Evaluación desempeño.", "Ref_PT": "PT-4X1-04", "Iniciales": "PB", "Fecha": "2026-12-09", "Estado": "Pendiente", "Evidencia_Ubicacion": ""},
    {"No": "5", "Seccion": "Inspección Física de Archivo RR.HH.", "Procedimiento": "Diríjase físicamente al archivo de expedientes de personal y verifique: 1) Condiciones físicas adecuadas (sin humedad), 2) Orden alfabético, 3) Acceso controlado y autorizado.", "Ref_PT": "PT-4X1-05", "Iniciales": "PB", "Fecha": "2026-12-09", "Estado": "Pendiente", "Evidencia_Ubicacion": ""},
    {"No": "6", "Seccion": "Prestaciones Económicas", "Procedimiento": "Seleccione muestra de personal desvinculado y verifique derecho a indemnizaciones/prestaciones laborales, exactitud del cálculo conforme a normativa vigente y pago de vacaciones no disfrutadas.", "Ref_PT": "PT-4X1-06", "Iniciales": "PB", "Fecha": "2026-12-09", "Estado": "Pendiente", "Evidencia_Ubicacion": ""},
    {"No": "7", "Seccion": "Compensaciones", "Procedimiento": "Solicite reglamentación de compensaciones y nóminas. Prepare cédula analítica comparando nóminas vs informes financieros, aprobación autorizada, remesa oportuna de deducciones, imputación contable/presupuestaria y diferencias ejecución vs nómina.", "Ref_PT": "PT-4X1-07", "Iniciales": "PB", "Fecha": "2026-12-09", "Estado": "Pendiente", "Evidencia_Ubicacion": ""},
    {"No": "8", "Seccion": "Cruce Forense ACL / MAP (Duplicidad)", "Procedimiento": "Realice cruce de la nómina auditada con la data del MAP (SASP) para determinar duplicidad de cargos. Solicite causas a la entidad e indague en la otra institución mediante certificación o nómina.", "Ref_PT": "PT-4X1-08", "Iniciales": "PB", "Fecha": "2026-12-09", "Estado": "Pendiente", "Evidencia_Ubicacion": ""},
    {"No": "9", "Seccion": "Prueba de Integridad y Recálculo", "Procedimiento": "Realice resumen de ingresos percibidos por empleado durante el período. Elabore prueba de integridad y recálculos para validar que los valores corresponden con lo pagado e indague variaciones.", "Ref_PT": "PT-4X1-09", "Iniciales": "PB", "Fecha": "2026-12-09", "Estado": "Pendiente", "Evidencia_Ubicacion": ""},
    {"No": "10", "Seccion": "Retenciones ISR y Seguridad Social", "Procedimiento": "Prepare cédula analítica recalculando retenciones ISR (incluyendo combustible, vehículo y compensaciones), valide formularios DGII IR-13 e IR-10, aportes per cápita TSS y remisión oportuna.", "Ref_PT": "PT-4X1-10", "Iniciales": "PB", "Fecha": "2026-12-09", "Estado": "Pendiente", "Evidencia_Ubicacion": ""},
    {"No": "11", "Seccion": "Regalía Pascual (Sueldo 13)", "Procedimiento": "Evalúe la nómina de regalía pascual y compruebe que contiene exclusivamente personal que laboró en el período y que no excede la duodécima parte o proporción legal.", "Ref_PT": "PT-4X1-11", "Iniciales": "PB", "Fecha": "2026-12-09", "Estado": "Pendiente", "Evidencia_Ubicacion": ""},
    {"No": "12", "Seccion": "Procedimientos Adicionales de Riesgo", "Procedimiento": "Agregue cualquier procedimiento adicional necesario ante riesgos de presentación, cuentas bancarias compartidas o pagos sin marcaje biométrico.", "Ref_PT": "PT-4X1-12", "Iniciales": "PB", "Fecha": "2026-12-09", "Estado": "Pendiente", "Evidencia_Ubicacion": ""},
    {"No": "13", "Seccion": "Validación Resultados Cruce ACL", "Procedimiento": "Obtenga los resultados del trabajo realizado mediante cruce electrónico (ACL/Python), compruebe su exactitud y realice seguimiento con el personal de la entidad.", "Ref_PT": "PT-4X1-13", "Iniciales": "PB", "Fecha": "2026-12-09", "Estado": "Pendiente", "Evidencia_Ubicacion": ""},
    {"No": "14", "Seccion": "Conclusiones, Hallazgos e Informe", "Procedimiento": "Prepare las hojas de hallazgos con todos sus atributos (Condición, Criterio, Causa, Efecto, Recomendación) y el informe con el resumen de observaciones debidamente documentadas.", "Ref_PT": "PT-4X1-14", "Iniciales": "PB", "Fecha": "2026-12-09", "Estado": "Pendiente", "Evidencia_Ubicacion": ""}
]

# --- CHECKLIST AUTÓNOMO NOBACI 3 (ADC-3-005 / ADC-3-006) CONTRALORÍA GENERAL RD ---
CHECKLIST_NOBACI_RRHH = [
    {"Codigo": "ADC-3-006.10/12", "Subproceso": "1. Estructura Organizativa y Salarial", "Requisito": "Cargos clasificados y aprobados en estructura refrendada por MAP y consignados en presupuesto (Dec. 527-09).", "Criterio_Legal": "Ley 41-08, Dec. 527-09, Ley 105-13", "Cumple": "Pendiente", "Evidencia": ""},
    {"Codigo": "ADC-3-006.39/41", "Subproceso": "1. Estructura Organizativa y Salarial", "Requisito": "Inexistencia de duplicidad de cargos y existencia de manuales y descripciones de puestos actualizados.", "Criterio_Legal": "NOBACI 3 ADC-3-005", "Cumple": "Pendiente", "Evidencia": ""},
    {"Codigo": "ADC-3-006.49/56", "Subproceso": "2. Reclutamiento y Selección", "Requisito": "Ingresos a carrera administrativa realizados mediante concursos públicos aprobados por máxima autoridad y con disponibilidad presupuestaria.", "Criterio_Legal": "Ley 41-08, Reglamento 251-15", "Cumple": "Pendiente", "Evidencia": ""},
    {"Codigo": "ADC-3-006.59/63", "Subproceso": "2. Reclutamiento y Selección", "Requisito": "Expedientes de personal completos, actualizados, organizados alfabéticamente y con inducción documentada.", "Criterio_Legal": "Ley 41-08, Dec. 251-15, Res. MAP 068-2015", "Cumple": "Pendiente", "Evidencia": ""},
    {"Codigo": "ADC-3-006.67/79", "Subproceso": "3. Evaluación del Desempeño y Promoción", "Requisito": "Acuerdos de desempeño firmados por evaluador y evaluado; ascensos y promociones sustentados en evaluaciones satisfactorias.", "Criterio_Legal": "Decreto 525-09 (Art. 23)", "Cumple": "Pendiente", "Evidencia": ""},
    {"Codigo": "ADC-3-006.86/91", "Subproceso": "4. Registro y Control de Asistencia", "Requisito": "Control biométrico/reporte mensual de asistencia firmado; licencias, permisos y vacaciones soportados en expediente.", "Criterio_Legal": "Decreto 523-09 (Art. 37)", "Cumple": "Pendiente", "Evidencia": ""},
    {"Codigo": "RIESGO-REG-01", "Subproceso": "4. Registro y Control de Asistencia", "Requisito": "Verificación de ausencia de servidores remunerados en más de una entidad pública o sin asistir a laborar ('botellas').", "Criterio_Legal": "Constitución Art. 144, Ley 41-08 Art. 80", "Cumple": "Pendiente", "Evidencia": ""},
    {"Codigo": "ADC-3-006.97/103", "Subproceso": "5. Compensaciones y Beneficios", "Requisito": "Matriz de beneficios actualizada, autorizada por máxima autoridad, acorde al cargo y con topes legales en horas extras y viáticos.", "Criterio_Legal": "Decreto 523-09, Ley 105-13", "Cumple": "Pendiente", "Evidencia": ""},
    {"Codigo": "ADC-3-006.110/118", "Subproceso": "6. Capacitación y Desarrollo", "Requisito": "Planes de capacitación vinculados a metas institucionales, con apropiación presupuestaria y certificaciones archivadas.", "Criterio_Legal": "Decreto 523-09, NOBACI 3", "Cumple": "Pendiente", "Evidencia": ""}
]

# --- GESTIÓN DE ALMACENAMIENTO AISLADO (PRODUCCIÓN VS DEMO) Y PAPELERA FORENSE ---
def obtener_rutas_entorno(modo_entorno: str) -> dict:
    base_dir = "datos_produccion_basa18" if modo_entorno == "PRODUCCIÓN" else "datos_demo_ensayo_basa18"
    papelera_dir = os.path.join(base_dir, "papelera_forense_recuperable")
    os.makedirs(base_dir, exist_ok=True)
    os.makedirs(papelera_dir, exist_ok=True)
    return {
        "base": base_dir,
        "papelera": papelera_dir,
        "auditorias": os.path.join(base_dir, "historico_auditorias.json"),
        "banco_hallazgos": os.path.join(base_dir, "banco_historico_hallazgos.json"),
        "programa_4x1": os.path.join(base_dir, "programa_4x1_personalizado.json"),
        "checklist_nobaci": os.path.join(base_dir, "checklist_nobaci_estado.json"),
        "autosave_sesion": os.path.join(base_dir, "automemoria_trabajo_activo.json"),
        "indice_papelera": os.path.join(papelera_dir, "indice_eliminados.json"),
    }


def leer_json(ruta: str, default):
    if os.path.exists(ruta):
        try:
            with open(ruta, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return default
    return default


def escribir_json(ruta: str, data):
    with open(ruta, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def registrar_en_papelera(rutas: dict, categoria: str, descripcion: str, payload):
    """Guarda copia íntegra de cualquier dato eliminado antes de borrarlo para permitir recuperación total."""
    indice = leer_json(rutas["indice_papelera"], [])
    ts = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    archivo_backup = os.path.join(rutas["papelera"], f"del_{ts}.json")
    escribir_json(archivo_backup, payload)
    indice.append({
        "id_borrado": f"DEL-{ts}",
        "fecha_eliminacion": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "categoria": categoria,
        "descripcion": descripcion,
        "archivo_respaldo": archivo_backup
    })
    escribir_json(rutas["indice_papelera"], indice)


def restaurar_desde_papelera(rutas: dict, id_borrado: str) -> tuple[bool, str, any]:
    indice = leer_json(rutas["indice_papelera"], [])
    item = next((x for x in indice if x["id_borrado"] == id_borrado), None)
    if not item or not os.path.exists(item["archivo_respaldo"]):
        return False, "No se encontró el respaldo en la papelera forense.", None
    data = leer_json(item["archivo_respaldo"], None)
    return True, f"Elemento '{item['descripcion']}' recuperado exitosamente.", data


def promover_demo_a_produccion() -> str:
    """Copia auditorías, programas, checklists y hallazgos validados en Demo hacia Producción sin sobrescribir ni perder datos."""
    r_demo = obtener_rutas_entorno("DEMO / PRUEBA Y ENSAYO")
    r_prod = obtener_rutas_entorno("PRODUCCIÓN")

    aud_demo = leer_json(r_demo["auditorias"], [])
    aud_prod = leer_json(r_prod["auditorias"], [])
    ids_prod = {a.get("id_auditoria") for a in aud_prod}
    nuevas_aud = [a for a in aud_demo if a.get("id_auditoria") not in ids_prod]
    escribir_json(r_prod["auditorias"], aud_prod + nuevas_aud)

    banco_demo = leer_json(r_demo["banco_hallazgos"], [])
    banco_prod = leer_json(r_prod["banco_hallazgos"], [])
    hashes_prod = {h.get("firma_unica") for h in banco_prod}
    nuevos_h = [h for h in banco_demo if h.get("firma_unica") not in hashes_prod]
    escribir_json(r_prod["banco_hallazgos"], banco_prod + nuevos_h)

    return f"Promoción completada sin pérdida de datos: {len(nuevas_aud)} auditoría(s) y {len(nuevos_h)} hallazgo(s) transferidos a PRODUCCIÓN."


# --- CONTROL DE CALIDAD CGR / CÁMARA DE CUENTAS (ISSAI / NIA / LEY 10-07 / LEY 18-24) ---
def evaluar_calidad_auditoria(expediente: dict, programa_df: pd.DataFrame, checklist_df: pd.DataFrame, hallazgos: list) -> dict:
    criterios = [
        ("Identificación de Entidad, Período (Desde-Hasta), Alcance y Objetivos", bool(expediente.get("entidad") and expediente.get("objetivo") and expediente.get("alcance"))),
        ("Trazabilidad y Ubicación de Evidencias en Programa 4-X1-01-002", int((programa_df["Evidencia_Ubicacion"].astype(str).str.strip() != "").sum()) >= 1),
        ("Referencias de Papeles de Trabajo (Ref. P/T) e Iniciales Asignadas", int((programa_df["Ref_PT"].astype(str).str.strip() != "").sum()) == len(programa_df)),
        ("Ejecución de Verificación NOBACI 3 (ADC-3-005 Contraloría)", int((checklist_df["Cumple"] != "Pendiente").sum()) >= 1),
        ("Sustento Completo de Hallazgos (Condición, Criterio Legal, Causa, Efecto)", all(all(k in h and str(h[k]).strip() for k in ["condicion", "criterio", "causa", "monto"]) for h in hallazgos) if hallazgos else True),
    ]
    aprobados = sum(1 for _, ok in criterios if ok)
    puntaje = int((aprobados / len(criterios)) * 100)
    return {
        "puntaje": puntaje,
        "aprobado_ccrd_cgr": puntaje >= 80,
        "detalle": [{"Criterio_Calidad_CCRD_CGR": c, "Estado": "CUMPLE" if ok else "PENDIENTE"} for c, ok in criterios]
    }


# --- EXPORTACIÓN PROFESIONAL A EXCEL (.XLSX) Y WORD (.DOCX) ---
def generar_excel_auditoria_completo(expediente: dict, df_nomina: pd.DataFrame, df_programa: pd.DataFrame, df_checklist: pd.DataFrame, hallazgos: list) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        pd.DataFrame([expediente]).to_excel(writer, sheet_name="1_Portada_Alcance", index=False)
        df_programa.to_excel(writer, sheet_name="2_Programa_4X1_01_002", index=False)
        df_checklist.to_excel(writer, sheet_name="3_Checklist_NOBACI_CGR", index=False)
        df_hallazgos = pd.DataFrame(hallazgos) if hallazgos else pd.DataFrame([{"Mensaje": "Sin hallazgos registrados"}])
        df_hallazgos.to_excel(writer, sheet_name="4_Matriz_Hallazgos", index=False)
        df_nomina.to_excel(writer, sheet_name="5_Nomina_Auditada", index=False)
    return output.getvalue()


def generar_word_informe_forense(expediente: dict, df_programa: pd.DataFrame, df_checklist: pd.DataFrame, hallazgos: list, calidad: dict) -> bytes:
    if not DOCX_OK:
        texto = f"INFORME DE AUDITORÍA FORENSE - {expediente.get('entidad')}\n"
        for h in hallazgos:
            texto += f"\n[{h.get('id')}] {h.get('titulo')}\nCondición: {h.get('condicion')}\nCriterio: {h.get('criterio')}\nCausa: {h.get('causa')}\nEfecto: RD$ {h.get('monto', 0):,.2f}\n"
        return texto.encode("utf-8")

    doc = docx.Document()
    titulo = doc.add_heading("INFORME DE AUDITORÍA FORENSE Y CONTROL INTERNO (RD)", level=0)
    titulo.alignment = 1

    p = doc.add_paragraph()
    p.add_run(f"Entidad Auditada: ").bold = True
    p.add_run(f"{expediente.get('entidad', '')}\n")
    p.add_run(f"Período Auditado: ").bold = True
    p.add_run(f"Desde {expediente.get('fecha_inicio', '')} hasta {expediente.get('fecha_fin', '')}\n")
    p.add_run(f"Alcance: ").bold = True
    p.add_run(f"{expediente.get('alcance', '')}\n")
    p.add_run(f"Objetivo General: ").bold = True
    p.add_run(f"{expediente.get('objetivo', '')}\n")
    p.add_run(f"Auditor Responsable: ").bold = True
    p.add_run(f"{expediente.get('auditor', '')} | Firma: {expediente.get('firma', 'Baldera Santos y Asociados, SRL')}\n")
    p.add_run(f"Control de Calidad CCRD / CGR: ").bold = True
    p.add_run(f"{calidad['puntaje']}/100 ({'APROBADO' if calidad['aprobado_ccrd_cgr'] else 'EN REVISIÓN'})\n")
    p.add_run(f"Hash SHA-256 Evidencia Digital: ").bold = True
    p.add_run(f"{expediente.get('hash_evidencia', '')}")

    doc.add_heading("I. Hallazgos de Auditoría Forense Sustentados", level=1)
    if not hallazgos:
        doc.add_paragraph("No se determinaron hallazgos con desviación normativa en la muestra examinada.")
    else:
        for h in hallazgos:
            doc.add_heading(f"{h.get('id', 'HF')} — {h.get('titulo', 'Observación de Auditoría')} (Riesgo: {h.get('riesgo', 'ALTO')})", level=2)
            doc.add_paragraph(f"• Condición: {h.get('condicion', '')}")
            doc.add_paragraph(f"• Criterio Legal: {h.get('criterio', '')}")
            doc.add_paragraph(f"• Causa: {h.get('causa', '')}")
            doc.add_paragraph(f"• Efecto / Monto Observado: RD$ {float(h.get('monto', 0)):,.2f}")
            doc.add_paragraph(f"• Ubicación / Evidencia P/T: {h.get('ubicacion_evidencia', 'Papeles de Trabajo Digitales SHA-256')}")
            doc.add_paragraph(f"• Responsabilidad / Recomendación: {h.get('responsabilidad', '')}")

    doc.add_heading("II. Resumen Ejecución Programa 4-X1-01-002 (Servicios Personales)", level=1)
    tabla = doc.add_table(rows=1, cols=5)
    hdr = tabla.rows[0].cells
    hdr[0].text = "No."
    hdr[1].text = "Procedimiento"
    hdr[2].text = "Ref. P/T"
    hdr[3].text = "Estado"
    hdr[4].text = "Ubicación Evidencia"
    for _, row in df_programa.iterrows():
        c = tabla.add_row().cells
        c[0].text = str(row.get("No", ""))
        c[1].text = str(row.get("Procedimiento", ""))[:180]
        c[2].text = str(row.get("Ref_PT", ""))
        c[3].text = str(row.get("Estado", ""))
        c[4].text = str(row.get("Evidencia_Ubicacion", ""))

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()
