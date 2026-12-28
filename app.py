import json
import logging
import os
import re
from io import BytesIO
from pathlib import Path
from typing import Literal

from dotenv import load_dotenv
from fastapi import FastAPI, HTTPException
from fastapi.responses import StreamingResponse
from fastapi.staticfiles import StaticFiles
from groq import APIError, Groq
from pydantic import BaseModel, Field
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env")
logger = logging.getLogger(__name__)

api_key = os.getenv("GROQ_API_KEY")
if not api_key:
    raise ValueError("Falta GROQ_API_KEY en el archivo .env")

GROQ_MODEL = os.getenv("GROQ_MODEL", "openai/gpt-oss-120b").strip() or "openai/gpt-oss-120b"
GROQ_FALLBACK_MODEL = "openai/gpt-oss-20b"
GROQ_RETRYABLE_STATUS_CODES = {404, 429}
app = FastAPI(title="EliPlan IA")
client = Groq(api_key=api_key)

with (BASE_DIR / "bcep.json").open("r", encoding="utf-8") as bcep_file:
    BCEP_DATA = json.load(bcep_file)


class ActividadRequest(BaseModel):
    actividad: str = Field(min_length=1, max_length=4000)
    nivel: Literal["sala_cuna", "medio", "transicion"] = "transicion"
    duracion: str = Field(default="30 minutos", max_length=40)
    materiales: str = Field(default="", max_length=500)
    establecimiento: str = Field(default="", max_length=160)
    educadora: str = Field(default="Elizabeth", max_length=120)
    fecha: str = Field(default="", max_length=20)
    numero_ninos: int = Field(default=0, ge=0, le=200)
    tipo_experiencia: Literal["Variable", "Permanente", "Patio", "Juego libre guiado"] = "Variable"
    enfoque: str = Field(default="", max_length=1000)


class PlanificacionRequest(BaseModel):
    actividad: str = Field(min_length=1, max_length=4000)
    nivel: Literal["sala_cuna", "medio", "transicion"]
    duracion: str = Field(default="30 minutos", max_length=40)
    materiales: str = Field(default="", max_length=500)
    establecimiento: str = Field(default="", max_length=160)
    educadora: str = Field(default="Elizabeth", max_length=120)
    fecha: str = Field(default="", max_length=20)
    numero_ninos: int = Field(default=0, ge=0, le=200)
    tipo_experiencia: Literal["Variable", "Permanente", "Patio", "Juego libre guiado"] = "Variable"
    enfoque: str = Field(default="", max_length=1000)
    planificacion: dict


def validar_resultado(resultado, respuesta_ia=False):
    status_code = 502 if respuesta_ia else 422
    campos_texto = (
        "ambito_principal",
        "nucleo_principal",
        "oa_principal",
        "oat_transversal",
        "estandar_eid",
    )
    if not isinstance(resultado, dict):
        raise HTTPException(status_code=status_code, detail="La planificación tiene un formato inválido.")
    if any(not isinstance(resultado.get(campo), str) or not resultado[campo].strip() for campo in campos_texto):
        raise HTTPException(status_code=status_code, detail="La planificación no contiene los campos curriculares requeridos.")
    indicadores = resultado.get("indicadores_evaluacion")
    if not isinstance(indicadores, list) or any(not isinstance(item, str) for item in indicadores):
        raise HTTPException(status_code=status_code, detail="Los indicadores de evaluación tienen un formato inválido.")

    plan = dict(resultado)
    if not respuesta_ia:
        plan.setdefault("nombre_experiencia", "Experiencia de aprendizaje")
        plan.setdefault("secuencia_didactica", {
            "inicio": "Acoger al grupo y activar experiencias previas relacionadas con la propuesta.",
            "desarrollo": "Invitar a explorar y participar; mediar con preguntas y apoyos pertinentes.",
            "cierre": "Compartir lo realizado y recuperar lo aprendido mediante una conversación breve.",
        })
        plan.setdefault("preguntas_mediadoras", [
            "¿Qué descubriste durante la experiencia?",
            "¿Cómo llegaste a esa idea?",
            "¿Qué te gustaría explorar después?",
        ])
        plan.setdefault("adecuacion_dua", "Ofrecer distintas formas de participar y expresar lo aprendido, ajustando materiales y apoyos a las necesidades del grupo.")
        if "instrumento_evaluacion" not in plan:
            plan["instrumento_evaluacion"] = {
                "tipo": "Lista de cotejo",
                "indicadores_logro": indicadores[:3],
            }
        if not isinstance(plan["instrumento_evaluacion"], dict):
            raise HTTPException(status_code=422, detail="El instrumento de evaluación tiene un formato inválido.")
        instrumento_legacy = plan["instrumento_evaluacion"]
        instrumento_legacy.setdefault("tipo", "Lista de cotejo")
        instrumento_legacy.setdefault("indicadores_logro", indicadores[:3])
        if not isinstance(instrumento_legacy["indicadores_logro"], list):
            raise HTTPException(status_code=422, detail="Los indicadores de logro tienen un formato inválido.")
        while len(instrumento_legacy["indicadores_logro"]) < 3:
            instrumento_legacy["indicadores_logro"].append("Participa de acuerdo con sus posibilidades.")

    secuencia = plan.get("secuencia_didactica")
    if not isinstance(plan.get("nombre_experiencia"), str) or not plan["nombre_experiencia"].strip() or not isinstance(secuencia, dict):
        raise HTTPException(status_code=status_code, detail="La planificación no contiene título o secuencia didáctica válidos.")
    if any(not isinstance(secuencia.get(etapa), str) or not secuencia[etapa].strip() for etapa in ("inicio", "desarrollo", "cierre")):
        raise HTTPException(status_code=status_code, detail="La secuencia didáctica debe incluir inicio, desarrollo y cierre.")
    preguntas = plan.get("preguntas_mediadoras")
    if not isinstance(preguntas, list) or any(not isinstance(item, str) or not item.strip() for item in preguntas):
        raise HTTPException(status_code=status_code, detail="Las preguntas mediadoras tienen un formato inválido.")
    if respuesta_ia and len(preguntas) != 3:
        raise HTTPException(status_code=502, detail="La IA debe proponer exactamente tres preguntas mediadoras.")
    if not isinstance(plan.get("adecuacion_dua"), str) or not plan["adecuacion_dua"].strip():
        raise HTTPException(status_code=status_code, detail="La adecuación DUA tiene un formato inválido.")
    instrumento = plan.get("instrumento_evaluacion")
    if not isinstance(instrumento, dict) or not isinstance(instrumento.get("tipo"), str) or not instrumento["tipo"].strip():
        raise HTTPException(status_code=status_code, detail="El instrumento de evaluación tiene un formato inválido.")
    indicadores_logro = instrumento.get("indicadores_logro")
    if not isinstance(indicadores_logro, list) or any(not isinstance(item, str) or not item.strip() for item in indicadores_logro):
        raise HTTPException(status_code=status_code, detail="Los indicadores de logro tienen un formato inválido.")
    if respuesta_ia and len(indicadores_logro) != 3:
        raise HTTPException(status_code=502, detail="La IA debe proponer exactamente tres indicadores de logro.")
    plan["instrumento_evaluacion"] = instrumento
    plan["indicadores_evaluacion"] = indicadores_logro
    return plan


def sombrear_celda(celda, color):
    propiedades = celda._tc.get_or_add_tcPr()
    sombreado = OxmlElement("w:shd")
    sombreado.set(qn("w:fill"), color)
    propiedades.append(sombreado)


def crear_documento_ficha(data, plan):
    document = Document()
    section = document.sections[0]
    section.top_margin = Inches(0.55)
    section.bottom_margin = Inches(0.55)
    section.left_margin = Inches(0.65)
    section.right_margin = Inches(0.65)

    styles = document.styles
    styles["Normal"].font.name = "Aptos"
    styles["Normal"].font.size = Pt(9)
    styles["Normal"].font.color.rgb = RGBColor(55, 65, 63)
    for style_name in ("Title", "Heading 1", "Heading 2"):
        styles[style_name].font.name = "Aptos Display"
        styles[style_name].font.color.rgb = RGBColor(36, 105, 96)

    title = document.add_heading("Ficha de planificación pedagógica", 0)
    title.alignment = 1
    subtitle = document.add_paragraph("EliPlan IA · Educación Parvularia · Creado para Elizabeth")
    subtitle.alignment = 1

    document.add_heading("Identificación y contexto", level=1)
    metadata = document.add_table(rows=0, cols=2)
    metadata.style = "Table Grid"
    metadata.alignment = WD_TABLE_ALIGNMENT.CENTER
    metadata_rows = (
        ("Establecimiento", data.establecimiento or "—"),
        ("Educadora", data.educadora or "Elizabeth"),
        ("Fecha", data.fecha or "—"),
        ("Nivel", data.nivel.replace("_", " ").title()),
        ("Tipo de experiencia", data.tipo_experiencia),
        ("Número de niños/as", str(data.numero_ninos) if data.numero_ninos else "—"),
        ("Duración", data.duracion),
        ("Materiales y recursos", data.materiales or "—"),
        ("Enfoque y apoyos", data.enfoque or "—"),
        ("Experiencia", plan["nombre_experiencia"]),
    )
    for label, value in metadata_rows:
        cells = metadata.add_row().cells
        cells[0].text = label
        cells[1].text = value
        cells[0].paragraphs[0].runs[0].bold = True
        sombrear_celda(cells[0], "E6F2EE")

    document.add_heading("Descripción de la experiencia", level=1)
    document.add_paragraph(data.actividad)

    document.add_heading("Articulación curricular", level=1)
    curricular = document.add_table(rows=0, cols=2)
    curricular.style = "Table Grid"
    for label, key in (
        ("Ámbito principal", "ambito_principal"),
        ("Núcleo principal", "nucleo_principal"),
        ("Objetivo de Aprendizaje (OA)", "oa_principal"),
        ("Objetivo Transversal (OAT)", "oat_transversal"),
        ("Estándar Indicativo (EID)", "estandar_eid"),
    ):
        cells = curricular.add_row().cells
        cells[0].text = label
        cells[1].text = plan[key]
        cells[0].paragraphs[0].runs[0].bold = True
        sombrear_celda(cells[0], "E6F2EE")

    document.add_heading("Secuencia didáctica", level=1)
    sequence = document.add_table(rows=0, cols=2)
    sequence.style = "Table Grid"
    for label, key in (("Inicio", "inicio"), ("Desarrollo", "desarrollo"), ("Cierre", "cierre")):
        cells = sequence.add_row().cells
        cells[0].text = label
        cells[1].text = plan["secuencia_didactica"][key]
        cells[0].paragraphs[0].runs[0].bold = True
        sombrear_celda(cells[0], "E6F2EE")

    document.add_heading("Preguntas mediadoras", level=1)
    for pregunta in plan["preguntas_mediadoras"]:
        document.add_paragraph(pregunta, style="List Bullet")

    document.add_heading("Adecuación inclusiva · DUA", level=1)
    document.add_paragraph(plan["adecuacion_dua"])

    document.add_heading(f"Evaluación · {plan['instrumento_evaluacion']['tipo']}", level=1)
    assessment = document.add_table(rows=1, cols=4)
    assessment.style = "Table Grid"
    assessment.alignment = WD_TABLE_ALIGNMENT.CENTER
    headers = ("Indicador de logro", "Logrado", "En desarrollo", "Por lograr")
    for cell, label in zip(assessment.rows[0].cells, headers):
        cell.text = label
        cell.paragraphs[0].runs[0].bold = True
        sombrear_celda(cell, "E6F2EE")
    for indicador in plan["instrumento_evaluacion"]["indicadores_logro"]:
        cells = assessment.add_row().cells
        cells[0].text = indicador
        for cell in cells[1:]:
            cell.text = "[  ]"
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            cell.paragraphs[0].alignment = 1

    document.add_paragraph(
        "Propuesta generada con apoyo de IA. Revisar y contextualizar según el proyecto educativo y las características del grupo."
    )
    return document


def guardar_docx(data, plan):
    output = BytesIO()
    crear_documento_ficha(data, plan).save(output)
    output.seek(0)
    return output


def valor_excel_seguro(value):
    if isinstance(value, str) and value.startswith(("=", "+", "-", "@")):
        return "'" + value
    return value


def groq_error_detail(error):
    message = getattr(error, "message", None)
    return message if isinstance(message, str) and message else str(error)


def es_error_groq_reintentable(error):
    status = getattr(error, "status_code", None)
    if status in GROQ_RETRYABLE_STATUS_CODES:
        return True
    message = groq_error_detail(error).lower()
    return any(token in message for token in ("model_not_found", "model does not exist", "rate_limit")) or (
        status == 400 and "model" in message
    )


def extraer_json(content):
    bloque = re.search(r"```(?:json)?\s*([\s\S]*?)```", content, re.IGNORECASE)
    if bloque:
        return bloque.group(1).strip()
    inicio = content.find("{")
    final = content.rfind("}")
    return content[inicio:final + 1].strip() if inicio >= 0 and final >= inicio else content.strip()


@app.get("/api/bcep")
async def obtener_bcep():
    return BCEP_DATA


@app.post("/api/analizar")
async def analizar_actividad(data: ActividadRequest):
    if not data.actividad.strip():
        raise HTTPException(status_code=400, detail="Escribe una actividad para analizar.")

    contexto_bcep = json.dumps(BCEP_DATA["niveles"][data.nivel], ensure_ascii=False)
    contexto_eid = json.dumps(BCEP_DATA["estandares_eid"], ensure_ascii=False)
    prompt = f"""
Eres especialista en Educación Parvularia en Chile. Diseña una propuesta pertinente
para el nivel {data.nivel}. Considera la duración estimada ({data.duracion}) y los
materiales disponibles ({data.materiales.strip() or "no especificados"}), el tipo
de experiencia ({data.tipo_experiencia}), el enfoque o apoyos requeridos
({data.enfoque.strip() or "sin indicaciones adicionales"}) y un grupo de
{data.numero_ninos or "tamaño no especificado"} niños y niñas.
Experiencia propuesta: {data.actividad.strip()}
Establecimiento: {data.establecimiento.strip() or "no especificado"}
Educadora: {data.educadora.strip() or "no especificada"}
Fecha: {data.fecha or "no especificada"}

Selecciona exclusivamente un OA y un OAT, con código y descripción exactos de la
base del nivel; elige también un EID de la lista. Si no hay coincidencia perfecta,
elige el objetivo más pertinente sin inventar códigos.

BCEP del nivel:
{contexto_bcep}

Estándares EID:
{contexto_eid}

Responde con un objeto JSON con estas claves exactas:
{{
  "ambito_principal": "nombre exacto del ámbito",
  "nucleo_principal": "nombre exacto del núcleo",
  "oa_principal": "código y descripción exactos",
  "oat_transversal": "código y descripción exactos",
  "estandar_eid": "código y descripción exactos",
  "nombre_experiencia": "título atractivo y pedagógico",
  "secuencia_didactica": {{
    "inicio": "motivación y activación de conocimientos previos",
    "desarrollo": "acción central de niños y niñas y mediación de la educadora",
    "cierre": "metacognición y cierre"
  }},
  "preguntas_mediadoras": ["pregunta abierta 1", "pregunta abierta 2", "pregunta abierta 3"],
  "adecuacion_dua": "adaptación inclusiva concreta y aplicable",
  "instrumento_evaluacion": {{
    "tipo": "Lista de cotejo, Escala de apreciación o Registro anecdótico",
    "indicadores_logro": ["indicador observable 1", "indicador observable 2", "indicador observable 3"]
  }},
  "indicadores_evaluacion": ["indicador observable 1", "indicador observable 2", "indicador observable 3"]
}}
"""

    messages = [
        {
            "role": "system",
            "content": "Responde únicamente con un objeto JSON válido, sin texto adicional ni bloques de markdown.",
        },
        {"role": "user", "content": prompt},
    ]
    try:
        response = client.chat.completions.create(
            model=GROQ_MODEL,
            messages=messages,
            response_format={"type": "json_object"},
        )
    except APIError as primary_error:
        primary_detail = groq_error_detail(primary_error)
        if not es_error_groq_reintentable(primary_error) or GROQ_FALLBACK_MODEL == GROQ_MODEL:
            logger.error("Groq (%s): %s", GROQ_MODEL, primary_detail)
            raise HTTPException(status_code=502, detail=primary_detail) from primary_error
        logger.warning(
            "Groq (%s) falló; se intentará el modelo de respaldo %s: %s",
            GROQ_MODEL,
            GROQ_FALLBACK_MODEL,
            primary_detail,
        )
        try:
            response = client.chat.completions.create(
                model=GROQ_FALLBACK_MODEL,
                messages=messages,
                response_format={"type": "json_object"},
            )
        except APIError as fallback_error:
            fallback_detail = groq_error_detail(fallback_error)
            logger.error("Groq (%s): %s", GROQ_FALLBACK_MODEL, fallback_detail)
            raise HTTPException(status_code=502, detail=fallback_detail) from fallback_error

    content = response.choices[0].message.content if response.choices else None
    if not content:
        raise HTTPException(status_code=502, detail="Groq devolvió una respuesta vacía.")
    try:
        resultado = json.loads(extraer_json(content))
    except json.JSONDecodeError as error:
        logger.error("Groq (%s) devolvió JSON inválido: %s", GROQ_MODEL, error)
        raise HTTPException(status_code=502, detail="Groq devolvió JSON inválido; inténtalo nuevamente.") from error
    return validar_resultado(resultado, respuesta_ia=True)


@app.post("/api/exportar-word")
async def exportar_word(data: PlanificacionRequest):
    plan = validar_resultado(data.planificacion)
    return StreamingResponse(
        guardar_docx(data, plan),
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": 'attachment; filename="planificacion-parvularia.docx"'},
    )


@app.post("/api/exportar-excel")
async def exportar_excel(data: PlanificacionRequest):
    plan = validar_resultado(data.planificacion)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Lista de cotejo"
    sheet.sheet_view.showGridLines = False
    sheet.merge_cells("A1:E1")
    sheet["A1"] = "ELIPLAN IA · INSTRUMENTO DE EVALUACIÓN · EDUCACIÓN PARVULARIA"
    sheet["A1"].font = Font(name="Aptos Display", size=15, bold=True, color="FFFFFF")
    sheet["A1"].fill = PatternFill("solid", fgColor="176E63")
    sheet["A1"].alignment = Alignment(horizontal="center", vertical="center")
    sheet.row_dimensions[1].height = 30
    sheet.merge_cells("A2:E2")
    sheet["A2"] = valor_excel_seguro(plan["nombre_experiencia"])
    sheet["A2"].font = Font(name="Aptos", size=12, bold=True, color="176E63")
    sheet["A2"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    metadata_rows = (
        ("Establecimiento", data.establecimiento or "—", "Educadora", data.educadora or "Elizabeth"),
        ("Nivel", data.nivel.replace("_", " ").title(), "Fecha", data.fecha or "—"),
        ("Tipo de experiencia", data.tipo_experiencia, "Duración", data.duracion),
        ("Número de niños/as", data.numero_ninos or "—", "Materiales", data.materiales or "—"),
        ("Ámbito", plan["ambito_principal"], "Núcleo", plan["nucleo_principal"]),
        ("OA", plan["oa_principal"], "OAT", plan["oat_transversal"]),
        ("EID", plan["estandar_eid"], "Enfoque y apoyos", data.enfoque or "—"),
        ("Instrumento", plan["instrumento_evaluacion"]["tipo"], "Experiencia", plan["nombre_experiencia"]),
    )
    for row_number, values in enumerate(metadata_rows, start=4):
        for column, value in ((1, values[0]), (2, values[1]), (4, values[2]), (5, values[3])):
            cell = sheet.cell(row=row_number, column=column, value=valor_excel_seguro(value))
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if column in (1, 4):
                cell.font = Font(bold=True, color="176E63")

    sheet.merge_cells("A11:E11")
    sheet["A11"] = valor_excel_seguro(f"Experiencia propuesta: {data.actividad}")
    sheet["A11"].alignment = Alignment(vertical="center", wrap_text=True)
    sheet["A11"].font = Font(italic=True, color="475569")
    sheet.row_dimensions[11].height = 36

    headers = ("N°", "Nombre del niño/a", *plan["instrumento_evaluacion"]["indicadores_logro"])
    header_row = 12
    for column, value in enumerate(headers, start=1):
        cell = sheet.cell(row=header_row, column=column, value=valor_excel_seguro(value))
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="287F72")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(bottom=Side(style="thin", color="B8D8CE"))
    sheet.row_dimensions[header_row].height = 68

    roster_size = data.numero_ninos or 30
    dropdown = DataValidation(type="list", formula1='"Logrado,En desarrollo,Por lograr"', allow_blank=True)
    dropdown.error = "Selecciona Logrado, En desarrollo o Por lograr."
    dropdown.errorTitle = "Valor no válido"
    dropdown.showErrorMessage = True
    sheet.add_data_validation(dropdown)
    for row_number in range(header_row + 1, header_row + roster_size + 1):
        sheet.cell(row=row_number, column=1, value=row_number - header_row)
        for column in range(1, 6):
            cell = sheet.cell(row=row_number, column=column)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=Side(style="hair", color="D9E5E1"))
            if row_number % 2 == 0:
                cell.fill = PatternFill("solid", fgColor="F4F8F6")
        for column in range(3, 6):
            dropdown.add(sheet.cell(row=row_number, column=column))

    for column, width in {"A": 7, "B": 25, "C": 38, "D": 38, "E": 38}.items():
        sheet.column_dimensions[column].width = width
    sheet.freeze_panes = "C11"
    sheet.auto_filter.ref = f"A{header_row}:E{header_row + roster_size}"
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.print_title_rows = f"1:{header_row}"
    sheet.print_area = f"A1:E{header_row + roster_size}"

    output = BytesIO()
    workbook.save(output)
    output.seek(0)
    return StreamingResponse(
        output,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="lista-evaluacion-parvularia.xlsx"'},
    )


app.mount("/", StaticFiles(directory=str(BASE_DIR / "static"), html=True), name="static")
