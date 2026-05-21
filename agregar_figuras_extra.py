"""
Agrega 3 figuras adicionales (11, 12, 13) al final del documento,
en una nueva sección de "Inspección visual auxiliar del dataset".
"""

from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


RUTA_DOC = "/Users/dev/Downloads/BASESDEDATOS2/QUIZZ15ABRIL/QUIZ_15_ABRIL_Joan_Mateo.docx"

doc = Document(RUTA_DOC)


def set_cell_border(cell, color="808080", size="8"):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for edge in ('top', 'left', 'bottom', 'right'):
        border = OxmlElement(f'w:{edge}')
        border.set(qn('w:val'), 'single')
        border.set(qn('w:sz'), size)
        border.set(qn('w:color'), color)
        tcBorders.append(border)
    tcPr.append(tcBorders)


def titulo(texto, nivel=2):
    p = doc.add_paragraph()
    run = p.add_run(texto)
    run.bold = True
    if nivel == 1:
        run.font.size = Pt(15)
        run.font.color.rgb = RGBColor(20, 40, 80)
    else:
        run.font.size = Pt(12)
        run.font.color.rgb = RGBColor(40, 60, 100)
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(6)


def parrafo(texto):
    p = doc.add_paragraph()
    run = p.add_run(texto)
    run.font.size = Pt(11)
    run.font.name = 'Calibri'
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.first_line_indent = Cm(0.8)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.25


def figura(numero, descripcion):
    table = doc.add_table(rows=1, cols=1)
    cell = table.cell(0, 0)
    cell.height = Inches(3.2)
    set_cell_border(cell, color='808080', size='8')
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for _ in range(10):
        cell.add_paragraph()
    pf = doc.add_paragraph()
    pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_lbl = pf.add_run(f"Figura {numero}. ")
    run_lbl.bold = True
    run_lbl.font.size = Pt(10)
    run_desc = pf.add_run(descripcion)
    run_desc.font.size = Pt(10)
    run_desc.italic = True
    pf.paragraph_format.space_after = Pt(12)


# ============================================================
# SECCIÓN NUEVA — INSPECCIÓN VISUAL AUXILIAR
# ============================================================
doc.add_page_break()

titulo("4.12 Inspección visual auxiliar del dataset", nivel=2)

parrafo(
    "Adicionalmente a la evaluación cuantitativa del modelo, el pipeline "
    "incorpora una capa de inspección visual del conjunto procesado. Esta "
    "fase permite verificar empíricamente la calidad del etiquetado binario, "
    "evidenciar la diversidad anatómica de los casos positivos y aplicar "
    "operadores básicos de visión computacional para resaltar zonas de "
    "interés clínico. Estas vistas complementan la lectura cuantitativa al "
    "permitirle al investigador apreciar las muestras una a una."
)

titulo("4.12.1 Panel ampliado de muestras procesadas", nivel=2)
parrafo(
    "Se despliega una cuadrícula de veinte muestras seleccionadas aleatoriamente "
    "del conjunto de entrenamiento ya transformado a 224×224 píxeles. Cada "
    "imagen aparece con el índice numérico que ocupa dentro del tensor X y "
    "con la etiqueta binaria asignada (TUMOR en rojo, SANO en verde). Este "
    "panel constituye una validación rápida de la correspondencia entre "
    "imagen y etiqueta tras la fase ETL."
)
figura(11, "Panel ampliado de veinte muestras aleatorias del dataset procesado, con codificación cromática de la etiqueta (verde = sano, rojo = tumor).")

titulo("4.12.2 Filtrado de casos positivos confirmados", nivel=2)
parrafo(
    "Mediante operaciones vectorizadas con NumPy se aíslan exclusivamente "
    "los pacientes cuya máscara de segmentación experta confirma la "
    "presencia de tumor. Se reporta el conteo total — treinta y ocho casos "
    "positivos en el subconjunto procesado — y se exhibe un mosaico de "
    "veinte de ellos. Esta vista evidencia la variabilidad morfológica de "
    "las lesiones pediátricas, factor que justifica el uso de redes "
    "convolucionales con capacidad de generalización amplia."
)
figura(12, "Panel de validación con veinte casos positivos confirmados de tumor cerebral pediátrico, con identificador del paciente y conteo total de hallazgos.")

titulo("4.12.3 Tablero comparativo de inspección clínica", nivel=2)
parrafo(
    "El tablero presenta para cada paciente positivo tres vistas alineadas: "
    "la resonancia T1c original en escala de grises, la binarización por "
    "umbral percentil 95 que resalta las zonas de hiperintensidad, y la "
    "superposición de la región de interés sobre la imagen original. Este "
    "formato emula el flujo de lectura cruzada que realiza un radiólogo "
    "durante la interpretación de un estudio y constituye un insumo "
    "preliminar para el módulo Grad-CAM presentado en la sección 4.10."
)
figura(13, "Tablero de inspección comparativa para dos pacientes positivos: resonancia T1c original, mapa de hiperintensidades por umbral y región de interés superpuesta.")

doc.save(RUTA_DOC)
print("Documento actualizado con Figuras 11, 12 y 13.")
