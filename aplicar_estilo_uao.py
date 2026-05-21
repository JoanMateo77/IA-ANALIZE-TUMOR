"""
Aplica el branding UAO al documento:
- Rojo institucional en todos los títulos
- Agrega código estudiantil (variable de entorno STUDENT_CODE) en la portada
- Refina la redacción de campos clave
"""
import os
from docx import Document
from docx.shared import Pt, RGBColor
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


RUTA_DOC = "/Users/dev/Downloads/BASESDEDATOS2/QUIZZ15ABRIL/QUIZ_15_ABRIL_Joan_Mateo.docx"
doc = Document(RUTA_DOC)

# Rojo institucional UAO (rojo profundo, no neón)
UAO_RED = RGBColor(168, 18, 35)
UAO_RED_DARK = RGBColor(120, 12, 25)
UAO_GRAY = RGBColor(60, 60, 60)

# Tamaños de fuente que identifican títulos en el doc original
TITULO_SIZES = {Pt(22), Pt(20), Pt(15), Pt(13), Pt(12)}

# Recorrer todos los párrafos del documento
recoloreados = 0
for paragraph in doc.paragraphs:
    for run in paragraph.runs:
        if run.bold and run.font.size in TITULO_SIZES:
            # Es un título — aplicar rojo UAO
            if run.font.size in (Pt(22), Pt(20), Pt(15)):
                run.font.color.rgb = UAO_RED
            else:
                run.font.color.rgb = UAO_RED_DARK
            recoloreados += 1

# También dentro de las tablas (las celdas con texto)
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    if run.bold and run.font.size in TITULO_SIZES:
                        run.font.color.rgb = UAO_RED_DARK
                        recoloreados += 1

print(f"Títulos recoloreados con rojo UAO: {recoloreados}")

# ============================================================
# ACTUALIZAR PORTADA — agregar código estudiantil
# ============================================================

actualizado = False
for i, paragraph in enumerate(doc.paragraphs):
    texto = paragraph.text.strip()
    # Buscamos la línea "Joan Mateo" en la portada
    if texto == "Joan Mateo":
        # Actualizar a nombre completo + código
        for run in paragraph.runs:
            run.text = ""
        run = paragraph.runs[0] if paragraph.runs else paragraph.add_run()
        run.text = "Joan Mateo Ramírez Burbano"
        run.font.size = Pt(12)
        run.bold = True
        run.font.color.rgb = UAO_GRAY

        # Insertar nuevo párrafo justo después con el código
        nuevo_p = paragraph.insert_paragraph_before("")
        # En realidad, queremos insertarlo DESPUÉS — usaremos un truco con XML
        from copy import deepcopy
        p_codigo = deepcopy(paragraph._element)
        # Limpiar el contenido del párrafo clonado
        for r in p_codigo.findall(qn('w:r')):
            p_codigo.remove(r)
        # Agregar nuevo run
        from docx.oxml import OxmlElement as Ox
        new_r = Ox('w:r')
        new_rpr = Ox('w:rPr')
        sz = Ox('w:sz')
        sz.set(qn('w:val'), '22')  # 11pt × 2
        new_rpr.append(sz)
        color = Ox('w:color')
        color.set(qn('w:val'), '787878')
        new_rpr.append(color)
        new_r.append(new_rpr)
        new_t = Ox('w:t')
        new_t.text = f"Código estudiantil: {os.environ.get('STUDENT_CODE', '[Definir STUDENT_CODE]')}"
        new_r.append(new_t)
        p_codigo.append(new_r)
        # Insertar después del párrafo actual
        paragraph._element.addnext(p_codigo)
        actualizado = True
        break

if actualizado:
    print("Portada actualizada con nombre completo y código estudiantil.")
else:
    print("ADVERTENCIA: No se encontró 'Joan Mateo' en la portada.")


# ============================================================
# Pintar la línea "INFORME TÉCNICO" en rojo UAO si existe
# ============================================================
for paragraph in doc.paragraphs:
    if paragraph.text.strip() == "INFORME TÉCNICO":
        for run in paragraph.runs:
            run.font.color.rgb = UAO_RED


# ============================================================
# Aplicar rojo UAO al título "UNIVERSIDAD AUTÓNOMA DE OCCIDENTE"
# ============================================================
for paragraph in doc.paragraphs:
    if "UNIVERSIDAD AUTÓNOMA DE OCCIDENTE" in paragraph.text:
        for run in paragraph.runs:
            run.font.color.rgb = UAO_RED
            run.bold = True


doc.save(RUTA_DOC)
print("\n✅ Documento actualizado con branding UAO completo.")
