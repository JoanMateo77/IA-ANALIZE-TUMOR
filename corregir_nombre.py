"""
Corrige el nombre en la portada a 'Joan Mateo Cardona'.
"""
from docx import Document
from docx.shared import Pt, RGBColor

RUTA_DOC = "/Users/dev/Downloads/BASESDEDATOS2/QUIZZ15ABRIL/QUIZ_15_ABRIL_Joan_Mateo.docx"
doc = Document(RUTA_DOC)

UAO_GRAY = RGBColor(60, 60, 60)
actualizado = False

for paragraph in doc.paragraphs:
    texto = paragraph.text.strip()
    if texto in ("Joan Mateo Ramírez Burbano", "Joan Mateo"):
        # Limpiar y rescribir
        for run in paragraph.runs:
            run.text = ""
        run = paragraph.runs[0] if paragraph.runs else paragraph.add_run()
        run.text = "Joan Mateo Cardona"
        run.font.size = Pt(12)
        run.bold = True
        run.font.color.rgb = UAO_GRAY
        actualizado = True
        print(f"Nombre actualizado a: Joan Mateo Cardona")
        break

if not actualizado:
    print("ADVERTENCIA: no se encontró la línea del nombre.")

doc.save(RUTA_DOC)
print("Documento guardado.")
