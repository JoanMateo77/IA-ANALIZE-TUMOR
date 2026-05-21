"""
Inserta una imagen en la figura N del documento Word del quiz.
Uso: python insertar_imagen.py <numero_figura> <ruta_imagen>
Ej:  python insertar_imagen.py 1 /Users/dev/.claude/image-cache/.../6.png
"""

import sys
from docx import Document
from docx.shared import Inches
from docx.oxml.ns import qn

RUTA_DOC = "/Users/dev/Downloads/BASESDEDATOS2/QUIZZ15ABRIL/QUIZ_15_ABRIL_Joan_Mateo.docx"


def insertar_en_figura(num_figura: int, ruta_imagen: str):
    doc = Document(RUTA_DOC)

    # Buscamos el párrafo "Figura {num}." en el documento.
    # La tabla que contiene la imagen está JUSTO antes de ese párrafo.
    body = doc.element.body
    target_text = f"Figura {num_figura}."
    tabla_objetivo = None

    elementos = list(body.iterchildren())
    for i, elem in enumerate(elementos):
        if elem.tag == qn('w:p'):
            texto = ''.join(t.text or '' for t in elem.iter(qn('w:t')))
            if texto.startswith(target_text):
                # Buscar la tabla inmediatamente anterior
                for j in range(i - 1, -1, -1):
                    if elementos[j].tag == qn('w:tbl'):
                        tabla_objetivo = elementos[j]
                        break
                    if elementos[j].tag == qn('w:p'):
                        texto_prev = ''.join(t.text or '' for t in elementos[j].iter(qn('w:t')))
                        if texto_prev.strip():
                            # Hay texto entre el caption y la tabla, paramos
                            continue
                break

    if tabla_objetivo is None:
        print(f"ERROR: no se encontró la figura {num_figura}")
        return False

    # Convertir el elemento XML de tabla al objeto Table de python-docx
    from docx.table import Table
    tabla = Table(tabla_objetivo, doc)
    celda = tabla.cell(0, 0)

    # Limpiar la celda
    for p in list(celda.paragraphs):
        p._element.getparent().remove(p._element)

    # Insertar el párrafo con la imagen
    nuevo_p = celda.add_paragraph()
    nuevo_p.alignment = 1  # centrado
    run = nuevo_p.add_run()
    run.add_picture(ruta_imagen, width=Inches(6.0))

    doc.save(RUTA_DOC)
    print(f"✅ Imagen insertada en Figura {num_figura} del documento.")
    return True


if __name__ == "__main__":
    if len(sys.argv) != 3:
        print("Uso: python insertar_imagen.py <num_figura> <ruta_imagen>")
        sys.exit(1)
    num = int(sys.argv[1])
    ruta = sys.argv[2]
    insertar_en_figura(num, ruta)
