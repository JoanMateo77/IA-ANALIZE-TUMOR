"""
Agrega el nombre del docente Julián René Muñoz en la portada,
justo después del código estudiantil.
"""
from docx import Document
from docx.shared import Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from copy import deepcopy

RUTA_DOC = "/Users/dev/Downloads/BASESDEDATOS2/QUIZZ15ABRIL/QUIZ_15_ABRIL_Joan_Mateo.docx"
doc = Document(RUTA_DOC)

UAO_GRIS = RGBColor(60, 60, 60)
agregado = False

# Buscamos el párrafo que dice "Código estudiantil:"
for i, paragraph in enumerate(doc.paragraphs):
    if "Código estudiantil:" in paragraph.text:
        # Clonamos su estructura para mantener formato (centrado)
        base_p = paragraph._element

        # 1) párrafo vacío (espacio)
        p_vacio = deepcopy(base_p)
        for r in p_vacio.findall(qn('w:r')):
            p_vacio.remove(r)
        # Limpiar texto agregando un run vacío
        r_vacio = OxmlElement('w:r')
        t_vacio = OxmlElement('w:t')
        t_vacio.text = ""
        r_vacio.append(t_vacio)
        p_vacio.append(r_vacio)
        base_p.addnext(p_vacio)

        # 2) "Docente" (título)
        p_label = deepcopy(base_p)
        for r in p_label.findall(qn('w:r')):
            p_label.remove(r)
        r_label = OxmlElement('w:r')
        rpr_label = OxmlElement('w:rPr')
        b = OxmlElement('w:b')
        rpr_label.append(b)
        sz = OxmlElement('w:sz')
        sz.set(qn('w:val'), '22')  # 11pt × 2
        rpr_label.append(sz)
        color = OxmlElement('w:color')
        color.set(qn('w:val'), '3C3C3C')
        rpr_label.append(color)
        r_label.append(rpr_label)
        t_label = OxmlElement('w:t')
        t_label.text = "Docente"
        r_label.append(t_label)
        p_label.append(r_label)
        p_vacio.addnext(p_label)

        # 3) "Julián René Muñoz"
        p_name = deepcopy(base_p)
        for r in p_name.findall(qn('w:r')):
            p_name.remove(r)
        r_name = OxmlElement('w:r')
        rpr_name = OxmlElement('w:rPr')
        sz_n = OxmlElement('w:sz')
        sz_n.set(qn('w:val'), '24')  # 12pt × 2
        rpr_name.append(sz_n)
        color_n = OxmlElement('w:color')
        color_n.set(qn('w:val'), '3C3C3C')
        rpr_name.append(color_n)
        r_name.append(rpr_name)
        t_name = OxmlElement('w:t')
        t_name.text = "Julián René Muñoz"
        r_name.append(t_name)
        p_name.append(r_name)
        p_label.addnext(p_name)

        agregado = True
        print("Docente agregado: Julián René Muñoz")
        break

if not agregado:
    print("ADVERTENCIA: no se encontró 'Código estudiantil' en la portada.")

doc.save(RUTA_DOC)
print("Documento guardado.")
