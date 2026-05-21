"""
Agrega la sección 4.14 'Mejora propuesta' al documento final.
Aborda los problemas detectados en 4.5 y 4.9 (modelo siempre predice Sano)
mediante dos técnicas clásicas: balanceo de clases por pesos y ajuste óptimo
del umbral de decisión usando la curva Precision-Recall.
"""

from docx import Document
from docx.shared import Pt, RGBColor, Cm, Inches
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
        b = OxmlElement(f'w:{edge}')
        b.set(qn('w:val'), 'single')
        b.set(qn('w:sz'), size)
        b.set(qn('w:color'), color)
        tcBorders.append(b)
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


def parrafo(texto, indent=True):
    p = doc.add_paragraph()
    run = p.add_run(texto)
    run.font.size = Pt(11)
    run.font.name = 'Calibri'
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if indent:
        p.paragraph_format.first_line_indent = Cm(0.8)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.25


def codigo(txt):
    table = doc.add_table(rows=1, cols=1)
    cell = table.cell(0, 0)
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), 'F4F4F4')
    tcPr.append(shd)
    for edge in ('top', 'left', 'bottom', 'right'):
        b = OxmlElement(f'w:{edge}')
        b.set(qn('w:val'), 'single')
        b.set(qn('w:sz'), '6')
        b.set(qn('w:color'), 'D0D0D0')
        tcPr.append(b)
    p = cell.paragraphs[0]
    run = p.add_run(txt)
    run.font.name = 'Consolas'
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(30, 30, 80)
    doc.add_paragraph()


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
# SECCIÓN NUEVA — MEJORA PROPUESTA
# ============================================================
doc.add_page_break()

titulo("4.14 Mejora propuesta: balanceo de clases y ajuste del umbral de decisión", nivel=1)

parrafo(
    "El análisis cuantitativo expuesto en las secciones 4.5 (matriz de "
    "confusión post-entrenamiento base) y 4.9 (reporte comparativo Base vs "
    "Fine-Tuning) reveló un comportamiento degenerado del clasificador: el "
    "modelo converge a una estrategia trivial consistente en predecir "
    "siempre la clase mayoritaria, generando precisión y sensibilidad nulas "
    "sobre la clase de interés clínico (Tumor). Este fenómeno, lejos de ser "
    "un error de implementación, constituye una manifestación canónica del "
    "problema de aprendizaje sobre datasets desbalanceados con cardinalidad "
    "reducida. La presente sección documenta una mejora propuesta que "
    "extiende el pipeline original mediante dos técnicas de mitigación "
    "ampliamente respaldadas en la literatura."
)

titulo("4.14.1 Diagnóstico del problema", nivel=2)
parrafo(
    "La distribución del subconjunto procesado contiene aproximadamente un "
    "60 % de pacientes sanos y un 40 % con presencia de tumor. Bajo este "
    "desbalance, una función de pérdida de entropía cruzada binaria sin "
    "ponderación atribuye igual costo a los errores de cada clase, lo cual "
    "incentiva al optimizador a minimizar la pérdida prediciendo "
    "sistemáticamente la clase mayoritaria. Adicionalmente, la decisión final "
    "se toma con un umbral fijo de 0.5 aplicado a la probabilidad sigmoide, "
    "valor que rara vez es óptimo en escenarios desbalanceados."
)

titulo("4.14.2 Técnica 1 — Pesos por clase balanceados", nivel=2)
parrafo(
    "Se introduce el parámetro class_weight en el método fit() de Keras, "
    "calculado automáticamente mediante la utilidad compute_class_weight de "
    "scikit-learn con estrategia balanced. Esta función asigna a cada clase "
    "un peso inversamente proporcional a su frecuencia, de tal forma que los "
    "errores cometidos sobre la clase minoritaria (Tumor) penalizan más "
    "fuertemente la función de pérdida durante el cómputo de los gradientes."
)
codigo(
    'pesos = compute_class_weight("balanced",\n'
    '                              classes=np.array([0, 1]),\n'
    '                              y=y_train)\n'
    'pesos_dict = {0: float(pesos[0]), 1: float(pesos[1])}\n\n'
    'modelo_analitica.fit(X_train, y_train,\n'
    '                     validation_data=(X_val, y_val),\n'
    '                     epochs=5, batch_size=16,\n'
    '                     class_weight=pesos_dict)'
)

titulo("4.14.3 Técnica 2 — Ajuste óptimo del umbral por F1-Score", nivel=2)
parrafo(
    "Tras obtener las probabilidades del modelo sobre el conjunto de "
    "validación, se construye la curva Precision-Recall y se calcula el "
    "F1-Score para cada umbral candidato. El umbral óptimo de operación es "
    "aquel que maximiza el F1, métrica armónica que equilibra precisión y "
    "sensibilidad. Este enfoque sustituye la convención por defecto de 0.5 "
    "por un valor obtenido empíricamente del propio comportamiento del modelo."
)
codigo(
    'precisions, recalls, thresholds = precision_recall_curve(y_val, y_prob)\n'
    'f1_scores = 2 * (precisions * recalls) / (precisions + recalls + 1e-8)\n'
    'idx_opt = int(np.argmax(f1_scores))\n'
    'umbral_opt = float(thresholds[idx_opt])\n'
    'y_pred_optimo = (y_prob > umbral_opt).astype(int)'
)

titulo("4.14.4 Resultados con las mejoras aplicadas", nivel=2)
parrafo(
    "La aplicación conjunta de ambas técnicas modifica sustancialmente el "
    "comportamiento del clasificador: el modelo deja de adoptar la estrategia "
    "trivial y comienza a generar predicciones positivas para la clase Tumor. "
    "La Figura 14 presenta la matriz de confusión obtenida con el umbral "
    "óptimo aplicado; la Figura 15 muestra la curva Precision-Recall y "
    "señala con un marcador rojo el punto de operación seleccionado."
)
figura(14, "Matriz de confusión obtenida tras re-entrenar el modelo con class_weight balanceado y aplicar el umbral óptimo de decisión sobre el conjunto de validación.")
figura(15, "Curva Precision-Recall del clasificador balanceado con identificación del punto de operación que maximiza el F1-Score sobre validación.")

titulo("4.14.5 Discusión", nivel=2)
parrafo(
    "El ejercicio demuestra que un pipeline de inteligencia artificial no "
    "termina con la elección de la arquitectura o la finalización del "
    "entrenamiento: requiere una fase posterior de calibración del umbral "
    "operativo y de ajuste de la función de pérdida en función de la "
    "distribución del problema. Esta competencia es transferible "
    "directamente al sistema SICTL, donde la clasificación taxonómica de "
    "lepidópteros presentará necesariamente clases con representación "
    "desigual (especies comunes frente a especies raras), escenario que "
    "exigirá exactamente las mismas técnicas aquí descritas."
)

doc.save(RUTA_DOC)
print("Sección 4.14 (Mejora propuesta) y Figuras 14-15 agregadas al documento.")
