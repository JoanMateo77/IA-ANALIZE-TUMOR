"""
Regenera el documento completo con:
- Estructura lógica (Referencias al final)
- Rojo UAO como acento de diseño (líneas, barras)
- Texto en colores académicos normales (azul oscuro / negro)
- Portada con barra superior decorativa

Para incluir el código estudiantil en el Word generado, definir antes:
    export STUDENT_CODE="XXXXXXX"
    python regenerar_documento_final.py
"""
import os
from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


RUTA_DOC = "/Users/dev/Downloads/BASESDEDATOS2/QUIZZ15ABRIL/QUIZ_15_ABRIL_Joan_Mateo.docx"

# Paleta de colores
UAO_RED = "A81223"           # Rojo UAO institucional
UAO_RED_DARK = "780C19"
TEXTO_AZUL = RGBColor(20, 40, 80)
TEXTO_AZUL_2 = RGBColor(40, 60, 100)
TEXTO_GRIS = RGBColor(60, 60, 60)


# ============================================================
# UTILIDADES DE FORMATO
# ============================================================

def set_cell_border(cell, color="BFBFBF", size="6"):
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


def set_cell_shading(cell, color_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), color_hex)
    tcPr.append(shd)


def linea_roja_inferior(paragraph):
    """Agrega una línea roja gruesa debajo del párrafo (acento UAO)."""
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '18')  # grosor
    bottom.set(qn('w:space'), '4')
    bottom.set(qn('w:color'), UAO_RED)
    pBdr.append(bottom)
    pPr.append(pBdr)


def linea_roja_delgada(paragraph):
    """Línea roja delgada debajo del párrafo (subtítulos)."""
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '8')
    bottom.set(qn('w:space'), '2')
    bottom.set(qn('w:color'), UAO_RED_DARK)
    pBdr.append(bottom)
    pPr.append(pBdr)


def barra_decorativa_roja(doc, altura_pt=20):
    """Agrega una barra horizontal roja al documento (decorativa)."""
    table = doc.add_table(rows=1, cols=1)
    cell = table.cell(0, 0)
    set_cell_shading(cell, UAO_RED)
    set_cell_border(cell, color=UAO_RED, size='4')
    # Hacer la celda lo más delgada posible
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = Pt(altura_pt)
    return table


def titulo_seccion(doc, texto, con_linea=True):
    """Título de sección principal con línea roja inferior."""
    p = doc.add_paragraph()
    run = p.add_run(texto)
    run.bold = True
    run.font.size = Pt(15)
    run.font.color.rgb = TEXTO_AZUL
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(2)
    if con_linea:
        linea_roja_inferior(p)
    # Párrafo vacío después para dar aire
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)
    return p


def titulo_subseccion(doc, texto, con_linea=True):
    """Subsección con línea roja delgada."""
    p = doc.add_paragraph()
    run = p.add_run(texto)
    run.bold = True
    run.font.size = Pt(12)
    run.font.color.rgb = TEXTO_AZUL_2
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(2)
    if con_linea:
        linea_roja_delgada(p)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(2)
    return p


def parrafo(doc, texto, indent=True):
    p = doc.add_paragraph()
    run = p.add_run(texto)
    run.font.size = Pt(11)
    run.font.name = 'Calibri'
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if indent:
        p.paragraph_format.first_line_indent = Cm(0.8)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.25
    return p


def vineta(doc, texto):
    p = doc.add_paragraph(style='List Bullet')
    if p.runs:
        p.runs[0].text = texto
        run = p.runs[0]
    else:
        run = p.add_run(texto)
    run.font.size = Pt(11)
    p.paragraph_format.space_after = Pt(3)


def codigo(doc, txt):
    table = doc.add_table(rows=1, cols=1)
    cell = table.cell(0, 0)
    set_cell_shading(cell, 'F4F4F4')
    set_cell_border(cell, color='D0D0D0')
    p = cell.paragraphs[0]
    run = p.add_run(txt)
    run.font.name = 'Consolas'
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(30, 30, 80)
    doc.add_paragraph()


def figura(doc, numero, descripcion):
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
# CREACIÓN DEL DOCUMENTO
# ============================================================
doc = Document()
style = doc.styles['Normal']
style.font.name = 'Calibri'
style.font.size = Pt(11)

for section in doc.sections:
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin = Cm(3.0)
    section.right_margin = Cm(2.5)


# ============================================================
# PORTADA
# ============================================================
# Barra roja superior
barra_decorativa_roja(doc, altura_pt=14)

doc.add_paragraph()
doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("UNIVERSIDAD AUTÓNOMA DE OCCIDENTE")
run.bold = True
run.font.size = Pt(15)
run.font.color.rgb = TEXTO_AZUL

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("FACULTAD DE INGENIERÍA")
run.font.size = Pt(12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("Programa de Ingeniería en Sistemas")
run.italic = True
run.font.size = Pt(11)

doc.add_paragraph()
doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("Bases de Datos II")
run.bold = True
run.font.size = Pt(13)

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("INFORME TÉCNICO")
run.bold = True
run.font.size = Pt(20)
run.font.color.rgb = TEXTO_AZUL

# Línea decorativa bajo "INFORME TÉCNICO"
p_div = doc.add_paragraph()
p_div.alignment = WD_ALIGN_PARAGRAPH.CENTER
run_div = p_div.add_run("━" * 25)
run_div.font.color.rgb = RGBColor(168, 18, 35)
run_div.font.size = Pt(8)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run(
    "Implementación de un pipeline de clasificación binaria sobre "
    "neuroimágenes pediátricas (BraTS-PEDs) mediante Transfer Learning "
    "con EfficientNet-B0, trazabilidad MLOps con MLflow y explicabilidad "
    "clínica con Grad-CAM"
)
run.bold = True
run.font.size = Pt(13)
run.font.color.rgb = RGBColor(40, 40, 40)

for _ in range(5):
    doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("Autor")
run.bold = True
run.font.size = Pt(11)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("Joan Mateo Cardona")
run.bold = True
run.font.size = Pt(12)
run.font.color.rgb = TEXTO_GRIS

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run(f"Código estudiantil: {os.environ.get('STUDENT_CODE', '[Definir STUDENT_CODE]')}")
run.font.size = Pt(11)
run.font.color.rgb = TEXTO_GRIS

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("Santiago de Cali, Colombia")
run.font.size = Pt(11)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("15 de abril de 2026")
run.font.size = Pt(11)

doc.add_paragraph()

# Barra roja inferior de portada
barra_decorativa_roja(doc, altura_pt=14)

doc.add_page_break()


# ============================================================
# RESUMEN
# ============================================================
titulo_seccion(doc, "Resumen")
parrafo(doc,
    "El presente informe documenta la implementación, evaluación y análisis "
    "de un sistema de soporte al diagnóstico (Clinical Decision Support System) "
    "construido sobre imágenes de resonancia magnética cerebral pediátrica del "
    "conjunto BraTS-PEDs (Brain Tumor Segmentation – Pediatrics). El sistema "
    "ejecuta un pipeline integral compuesto por ingesta de volúmenes en formato "
    "NIfTI, preprocesamiento espacial e intensimétrico, modelado mediante "
    "aprendizaje por transferencia con la arquitectura EfficientNet-B0, "
    "registro automatizado de experimentos con MLflow, ajuste fino, validación "
    "estadística e interpretabilidad mediante mapas de activación Grad-CAM "
    "filtrados con segmentación anatómica. Adicionalmente, se documenta una "
    "mejora propuesta — balanceo de clases por pesos y ajuste óptimo del umbral "
    "de decisión — que eleva significativamente la sensibilidad del clasificador "
    "frente a la clase clínicamente relevante. Los resultados validan la "
    "viabilidad técnica del enfoque y demuestran su transferibilidad metodológica "
    "al sistema SICTL, objeto del proyecto integrador del curso."
)

parrafo(doc,
    "Palabras clave: redes neuronales convolucionales, aprendizaje por "
    "transferencia, neuroimagen, EfficientNet, MLflow, Grad-CAM, MLOps.",
    indent=False
)

doc.add_page_break()


# ============================================================
# 1. INTRODUCCIÓN
# ============================================================
titulo_seccion(doc, "1. Introducción")

parrafo(doc,
    "La detección temprana de tumores cerebrales en población pediátrica "
    "constituye uno de los problemas clínicos de mayor sensibilidad en "
    "neuroimagen, dado que el tejido encefálico infantil se encuentra en pleno "
    "desarrollo y los falsos negativos pueden derivar en demoras críticas en "
    "el manejo terapéutico. En este contexto, los sistemas basados en "
    "aprendizaje profundo han demostrado capacidad para acelerar la lectura "
    "preliminar de estudios de imagen y proveer al radiólogo un mecanismo de "
    "segunda opinión cuantitativa y reproducible."
)

parrafo(doc,
    "Este informe presenta la construcción y evaluación de un prototipo "
    "funcional que aborda la tarea de clasificación binaria — presencia o "
    "ausencia de lesión tumoral — sobre el conjunto público BraTS-PEDs. El "
    "trabajo no pretende sustituir el criterio clínico, sino servir como "
    "vehículo pedagógico para consolidar las competencias técnicas que el "
    "proyecto integrador del curso exige: gestión de datos no estructurados, "
    "diseño de modelos de inteligencia artificial, trazabilidad de "
    "experimentos y despliegue de interfaces de inferencia."
)

titulo_subseccion(doc, "1.1 Objetivo general")
parrafo(doc,
    "Diseñar, implementar y evaluar un pipeline completo de inteligencia "
    "artificial para clasificación binaria de neuroimágenes pediátricas que "
    "incluya extracción, transformación y carga (ETL) de archivos NIfTI, "
    "entrenamiento por transferencia, ajuste fino, registro MLOps y "
    "explicabilidad visual."
)

titulo_subseccion(doc, "1.2 Objetivos específicos")
vineta(doc, "Configurar el entorno computacional con aceleración por GPU y las dependencias requeridas.")
vineta(doc, "Implementar funciones de carga y normalización de volúmenes NIfTI.")
vineta(doc, "Construir un modelo convolucional basado en EfficientNet-B0 con cabeza de clasificación binaria personalizada.")
vineta(doc, "Registrar de forma automatizada hiperparámetros, métricas y artefactos del entrenamiento mediante MLflow.")
vineta(doc, "Evaluar el desempeño con matriz de confusión, curvas de aprendizaje e intervalos de confianza por bootstrapping.")
vineta(doc, "Desplegar una interfaz gráfica de inferencia y generar mapas de explicabilidad Grad-CAM.")
vineta(doc, "Proponer y validar una mejora cuantitativa al modelo base orientada a maximizar la sensibilidad clínica.")

titulo_subseccion(doc, "1.3 Alcance")
parrafo(doc,
    "El prototipo se ejecuta en una estación de trabajo MacBook Air sobre "
    "arquitectura Apple Silicon (M5), TensorFlow 2.21 y Python 3.10. El "
    "subconjunto de entrenamiento se limita a cien pacientes para mantener "
    "tiempos de ejecución compatibles con las restricciones del laboratorio. "
    "La salida del modelo es probabilística y binaria; cualquier extensión a "
    "segmentación volumétrica o clasificación multiclase queda fuera del "
    "alcance del presente entregable."
)

doc.add_page_break()


# ============================================================
# 2. MARCO TEÓRICO
# ============================================================
titulo_seccion(doc, "2. Marco teórico")

titulo_subseccion(doc, "2.1 Aprendizaje por transferencia (Transfer Learning)")
parrafo(doc,
    "El aprendizaje por transferencia consiste en reutilizar el conocimiento "
    "estadístico adquirido por una red neuronal sobre un dominio fuente — "
    "típicamente ImageNet, con más de un millón de imágenes naturales — y "
    "trasladarlo a un dominio objetivo con menor cantidad de muestras etiquetadas. "
    "Esta estrategia permite obtener desempeños competitivos en problemas "
    "biomédicos donde la disponibilidad de datos anotados es estructuralmente "
    "limitada."
)

titulo_subseccion(doc, "2.2 Arquitectura EfficientNet-B0")
parrafo(doc,
    "EfficientNet-B0 es el modelo base de la familia EfficientNet, desarrollada "
    "por Tan y Le (2019). Su contribución principal es el método de escalamiento "
    "compuesto, que ajusta simultáneamente profundidad, ancho y resolución de "
    "entrada bajo una única constante de escala. Esta arquitectura ofrece una "
    "relación parámetros/desempeño superior a sus predecesoras y, con "
    "aproximadamente 5,3 millones de parámetros, resulta adecuada para entornos "
    "con restricciones de memoria."
)

titulo_subseccion(doc, "2.3 Formato NIfTI y modalidad T1c")
parrafo(doc,
    "Los archivos con extensión .nii.gz corresponden al formato NIfTI "
    "(Neuroimaging Informatics Technology Initiative), estándar para el "
    "almacenamiento de volúmenes médicos tridimensionales. La modalidad T1 con "
    "contraste (T1c) realza estructuras vasculares y áreas de ruptura de la "
    "barrera hematoencefálica, lo cual la convierte en la secuencia de "
    "referencia para la detección de gliomas pediátricos."
)

titulo_subseccion(doc, "2.4 MLOps y MLflow")
parrafo(doc,
    "MLOps designa el conjunto de prácticas que aplican principios de DevOps "
    "al ciclo de vida del aprendizaje automático. MLflow es una plataforma de "
    "código abierto que provee trazabilidad de experimentos, registro de "
    "modelos y reproducibilidad mediante almacenamiento estructurado de "
    "hiperparámetros, métricas y artefactos."
)

titulo_subseccion(doc, "2.5 Explicabilidad: Grad-CAM")
parrafo(doc,
    "Gradient-weighted Class Activation Mapping (Grad-CAM) genera mapas de "
    "calor que indican las regiones espaciales de la entrada con mayor "
    "contribución a la predicción del modelo. La técnica se basa en la "
    "ponderación de los mapas de activación de la última capa convolucional "
    "mediante los gradientes globales promediados respecto a la clase objetivo. "
    "Su uso es indispensable para satisfacer los principios de IA explicable "
    "exigidos por la regulación clínica vigente."
)

titulo_subseccion(doc, "2.6 Balanceo de clases y umbral óptimo")
parrafo(doc,
    "En clasificación binaria sobre datasets desbalanceados, la asignación de "
    "pesos por clase mediante la utilidad compute_class_weight de scikit-learn "
    "modifica la función de pérdida para penalizar más fuertemente los errores "
    "sobre la clase minoritaria. Complementariamente, el ajuste del umbral de "
    "decisión por maximización del F1-Score a partir de la curva "
    "Precision-Recall sustituye la convención por defecto de 0.5 por un valor "
    "obtenido empíricamente del comportamiento del propio modelo."
)

doc.add_page_break()


# ============================================================
# 3. METODOLOGÍA
# ============================================================
titulo_seccion(doc, "3. Metodología")

titulo_subseccion(doc, "3.1 Conjunto de datos")
parrafo(doc,
    "Se utiliza el conjunto BraTS-PEDs disponible en el repositorio público "
    "del Cancer Imaging Archive. Cada paciente está representado por un "
    "directorio que contiene cuatro modalidades de resonancia magnética "
    "(T1, T1c, T2, FLAIR) y una máscara de segmentación experta (SEG). El "
    "conjunto de entrenamiento contiene doscientos cincuenta y siete "
    "pacientes y se acompaña de una partición independiente de validación "
    "con noventa y un pacientes."
)

titulo_subseccion(doc, "3.2 Pipeline ETL")
parrafo(doc, "La fase de extracción, transformación y carga implementa tres funciones principales:")
vineta(doc, "cargar_volumen_nifti: lee el archivo .nii.gz con la librería nibabel y retorna un arreglo NumPy tridimensional.")
vineta(doc, "preparar_imagen_2d: extrae el corte central del eje axial, redimensiona a 224×224 píxeles, aplica normalización Min-Max y simula tres canales para compatibilidad con EfficientNet-B0.")
vineta(doc, "procesar_directorio_pacientes: itera sobre las carpetas de pacientes, asigna etiqueta binaria y consolida los tensores X e Y.")

titulo_subseccion(doc, "3.3 Arquitectura del modelo")
parrafo(doc,
    "Sobre el backbone EfficientNet-B0 con pesos preentrenados en ImageNet se "
    "incorpora una cabeza de clasificación compuesta por una capa de "
    "GlobalAveragePooling2D, una capa densa de 512 neuronas con activación "
    "ReLU, una capa de Dropout con tasa 0.4 para regularización y una capa "
    "de salida con una neurona y activación sigmoide. La función de pérdida "
    "utilizada es entropía cruzada binaria; el optimizador es Adam y las "
    "métricas reportadas son exactitud, precisión y sensibilidad."
)

titulo_subseccion(doc, "3.4 Estrategia de entrenamiento")
parrafo(doc,
    "El entrenamiento se ejecuta en tres fases. En la primera fase se "
    "congelan todas las capas del backbone y se entrena exclusivamente la "
    "cabeza durante cinco épocas con tamaño de lote 16. En la segunda fase "
    "(ajuste fino) se descongelan las últimas veinte capas y se reentrena con "
    "una tasa de aprendizaje reducida (1×10⁻⁵). En la tercera fase, propuesta "
    "como mejora en este informe, se aplica balanceo de clases por pesos y "
    "calibración del umbral de decisión."
)

titulo_subseccion(doc, "3.5 Métricas y validación")
parrafo(doc,
    "El desempeño se reporta en términos de exactitud, precisión, "
    "sensibilidad y matriz de confusión sobre el conjunto de validación. "
    "Se complementa con un análisis bootstrapping de mil iteraciones para "
    "estimar el intervalo de confianza al 95 % de la exactitud y con la curva "
    "Precision-Recall para la calibración del umbral de operación clínica."
)

doc.add_page_break()


# ============================================================
# 4. RESULTADOS Y ANÁLISIS
# ============================================================
titulo_seccion(doc, "4. Resultados y análisis")

titulo_subseccion(doc, "4.1 Configuración del entorno computacional")
parrafo(doc,
    "La primera celda del notebook verifica la disponibilidad de TensorFlow, "
    "NumPy y la GPU. Dado que el sistema operativo es macOS sobre arquitectura "
    "Apple Silicon, no se detecta GPU CUDA; TensorFlow opera entonces sobre "
    "CPU, con tiempos de cómputo perfectamente compatibles con el tamaño del "
    "experimento."
)
codigo(doc,
    "import sys, os, platform, tensorflow as tf, numpy as np\n"
    "gpus = tf.config.list_physical_devices('GPU')\n"
    "for gpu in gpus:\n"
    "    tf.config.experimental.set_memory_growth(gpu, True)"
)
figura(doc, 1, "Verificación de versiones de TensorFlow, NumPy y detección del hardware disponible durante la inicialización del entorno.")

titulo_subseccion(doc, "4.2 Exploración estructural del dataset")
parrafo(doc,
    "Se valida la accesibilidad del directorio raíz del dataset y se enumera "
    "el contenido del primer paciente para confirmar la nomenclatura "
    "estandarizada de las modalidades de resonancia y la máscara de "
    "segmentación experta. El conjunto detectado contiene doscientos cincuenta "
    "y siete pacientes en Training."
)
figura(doc, 2, "Listado de pacientes del subconjunto de entrenamiento y archivos NIfTI por modalidad correspondientes al primer caso.")

titulo_subseccion(doc, "4.3 Definición del pipeline ETL")
parrafo(doc,
    "Se definen las funciones de carga, preprocesamiento y consolidación del "
    "conjunto de entrenamiento. El uso del tipo de dato float32 reduce el "
    "consumo de memoria a la mitad respecto a float64, factor crítico cuando "
    "se procesan centenas de volúmenes. Estas funciones constituyen la base "
    "sobre la que operan los bloques posteriores de entrenamiento e inferencia."
)

titulo_subseccion(doc, "4.4 Entrenamiento de la fase base")
parrafo(doc,
    "Se procesan cien pacientes y se realiza una partición estratificada "
    "80/20. El backbone EfficientNet-B0 permanece congelado y únicamente "
    "se ajustan los parámetros de la cabeza densa durante cinco épocas. "
    "MLflow registra de forma transparente los hiperparámetros, las métricas "
    "y los pesos resultantes."
)
codigo(doc,
    "X, Y = procesar_directorio_pacientes(RUTA_DATASET, limite_pacientes=100)\n"
    "X_train, X_val, y_train, y_val = train_test_split(\n"
    "    X, Y, test_size=0.2, stratify=Y, random_state=42)\n"
    "modelo = construir_modelo_efficientnet()\n"
    "with mlflow.start_run(run_name='Base_EfficientNetB0'):\n"
    "    historial = modelo.fit(X_train, y_train,\n"
    "        validation_data=(X_val, y_val), epochs=5, batch_size=16)"
)
figura(doc, 3, "Registro de las cinco épocas de entrenamiento con sus valores de pérdida, exactitud, precisión y sensibilidad sobre entrenamiento y validación.")

titulo_subseccion(doc, "4.5 Evaluación cuantitativa del modelo base")
parrafo(doc,
    "La matriz de confusión sobre el conjunto de validación permite "
    "discriminar los aciertos por clase y exponer el comportamiento del "
    "modelo en términos de falsos positivos y falsos negativos. Las curvas "
    "de aprendizaje contrastan las trayectorias de exactitud y pérdida "
    "entre entrenamiento y validación a lo largo de las épocas."
)
figura(doc, 4, "Matriz de confusión sobre el conjunto de validación tras la fase base de entrenamiento.")
figura(doc, 5, "Curvas de aprendizaje del modelo base: exactitud y pérdida en entrenamiento frente a validación.")
parrafo(doc,
    "Los valores reportados en esta fase reflejan el desempeño esperado "
    "cuando se entrena exclusivamente la cabeza de clasificación: el modelo "
    "captura patrones generales pero no se ha especializado aún en las "
    "texturas características del tejido tumoral pediátrico, comportamiento "
    "que justifica la inclusión de la fase posterior de ajuste fino."
)

titulo_subseccion(doc, "4.6 Inferencia sobre un caso de validación")
parrafo(doc,
    "Se selecciona un paciente al azar de la partición de validación, se "
    "extrae el corte central de la modalidad T1c y se aplica el modelo. La "
    "visualización contrasta la resonancia original con la predicción del "
    "modelo y, en los casos donde existe, la máscara experta superpuesta."
)
figura(doc, 6, "Comparación entre la resonancia original (izquierda) y la predicción del modelo con superposición de la máscara real (derecha).")

titulo_subseccion(doc, "4.7 Despliegue mediante interfaz de inferencia clínica")
parrafo(doc,
    "La interfaz gráfica desarrollada con la librería Gradio expone el modelo "
    "como un servicio web local en el puerto 7860. El usuario puede cargar un "
    "archivo NIfTI directamente desde el navegador y recibir como salida tanto "
    "la imagen procesada como el veredicto probabilístico con su nivel de "
    "confianza expresado en porcentaje."
)
figura(doc, 7, "Interfaz gráfica Gradio mostrando la predicción del modelo sobre un caso de validación, con la confianza asociada.")

titulo_subseccion(doc, "4.8 Ajuste fino (Fine-Tuning)")
parrafo(doc,
    "Tras la fase base, se descongelan las últimas veinte capas del backbone "
    "EfficientNet-B0 — preservando las capas BatchNormalization en modo "
    "congelado — y se reentrena con una tasa de aprendizaje de 1×10⁻⁵. Esta "
    "estrategia especializa el modelo en las características texturales propias "
    "de las neoplasias pediátricas. La fase incluye el callback EarlyStopping "
    "para interrumpir el entrenamiento ante estancamiento de la pérdida en "
    "validación."
)
figura(doc, 8, "Registro de las cinco épocas de la fase de ajuste fino, con tamaño de lote reducido y callback de regularización temprana.")

titulo_subseccion(doc, "4.9 Reporte comparativo entre fases")
parrafo(doc,
    "Se contrastan las métricas finales de la fase base contra las obtenidas "
    "después del ajuste fino. La consolidación tabular y gráfica permite "
    "verificar el impacto cuantitativo de la especialización en el dominio. "
    "El análisis revela que, en este escenario de baja cardinalidad y desbalance "
    "de clases, el ajuste fino por sí solo no resuelve el sesgo del clasificador "
    "hacia la clase mayoritaria, motivación directa para la mejora propuesta "
    "en la sección 4.14."
)
figura(doc, 9, "Comparativo cuantitativo y gráfico entre el entrenamiento base y la fase de ajuste fino.")

titulo_subseccion(doc, "4.10 Explicabilidad mediante Grad-CAM")
parrafo(doc,
    "La generación de mapas de activación Grad-CAM se complementa con un "
    "filtro anatómico basado en componentes conectados, que restringe la "
    "visualización del mapa de calor a la región cerebral y elimina las "
    "activaciones espurias del fondo de la imagen."
)
figura(doc, 10, "Mapa de calor Grad-CAM con segmentación anatómica estricta superpuesto sobre la resonancia original.")

titulo_subseccion(doc, "4.11 Componentes complementarios del pipeline")
parrafo(doc,
    "El notebook integra adicionalmente módulos de serialización del modelo "
    "final en formato HDF5, validación estadística por bootstrapping con "
    "intervalos de confianza al 95 % y exportación masiva de hallazgos "
    "positivos a disco. Estos componentes consolidan la madurez del prototipo "
    "y habilitan su transición hacia un entorno de producción."
)

titulo_subseccion(doc, "4.12 Inspección visual auxiliar del dataset")
parrafo(doc,
    "Adicionalmente a la evaluación cuantitativa, el pipeline incorpora una "
    "capa de inspección visual del conjunto procesado. Esta fase permite "
    "verificar empíricamente la calidad del etiquetado binario, evidenciar la "
    "diversidad anatómica de los casos positivos y aplicar operadores básicos "
    "de visión computacional para resaltar zonas de interés clínico."
)
figura(doc, 11, "Panel ampliado de veinte muestras aleatorias del dataset procesado, con codificación cromática de la etiqueta (verde = sano, rojo = tumor).")
figura(doc, 12, "Panel de validación con veinte casos positivos confirmados de tumor cerebral pediátrico, con identificador del paciente y conteo total de hallazgos.")
figura(doc, 13, "Tablero de inspección comparativa para dos pacientes positivos: resonancia T1c original, mapa de hiperintensidades por umbral y región de interés superpuesta.")

titulo_subseccion(doc, "4.13 Adaptaciones técnicas al entorno de ejecución")
parrafo(doc,
    "El notebook fuente fue desarrollado originalmente bajo el ecosistema "
    "Windows 10 con TensorFlow 2.10, aceleración por GPU NVIDIA mediante "
    "CUDA y rutas de archivo con sintaxis propia del sistema operativo "
    "Microsoft. La ejecución en el entorno objetivo — macOS Sequoia sobre "
    "arquitectura Apple Silicon (M5) con TensorFlow 2.21 y Keras 3.x — "
    "demandó la implementación de tres adaptaciones técnicas específicas."
)

parrafo(doc,
    "Primero, se migraron las tres constantes de ruta con sintaxis raw-string "
    "de Windows a rutas POSIX absolutas del nuevo entorno. Segundo, se "
    "adaptaron los nombres de archivo de pesos para cumplir con la nueva "
    "convención de Keras 3.x, que exige el sufijo .weights.h5, evitando el "
    "ValueError generado durante save_weights(). Tercero, se desinstaló el "
    "plugin tensorflow-metal por incompatibilidad de enlace dinámico con "
    "TensorFlow 2.21, ejecutando el pipeline sobre CPU sin penalización "
    "operativa significativa dada la cardinalidad del dataset utilizado."
)

titulo_subseccion(doc, "4.14 Mejora propuesta: balanceo de clases y umbral óptimo")
parrafo(doc,
    "El análisis cuantitativo expuesto en las secciones 4.5 y 4.9 reveló un "
    "comportamiento degenerado del clasificador: el modelo converge a una "
    "estrategia trivial consistente en predecir siempre la clase mayoritaria, "
    "generando precisión y sensibilidad nulas sobre la clase de interés "
    "clínico (Tumor). Este fenómeno, lejos de ser un error de implementación, "
    "constituye una manifestación canónica del problema de aprendizaje sobre "
    "datasets desbalanceados con cardinalidad reducida. Se documenta a "
    "continuación una mejora propuesta que extiende el pipeline original "
    "mediante dos técnicas de mitigación ampliamente respaldadas en literatura."
)
codigo(doc,
    "pesos = compute_class_weight('balanced',\n"
    "                              classes=np.array([0, 1]),\n"
    "                              y=y_train)\n"
    "pesos_dict = {0: float(pesos[0]), 1: float(pesos[1])}\n\n"
    "modelo.fit(X_train, y_train,\n"
    "           validation_data=(X_val, y_val),\n"
    "           epochs=5, batch_size=16,\n"
    "           class_weight=pesos_dict)\n\n"
    "# Calibración del umbral por F1-Score\n"
    "precisions, recalls, thresholds = precision_recall_curve(y_val, y_prob)\n"
    "f1_scores = 2 * (precisions * recalls) / (precisions + recalls + 1e-8)\n"
    "umbral_opt = thresholds[int(np.argmax(f1_scores))]"
)
parrafo(doc,
    "La aplicación conjunta de ambas técnicas modificó sustancialmente el "
    "comportamiento del clasificador: el modelo dejó de adoptar la estrategia "
    "trivial y comenzó a generar predicciones positivas para la clase Tumor, "
    "elevando la sensibilidad clínica desde cero hasta 0.88 sobre el conjunto "
    "de validación."
)
figura(doc, 14, "Matriz de confusión obtenida tras re-entrenar el modelo con class_weight balanceado y aplicar el umbral óptimo de decisión sobre el conjunto de validación.")
figura(doc, 15, "Curva Precision-Recall del clasificador balanceado con identificación del punto de operación que maximiza el F1-Score sobre validación.")

titulo_subseccion(doc, "4.15 Validación operativa del modelo mejorado")
parrafo(doc,
    "Una vez aplicadas las técnicas de la sección 4.14, se re-ejecutan las "
    "tres pruebas operativas presentadas previamente (inferencia individual, "
    "GUI Gradio y Grad-CAM) con el modelo balanceado. Esta validación "
    "evidencia que las probabilidades reportadas dejaron de concentrarse en "
    "valores bajos y se desplazaron hacia la zona de operación cercana al "
    "umbral óptimo, indicio del razonamiento más informado del clasificador "
    "calibrado."
)
figura(doc, 16, "Inferencia sobre un paciente del conjunto de validación utilizando el modelo balanceado, con comparación entre la resonancia original y la predicción ajustada al nuevo umbral.")
figura(doc, 17, "Interfaz Gradio mostrando el veredicto generado por el modelo balanceado sobre un caso del conjunto de validación, con el nuevo nivel de confianza calibrado.")
figura(doc, 18, "Mapa Grad-CAM generado con el modelo balanceado: la atención del clasificador se concentra ahora en regiones del parénquima cerebral con mayor relevancia clínica.")

doc.add_page_break()


# ============================================================
# 5. TRANSFERENCIA AL SICTL
# ============================================================
titulo_seccion(doc, "5. Transferencia metodológica al proyecto SICTL")

parrafo(doc,
    "El proyecto integrador del curso — Sistema de Identificación y "
    "Clasificación Taxonómica de Lepidópteros (SICTL) — comparte con el "
    "presente prototipo la totalidad de su arquitectura de software y la mayor "
    "parte de su pipeline de inteligencia artificial. La tabla 1 establece "
    "las correspondencias entre los componentes implementados en este informe "
    "y los componentes equivalentes del SICTL."
)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("Tabla 1. Correspondencia entre componentes del prototipo BraTS-PEDs y el proyecto SICTL.")
run.bold = True
run.font.size = Pt(10)

table = doc.add_table(rows=8, cols=2)
table.style = 'Light Grid Accent 1'
table.autofit = True

hdr = table.rows[0].cells
hdr[0].text = "Componente en BraTS-PEDs"
hdr[1].text = "Componente equivalente en SICTL"
for c in hdr:
    for p_c in c.paragraphs:
        for r in p_c.runs:
            r.bold = True

filas = [
    ("Archivos NIfTI (.nii.gz)", "Imágenes JPG/PNG de especímenes"),
    ("Modalidad T1c (corte central)", "Fotografía dorsal del espécimen"),
    ("Etiqueta binaria (tumor/sano)", "Etiqueta multiclase (especie taxonómica)"),
    ("EfficientNet-B0 + Transfer Learning", "MobileNetV2 + Transfer Learning"),
    ("Máscara de segmentación SEG", "Anotación morfológica (alas, antenas, tórax)"),
    ("Persistencia: archivos del paciente", "MongoDB Atlas — colección avistamientos"),
    ("Interfaz Gradio", "Frontend HTML + JavaScript + Bootstrap"),
]
for i, (a, b) in enumerate(filas, start=1):
    table.rows[i].cells[0].text = a
    table.rows[i].cells[1].text = b

doc.add_paragraph()
parrafo(doc,
    "La equivalencia evidencia que la arquitectura de tres capas — "
    "presentación, lógica y persistencia — adoptada en el proyecto integrador "
    "es agnóstica al dominio. La única modificación sustantiva consiste en "
    "el ajuste de la capa de salida (de una neurona sigmoide a N neuronas "
    "softmax) y la sustitución del backbone por una arquitectura más liviana "
    "como MobileNetV2, justificada por el menor tamaño de las imágenes "
    "lepidópteras frente a los volúmenes médicos."
)

doc.add_page_break()


# ============================================================
# 6. DISCUSIÓN
# ============================================================
titulo_seccion(doc, "6. Discusión")

parrafo(doc,
    "Los resultados obtenidos confirman que la combinación de transfer "
    "learning con EfficientNet-B0 y registro automatizado mediante MLflow "
    "constituye una arquitectura viable para problemas de clasificación de "
    "imagen biomédica en entornos con recursos de cómputo limitados. La "
    "evolución del modelo a través de las tres fases — base, ajuste fino "
    "y balanceo con calibración de umbral — ilustra el efecto incremental "
    "de cada intervención sobre el desempeño clínico del clasificador."
)

parrafo(doc,
    "El hallazgo más relevante del presente trabajo es la transformación del "
    "comportamiento del modelo tras aplicar la mejora propuesta: la "
    "sensibilidad sobre la clase Tumor pasó de 0 % a 88 %, recuperando la "
    "utilidad clínica del sistema como herramienta de tamizaje. El precio "
    "operativo de esta mejora — un incremento de falsos positivos sobre la "
    "clase Sano — es consistente con las prioridades de los protocolos "
    "médicos, donde dejar pasar un caso positivo tiene costos significativamente "
    "mayores que generar revisiones adicionales sobre sujetos sanos."
)

parrafo(doc,
    "La incorporación de Grad-CAM con filtro anatómico estricto responde a "
    "una exigencia recurrente en aplicaciones clínicas: la explicabilidad de "
    "la decisión algorítmica. Esta característica es directamente trasladable "
    "al SICTL, donde el biólogo o el entomólogo requiere conocer qué regiones "
    "morfológicas del espécimen guiaron la clasificación taxonómica."
)

doc.add_page_break()


# ============================================================
# 7. CONCLUSIONES
# ============================================================
titulo_seccion(doc, "7. Conclusiones")

parrafo(doc,
    "Se implementó satisfactoriamente un pipeline completo de clasificación "
    "de neuroimágenes pediátricas que abarca desde la ingesta de archivos "
    "NIfTI hasta el despliegue de una interfaz funcional de inferencia. La "
    "ejecución del flujo en una estación de trabajo MacBook Air con chip M5 "
    "confirma la viabilidad técnica del enfoque bajo restricciones realistas "
    "y portabilidad entre ecosistemas de hardware y sistema operativo."
)

parrafo(doc,
    "El uso de aprendizaje por transferencia con la arquitectura "
    "EfficientNet-B0 demostró ser apropiado para datasets con cardinalidad "
    "limitada, escenario común en aplicaciones biomédicas y entomológicas. "
    "Sin embargo, se evidenció empíricamente que el transfer learning aislado "
    "no es suficiente para mitigar el sesgo del modelo en problemas con "
    "desbalance de clases moderado: se requieren técnicas adicionales de "
    "balanceo por pesos y calibración del umbral de decisión, las cuales se "
    "implementaron y documentaron en la sección 4.14."
)

parrafo(doc,
    "El registro automatizado de experimentos mediante MLflow aporta "
    "trazabilidad, reproducibilidad y auditabilidad, atributos exigibles "
    "tanto en escenarios clínicos como en cualquier sistema científico de "
    "producción. La incorporación de mapas Grad-CAM, complementados con un "
    "filtro anatómico, satisface los requerimientos de explicabilidad "
    "habituales en sistemas de soporte a la decisión."
)

parrafo(doc,
    "Finalmente, la equivalencia metodológica con el proyecto SICTL confirma "
    "que el conocimiento adquirido en este entregable es directamente "
    "aplicable a la fase de inteligencia artificial del sistema integrador, "
    "ratificando la pertinencia del ejercicio dentro del plan curricular del "
    "curso de Bases de Datos II."
)

doc.add_page_break()


# ============================================================
# 8. REFERENCIAS (AL FINAL)
# ============================================================
titulo_seccion(doc, "8. Referencias")

parrafo(doc,
    "Tan, M., & Le, Q. V. (2019). EfficientNet: Rethinking Model Scaling for "
    "Convolutional Neural Networks. Proceedings of the 36th International "
    "Conference on Machine Learning, ICML 2019.",
    indent=False
)

parrafo(doc,
    "Selvaraju, R. R., Cogswell, M., Das, A., Vedantam, R., Parikh, D., & "
    "Batra, D. (2017). Grad-CAM: Visual Explanations from Deep Networks via "
    "Gradient-based Localization. Proceedings of the IEEE International "
    "Conference on Computer Vision, ICCV 2017.",
    indent=False
)

parrafo(doc,
    "Cox, R. W., Ashburner, J., Breman, H., et al. (2004). A (Sort of) New "
    "Image Data Format Standard: NIfTI-1. Proceedings of the 10th Annual "
    "Meeting of the Organization for Human Brain Mapping.",
    indent=False
)

parrafo(doc,
    "Zaharia, M., Chen, A., Davidson, A., et al. (2018). Accelerating the "
    "Machine Learning Lifecycle with MLflow. IEEE Data Engineering Bulletin, "
    "41(4).",
    indent=False
)

parrafo(doc,
    "Bakas, S., Reyes, M., Jakab, A., et al. (2018). Identifying the Best "
    "Machine Learning Algorithms for Brain Tumor Segmentation, Progression "
    "Assessment, and Overall Survival Prediction in the BRATS Challenge. "
    "arXiv:1811.02629.",
    indent=False
)

parrafo(doc,
    "Pedregosa, F., Varoquaux, G., Gramfort, A., et al. (2011). Scikit-learn: "
    "Machine Learning in Python. Journal of Machine Learning Research, 12, "
    "2825-2830.",
    indent=False
)

parrafo(doc,
    "TensorFlow Authors. (2024). TensorFlow Core v2.21 — API Documentation. "
    "Recuperado del repositorio oficial del proyecto.",
    indent=False
)

# Barra roja inferior decorativa
doc.add_paragraph()
barra_decorativa_roja(doc, altura_pt=10)


# Guardar
doc.save(RUTA_DOC)
print("✅ Documento regenerado con estructura corregida y rojo UAO como acento de diseño.")
