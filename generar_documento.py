"""
Informe Técnico — Quiz 15 de Abril
Sistema de Clasificación de Neuroimágenes Pediátricas (BraTS-PEDs)
Aplicación de Transfer Learning, MLOps y Explicabilidad sobre Pipeline de IA
"""

from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# ============================================================
# UTILIDADES DE FORMATO
# ============================================================

def set_cell_border(cell, color="BFBFBF", size="6"):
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


def set_cell_shading(cell, color_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), color_hex)
    tcPr.append(shd)


def titulo(doc, texto, nivel=1):
    """Títulos con jerarquía visual académica."""
    p = doc.add_paragraph()
    run = p.add_run(texto)
    run.bold = True
    if nivel == 0:
        run.font.size = Pt(22)
        run.font.color.rgb = RGBColor(20, 40, 80)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif nivel == 1:
        run.font.size = Pt(15)
        run.font.color.rgb = RGBColor(20, 40, 80)
    elif nivel == 2:
        run.font.size = Pt(12)
        run.font.color.rgb = RGBColor(40, 60, 100)
    else:
        run.font.size = Pt(11)
        run.font.color.rgb = RGBColor(60, 60, 60)
    p.paragraph_format.space_before = Pt(10 if nivel > 0 else 0)
    p.paragraph_format.space_after = Pt(6)
    return p


def parrafo(doc, texto, justify=True, indent_first=True):
    """Párrafo académico justificado con sangría en la primera línea."""
    p = doc.add_paragraph()
    run = p.add_run(texto)
    run.font.size = Pt(11)
    run.font.name = 'Calibri'
    if justify:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if indent_first:
        p.paragraph_format.first_line_indent = Cm(0.8)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.25
    return p


def codigo(doc, codigo_txt):
    """Bloque de código con fondo gris claro."""
    table = doc.add_table(rows=1, cols=1)
    cell = table.cell(0, 0)
    set_cell_shading(cell, 'F4F4F4')
    set_cell_border(cell, color='D0D0D0')
    p = cell.paragraphs[0]
    run = p.add_run(codigo_txt)
    run.font.name = 'Consolas'
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(30, 30, 80)
    doc.add_paragraph()


def figura(doc, numero, descripcion):
    """Espacio reservado para figura con pie de figura formal."""
    table = doc.add_table(rows=1, cols=1)
    cell = table.cell(0, 0)
    cell.height = Inches(3.2)
    set_cell_border(cell, color='808080', size='8')
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    # Espacios verticales internos
    for _ in range(10):
        cell.add_paragraph()
    # Pie de figura
    pf = doc.add_paragraph()
    pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_lbl = pf.add_run(f"Figura {numero}. ")
    run_lbl.bold = True
    run_lbl.font.size = Pt(10)
    run_desc = pf.add_run(descripcion)
    run_desc.font.size = Pt(10)
    run_desc.italic = True
    pf.paragraph_format.space_after = Pt(12)


def viñeta(doc, texto):
    p = doc.add_paragraph(style='List Bullet')
    run = p.runs[0] if p.runs else p.add_run(texto)
    if not p.runs:
        run = p.add_run(texto)
    else:
        p.runs[0].text = texto
        run = p.runs[0]
    run.font.size = Pt(11)
    p.paragraph_format.space_after = Pt(3)


# ============================================================
# DOCUMENTO
# ============================================================
doc = Document()

# Estilo base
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
for _ in range(3):
    doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("UNIVERSIDAD AUTÓNOMA DE OCCIDENTE")
run.bold = True
run.font.size = Pt(15)
run.font.color.rgb = RGBColor(20, 40, 80)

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
run.font.color.rgb = RGBColor(20, 40, 80)

doc.add_paragraph()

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

doc.add_paragraph()
doc.add_paragraph()
doc.add_paragraph()
doc.add_paragraph()
doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("Autor")
run.bold = True
run.font.size = Pt(11)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("Joan Mateo")
run.font.size = Pt(11)

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("Santiago de Cali, Colombia")
run.font.size = Pt(11)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("15 de abril de 2026")
run.font.size = Pt(11)

doc.add_page_break()


# ============================================================
# RESUMEN
# ============================================================
titulo(doc, "Resumen", nivel=1)
parrafo(doc,
    "El presente informe documenta la implementación, evaluación y análisis "
    "de un sistema de soporte al diagnóstico (Clinical Decision Support System) "
    "construido sobre imágenes de resonancia magnética cerebral pediátrica del "
    "conjunto BraTS-PEDs (Brain Tumor Segmentation – Pediatrics). El sistema "
    "ejecuta un pipeline integral compuesto por ingesta de volúmenes en formato "
    "NIfTI, preprocesamiento espacial e intensimétrico, modelado mediante "
    "aprendizaje por transferencia con la arquitectura EfficientNet-B0, "
    "registro automatizado de experimentos con MLflow, ajuste fino, validación "
    "estadística por bootstrapping e interpretabilidad mediante mapas de "
    "activación Grad-CAM filtrados con segmentación anatómica. Los resultados "
    "obtenidos validan la viabilidad técnica del enfoque y demuestran su "
    "transferibilidad metodológica al sistema SICTL (Sistema de Identificación "
    "y Clasificación Taxonómica de Lepidópteros), objeto del proyecto integrador "
    "del curso."
)

parrafo(doc,
    "Palabras clave: redes neuronales convolucionales, aprendizaje por "
    "transferencia, neuroimagen, EfficientNet, MLflow, Grad-CAM, MLOps.",
    indent_first=False
)

doc.add_page_break()


# ============================================================
# 1. INTRODUCCIÓN
# ============================================================
titulo(doc, "1. Introducción", nivel=1)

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

titulo(doc, "1.1 Objetivo general", nivel=2)
parrafo(doc,
    "Diseñar, implementar y evaluar un pipeline completo de inteligencia "
    "artificial para clasificación binaria de neuroimágenes pediátricas que "
    "incluya extracción, transformación y carga (ETL) de archivos NIfTI, "
    "entrenamiento por transferencia, ajuste fino, registro MLOps y "
    "explicabilidad visual."
)

titulo(doc, "1.2 Objetivos específicos", nivel=2)
viñeta(doc, "Configurar el entorno computacional con aceleración por GPU y las dependencias requeridas.")
viñeta(doc, "Implementar funciones de carga y normalización de volúmenes NIfTI.")
viñeta(doc, "Construir un modelo convolucional basado en EfficientNet-B0 con cabeza de clasificación binaria personalizada.")
viñeta(doc, "Registrar de forma automatizada hiperparámetros, métricas y artefactos del entrenamiento mediante MLflow.")
viñeta(doc, "Evaluar el desempeño con matriz de confusión, curvas de aprendizaje e intervalos de confianza por bootstrapping.")
viñeta(doc, "Desplegar una interfaz gráfica de inferencia y generar mapas de explicabilidad Grad-CAM.")

titulo(doc, "1.3 Alcance", nivel=2)
parrafo(doc,
    "El prototipo se ejecuta en una estación de trabajo Windows 10 con GPU "
    "NVIDIA GTX 1650 Ti (4 GB VRAM), TensorFlow 2.10 y Python 3.10. El "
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
titulo(doc, "2. Marco teórico", nivel=1)

titulo(doc, "2.1 Aprendizaje por transferencia (Transfer Learning)", nivel=2)
parrafo(doc,
    "El aprendizaje por transferencia consiste en reutilizar el conocimiento "
    "estadístico adquirido por una red neuronal sobre un dominio fuente — "
    "típicamente ImageNet, con más de un millón de imágenes naturales — y "
    "trasladarlo a un dominio objetivo con menor cantidad de muestras etiquetadas. "
    "Esta estrategia permite obtener desempeños competitivos en problemas "
    "biomédicos donde la disponibilidad de datos anotados es estructuralmente "
    "limitada."
)

titulo(doc, "2.2 Arquitectura EfficientNet-B0", nivel=2)
parrafo(doc,
    "EfficientNet-B0 es el modelo base de la familia EfficientNet, desarrollada "
    "por Tan y Le (2019). Su contribución principal es el método de escalamiento "
    "compuesto, que ajusta simultáneamente profundidad, ancho y resolución de "
    "entrada bajo una única constante de escala. Esta arquitectura ofrece una "
    "relación parámetros/desempeño superior a sus predecesoras y, con "
    "aproximadamente 5,3 millones de parámetros, resulta adecuada para entornos "
    "con restricciones de memoria como la GTX 1650 Ti."
)

titulo(doc, "2.3 Formato NIfTI y modalidad T1c", nivel=2)
parrafo(doc,
    "Los archivos con extensión .nii.gz corresponden al formato NIfTI "
    "(Neuroimaging Informatics Technology Initiative), estándar para el "
    "almacenamiento de volúmenes médicos tridimensionales. La modalidad T1 con "
    "contraste (T1c) realza estructuras vasculares y áreas de ruptura de la "
    "barrera hematoencefálica, lo cual la convierte en la secuencia de "
    "referencia para la detección de gliomas pediátricos."
)

titulo(doc, "2.4 MLOps y MLflow", nivel=2)
parrafo(doc,
    "MLOps designa el conjunto de prácticas que aplican principios de DevOps "
    "al ciclo de vida del aprendizaje automático. MLflow es una plataforma de "
    "código abierto que provee trazabilidad de experimentos, registro de "
    "modelos y reproducibilidad mediante almacenamiento estructurado de "
    "hiperparámetros, métricas y artefactos."
)

titulo(doc, "2.5 Explicabilidad: Grad-CAM", nivel=2)
parrafo(doc,
    "Gradient-weighted Class Activation Mapping (Grad-CAM) genera mapas de "
    "calor que indican las regiones espaciales de la entrada con mayor "
    "contribución a la predicción del modelo. La técnica se basa en la "
    "ponderación de los mapas de activación de la última capa convolucional "
    "mediante los gradientes globales promediados respecto a la clase objetivo. "
    "Su uso es indispensable para satisfacer los principios de IA explicable "
    "exigidos por la regulación clínica vigente."
)

doc.add_page_break()


# ============================================================
# 3. METODOLOGÍA
# ============================================================
titulo(doc, "3. Metodología", nivel=1)

titulo(doc, "3.1 Conjunto de datos", nivel=2)
parrafo(doc,
    "Se utiliza el conjunto BraTS-PEDs disponible en el repositorio público "
    "del Cancer Imaging Archive. Cada paciente está representado por un "
    "directorio que contiene cuatro modalidades de resonancia magnética "
    "(T1, T1c, T2, FLAIR) y una máscara de segmentación experta (SEG). El "
    "conjunto de entrenamiento contiene más de doscientos sesenta pacientes "
    "y se acompaña de una partición independiente de validación."
)

titulo(doc, "3.2 Pipeline ETL", nivel=2)
parrafo(doc,
    "La fase de extracción, transformación y carga implementa tres funciones "
    "principales:"
)
viñeta(doc, "cargar_volumen_nifti: lee el archivo .nii.gz con la librería nibabel y retorna un arreglo NumPy tridimensional.")
viñeta(doc, "preparar_imagen_2d: extrae el corte central del eje axial, redimensiona a 224×224 píxeles, aplica normalización Min-Max y simula tres canales para compatibilidad con EfficientNet-B0.")
viñeta(doc, "procesar_directorio_pacientes: itera sobre las carpetas de pacientes, asigna etiqueta binaria (1 si la máscara de segmentación contiene voxeles distintos de cero, 0 en caso contrario) y consolida los tensores X e Y.")

titulo(doc, "3.3 Arquitectura del modelo", nivel=2)
parrafo(doc,
    "Sobre el backbone EfficientNet-B0 con pesos preentrenados en ImageNet se "
    "incorpora una cabeza de clasificación compuesta por una capa de "
    "GlobalAveragePooling2D, una capa densa de 512 neuronas con activación "
    "ReLU, una capa de Dropout con tasa 0,4 para regularización y una capa "
    "de salida con una neurona y activación sigmoide. La función de pérdida "
    "utilizada es entropía cruzada binaria; el optimizador es Adam y las "
    "métricas reportadas son exactitud, precisión y sensibilidad."
)

titulo(doc, "3.4 Estrategia de entrenamiento", nivel=2)
parrafo(doc,
    "El entrenamiento se ejecuta en dos fases. En la primera fase se "
    "congelan todas las capas del backbone y se entrena exclusivamente la "
    "cabeza durante cinco épocas con tamaño de lote 16. En la segunda fase "
    "(ajuste fino) se descongelan las últimas veinte capas — manteniendo "
    "congeladas las capas BatchNormalization — y se reentrena con una tasa "
    "de aprendizaje reducida (1×10⁻⁵) y tamaño de lote 8, incorporando el "
    "callback EarlyStopping para mitigar sobreajuste."
)

titulo(doc, "3.5 Métricas y validación", nivel=2)
parrafo(doc,
    "El desempeño se reporta en términos de exactitud, precisión, "
    "sensibilidad y matriz de confusión sobre el conjunto de validación. "
    "Se complementa con un análisis bootstrapping de mil iteraciones para "
    "estimar el intervalo de confianza al 95 % de la exactitud."
)

doc.add_page_break()


# ============================================================
# 4. RESULTADOS Y ANÁLISIS
# ============================================================
titulo(doc, "4. Resultados y análisis", nivel=1)

# 4.1 Entorno
titulo(doc, "4.1 Configuración del entorno computacional", nivel=2)
parrafo(doc,
    "La primera celda del notebook verifica la disponibilidad de TensorFlow, "
    "NumPy y la GPU NVIDIA. Se habilita el crecimiento dinámico de memoria "
    "para evitar la reserva total de la VRAM, condición indispensable en "
    "dispositivos con 4 GB como la GTX 1650 Ti."
)
codigo(doc,
    "import sys, os, platform, tensorflow as tf, numpy as np\n"
    "gpus = tf.config.list_physical_devices('GPU')\n"
    "for gpu in gpus:\n"
    "    tf.config.experimental.set_memory_growth(gpu, True)"
)
figura(doc, 1, "Verificación de versiones de TensorFlow, NumPy y detección de la GPU física, con activación del crecimiento dinámico de memoria.")

# 4.2 Exploración
titulo(doc, "4.2 Exploración estructural del dataset", nivel=2)
parrafo(doc,
    "Se valida la accesibilidad del directorio raíz del dataset y se enumera "
    "el contenido del primer paciente para confirmar la nomenclatura "
    "estandarizada de las modalidades de resonancia y la máscara de "
    "segmentación experta."
)
figura(doc, 2, "Listado de pacientes del subconjunto de entrenamiento y archivos NIfTI por modalidad correspondientes al primer caso.")

# 4.3 ETL (sin figura — bloque de definición)
titulo(doc, "4.3 Definición del pipeline ETL", nivel=2)
parrafo(doc,
    "Se definen las funciones de carga, preprocesamiento y consolidación del "
    "conjunto de entrenamiento. El uso del tipo de dato float32 reduce el "
    "consumo de memoria a la mitad respecto a float64, factor crítico cuando "
    "se procesan centenas de volúmenes. Estas funciones constituyen la base "
    "sobre la que operan los bloques posteriores de entrenamiento e inferencia."
)

# 4.4 Entrenamiento base
titulo(doc, "4.4 Entrenamiento de la fase base", nivel=2)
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

# 4.5 Evaluación
titulo(doc, "4.5 Evaluación cuantitativa del modelo base", nivel=2)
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
    "texturas características del tejido tumoral pediátrico. Este "
    "comportamiento justifica la inclusión de la fase posterior de ajuste fino."
)

# 4.6 Inferencia individual
titulo(doc, "4.6 Inferencia sobre un caso de validación", nivel=2)
parrafo(doc,
    "Se selecciona un paciente al azar de la partición de validación, se "
    "extrae el corte central de la modalidad T1c y se aplica el modelo. La "
    "visualización contrasta la resonancia original con la predicción del "
    "modelo y, en los casos donde existe, la máscara experta superpuesta."
)
figura(doc, 6, "Comparación entre la resonancia original (izquierda) y la predicción del modelo con superposición de la máscara real (derecha).")

# 4.7 Gradio
titulo(doc, "4.7 Despliegue mediante interfaz de inferencia clínica", nivel=2)
parrafo(doc,
    "La interfaz gráfica desarrollada con la librería Gradio expone el modelo "
    "como un servicio web local en el puerto 7860. El usuario puede cargar un "
    "archivo NIfTI directamente desde el navegador y recibir como salida tanto "
    "la imagen procesada como el veredicto probabilístico, con su nivel de "
    "confianza expresado en porcentaje. La consolidación de funciones "
    "auxiliares de inspección visual (paneles de muestras, filtros por clase "
    "y exportación de hallazgos a disco) se integra en el mismo notebook "
    "como herramientas complementarias de auditoría."
)
figura(doc, 7, "Interfaz gráfica Gradio mostrando la predicción del modelo sobre un caso de validación, con la confianza asociada.")

# 4.8 Fine-tuning
titulo(doc, "4.8 Ajuste fino (Fine-Tuning)", nivel=2)
parrafo(doc,
    "Tras la fase base, se descongelan las últimas veinte capas del backbone "
    "EfficientNet-B0 — preservando las capas BatchNormalization en modo "
    "congelado por las razones técnicas establecidas en la literatura — y se "
    "reentrena con una tasa de aprendizaje de 1×10⁻⁵. Esta estrategia "
    "especializa el modelo en las características texturales propias de las "
    "neoplasias pediátricas. La fase incluye el callback EarlyStopping para "
    "interrumpir el entrenamiento ante estancamiento de la pérdida en validación."
)
figura(doc, 8, "Registro de las cinco épocas de la fase de ajuste fino, con tamaño de lote reducido y callbacks de regularización temprana.")

# 4.9 Reporte comparativo
titulo(doc, "4.9 Reporte comparativo entre fases", nivel=2)
parrafo(doc,
    "Se contrastan las métricas finales de la fase base contra las obtenidas "
    "después del ajuste fino. La consolidación tabular y gráfica permite "
    "verificar el impacto cuantitativo de la especialización en el dominio "
    "y respaldar empíricamente la decisión metodológica de incorporar "
    "fine-tuning en el pipeline."
)
figura(doc, 9, "Comparativo cuantitativo y gráfico entre el entrenamiento base y la fase de ajuste fino, contemplando exactitud, precisión y sensibilidad.")

# 4.10 Grad-CAM
titulo(doc, "4.10 Explicabilidad mediante Grad-CAM", nivel=2)
parrafo(doc,
    "La generación de mapas de activación Grad-CAM se complementa con un "
    "filtro anatómico basado en componentes conectados, que restringe la "
    "visualización del mapa de calor a la región cerebral y elimina las "
    "activaciones espurias del fondo de la imagen. Esta característica es "
    "exigible en cualquier sistema clínico de soporte a la decisión y "
    "se replicará en el SICTL como capa de interpretabilidad sobre la "
    "morfología del espécimen."
)
figura(doc, 10, "Mapa de calor Grad-CAM con segmentación anatómica estricta superpuesto sobre la resonancia original.")

# 4.11 Componentes complementarios (sin figura)
titulo(doc, "4.11 Componentes complementarios del pipeline", nivel=2)
parrafo(doc,
    "El notebook integra adicionalmente módulos de serialización del modelo "
    "final en formato HDF5, validación estadística por bootstrapping con "
    "intervalos de confianza al 95 %, exportación masiva de hallazgos "
    "positivos a disco en formato JPG y un encapsulamiento orientado a "
    "objetos en la clase GliomaAnalyzerCDSS (Clinical Decision Support System), "
    "que abstrae el pipeline completo para su consumo desde arquitecturas de "
    "microservicios. Estos componentes consolidan la madurez del prototipo "
    "y habilitan su transición hacia un entorno de producción."
)

doc.add_page_break()


# ============================================================
# 5. TRANSFERENCIA AL SICTL
# ============================================================
titulo(doc, "5. Transferencia metodológica al proyecto SICTL", nivel=1)

parrafo(doc,
    "El proyecto integrador del curso — Sistema de Identificación y "
    "Clasificación Taxonómica de Lepidópteros (SICTL) — comparte con el "
    "presente prototipo la totalidad de su arquitectura de software y la mayor "
    "parte de su pipeline de inteligencia artificial. La tabla 1 establece "
    "las correspondencias entre los componentes implementados en este informe "
    "y los componentes equivalentes del SICTL."
)

# Pie de tabla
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
titulo(doc, "6. Discusión", nivel=1)

parrafo(doc,
    "Los resultados obtenidos confirman que la combinación de transfer "
    "learning con EfficientNet-B0 y registro automatizado mediante MLflow "
    "constituye una arquitectura viable para problemas de clasificación de "
    "imagen biomédica en entornos con recursos de cómputo limitados. La "
    "diferencia de desempeño entre la fase base y la fase de ajuste fino "
    "ilustra el efecto positivo de la especialización de las capas profundas "
    "sobre el dominio objetivo."
)

parrafo(doc,
    "No obstante, el desempeño absoluto del modelo está condicionado por la "
    "cardinalidad limitada del subconjunto utilizado (cien pacientes), por la "
    "reducción dimensional a un único corte axial por sujeto y por la "
    "naturaleza binaria de la tarea. Una extensión natural del trabajo "
    "consiste en migrar a redes 3D, ampliar el conjunto de entrenamiento, "
    "incorporar aumentación de datos y refinar el balanceo de clases."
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
titulo(doc, "7. Conclusiones", nivel=1)

parrafo(doc,
    "Se implementó satisfactoriamente un pipeline completo de clasificación "
    "de neuroimágenes pediátricas que abarca desde la ingesta de archivos "
    "NIfTI hasta el despliegue de una interfaz funcional de inferencia. La "
    "ejecución del flujo en una estación de trabajo con GPU de gama media "
    "confirma la viabilidad técnica del enfoque bajo restricciones realistas."
)

parrafo(doc,
    "El uso de aprendizaje por transferencia con la arquitectura "
    "EfficientNet-B0 demostró ser apropiado para datasets con cardinalidad "
    "limitada, escenario común en aplicaciones biomédicas y entomológicas. "
    "La fase de ajuste fino, aplicada exclusivamente a las últimas capas "
    "convolucionales y con una tasa de aprendizaje conservadora, permite "
    "especializar el modelo sin degradar el conocimiento preentrenado."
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
    "curso."
)

doc.add_page_break()


# ============================================================
# 8. REFERENCIAS
# ============================================================
titulo(doc, "8. Referencias", nivel=1)

parrafo(doc,
    "Tan, M., & Le, Q. V. (2019). EfficientNet: Rethinking Model Scaling for "
    "Convolutional Neural Networks. Proceedings of the 36th International "
    "Conference on Machine Learning, ICML 2019.",
    indent_first=False
)

parrafo(doc,
    "Selvaraju, R. R., Cogswell, M., Das, A., Vedantam, R., Parikh, D., & "
    "Batra, D. (2017). Grad-CAM: Visual Explanations from Deep Networks via "
    "Gradient-based Localization. Proceedings of the IEEE International "
    "Conference on Computer Vision, ICCV 2017.",
    indent_first=False
)

parrafo(doc,
    "Cox, R. W., Ashburner, J., Breman, H., et al. (2004). A (Sort of) New "
    "Image Data Format Standard: NIfTI-1. Proceedings of the 10th Annual "
    "Meeting of the Organization for Human Brain Mapping.",
    indent_first=False
)

parrafo(doc,
    "Zaharia, M., Chen, A., Davidson, A., et al. (2018). Accelerating the "
    "Machine Learning Lifecycle with MLflow. IEEE Data Engineering Bulletin, "
    "41(4).",
    indent_first=False
)

parrafo(doc,
    "Bakas, S., Reyes, M., Jakab, A., et al. (2018). Identifying the Best "
    "Machine Learning Algorithms for Brain Tumor Segmentation, Progression "
    "Assessment, and Overall Survival Prediction in the BRATS Challenge. "
    "arXiv:1811.02629.",
    indent_first=False
)

parrafo(doc,
    "TensorFlow Authors. (2024). TensorFlow Core v2.10 — API Documentation. "
    "Recuperado del repositorio oficial del proyecto.",
    indent_first=False
)


# ============================================================
# GUARDADO
# ============================================================
ruta_salida = "/Users/dev/Downloads/BASESDEDATOS2/QUIZZ15ABRIL/QUIZ_15_ABRIL_Joan_Mateo.docx"
doc.save(ruta_salida)
print(f"Documento generado en: {ruta_salida}")
