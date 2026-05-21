"""
Agrega una sección académica al documento que documenta las adaptaciones
técnicas realizadas para hacer compatible el notebook original (TF 2.10 /
Windows / NVIDIA) con el entorno de ejecución (TF 2.21 / macOS Apple Silicon).
"""

from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


RUTA_DOC = "/Users/dev/Downloads/BASESDEDATOS2/QUIZZ15ABRIL/QUIZ_15_ABRIL_Joan_Mateo.docx"
doc = Document(RUTA_DOC)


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


# ============================================================
# SECCIÓN NUEVA — ADAPTACIONES TÉCNICAS
# ============================================================
doc.add_page_break()

titulo("4.13 Adaptaciones técnicas al entorno de ejecución", nivel=2)

parrafo(
    "El notebook fuente fue desarrollado originalmente bajo el ecosistema "
    "Windows 10 con TensorFlow 2.10, aceleración por GPU NVIDIA mediante "
    "CUDA y rutas de archivo con sintaxis propia del sistema operativo "
    "Microsoft. La ejecución en el entorno objetivo — macOS Sequoia 26.5 "
    "sobre arquitectura Apple Silicon (M5) con TensorFlow 2.21 y Keras 3.x — "
    "demandó la implementación de tres adaptaciones técnicas específicas, "
    "documentadas a continuación, con el fin de garantizar la reproducibilidad "
    "del pipeline."
)

titulo("4.13.1 Migración de rutas de archivo POSIX", nivel=2)
parrafo(
    "Se sustituyeron las rutas con sintaxis Windows (formato raw string con "
    "barras invertidas y prefijo de unidad lógica) por rutas POSIX absolutas "
    "compatibles con sistemas Unix. Concretamente, las constantes que "
    "apuntaban al directorio del dataset original:"
)
codigo(
    'ruta = r"C:\\Users\\jrmb8\\Documents\\Python Scripts\\CLAS_NEUROIMAGENES\\BraTS-PEDs-v1"\n'
    'RUTA_DATASET_LOCAL = r"C:\\...\\BraTS-PEDs-v1\\Training"\n'
    'RUTA_VALIDACION    = r"C:\\...\\BraTS-PEDs-v1\\Validation"'
)
parrafo(
    "Fueron reemplazadas por sus equivalentes en el sistema de archivos local:"
)
codigo(
    'ruta = "/Users/dev/Documents/dataset/BraTS-PEDs-v1/BraTS-PEDs-v1/Training"\n'
    'RUTA_DATASET_LOCAL = "/Users/dev/Documents/dataset/BraTS-PEDs-v1/BraTS-PEDs-v1/Training"\n'
    'RUTA_VALIDACION    = "/Users/dev/Documents/dataset/BraTS-PEDs-v1/BraTS-PEDs-v1/Validation"'
)

titulo("4.13.2 Compatibilidad con la API de serialización de Keras 3.x", nivel=2)
parrafo(
    "TensorFlow 2.21 introduce Keras 3.x como motor por defecto, lo cual "
    "modificó la convención de nomenclatura para la persistencia de pesos. "
    "Mientras que las versiones 2.10 a 2.15 aceptaban archivos con extensión "
    "genérica .h5, la nueva API exige que los archivos de pesos terminen "
    "explícitamente en .weights.h5, validación que se realiza durante la "
    "ejecución del método save_weights(). La invocación original generaba "
    "el siguiente error en tiempo de ejecución:"
)
codigo(
    'ValueError: The filename must end in `.weights.h5`.\n'
    'Received: filepath=pesos_efficientnet_brats.h5'
)
parrafo(
    "Se actualizaron en consecuencia las dos variables responsables del "
    "guardado, tanto en el bloque de entrenamiento base como en la fase de "
    "ajuste fino:"
)
codigo(
    '# Antes:\n'
    'nombre_pesos      = "pesos_efficientnet_brats.h5"\n'
    'nombre_pesos_fine = "pesos_brats_finetuned.h5"\n\n'
    '# Después:\n'
    'nombre_pesos      = "pesos_efficientnet_brats.weights.h5"\n'
    'nombre_pesos_fine = "pesos_brats_finetuned.weights.h5"'
)
parrafo(
    "Esta corrección preserva la lógica de serialización descrita en el "
    "diseño original (almacenamiento exclusivo de parámetros, evitando los "
    "problemas de exportación JSON asociados a tensores eager) y elimina la "
    "interrupción de la ejecución al cierre de los bloques 4 y 7."
)

titulo("4.13.3 Sustitución del backend de aceleración por hardware", nivel=2)
parrafo(
    "La estrategia original contemplaba aceleración mediante GPU NVIDIA "
    "GTX 1650 Ti vía CUDA y la habilitación dinámica de memoria con "
    "tf.config.experimental.set_memory_growth(). En el entorno objetivo, "
    "macOS sobre Apple Silicon ofrece aceleración nativa por Metal a través "
    "del plugin tensorflow-metal. Sin embargo, la combinación de TensorFlow "
    "2.21 con tensorflow-metal 1.2.0 presentó incompatibilidad de enlace "
    "dinámico (no se localiza la librería _pywrap_tensorflow_internal.so), "
    "razón por la cual se optó por desinstalar el plugin Metal y ejecutar "
    "el pipeline sobre CPU. Dado el tamaño moderado del subconjunto de "
    "entrenamiento (cien pacientes) y la eficiencia del chip M5, los tiempos "
    "de cómputo permanecen dentro de márgenes aceptables (aproximadamente "
    "quince minutos para la fase base y ocho minutos para el ajuste fino)."
)

titulo("4.13.4 Resumen de la portabilidad", nivel=2)
parrafo(
    "Las tres adaptaciones documentadas evidencian un escenario habitual en "
    "ingeniería de software científico: la portabilidad entre entornos no es "
    "trivial cuando intervienen actualizaciones mayores del stack tecnológico. "
    "El cuidado en la identificación y resolución de estos puntos de fricción "
    "constituye una competencia transversal exigible en cualquier proyecto "
    "de aprendizaje automático orientado a producción, incluido el sistema "
    "SICTL contemplado como proyecto integrador del curso."
)

doc.save(RUTA_DOC)
print("Sección 4.13 (Adaptaciones técnicas) agregada al documento.")
