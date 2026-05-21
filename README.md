# Análisis de Imágenes de Resonancia Magnética para Detección de Tumores Cerebrales Pediátricos

> **Mi investigación aplicada en inteligencia artificial médica.** Construí un pipeline reproducible de deep learning que combina transfer learning, MLOps, explicabilidad clínica y despliegue interactivo para clasificar tumores cerebrales sobre el dataset BraTS-PEDs.

[![Python](https://img.shields.io/badge/Python-3.10-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![TensorFlow](https://img.shields.io/badge/TensorFlow-2.21-FF6F00?logo=tensorflow&logoColor=white)](https://www.tensorflow.org/)
[![Keras](https://img.shields.io/badge/Keras-3.x-D00000?logo=keras&logoColor=white)](https://keras.io/)
[![MLflow](https://img.shields.io/badge/MLflow-tracking-0194E2?logo=mlflow&logoColor=white)](https://mlflow.org/)
[![Gradio](https://img.shields.io/badge/Gradio-deployment-FF7C00)](https://www.gradio.app/)
[![UAO](https://img.shields.io/badge/UAO-Bases%20de%20Datos%20II-A81223)](https://www.uao.edu.co/)

---

## 📌 Alcance del proyecto

En este repositorio documento mi investigación práctica sobre el potencial de los **modelos de deep learning aplicados a imágenes médicas**. Demuestro cómo un stack abierto — **TensorFlow + Keras + EfficientNet + MLflow + Gradio + Grad-CAM** — me habilita un flujo completo de IA biomédica que va desde la ingesta de volúmenes NIfTI crudos hasta una interfaz web interactiva, pasando por seguimiento experimental, técnicas de explicabilidad y validación clínica.

Abordo un problema real de alto impacto: la **clasificación binaria de tumores cerebrales pediátricos** sobre el dataset público **BraTS-PEDs** (Brain Tumor Segmentation – Pediatrics), uno de los benchmarks más exigentes en imagen médica por su escasez de muestras, su variabilidad anatómica y la sutileza de las lesiones objetivo.

### ¿Qué capacidades demuestro?

| Capacidad técnica | Aplicación clínica real |
|---|---|
| **Transfer Learning con EfficientNet-B0** | Adaptación rápida de modelos preentrenados a dominios médicos con datos limitados |
| **Preprocesamiento NIfTI volumétrico** | Pipelines reproducibles para resonancia magnética, TAC y otras modalidades 3D |
| **MLflow para tracking experimental** | Trazabilidad regulatoria, comparación entre experimentos, reproducibilidad clínica |
| **Grad-CAM con filtrado anatómico** | Explicabilidad para apoyo diagnóstico — el clínico ve dónde mira el modelo |
| **Balanceo de clases + ajuste de umbral** | Manejo realista de datasets médicos con prevalencia desbalanceada |
| **Despliegue con Gradio** | Demos interactivas para validación con personal médico no técnico |

### Mi aporte de investigación

El cuaderno que entrega el docente lo uso como **línea base**. Sobre ese cuaderno diseño y valido un **bloque de mejora propia** que ataca un patólogo clásico de los modelos sobre datasets desbalanceados — la degeneración a clasificador trivial — combinando dos técnicas estándar de la industria: **ponderación de clases** con `compute_class_weight` y **optimización del umbral de decisión** sobre la curva Precisión-Recall maximizando F1-score. Valido la mejora re-ejecutando las pruebas previas y comparando contra el modelo base; demuestro así que recupero la capacidad de detectar la clase minoritaria sin sacrificar especificidad.

---

## 🧠 Arquitectura del pipeline

```
                  ┌──────────────────────────────────┐
   BraTS-PEDs ─►  │  Ingesta NIfTI + preprocesamiento │
   (.nii.gz)      │  (slice extraction, normalización)│
                  └──────────────┬───────────────────┘
                                 │ tensores 2D
                                 ▼
                  ┌──────────────────────────────────┐
                  │  EfficientNet-B0 (ImageNet)      │
                  │  + capa densa de clasificación   │
                  │  Transfer Learning + Fine-tuning │
                  └──────────────┬───────────────────┘
                                 │
                ┌────────────────┼────────────────┐
                ▼                ▼                ▼
        ┌──────────────┐  ┌──────────────┐  ┌──────────────┐
        │   MLflow     │  │   Grad-CAM   │  │  Mejora      │
        │   tracking   │  │ explicación  │  │  propia      │
        │ (params,     │  │ heatmaps     │  │ (class_weight│
        │  metrics,    │  │ anatómicos   │  │  + threshold │
        │  artifacts)  │  │              │  │  tuning)     │
        └──────────────┘  └──────────────┘  └──────────────┘
                                 │
                                 ▼
                  ┌──────────────────────────────────┐
                  │  Gradio Web UI                   │
                  │  (subida de NIfTI + predicción   │
                  │   + visualización Grad-CAM)      │
                  └──────────────────────────────────┘
```

---

## 📂 Estructura del repositorio

```
.
├── README.md                                              ← este archivo
│
├── ML_NEUROIMAGE_Ver_2.0-25 marzo 2026-UAO.ipynb         ← notebook principal de investigación
├── sistema_lepidopteros.docx                              ← documento del proyecto integrador (SICTL)
│
├── generar_documento.py                                   ← genera el informe Word base
├── regenerar_documento_final.py                           ← regenera con branding UAO definitivo
├── aplicar_estilo_uao.py                                  ← aplica paleta institucional
├── corregir_nombre.py                                     ← utilitario de portada
├── agregar_profesor.py                                    ← agrega docente a la portada
├── agregar_figuras_extra.py                               ← inserta figuras adicionales
├── agregar_seccion_adaptaciones.py                        ← sección de adaptaciones macOS
├── agregar_mejora_propuesta.py                            ← documenta el bloque de mejora propia
├── agregar_validacion_postmejora.py                       ← documenta la re-validación
└── insertar_imagen.py                                     ← utilitario para inserciones
```

> El dataset BraTS-PEDs (varios GB), los pesos generados (`.weights.h5`), los artefactos de MLflow y mi informe Word entregable los dejo fuera del repo. El dataset hay que descargarlo desde el enlace oficial; los pesos y artefactos los regenero ejecutando el notebook.

---

## 🚀 Cómo ejecutar

### 1. Crear entorno (recomendado conda)

```bash
conda create -n brats python=3.10 -y
conda activate brats
pip install tensorflow nibabel mlflow gradio jupyterlab \
            scikit-learn matplotlib opencv-python python-docx
```

### 2. Descargar el dataset

Solicitar acceso al dataset oficial **BraTS-PEDs** y colocar las carpetas `Training/` y `Validation/` en la raíz del proyecto (quedan ignoradas por `.gitignore`).

### 3. Ejecutar el notebook

```bash
jupyter lab ML_NEUROIMAGE_Ver_2.0-25\ marzo\ 2026-UAO.ipynb
```

Ejecutar las celdas con `Shift+Enter` siguiendo el flujo: ingesta → entrenamiento base → MLflow logging → Grad-CAM → **Bloque 14/15 (mejora propia)** → validación comparativa → exportación → Gradio.

### 4. Regenerar el informe Word

```bash
export STUDENT_CODE="XXXXXXX"        # opcional: código del autor para la portada
python regenerar_documento_final.py
```

---

## 🔬 Mi mejora propia — balanceo de clases + ajuste óptimo de umbral

Cuando ejecuté el modelo base observé un comportamiento característico en datasets desbalanceados: **alta accuracy global pero recall cercano a cero en la clase Tumor**. En la práctica clínica eso es un sistema inútil porque clasifica como "Sano" prácticamente todos los casos. Para resolverlo diseñé un bloque de mejora que ataca el problema desde dos frentes complementarios:

1. **Pondero las clases en el entrenamiento** usando `sklearn.utils.class_weight.compute_class_weight('balanced', ...)`, lo que incrementa la penalización del modelo cuando falla en la clase minoritaria.
2. **Optimizo el umbral de decisión post-entrenamiento** sobre la curva Precisión-Recall, eligiendo el punto que maximiza el F1-score (en lugar del umbral por defecto 0.50, que es subóptimo cuando hay desbalance).

Esta combinación es **práctica estándar en la industria de IA médica** y me permite recuperar la capacidad de detectar la clase de interés clínico sin requerir cambios arquitectónicos.

---

## 🦋 Conexión con mi proyecto integrador SICTL

Aunque el caso de uso clínico parezca lejano, los principios técnicos que demuestro aquí los traslado directamente a mi proyecto integrador **SICTL** (Sistema de Identificación y Clasificación Taxonómica de Lepidópteros):

| Lo que hago aquí | Lo que haré en SICTL |
|---|---|
| Clasificación binaria (Tumor / Sano) | Clasificación multi-clase de especies de mariposas |
| EfficientNet-B0 sobre slices NIfTI | EfficientNet-B0 / MobileNetV2 sobre fotos RGB |
| MLflow para experimentos | MLflow para versionar mis modelos taxonómicos |
| Grad-CAM mostrando regiones tumorales | Grad-CAM resaltando patrones alares discriminantes |
| Persistencia de metadatos por paciente | Colección `avistamientos` en MongoDB Atlas |
| Gradio para demos médicas | Frontend web del catálogo de especies |

---

## 📚 Referencias

- Tan, M., & Le, Q. (2019). *EfficientNet: Rethinking Model Scaling for Convolutional Neural Networks*. ICML.
- Selvaraju, R. R., Cogswell, M., Das, A., Vedantam, R., Parikh, D., & Batra, D. (2017). *Grad-CAM: Visual Explanations from Deep Networks via Gradient-based Localization*. ICCV.
- Bakas, S. et al. (2017). *Advancing The Cancer Genome Atlas glioma MRI collections with expert segmentation labels and radiomic features*. Scientific Data, Nature.
- Chollet, F. (2017). *Deep Learning with Python*. Manning.
- Pedregosa, F. et al. (2011). *Scikit-learn: Machine Learning in Python*. Journal of Machine Learning Research.
- Zaharia, M. et al. (2018). *Accelerating the Machine Learning Lifecycle with MLflow*. IEEE Data Engineering Bulletin.
- Abid, A. et al. (2019). *Gradio: Hassle-Free Sharing and Testing of ML Models in the Wild*. ICML Workshop on Human in the Loop Learning.

---

## 👤 Autor

**Joan Mateo Cardona**
Ingeniería Informática · Universidad Autónoma de Occidente · Cali, Colombia
Curso: **Bases de Datos II** · Docente: Julián René Muñoz · 15 de abril de 2026

> Este repositorio hace parte de mi portafolio académico — lo concibo como mi investigación sobre el potencial de los modelos de deep learning aplicados a imagen médica y sus implicaciones para sistemas de información biológica.
