# Proyecto Predictivo de Abandono de Clientes (Churn) — Grupo 6 (UNP)

**Universidad Nacional de Piura** — Facultad de Ingeniería Industrial — Escuela Profesional de Ingeniería Informática  
**Asignatura:** Inteligencia de Negocios (Unidad IV) · **Docente:** Ing. Henry Mitchell Taype Cruzado  
**Subcapítulo:** 4.5. Uso de técnicas de minería de datos para construir soluciones predictivas *(Enfoque A: Clasificación y Abandono/Churn)*  
**Metodología:** CRISP-DM · **Dataset:** IBM Telco Customer Churn (`7,043` clientes, `21` columnas, `26.54%` churn)

## Integrantes — Grupo 6
- García Pinday, Marco Josué
- Lertua Coico, Joel Sebastián
- Macalupú Chávez, Jeancarlos Daniel
- Navarrete Orosco, Marvin Isaac
- Periche Chapilliquén, José Rodrigo
- Pulache Pulache, Jaime Jonathan

## Resultados Principales (Modelo Ganador: Gradient Boosting, $\tau = 0.35$)
- **ROC-AUC (Prueba):** `0.8462` (IC 95% bootstrap: `[0.8238, 0.8677]`) · **CV 5-Fold:** `0.8495 ± 0.0114`
- **PR-AUC (Average Precision):** `0.6641` · **Brier Score (Calibración):** `0.1349`
- **Recall (Sensibilidad):** `71.93%` (`269/374` abandonos detectados) · **Precisión:** `57.48%` · **F1-Score:** `0.6390`

## Estructura del Proyecto

```text
U4_BI_Grupo06/
├── app/
│   └── demo_churn_streamlit.py           # Aplicación web interactiva (Demo en vivo)
├── data/
│   └── WA_Fn-UseC_-Telco-Customer-Churn.csv
├── models/
│   ├── modelo_churn_ganador.joblib       # Pipeline ganador listo para despliegue
│   └── metadata_modelo.json              # Métricas y umbral óptimo validado
├── notebooks/
│   └── 01_proyecto_churn_crisp_dm.ipynb  # Notebook ejecutado paso a paso (20 celdas)
├── outputs/
│   ├── figures/                          # Figuras científicas 300 DPI + captura demo
│   └── tables/                           # Tablas CSV y resumen JSON con métricas exactas
├── src/
│   ├── features.py                       # Ingeniería de atributos y preprocesamiento sin fuga
│   ├── run_crisp_dm.py                   # Pipeline completo CRISP-DM (entrenamiento, CV, IC 95%)
│   ├── build_notebook.py                 # Generador reproducible del Notebook
│   ├── build_article_docx.py             # Generador del Artículo IMRyD (12 páginas)
│   ├── build_presentation_pptx.py        # Generador de Presentación Ejecutiva (20 slides 6x6)
│   └── build_guion_docx.py               # Generador del Guion y Banco de Preguntas
├── .gitignore
└── requirements.txt
```

## Instalación y Ejecución (para compañeros que clonen el repo)

1. **Clonar el repositorio y entrar a la carpeta:**
   ```powershell
   git clone <URL_DEL_REPOSITORIO>
   cd U4_BI_Grupo06
   ```
2. **Crear y activar el entorno virtual e instalar dependencias:**
   ```powershell
   python -m venv .venv
   .\.venv\Scripts\pip.exe install -r requirements.txt
   ```
3. **Lanzar la demostración interactiva en vivo (Streamlit):**
   ```powershell
   .\.venv\Scripts\streamlit.exe run app\demo_churn_streamlit.py
   ```
4. **Re-ejecutar el pipeline CRISP-DM completo (opcional):**
   ```powershell
   .\.venv\Scripts\python.exe src\run_crisp_dm.py
   ```
5. **Abrir el Notebook en VS Code:**
   Abre `notebooks\01_proyecto_churn_crisp_dm.ipynb` y selecciona el intérprete `.venv\Scripts\python.exe`.
