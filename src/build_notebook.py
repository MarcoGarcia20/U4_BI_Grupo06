"""Genera el Jupyter Notebook narrativo paso a paso (CRISP-DM) para Grupo 6 UNP."""

from __future__ import annotations

from pathlib import Path
import nbformat as nbf

BASE_DIR = Path(__file__).resolve().parents[1]
NB_PATH = BASE_DIR / "notebooks" / "01_proyecto_churn_crisp_dm.ipynb"

nb = nbf.v4.new_notebook()
nb.metadata["kernelspec"] = {
    "display_name": "Python 3 (.venv)",
    "language": "python",
    "name": "python3",
}

cells = []


def md(text: str):
    cells.append(nbf.v4.new_markdown_cell(text.strip()))


def code(text: str):
    cells.append(nbf.v4.new_code_cell(text.strip()))


md("""
# Predicción de Abandono de Clientes (*Customer Churn*) bajo Metodología CRISP-DM

**Universidad Nacional de Piura — Escuela Profesional de Ingeniería Informática**  
**Asignatura:** Inteligencia de Negocios · **Unidad IV — Subcapítulo 4.5 (Enfoque A: Clasificación y Abandono/Churn)**  
**Equipo:** Grupo 6

### Objetivo del Estudio
Construir, comparar y evaluar rigurosamente modelos de clasificación supervisada sobre el dataset público **IBM Telco Customer Churn** (`7,043` clientes, `21` atributos) aplicando las seis fases de **CRISP-DM**, priorizando las métricas **ROC-AUC, Precisión y Recall** para respaldar decisiones gerenciales de retención.
""")

md("## 1. Fase 1 y 2 — Entendimiento del Negocio y Perfilado Inicial de los Datos")

code("""
import json
import sys
from pathlib import Path

BASE_DIR = Path.cwd().resolve()
if BASE_DIR.name == "notebooks":
    BASE_DIR = BASE_DIR.parent
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

import joblib
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import seaborn as sns
from sklearn.metrics import (
    average_precision_score,
    confusion_matrix,
    f1_score,
    precision_score,
    recall_score,
    roc_auc_score,
    roc_curve,
)

sns.set_theme(style="whitegrid", context="notebook")
df = pd.read_csv(BASE_DIR / "data" / "WA_Fn-UseC_-Telco-Customer-Churn.csv")

tc_num = pd.to_numeric(df["TotalCharges"].astype(str).str.strip(), errors="coerce")
print(f"Dimensiones del dataset: {df.shape[0]:,} filas x {df.shape[1]} columnas")
print(f"IDs de cliente duplicados: {df['customerID'].duplicated().sum()}")
print(f"Registros con TotalCharges en blanco: {tc_num.isna().sum()} (tenure asociado: {df.loc[tc_num.isna(), 'tenure'].unique().tolist()})")
print("\\nDistribución de la variable objetivo (Churn):")
display(pd.DataFrame({
    "Clientes": df["Churn"].value_counts(),
    "Porcentaje (%)": (df["Churn"].value_counts(normalize=True) * 100).round(2),
}))
df.head(3)
""")

md("""
### Análisis del Perfilado Inicial
* El conjunto contiene **7,043 clientes únicos** (0 duplicados) y **21 columnas** (1 identificador, 19 atributos predictores y 1 variable objetivo binaria `Churn`).
* Se detectó una anomalía estructural clásica: `TotalCharges` llega tipificada como texto (`object`) debido a **11 celdas con espacio en blanco**, correspondientes exactamente a clientes nuevos con `tenure = 0` (sin facturación acumulada previa). En lugar de descartar esos registros, el pipeline los preserva imputando `TotalCharges = 0.0` y registrando una variable indicadora `total_charges_missing`.
* Existe un **desbalanceo moderado de clases**: `26.54%` (`1,869`) corresponde a abandonos (`Yes`) frente a `73.46%` (`5,174`) retenidos (`No`). Por esta razón, la exactitud global (*Accuracy*) por sí sola es engañosa y resulta indispensable evaluar **ROC-AUC, Precisión y Recall**.
""")

md("## 2. Análisis Exploratorio de Datos (EDA)")

code("""
df_eda = df.copy()
df_eda["Churn_Bin"] = (df_eda["Churn"] == "Yes").astype(int)

fig, axes = plt.subplots(1, 3, figsize=(15, 4.5))

# Tasa de abandono por Contrato
c_rates = df_eda.groupby("Contract")["Churn_Bin"].mean().reindex(["Month-to-month", "One year", "Two year"]) * 100
bars = axes[0].bar(["Mes a mes", "1 año", "2 años"], c_rates.values, color=["#e53e3e", "#dd6b20", "#38a169"], width=0.55)
for b, v in zip(bars, c_rates.values):
    axes[0].text(b.get_x() + b.get_width() / 2, v + 1.0, f"{v:.1f}%", ha="center", fontweight="bold")
axes[0].set_ylim(0, 50)
axes[0].set_title("Churn por Tipo de Contrato")
axes[0].set_ylabel("Tasa de Churn (%)")

# Tasa de abandono por Servicio de Internet
i_rates = df_eda.groupby("InternetService")["Churn_Bin"].mean().reindex(["Fiber optic", "DSL", "No"]) * 100
bars = axes[1].bar(["Fibra óptica", "DSL", "Sin Internet"], i_rates.values, color=["#e53e3e", "#3182ce", "#38a169"], width=0.55)
for b, v in zip(bars, i_rates.values):
    axes[1].text(b.get_x() + b.get_width() / 2, v + 1.0, f"{v:.1f}%", ha="center", fontweight="bold")
axes[1].set_ylim(0, 50)
axes[1].set_title("Churn por Servicio de Internet")

# Distribución de cargos mensuales según Churn
sns.kdeplot(data=df_eda, x="MonthlyCharges", hue="Churn", fill=True, common_norm=False,
            palette={"No": "#2b6cb0", "Yes": "#e53e3e"}, alpha=0.45, ax=axes[2])
axes[2].set_title("Densidad de Cargo Mensual ($)")
axes[2].set_xlabel("MonthlyCharges ($)")

plt.tight_layout()
plt.show()
""")

md("""
### Interpretación del Análisis Exploratorio
* **Tipo de contrato es el factor discriminante más fuerte:** los clientes con contrato **mes a mes** presentan una tasa de abandono de **42.7%**, más de **15 veces superior** a los contratos de 2 años (**2.8%**).
* **Servicio de Internet y precio:** los clientes con **Fibra óptica** exhiben una deserción cercana al **41.9%** (frente a **19.0%** en DSL y **7.4%** sin internet), y el abandono se concentra en cargos mensuales superiores a `$70`.
* **Antigüedad y método de pago** (ver `outputs/figures/fig1_eda_distribucion_churn.png`): la deserción se dispara en los primeros 12 meses y en pagos por **cheque electrónico (45.3%)** frente a pagos automáticos (~`15%–17%`).
""")

md("## 3. Fase 3 y 4 — Preparación sin Fuga de Datos y Comparativa de Modelos")

code("""
df_comp = pd.read_csv(BASE_DIR / "outputs" / "tables" / "tabla2_comparativa_modelos_cv_test.csv")
cols_disp = [
    "Modelo", "CV_ROC_AUC_Media", "Train_ROC_AUC", "Val_ROC_AUC",
    "Test_ROC_AUC", "Test_PR_AUC", "Test_Precision", "Test_Recall", "Test_F1", "Test_Accuracy", "Test_Brier",
]
display(df_comp[cols_disp].round(4))
""")

md("""
### Análisis Comparativo de los 5 Modelos (Validación Cruzada 5-Fold y Prueba)
1. **Evidencia contra la Exactitud (*Accuracy*) en datos desbalanceados:** El *Baseline* de clase mayoritaria logra `73.46%` de *Accuracy* prediciendo siempre "No abandona", pero obtiene **`ROC-AUC = 0.5000`**, **`Precisión = 0.0000`** y **`Recall = 0.0000`** (inútil para el negocio).
2. **Ganador seleccionado sin sesgo en Validación Cruzada:** **Gradient Boosting** obtiene el mayor `CV ROC-AUC` (`0.8495 ± 0.0114`), la mejor discriminación en el conjunto de prueba intacto (**`Test ROC-AUC = 0.8462`**, IC 95%: `[0.8238, 0.8677]`, **`PR-AUC = 0.6641`**) y la mejor calibración probabilística (**`Brier Score = 0.1349`**).
3. **Control de sobreajuste:** La brecha *Train vs. Validation* de Gradient Boosting es controlada (`0.8805` vs. `0.8383`, menor que Random Forest con `0.8925` vs. `0.8385`), y su desempeño en Test (`0.8462`) confirma una sólida generalización.
""")

md("## 4. Fase 5 — Optimización de Umbral Comercial, Matrices de Confusión e Interpretabilidad")

code("""
df_th = pd.read_csv(BASE_DIR / "outputs" / "tables" / "tabla3_analisis_umbral_decision.csv")
df_imp = pd.read_csv(BASE_DIR / "outputs" / "tables" / "tabla5_importancia_variables.csv")
with open(BASE_DIR / "outputs" / "tables" / "resumen_metricas.json", encoding="utf-8") as f:
    resumen = json.load(f)

opt = resumen["modelo_ganador"]["test_umbral_optimo"]
cm = np.array(opt["confusion_matrix"])

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13, 4.8))

# Trade-off por umbral
ax1.plot(df_th["Umbral"], df_th["Test_Precision"], marker="o", label="Precisión (Test)", color="#ff7f0e")
ax1.plot(df_th["Umbral"], df_th["Test_Recall"], marker="s", label="Recall (Test)", color="#2ca02c")
ax1.plot(df_th["Umbral"], df_th["Test_F1"], marker="^", label="F1-Score (Test)", color="#9467bd")
ax1.axvline(opt["threshold"], color="#e53e3e", linestyle="--", label=f"Umbral óptimo Val = {opt['threshold']:.2f}")
ax1.set_title("Compromiso Precisión vs. Recall (Gradient Boosting)")
ax1.set_xlabel("Umbral de probabilidad")
ax1.set_ylabel("Métrica")
ax1.legend()

# Matriz de confusión del ganador con umbral óptimo
cm_pct = cm / cm.sum(axis=1, keepdims=True) * 100
annot = np.array([[f"{cm[i, j]:,}\\n({cm_pct[i, j]:.1f}%)" for j in range(2)] for i in range(2)])
sns.heatmap(cm, annot=annot, fmt="", cmap="Blues", cbar=False, ax=ax2,
            xticklabels=["Pred: Retenido", "Pred: Abandono"],
            yticklabels=["Real: Retenido", "Real: Abandono"])
ax2.set_title(f"Matriz de Confusión — Gradient Boosting (Umbral={opt['threshold']:.2f})")

plt.tight_layout()
plt.show()

print("Top 8 variables por importancia de permutación (caída en ROC-AUC sobre Test):")
display(df_imp.head(8).round(5))
""")

md("""
### Interpretación del Umbral de Decisión y Variables Predictoras
* Con el umbral por defecto (`0.50`), **Gradient Boosting** prioriza precisión (`68.06%`) pero deja escapar casi la mitad de las fugas (`Recall = 52.41%`). Al calibrar el umbral en el conjunto de **Validación** (`0.35`), en el conjunto de **Prueba** el **`Recall` sube a `71.93%`** (identificando **269 de 374 abandonos reales**), manteniendo una **`Precisión` de `57.48%`** y alcanzando el máximo **`F1-Score = 0.6390`** de todos los modelos evaluados.
* La importancia por permutación confirma que **Tipo de Contrato (`Contract`, ΔAUC = `0.0738`)** y **Antigüedad (`tenure`, ΔAUC = `0.0544`)** concentran el mayor peso predictivo, seguidos por `InternetService`, `MonthlyCharges`, `OnlineSecurity`, `TotalCharges` y `TechSupport`.
""")

md("## 5. Análisis de Errores por Segmento de Negocio (*Slice-Based Error Analysis*)")

code("""
df_sl = pd.read_csv(BASE_DIR / "outputs" / "tables" / "tabla4_analisis_errores_segmentos.csv")
display(df_sl.round(4))
""")

md("""
### Interpretación del Análisis por Segmentos
* El modelo concentra su mayor capacidad operativa en los segmentos críticos de riesgo: en clientes con antigüedad **0–12 meses** (tasa real de fuga `47.88%`) logra **`Recall = 83.26%`** y **`Precisión = 62.37%`**; en **contratos mes a mes** (`42.56%` de fuga) alcanza **`Recall = 81.16%`**; y en **Adultos Mayores** (`44.14%` de fuga) alcanza **`Recall = 85.71%`**.
* En segmentos de muy baja prevalencia (como contratos de 2 años con apenas `2.68%` de abandono), el umbral global `0.35` genera pocas alertas positivas (lo cual es coherente con su bajo riesgo real), manteniendo un `ROC-AUC = 0.7445` para ordenamiento relativo.
""")

md("## 6. Fase 6 — Verificación del Modelo Desplegado (Simulación de Casos en Vivo)")

code("""
modelo_prod = joblib.load(BASE_DIR / "models" / "modelo_churn_ganador.joblib")
umbral_prod = resumen["modelo_ganador"]["umbral_optimo_validacion"]

casos_demo = pd.DataFrame([
    {
        "Caso": "Alto Riesgo (Mes a mes, 3m, Fibra, Cheque elec.)",
        "gender": "Female", "SeniorCitizen": 1, "Partner": "No", "Dependents": "No",
        "tenure": 3, "PhoneService": "Yes", "MultipleLines": "Yes",
        "InternetService": "Fiber optic", "OnlineSecurity": "No", "OnlineBackup": "No",
        "DeviceProtection": "No", "TechSupport": "No", "StreamingTV": "Yes",
        "StreamingMovies": "Yes", "Contract": "Month-to-month", "PaperlessBilling": "Yes",
        "PaymentMethod": "Electronic check", "MonthlyCharges": 98.50, "TotalCharges": "295.50",
    },
    {
        "Caso": "Riesgo Moderado (Mes a mes, 18m, DSL)",
        "gender": "Male", "SeniorCitizen": 0, "Partner": "Yes", "Dependents": "No",
        "tenure": 18, "PhoneService": "Yes", "MultipleLines": "No",
        "InternetService": "DSL", "OnlineSecurity": "No", "OnlineBackup": "Yes",
        "DeviceProtection": "No", "TechSupport": "No", "StreamingTV": "Yes",
        "StreamingMovies": "No", "Contract": "Month-to-month", "PaperlessBilling": "Yes",
        "PaymentMethod": "Mailed check", "MonthlyCharges": 62.00, "TotalCharges": "1116.00",
    },
    {
        "Caso": "Bajo Riesgo (Contrato 2 años, 58m, Pago auto.)",
        "gender": "Female", "SeniorCitizen": 0, "Partner": "Yes", "Dependents": "Yes",
        "tenure": 58, "PhoneService": "Yes", "MultipleLines": "Yes",
        "InternetService": "DSL", "OnlineSecurity": "Yes", "OnlineBackup": "Yes",
        "DeviceProtection": "Yes", "TechSupport": "Yes", "StreamingTV": "No",
        "StreamingMovies": "No", "Contract": "Two year", "PaperlessBilling": "No",
        "PaymentMethod": "Credit card (automatic)", "MonthlyCharges": 68.40, "TotalCharges": "3967.20",
    },
])

X_demo = casos_demo.drop(columns=["Caso"])
probs_demo = modelo_prod.predict_proba(X_demo)[:, 1]
salida_demo = pd.DataFrame({
    "Perfil Evaluado": casos_demo["Caso"],
    "Probabilidad Churn": [f"{p:.1%}" for p in probs_demo],
    f"Alerta (umbral {umbral_prod:.2f})": ["SÍ — Intervenir" if p >= umbral_prod else "NO — Retenido" for p in probs_demo],
})
display(salida_demo)
""")

md("""
### Validación de Despliegue
El pipeline serializado (`models/modelo_churn_ganador.joblib`, `173.45 KB`) integra tanto la ingeniería de características como el preprocesamiento y el clasificador final, permitiendo inferencias consistentes en milisegundos desde la aplicación web interactiva (`app/demo_churn_streamlit.py`) durante la demostración en clase.
""")

md("""
## Resumen Final

### Q&A
* **¿Es viable predecir el abandono de clientes (*churn*) con datos históricos de telecomunicaciones bajo CRISP-DM?** Sí. Aplicando un flujo reproducible con partición estratificada estricta (`60/20/20`) y validación cruzada 5-fold, los cuatro algoritmos supervisados superan ampliamente al *baseline* ingenuo (`ROC-AUC = 0.5000`), logrando **Gradient Boosting** la mejor capacidad discriminativa (`ROC-AUC = 0.8462` en prueba) y la mejor calibración (`Brier = 0.1349`).
* **¿Por qué es necesario ajustar el umbral de clasificación y evaluar ROC-AUC, Precisión y Recall en lugar de solo Accuracy?** Ante un `26.54%` de abandonos, un clasificador trivial logra `73.46%` de *Accuracy* sin detectar ninguna fuga (`Recall = 0%`). Ajustar el umbral de Gradient Boosting a `0.35` (optimizado en Validación) eleva el `Recall` en prueba de `52.41%` a `71.93%` (`269` de `374` fugas capturadas) con `57.48%` de Precisión y el mejor `F1-Score` (`0.6390`).

### Data Analysis Key Findings
* El dataset **IBM Telco Customer Churn** comprende `7,043` clientes únicos (`21` variables) con una tasa global de abandono de `26.54%` (`1,869` casos) y `11` valores en blanco en `TotalCharges` correspondientes a clientes recién ingresados (`tenure = 0`), preservados mediante imputación contextual (`0.0`) e indicador binario.
* Las mayores tasas históricas de abandono se concentran en contratos **mes a mes (`42.7%`)**, pagos por **cheque electrónico (`45.3%`)**, servicio de **fibra óptica (`41.9%`)** y clientes con antigüedad entre **0 y 12 meses (`47.9%` en prueba)**.
* **Gradient Boosting** lideró la validación cruzada (`CV ROC-AUC = 0.8495 ± 0.0114`) y la evaluación en prueba (`Test ROC-AUC = 0.8462`, IC 95% `[0.8238, 0.8677]`, `PR-AUC = 0.6641`, tiempo de inferencia `22.71 ms` para `1,409` clientes), superando en calibración (`Brier = 0.1349`) a Random Forest (`0.1632`), Árbol de Decisión (`0.1679`) y Regresión Logística (`0.1685`).
* Mediante importancia por permutación en prueba, `Contract` (`ΔAUC = 0.0738`) y `tenure` (`ΔAUC = 0.0544`) resultaron los dos determinantes dominantes del riesgo de fuga, seguidos por `InternetService`, `MonthlyCharges` y `OnlineSecurity`.

### Insights or Next Steps
* **Acciones gerenciales de retención:** Priorizar campañas proactivas sobre clientes mes a mes en sus primeros 12 meses con fibra óptica y cheque electrónico, ofreciendo migración a contrato anual, soporte técnico/seguridad bonificados y débito automático.
* **Evolución técnica del sistema:** Incorporar costos monetarios diferenciados (valor de vida del cliente frente al costo del incentivo de retención) para seleccionar el umbral óptimo por retorno de inversión, y monitorear mensualmente la deriva de datos (*data drift*) y calibración en producción.
""")

nb["cells"] = cells
NB_PATH.parent.mkdir(parents=True, exist_ok=True)
with open(NB_PATH, "w", encoding="utf-8") as f:
    nbf.write(nb, f)

print(f"Notebook generado en: {NB_PATH} ({len(cells)} celdas)")
