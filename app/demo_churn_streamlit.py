"""
Demostración Práctica en Vivo (5 minutos) — Grupo 6 UNP
Inteligencia de Negocios — Subcapítulo 4.5 [Enfoque A]: Clasificación y Abandono/Churn.

Ejecución:
  .venv\\Scripts\\streamlit.exe run app\\demo_churn_streamlit.py
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parents[1]
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

import joblib
import pandas as pd
import streamlit as st

MODEL_PATH = BASE_DIR / "models" / "modelo_churn_ganador.joblib"
META_PATH = BASE_DIR / "models" / "metadata_modelo.json"
FIG_DIR = BASE_DIR / "outputs" / "figures"
TAB_DIR = BASE_DIR / "outputs" / "tables"
DATA_PATH = BASE_DIR / "data" / "WA_Fn-UseC_-Telco-Customer-Churn.csv"

st.set_page_config(
    page_title="Predictor de Abandono (Churn) — Grupo 6 UNP",
    page_icon="📊",
    layout="wide",
)


@st.cache_resource
def load_model():
    return joblib.load(MODEL_PATH)


@st.cache_data
def load_metadata():
    with open(META_PATH, "r", encoding="utf-8") as f:
        return json.load(f)


@st.cache_data
def load_table(filename: str) -> pd.DataFrame:
    return pd.read_csv(TAB_DIR / filename)


if not MODEL_PATH.exists() or not META_PATH.exists():
    st.error("No se encontró el modelo entrenado. Ejecuta primero: `.venv\\Scripts\\python.exe src\\run_crisp_dm.py`")
    st.stop()

model = load_model()
meta = load_metadata()
win = meta["modelo_ganador"]
opt = win["test_umbral_optimo"]
default_threshold = float(win["umbral_optimo_validacion"])

# Encabezado ejecutivo
st.title("📊 Sistema Predictivo de Abandono de Clientes (Churn)")
st.caption(
    "Universidad Nacional de Piura · Escuela Profesional de Ingeniería Informática · "
    "Inteligencia de Negocios — Grupo 6 (Subcapítulo 4.5 Enfoque A · Metodología CRISP-DM)"
)

c1, c2, c3, c4, c5 = st.columns(5)
c1.metric("Modelo Ganador", win["nombre"])
c2.metric("ROC-AUC (Prueba)", f"{opt['roc_auc']:.4f}")
c3.metric("Precisión (Prueba)", f"{opt['precision']:.2%}")
c4.metric("Recall / Sensibilidad", f"{opt['recall']:.2%}")
c5.metric("Umbral Óptimo (Val.)", f"{default_threshold:.2f}")

st.divider()

tab1, tab2, tab3 = st.tabs([
    "🎯 Simulador en Vivo (Cliente)",
    "📈 Resultados y Gráficos CRISP-DM",
    "📂 Predicción por Lote (Batch)",
])

# ---------------------------------------------------------------------------
# TAB 1: SIMULADOR INTERACTIVO DE UN CLIENTE
# ---------------------------------------------------------------------------
with tab1:
    st.subheader("Evaluación de Riesgo de Fuga en Tiempo Real")

    # Perfiles preconfigurados para agilizar la demostración en clase
    presets = {
        "Personalizado": None,
        "🔴 Perfil Alto Riesgo (Mes a mes, fibra, cheque electrónico, nuevo)": {
            "gender": "Female", "SeniorCitizen": 1, "Partner": "No", "Dependents": "No",
            "tenure": 3, "PhoneService": "Yes", "MultipleLines": "Yes",
            "InternetService": "Fiber optic", "OnlineSecurity": "No", "OnlineBackup": "No",
            "DeviceProtection": "No", "TechSupport": "No", "StreamingTV": "Yes",
            "StreamingMovies": "Yes", "Contract": "Month-to-month", "PaperlessBilling": "Yes",
            "PaymentMethod": "Electronic check", "MonthlyCharges": 98.50,
        },
        "🟡 Perfil Riesgo Moderado (Mes a mes, DSL, 18 meses)": {
            "gender": "Male", "SeniorCitizen": 0, "Partner": "Yes", "Dependents": "No",
            "tenure": 18, "PhoneService": "Yes", "MultipleLines": "No",
            "InternetService": "DSL", "OnlineSecurity": "No", "OnlineBackup": "Yes",
            "DeviceProtection": "No", "TechSupport": "No", "StreamingTV": "Yes",
            "StreamingMovies": "No", "Contract": "Month-to-month", "PaperlessBilling": "Yes",
            "PaymentMethod": "Mailed check", "MonthlyCharges": 62.00,
        },
        "🟢 Perfil Bajo Riesgo (Contrato 2 años, antigüedad alta, pago automático)": {
            "gender": "Female", "SeniorCitizen": 0, "Partner": "Yes", "Dependents": "Yes",
            "tenure": 58, "PhoneService": "Yes", "MultipleLines": "Yes",
            "InternetService": "DSL", "OnlineSecurity": "Yes", "OnlineBackup": "Yes",
            "DeviceProtection": "Yes", "TechSupport": "Yes", "StreamingTV": "No",
            "StreamingMovies": "No", "Contract": "Two year", "PaperlessBilling": "No",
            "PaymentMethod": "Credit card (automatic)", "MonthlyCharges": 68.40,
        },
    }

    preset_choice = st.selectbox("Cargar perfil de ejemplo para demo rápida:", list(presets.keys()))
    p = presets[preset_choice] or presets["🔴 Perfil Alto Riesgo (Mes a mes, fibra, cheque electrónico, nuevo)"]

    col_form, col_res = st.columns([1.3, 1.0], gap="large")

    with col_form:
        f1, f2, f3 = st.columns(3)
        with f1:
            contract = st.selectbox(
                "Tipo de Contrato",
                ["Month-to-month", "One year", "Two year"],
                index=["Month-to-month", "One year", "Two year"].index(p["Contract"]),
            )
            tenure = st.slider("Antigüedad (meses)", 0, 72, int(p["tenure"]))
            monthly_charges = st.number_input("Cargo Mensual ($)", 18.0, 125.0, float(p["MonthlyCharges"]), step=1.0)
            total_charges = round(tenure * monthly_charges, 2)
            st.caption(f"Cargo acumulado estimado (`TotalCharges`): **${total_charges:,.2f}**")

        with f2:
            internet = st.selectbox(
                "Servicio de Internet",
                ["Fiber optic", "DSL", "No"],
                index=["Fiber optic", "DSL", "No"].index(p["InternetService"]),
            )
            payment = st.selectbox(
                "Método de Pago",
                [
                    "Electronic check",
                    "Mailed check",
                    "Bank transfer (automatic)",
                    "Credit card (automatic)",
                ],
                index=[
                    "Electronic check",
                    "Mailed check",
                    "Bank transfer (automatic)",
                    "Credit card (automatic)",
                ].index(p["PaymentMethod"]),
            )
            paperless = st.selectbox("Factura Electrónica", ["Yes", "No"], index=["Yes", "No"].index(p["PaperlessBilling"]))
            senior = st.selectbox("Adulto Mayor", [0, 1], index=int(p["SeniorCitizen"]), format_func=lambda x: "Sí" if x == 1 else "No")

        with f3:
            sec_opts = ["No internet service"] if internet == "No" else ["No", "Yes"]
            def safe_idx(val, opts):
                return opts.index(val) if val in opts else 0

            online_sec = st.selectbox("Seguridad en Línea", sec_opts, index=safe_idx(p["OnlineSecurity"], sec_opts))
            tech_sup = st.selectbox("Soporte Técnico", sec_opts, index=safe_idx(p["TechSupport"], sec_opts))
            online_bkp = st.selectbox("Respaldo en Línea", sec_opts, index=safe_idx(p["OnlineBackup"], sec_opts))
            dev_prot = st.selectbox("Protección de Equipo", sec_opts, index=safe_idx(p["DeviceProtection"], sec_opts))
            stream_tv = st.selectbox("Streaming TV", sec_opts, index=safe_idx(p["StreamingTV"], sec_opts))
            stream_mov = st.selectbox("Streaming Películas", sec_opts, index=safe_idx(p["StreamingMovies"], sec_opts))

        with st.expander("Atributos demográficos y telefonía (opcionales)"):
            d1, d2, d3, d4 = st.columns(4)
            gender = d1.selectbox("Género", ["Female", "Male"], index=["Female", "Male"].index(p["gender"]))
            partner = d2.selectbox("Pareja", ["No", "Yes"], index=["No", "Yes"].index(p["Partner"]))
            dependents = d3.selectbox("Dependientes", ["No", "Yes"], index=["No", "Yes"].index(p["Dependents"]))
            phone = d4.selectbox("Teléfono", ["Yes", "No"], index=["Yes", "No"].index(p["PhoneService"]))
            mult_opts = ["No phone service"] if phone == "No" else ["No", "Yes"]
            multiple_lines = st.selectbox("Múltiples Líneas", mult_opts, index=safe_idx(p["MultipleLines"], mult_opts))

        threshold = st.slider(
            "Umbral de decisión gerencial (ajustable en vivo)",
            min_value=0.20, max_value=0.80, value=default_threshold, step=0.05,
            help="Un umbral más bajo aumenta el Recall (detecta más clientes en fuga) a costa de menor Precisión.",
        )

    # Construcción del registro y predicción
    input_df = pd.DataFrame([{
        "gender": gender,
        "SeniorCitizen": int(senior),
        "Partner": partner,
        "Dependents": dependents,
        "tenure": int(tenure),
        "PhoneService": phone,
        "MultipleLines": multiple_lines,
        "InternetService": internet,
        "OnlineSecurity": online_sec,
        "OnlineBackup": online_bkp,
        "DeviceProtection": dev_prot,
        "TechSupport": tech_sup,
        "StreamingTV": stream_tv,
        "StreamingMovies": stream_mov,
        "Contract": contract,
        "PaperlessBilling": paperless,
        "PaymentMethod": payment,
        "MonthlyCharges": float(monthly_charges),
        "TotalCharges": str(total_charges),
    }])

    prob = float(model.predict_proba(input_df)[0, 1])
    pred_churn = prob >= threshold

    with col_res:
        st.markdown("### Resultado de la Predicción")
        if prob >= max(threshold, 0.60):
            st.error(f"🚨 **RIESGO ALTO DE ABANDONO — {prob:.1%}**")
            nivel = "ALTO"
        elif pred_churn:
            st.warning(f"⚠️ **RIESGO MODERADO / ALERTA — {prob:.1%}**")
            nivel = "MODERADO"
        else:
            st.success(f"✅ **RIESGO BAJO (CLIENTE RETENIDO) — {prob:.1%}**")
            nivel = "BAJO"

        st.progress(min(max(prob, 0.0), 1.0))
        st.write(f"- **Decisión con umbral `{threshold:.2f}`:** `{'ABANDONO (Churn = Sí)' if pred_churn else 'RETENIDO (Churn = No)'}`")
        st.write(f"- **Valor anualizado en riesgo:** `${monthly_charges * 12:,.2f} / año`")

        # Diagnóstico explicativo de factores presentes
        st.markdown("#### Factores de Riesgo Detectados")
        risks = []
        if contract == "Month-to-month":
            risks.append("Contrato **mes a mes** (sin compromiso de permanencia).")
        if tenure <= 12:
            risks.append(f"Antigüedad baja (**{tenure} meses**): etapa de mayor deserción.")
        if internet == "Fiber optic":
            risks.append("Servicio **Fibra Óptica** con mayor sensibilidad a precio/soporte.")
        if payment == "Electronic check":
            risks.append("Pago mediante **cheque electrónico** (asociado a mayor fuga).")
        if internet != "No" and tech_sup == "No" and online_sec == "No":
            risks.append("Sin **Soporte Técnico** ni **Seguridad en Línea** contratados.")
        if monthly_charges >= 80:
            risks.append(f"Cargo mensual elevado (**${monthly_charges:.2f}**).")

        if risks:
            for r in risks:
                st.markdown(f"- {r}")
        else:
            st.markdown("- No se detectan señales críticas de abandono en el perfil.")

        st.markdown("#### Acción Comercial Recomendada")
        if nivel == "ALTO":
            st.info(
                "Contactar proactivamente desde Retención: ofrecer migración a contrato de **1 año** con "
                "descuento temporal (10%–15%), incluir **Soporte Técnico** sin costo por 3 meses y promover "
                "afiliación a **débito automático**."
            )
        elif nivel == "MODERADO":
            st.info(
                "Enviar campaña preventiva de fidelización (paquete de Seguridad/Soporte bonificado o "
                "beneficio por pago automático) antes de la próxima facturación."
            )
        else:
            st.info(
                "Mantener estrategia de relación estándar y evaluar venta cruzada (*cross-selling*) de "
                "servicios adicionales de valor."
            )

# ---------------------------------------------------------------------------
# TAB 2: RESULTADOS Y GRÁFICOS CRISP-DM
# ---------------------------------------------------------------------------
with tab2:
    st.subheader("Tabla Comparativa de Modelos (Validación Cruzada 5-Fold y Conjunto de Prueba)")
    df_comp = load_table("tabla2_comparativa_modelos_cv_test.csv")
    cols_show = [
        "Modelo", "CV_ROC_AUC_Media", "Test_ROC_AUC", "Test_PR_AUC",
        "Test_Precision", "Test_Recall", "Test_F1", "Test_Accuracy", "Tiempo_Entrenamiento_ms",
    ]
    st.dataframe(df_comp[cols_show].style.format({
        "CV_ROC_AUC_Media": "{:.4f}",
        "Test_ROC_AUC": "{:.4f}",
        "Test_PR_AUC": "{:.4f}",
        "Test_Precision": "{:.4f}",
        "Test_Recall": "{:.4f}",
        "Test_F1": "{:.4f}",
        "Test_Accuracy": "{:.4f}",
        "Tiempo_Entrenamiento_ms": "{:.1f} ms",
    }), use_container_width=True)

    st.subheader("Visualizaciones de Alta Resolución (300 DPI)")
    fig_list = [
        ("fig1_eda_distribucion_churn.png", "Figura 1. Análisis Exploratorio de Datos (EDA)"),
        ("fig2_curvas_roc_pr_comparativas.png", "Figura 2. Curvas ROC y Precisión-Recall Comparativas"),
        ("fig3_matrices_confusion.png", "Figura 3. Matrices de Confusión en Conjunto de Prueba"),
        ("fig4_comparativa_metricas_ic95.png", "Figura 4. Métricas con IC 95% y Diagnóstico de Sobreajuste"),
        ("fig5_importancia_variables_umbral.png", "Figura 5. Importancia de Variables y Optimización de Umbral"),
        ("fig6_calibracion_y_segmentos.png", "Figura 6. Calibración Probabilística y Análisis por Segmentos"),
    ]
    for fname, caption in fig_list:
        fpath = FIG_DIR / fname
        if fpath.exists():
            st.image(str(fpath), caption=caption, use_container_width=True)

# ---------------------------------------------------------------------------
# TAB 3: PREDICCIÓN POR LOTE (BATCH)
# ---------------------------------------------------------------------------
with tab3:
    st.subheader("Evaluación Masiva de Cartera de Clientes")
    st.write("Califica una muestra de clientes reales del dataset o sube un CSV con el mismo esquema para priorizar acciones de retención.")

    n_sample = st.slider("Tamaño de muestra aleatoria de clientes reales:", 10, 200, 25, step=5)
    if st.button("Evaluar muestra real ahora", type="primary"):
        df_all = pd.read_csv(DATA_PATH)
        sample = df_all.sample(n=n_sample, random_state=42).copy()
        X_s = sample.drop(columns=["customerID", "Churn"])
        probs = model.predict_proba(X_s)[:, 1]
        sample["Prob_Churn"] = probs
        sample["Riesgo"] = pd.cut(
            probs,
            bins=[-0.01, default_threshold, 0.65, 1.01],
            labels=["BAJO", "MODERADO", "ALTO"],
        )
        sample["Ingreso_Anual_Riesgo"] = (sample["MonthlyCharges"] * 12 * sample["Prob_Churn"]).round(2)
        out = sample[["customerID", "Contract", "tenure", "MonthlyCharges", "PaymentMethod", "Churn", "Prob_Churn", "Riesgo", "Ingreso_Anual_Riesgo"]].sort_values("Prob_Churn", ascending=False)

        m1, m2, m3 = st.columns(3)
        m1.metric("Clientes en Riesgo ALTO/MOD.", int((probs >= default_threshold).sum()))
        m2.metric("Probabilidad Media de Fuga", f"{probs.mean():.1%}")
        m3.metric("Ingreso Anual Esperado en Riesgo", f"${out['Ingreso_Anual_Riesgo'].sum():,.2f}")

        st.dataframe(out.style.format({"Prob_Churn": "{:.1%}", "MonthlyCharges": "${:.2f}", "Ingreso_Anual_Riesgo": "${:,.2f}"}), use_container_width=True)
        csv_bytes = out.to_csv(index=False).encode("utf-8-sig")
        st.download_button("Descargar resultados priorizados (.csv)", csv_bytes, file_name="cartera_riesgo_churn.csv", mime="text/csv")
