"""
Proyecto de Investigación Formativa — Unidad IV (Grupo 6)
Universidad Nacional de Piura — Escuela Profesional de Ingeniería Informática
Subcapítulo 4.5 [Enfoque A]: Clasificación y Abandono/Churn bajo metodología CRISP-DM.

Ejecución completa y reproducible:
  - Fase 1 y 2: Perfilado y Análisis Exploratorio de Datos (EDA)
  - Fase 3: Preparación de Datos (partición estratificada ANTES de ajustar transformadores)
  - Fase 4: Modelado y comparación (Naive Baseline + 4 algoritmos supervisados + ajuste de umbral)
  - Fase 5: Evaluación rigurosa (ROC-AUC, PR-AUC, Precisión, Recall, F1, IC 95% bootstrap,
            matrices de confusión, calibración, análisis por segmentos e importancia por permutación)
  - Fase 6: Persistencia del modelo ganador (.joblib + metadata .json) para demo en vivo.
"""

from __future__ import annotations

import json
import sys
import time
import warnings
from datetime import datetime
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parents[1]
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

import joblib
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import seaborn as sns
from sklearn.base import clone
from sklearn.calibration import calibration_curve
from sklearn.dummy import DummyClassifier
from sklearn.ensemble import GradientBoostingClassifier, RandomForestClassifier
from sklearn.inspection import permutation_importance
from sklearn.linear_model import LogisticRegression
from sklearn.metrics import (
    accuracy_score,
    average_precision_score,
    brier_score_loss,
    confusion_matrix,
    f1_score,
    precision_recall_curve,
    precision_score,
    recall_score,
    roc_auc_score,
    roc_curve,
)
from sklearn.model_selection import StratifiedKFold, cross_validate, train_test_split
from sklearn.pipeline import Pipeline
from sklearn.tree import DecisionTreeClassifier

from src.features import build_preprocessor

warnings.filterwarnings("ignore")

# ---------------------------------------------------------------------------
# Configuración global y estilo editorial (300 DPI, paleta accesible)
# ---------------------------------------------------------------------------
RANDOM_STATE = 42
DATA_PATH = BASE_DIR / "data" / "WA_Fn-UseC_-Telco-Customer-Churn.csv"
FIG_DIR = BASE_DIR / "outputs" / "figures"
TAB_DIR = BASE_DIR / "outputs" / "tables"
MODEL_DIR = BASE_DIR / "models"

for d in (FIG_DIR, TAB_DIR, MODEL_DIR):
    d.mkdir(parents=True, exist_ok=True)

sns.set_theme(style="whitegrid", context="paper", font_scale=1.15)
plt.rcParams.update({
    "figure.dpi": 150,
    "savefig.dpi": 300,
    "savefig.bbox": "tight",
    "axes.titlesize": 12,
    "axes.titleweight": "bold",
    "axes.labelsize": 10.5,
    "xtick.labelsize": 9.5,
    "ytick.labelsize": 9.5,
    "legend.fontsize": 9.0,
    "axes.spines.top": False,
    "axes.spines.right": False,
})

PALETTE_MODELS = {
    "Baseline (Clase Mayoritaria)": "#7f8c8d",
    "Regresión Logística": "#1f77b4",
    "Árbol de Decisión": "#ff7f0e",
    "Random Forest": "#2ca02c",
    "Gradient Boosting": "#d62728",
}


def bootstrap_ci(y_true: np.ndarray, y_prob: np.ndarray, y_pred: np.ndarray, n_boot: int = 1000) -> dict:
    rng = np.random.default_rng(RANDOM_STATE)
    n = len(y_true)
    roc_vals, pr_vals, prec_vals, rec_vals, f1_vals = [], [], [], [], []
    for _ in range(n_boot):
        idx = rng.integers(0, n, size=n)
        yt = y_true[idx]
        if len(np.unique(yt)) < 2:
            continue
        yp = y_prob[idx]
        yd = y_pred[idx]
        roc_vals.append(roc_auc_score(yt, yp))
        pr_vals.append(average_precision_score(yt, yp))
        prec_vals.append(precision_score(yt, yd, zero_division=0))
        rec_vals.append(recall_score(yt, yd, zero_division=0))
        f1_vals.append(f1_score(yt, yd, zero_division=0))

    def ci_bounds(arr):
        return float(np.percentile(arr, 2.5)), float(np.percentile(arr, 97.5))

    return {
        "roc_auc_ci95": ci_bounds(roc_vals),
        "pr_auc_ci95": ci_bounds(pr_vals),
        "precision_ci95": ci_bounds(prec_vals),
        "recall_ci95": ci_bounds(rec_vals),
        "f1_ci95": ci_bounds(f1_vals),
    }


def evaluate_predictions(y_true: np.ndarray, y_prob: np.ndarray, threshold: float = 0.5) -> dict:
    y_pred = (y_prob >= threshold).astype(int)
    return {
        "threshold": float(threshold),
        "roc_auc": float(roc_auc_score(y_true, y_prob)),
        "pr_auc": float(average_precision_score(y_true, y_prob)),
        "precision": float(precision_score(y_true, y_pred, zero_division=0)),
        "recall": float(recall_score(y_true, y_pred, zero_division=0)),
        "f1": float(f1_score(y_true, y_pred, zero_division=0)),
        "accuracy": float(accuracy_score(y_true, y_pred)),
        "brier": float(brier_score_loss(y_true, y_prob)),
        "y_pred": y_pred,
    }


def main():
    run_ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    print("=" * 78)
    print("PROYECTO CRISP-DM: PREDICCIÓN DE ABANDONO DE CLIENTES (CHURN) — GRUPO 6")
    print(f"Fecha y hora de ejecución: {run_ts}")
    print("=" * 78)

    # -----------------------------------------------------------------------
    # FASE 2: ENTENDIMIENTO DE LOS DATOS (PERFILADO Y EDA)
    # -----------------------------------------------------------------------
    df_raw = pd.read_csv(DATA_PATH)
    n_rows, n_cols = df_raw.shape
    dup_ids = int(df_raw["customerID"].duplicated().sum())
    tc_numeric = pd.to_numeric(df_raw["TotalCharges"].astype(str).str.strip(), errors="coerce")
    blank_tc_mask = tc_numeric.isna()
    n_blank_tc = int(blank_tc_mask.sum())
    blank_tc_tenures = df_raw.loc[blank_tc_mask, "tenure"].unique().tolist()

    churn_counts = df_raw["Churn"].value_counts()
    churn_rate = float((df_raw["Churn"] == "Yes").mean())

    print(f"\n[FASE 2] Dataset cargado: {n_rows:,} filas x {n_cols} columnas")
    print(f"  - IDs duplicados: {dup_ids}")
    print(f"  - TotalCharges en blanco / no numéricos: {n_blank_tc} (valores de tenure asociados: {blank_tc_tenures})")
    print(f"  - Distribución objetivo Churn: No={churn_counts['No']:,} ({1-churn_rate:.2%}), Yes={churn_counts['Yes']:,} ({churn_rate:.2%})")

    # Tabla 1: Perfilado por columna
    prof_rows = []
    for col in df_raw.columns:
        s = df_raw[col]
        n_null = int(s.isna().sum())
        n_blank = int((s.astype(str).str.strip() == "").sum())
        prof_rows.append({
            "Columna": col,
            "Tipo_Original": str(s.dtype),
            "Nulos": n_null,
            "Blancos": n_blank,
            "Valores_Distintos": int(s.nunique()),
            "Ejemplo": str(s.iloc[0]),
        })
    df_prof = pd.DataFrame(prof_rows)
    df_prof.to_csv(TAB_DIR / "tabla1_perfilado_dataset.csv", index=False, encoding="utf-8-sig")

    # Figura 1: EDA Completo (2x2)
    df_eda = df_raw.copy()
    df_eda["Churn_Bin"] = (df_eda["Churn"] == "Yes").astype(int)
    fig, axes = plt.subplots(2, 2, figsize=(13, 9.5))

    # 1A: Distribución de clases
    ax = axes[0, 0]
    counts_order = ["No", "Yes"]
    labels_es = ["Retenido (No)", "Abandono (Sí)"]
    vals = [churn_counts[c] for c in counts_order]
    bars = ax.bar(labels_es, vals, color=["#2b6cb0", "#e53e3e"], width=0.52, edgecolor="white")
    for b, v in zip(bars, vals):
        ax.text(b.get_x() + b.get_width() / 2, v + 120, f"{v:,}\n({v/n_rows:.1%})", ha="center", va="bottom", fontweight="bold")
    ax.set_ylim(0, max(vals) * 1.18)
    ax.set_title("A. Distribución de la Variable Objetivo (Churn)")
    ax.set_ylabel("Número de clientes")

    # 1B: Tasa de abandono por tipo de contrato
    ax = axes[0, 1]
    contract_map = {"Month-to-month": "Mes a mes", "One year": "1 año", "Two year": "2 años"}
    c_rates = df_eda.groupby("Contract")["Churn_Bin"].mean().reindex(["Month-to-month", "One year", "Two year"]) * 100
    bars = ax.bar([contract_map[k] for k in c_rates.index], c_rates.values, color=["#e53e3e", "#dd6b20", "#38a169"], width=0.52)
    for b, v in zip(bars, c_rates.values):
        ax.text(b.get_x() + b.get_width() / 2, v + 1.2, f"{v:.1f}%", ha="center", va="bottom", fontweight="bold")
    ax.set_ylim(0, 52)
    ax.set_title("B. Tasa de Abandono por Tipo de Contrato")
    ax.set_ylabel("Tasa de Churn (%)")

    # 1C: Tasa de abandono por método de pago
    ax = axes[1, 0]
    pm_map = {
        "Electronic check": "Cheque electrónico",
        "Mailed check": "Cheque postal",
        "Bank transfer (automatic)": "Transf. bancaria (auto)",
        "Credit card (automatic)": "Tarjeta crédito (auto)",
    }
    pm_rates = df_eda.groupby("PaymentMethod")["Churn_Bin"].mean().sort_values(ascending=True) * 100
    colors_pm = ["#38a169", "#3182ce", "#dd6b20", "#e53e3e"]
    bars = ax.barh([pm_map.get(k, k) for k in pm_rates.index], pm_rates.values, color=colors_pm, height=0.55)
    for b, v in zip(bars, pm_rates.values):
        ax.text(v + 0.8, b.get_y() + b.get_height() / 2, f"{v:.1f}%", va="center", fontweight="bold")
    ax.set_xlim(0, 55)
    ax.set_title("C. Tasa de Abandono por Método de Pago")
    ax.set_xlabel("Tasa de Churn (%)")

    # 1D: Distribución de antigüedad (tenure) según Churn
    ax = axes[1, 1]
    sns.histplot(
        data=df_eda,
        x="tenure",
        hue="Churn",
        hue_order=["No", "Yes"],
        palette={"No": "#2b6cb0", "Yes": "#e53e3e"},
        bins=24,
        stat="density",
        common_norm=False,
        alpha=0.55,
        ax=ax,
    )
    ax.set_title("D. Densidad de Antigüedad (Meses) según Abandono")
    ax.set_xlabel("Antigüedad del cliente (meses)")
    ax.set_ylabel("Densidad")
    handles, _ = ax.get_legend_handles_labels()
    ax.legend(title="Abandono", labels=["Abandono (Sí)", "Retenido (No)"])

    fig.suptitle("Análisis Exploratorio de Datos (EDA) — Telco Customer Churn (n = 7,043)", fontsize=14, fontweight="bold", y=1.01)
    fig.tight_layout()
    fig.savefig(FIG_DIR / "fig1_eda_distribucion_churn.png")
    plt.close(fig)

    # -----------------------------------------------------------------------
    # FASE 3: PREPARACIÓN DE DATOS (PARTICIÓN ESTRATIFICADA ANTES DE FIT)
    # -----------------------------------------------------------------------
    X = df_raw.drop(columns=["customerID", "Churn"])
    y = (df_raw["Churn"] == "Yes").astype(int).to_numpy()

    # Split 60% Train / 20% Validation / 20% Test (estratificado y fijo)
    X_train_val, X_test, y_train_val, y_test = train_test_split(
        X, y, test_size=0.20, stratify=y, random_state=RANDOM_STATE
    )
    X_train, X_val, y_train, y_val = train_test_split(
        X_train_val, y_train_val, test_size=0.25, stratify=y_train_val, random_state=RANDOM_STATE
    )
    print(f"\n[FASE 3] Partición estratificada fija (sin fuga de datos):")
    print(f"  - Train     : {len(X_train):,} filas ({y_train.mean():.2%} Churn)")
    print(f"  - Validation: {len(X_val):,} filas ({y_val.mean():.2%} Churn)")
    print(f"  - Test      : {len(X_test):,} filas ({y_test.mean():.2%} Churn)")

    # -----------------------------------------------------------------------
    # FASE 4: MODELADO Y VALIDACIÓN CRUZADA (5-FOLD STRATIFIED CV)
    # -----------------------------------------------------------------------
    models_spec = {
        "Baseline (Clase Mayoritaria)": DummyClassifier(strategy="most_frequent"),
        "Regresión Logística": LogisticRegression(
            C=0.5, max_iter=1000, class_weight="balanced", random_state=RANDOM_STATE
        ),
        "Árbol de Decisión": DecisionTreeClassifier(
            max_depth=5, min_samples_leaf=25, class_weight="balanced", random_state=RANDOM_STATE
        ),
        "Random Forest": RandomForestClassifier(
            n_estimators=300, max_depth=8, min_samples_leaf=12, class_weight="balanced",
            random_state=RANDOM_STATE, n_jobs=1
        ),
        "Gradient Boosting": GradientBoostingClassifier(
            n_estimators=120, learning_rate=0.05, max_depth=3, subsample=0.8,
            min_samples_leaf=20, random_state=RANDOM_STATE
        ),
    }

    cv = StratifiedKFold(n_splits=5, shuffle=True, random_state=RANDOM_STATE)
    results_summary = []
    fitted_pipelines = {}
    val_probs = {}
    test_probs = {}
    train_scores = {}

    print("\n[FASE 4] Entrenando y validando 5 modelos...")
    for name, clf in models_spec.items():
        pipe = Pipeline([
            ("prep", build_preprocessor()),
            ("clf", clf),
        ])

        # Validación cruzada 5-fold sobre Train+Val (80%)
        cv_out = cross_validate(
            pipe,
            X_train_val,
            y_train_val,
            cv=cv,
            scoring=["roc_auc", "average_precision", "precision", "recall", "f1"],
            n_jobs=1,
        )

        # Ajuste en Train (60%) para auditar Train vs Validation (detección de sobreajuste)
        pipe_tr = clone(pipe)
        pipe_tr.fit(X_train, y_train)
        tr_prob = pipe_tr.predict_proba(X_train)[:, 1]
        vl_prob = pipe_tr.predict_proba(X_val)[:, 1]
        val_probs[name] = vl_prob
        train_scores[name] = {
            "train_roc_auc": float(roc_auc_score(y_train, tr_prob)),
            "val_roc_auc": float(roc_auc_score(y_val, vl_prob)),
        }

        # Ajuste final en Train+Val (80%) y evaluación única en Test (20%)
        t0 = time.perf_counter()
        pipe.fit(X_train_val, y_train_val)
        train_ms = (time.perf_counter() - t0) * 1000.0

        t1 = time.perf_counter()
        te_prob = pipe.predict_proba(X_test)[:, 1]
        infer_ms = (time.perf_counter() - t1) * 1000.0

        fitted_pipelines[name] = pipe
        test_probs[name] = te_prob

        # Métricas con umbral estándar 0.50 en Test
        m_test = evaluate_predictions(y_test, te_prob, threshold=0.50)
        ci = bootstrap_ci(y_test, te_prob, m_test["y_pred"], n_boot=1000)

        results_summary.append({
            "Modelo": name,
            "CV_ROC_AUC_Media": float(np.mean(cv_out["test_roc_auc"])),
            "CV_ROC_AUC_DE": float(np.std(cv_out["test_roc_auc"])),
            "Train_ROC_AUC": train_scores[name]["train_roc_auc"],
            "Val_ROC_AUC": train_scores[name]["val_roc_auc"],
            "Test_ROC_AUC": m_test["roc_auc"],
            "Test_ROC_AUC_IC95_Inf": ci["roc_auc_ci95"][0],
            "Test_ROC_AUC_IC95_Sup": ci["roc_auc_ci95"][1],
            "Test_PR_AUC": m_test["pr_auc"],
            "Test_Precision": m_test["precision"],
            "Test_Precision_IC95_Inf": ci["precision_ci95"][0],
            "Test_Precision_IC95_Sup": ci["precision_ci95"][1],
            "Test_Recall": m_test["recall"],
            "Test_Recall_IC95_Inf": ci["recall_ci95"][0],
            "Test_Recall_IC95_Sup": ci["recall_ci95"][1],
            "Test_F1": m_test["f1"],
            "Test_F1_IC95_Inf": ci["f1_ci95"][0],
            "Test_F1_IC95_Sup": ci["f1_ci95"][1],
            "Test_Accuracy": m_test["accuracy"],
            "Test_Brier": m_test["brier"],
            "Tiempo_Entrenamiento_ms": round(train_ms, 2),
            "Latencia_Inferencia_Test_ms": round(infer_ms, 2),
        })

        print(
            f"  - {name:<28s} | CV ROC-AUC={np.mean(cv_out['test_roc_auc']):.4f} "
            f"| Test ROC-AUC={m_test['roc_auc']:.4f} | Prec={m_test['precision']:.4f} "
            f"| Rec={m_test['recall']:.4f} | F1={m_test['f1']:.4f}"
        )

    df_res = pd.DataFrame(results_summary)
    df_res.to_csv(TAB_DIR / "tabla2_comparativa_modelos_cv_test.csv", index=False, encoding="utf-8-sig")

    # Seleccionar modelo ganador por mayor CV ROC-AUC (evitando elegir con el set de Test!)
    ml_only = df_res[df_res["Modelo"] != "Baseline (Clase Mayoritaria)"]
    best_model_name = ml_only.sort_values("CV_ROC_AUC_Media", ascending=False).iloc[0]["Modelo"]
    best_pipe = fitted_pipelines[best_model_name]
    print(f"\n[FASE 5] Modelo ganador seleccionado por CV ROC-AUC: {best_model_name}")

    # Optimización de umbral de decisión EN VALIDACIÓN (nunca en Test) para maximizar F1
    thresholds = np.round(np.arange(0.20, 0.76, 0.05), 2)
    thresh_rows = []
    best_val_f1 = -1.0
    optimal_threshold = 0.50
    for th in thresholds:
        mv = evaluate_predictions(y_val, val_probs[best_model_name], threshold=th)
        mt = evaluate_predictions(y_test, test_probs[best_model_name], threshold=th)
        thresh_rows.append({
            "Umbral": th,
            "Val_Precision": mv["precision"],
            "Val_Recall": mv["recall"],
            "Val_F1": mv["f1"],
            "Test_Precision": mt["precision"],
            "Test_Recall": mt["recall"],
            "Test_F1": mt["f1"],
            "Test_Accuracy": mt["accuracy"],
        })
        if mv["f1"] > best_val_f1:
            best_val_f1 = mv["f1"]
            optimal_threshold = float(th)

    df_thresh = pd.DataFrame(thresh_rows)
    df_thresh.to_csv(TAB_DIR / "tabla3_analisis_umbral_decision.csv", index=False, encoding="utf-8-sig")
    m_best_opt = evaluate_predictions(y_test, test_probs[best_model_name], threshold=optimal_threshold)
    ci_best_opt = bootstrap_ci(y_test, test_probs[best_model_name], m_best_opt["y_pred"], n_boot=1000)

    print(
        f"  - Umbral óptimo en Validación (máx. F1): {optimal_threshold:.2f} -> "
        f"En Test: ROC-AUC={m_best_opt['roc_auc']:.4f}, Precision={m_best_opt['precision']:.4f}, "
        f"Recall={m_best_opt['recall']:.4f}, F1={m_best_opt['f1']:.4f}"
    )

    # -----------------------------------------------------------------------
    # ANÁLISIS POR SEGMENTOS (SLICE-BASED ERROR ANALYSIS EN TEST)
    # -----------------------------------------------------------------------
    df_test_eval = X_test.copy()
    df_test_eval["y_true"] = y_test
    df_test_eval["y_prob"] = test_probs[best_model_name]
    df_test_eval["y_pred"] = m_best_opt["y_pred"]
    df_test_eval["tenure_bucket"] = pd.cut(
        df_test_eval["tenure"],
        bins=[-1, 12, 24, 48, 72],
        labels=["0-12 meses", "13-24 meses", "25-48 meses", "49-72 meses"],
    )

    slice_rows = []
    for dim_col, dim_label in [
        ("Contract", "Contrato"),
        ("InternetService", "Servicio Internet"),
        ("tenure_bucket", "Antigüedad"),
        ("SeniorCitizen", "Adulto Mayor"),
    ]:
        for seg_val, grp in df_test_eval.groupby(dim_col, observed=False):
            n_seg = len(grp)
            pos_rate = float(grp["y_true"].mean())
            roc_s = float(roc_auc_score(grp["y_true"], grp["y_prob"])) if grp["y_true"].nunique() > 1 else np.nan
            prec_s = float(precision_score(grp["y_true"], grp["y_pred"], zero_division=0))
            rec_s = float(recall_score(grp["y_true"], grp["y_pred"], zero_division=0))
            f1_s = float(f1_score(grp["y_true"], grp["y_pred"], zero_division=0))
            slice_rows.append({
                "Dimension": dim_label,
                "Segmento": str(seg_val),
                "N_Test": n_seg,
                "Tasa_Churn_Real": pos_rate,
                "ROC_AUC": roc_s,
                "Precision": prec_s,
                "Recall": rec_s,
                "F1": f1_s,
            })
    df_slices = pd.DataFrame(slice_rows)
    df_slices.to_csv(TAB_DIR / "tabla4_analisis_errores_segmentos.csv", index=False, encoding="utf-8-sig")

    # -----------------------------------------------------------------------
    # IMPORTANCIA DE VARIABLES POR PERMUTACIÓN EN TEST (MODEL-AGNOSTIC)
    # -----------------------------------------------------------------------
    perm = permutation_importance(
        best_pipe, X_test, y_test, scoring="roc_auc", n_repeats=20, random_state=RANDOM_STATE, n_jobs=1
    )
    df_imp = pd.DataFrame({
        "Variable": X_test.columns,
        "Importancia_ROC_AUC_Media": perm.importances_mean,
        "Importancia_ROC_AUC_DE": perm.importances_std,
    }).sort_values("Importancia_ROC_AUC_Media", ascending=False)
    df_imp.to_csv(TAB_DIR / "tabla5_importancia_variables.csv", index=False, encoding="utf-8-sig")

    # -----------------------------------------------------------------------
    # FIGURA 2: CURVAS ROC Y PRECISION-RECALL COMPARATIVAS
    # -----------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13, 5.5))

    for name in models_spec.keys():
        probs = test_probs[name]
        fpr, tpr, _ = roc_curve(y_test, probs)
        roc_v = roc_auc_score(y_test, probs)
        ls = "--" if "Baseline" in name else "-"
        lw = 2.5 if name == best_model_name else 1.8
        ax1.plot(fpr, tpr, label=f"{name} (AUC = {roc_v:.3f})", color=PALETTE_MODELS[name], linestyle=ls, linewidth=lw)

        if "Baseline" not in name:
            prec_c, rec_c, _ = precision_recall_curve(y_test, probs)
            pr_v = average_precision_score(y_test, probs)
            ax2.plot(rec_c, prec_c, label=f"{name} (AP = {pr_v:.3f})", color=PALETTE_MODELS[name], linestyle="-", linewidth=lw)

    ax1.set_title("A. Curvas ROC Comparativas (Conjunto de Prueba)")
    ax1.set_xlabel("Tasa de Falsos Positivos (1 - Especificidad)")
    ax1.set_ylabel("Tasa de Verdaderos Positivos (Recall)")
    ax1.legend(loc="lower right", frameon=True)

    ax2.axhline(y_test.mean(), color="#7f8c8d", linestyle="--", linewidth=1.6, label=f"Baseline / Prevalencia real (AP = {y_test.mean():.3f})")
    ax2.set_title("B. Curvas Precisión-Recall Comparativas (Conjunto de Prueba)")
    ax2.set_xlabel("Recall (Sensibilidad)")
    ax2.set_ylabel("Precisión (Precision)")
    ax2.set_ylim(0.20, 1.05)
    ax2.legend(loc="upper right", frameon=True)

    fig.suptitle("Evaluación Discriminativa de Modelos de Clasificación — Telco Customer Churn", fontsize=13.5, fontweight="bold", y=1.02)
    fig.tight_layout()
    fig.savefig(FIG_DIR / "fig2_curvas_roc_pr_comparativas.png")
    plt.close(fig)

    # -----------------------------------------------------------------------
    # FIGURA 3: MATRICES DE CONFUSIÓN (4 MODELOS ML EN CUADRÍCULA 2x2)
    # -----------------------------------------------------------------------
    ml_names = [m for m in models_spec.keys() if "Baseline" not in m]
    fig, axes = plt.subplots(2, 2, figsize=(11.5, 9.5))
    for ax, name in zip(axes.ravel(), ml_names):
        th_use = optimal_threshold if name == best_model_name else 0.50
        y_pred_m = (test_probs[name] >= th_use).astype(int)
        cm = confusion_matrix(y_test, y_pred_m)
        cm_pct = cm / cm.sum(axis=1, keepdims=True) * 100
        annot = np.array([[f"{cm[i, j]:,}\n({cm_pct[i, j]:.1f}%)" for j in range(2)] for i in range(2)])
        sns.heatmap(
            cm, annot=annot, fmt="", cmap="Blues", cbar=False, ax=ax,
            xticklabels=["Pred: Retenido", "Pred: Abandono"],
            yticklabels=["Real: Retenido", "Real: Abandono"],
            annot_kws={"size": 10.5, "weight": "bold"},
            linewidths=1.0, linecolor="white",
        )
        suffix = f" [Umbral óptimo={th_use:.2f}]" if name == best_model_name else " [Umbral=0.50]"
        ax.set_title(f"{name}{suffix}")
        ax.set_xlabel("Etiqueta Predicha")
        ax.set_ylabel("Etiqueta Real")

    fig.suptitle("Matrices de Confusión en Conjunto de Prueba (n = 1,409 clientes)", fontsize=13.5, fontweight="bold", y=1.01)
    fig.tight_layout()
    fig.savefig(FIG_DIR / "fig3_matrices_confusion.png")
    plt.close(fig)

    # -----------------------------------------------------------------------
    # FIGURA 4: COMPARATIVA DE MÉTRICAS CON IC 95% + AUDITORÍA DE SOBREAJUSTE
    # -----------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(14, 5.5))

    df_plot = df_res[df_res["Modelo"] != "Baseline (Clase Mayoritaria)"].reset_index(drop=True)
    x = np.arange(len(df_plot))
    width = 0.20
    metrics_cfg = [
        ("Test_ROC_AUC", "Test_ROC_AUC_IC95_Inf", "Test_ROC_AUC_IC95_Sup", "ROC-AUC", "#1f77b4"),
        ("Test_Precision", "Test_Precision_IC95_Inf", "Test_Precision_IC95_Sup", "Precisión", "#ff7f0e"),
        ("Test_Recall", "Test_Recall_IC95_Inf", "Test_Recall_IC95_Sup", "Recall", "#2ca02c"),
        ("Test_F1", "Test_F1_IC95_Inf", "Test_F1_IC95_Sup", "F1-Score", "#9467bd"),
    ]
    for i, (col, lo, hi, lbl, clr) in enumerate(metrics_cfg):
        vals = df_plot[col].values
        err_lo = np.maximum(0, vals - df_plot[lo].values)
        err_hi = np.maximum(0, df_plot[hi].values - vals)
        ax1.bar(x + (i - 1.5) * width, vals, width, label=lbl, color=clr, yerr=[err_lo, err_hi], capsize=3, alpha=0.9)

    ax1.set_xticks(x)
    ax1.set_xticklabels(df_plot["Modelo"], rotation=15, ha="right")
    ax1.set_ylim(0, 1.12)
    ax1.set_ylabel("Puntuación (0 a 1)")
    ax1.set_title("A. Métricas en Prueba con IC 95% (Bootstrap n=1,000)")
    ax1.legend(loc="upper center", ncol=4, frameon=True, fontsize=8.5)

    # Panel B: Auditoría de Overfitting (Train vs Validation vs Test ROC-AUC)
    w2 = 0.25
    ax2.bar(x - w2, df_plot["Train_ROC_AUC"], w2, label="Entrenamiento (60%)", color="#4299e1")
    ax2.bar(x, df_plot["Val_ROC_AUC"], w2, label="Validación (20%)", color="#ed8936")
    ax2.bar(x + w2, df_plot["Test_ROC_AUC"], w2, label="Prueba (20%)", color="#38a169")
    for idx_m, row_m in df_plot.iterrows():
        gap = row_m["Train_ROC_AUC"] - row_m["Val_ROC_AUC"]
        ax2.text(idx_m, max(row_m["Train_ROC_AUC"], row_m["Test_ROC_AUC"]) + 0.015, f"Δ={gap:+.3f}", ha="center", fontsize=8.5, fontweight="bold")
    ax2.set_xticks(x)
    ax2.set_xticklabels(df_plot["Modelo"], rotation=15, ha="right")
    ax2.set_ylim(0.70, 1.00)
    ax2.set_ylabel("ROC-AUC")
    ax2.set_title("B. Diagnóstico de Generalización (Train vs. Val vs. Test)")
    ax2.legend(loc="lower right", frameon=True)

    fig.suptitle("Desempeño Estadístico y Control de Sobreajuste entre Algoritmos", fontsize=13.5, fontweight="bold", y=1.02)
    fig.tight_layout()
    fig.savefig(FIG_DIR / "fig4_comparativa_metricas_ic95.png")
    plt.close(fig)

    # -----------------------------------------------------------------------
    # FIGURA 5: IMPORTANCIA DE VARIABLES + COMPROMISO PRECISIÓN/RECALL POR UMBRAL
    # -----------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13.5, 5.5))

    top10 = df_imp.head(10).iloc[::-1]
    ax1.barh(
        top10["Variable"],
        top10["Importancia_ROC_AUC_Media"],
        xerr=top10["Importancia_ROC_AUC_DE"],
        color="#2b6cb0",
        capsize=3,
        height=0.6,
    )
    ax1.set_title(f"A. Top 10 Variables Predictoras ({best_model_name})")
    ax1.set_xlabel("Caída media en ROC-AUC por permutación (Test)")

    ax2.plot(df_thresh["Umbral"], df_thresh["Test_Precision"], marker="o", label="Precisión (Test)", color="#ff7f0e", linewidth=2)
    ax2.plot(df_thresh["Umbral"], df_thresh["Test_Recall"], marker="s", label="Recall (Test)", color="#2ca02c", linewidth=2)
    ax2.plot(df_thresh["Umbral"], df_thresh["Test_F1"], marker="^", label="F1-Score (Test)", color="#9467bd", linewidth=2.2)
    ax2.axvline(optimal_threshold, color="#e53e3e", linestyle="--", linewidth=1.6, label=f"Umbral óptimo Val = {optimal_threshold:.2f}")
    ax2.set_title(f"B. Trade-off Precisión vs. Recall según Umbral ({best_model_name})")
    ax2.set_xlabel("Umbral de probabilidad de clasificación")
    ax2.set_ylabel("Valor de la métrica")
    ax2.set_ylim(0.25, 1.02)
    ax2.legend(loc="best", frameon=True)

    fig.suptitle("Interpretabilidad del Modelo Ganador y Optimización de Umbral Comercial", fontsize=13.5, fontweight="bold", y=1.02)
    fig.tight_layout()
    fig.savefig(FIG_DIR / "fig5_importancia_variables_umbral.png")
    plt.close(fig)

    # -----------------------------------------------------------------------
    # FIGURA 6: CURVA DE CALIBRACIÓN + DESEMPEÑO POR SEGMENTOS DE NEGOCIO
    # -----------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13.5, 5.5))

    ax1.plot([0, 1], [0, 1], "k--", label="Calibración perfecta")
    for name in ml_names:
        prob_true, prob_pred = calibration_curve(y_test, test_probs[name], n_bins=8, strategy="quantile")
        brier_v = brier_score_loss(y_test, test_probs[name])
        ax1.plot(prob_pred, prob_true, marker="o", linewidth=1.8, label=f"{name} (Brier={brier_v:.3f})", color=PALETTE_MODELS[name])
    ax1.set_title("A. Curvas de Calibración de Probabilidades (Test)")
    ax1.set_xlabel("Probabilidad predicha media")
    ax1.set_ylabel("Fracción real de abandonos")
    ax1.legend(loc="upper left", frameon=True)

    # Desempeño por antigüedad (tenure_bucket)
    sl_ten = df_slices[df_slices["Dimension"] == "Antigüedad"].copy()
    x_s = np.arange(len(sl_ten))
    w_s = 0.25
    ax2.bar(x_s - w_s, sl_ten["ROC_AUC"], w_s, label="ROC-AUC", color="#1f77b4")
    ax2.bar(x_s, sl_ten["Precision"], w_s, label="Precisión", color="#ff7f0e")
    ax2.bar(x_s + w_s, sl_ten["Recall"], w_s, label="Recall", color="#2ca02c")
    ax2.set_xticks(x_s)
    ax2.set_xticklabels(sl_ten["Segmento"])
    ax2.set_ylim(0, 1.05)
    ax2.set_ylabel("Puntuación en Test")
    ax2.set_title(f"B. Análisis por Segmentos de Antigüedad ({best_model_name})")
    ax2.legend(loc="upper right", frameon=True)

    fig.suptitle("Calibración Probabilística y Análisis de Errores por Segmento", fontsize=13.5, fontweight="bold", y=1.02)
    fig.tight_layout()
    fig.savefig(FIG_DIR / "fig6_calibracion_y_segmentos.png")
    plt.close(fig)

    # -----------------------------------------------------------------------
    # FASE 6: PERSISTENCIA DEL MODELO GANADOR Y METADATA
    # -----------------------------------------------------------------------
    model_path = MODEL_DIR / "modelo_churn_ganador.joblib"
    joblib.dump(best_pipe, model_path)
    model_size_kb = round(model_path.stat().st_size / 1024.0, 2)

    metadata = {
        "proyecto": "Predicción de Abandono de Clientes (Churn) — Grupo 6 UNP",
        "fecha_ejecucion": run_ts,
        "dataset": {
            "archivo": DATA_PATH.name,
            "filas": n_rows,
            "columnas": n_cols,
            "tasa_churn_global": round(churn_rate, 6),
            "churn_yes": int(churn_counts["Yes"]),
            "churn_no": int(churn_counts["No"]),
            "total_charges_en_blanco": n_blank_tc,
            "train_filas": len(X_train),
            "val_filas": len(X_val),
            "test_filas": len(X_test),
        },
        "modelo_ganador": {
            "nombre": best_model_name,
            "umbral_optimo_validacion": optimal_threshold,
            "tamano_archivo_kb": model_size_kb,
            "test_umbral_050": df_res[df_res["Modelo"] == best_model_name].iloc[0].to_dict(),
            "test_umbral_optimo": {
                "threshold": optimal_threshold,
                "roc_auc": round(m_best_opt["roc_auc"], 4),
                "roc_auc_ci95": [round(ci_best_opt["roc_auc_ci95"][0], 4), round(ci_best_opt["roc_auc_ci95"][1], 4)],
                "pr_auc": round(m_best_opt["pr_auc"], 4),
                "precision": round(m_best_opt["precision"], 4),
                "precision_ci95": [round(ci_best_opt["precision_ci95"][0], 4), round(ci_best_opt["precision_ci95"][1], 4)],
                "recall": round(m_best_opt["recall"], 4),
                "recall_ci95": [round(ci_best_opt["recall_ci95"][0], 4), round(ci_best_opt["recall_ci95"][1], 4)],
                "f1": round(m_best_opt["f1"], 4),
                "f1_ci95": [round(ci_best_opt["f1_ci95"][0], 4), round(ci_best_opt["f1_ci95"][1], 4)],
                "accuracy": round(m_best_opt["accuracy"], 4),
                "brier": round(m_best_opt["brier"], 4),
                "confusion_matrix": confusion_matrix(y_test, m_best_opt["y_pred"]).tolist(),
            },
        },
        "top_5_variables": df_imp.head(5).to_dict(orient="records"),
    }

    with open(MODEL_DIR / "metadata_modelo.json", "w", encoding="utf-8") as f:
        json.dump(metadata, f, ensure_ascii=False, indent=2)

    with open(TAB_DIR / "resumen_metricas.json", "w", encoding="utf-8") as f:
        json.dump(metadata, f, ensure_ascii=False, indent=2)

    print(f"\n[FASE 6] Modelo ganador guardado en: {model_path} ({model_size_kb:.1f} KB)")
    print(f"  - Figuras 300 DPI generadas (6): {FIG_DIR}")
    print(f"  - Tablas CSV y resumen JSON generados: {TAB_DIR}")
    print("=" * 78)


if __name__ == "__main__":
    main()
