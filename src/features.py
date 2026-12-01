"""Módulo compartido de ingeniería de características y preprocesamiento (CRISP-DM Fase 3)."""

from __future__ import annotations

import numpy as np
import pandas as pd
from sklearn.base import BaseEstimator, TransformerMixin
from sklearn.compose import ColumnTransformer
from sklearn.impute import SimpleImputer
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import OneHotEncoder, OrdinalEncoder, StandardScaler

ADDON_COLS = [
    "OnlineSecurity",
    "OnlineBackup",
    "DeviceProtection",
    "TechSupport",
    "StreamingTV",
    "StreamingMovies",
]

ORDINAL_COLS = ["Contract"]
ORDINAL_CATEGORIES = [["Month-to-month", "One year", "Two year"]]

NOMINAL_COLS = [
    "gender",
    "Partner",
    "Dependents",
    "PhoneService",
    "MultipleLines",
    "InternetService",
    "OnlineSecurity",
    "OnlineBackup",
    "DeviceProtection",
    "TechSupport",
    "StreamingTV",
    "StreamingMovies",
    "PaperlessBilling",
    "PaymentMethod",
]

NUMERIC_COLS = [
    "SeniorCitizen",
    "tenure",
    "MonthlyCharges",
    "TotalCharges",
    "total_charges_missing",
    "num_addon_services",
    "charges_per_tenure_ratio",
]


class TelcoFeatureEngineer(BaseEstimator, TransformerMixin):
    """
    Transformador determinista fila a fila (sin fuga de datos entre train y test):
      - Convierte TotalCharges a numérico y crea indicador de valor faltante (tenure == 0).
      - Cuenta servicios adicionales contratados (num_addon_services).
      - Calcula razón entre cargo mensual y promedio histórico (charges_per_tenure_ratio).
    """

    def fit(self, X: pd.DataFrame, y=None):
        return self

    def transform(self, X: pd.DataFrame) -> pd.DataFrame:
        df = X.copy()
        tc = pd.to_numeric(df["TotalCharges"].astype(str).str.strip(), errors="coerce")
        df["total_charges_missing"] = tc.isna().astype(int)
        # Cuando tenure == 0, el cargo acumulado real es 0.0 (cliente recién ingresado)
        df["TotalCharges"] = tc.fillna(0.0)
        df["num_addon_services"] = (df[ADDON_COLS] == "Yes").sum(axis=1)
        avg_monthly = np.where(df["tenure"] > 0, df["TotalCharges"] / df["tenure"], df["MonthlyCharges"])
        df["charges_per_tenure_ratio"] = np.where(avg_monthly > 0, df["MonthlyCharges"] / avg_monthly, 1.0)
        return df


def build_preprocessor() -> Pipeline:
    col_transformer = ColumnTransformer(
        transformers=[
            (
                "num",
                Pipeline([
                    ("imputer", SimpleImputer(strategy="median")),
                    ("scaler", StandardScaler()),
                ]),
                NUMERIC_COLS,
            ),
            (
                "ord",
                Pipeline([
                    ("imputer", SimpleImputer(strategy="most_frequent")),
                    ("ordinal", OrdinalEncoder(categories=ORDINAL_CATEGORIES)),
                ]),
                ORDINAL_COLS,
            ),
            (
                "nom",
                Pipeline([
                    ("imputer", SimpleImputer(strategy="most_frequent")),
                    ("onehot", OneHotEncoder(handle_unknown="ignore", drop="if_binary", sparse_output=False)),
                ]),
                NOMINAL_COLS,
            ),
        ],
        remainder="drop",
    )
    return Pipeline([
        ("features", TelcoFeatureEngineer()),
        ("columns", col_transformer),
    ])
