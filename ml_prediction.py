"""
Experimental ML prediction module for Automation Workflow System.

Reads the "Completed Jobs" worksheet, identifies its header row dynamically,
trains a Random Forest regression pipeline, and predicts job completion time.

IMPORTANT:
The current workbook contains sample/test records. Predictions and metrics are
for software testing only, not real operational estimates.
"""

from pathlib import Path
import json
import math

import joblib
import pandas as pd
import streamlit as st
from sklearn.compose import ColumnTransformer
from sklearn.ensemble import RandomForestRegressor
from sklearn.metrics import mean_absolute_error, mean_squared_error, r2_score
from sklearn.model_selection import train_test_split
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import OneHotEncoder


MODEL_DIR = Path("ML")
MODEL_PATH = MODEL_DIR / "job_completion_model.joblib"
METADATA_PATH = MODEL_DIR / "job_completion_model_metadata.json"

FEATURE_COLUMNS = ["Complexity", "Total Pages", "Operator"]
CATEGORICAL_FEATURES = ["Complexity", "Operator"]
NUMERIC_FEATURES = ["Total Pages"]
REQUIRED_COLUMNS = [
    "Status", "Initiation Time", "Delivered Time",
    "Complexity", "Total Pages", "Operator"
]


def _norm(value):
    return " ".join(str(value or "").strip().casefold().replace("_", " ").split())


def _find_header_row(raw_df):
    """Find the row containing Job Name and Status, even if Excel has title rows."""
    for idx in range(min(len(raw_df), 25)):
        values = {_norm(v) for v in raw_df.iloc[idx].tolist()}
        if "job name" in values and "status" in values:
            return idx
    raise ValueError(
        "Could not find a header row containing both 'Job Name' and 'Status' "
        "in the Completed Jobs sheet."
    )


def load_completed_jobs(workbook_path="workflow.xlsx"):
    """Load completed jobs and calculate duration in minutes."""
    workbook_path = Path(workbook_path)
    if not workbook_path.exists():
        raise FileNotFoundError(f"Workbook not found: {workbook_path}")

    raw = pd.read_excel(workbook_path, sheet_name="Completed Jobs", header=None)
    header_idx = _find_header_row(raw)

    df = raw.iloc[header_idx + 1:].copy()
    df.columns = [str(c).strip() if pd.notna(c) else "" for c in raw.iloc[header_idx]]
    df = df.loc[:, [c != "" for c in df.columns]]

    # Normalize common header spelling/case differences.
    header_lookup = {_norm(c): c for c in df.columns}
    aliases = {
        "Status": ["status"],
        "Initiation Time": ["initiation time", "initiated time", "start time"],
        "Delivered Time": ["delivered time", "delivery time", "completed time"],
        "Complexity": ["complexity", "job complexity"],
        "Total Pages": ["total pages", "pages", "page count"],
        "Operator": ["operator", "assigned operator", "employee"],
    }

    rename = {}
    missing = []
    for standard_name, options in aliases.items():
        found = next((header_lookup[a] for a in options if a in header_lookup), None)
        if found is None:
            missing.append(standard_name)
        else:
            rename[found] = standard_name

    if missing:
        raise ValueError(
            "Missing required columns in Completed Jobs: "
            + ", ".join(missing)
            + ". Please check the worksheet headers."
        )

    df = df.rename(columns=rename)
    df["Status"] = df["Status"].astype(str).str.strip().str.casefold()
    df = df[df["Status"].isin(["delivered", "completed"])].copy()

    # The screenshot format is DD-MM-YYYY HH:MM; dayfirst=True also handles
    # Excel cells that are already stored as datetime values.
    df["Initiation Time"] = pd.to_datetime(
        df["Initiation Time"], errors="coerce", dayfirst=True
    )
    df["Delivered Time"] = pd.to_datetime(
        df["Delivered Time"], errors="coerce", dayfirst=True
    )
    df["Total Pages"] = pd.to_numeric(df["Total Pages"], errors="coerce")
    df["Complexity"] = df["Complexity"].astype("string").str.strip()
    df["Operator"] = df["Operator"].astype("string").str.strip()

    df["Completion Minutes"] = (
        df["Delivered Time"] - df["Initiation Time"]
    ).dt.total_seconds() / 60.0

    valid = (
        df["Initiation Time"].notna()
        & df["Delivered Time"].notna()
        & df["Total Pages"].notna()
        & df["Complexity"].notna()
        & df["Operator"].notna()
        & (df["Total Pages"] > 0)
        & (df["Completion Minutes"] > 0)
        & (df["Completion Minutes"] <= 60 * 24 * 30)
    )
    clean = df.loc[valid, FEATURE_COLUMNS + ["Completion Minutes"]].copy()
    clean["Complexity"] = clean["Complexity"].astype(str).str.strip().str.title()
    clean["Operator"] = clean["Operator"].astype(str).str.strip()
    clean["Total Pages"] = clean["Total Pages"].astype(float)
    return clean.reset_index(drop=True)


def _build_pipeline():
    preprocessor = ColumnTransformer(
        transformers=[
            (
                "categories",
                OneHotEncoder(handle_unknown="ignore"),
                CATEGORICAL_FEATURES,
            ),
            ("numbers", "passthrough", NUMERIC_FEATURES),
        ]
    )
    model = RandomForestRegressor(
        n_estimators=250,
        random_state=42,
        min_samples_leaf=1,
    )
    return Pipeline(
        steps=[("preprocessor", preprocessor), ("model", model)]
    )


def train_model(workbook_path="workflow.xlsx"):
    """
    Train and save the model.

    A holdout evaluation is only produced when there are at least 20 valid rows.
    With fewer rows, all available records are used for a development model and
    no accuracy score is presented.
    """
    data = load_completed_jobs(workbook_path)
    row_count = len(data)

    if row_count < 8:
        raise ValueError(
            f"Only {row_count} valid completed records were found. "
            "At least 8 are required for this experimental training step."
        )

    X = data[FEATURE_COLUMNS]
    y = data["Completion Minutes"]

    metrics = None
    if row_count >= 20:
        X_train, X_test, y_train, y_test = train_test_split(
            X, y, test_size=0.25, random_state=42
        )
        evaluation_model = _build_pipeline()
        evaluation_model.fit(X_train, y_train)
        predictions = evaluation_model.predict(X_test)
        metrics = {
            "mae_minutes": round(float(mean_absolute_error(y_test, predictions)), 2),
            "rmse_minutes": round(
                float(math.sqrt(mean_squared_error(y_test, predictions))), 2
            ),
            "r2": round(float(r2_score(y_test, predictions)), 3),
            "test_rows": int(len(y_test)),
        }

    # Final model is fitted on all valid sample records for the demo prediction.
    final_model = _build_pipeline()
    final_model.fit(X, y)

    MODEL_DIR.mkdir(parents=True, exist_ok=True)
    joblib.dump(final_model, MODEL_PATH)

    metadata = {
        "training_rows": row_count,
        "features": FEATURE_COLUMNS,
        "target": "Completion Minutes",
        "data_type": "SAMPLE/TEST DATA - EXPERIMENTAL ONLY",
        "metrics": metrics,
    }
    METADATA_PATH.write_text(json.dumps(metadata, indent=2), encoding="utf-8")
    return metadata


def load_model():
    if not MODEL_PATH.exists():
        return None
    return joblib.load(MODEL_PATH)


def predict_completion_minutes(complexity, total_pages, operator):
    model = load_model()
    if model is None:
        raise FileNotFoundError("The ML model has not been trained yet.")

    sample = pd.DataFrame([{
        "Complexity": str(complexity).strip().title(),
        "Total Pages": float(total_pages),
        "Operator": str(operator).strip(),
    }], columns=FEATURE_COLUMNS)

    prediction = float(model.predict(sample)[0])
    # A duration cannot be negative.
    return max(0.0, prediction)


def render_ml_prediction_page(workbook_path="workflow.xlsx"):
    """Streamlit page. Add this function to the main app's page router."""
    st.subheader("ML-Based Job Completion Time Prediction")
    st.warning(
        "Experimental mode: this model is trained on sample/test records. "
        "Predictions are for testing the application only and must not be "
        "used as real delivery commitments."
    )

    try:
        data = load_completed_jobs(workbook_path)
        st.caption(
            f"Valid sample records available for training: **{len(data)}**"
        )
    except Exception as exc:
        st.error(str(exc))
        return

    with st.expander("Training data preview", expanded=False):
        st.dataframe(data, use_container_width=True, hide_index=True)

    if st.button("Train / Retrain ML Model", type="primary", key="train_ml_model"):
        try:
            with st.spinner("Training experimental model..."):
                metadata = train_model(workbook_path)
            st.success(
                f"Model trained using {metadata['training_rows']} valid sample records."
            )
            if metadata["metrics"]:
                st.write("Holdout evaluation (sample data only)")
                m = metadata["metrics"]
                c1, c2, c3 = st.columns(3)
                c1.metric("MAE", f"{m['mae_minutes']:.1f} min")
                c2.metric("RMSE", f"{m['rmse_minutes']:.1f} min")
                c3.metric("R²", f"{m['r2']:.3f}")
            else:
                st.info(
                    "Fewer than 20 valid rows are available. The model was "
                    "trained for software testing, but no holdout accuracy "
                    "metrics are shown."
                )
        except Exception as exc:
            st.error(f"Model training failed: {exc}")

    st.divider()
    st.markdown("### Predict a job's completion duration")

    complexities = sorted(
        [v for v in data["Complexity"].dropna().unique().tolist() if str(v).strip()]
    )
    operators = sorted(
        [v for v in data["Operator"].dropna().unique().tolist() if str(v).strip()]
    )
    if not complexities or not operators:
        st.info("Valid Complexity and Operator values are required.")
        return

    with st.form("ml_prediction_form"):
        c1, c2, c3 = st.columns(3)
        complexity = c1.selectbox("Complexity", complexities)
        total_pages = c2.number_input(
            "Total Pages", min_value=1, max_value=100000, value=10, step=1
        )
        operator = c3.selectbox("Operator", operators)
        submitted = st.form_submit_button("Predict Completion Time", type="primary")

    if submitted:
        try:
            if not MODEL_PATH.exists():
                st.info("Please train the ML model before making a prediction.")
            else:
                minutes = predict_completion_minutes(
                    complexity, total_pages, operator
                )
                hours = int(minutes // 60)
                remaining_minutes = int(round(minutes % 60))
                if remaining_minutes == 60:
                    hours += 1
                    remaining_minutes = 0

                st.success("Experimental prediction generated")
                st.metric(
                    "Estimated completion duration",
                    f"{hours}h {remaining_minutes}m",
                )
                st.caption(
                    "This is a model output based on sample/test records, "
                    "not a reliable estimate of actual company performance."
                )
        except Exception as exc:
            st.error(f"Prediction failed: {exc}")
