"""Streamlit dashboard for the Student Marks Analysis project (default & general dataset mode)."""

from __future__ import annotations

import csv
import datetime
import hashlib
import html
import io
from pathlib import Path
import re
import sqlite3
import time
from typing import Any

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import plotly.offline as pyo
import streamlit as st

# ==============================================================================
# PART 1: CONFIGURATION & CONSTANTS
# Defines default dataset paths, grading rules, chart colors, and column hints.
# ==============================================================================

# --- Subpart 1A: Default dataset & grading scale settings ---
BASE_DIR = Path(__file__).resolve().parent
DEFAULT_SUBJECT_COLUMNS = ["MathScore", "ReadingScore", "WritingScore"]
DEFAULT_MAX_MARKS = 100.0
DEFAULT_PASS_MARK = 40.0
DEFAULT_CSV = BASE_DIR / "output" / "cleaned_student.csv"
FALLBACK_RAW_CSV = BASE_DIR / "student_score.csv"
PREFERRED_SHEET = "Cleaned_data"
MAX_UPLOAD_BYTES = 50 * 1024 * 1024
LARGE_ROW_WARNING_THRESHOLD = 200_000

# --- Subpart 1B: Missing-value markers and column auto-detection hints ---
# Text values treated as missing (compared after trimming and lower-casing)
MISSING_TEXT_MARKERS = {"", "na", "n/a", "-"}

# Priority order for auto-suggesting an ID or student-name column
ID_NAME_CANDIDATES = [
    "StudentID",
    "Student_ID",
    "RollNo",
    "Roll_No",
    "ID",
    "id",
    "StudentName",
    "Student_Name",
    "Name",
    "student_name",
    "name",
]

# Keywords used to recognize numeric columns that represent subject marks
SUBJECT_NAME_KEYWORDS = (
    "score",
    "mark",
    "math",
    "science",
    "english",
    "reading",
    "writing",
    "physics",
    "chemistry",
    "biology",
    "history",
    "geography",
    "hindi",
    "quiz",
    "exam",
    "test",
    "subject",
)

# Default filter categories suggested when the project's cleaned_student.csv is loaded
DEFAULT_CATEGORY_SUGGESTIONS = ["EthnicGroup", "Gender", "TestPrep", "LunchType"]

# Numeric/derived columns that should NOT be auto-suggested as subject score columns
DERIVED_OR_NON_SUBJECT_HINTS = {
    "totalscore",
    "totalmarks",
    "averagescore",
    "average",
    "percentage",
    "pct",
    "nrsiblings",
    "siblings",
    "rowid",
    "rollno",
    "roll_no",
    "id",
    "studentid",
    "student_id",
    "age",
}

# --- Subpart 1C: Chart order and fixed color palettes ---
GRADE_TIER_ORDER = ["Excellent", "Good", "Average", "At Risk"]
GRADE_TIER_COLORS = {
    "Excellent": "#2ecc71",
    "Good": "#3498db",
    "Average": "#f39c12",
    "At Risk": "#e74c3c",
}
CATEGORY_ORDERS = {
    "WklyStudyHours": ["< 5", "5 - 10", "> 10", "Unknown"],
    "ParentEduc": [
        "some high school",
        "high school",
        "some college",
        "associate's degree",
        "bachelor's degree",
        "master's degree",
        "Unknown",
    ],
}


# ==============================================================================
# PART 2: SMALL UTILITY HELPERS
# Shared helper functions for data type checks, labels, and grade-tier rules.
# ==============================================================================


# Fix Excel-converted dates in WklyStudyHours (like Oct 5) back into the "5 - 10" text label.
def _normalize_study_hours(value: Any) -> Any:
    """Fix Excel auto-parsed '5 - 10' dates back to the original category string."""
    # Excel often turns "5 - 10" into a date (Oct 5); restore it when detected
    if isinstance(value, (datetime.datetime, datetime.date, pd.Timestamp)):
        if value.month == 10 and value.day == 5:
            return "5 - 10"
        return value.strftime("%Y-%m-%d")
    return value


# Return True if a pandas Series contains text/object values rather than numbers.
def _is_text_series(series: pd.Series) -> bool:
    """Check whether a Series should be treated as text/categorical data."""
    return not pd.api.types.is_numeric_dtype(series) and not pd.api.types.is_bool_dtype(series)


# Return True if a column holds numbers or text that mostly parses into numbers.
def _is_numeric_capable(series: pd.Series) -> bool:
    """Check if a column is numeric or has mostly numeric values after stripping missing markers."""
    # Exclude booleans and accept columns already stored as numbers
    if pd.api.types.is_bool_dtype(series):
        return False
    if pd.api.types.is_numeric_dtype(series):
        return True

    # For text columns (e.g. marks mixed with "NA" or "absent"), check if >= 50% parse as numbers
    cleaned = series.dropna().astype(str).str.strip()
    non_missing = cleaned[~cleaned.str.lower().isin(MISSING_TEXT_MARKERS)]
    if non_missing.empty:
        return False
    parsed = pd.to_numeric(non_missing, errors="coerce")
    return float(parsed.notna().mean()) >= 0.5


# Find the first matching column name from a list of candidate names.
def _find_first_column(df: pd.DataFrame, candidates: list[str]) -> str | None:
    """Return the first matching column name from candidates (case-insensitive fallback)."""
    lower_map = {str(col).strip().lower(): col for col in df.columns}
    for candidate in candidates:
        if candidate in df.columns:
            return candidate
        matched = lower_map.get(candidate.lower())
        if matched is not None:
            return matched
    return None


# Return the display label to use for a category filter column.
def _get_category_label(col_name: str) -> str:
    """Return 'Class' for Class/Section columns, 'Ethnic Group' for EthnicGroup, else column name."""
    if col_name.strip().lower() in {"class", "section"}:
        return "Class"
    if col_name == "EthnicGroup":
        return "Ethnic Group"
    return col_name


# Assign a grade tier label using percentage of the configured maximum marks.
def _compute_grade_tier(pct_score: float) -> str:
    """Compute GradeTier from percentage: >85 Excellent, >=70 Good, >=50 Average, else At Risk."""
    if pct_score > 85:
        return "Excellent"
    if pct_score >= 70:
        return "Good"
    if pct_score >= 50:
        return "Average"
    return "At Risk"


# ==============================================================================
# PART 3: FILE LOADING (CSV & EXCEL)
# Cached readers for CSV (auto-delimiter + latin-1 fallback) and Excel sheets.
# ==============================================================================


# Read a CSV file from raw bytes using automatic delimiter detection and falling back to latin-1.
@st.cache_data(show_spinner=False, max_entries=20, ttl=3600)
def load_csv_bytes(file_bytes: bytes) -> pd.DataFrame:
    """Load a CSV file from bytes with automatic delimiter detection and latin-1 fallback."""
    # Try UTF-8 (with optional BOM) first, then fall back to latin-1 encoding
    for encoding in ("utf-8-sig", "latin-1"):
        try:
            text = file_bytes.decode(encoding)
        except UnicodeDecodeError:
            continue
        # Auto-detect delimiter (comma, semicolon, tab, etc.); fall back to comma if sniffer fails
        try:
            return pd.read_csv(io.StringIO(text), sep=None, engine="python")
        except (csv.Error, pd.errors.ParserError):
            return pd.read_csv(io.StringIO(text), sep=",")
    return pd.read_csv(io.BytesIO(file_bytes), encoding="latin-1")


# Read and return the list of sheet names inside an Excel file.
@st.cache_data(show_spinner=False, max_entries=20, ttl=3600)
def get_excel_sheet_names(file_bytes: bytes) -> list[str]:
    """Return sheet names from an uploaded Excel file."""
    with pd.ExcelFile(io.BytesIO(file_bytes)) as xl:
        return list(xl.sheet_names)


# Pick the Excel sheet that most likely contains the student marks table.
@st.cache_data(show_spinner=False, max_entries=20, ttl=3600)
def detect_best_sheet(file_bytes: bytes, sheet_names: list[str]) -> str:
    """Pick the sheet most likely containing student marks columns."""
    # Prefer "Cleaned_data" first if present, then check other sheets
    ordered = [PREFERRED_SHEET] + [s for s in sheet_names if s != PREFERRED_SHEET]
    with pd.ExcelFile(io.BytesIO(file_bytes)) as xl:
        # Pass 1: look for a sheet containing the default student dataset subject columns
        for name in ordered:
            if name not in sheet_names:
                continue
            preview = pd.read_excel(xl, sheet_name=name, nrows=5)
            cols = {str(c).strip() for c in preview.columns}
            if all(req in cols for req in DEFAULT_SUBJECT_COLUMNS):
                return name
        # Pass 2: for general Excel files, pick the first non-empty sheet with numeric columns
        for name in ordered:
            if name not in sheet_names:
                continue
            preview = pd.read_excel(xl, sheet_name=name, nrows=5)
            if not preview.empty and any(_is_numeric_capable(preview[c]) for c in preview.columns):
                return name
    return sheet_names[0]


# Load one chosen sheet from an Excel file into a pandas DataFrame.
@st.cache_data(show_spinner=False, max_entries=20, ttl=3600)
def load_excel_sheet(file_bytes: bytes, sheet_name: str) -> pd.DataFrame:
    """Load a specific Excel sheet into a DataFrame."""
    with pd.ExcelFile(io.BytesIO(file_bytes)) as xl:
        return pd.read_excel(xl, sheet_name=sheet_name)


# ==============================================================================
# PART 4: COLUMN MAPPING & AUTO-SUGGESTION
# Pre-cleans headers and suggests subject, ID/name, and category columns.
# ==============================================================================


# Standardize column headers, remove Unnamed: 0, and restore Excel-parsed WklyStudyHours dates.
def preprocess_raw_dataframe(raw_df: pd.DataFrame) -> pd.DataFrame:
    """Clean column names and apply safe initial normalizations before column mapping."""
    df = raw_df.copy()
    # Trim extra spaces from column headers
    df.columns = [str(col).strip() for col in df.columns]
    # Drop index artifact column created by pandas CSV exports (matches clean_data.py)
    if "Unnamed: 0" in df.columns:
        df = df.drop(columns=["Unnamed: 0"])
    # Restore Excel-converted date values in WklyStudyHours back to "5 - 10"
    if "WklyStudyHours" in df.columns:
        df["WklyStudyHours"] = df["WklyStudyHours"].apply(_normalize_study_hours)
    return df


# Return True if a numeric column's name contains a subject/marks keyword or matches one letter + one digit (e.g. G1, G2, G3).
def _looks_like_subject_column(col_name: str) -> bool:
    """Check whether a numeric column name looks like a subject score column."""
    lower_name = col_name.strip().lower()
    # Skip ID, count, and derived summary columns
    if lower_name in DERIVED_OR_NON_SUBJECT_HINTS or lower_name.endswith(("id", "_id")):
        return False
    # Suggest only if column name contains subject/marks keywords or matches G1/G2/G3 pattern
    return any(keyword in lower_name for keyword in SUBJECT_NAME_KEYWORDS) or bool(
        re.fullmatch(r"[a-z]\d", lower_name)
    )


# Return True if a chosen column is an ID, roll, or registration identifier (not a name or word like Paid/Region).
def _is_unique_id_column(col_name: str | None) -> bool:
    """Check whether col_name represents an ID, roll, or registration identifier."""
    if not col_name:
        return False
    name = col_name.strip()
    low = name.lower()
    return (
        bool(re.search(r"(^|[^a-z])(id|roll|reg)([^a-z]|$)", low))
        or name.endswith("ID")
        or low.endswith(("studentid", "rollno", "regno"))
    )


# Auto-suggest subject score columns, optional ID/name column, and category filter columns.
def suggest_column_mapping(
    df: pd.DataFrame, max_marks: float = DEFAULT_MAX_MARKS
) -> dict[str, Any]:
    """Inspect a DataFrame and suggest subject, ID/name, and category columns."""
    # --- Subpart 4A: Detect all numeric-capable columns and suggest subject columns ---
    numeric_cols = [c for c in df.columns if _is_numeric_capable(df[c])]
    if all(col in numeric_cols for col in DEFAULT_SUBJECT_COLUMNS):
        suggested_subjects = list(DEFAULT_SUBJECT_COLUMNS)
    else:
        suggested_subjects = [c for c in numeric_cols if _looks_like_subject_column(c)]

    # --- Subpart 4B: Suggest an optional Student ID or Name column ---
    suggested_id = _find_first_column(df, ID_NAME_CANDIDATES)
    if suggested_id in suggested_subjects:
        suggested_id = None

    # --- Subpart 4C: Suggest text category columns with at most 30 unique values ---
    remaining_cols = [
        c for c in df.columns if c not in suggested_subjects and c != suggested_id
    ]
    if all(c in remaining_cols for c in DEFAULT_CATEGORY_SUGGESTIONS):
        suggested_categories = list(DEFAULT_CATEGORY_SUGGESTIONS)
    else:
        suggested_categories = [
            c
            for c in remaining_cols
            if _is_text_series(df[c]) and df[c].nunique(dropna=True) <= 30
        ]

    return {
        "numeric_options": numeric_cols,
        "subjects": suggested_subjects,
        "id_col": suggested_id,
        "categories": suggested_categories,
    }


# ==============================================================================
# PART 5: DATA CLEANING & SCORE CALCULATIONS
# Cleans messy text/scores, logs Data Quality Report counts, and computes results.
# ==============================================================================


# Clean text, missing markers, duplicates, and out-of-range scores, and compute totals, pass/fail, and grade tiers.
@st.cache_data(show_spinner=False, max_entries=20, ttl=3600)
def clean_and_prepare_data(
    raw_df: pd.DataFrame,
    subject_cols: list[str],
    id_col: str | None = None,
    category_cols: list[str] | None = None,
    max_marks: float = DEFAULT_MAX_MARKS,
    pass_mark: float = DEFAULT_PASS_MARK,
    remove_exact_duplicates: bool = False,
) -> tuple[pd.DataFrame | None, dict[str, int], list[str], list[str]]:
    """Run general data cleaning, build the Data Quality Report, and calculate student metrics."""
    errors: list[str] = []
    warnings: list[str] = []
    report: dict[str, int] = {
        "initial_rows": 0,
        "headers_trimmed": 0,
        "exact_duplicates_found": 0,
        "duplicates_removed": 0,
        "text_trimmed": 0,
        "categories_case_matched": 0,
        "missing_markers_replaced": 0,
        "scores_out_of_range_removed": 0,
        "text_blanks_filled": 0,
        "numeric_blanks_filled": 0,
        "score_blanks_dropped": 0,
        "final_rows": 0,
    }

    # --- Subpart 5A: Validate dataset presence, mapped columns, and mark scale ---
    if raw_df is None or raw_df.empty:
        errors.append("The selected dataset is empty.")
        return None, report, errors, warnings

    report["headers_trimmed"] = sum(
        1 for col in raw_df.columns if str(col) != str(col).strip()
    )
    df = preprocess_raw_dataframe(raw_df)
    report["initial_rows"] = int(len(df))

    if not subject_cols:
        errors.append("Please select at least one subject score column.")
        return None, report, errors, warnings

    missing_cols = [col for col in subject_cols if col not in df.columns]
    if missing_cols:
        found_preview = ", ".join(df.columns[:12])
        if len(df.columns) > 12:
            found_preview += f", ... (+{len(df.columns) - 12} more)"
        errors.append(
            f"Missing required column(s): **{', '.join(missing_cols)}**.\n\n"
            f"Columns found in this file: `{found_preview}`"
        )
        return None, report, errors, warnings

    if max_marks <= 0:
        errors.append("Maximum marks must be greater than 0.")
        return None, report, errors, warnings

    if pass_mark < 0 or pass_mark > max_marks:
        errors.append(f"Pass mark must be between 0 and Maximum marks ({max_marks:g}).")
        return None, report, errors, warnings

    cat_cols = [c for c in (category_cols or []) if c in df.columns and c not in subject_cols]

    # --- Subpart 5B: Trim text whitespace & convert missing markers ("NA", "N/A", "-", "") ---
    for col in df.columns:
        if _is_text_series(df[col]):
            non_null = df[col].notna()
            as_str = df.loc[non_null, col].astype(str)
            stripped = as_str.str.strip()
            report["text_trimmed"] += int((as_str != stripped).sum())
            marker_mask = stripped.str.lower().isin(MISSING_TEXT_MARKERS)
            report["missing_markers_replaced"] += int(marker_mask.sum())
            cleaned_col = df[col].astype("object")
            cleaned_col.loc[non_null] = stripped.where(~marker_mask, pd.NA)
            df[col] = cleaned_col

    # --- Subpart 5C: Merge category case variants using the most frequent spelling ---
    low_card_text_cols = [
        c
        for c in df.columns
        if c not in subject_cols
        and c != id_col
        and _is_text_series(df[c])
        and (c in cat_cols or df[c].nunique(dropna=True) <= 30)
    ]
    for col in low_card_text_cols:
        non_null = df[col].notna()
        if non_null.any():
            vals = df.loc[non_null, col].astype(str)
            lowers = vals.str.lower()
            # value_counts() orders spellings from most frequent to least frequent
            spelling_counts = vals.value_counts()
            canonical_map: dict[str, str] = {}
            for spelling in spelling_counts.index:
                key = str(spelling).lower()
                if key not in canonical_map:
                    canonical_map[key] = str(spelling)
            mapped_vals = lowers.map(canonical_map)
            changed_count = int((vals != mapped_vals).sum())
            if changed_count > 0:
                report["categories_case_matched"] += changed_count
                df[col] = df[col].astype("object")
                df.loc[non_null, col] = mapped_vals

    # --- Subpart 5D: Convert subject columns to numeric and fill non-subject numeric blanks with median ---
    for col in subject_cols:
        before_na = df[col].isna()
        numeric_series = pd.to_numeric(df[col], errors="coerce")
        invalid_text = int((numeric_series.isna() & ~before_na).sum())
        if invalid_text > 0:
            warnings.append(
                f"Column `{col}` had {invalid_text} non-numeric cell(s) treated as missing."
            )
        df[col] = numeric_series

    for col in df.columns:
        if col in subject_cols or col == id_col:
            continue
        if pd.api.types.is_numeric_dtype(df[col]) and not pd.api.types.is_bool_dtype(df[col]):
            blank_mask = df[col].isna()
            blank_count = int(blank_mask.sum())
            if blank_count > 0:
                median_val = df[col].median()
                if pd.notna(median_val):
                    df.loc[blank_mask, col] = median_val
                    report["numeric_blanks_filled"] += blank_count

    # --- Subpart 5E: Fill blanks in ALL non-subject text columns (and optional ID) with "Unknown" ---
    for col in df.columns:
        if col in subject_cols:
            continue
        if _is_text_series(df[col]) or col == id_col:
            blank_mask = df[col].isna()
            blank_count = int(blank_mask.sum())
            if blank_count > 0:
                report["text_blanks_filled"] += blank_count
                df[col] = df[col].astype("object")
                df.loc[blank_mask, col] = "Unknown"

    # --- Subpart 5F: Remove duplicates by chosen ID/roll/reg column; for name/none, only report exact duplicates unless opted in ---
    if _is_unique_id_column(id_col) and id_col in df.columns:
        dup_mask = df.duplicated(subset=[id_col], keep="first") & (
            df[id_col].astype(str) != "Unknown"
        )
        dup_count = int(dup_mask.sum())
        report["exact_duplicates_found"] = dup_count
        if dup_count > 0:
            report["duplicates_removed"] = dup_count
            df = df.loc[~dup_mask].copy()
    else:
        exact_dup_mask = df.duplicated(keep="first")
        exact_dup_count = int(exact_dup_mask.sum())
        report["exact_duplicates_found"] = exact_dup_count
        if remove_exact_duplicates and exact_dup_count > 0:
            report["duplicates_removed"] = exact_dup_count
            df = df.loc[~exact_dup_mask].copy()

    # --- Subpart 5G: Drop rows with blank or non-numeric subject scores ---
    blank_score_mask = df[subject_cols].isna().any(axis=1)
    blank_score_count = int(blank_score_mask.sum())
    if blank_score_count > 0:
        report["score_blanks_dropped"] = blank_score_count
        df = df.loc[~blank_score_mask].copy()

    if df.empty:
        errors.append("No valid numeric student score rows remain after removing blank scores.")
        return None, report, errors, warnings

    # --- Subpart 5G-2: Check for likely wrong Maximum Marks scale before dropping out-of-range rows ---
    valid_scores = df[subject_cols].stack().dropna()
    if not valid_scores.empty:
        highest_observed = float(valid_scores.max())
        p95_score = float(valid_scores.quantile(0.95))
        suggested_scales = [10, 20, 25, 30, 50, 100]
        if highest_observed < 0.6 * float(max_marks):
            nearest_scale = next(
                (s for s in suggested_scales if s >= highest_observed),
                int(round(highest_observed)),
            )
            warnings.append(
                f"Highest score is {highest_observed:g} but Maximum Marks is {max_marks:g}. "
                f"Is your scale {nearest_scale}?"
            )
        elif p95_score < 0.6 * float(max_marks):
            nearest_scale = next(
                (s for s in suggested_scales if s >= p95_score),
                int(round(p95_score)),
            )
            warnings.append(
                f"95% of scores are {p95_score:g} or below (with outliers up to {highest_observed:g}) "
                f"but Maximum Marks is {max_marks:g}. Is your scale {nearest_scale}?"
            )

    # --- Subpart 5H: Flag and drop rows with scores outside 0..max_marks ---
    pre_oor_count = len(df)
    out_of_range_mask = ((df[subject_cols] < 0) | (df[subject_cols] > max_marks)).any(axis=1)
    out_of_range_count = int(out_of_range_mask.sum())
    if out_of_range_count > 0:
        report["scores_out_of_range_removed"] = out_of_range_count
        warnings.append(
            f"Removed {out_of_range_count} row(s) with scores outside 0 to {max_marks:g}."
        )
        if pre_oor_count > 0 and (out_of_range_count / pre_oor_count) > 0.05:
            warnings.append(
                "Many rows were removed because they are above Maximum Marks. Is the scale too low?"
            )
        df = df.loc[~out_of_range_mask].copy()

    if df.empty:
        errors.append(
            f"No student rows remain after removing scores outside 0..{max_marks:g}."
        )
        return None, report, errors, warnings

    # --- Subpart 5I: Compute initial score columns and assign stable 1-based RowID ---
    df = apply_selected_subject_scores(df, subject_cols, max_marks=max_marks, pass_mark=pass_mark)
    df = df.reset_index(drop=True)
    df.insert(0, "RowID", df.index + 1)
    report["final_rows"] = int(len(df))
    return df, report, errors, warnings


# Recompute TotalMarks, AverageScore, Percentage, Result, and GradeTier from the subjects selected in the sidebar.
def apply_selected_subject_scores(
    df: pd.DataFrame,
    selected_subjects: list[str],
    max_marks: float = DEFAULT_MAX_MARKS,
    pass_mark: float = DEFAULT_PASS_MARK,
) -> pd.DataFrame:
    """Calculate TotalMarks, AverageScore, Percentage, Result, and GradeTier for selected_subjects."""
    out = df.copy()
    max_total = len(selected_subjects) * float(max_marks)
    out["TotalMarks"] = out[selected_subjects].sum(axis=1)
    out["AverageScore"] = out[selected_subjects].mean(axis=1)
    out["Percentage"] = (out["TotalMarks"] / max_total) * 100.0
    out["Result"] = (
        (out[selected_subjects] >= pass_mark).all(axis=1).map({True: "Pass", False: "Fail"})
    )
    out["GradeTier"] = out["Percentage"].apply(_compute_grade_tier)
    return out


# ==============================================================================
# PART 6: SUMMARY METRICS & FILE EXPORTS
# Aggregates KPI statistics for filtered students and builds CSV/Excel downloads.
# ==============================================================================


# Calculate the summary numbers (average, highest, lowest, pass rate, and top/bottom subjects) for the filtered rows.
def compute_filtered_metrics(
    df: pd.DataFrame,
    selected_subjects: list[str],
    max_marks: float = DEFAULT_MAX_MARKS,
    pass_mark: float = DEFAULT_PASS_MARK,
) -> dict[str, Any]:
    """Compute summary metrics for the filtered dataset and selected subjects."""
    # Per-student average across the subjects selected in the sidebar
    row_avg = df[selected_subjects].mean(axis=1)
    # Student passes only if every selected subject meets or exceeds pass_mark
    passed_mask = (df[selected_subjects] >= pass_mark).all(axis=1)
    subject_means = df[selected_subjects].mean()

    return {
        "row_avg": row_avg,
        "average": float(row_avg.mean()),
        "highest": float(row_avg.max()),
        "lowest": float(row_avg.min()),
        "max_marks": float(max_marks),
        "pass_mark": float(pass_mark),
        "pass_pct": float(passed_mask.mean() * 100.0),
        "pass_count": int(passed_mask.sum()),
        "total_count": int(len(df)),
        "best_subject": str(subject_means.idxmax()),
        "best_subject_avg": float(subject_means.max()),
        "worst_subject": str(subject_means.idxmin()),
        "worst_subject_avg": float(subject_means.min()),
    }


# Convert the filtered DataFrame into downloadable Excel (.xlsx) bytes.
@st.cache_data(show_spinner=False, max_entries=20, ttl=3600)
def convert_df_to_excel(df: pd.DataFrame) -> bytes:
    """Serialize a DataFrame to an in-memory Excel (.xlsx) file."""
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Analysis_Results")
    return buffer.getvalue()


# Convert the filtered DataFrame into downloadable UTF-8 CSV bytes.
@st.cache_data(show_spinner=False, max_entries=20, ttl=3600)
def convert_df_to_csv(df: pd.DataFrame) -> bytes:
    """Serialize a DataFrame to UTF-8 CSV bytes."""
    return df.to_csv(index=False).encode("utf-8")


# Build a self-contained HTML report with KPI cards, Data Quality Report numbers, and Overview Plotly charts.
def build_html_report(
    source_label: str,
    metrics: dict[str, Any],
    report: dict[str, int],
    selected_subjects: list[str],
    figures: list[go.Figure],
) -> bytes:
    """Render a standalone HTML report embedding plotly.js once and all current Overview figures."""
    max_label = f"{metrics['max_marks']:g}"
    pass_label = f"{metrics['pass_mark']:g}"
    if len(selected_subjects) == 3 and set(selected_subjects) == set(DEFAULT_SUBJECT_COLUMNS):
        subject_rule = f"all 3 subjects >= {pass_label}"
    elif len(selected_subjects) == 1:
        subject_rule = f"{selected_subjects[0]} >= {pass_label}"
    else:
        subject_rule = f"all {len(selected_subjects)} subjects >= {pass_label}"

    kpi_items = [
        ("Average Score", f"{metrics['average']:.2f} / {max_label}", f"Based on {metrics['total_count']:,} students"),
        (
            "Highest student average",
            f"{metrics['highest']:.2f} / {max_label}",
            f"Top subject: {metrics['best_subject']} ({metrics['best_subject_avg']:.2f} / {max_label})",
        ),
        (
            "Lowest student average",
            f"{metrics['lowest']:.2f} / {max_label}",
            f"Lowest subject: {metrics['worst_subject']} ({metrics['worst_subject_avg']:.2f} / {max_label})",
        ),
        (
            "Pass %",
            f"{metrics['pass_pct']:.2f}%",
            f"{metrics['pass_count']:,} of {metrics['total_count']:,} students passed ({subject_rule})",
        ),
    ]
    kpi_html = "".join(
        f'<div class="card"><div class="label">{html.escape(lbl)}</div>'
        f'<div class="value">{html.escape(val)}</div>'
        f'<div class="sub">{html.escape(sub)}</div></div>'
        for lbl, val, sub in kpi_items
    )

    dq_items = [
        ("Initial Rows", f"{report['initial_rows']:,}"),
        ("Final Clean Rows", f"{report['final_rows']:,}"),
        ("Duplicates Removed", f"{report['duplicates_removed']:,}"),
        ("Headers Trimmed", f"{report['headers_trimmed']:,}"),
        ("Text Trimmed", f"{report['text_trimmed']:,}"),
        ("Case-Matched", f"{report['categories_case_matched']:,}"),
        ("Missing Markers Fixed", f"{report['missing_markers_replaced']:,}"),
        ("Text Blanks -> Unknown", f"{report['text_blanks_filled']:,}"),
        ("Numeric Blanks -> Median", f"{report['numeric_blanks_filled']:,}"),
        ("Blank Scores Dropped", f"{report['score_blanks_dropped']:,}"),
        ("Out-of-Range Dropped", f"{report['scores_out_of_range_removed']:,}"),
    ]
    dq_html = "".join(
        f'<div class="dq-item"><span>{html.escape(lbl)}</span><strong>{html.escape(val)}</strong></div>'
        for lbl, val in dq_items
    )

    charts_html = "".join(
        f'<div class="chart-box">{fig.to_html(full_html=False, include_plotlyjs=False)}</div>'
        for fig in figures
    )

    plotly_js = pyo.get_plotlyjs()
    document = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>Student Marks Analysis Report</title>
<script type="text/javascript">{plotly_js}</script>
<style>
  body {{ font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; margin: 24px auto; max-width: 1200px; padding: 0 16px; color: #1f2937; background: #f9fafb; }}
  h1, h2 {{ color: #111827; }}
  .meta {{ color: #4b5563; margin-bottom: 20px; }}
  .kpi-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 16px; margin-bottom: 28px; }}
  .card {{ background: #ffffff; border: 1px solid #e5e7eb; border-radius: 10px; padding: 16px; box-shadow: 0 1px 2px rgba(0,0,0,0.04); }}
  .card .label {{ font-size: 0.85rem; color: #6b7280; }}
  .card .value {{ font-size: 1.6rem; font-weight: 700; margin: 6px 0; }}
  .card .sub {{ font-size: 0.82rem; color: #4b5563; }}
  .dq-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(210px, 1fr)); gap: 10px; margin-bottom: 28px; }}
  .dq-item {{ background: #ffffff; border: 1px solid #e5e7eb; border-radius: 8px; padding: 10px 14px; display: flex; justify-content: space-between; align-items: center; }}
  .chart-box {{ background: #ffffff; border: 1px solid #e5e7eb; border-radius: 10px; padding: 14px; margin-bottom: 20px; }}
</style>
</head>
<body>
  <h1>Student Marks Analysis Report</h1>
  <div class="meta">Source: {html.escape(source_label)} &middot; Subjects: {html.escape(", ".join(selected_subjects))}</div>
  <h2>Summary Metrics</h2>
  <div class="kpi-grid">{kpi_html}</div>
  <h2>Data Quality Report</h2>
  <div class="dq-grid">{dq_html}</div>
  <h2>Overview Charts</h2>
  {charts_html}
</body>
</html>"""
    return document.encode("utf-8")


# ==============================================================================
# PART 7: SIDEBAR & SETUP UI
# Renders file upload, column mapping, Data Quality Report, and sidebar filters.
# ==============================================================================


# Show the sidebar file uploader (CSV or Excel) and load output/cleaned_student.csv (or student_score.csv fallback) by default.
def render_sidebar_upload() -> tuple[bytes | None, str, bool]:
    """Render file upload controls and return (file_bytes, source_label, is_user_upload)."""
    st.sidebar.header("1. Data Source")
    uploaded_file = st.sidebar.file_uploader(
        "Upload Data File (.csv, .xlsx, .xls)",
        type=["csv", "xlsx", "xls"],
        help="Upload any CSV or Excel marks dataset.",
    )
    st.sidebar.caption(
        "Uploaded files are processed in memory and are not saved. "
        "Do not upload files with real personal data."
    )

    if uploaded_file is not None:
        return uploaded_file.getvalue(), uploaded_file.name, True

    # Fall back to output/cleaned_student.csv first, or student_score.csv if cleaned CSV does not exist
    default_path = (
        DEFAULT_CSV
        if DEFAULT_CSV.exists()
        else (FALLBACK_RAW_CSV if FALLBACK_RAW_CSV.exists() else None)
    )
    if default_path is not None:
        display_rel = default_path.relative_to(BASE_DIR).as_posix()
        use_default = st.sidebar.checkbox(
            f"Use default dataset ({display_rel})",
            value=True,
            help="Loads the project dataset automatically when no file is uploaded.",
        )
        if use_default:
            return default_path.read_bytes(), display_rel, False

    return None, "", False


# Show the Column Mapping & Marks Scale controls so the user can pick subjects, ID, categories, max marks, and pass mark.
def render_column_mapping_step(
    raw_df: pd.DataFrame,
    source_id: str,
    expanded_by_default: bool,
) -> tuple[list[str], str | None, list[str], float, float, bool]:
    """Render interactive Column Mapping, Maximum/Pass marks, and duplicate-handling inputs."""
    prepared_preview = preprocess_raw_dataframe(raw_df)
    suggestions = suggest_column_mapping(prepared_preview, max_marks=DEFAULT_MAX_MARKS)
    all_cols = list(prepared_preview.columns)
    numeric_options = suggestions["numeric_options"]
    remove_exact_duplicates = False

    with st.expander("🛠️ Step 1: Column Mapping & Marks Scale", expanded=expanded_by_default):
        if not numeric_options:
            st.error("No numeric score columns were found in this dataset.")
            return [], None, [], DEFAULT_MAX_MARKS, DEFAULT_PASS_MARK, False

        # --- Subpart 7A: Column selectors (Subjects, optional ID/Name, Categories) ---
        map_col1, map_col2, map_col3 = st.columns([1.4, 1, 1.4])

        with map_col1:
            subject_cols = st.multiselect(
                "Subject Score Columns",
                options=numeric_options,
                default=suggestions["subjects"],
                key=f"map_subjects_{source_id}",
                help="Select the numeric columns containing marks.",
            )

        with map_col2:
            id_options = ["(None - auto RowID)"] + all_cols
            default_id_idx = (
                id_options.index(suggestions["id_col"])
                if suggestions["id_col"] in id_options
                else 0
            )
            chosen_id = st.selectbox(
                "Student ID / Name Column (optional)",
                options=id_options,
                index=default_id_idx,
                key=f"map_id_{source_id}",
            )
            id_col = None if chosen_id == "(None - auto RowID)" else chosen_id

        with map_col3:
            cat_options = [c for c in all_cols if c not in subject_cols and c != id_col]
            default_cats = [c for c in suggestions["categories"] if c in cat_options]
            category_cols = st.multiselect(
                "Category Columns (for filtering & comparison)",
                options=cat_options,
                default=default_cats,
                key=f"map_cats_{source_id}",
            )

        # --- Subpart 7B: Grading scale (Max marks & Pass mark) and duplicate toggle ---
        scale_col1, scale_col2, scale_col3 = st.columns([1, 1, 2])
        with scale_col1:
            max_marks = st.number_input(
                "Maximum Marks (per subject)",
                min_value=1.0,
                value=DEFAULT_MAX_MARKS,
                step=5.0,
                key=f"map_max_{source_id}",
            )
        with scale_col2:
            default_pass = round(float(max_marks) * 0.4, 2)
            pass_mark = st.number_input(
                "Pass Mark (per subject)",
                min_value=0.0,
                max_value=float(max_marks),
                value=default_pass,
                step=1.0,
                key=f"map_pass_{source_id}_{max_marks:g}",
            )
        with scale_col3:
            # Deduplicate automatically only for ID/roll/reg columns; for name or None, require opt-in
            if _is_unique_id_column(id_col):
                st.caption(f"Duplicate rows sharing the same `{id_col}` are removed automatically.")
            else:
                remove_exact_duplicates = st.checkbox(
                    "Remove exact duplicate rows",
                    value=False,
                    key=f"map_dedup_{source_id}",
                    help="Exact duplicate rows are kept unless checked.",
                )

    return (
        subject_cols,
        id_col,
        category_cols,
        float(max_marks),
        float(pass_mark),
        remove_exact_duplicates,
    )


# Display the Data Quality Report showing counts for each cleaning step before the dashboard.
def render_data_quality_report(report: dict[str, int]) -> None:
    """Render the Data Quality Report summarizing cleaning actions and row counts."""
    with st.expander("📋 Data Quality Report", expanded=True):
        r1c1, r1c2, r1c3, r1c4, r1c5 = st.columns(5)
        r1c1.metric("Duplicates Removed", f"{report['duplicates_removed']:,}")
        r1c2.metric("Headers Trimmed", f"{report['headers_trimmed']:,}")
        r1c3.metric("Text Trimmed", f"{report['text_trimmed']:,}")
        r1c4.metric("Case-Matched", f"{report['categories_case_matched']:,}")
        r1c5.metric("Missing Markers Fixed", f"{report['missing_markers_replaced']:,}")

        r2c1, r2c2, r2c3, r2c4 = st.columns(4)
        r2c1.metric("Text Blanks -> 'Unknown'", f"{report['text_blanks_filled']:,}")
        r2c2.metric("Numeric Blanks -> Median", f"{report['numeric_blanks_filled']:,}")
        r2c3.metric("Blank Scores Dropped", f"{report['score_blanks_dropped']:,}")
        r2c4.metric("Out-of-Range Dropped", f"{report['scores_out_of_range_removed']:,}")

        dup_note = (
            f" · Exact duplicate rows found (kept): {report['exact_duplicates_found']:,}"
            if report["exact_duplicates_found"] > 0 and report["duplicates_removed"] == 0
            else ""
        )
        st.caption(
            f"Loaded {report['initial_rows']:,} row(s) -> {report['final_rows']:,} clean row(s){dup_note}."
        )


# Build a unique widget key tied to the active dataset and its option list.
def _make_filter_key(source_key: str, name: str, options: list[str]) -> str:
    """Generate a stable widget key scoped to source_key and options."""
    digest = hashlib.md5("|".join(options).encode("utf-8")).hexdigest()[:8]
    return f"flt_{source_key}_{name}_{digest}"


# Show the sidebar filter controls and count how many filtered rows contain "Unknown" in active filter columns.
def render_sidebar_filters(
    df: pd.DataFrame,
    category_cols: list[str],
    mapped_subjects: list[str],
    source_key: str = "default",
) -> tuple[pd.DataFrame, list[str], dict[str, int], int]:
    """Render category and subject filters in the sidebar and return filtered rows and Unknown counts."""
    st.sidebar.header("2. Filters")
    # Build every filter's options from the full cleaned dataframe before applying any filtering
    row_mask = pd.Series(True, index=df.index)
    active_filter_cols: list[str] = []

    # --- Subpart 7C: Primary category filter (e.g. Ethnic Group or Class) ---
    if category_cols:
        primary_cat = category_cols[0]
        primary_label = _get_category_label(primary_cat)
        primary_series = df[primary_cat].fillna("Unknown").astype(str)
        primary_options = sorted(primary_series.unique().tolist())
        selected_primary = st.sidebar.multiselect(
            primary_label,
            options=primary_options,
            default=primary_options,
            key=_make_filter_key(source_key, primary_cat, primary_options),
        )
        if not selected_primary:
            st.sidebar.warning(
                f"No '{primary_label}' value is selected, so no students are shown."
            )
        row_mask = row_mask & primary_series.isin(selected_primary)
        active_filter_cols.append(primary_cat)
    else:
        st.sidebar.info("No category columns selected; showing all students.")

    # --- Subpart 7D: Subject selector ---
    selected_subjects = st.sidebar.multiselect(
        "Subjects",
        options=mapped_subjects,
        default=mapped_subjects,
        key=_make_filter_key(source_key, "Subjects", mapped_subjects),
        help="Select one or more mapped subjects to analyze.",
    )
    if not selected_subjects:
        st.sidebar.warning("No 'Subjects' value is selected, so no students are shown.")

    # --- Subpart 7E: Additional mapped category filters inside collapsible expander ---
    extra_cats = category_cols[1:] if len(category_cols) > 1 else []
    if extra_cats:
        with st.sidebar.expander("Additional Filters", expanded=False):
            for col in extra_cats:
                col_label = _get_category_label(col)
                col_series = df[col].fillna("Unknown").astype(str)
                options = sorted(col_series.unique().tolist())
                chosen = st.multiselect(
                    col_label,
                    options=options,
                    default=options,
                    key=_make_filter_key(source_key, col, options),
                )
                if not chosen:
                    st.sidebar.warning(
                        f"No '{col_label}' value is selected, so no students are shown."
                    )
                row_mask = row_mask & col_series.isin(chosen)
                active_filter_cols.append(col)

    filtered = df.loc[row_mask].copy()

    # --- Subpart 7F: Count rows containing "Unknown" across the active filter columns ---
    unknown_counts: dict[str, int] = {}
    any_unknown_mask = pd.Series(False, index=filtered.index)
    for col in active_filter_cols:
        col_unknown = filtered[col].isna() | (filtered[col].astype(str) == "Unknown")
        cnt = int(col_unknown.sum())
        if cnt > 0:
            unknown_counts[col] = cnt
            any_unknown_mask = any_unknown_mask | col_unknown

    total_unknown_rows = int(any_unknown_mask.sum())
    if unknown_counts:
        details = ", ".join(f"{col}: {cnt:,}" for col, cnt in unknown_counts.items())
        st.sidebar.caption(
            f"Rows with 'Unknown' in active filter columns: {total_unknown_rows:,} ({details})."
        )
    elif active_filter_cols:
        st.sidebar.caption("Rows with 'Unknown' in active filter columns: 0.")

    return filtered, selected_subjects, unknown_counts, total_unknown_rows


# ==============================================================================
# PART 8: MAIN DASHBOARD & TABS
# Renders KPI summary cards, Plotly charts, individual student search, and exports.
# ==============================================================================


# Display the four top summary metric cards with plain captions underneath (no up/down arrows).
def render_metric_cards(
    metrics: dict[str, Any], selected_subjects: list[str]
) -> None:
    """Display the four summary KPI metric cards and captions."""
    col1, col2, col3, col4 = st.columns(4)
    max_label = f"{metrics['max_marks']:g}"
    pass_label = f"{metrics['pass_mark']:g}"

    with col1:
        st.metric(
            "Average Score",
            f"{metrics['average']:.2f} / {max_label}",
            help="Mean score across the selected subject(s).",
        )
        st.caption(f"Based on {metrics['total_count']:,} students")

    with col2:
        st.metric("Highest student average", f"{metrics['highest']:.2f} / {max_label}")
        st.caption(
            f"Top subject: {metrics['best_subject']} ({metrics['best_subject_avg']:.2f} / {max_label})"
        )

    with col3:
        st.metric("Lowest student average", f"{metrics['lowest']:.2f} / {max_label}")
        st.caption(
            f"Lowest subject: {metrics['worst_subject']} ({metrics['worst_subject_avg']:.2f} / {max_label})"
        )

    with col4:
        st.metric("Pass %", f"{metrics['pass_pct']:.2f}%")
        if len(selected_subjects) == 3 and set(selected_subjects) == set(DEFAULT_SUBJECT_COLUMNS):
            subject_rule = f"all 3 subjects >= {pass_label}"
        elif len(selected_subjects) == 1:
            subject_rule = f"{selected_subjects[0]} >= {pass_label}"
        else:
            subject_rule = f"all {len(selected_subjects)} subjects >= {pass_label}"
        st.caption(
            f"{metrics['pass_count']:,} of {metrics['total_count']:,} students passed ({subject_rule})"
        )


# Return the sorted category list for ordered categorical columns like WklyStudyHours and ParentEduc.
def _get_category_order(col_name: str, values: list[str]) -> list[str]:
    """Order categories consistently for WklyStudyHours and ParentEduc."""
    if col_name in CATEGORY_ORDERS:
        preferred = CATEGORY_ORDERS[col_name]
        ordered = [cat for cat in preferred if cat in values]
        extras = sorted(cat for cat in values if cat not in preferred)
        return ordered + extras
    return sorted(values)


# Draw a grouped bar chart comparing average subject marks across one chosen category column.
def render_category_comparison_chart(
    filtered_df: pd.DataFrame,
    cat_col: str,
    selected_subjects: list[str],
    max_marks: float,
) -> go.Figure:
    """Render a grouped bar chart of subject averages broken down by cat_col and return the figure."""
    cleaned_group = filtered_df[cat_col].fillna("Unknown").astype(str)
    grouped_wide = (
        filtered_df.assign(**{cat_col: cleaned_group})
        .groupby(cat_col)[selected_subjects]
        .mean()
    )
    cat_order = _get_category_order(cat_col, grouped_wide.index.astype(str).tolist())
    grouped = (
        grouped_wide.reindex(cat_order)
        .reset_index()
        .melt(id_vars=cat_col, var_name="Subject", value_name="Average Marks")
    )
    fig_group = px.bar(
        grouped,
        x=cat_col,
        y="Average Marks",
        color="Subject",
        barmode="group",
        category_orders={cat_col: cat_order},
        title=f"Performance by {_get_category_label(cat_col)}",
        range_y=[0, max_marks],
    )
    st.plotly_chart(fig_group, width="stretch")
    return fig_group


# Draw the Overview & Charts tab with subject averages, distribution, correlation heatmap, grade tiers, and category charts.
def render_overview_tab(
    filtered_df: pd.DataFrame,
    selected_subjects: list[str],
    row_avg: pd.Series,
    category_cols: list[str],
    max_marks: float,
    pass_mark: float,
    id_col: str | None = None,
    source_key: str = "default",
) -> list[go.Figure]:
    """Render Plotly visualizations built dynamically from mapped columns and return all figures."""
    max_label = f"{max_marks:g}"
    pass_label = f"{pass_mark:g}"
    overview_figures: list[go.Figure] = []

    # --- Subpart 8A: Subject-wise averages bar chart & score distribution chart ---
    chart_col1, chart_col2 = st.columns(2)

    with chart_col1:
        subject_avg_df = filtered_df[selected_subjects].mean().reset_index()
        subject_avg_df.columns = ["Subject", "Average Marks"]

        fig_avg = px.bar(
            subject_avg_df,
            x="Subject",
            y="Average Marks",
            color="Subject",
            text=subject_avg_df["Average Marks"].map(lambda v: f"{v:.2f}"),
            title="Subject-wise Average Marks",
            range_y=[0, max_marks * 1.05],
        )
        fig_avg.update_traces(textposition="outside")
        fig_avg.update_layout(showlegend=False, yaxis_title=f"Average Marks (0–{max_label})")
        st.plotly_chart(fig_avg, width="stretch")
        overview_figures.append(fig_avg)

    with chart_col2:
        dist_mode = st.radio(
            "Distribution View",
            options=["Average Score Histogram", "Subject Score Comparison"],
            horizontal=True,
            key=f"dist_view_radio_{source_key}",
        )
        # Build both distribution figures so the HTML report always includes both
        hist_df = pd.DataFrame({"Score": row_avg})
        fig_dist = px.histogram(
            hist_df,
            x="Score",
            nbins=25,
            title="Marks Distribution (Selected Subjects Average)",
            labels={"Score": f"Average Marks (0–{max_label})"},
        )
        fig_dist.update_layout(xaxis_range=[0, max_marks], yaxis_title="Number of Students")

        melted = filtered_df[selected_subjects].melt(
            var_name="Subject", value_name="Marks"
        )
        fig_box = px.box(
            melted,
            x="Subject",
            y="Marks",
            color="Subject",
            title="Marks Distribution by Subject",
        )
        fig_box.add_hline(
            y=pass_mark,
            line_dash="dash",
            line_color="red",
            annotation_text=f"Pass mark ({pass_label})",
            annotation_position="top right",
        )
        fig_box.update_layout(showlegend=False, yaxis_range=[0, max_marks * 1.05])

        if dist_mode == "Average Score Histogram":
            st.plotly_chart(fig_dist, width="stretch")
        else:
            st.plotly_chart(fig_box, width="stretch")
        overview_figures.extend([fig_dist, fig_box])

    # --- Subpart 8B: Subject correlation heatmap (2+ subjects) & Grade Tier donut ---
    sec_col1, sec_col2 = st.columns(2)
    with sec_col1:
        if len(selected_subjects) >= 2:
            corr = filtered_df[selected_subjects].corr()
            fig_corr = px.imshow(
                corr,
                text_auto=".2f",
                color_continuous_scale="RdBu_r",
                zmin=-1,
                zmax=1,
                title="Subject Correlation Heatmap",
            )
            st.plotly_chart(fig_corr, width="stretch")
            overview_figures.append(fig_corr)
        else:
            st.info("Select 2 or more subject columns to view the subject correlation heatmap.")

    with sec_col2:
        tier_counts = (
            filtered_df["GradeTier"]
            .value_counts()
            .reindex(GRADE_TIER_ORDER, fill_value=0)
            .reset_index()
        )
        tier_counts.columns = ["GradeTier", "Students"]
        fig_tier = px.pie(
            tier_counts,
            names="GradeTier",
            values="Students",
            hole=0.45,
            title="Grade Tier Distribution (% of Max Marks)",
            color="GradeTier",
            color_discrete_map=GRADE_TIER_COLORS,
            category_orders={"GradeTier": GRADE_TIER_ORDER},
        )
        # Keep slices in fixed Excellent -> Good -> Average -> At Risk order
        fig_tier.update_traces(sort=False)
        st.plotly_chart(fig_tier, width="stretch")
        overview_figures.append(fig_tier)

    # --- Subpart 8C: One grouped comparison chart per selected category column ---
    if category_cols:
        st.subheader("Category Comparisons")
        for idx in range(0, len(category_cols), 2):
            pair = category_cols[idx : idx + 2]
            cols = st.columns(2)
            for col_widget, cat_name in zip(cols, pair):
                with col_widget:
                    overview_figures.append(
                        render_category_comparison_chart(
                            filtered_df, cat_name, selected_subjects, max_marks
                        )
                    )

    # --- Subpart 8D: Optional explorer for extra categorical columns (excluding id_col and >30 unique text cols) ---
    extra_cols = [
        c
        for c in filtered_df.columns
        if c not in set(category_cols)
        and c not in set(selected_subjects)
        and c != id_col
        and c not in {"RowID", "TotalMarks", "AverageScore", "Percentage", "Result", "GradeTier"}
        and (
            (_is_text_series(filtered_df[c]) and filtered_df[c].nunique(dropna=True) <= 30)
            or (not _is_text_series(filtered_df[c]) and filtered_df[c].nunique(dropna=True) <= 20)
        )
    ]
    if extra_cols:
        default_extra = 0
        for preferred in ["WklyStudyHours", "ParentEduc"]:
            if preferred in extra_cols:
                default_extra = extra_cols.index(preferred)
                break
        extra_col = st.selectbox(
            "Compare Subject Averages By (Additional Columns)",
            options=extra_cols,
            index=default_extra,
            key="compare_group_select",
        )
        overview_figures.append(
            render_category_comparison_chart(filtered_df, extra_col, selected_subjects, max_marks)
        )

    return overview_figures


# Format a single student row into a readable dropdown label for the search selector.
def _format_student_label(
    display_matches: pd.DataFrame,
    row_id: int,
    id_col: str | None,
    primary_cat: str | None,
    max_marks: float,
) -> str:
    """Build a concise summary label for a student in the search dropdown."""
    row = display_matches.loc[display_matches["RowID"] == row_id].iloc[0]
    parts = [f"Student #{int(row['RowID'])}"]
    if id_col:
        parts.append(str(row[id_col]))
    if primary_cat:
        parts.append(str(row[primary_cat]) if pd.notna(row[primary_cat]) else "Unknown")
    parts.append(f"Avg: {row['AverageScore']:.1f} / {max_marks:g}")
    parts.append(str(row["Result"]))
    return " | ".join(parts)


# Draw the Student Search & Report tab so the user can look up one student and compare their marks to the group.
def render_student_search_tab(
    filtered_df: pd.DataFrame,
    selected_subjects: list[str],
    mapped_subjects: list[str],
    id_col: str | None,
    category_cols: list[str],
    max_marks: float,
    pass_mark: float,
    source_key: str = "default",
) -> None:
    """Render student search and individual student report card."""
    st.subheader("Search Student & View Individual Report")
    primary_cat = category_cols[0] if category_cols else None
    max_label = f"{max_marks:g}"
    pass_label = f"{pass_mark:g}"

    # --- Subpart 8E: Search input & literal (regex=False) student matching ---
    search_digest = hashlib.md5("|".join(mapped_subjects).encode("utf-8")).hexdigest()[:8]
    search_col, select_col = st.columns([1, 2])
    with search_col:
        placeholder = (
            f"Enter RowID or {id_col}..."
            if id_col
            else "Enter RowID (e.g. 1, 42) or keyword..."
        )
        query = st.text_input(
            "Search Student",
            placeholder=placeholder,
            key=f"student_search_{source_key}_{search_digest}",
        ).strip()

    matches = filtered_df
    if query:
        # Check exact RowID match first; otherwise search literally across ID and category fields
        row_match = matches["RowID"].astype(str) == query
        if row_match.any():
            matches = matches[row_match]
        else:
            searchable_cols = [
                c
                for c in ([id_col] + category_cols + ["Result", "GradeTier"])
                if c and c in matches.columns
            ]
            mask = matches["RowID"].astype(str).str.contains(
                query, case=False, na=False, regex=False
            )
            for col in searchable_cols:
                mask = mask | matches[col].fillna("Unknown").astype(str).str.contains(
                    query, case=False, na=False, regex=False
                )
            matches = matches[mask]

    if matches.empty:
        st.warning("No matching students found in the current filter selection.")
        return

    # Cap dropdown options at 200 to keep UI responsive on large datasets
    max_options = 200
    display_matches = matches.head(max_options)

    with select_col:
        selected_row_id = st.selectbox(
            f"Select Student ({len(matches):,} match{'es' if len(matches) != 1 else ''}"
            + (f", showing first {max_options}" if len(matches) > max_options else "")
            + ")",
            options=display_matches["RowID"].tolist(),
            format_func=lambda rid: _format_student_label(
                display_matches, rid, id_col, primary_cat, max_marks
            ),
            key=f"student_selector_{source_key}",
        )

    # --- Subpart 8F: Individual KPI cards, details table, and subject comparison chart ---
    student = filtered_df.loc[filtered_df["RowID"] == selected_row_id].iloc[0]
    active_subjects = selected_subjects if selected_subjects else mapped_subjects
    max_total = len(active_subjects) * max_marks

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Total Marks", f"{student['TotalMarks']:.0f} / {max_total:g}")
    m2.metric("Percentage", f"{student['Percentage']:.2f}%")
    m3.metric("Result", str(student["Result"]))
    m4.metric("Grade Tier", str(student["GradeTier"]))

    rep_col1, rep_col2 = st.columns([1, 1.4])
    with rep_col1:
        st.markdown("#### Student Details")
        detail_cols = [
            c
            for c in (["RowID", id_col] + category_cols + ["WklyStudyHours", "ParentEduc"])
            if c and c in filtered_df.columns
        ]
        detail_cols = list(dict.fromkeys(detail_cols))
        details_df = pd.DataFrame(
            {
                "Field": detail_cols,
                "Value": [
                    "Unknown" if pd.isna(student[c]) else str(student[c])
                    for c in detail_cols
                ],
            }
        )
        st.dataframe(details_df, width="stretch", hide_index=True)

        st.markdown("#### Subject Scores")
        score_rows = []
        for subj in active_subjects:
            val = float(student[subj])
            class_avg = float(filtered_df[subj].mean())
            score_rows.append(
                {
                    "Subject": subj,
                    "Score": val,
                    "Group Avg": round(class_avg, 2),
                    "Status": "Pass" if val >= pass_mark else "Fail",
                }
            )
        st.dataframe(pd.DataFrame(score_rows), width="stretch", hide_index=True)

    with rep_col2:
        st.markdown("#### Student vs. Filtered Group Average")
        subjects_to_plot = active_subjects
        student_vals = [float(student[s]) for s in subjects_to_plot]
        group_vals = [float(filtered_df[s].mean()) for s in subjects_to_plot]

        fig_ind = go.Figure(
            data=[
                go.Bar(
                    name="Student Score",
                    x=subjects_to_plot,
                    y=student_vals,
                    text=[f"{v:.0f}" for v in student_vals],
                    textposition="outside",
                ),
                go.Bar(
                    name="Group Average",
                    x=subjects_to_plot,
                    y=group_vals,
                    text=[f"{v:.1f}" for v in group_vals],
                    textposition="outside",
                ),
            ]
        )
        fig_ind.add_hline(
            y=pass_mark,
            line_dash="dash",
            line_color="red",
            annotation_text=f"Pass mark ({pass_label})",
        )
        fig_ind.update_layout(
            barmode="group",
            yaxis_range=[0, max_marks * 1.08],
            yaxis_title=f"Marks (0–{max_label})",
            title=f"Individual Performance Report — Student #{int(student['RowID'])}",
        )
        st.plotly_chart(fig_ind, width="stretch")


# Draw the Data & Download tab with filtered exports, full cleaned dataset exports, and standalone HTML report export.
def render_export_tab(
    filtered_df: pd.DataFrame,
    full_cleaned_df: pd.DataFrame,
    source_label: str,
    metrics: dict[str, Any],
    report: dict[str, int],
    selected_subjects: list[str],
    overview_figures: list[go.Figure],
) -> None:
    """Render filtered downloads, full cleaned dataset downloads, HTML report download, and preview."""
    # --- Subpart 8G: Filtered results export ---
    st.subheader("Filtered results (current sidebar selection)")
    st.caption(
        f"Filtered records matching the active sidebar filters "
        f"({len(filtered_df):,} of {len(full_cleaned_df):,} rows)."
    )

    # Use deferred lambda callables so export files are built only when clicked
    flt_col1, flt_col2, _ = st.columns([1, 1, 2])
    with flt_col1:
        st.download_button(
            label="Download Filtered Results (CSV)",
            data=lambda: convert_df_to_csv(filtered_df),
            file_name="student_marks_filtered_results.csv",
            mime="text/csv",
            type="primary",
            key="dl_filtered_csv",
        )
    with flt_col2:
        st.download_button(
            label="Download Filtered Results (Excel)",
            data=lambda: convert_df_to_excel(filtered_df),
            file_name="student_marks_filtered_results.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="dl_filtered_xlsx",
        )

    # --- Subpart 8H: Full cleaned dataset export (ignoring sidebar row filters) ---
    st.divider()
    st.subheader("Cleaned dataset (all rows)")
    st.caption(
        f"Full cleaned dataset with TotalMarks, AverageScore, Percentage, Result, and GradeTier "
        f"({len(full_cleaned_df):,} total rows, regardless of sidebar filters)."
    )

    all_col1, all_col2, _ = st.columns([1, 1, 2])
    with all_col1:
        st.download_button(
            label="Download Cleaned Dataset (CSV)",
            data=lambda: convert_df_to_csv(full_cleaned_df),
            file_name="cleaned_student_dataset.csv",
            mime="text/csv",
            key="dl_cleaned_csv",
        )
    with all_col2:
        st.download_button(
            label="Download Cleaned Dataset (Excel)",
            data=lambda: convert_df_to_excel(full_cleaned_df),
            file_name="cleaned_student_dataset.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="dl_cleaned_xlsx",
        )

    # --- Subpart 8I: Self-contained HTML report export ---
    st.divider()
    st.subheader("Full analysis report")
    st.caption(
        f"Self-contained HTML report with KPI cards, Data Quality Report, and all "
        f"{len(overview_figures)} Overview chart(s) for the current filters."
    )
    st.download_button(
        label="Download full report (HTML)",
        data=lambda: build_html_report(
            source_label=source_label,
            metrics=metrics,
            report=report,
            selected_subjects=selected_subjects,
            figures=overview_figures,
        ),
        file_name="student_marks_full_report.html",
        mime="text/html",
        key="dl_full_report_html",
    )

    st.divider()
    st.dataframe(filtered_df.head(500), width="stretch", hide_index=True)


# Wrap a SQLite column name in double quotes so names with spaces or special characters stay valid.
def _quote_sql_ident(name: str) -> str:
    """Safely double-quote a SQLite identifier."""
    return '"' + str(name).replace('"', '""') + '"'


# Build 5 ready-to-run SQL preset queries using guaranteed result columns and mapped category/subject columns.
def build_sql_presets(
    subject_cols: list[str], category_cols: list[str]
) -> dict[str, str]:
    """Generate 5 safe SQLite preset queries tailored to the active dataset columns."""
    cat_col = category_cols[0] if category_cols else "GradeTier"
    q_cat = _quote_sql_ident(cat_col)

    subject_unions = []
    for subj in subject_cols:
        q_subj = _quote_sql_ident(subj)
        lit_subj = subj.replace("'", "''")
        subject_unions.append(
            f"SELECT '{lit_subj}' AS subject, "
            f"ROUND(AVG({q_subj}), 2) AS avg_marks, "
            f"MIN({q_subj}) AS min_marks, "
            f"MAX({q_subj}) AS max_marks "
            f"FROM students"
        )
    subject_avg_sql = "\nUNION ALL\n".join(subject_unions)

    return {
        "Overall summary": (
            'SELECT\n'
            '    COUNT(*) AS total_students,\n'
            '    ROUND(AVG("AverageScore"), 2) AS avg_score,\n'
            '    ROUND(MIN("AverageScore"), 2) AS min_score,\n'
            '    ROUND(MAX("AverageScore"), 2) AS max_score,\n'
            '    ROUND(100.0 * SUM(CASE WHEN "Result" = \'Pass\' THEN 1 ELSE 0 END) / COUNT(*), 2) AS pass_pct\n'
            'FROM students'
        ),
        f"Pass rate by {cat_col}": (
            f'SELECT\n'
            f'    {q_cat},\n'
            f'    COUNT(*) AS students,\n'
            f'    ROUND(AVG("AverageScore"), 2) AS avg_score,\n'
            f'    ROUND(100.0 * SUM(CASE WHEN "Result" = \'Pass\' THEN 1 ELSE 0 END) / COUNT(*), 2) AS pass_pct\n'
            f'FROM students\n'
            f'GROUP BY {q_cat}\n'
            f'ORDER BY avg_score DESC'
        ),
        "Grade tier counts": (
            'SELECT\n'
            '    "GradeTier",\n'
            '    COUNT(*) AS students,\n'
            '    ROUND(100.0 * COUNT(*) / (SELECT COUNT(*) FROM students), 2) AS share_pct,\n'
            '    ROUND(AVG("AverageScore"), 2) AS avg_score\n'
            'FROM students\n'
            'GROUP BY "GradeTier"\n'
            'ORDER BY students DESC'
        ),
        "Top 10 students (RANK)": (
            'SELECT\n'
            '    "RowID",\n'
            '    "TotalMarks",\n'
            '    ROUND("AverageScore", 2) AS avg_score,\n'
            '    ROUND("Percentage", 2) AS pct,\n'
            '    "Result",\n'
            '    "GradeTier",\n'
            '    RANK() OVER (ORDER BY "TotalMarks" DESC, "AverageScore" DESC) AS student_rank\n'
            'FROM students\n'
            'ORDER BY student_rank, "RowID"\n'
            'LIMIT 10'
        ),
        "Average per subject": subject_avg_sql,
    }


# Validate that the custom SQL text is exactly one SELECT or WITH statement with no extra semicolons.
def validate_readonly_sql(sql_text: str) -> tuple[str | None, str | None]:
    """Validate and normalize SQL to a single SELECT/WITH query; return (cleaned_sql, error_msg)."""
    cleaned = (sql_text or "").strip()
    if not cleaned:
        return None, "Please enter a SQL query starting with SELECT or WITH."

    # Strip a single trailing semicolon if present, then reject any other semicolons
    if cleaned.endswith(";"):
        cleaned = cleaned[:-1].rstrip()

    if ";" in cleaned:
        return None, "Only a single SQL statement is allowed; extra semicolons are rejected."

    if not re.match(r"^(SELECT|WITH)\b", cleaned, flags=re.IGNORECASE):
        return None, "Only read-only SELECT or WITH statements are allowed."

    return cleaned, None


# Build or reuse an in-memory SQLite connection in session_state, rebuilding when data or mapping changes.
def get_or_create_sql_connection(df: pd.DataFrame, db_signature: str) -> sqlite3.Connection:
    """Return a cached read-only SQLite connection for df, closing and rebuilding on signature change."""
    conn_key = "sql_explorer_conn"
    sig_key = "sql_explorer_signature"
    existing_conn = st.session_state.get(conn_key)
    if existing_conn is not None and st.session_state.get(sig_key) == db_signature:
        return existing_conn

    if existing_conn is not None:
        try:
            existing_conn.close()
        except sqlite3.Error:
            pass

    conn = sqlite3.connect(":memory:", check_same_thread=False)
    df.to_sql("students", conn, index=False, if_exists="replace")
    conn.execute("PRAGMA query_only = ON;")
    st.session_state[conn_key] = conn
    st.session_state[sig_key] = db_signature
    return conn


# Run a validated read-only SQL query against an in-memory SQLite copy of the full cleaned DataFrame.
def execute_sql_query(
    df: pd.DataFrame,
    sql_text: str,
    timeout_seconds: float = 5.0,
    max_rows: int = 1000,
    conn: sqlite3.Connection | None = None,
) -> tuple[pd.DataFrame | None, bool, str | None]:
    """Execute one SELECT/WITH query in read-only SQLite with 5s timeout and 1000-row cap."""
    cleaned_sql, val_err = validate_readonly_sql(sql_text)
    if val_err or cleaned_sql is None:
        return None, False, val_err

    owns_conn = conn is None
    if owns_conn:
        conn = sqlite3.connect(":memory:")
    try:
        if owns_conn:
            df.to_sql("students", conn, index=False, if_exists="replace")
            conn.execute("PRAGMA query_only = ON;")

        deadline = time.monotonic() + timeout_seconds

        # Abort long-running queries when execution exceeds timeout_seconds.
        def _progress_check() -> int:
            return 1 if time.monotonic() > deadline else 0

        conn.set_progress_handler(_progress_check, 10000)
        cursor = conn.execute(cleaned_sql)
        rows = cursor.fetchmany(max_rows)
        has_more = cursor.fetchone() is not None
        col_names = [desc[0] for desc in (cursor.description or [])]
        return pd.DataFrame(rows, columns=col_names), has_more, None
    except sqlite3.OperationalError as exc:
        if "interrupted" in str(exc).lower():
            return None, False, f"Query aborted: execution exceeded {timeout_seconds:g} seconds."
        return None, False, f"SQL error: {exc}"
    except sqlite3.Error as exc:
        return None, False, f"SQL error: {exc}"
    finally:
        conn.set_progress_handler(None, 0)
        if owns_conn:
            conn.close()


# Draw the SQL Explorer tab with preset queries, custom SQL input, column list, results table, and CSV download.
def render_sql_explorer_tab(
    full_cleaned_df: pd.DataFrame,
    subject_cols: list[str],
    category_cols: list[str],
    source_key: str,
    db_signature: str = "",
) -> None:
    """Render the interactive read-only SQLite SQL Explorer tab over the full cleaned dataset."""
    st.subheader("SQL Explorer (`students` table)")
    st.caption("SQL runs on the full cleaned data and ignores the sidebar filters.")
    st.caption(
        f"Loaded {len(full_cleaned_df):,} rows into read-only SQLite (up to 1,000 rows returned per query)."
    )

    presets = build_sql_presets(subject_cols, category_cols)
    preset_names = list(presets.keys())
    preset_key = f"sql_preset_{source_key}"
    last_preset_key = f"sql_last_preset_{source_key}"
    query_key = f"sql_query_box_{source_key}"

    selected_preset = st.selectbox(
        "Preset Queries",
        options=preset_names,
        index=0,
        key=preset_key,
    )

    # Load the preset text into the editor whenever the user switches presets
    if st.session_state.get(last_preset_key) != selected_preset or query_key not in st.session_state:
        st.session_state[last_preset_key] = selected_preset
        st.session_state[query_key] = presets[selected_preset]

    sql_input = st.text_area(
        "SQL Query (single SELECT or WITH statement)",
        height=170,
        key=query_key,
    )
    st.caption(
        "Available columns in `students`: "
        + ", ".join(_quote_sql_ident(c) for c in full_cleaned_df.columns)
    )

    conn = get_or_create_sql_connection(full_cleaned_df, db_signature or source_key)
    result_df, has_more, err_msg = execute_sql_query(full_cleaned_df, sql_input, conn=conn)
    if err_msg:
        st.error(err_msg)
        return

    if result_df is None:
        return

    row_note = (
        f"Showing first {len(result_df):,} rows (truncated at 1,000-row limit)."
        if has_more
        else f"Returned {len(result_df):,} row(s)."
    )
    st.caption(row_note)
    st.dataframe(result_df, width="stretch", hide_index=True)

    st.download_button(
        label="Download SQL Results (CSV)",
        data=lambda: convert_df_to_csv(result_df),
        file_name="sql_explorer_results.csv",
        mime="text/csv",
        key=f"dl_sql_csv_{source_key}",
    )


# ==============================================================================
# PART 9: APP ENTRYPOINT
# Orchestrates upload, sheet selection, mapping, cleaning, filtering, and tabs.
# ==============================================================================


# Coordinate page setup, upload, column mapping, cleaning report, filters, KPI cards, and tabs.
def main() -> None:
    """Run the Streamlit Student Marks Analysis application."""
    # --- Subpart 9A: Page configuration & header ---
    st.set_page_config(
        page_title="Student Marks Analysis",
        page_icon="📊",
        layout="wide",
    )
    st.title("📊 Student Marks Analysis Dashboard")

    with st.expander("How to use this app", expanded=False):
        st.markdown(
            "1. **Upload or use the default data:** Upload a `.csv`, `.xlsx`, or `.xls` file in the sidebar, "
            "or keep the default dataset selected.\n"
            "2. **Check the column mapping and marks scale:** Confirm the subject score columns, optional ID/name column, "
            "category filter columns, Maximum Marks, and Pass Mark.\n"
            "3. **Read the Data Quality Report:** Check the counts of cleaned blanks, missing markers, duplicates, "
            "and out-of-range scores.\n"
            "4. **Explore the tabs and download results:** Browse the Overview charts, search individual students, "
            "run read-only SQL queries, and download filtered/cleaned datasets or the HTML report."
        )

    # Top-of-sidebar button to clear all active filter selections and rerun cleanly
    if st.sidebar.button("Reset filters", key="reset_filters_btn"):
        for state_key in list(st.session_state.keys()):
            if str(state_key).startswith("flt_"):
                del st.session_state[state_key]
        st.rerun()

    # --- Subpart 9B: Load file bytes from user upload or default cleaned CSV ---
    file_bytes, source_name, is_user_upload = render_sidebar_upload()
    if file_bytes is None:
        st.info("Upload a `.csv`, `.xlsx`, or `.xls` file in the sidebar to begin.")
        st.stop()

    if is_user_upload and len(file_bytes) > MAX_UPLOAD_BYTES:
        size_mb = len(file_bytes) / (1024 * 1024)
        st.error(
            f"Uploaded file `{source_name}` is {size_mb:.1f} MB, which exceeds the 50 MB limit. "
            "Please upload a smaller file."
        )
        st.stop()

    is_csv = source_name.lower().endswith(".csv")
    selected_sheet: str | None = None
    sheet_names: list[str] = []

    if is_csv:
        try:
            raw_df = load_csv_bytes(file_bytes)
        except Exception as exc:
            st.error(f"Could not read the CSV file `{source_name}`: {exc}")
            st.stop()
    else:
        try:
            sheet_names = get_excel_sheet_names(file_bytes)
        except Exception as exc:
            st.error(f"Could not read the Excel file `{source_name}`: {exc}")
            st.stop()

        if not sheet_names:
            st.error(f"The Excel file `{source_name}` contains no sheets.")
            st.stop()

        default_sheet = detect_best_sheet(file_bytes, sheet_names)
        selected_sheet = st.sidebar.selectbox(
            "Excel Sheet",
            options=sheet_names,
            index=sheet_names.index(default_sheet),
        )

        try:
            raw_df = load_excel_sheet(file_bytes, selected_sheet)
        except Exception as exc:
            st.error(f"Failed to load sheet `{selected_sheet}` from `{source_name}`: {exc}")
            st.stop()

    if len(raw_df) > LARGE_ROW_WARNING_THRESHOLD:
        st.warning("Large file: the app may be slow")

    # --- Subpart 9C: Column mapping, general cleaning, and Data Quality Report ---
    source_key = f"{source_name}_{selected_sheet or 'csv'}"
    subject_cols, id_col, category_cols, max_marks, pass_mark, remove_exact_duplicates = (
        render_column_mapping_step(
            raw_df,
            source_id=source_key,
            expanded_by_default=is_user_upload,
        )
    )

    df, report, errors, warnings = clean_and_prepare_data(
        raw_df,
        subject_cols=subject_cols,
        id_col=id_col,
        category_cols=category_cols,
        max_marks=max_marks,
        pass_mark=pass_mark,
        remove_exact_duplicates=remove_exact_duplicates,
    )
    for warning_msg in warnings:
        st.warning(warning_msg)

    if errors or df is None:
        for err_msg in errors:
            st.error(err_msg)
        if len(sheet_names) > 1:
            st.info(
                f"Tip: This workbook has {len(sheet_names)} sheets ({', '.join(sheet_names)}). "
                "Try selecting a different sheet in the sidebar."
            )
        st.stop()

    render_data_quality_report(report)

    # --- Subpart 9D: Sidebar filtering & syncing Result/GradeTier/AverageScore to selected subjects ---
    filtered_df, selected_subjects, unknown_counts, total_unknown_rows = render_sidebar_filters(
        df, category_cols, subject_cols, source_key=source_key
    )

    if not selected_subjects:
        st.warning("Please select at least one subject from the sidebar to view analysis.")
        st.stop()

    if filtered_df.empty:
        st.warning("No student records match the selected filters. Adjust the sidebar filters.")
        st.stop()

    # Recompute TotalMarks, AverageScore, Percentage, Result, and GradeTier from the selected sidebar subjects for filtered results.
    filtered_df = apply_selected_subject_scores(
        filtered_df, selected_subjects, max_marks=max_marks, pass_mark=pass_mark
    )

    # --- Subpart 9E: Source caption, KPI metric cards, and three dashboard tabs ---
    source_desc = (
        f"Source: **{source_name}**"
        if is_csv
        else f"Source: **{source_name}** (Sheet: `{selected_sheet}`)"
    )
    plain_source_label = source_name if is_csv else f"{source_name} (Sheet: {selected_sheet})"
    unknown_note = (
        f" · **{total_unknown_rows:,}** row(s) with `Unknown` in filter columns"
        if unknown_counts
        else ""
    )
    st.caption(
        f"{source_desc} · Showing **{len(filtered_df):,}** of **{len(df):,}** students{unknown_note}"
    )

    metrics = compute_filtered_metrics(
        filtered_df, selected_subjects, max_marks=max_marks, pass_mark=pass_mark
    )
    render_metric_cards(metrics, selected_subjects)

    tab_overview, tab_search, tab_export, tab_sql = st.tabs(
        ["📈 Overview & Charts", "🔍 Student Search & Report", "📥 Data & Download", "🗄️ SQL Explorer"]
    )

    with tab_overview:
        overview_figures = render_overview_tab(
            filtered_df,
            selected_subjects,
            metrics["row_avg"],
            category_cols,
            max_marks=max_marks,
            pass_mark=pass_mark,
            id_col=id_col,
            source_key=source_key,
        )

    with tab_search:
        render_student_search_tab(
            filtered_df,
            selected_subjects,
            subject_cols,
            id_col,
            category_cols,
            max_marks=max_marks,
            pass_mark=pass_mark,
            source_key=source_key,
        )

    with tab_export:
        render_export_tab(
            filtered_df=filtered_df,
            full_cleaned_df=df,
            source_label=plain_source_label,
            metrics=metrics,
            report=report,
            selected_subjects=selected_subjects,
            overview_figures=overview_figures,
        )

    with tab_sql:
        data_hash = hashlib.md5(file_bytes).hexdigest()[:8]
        db_signature = "|".join(
            [
                source_key,
                data_hash,
                ",".join(subject_cols),
                str(id_col),
                ",".join(category_cols),
                f"{max_marks:g}",
                f"{pass_mark:g}",
                str(remove_exact_duplicates),
            ]
        )
        render_sql_explorer_tab(
            full_cleaned_df=df,
            subject_cols=subject_cols,
            category_cols=category_cols,
            source_key=source_key,
            db_signature=db_signature,
        )


if __name__ == "__main__":
    main()
