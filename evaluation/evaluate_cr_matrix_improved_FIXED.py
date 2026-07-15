"""
Improved CR Quality Checker Evaluation Pipeline
==============================================

Purpose:
- Read the human-labelled evaluation matrix.
- Read all CR DOCX files.
- Generate improved System_Prediction labels using rule-based NLP.
- Compare System_Prediction with Human_Label.
- Calculate accuracy, precision, recall, F1-score, and confusion matrix.
- Generate Excel output and visual charts, including Quality Dimension Scores.

Expected folder structure:
    CR_Quality_Checker/
    ├── evaluation/
    │   ├── evaluate_cr_matrix_improved.py
    │   ├── human_label_matrix.xlsx
    │   ├── CR_Files/
    │   │   ├── CR-2024-100.docx
    │   │   └── ...
    │   └── outputs/

Run from the evaluation folder:
    python evaluate_cr_matrix_improved.py

Or from the main project folder:
    .\venv\Scripts\python.exe evaluation\evaluate_cr_matrix_improved.py
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Dict, List, Optional

import pandas as pd
import matplotlib.pyplot as plt
from matplotlib.colors import LinearSegmentedColormap
from docx import Document
from sklearn.metrics import (
    accuracy_score,
    precision_score,
    recall_score,
    f1_score,
    classification_report,
    confusion_matrix,
    ConfusionMatrixDisplay,
)

# ============================================================
# 0. PATHS AND VISUAL THEME
# ============================================================

BASE_DIR = Path(__file__).resolve().parent
MATRIX_FILE = BASE_DIR / "human_label_matrix.xlsx"
CR_FOLDER = BASE_DIR / "CR_Files"
OUTPUT_DIR = BASE_DIR / "outputs"
OUTPUT_DIR.mkdir(exist_ok=True)

NAVY = "#0B1F3A"
BLUE = "#1F77B4"
LIGHT_BLUE = "#DCEEFF"
TEAL = "#00A6A6"
GOLD = "#365599"
RED = "#462B69"
GRAY = "#DBDDE0"
DARK_GRAY = "#333333"
WHITE = "#FFFFFF"

CR_CMAP = LinearSegmentedColormap.from_list(
    "cr_quality_theme",
    [WHITE, LIGHT_BLUE, TEAL, NAVY]
)

VALID_LABELS = ["Present", "Partial", "Missing"]

CR_PARAMETERS = [
    "CR Unique Identifier",
    "Title / Subject",
    "Requestor Information",
    "Requestor Department",
    "Date Submitted",
    "Version History",
    "Ref. Project Name",
    "Ref. Project Manager",
    "Related CR Reference",
    "Application / System Name",
    "Module Name",
    "Screen / Report Name",
    "Change Type / Category",
    "Current Behavior / State",
    "Desired Behavior / Proposed Change",
    "Assumptions and Constraints",
    "Scope of Work",
    "Detailed Description / Functional Requirements",
    "Impact Assessment",
    "Workload / Effort Estimation",
    "Risk Assessment",
    "Rollback / Backout Plan",
    "Approval and Sign-Off",
    "Review Decision Log",
]

PARAMETER_ALIASES: Dict[str, List[str]] = {
    "CR Unique Identifier": ["cr number", "cr no", "cr name", "pm number", "change request number"],
    "Title / Subject": ["subject", "title", "cr name", "purpose"],
    "Requestor Information": ["requester", "requestor", "requested by", "business owner"],
    "Requestor Department": ["requester department", "request department", "requestor department", "department"],
    "Date Submitted": ["submission date", "submitted date", "date submitted"],
    "Version History": ["version history", "revision history", "document history", "ver #", "version date"],
    "Ref. Project Name": ["ref. project name", "project name", "reference project", "business scope"],
    "Ref. Project Manager": ["ref. project manager", "project manager"],
    "Related CR Reference": ["ref. cr", "related cr", "amendment to", "amendment on", "reference cr"],
    "Application / System Name": ["application name", "system name", "application", "application/system name", "application / system name"],
    "Module Name": ["module name", "module", "component"],
    "Screen / Report Name": ["screen/report name", "screen / report name", "screen name", "report name", "screen", "report"],
    "Change Type / Category": ["change type", "change category"],
    "Current Behavior / State": ["current behavior", "current state", "as-is", "as is", "current situation"],
    "Desired Behavior / Proposed Change": ["desired behavior", "proposed change", "to-be", "to be", "purpose", "introduction"],
    "Assumptions and Constraints": ["assumptions and constraints", "assumptions", "constraints"],
    "Scope of Work": ["scope of work", "scope", "business scope"],
    "Detailed Description / Functional Requirements": [
        "description", "process description", "functional requirements",
        "process flow", "sipoc", "business rules"
    ],
    "Impact Assessment": ["impact assessment", "impacted", "impacts", "affected", "modification applies"],
    "Workload / Effort Estimation": ["cr workload effort", "workload", "effort", "man-days", "man days"],
    "Risk Assessment": ["risk assessment", "risk", "mitigation"],
    "Rollback / Backout Plan": ["rollback", "backout", "back-out", "revert", "fallback", "restore"],
    "Approval and Sign-Off": ["approval", "sign-off", "sign off", "approved by", "authorized by"],
    "Review Decision Log": ["review decision", "decision log", "review log", "accepted", "rejected"],
}

SECTION_HEADERS = [
    "change request", "project summary", "version history", "change main info",
    "introduction", "purpose", "current behavior", "desired behavior",
    "assumptions and constraints", "scope of work", "scope", "business scope",
    "description", "process description", "process flow", "sipoc",
    "impact assessment", "risk assessment", "rollback", "backout",
    "cr workload effort", "workload effort", "approval", "sign-off"
]

CHECK_MARKS = ["✓", "✔", "☑", "√", "x", "X", "■", "☒"]

# Fallback mapping used when the Excel matrix does not contain a Quality_Dimensions column.
PARAMETER_DIMENSIONS: Dict[str, str] = {
    "CR Unique Identifier": "Uniqueness; Validity; Traceability",
    "Title / Subject": "Clarity / Unambiguity; Relevance / Fitness; Precision",
    "Requestor Information": "Accuracy; Traceability; Credibility",
    "Requestor Department": "Traceability; Credibility",
    "Date Submitted": "Timeliness / Currency; Traceability; Accuracy",
    "Version History": "Timeliness / Currency; Traceability; Consistency",
    "Ref. Project Name": "Traceability; Relevance / Fitness; Accuracy",
    "Ref. Project Manager": "Traceability; Credibility; Accuracy",
    "Related CR Reference": "Traceability; Consistency; Relevance / Fitness",
    "Application / System Name": "Accuracy; Relevance / Fitness; Traceability",
    "Module Name": "Accuracy; Relevance / Fitness; Traceability",
    "Screen / Report Name": "Accuracy; Relevance / Fitness; Precision",
    "Change Type / Category": "Clarity / Unambiguity; Accuracy; Relevance / Fitness",
    "Current Behavior / State": "Completeness; Clarity / Unambiguity; Accuracy",
    "Desired Behavior / Proposed Change": "Completeness; Clarity / Unambiguity; Verifiability / Testability",
    "Assumptions and Constraints": "Completeness; Accuracy; Risk Assessment",
    "Scope of Work": "Completeness; Relevance / Fitness; Precision",
    "Detailed Description / Functional Requirements": "Completeness; Clarity / Unambiguity; Verifiability / Testability",
    "Impact Assessment": "Completeness; Accuracy; Relevance / Fitness",
    "Workload / Effort Estimation": "Completeness; Accuracy; Credibility",
    "Risk Assessment": "Completeness; Accuracy; Verifiability / Testability",
    "Rollback / Backout Plan": "Completeness; Verifiability / Testability; Risk Assessment",
    "Approval and Sign-Off": "Credibility; Traceability; Validity",
    "Review Decision Log": "Traceability; Credibility; Consistency",
}

DIMENSION_ORDER = [
    "Completeness",
    "Clarity / Unambiguity",
    "Consistency",
    "Accuracy",
    "Traceability",
    "Verifiability / Testability",
    "Relevance / Fitness",
    "Precision",
    "Validity",
    "Timeliness / Currency",
    "Credibility",
    "Uniqueness",
]


# ============================================================
# 1. DOCX PARSING
# ============================================================

def read_docx_text(path: Path) -> str:
    """Extract paragraphs and tables from a DOCX file."""
    doc = Document(path)
    parts: List[str] = []

    for para in doc.paragraphs:
        text = para.text.strip()
        if text:
            parts.append(text)

    # Read tables. For two-column metadata rows, store as "Field: Value".
    for table in doc.tables:
        for row in table.rows:
            cells = [cell.text.strip().replace("\n", " ") for cell in row.cells]
            if len(cells) >= 2:
                first = cells[0].strip()
                second = cells[1].strip()
                if first:
                    parts.append(f"{first}: {second}")
                parts.append(" | ".join(cells))
            elif len(cells) == 1 and cells[0].strip():
                parts.append(cells[0].strip())

    return "\n".join(parts)


def normalize_text(text: str) -> str:
    text = text.replace("\u00a0", " ")
    text = re.sub(r"[ \t]+", " ", text)
    return text


def extract_cr_id(text: str, file_name: str = "") -> str:
    """
    Extract CR/PM id from text or filename.
    Handles examples such as:
    CR-2024-155WFM
    CR-2025-_222
    CR-2025- 222
    PM-2024-127
    """
    combined = f"{file_name}\n{text}"
    combined_clean = combined.upper().replace("_", "-")
    combined_clean = re.sub(r"\s+", "", combined_clean)

    match = re.search(r"\b(CR|PM)-?(\d{4})-?(\d{2,4})(?!\d)", combined_clean)

    if match:
        prefix, year, number = match.groups()
        return f"{prefix}-{year}-{number}"

    return Path(file_name).stem


def load_and_group_cr_files(cr_folder: Path) -> Dict[str, Dict[str, object]]:
    """Group normal CR files and workload files by the same CR/PM id."""
    grouped: Dict[str, Dict[str, object]] = {}

    for path in cr_folder.rglob("*.docx"):
        # Skip temporary Office files.
        if path.name.startswith("~$"):
            continue

        try:
            text = normalize_text(read_docx_text(path))
        except Exception as exc:
            print(f"Could not read {path.name}: {exc}")
            continue

        cr_id = extract_cr_id(text, path.name)

        if cr_id not in grouped:
            grouped[cr_id] = {"cr_id": cr_id, "file_names": [], "combined_text": ""}

        grouped[cr_id]["file_names"].append(path.name)
        grouped[cr_id]["combined_text"] += "\n\n" + text

    return grouped


# ============================================================
# 2. HELPER DETECTION FUNCTIONS
# ============================================================

def clean_label(value) -> str:
    """Normalize label values to Present / Partial / Missing."""
    if pd.isna(value):
        return ""

    text = str(value).strip().lower()

    if text in {"present", "p", "yes", "1", "true"}:
        return "Present"
    if text in {"partial", "partially present", "partly", "0.5"}:
        return "Partial"
    if text in {"missing", "absent", "no", "0", "false"}:
        return "Missing"

    text = str(value).strip().title()
    return text if text in VALID_LABELS else ""


def contains_any(text: str, keywords: List[str]) -> bool:
    lower = text.lower()
    return any(keyword.lower() in lower for keyword in keywords)


def word_count(text: str) -> int:
    return len(re.findall(r"\b\w+\b", text))


def get_field_value(text: str, field_names: List[str]) -> str:
    """Extract value after a field label."""
    lines = [line.strip() for line in text.splitlines() if line.strip()]

    for line in lines:
        lower_line = line.lower()

        for field in field_names:
            field_lower = field.lower()

            if lower_line.startswith(field_lower):
                value = re.sub(
                    rf"^{re.escape(field)}\s*[:\-]?\s*",
                    "",
                    line,
                    flags=re.IGNORECASE
                ).strip()

                if "|" in value:
                    value = value.split("|")[0].strip()

                if value and value.lower() != field_lower:
                    return value

    return ""


def classify_field_value(text: str, field_names: List[str]) -> str:
    value = get_field_value(text, field_names)

    if not value:
        return "Missing"

    if word_count(value) <= 1:
        return "Partial"

    return "Present"


def extract_section(text: str, aliases: List[str]) -> str:
    lines = [line.strip() for line in text.splitlines()]
    lower_lines = [line.lower() for line in lines]
    start_idx: Optional[int] = None

    for i, lower_line in enumerate(lower_lines):
        if any(alias.lower() in lower_line for alias in aliases):
            start_idx = i
            break

    if start_idx is None:
        return ""

    collected = []
    for j in range(start_idx + 1, len(lines)):
        current = lower_lines[j].strip()

        if j > start_idx + 1 and current in SECTION_HEADERS:
            break

        if j > start_idx + 2 and current in [
            "description",
            "scope of work",
            "version history",
            "change main info",
        ]:
            break

        collected.append(lines[j])

    return "\n".join(collected).strip()


def classify_section(
    text: str,
    aliases: List[str],
    present_words: int = 30,
    partial_words: int = 8
) -> str:
    section = extract_section(text, aliases)

    if not section:
        return "Partial" if contains_any(text, aliases) else "Missing"

    wc = word_count(section)

    if wc >= present_words:
        return "Present"
    if wc >= partial_words:
        return "Partial"
    return "Missing"


# ============================================================
# 3. IMPROVED PARAMETER RULES
# ============================================================

def detect_cr_id(text: str, file_names: List[str]) -> str:
    cr_id = extract_cr_id(text, " ".join(file_names))
    if re.match(r"^(CR|PM)-\d{4}-\d+", cr_id, flags=re.IGNORECASE):
        return "Present"
    return "Missing"


def detect_version_history(text: str) -> str:
    lower = text.lower()
    has_header = "version history" in lower or "revision history" in lower or "ver #" in lower
    has_date = bool(re.search(r"\b\d{1,2}[/-]\d{1,2}[/-]\d{2,4}\b", text))
    has_comments = "draft" in lower or "comments" in lower or "apply business comments" in lower

    if has_header and has_date and has_comments:
        return "Present"
    if has_header:
        return "Partial"
    return "Missing"


def detect_change_type(text: str) -> str:
    lower = text.lower()
    if "change type" not in lower and "change category" not in lower:
        return "Missing"

    change_keywords = [
        "bug",
        "appearance modification",
        "business logic modification",
        "add new fields",
        "add new reports",
        "add new screens",
        "add new modules",
        "integration",
        "other",
    ]

    for line in text.splitlines():
        line_lower = line.lower()
        if any(k in line_lower for k in change_keywords) and any(mark in line for mark in CHECK_MARKS):
            return "Present"

    return "Partial"


def detect_workload_effort(text: str) -> str:
    lower = text.lower()
    has_section = any(
        phrase in lower
        for phrase in ["cr workload effort", "workload effort", "workload", "effort", "man-days", "man days"]
    )
    has_numeric_effort = bool(re.search(r"\b\d+(\.\d+)?\s*(man[- ]?days?|days?)\b", lower))
    has_total = "total" in lower and has_numeric_effort

    if has_section and has_numeric_effort and has_total:
        return "Present"
    if has_section and has_numeric_effort:
        return "Partial"
    if has_section:
        return "Partial"
    return "Missing"


def detect_risk(text: str) -> str:
    lower = text.lower()

    if "risk assessment" in lower or "risk mitigation" in lower:
        return classify_section(text, ["risk assessment", "risk mitigation"], present_words=20, partial_words=5)

    if re.search(r"\brisk\b", lower):
        return "Partial"

    if "assumptions and constraints" in lower or "constraints" in lower:
        return "Partial"

    return "Missing"


def detect_rollback(text: str) -> str:
    lower = text.lower()

    if any(k in lower for k in ["rollback", "backout", "back-out", "revert", "fallback", "restore"]):
        return classify_section(
            text,
            ["rollback", "backout", "back-out", "revert", "fallback", "restore"],
            present_words=20,
            partial_words=5,
        )

    return "Missing"


def detect_approval(text: str) -> str:
    lower = text.lower()

    if any(k in lower for k in ["approval", "sign-off", "sign off", "approved by", "authorized by"]):
        return "Present"

    return "Missing"


def detect_review_decision_log(text: str) -> str:
    lower = text.lower()
    decision_terms = ["review decision", "decision log", "approved", "rejected", "accepted", "deferred", "decision"]

    if any(term in lower for term in decision_terms):
        return "Present"

    return "Missing"


def detect_impact(text: str) -> str:
    lower = text.lower()

    if "impact assessment" in lower:
        return classify_section(text, ["impact assessment"], present_words=25, partial_words=5)

    if any(k in lower for k in ["impacted", "impacts", "affected", "modification applies", "applied to the following"]):
        return "Partial"

    return "Missing"


def predict_parameters_for_text(text: str, file_names: List[str]) -> Dict[str, str]:
    predictions: Dict[str, str] = {}

    metadata_map = {
        "CR Unique Identifier": ["cr number", "cr no", "pm number"],
        "Title / Subject": ["subject", "cr name", "title"],
        "Requestor Information": ["requester", "requestor"],
        "Requestor Department": ["requester department", "request department", "requestor department"],
        "Date Submitted": ["submission date", "submitted date", "date submitted"],
        "Ref. Project Name": ["ref. project name", "project name"],
        "Ref. Project Manager": ["ref. project manager", "project manager"],
        "Application / System Name": ["application name", "system name", "application", "application/system name", "application / system name"],
        "Module Name": ["module name", "module"],
        "Screen / Report Name": ["screen/report name", "screen / report name", "screen name", "report name"],
    }

    for param, aliases in metadata_map.items():
        predictions[param] = classify_field_value(text, aliases)

    predictions["CR Unique Identifier"] = detect_cr_id(text, file_names)
    predictions["Version History"] = detect_version_history(text)
    predictions["Change Type / Category"] = detect_change_type(text)
    predictions["Workload / Effort Estimation"] = detect_workload_effort(text)
    predictions["Risk Assessment"] = detect_risk(text)
    predictions["Rollback / Backout Plan"] = detect_rollback(text)
    predictions["Approval and Sign-Off"] = detect_approval(text)
    predictions["Review Decision Log"] = detect_review_decision_log(text)
    predictions["Impact Assessment"] = detect_impact(text)

    if contains_any(text, PARAMETER_ALIASES["Related CR Reference"]):
        predictions["Related CR Reference"] = "Present"
    elif "amendment" in text.lower() and len(re.findall(r"\b(CR|PM)-\d{4}-\d+\b", text, flags=re.I)) >= 2:
        predictions["Related CR Reference"] = "Partial"
    else:
        predictions["Related CR Reference"] = "Missing"

    predictions["Current Behavior / State"] = classify_section(
        text,
        PARAMETER_ALIASES["Current Behavior / State"],
        present_words=20,
        partial_words=5,
    )
    predictions["Desired Behavior / Proposed Change"] = classify_section(
        text,
        PARAMETER_ALIASES["Desired Behavior / Proposed Change"],
        present_words=20,
        partial_words=5,
    )
    predictions["Assumptions and Constraints"] = classify_section(
        text,
        PARAMETER_ALIASES["Assumptions and Constraints"],
        present_words=15,
        partial_words=5,
    )
    predictions["Scope of Work"] = classify_section(
        text,
        PARAMETER_ALIASES["Scope of Work"],
        present_words=25,
        partial_words=6,
    )
    predictions["Detailed Description / Functional Requirements"] = classify_section(
        text,
        PARAMETER_ALIASES["Detailed Description / Functional Requirements"],
        present_words=40,
        partial_words=10,
    )

    for param in CR_PARAMETERS:
        predictions.setdefault(param, "Missing")

    return predictions


# ============================================================
# 4. MATRIX EVALUATION HELPERS
# ============================================================

def find_column(df: pd.DataFrame, possible_names: List[str]) -> str:
    normalized = {str(c).strip().lower(): c for c in df.columns}

    for name in possible_names:
        key = name.strip().lower()
        if key in normalized:
            return normalized[key]

    raise ValueError(f"Could not find any of these columns: {possible_names}")


def normalize_dimension(dim: str) -> str:
    dim = str(dim).strip()

    mapping = {
        "Clarity": "Clarity / Unambiguity",
        "Unambiguity": "Clarity / Unambiguity",
        "Verifiability": "Verifiability / Testability",
        "Testability": "Verifiability / Testability",
        "Relevance": "Relevance / Fitness",
        "Fitness": "Relevance / Fitness",
        "Timeliness": "Timeliness / Currency",
        "Currency": "Timeliness / Currency",
        "Accountability": "Credibility",
        "Risk Assessment": "Completeness",
    }

    return mapping.get(dim, dim)


def add_quality_dimensions(eval_df: pd.DataFrame, param_col: str, dimension_col: Optional[str]) -> pd.DataFrame:
    """Ensure evaluated rows have a Quality_Dimensions column."""
    df = eval_df.copy()

    if dimension_col is not None and dimension_col in df.columns:
        df["Quality_Dimensions_Final"] = df[dimension_col]
    else:
        df["Quality_Dimensions_Final"] = df[param_col].map(PARAMETER_DIMENSIONS)

    return df


def calculate_quality_dimension_scores(
    eval_df: pd.DataFrame,
    param_col: str,
    dimension_col: Optional[str]
) -> pd.DataFrame:
    """Calculate Figure 4.3 quality dimension scores from system predictions."""
    df = add_quality_dimensions(eval_df, param_col, dimension_col)

    score_map = {"Present": 1.0, "Partial": 0.5, "Missing": 0.0}
    df["System_Score_Numeric"] = df["System_Prediction_Clean"].map(score_map)

    expanded_rows = []

    for _, row in df.dropna(subset=["Quality_Dimensions_Final", "System_Score_Numeric"]).iterrows():
        raw_dims = str(row["Quality_Dimensions_Final"])

        # Supports semicolon or comma separated values.
        dims = re.split(r"[;,]", raw_dims)

        for dim in dims:
            dim = normalize_dimension(dim)
            if dim:
                expanded_rows.append(
                    {
                        "Quality_Dimension": dim,
                        "System_Score": row["System_Score_Numeric"],
                    }
                )

    expanded = pd.DataFrame(expanded_rows)

    if expanded.empty:
        return pd.DataFrame(columns=["Quality_Dimension", "Average_Score_Percent"])

    dimension_scores = (
        expanded.groupby("Quality_Dimension")["System_Score"]
        .mean()
        .mul(100)
        .reindex(DIMENSION_ORDER)
        .dropna()
        .reset_index()
        .rename(columns={"System_Score": "Average_Score_Percent"})
    )

    return dimension_scores


# ============================================================
# 5. VISUAL GENERATION
# ============================================================

def save_confusion_matrix(cm, output_path: Path) -> None:
    fig, ax = plt.subplots(figsize=(9, 7), facecolor=WHITE)

    disp = ConfusionMatrixDisplay(confusion_matrix=cm, display_labels=VALID_LABELS)
    disp.plot(values_format="d", cmap=CR_CMAP, ax=ax, colorbar=True)

    ax.set_title(
        "Confusion Matrix: Human Labels vs System Predictions",
        fontsize=16,
        fontweight="bold",
        color=NAVY,
    )
    ax.set_xlabel("Predicted Label", fontsize=13, color=DARK_GRAY)
    ax.set_ylabel("True Label", fontsize=13, color=DARK_GRAY)

    for text in disp.text_.ravel():
        text.set_color(RED)
        text.set_fontweight("bold")
        text.set_fontsize(13)

    plt.tight_layout()
    plt.savefig(output_path, dpi=300, bbox_inches="tight")
    plt.close()


def save_parameter_accuracy(parameter_accuracy: pd.DataFrame, param_col: str, output_path: Path) -> None:
    fig_height = max(8, len(parameter_accuracy) * 0.35)
    plt.figure(figsize=(12, fig_height))

    bars = plt.barh(
        parameter_accuracy[param_col],
        parameter_accuracy["Accuracy_Percent"],
        color=GOLD,
        edgecolor=NAVY,
    )

    for bar in bars:
        width = bar.get_width()
        plt.text(width + 1, bar.get_y() + bar.get_height() / 2, f"{width:.1f}%", va="center", fontsize=9)

    plt.xlabel("Accuracy (%)", fontsize=12)
    plt.ylabel("CR Parameter", fontsize=12)
    plt.title("Parameter-Level Accuracy", fontsize=15, fontweight="bold")
    plt.xlim(0, 105)
    plt.tight_layout()
    plt.savefig(output_path, dpi=300, bbox_inches="tight")
    plt.close()


def save_document_accuracy(document_accuracy: pd.DataFrame, doc_col: str, output_path: Path) -> None:
    plt.figure(figsize=(16, 7))

    # Short labels make the chart readable.
    doc_labels = document_accuracy[doc_col].astype(str).str.replace(".docx", "", regex=False)
    doc_labels = doc_labels.str.slice(0, 22)

    bars = plt.bar(
        doc_labels,
        document_accuracy["Accuracy_Percent"],
        color=GOLD,
        edgecolor=NAVY,
    )

    plt.xlabel("CR Document", fontsize=12)
    plt.ylabel("Accuracy (%)", fontsize=12)
    plt.title("Document-Level Accuracy", fontsize=15, fontweight="bold")
    plt.xticks(rotation=90, fontsize=8)
    plt.ylim(0, 105)

    for bar in bars:
        height = bar.get_height()
        plt.text(
            bar.get_x() + bar.get_width() / 2,
            height + 1,
            f"{height:.0f}%",
            ha="center",
            va="bottom",
            fontsize=7,
            rotation=90,
        )

    plt.tight_layout()
    plt.savefig(output_path, dpi=300, bbox_inches="tight")
    plt.close()


def save_human_distribution(human_distribution: pd.DataFrame, output_path: Path) -> None:
    plt.figure(figsize=(8, 5))

    bars = plt.bar(
        human_distribution["Human_Label"],
        human_distribution["Count"],
        color=BLUE,
        edgecolor=NAVY,
    )

    for bar in bars:
        height = bar.get_height()
        plt.text(
            bar.get_x() + bar.get_width() / 2,
            height + 5,
            int(height),
            ha="center",
            va="bottom",
            fontsize=11,
            fontweight="bold",
        )

    plt.xlabel("Human Label", fontsize=12)
    plt.ylabel("Count", fontsize=12)
    plt.title("Human Label Distribution", fontsize=15, fontweight="bold")
    plt.tight_layout()
    plt.savefig(output_path, dpi=300, bbox_inches="tight")
    plt.close()


def save_top_missing(top_missing: pd.DataFrame, param_col: str, output_path: Path) -> None:
    fig_height = max(8, len(top_missing) * 0.35)
    plt.figure(figsize=(12, fig_height))

    bars = plt.barh(
        top_missing[param_col],
        top_missing["Missing_Count"],
        color=RED,
        edgecolor=NAVY,
    )

    for bar in bars:
        width = bar.get_width()
        plt.text(width + 0.5, bar.get_y() + bar.get_height() / 2, int(width), va="center", fontsize=9)

    plt.xlabel("Missing Count", fontsize=12)
    plt.ylabel("CR Parameter", fontsize=12)
    plt.title("Most Frequently Missing CR Parameters", fontsize=15, fontweight="bold")
    plt.tight_layout()
    plt.savefig(output_path, dpi=300, bbox_inches="tight")
    plt.close()


def save_quality_dimension_scores(dimension_scores: pd.DataFrame, output_path: Path) -> None:
    if dimension_scores.empty:
        print("Quality Dimension Scores figure was skipped because no dimension data was found.")
        return

    plt.figure(figsize=(12, 7))

    bars = plt.barh(
        dimension_scores["Quality_Dimension"],
        dimension_scores["Average_Score_Percent"],
        color=BLUE,
        edgecolor=NAVY,
    )

    for bar in bars:
        width = bar.get_width()
        plt.text(width + 1, bar.get_y() + bar.get_height() / 2, f"{width:.1f}%", va="center", fontsize=10)

    plt.xlabel("Average Score (%)", fontsize=12)
    plt.ylabel("Quality Dimension", fontsize=12)
    plt.title("Quality Dimension Scores", fontsize=16, fontweight="bold")
    plt.xlim(0, 105)
    plt.gca().invert_yaxis()
    plt.tight_layout()
    plt.savefig(output_path, dpi=300, bbox_inches="tight")
    plt.close()


# ============================================================
# 6. MAIN PIPELINE
# ============================================================

def main() -> None:
    if not MATRIX_FILE.exists():
        raise FileNotFoundError(
            f"Matrix file not found: {MATRIX_FILE}\n"
            "Put your filled matrix in the evaluation folder and name it human_label_matrix.xlsx"
        )

    if not CR_FOLDER.exists():
        raise FileNotFoundError(
            f"CR folder not found: {CR_FOLDER}\n"
            "Create a folder named CR_Files inside evaluation and put the CR DOCX files inside it."
        )

    print("Loading human-labelled matrix...")
    df = pd.read_excel(MATRIX_FILE)

    doc_col = find_column(df, ["Document_Name", "Document Name", "CR Document", "File Name"])
    param_col = find_column(df, ["CR_Parameter", "CR Parameter", "Parameter"])
    human_col = find_column(df, ["Human_Label", "Human Label", "Manual Label"])

    # Optional column. Used for Figure 4.3 if available.
    try:
        dimension_col = find_column(df, ["Quality_Dimensions", "Quality Dimensions", "Dimension", "Dimensions"])
    except ValueError:
        dimension_col = None

    system_col = "System_Prediction"
    if system_col not in df.columns:
        df[system_col] = pd.Series([""] * len(df), dtype="object")
    else:
        df[system_col] = df[system_col].astype("object").fillna("")

    # Fill down document names if Excel used merged cells.
    df[doc_col] = df[doc_col].ffill()

    print("Loading and grouping CR documents...")
    grouped_docs = load_and_group_cr_files(CR_FOLDER)
    print(f"Grouped CR documents found: {len(grouped_docs)}")

    predictions_by_cr: Dict[str, Dict[str, str]] = {}

    for cr_id, item in grouped_docs.items():
        combined_text = str(item["combined_text"])
        file_names = list(item["file_names"])
        predictions_by_cr[cr_id] = predict_parameters_for_text(combined_text, file_names)

    matched_rows = 0
    unmatched_docs = set()

    for idx, row in df.iterrows():
        doc_name = str(row[doc_col])
        param = str(row[param_col]).strip()
        cr_id = extract_cr_id(doc_name, doc_name)

        if cr_id in predictions_by_cr and param in predictions_by_cr[cr_id]:
            df.at[idx, system_col] = predictions_by_cr[cr_id][param]
            matched_rows += 1
        else:
            unmatched_docs.add(doc_name)

    df["Human_Label_Clean"] = df[human_col].apply(clean_label)
    df["System_Prediction_Clean"] = df[system_col].apply(clean_label)

    eval_df = df[
        df["Human_Label_Clean"].isin(VALID_LABELS)
        & df["System_Prediction_Clean"].isin(VALID_LABELS)
    ].copy()

    if eval_df.empty:
        raise ValueError("No matched rows found. Check CR file names and matrix document names.")

    eval_df["Correct"] = eval_df["Human_Label_Clean"] == eval_df["System_Prediction_Clean"]

    y_true = eval_df["Human_Label_Clean"]
    y_pred = eval_df["System_Prediction_Clean"]

    metrics = {
        "Evaluated Rows": len(eval_df),
        "Matched Matrix Rows": matched_rows,
        "Accuracy": accuracy_score(y_true, y_pred),
        "Weighted Precision": precision_score(y_true, y_pred, average="weighted", zero_division=0),
        "Weighted Recall": recall_score(y_true, y_pred, average="weighted", zero_division=0),
        "Weighted F1-score": f1_score(y_true, y_pred, average="weighted", zero_division=0),
        "Macro Precision": precision_score(y_true, y_pred, average="macro", zero_division=0),
        "Macro Recall": recall_score(y_true, y_pred, average="macro", zero_division=0),
        "Macro F1-score": f1_score(y_true, y_pred, average="macro", zero_division=0),
    }

    metrics_df = pd.DataFrame([{"Metric": k, "Value": v} for k, v in metrics.items()])

    class_report_df = pd.DataFrame(
        classification_report(
            y_true,
            y_pred,
            labels=VALID_LABELS,
            output_dict=True,
            zero_division=0,
        )
    ).transpose()

    cm = confusion_matrix(y_true, y_pred, labels=VALID_LABELS)
    cm_df = pd.DataFrame(
        cm,
        index=[f"Actual {x}" for x in VALID_LABELS],
        columns=[f"Predicted {x}" for x in VALID_LABELS],
    )

    parameter_accuracy = (
        eval_df.groupby(param_col)["Correct"]
        .mean()
        .mul(100)
        .reset_index()
        .rename(columns={"Correct": "Accuracy_Percent"})
        .sort_values("Accuracy_Percent", ascending=True)
    )

    document_accuracy = (
        eval_df.groupby(doc_col)["Correct"]
        .mean()
        .mul(100)
        .reset_index()
        .rename(columns={"Correct": "Accuracy_Percent"})
        .sort_values("Accuracy_Percent", ascending=True)
    )

    human_distribution = (
        eval_df["Human_Label_Clean"]
        .value_counts()
        .reindex(VALID_LABELS)
        .fillna(0)
        .reset_index()
    )
    human_distribution.columns = ["Human_Label", "Count"]

    system_status_distribution = (
        eval_df["System_Prediction_Clean"]
        .value_counts()
        .reindex(VALID_LABELS)
        .fillna(0)
        .astype(int)
        .reset_index()
    )

    system_status_distribution.columns = ["System_Status", "Count"]
    top_missing = (
        eval_df[eval_df["Human_Label_Clean"] == "Missing"]
        .groupby(param_col)
        .size()
        .reset_index(name="Missing_Count")
        .sort_values("Missing_Count", ascending=True)
    )

    unmatched_df = pd.DataFrame({"Unmatched_Document": sorted(unmatched_docs)})

    dimension_scores = calculate_quality_dimension_scores(eval_df, param_col, dimension_col)

    output_excel = OUTPUT_DIR / "CR_Matrix_Improved_System_Predictions_and_Accuracy.xlsx"

    with pd.ExcelWriter(output_excel, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Full_Matrix", index=False)
        eval_df.to_excel(writer, sheet_name="Evaluated_Rows", index=False)
        metrics_df.to_excel(writer, sheet_name="Overall_Metrics", index=False)
        class_report_df.to_excel(writer, sheet_name="Class_Report")
        cm_df.to_excel(writer, sheet_name="Confusion_Matrix")
        parameter_accuracy.to_excel(writer, sheet_name="Parameter_Accuracy", index=False)
        document_accuracy.to_excel(writer, sheet_name="Document_Accuracy", index=False)
        human_distribution.to_excel(writer, sheet_name="Human_Label_Distribution", index=False)
        top_missing.to_excel(writer, sheet_name="Top_Missing_Parameters", index=False)
        dimension_scores.to_excel(writer, sheet_name="Quality_Dimension_Scores", index=False)
        unmatched_df.to_excel(writer, sheet_name="Unmatched_Documents", index=False)
        system_status_distribution.to_excel(writer, sheet_name="System_Status_Distribution", index=False)

    save_confusion_matrix(cm, OUTPUT_DIR / "confusion_matrix_improved.png")
    save_parameter_accuracy(parameter_accuracy, param_col, OUTPUT_DIR / "parameter_accuracy_improved.png")
    save_document_accuracy(document_accuracy, doc_col, OUTPUT_DIR / "document_accuracy_improved.png")
    save_human_distribution(human_distribution, OUTPUT_DIR / "human_label_distribution_improved.png")
    save_top_missing(top_missing, param_col, OUTPUT_DIR / "top_missing_parameters_improved.png")
    save_quality_dimension_scores(dimension_scores, OUTPUT_DIR / "quality_dimension_scores_improved.png")
    system_status_distribution.to_excel(writer, sheet_name="System_Status_Distribution", index=False)


    plt.figure(figsize=(8, 6))

    bars = plt.bar(
        system_status_distribution["System_Status"],
        system_status_distribution["Count"],
        color=BLUE,
        edgecolor=NAVY
    )

    plt.xlabel("System Parameter Status")
    plt.ylabel("Count")
    plt.title("Parameter Status Distribution", fontsize=15, fontweight="bold")

    for bar in bars:
        height = bar.get_height()
        plt.text(
            bar.get_x() + bar.get_width() / 2,
            height + 5,
            int(height),
            ha="center",
            va="bottom",
            fontsize=11,
            fontweight="bold"
        )

    plt.tight_layout()
    plt.savefig(OUTPUT_DIR / "parameter_status_distribution_improved.png", dpi=300, bbox_inches="tight")
    plt.close()

    print("\nEvaluation completed successfully.")
    print(metrics_df.to_string(index=False))
    print(f"\nOutput Excel: {output_excel}")
    print(f"Charts saved in: {OUTPUT_DIR}")
    print("\nGenerated charts:")
    print("- confusion_matrix_improved.png")
    print("- parameter_accuracy_improved.png")
    print("- document_accuracy_improved.png")
    print("- human_label_distribution_improved.png")
    print("- top_missing_parameters_improved.png")
    print("- quality_dimension_scores_improved.png")


if __name__ == "__main__":
    main()
