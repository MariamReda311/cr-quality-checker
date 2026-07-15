"""
dimension_scorer.py
Content-driven, dimension-weighted CR quality scoring.

The final quality score is NOT capped by Must-Have / Should-Have tiers.
It is calculated from the CR document content through:
parameter evidence -> quality dimension scores -> literature-informed dimension weights.
"""

from typing import Any, Dict, List, Tuple

# ------------------------------------------------------------------
# Mapping: Quality Dimension -> List of CR Parameters
# Based on the quality-dimension table in CR_Quality_Parameters_v2.docx.
# ------------------------------------------------------------------
DIMENSION_PARAM_MAP = {
    "Accuracy": [
        "Requestor Information", "Requestor Department", "Date Submitted",
        "Version History", "Ref. Project Name", "Ref. Project Manager",
        "Application / System Name", "Module Name", "Screen / Report Name",
        "Current Behavior / State", "Desired Behavior / Proposed Change",
        "Assumptions and Constraints", "Detailed Description / Functional Requirements",
        "Workload / Effort Estimation", "Impact Assessment"
    ],
    "Completeness": [
        "Requestor Information", "Requestor Department", "Version History",
        "Related CR Reference", "Screen / Report Name", "Change Type / Category",
        "Current Behavior / State", "Desired Behavior / Proposed Change",
        "Assumptions and Constraints", "Scope of Work",
        "Detailed Description / Functional Requirements",
        "Workload / Effort Estimation", "Impact Assessment", "Risk Assessment",
        "Rollback / Backout Plan"
    ],
    "Consistency": [
        "Version History", "Ref. Project Name", "Related CR Reference",
        "Application / System Name", "Module Name", "Change Type / Category",
        "Current Behavior / State", "Desired Behavior / Proposed Change",
        "Assumptions and Constraints", "Scope of Work",
        "Detailed Description / Functional Requirements", "Review Decision Log"
    ],
    "Timeliness / Currency": [
        "Date Submitted", "Version History", "Current Behavior / State",
        "Workload / Effort Estimation", "Review Decision Log"
    ],
    "Uniqueness": ["CR Unique Identifier"],
    "Clarity / Unambiguity": [
        "Title / Subject", "Application / System Name", "Module Name",
        "Screen / Report Name", "Change Type / Category", "Current Behavior / State",
        "Desired Behavior / Proposed Change", "Assumptions and Constraints",
        "Scope of Work", "Detailed Description / Functional Requirements"
    ],
    "Verifiability / Testability": [
        "Desired Behavior / Proposed Change", "Detailed Description / Functional Requirements",
        "Rollback / Backout Plan"
    ],
    "Traceability": [
        "CR Unique Identifier", "Requestor Information", "Requestor Department",
        "Date Submitted", "Version History", "Ref. Project Name", "Ref. Project Manager",
        "Related CR Reference", "Application / System Name", "Module Name",
        "Screen / Report Name", "Scope of Work",
        "Detailed Description / Functional Requirements", "Approval and Sign-Off",
        "Review Decision Log"
    ],
    "Relevance / Fitness for Use": [
        "Title / Subject", "Requestor Department", "Ref. Project Name",
        "Change Type / Category", "Current Behavior / State", "Desired Behavior / Proposed Change",
        "Assumptions and Constraints", "Scope of Work",
        "Detailed Description / Functional Requirements", "Workload / Effort Estimation",
        "Impact Assessment"
    ],
    "Validity": [
        "CR Unique Identifier", "Application / System Name", "Module Name",
        "Screen / Report Name", "Change Type / Category"
    ],
    "Credibility": [
        "Requestor Information", "Ref. Project Manager", "Current Behavior / State",
        "Workload / Effort Estimation", "Review Decision Log"
    ],
    "Precision": [
        "Title / Subject", "Current Behavior / State", "Desired Behavior / Proposed Change",
        "Scope of Work", "Detailed Description / Functional Requirements",
        "Workload / Effort Estimation"
    ]
}

# ------------------------------------------------------------------
# Literature-informed weights for total quality impact.
# Higher weights are assigned to dimensions repeatedly emphasized in
# requirements/document-quality literature: completeness, clarity,
# consistency, accuracy/correctness, traceability, and verifiability.
# Weights sum to 1.00.
# ------------------------------------------------------------------
DIMENSION_WEIGHTS = {
    "Completeness": 0.16,
    "Clarity / Unambiguity": 0.14,
    "Consistency": 0.12,
    "Accuracy": 0.12,
    "Traceability": 0.10,
    "Verifiability / Testability": 0.09,
    "Relevance / Fitness for Use": 0.08,
    "Precision": 0.06,
    "Validity": 0.04,
    "Timeliness / Currency": 0.04,
    "Credibility": 0.03,
    "Uniqueness": 0.02,
}


def _unpack_score(result: Any) -> float:
    """Support both tuple results and dict results."""
    if isinstance(result, dict):
        return float(result.get("score", 0.0) or 0.0)
    if isinstance(result, (tuple, list)) and len(result) >= 2:
        return float(result[1] or 0.0)
    return 0.0


def compute_dimension_scores(param_results: Dict[str, Tuple[str, float, str, Any]]) -> Dict[str, float]:
    """
    Calculate each quality dimension from the CR parameters mapped to it.

    Parameter scores are expected on a 0-1 scale:
    PRESENT=1.0, PARTIAL=0.1-0.9, MISSING=0.0.
    Returned dimension scores are percentages (0-100).
    """
    dim_scores: Dict[str, float] = {}
    for dim, params in DIMENSION_PARAM_MAP.items():
        scores = [_unpack_score(param_results[p]) for p in params if p in param_results]
        dim_scores[dim] = round((sum(scores) / len(scores)) * 100, 2) if scores else 0.0
    return dim_scores


def compute_overall_score(dim_scores: Dict[str, float]) -> float:
    """
    Final quality score = sum(Dimension Score * Dimension Weight).
    No Must-Have cap and no simple average are applied.
    """
    if not dim_scores:
        return 0.0

    total = 0.0
    for dim, weight in DIMENSION_WEIGHTS.items():
        total += float(dim_scores.get(dim, 0.0) or 0.0) * weight
    return round(total, 2)


def build_dimension_weight_table(dim_scores: Dict[str, float]) -> List[Dict[str, float]]:
    """Build rows for UI/export with weight, score, and weighted contribution."""
    rows: List[Dict[str, float]] = []
    for dim, weight in DIMENSION_WEIGHTS.items():
        score = float(dim_scores.get(dim, 0.0) or 0.0)
        rows.append({
            "Dimension": dim,
            "Weight (%)": round(weight * 100, 2),
            "Score (%)": round(score, 2),
            "Weighted Contribution": round(score * weight, 2),
        })
    return rows


def get_grade(overall_score: float) -> str:
    """Business-friendly quality decision label."""
    if overall_score >= 85:
        return "Excellent"
    if overall_score >= 75:
        return "Good"
    if overall_score >= 60:
        return "Average"
    return "Needs Improvement"
