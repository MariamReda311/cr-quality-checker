from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from document_parser import extract_docx_data
from scoring_engine import CRScoringEngine
from dimension_scorer import DIMENSION_WEIGHTS, compute_overall_score



def _evaluate(filename: str):
    parsed = extract_docx_data(str(ROOT / "uploads" / filename))
    assert "error" not in parsed, parsed.get("error")
    return parsed, CRScoringEngine(parsed).evaluate()


def test_dimension_weights_sum_to_one():
    assert round(sum(DIMENSION_WEIGHTS.values()), 2) == 1.00


def test_weighted_score_without_must_have_cap():
    dim_scores = {dimension: 80.0 for dimension in DIMENSION_WEIGHTS}
    score = compute_overall_score(dim_scores)
    assert score == 80.0


def test_low_completeness_affects_final_score_by_weight():
    dim_scores = {dimension: 100.0 for dimension in DIMENSION_WEIGHTS}
    dim_scores["Completeness"] = 0.0
    score = compute_overall_score(dim_scores)
    assert score == 84.0


def test_parser_extracts_header_fields_for_dispatch_score_cr():
    parsed, report = _evaluate("CR-2024-113WFM_use_dispatch_score_in_physical_cases_CR_v.01.docx")
    assert parsed["header_fields"]["CR Number"] == "CR-2024-113"
    assert parsed["header_fields"]["Subject"].startswith("Use dispatch score")
    assert parsed["header_fields"]["Submission Date"] == "13th Feb 2024"
    assert report["breakdown"]["Date Submitted"]["status"] == "PRESENT"
    assert "dimension_weight_table" in report


def test_version_history_is_detected_for_dashboard_cr():
    parsed, report = _evaluate("CR-2024-104WFM_Performance_Dashboard_CR_v0.4.docx")
    assert parsed["header_fields"]["CR Number"] == "CR-2024-105"
    assert report["breakdown"]["Version History"]["status"] == "PRESENT"


def test_workload_effort_is_detected_for_consumed_cables_cr():
    parsed, report = _evaluate("CR-2024-123_FV_Installation_Configurable_Consumed_Cables_Validation_CR.docx")
    assert parsed["header_fields"]["CR Number"] == "CR-2024-123"
    assert report["breakdown"]["Workload / Effort Estimation"]["status"] == "PRESENT"
    assert report["breakdown"]["Ref. Project Manager"]["status"] == "PRESENT"


def test_all_reports_return_required_keys():
    for docx in (ROOT / "uploads").glob("*.docx"):
        parsed = extract_docx_data(str(docx))
        if "error" in parsed:
            continue
        report = CRScoringEngine(parsed).evaluate()
        assert "Total Quality Score" in report
        assert "Grade" in report
        assert "dimension_weight_table" in report
        assert "scoring_method" in report
        assert len(report.get("breakdown", {})) == 24
