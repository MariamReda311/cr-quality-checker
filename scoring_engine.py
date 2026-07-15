"""
scoring_engine.py
Content-driven CR quality evaluation pipeline.

Pipeline:
1. Detect CR parameters from document content.
2. Score parameters as PRESENT / PARTIAL / MISSING with evidence.
3. Map parameter scores to quality dimensions.
4. Calculate final quality using literature-informed dimension weights.
"""

from parameter_checker import ParameterChecker
from defect_detector import DefectDetector, compute_defect_penalty
from dimension_scorer import (
    compute_dimension_scores,
    compute_overall_score,
    get_grade,
    build_dimension_weight_table,
)


class CRScoringEngine:
    def __init__(self, parsed_data):
        self.parsed_data = parsed_data

    def evaluate(self) -> dict:
        checker = ParameterChecker(self.parsed_data)
        param_results = checker.run_all()

        dim_scores = compute_dimension_scores(param_results)
        base_score = compute_overall_score(dim_scores)

        # Proposal-aligned NLP defect checks: ambiguity, non-testability,
        # missing acceptance criteria, duplication/similarity, and simple inconsistency.
        defect_results = DefectDetector(self.parsed_data).run_all()
        defect_penalty = compute_defect_penalty(defect_results)
        overall_score = max(0.0, base_score - defect_penalty)
        grade = get_grade(overall_score)
        dimension_weight_table = build_dimension_weight_table(dim_scores)

        breakdown = {}
        for param, (status, score, feedback, evidence) in param_results.items():
            breakdown[param] = {
                "status": status,
                "score": round(float(score) * 100, 1),
                "raw_score": float(score),
                "feedback": feedback,
                "evidence": self._format_evidence(evidence),
            }

        recommendations = self._generate_recommendations(param_results, dim_scores, defect_results)

        comments = self.parsed_data.get("comments", [])
        if comments:
            recommendations.append(
                f"Review traceability risk: {len(comments)} unresolved Word comment(s) detected. Formalize them in a Review Decision Log."
            )

        return {
            "scores": dim_scores,
            "dimension_weight_table": dimension_weight_table,
            "Base Quality Score": round(base_score, 1),
            "Defect Penalty": round(defect_penalty, 1),
            "Total Quality Score": round(overall_score, 1),
            "Grade": grade,
            "breakdown": breakdown,
            "defect_results": defect_results,
            "recommendations": recommendations,
            "scoring_method": "Content-driven dimension-weighted quality scoring",
        }

    @staticmethod
    def _format_evidence(evidence):
        if evidence is None:
            return ""
        if isinstance(evidence, str):
            return evidence[:600]
        if isinstance(evidence, list):
            return str(evidence[:3])[:600]
        if isinstance(evidence, dict):
            return str(evidence)[:600]
        return str(evidence)[:600]

    @staticmethod
    def _generate_recommendations(param_results, dim_scores, defect_results=None):
        recommendations = []

        weak_dimensions = [
            (dim, score) for dim, score in dim_scores.items()
            if score < 70
        ]
        weak_dimensions = sorted(weak_dimensions, key=lambda x: x[1])[:5]

        dimension_messages = {
            "Completeness": "Completeness is weak. Add missing/incomplete CR content such as assumptions, impact assessment, risk assessment, rollback plan, approval, and review decision log.",
            "Clarity / Unambiguity": "Clarity is weak. Rewrite vague change descriptions into specific, measurable, and unambiguous statements.",
            "Traceability": "Traceability is weak. Add requester details, related CR references, project ownership, approval/sign-off, and review decision log.",
            "Verifiability / Testability": "Verifiability is weak. Add measurable acceptance criteria, validation rules, test conditions, and rollback triggers.",
            "Accuracy": "Accuracy is weak. Add correct requester, department, system, current behavior, target behavior, impact, and effort details.",
            "Consistency": "Consistency is weak. Align version history, change type, scope, assumptions, current behavior, and desired behavior.",
            "Precision": "Precision is weak. Add numeric thresholds, exact affected screens/workflows, measurable criteria, and clear effort units.",
        }

        for dim, score in weak_dimensions:
            recommendations.append(dimension_messages.get(dim, f"{dim} is weak ({score:.1f}%). Improve related CR parameters."))

        for param, (status, score, feedback, _) in param_results.items():
            if status == "MISSING":
                recommendations.append(f"Missing evidence for {param}: {feedback}")
            elif status == "PARTIAL" and score < 0.7:
                recommendations.append(f"Improve {param}: {feedback}")

        for defect_name, defect in (defect_results or {}).items():
            status = defect.get("status")
            if status in {"MISSING", "PARTIAL"}:
                recommendations.append(f"NLP defect check - {defect_name}: {defect.get('feedback', '')}")

        # Deduplicate while preserving order
        seen = set()
        unique_recommendations = []
        for rec in recommendations:
            if rec not in seen:
                unique_recommendations.append(rec)
                seen.add(rec)
        return unique_recommendations
