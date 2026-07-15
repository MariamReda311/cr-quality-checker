"""Utilities for exporting CR quality analysis results."""
from __future__ import annotations

import csv
import io
import json
from typing import Any, Dict


def quality_report_to_csv(report: Dict[str, Any]) -> str:
    """Return a CSV string containing weighted dimensions, parameter evidence, and recommendations."""
    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(["Section", "Name", "Status/Score", "Feedback", "Evidence"])

    writer.writerow([
        "Overall",
        "Dimension-Weighted Quality Score",
        report.get("Total Quality Score", ""),
        report.get("Grade", ""),
        report.get("scoring_method", ""),
    ])

    for row in report.get("dimension_weight_table") or []:
        writer.writerow([
            "Weighted Dimension",
            row.get("Dimension", ""),
            row.get("Score (%)", ""),
            f"Weight: {row.get('Weight (%)', '')}% | Contribution: {row.get('Weighted Contribution', '')}",
            "",
        ])

    for dim, score in (report.get("scores") or {}).items():
        writer.writerow(["Dimension", dim, f"{float(score):.1f}", "", ""])

    for param, details in (report.get("breakdown") or {}).items():
        writer.writerow([
            "Parameter",
            param,
            f"{details.get('status', '')} ({details.get('score', '')}%)",
            details.get("feedback", ""),
            details.get("evidence", ""),
        ])

    for rec in report.get("recommendations") or []:
        writer.writerow(["Recommendation", "", "", rec, ""])

    return output.getvalue()


def quality_report_to_json(report: Dict[str, Any]) -> str:
    """Return a readable JSON string for the quality report."""
    return json.dumps(report, indent=2, ensure_ascii=False)
