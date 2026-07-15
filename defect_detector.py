"""
defect_detector.py
Lightweight NLP quality-defect checks for CR documents.

The detector is intentionally explainable and dependency-light. It supports the
proposal by adding rule-based ambiguity / testability checks and cosine-style
similarity checks without requiring an external LLM or vector database.
"""

from __future__ import annotations

import math
import re
from collections import Counter
from typing import Any, Dict, List, Tuple

VAGUE_TERMS = {
    "etc", "and/or", "as needed", "as required", "appropriate", "proper", "properly",
    "user friendly", "user-friendly", "fast", "slow", "easy", "simple", "normal",
    "good", "bad", "better", "optimize", "improve", "enhance", "support", "handle",
    "some", "several", "many", "few", "relevant", "suitable", "may", "might",
    "maybe", "if possible", "when applicable", "tbd", "to be decided", "misc",
}

ACCEPTANCE_TERMS = {
    "acceptance", "accepted", "success", "validate", "validation", "verify", "verified",
    "test", "testing", "uat", "criteria", "expected", "threshold", "must", "shall",
    "should", "display", "send", "create", "update", "add", "modify", "calculate",
}

MEASURABLE_PATTERN = re.compile(
    r"\b(\d+|within|between|after|before|equal|greater|less|maximum|minimum|min|max|"
    r"hour|hours|day|days|date|status|count|percentage|threshold|slot|interval)\b",
    re.I,
)

WORD_RE = re.compile(r"[A-Za-z0-9_]+")
SENTENCE_SPLIT_RE = re.compile(r"(?<=[.!?])\s+|\n+|[•●]\s*|\bo\s+(?=[A-Z])")


def _clean(text: Any) -> str:
    text = "" if text is None else str(text)
    return re.sub(r"\s+", " ", text.replace("\xa0", " ")).strip()


def _document_text(parsed_data: Dict[str, Any]) -> str:
    paragraphs = parsed_data.get("paragraphs", []) or []
    table_cells = []
    for table in parsed_data.get("tables", []) or []:
        for row in table.get("rows", []) or []:
            for cell in row:
                if not cell.get("merged"):
                    table_cells.append(cell.get("text", ""))
    return _clean("\n".join([*paragraphs, *table_cells]))


def _sentences(text: str) -> List[str]:
    candidates = [_clean(s) for s in SENTENCE_SPLIT_RE.split(text or "")]
    good = []
    seen = set()
    for s in candidates:
        words = WORD_RE.findall(s)
        if len(words) < 5:
            continue
        key = s.lower()
        if key not in seen:
            good.append(s)
            seen.add(key)
    return good[:400]


def _tokens(text: str) -> Counter:
    words = [w.lower() for w in WORD_RE.findall(text or "") if len(w) > 2]
    return Counter(words)


def _cosine(a: Counter, b: Counter) -> float:
    if not a or not b:
        return 0.0
    common = set(a) & set(b)
    dot = sum(a[w] * b[w] for w in common)
    norm_a = math.sqrt(sum(v * v for v in a.values()))
    norm_b = math.sqrt(sum(v * v for v in b.values()))
    return dot / (norm_a * norm_b) if norm_a and norm_b else 0.0


def _status_from_rate(rate: float, good_below: float, partial_below: float) -> Tuple[str, float]:
    """Lower defect rate is better. Return status and quality score 0-1."""
    if rate <= good_below:
        return "PRESENT", 1.0
    if rate <= partial_below:
        return "PARTIAL", 0.6
    return "MISSING", 0.25


class DefectDetector:
    def __init__(self, parsed_data: Dict[str, Any]):
        self.data = parsed_data or {}
        self.text = _document_text(self.data)
        self.sentences = _sentences(self.text)
        self.header_fields = self.data.get("header_fields", {}) or {}

    def detect_ambiguity(self) -> Dict[str, Any]:
        hits = []
        lower_sentences = [(s, s.lower()) for s in self.sentences]
        for sentence, lower in lower_sentences:
            matched = sorted(term for term in VAGUE_TERMS if term in lower)
            if matched:
                hits.append({"sentence": sentence[:260], "terms": matched[:5]})
        rate = len(hits) / max(len(self.sentences), 1)
        status, score = _status_from_rate(rate, good_below=0.03, partial_below=0.10)
        return {
            "status": status,
            "score": score,
            "count": len(hits),
            "rate": round(rate, 3),
            "feedback": "Vague or ambiguous terms detected." if hits else "No major vague terms detected.",
            "evidence": hits[:8],
        }

    def detect_non_testable(self) -> Dict[str, Any]:
        requirement_like = [
            s for s in self.sentences
            if any(k in s.lower() for k in ["should", "must", "will", "add", "modify", "display", "send", "create", "update", "validate"])
        ]
        weak = []
        for sentence in requirement_like:
            lower = sentence.lower()
            has_action = any(k in lower for k in ACCEPTANCE_TERMS)
            has_measure = bool(MEASURABLE_PATTERN.search(sentence))
            if has_action and not has_measure:
                weak.append(sentence[:260])
        rate = len(weak) / max(len(requirement_like), 1)
        status, score = _status_from_rate(rate, good_below=0.20, partial_below=0.50)
        return {
            "status": status,
            "score": score,
            "count": len(weak),
            "rate": round(rate, 3),
            "feedback": "Some requirement statements are action-based but not measurable/testable." if weak else "Requirement statements look reasonably testable.",
            "evidence": weak[:8],
        }

    def detect_acceptance_criteria(self) -> Dict[str, Any]:
        lower = self.text.lower()
        term_hits = [term for term in ACCEPTANCE_TERMS if term in lower]
        has_uat = "uat" in lower or "acceptance" in lower or "validation" in lower
        has_expected_outputs = any(k in lower for k in ["output", "outputs", "success", "expected", "status", "threshold", "chart", "report"])
        if has_uat and has_expected_outputs:
            status, score = "PRESENT", 1.0
            feedback = "Acceptance/validation evidence and expected outputs are present."
        elif term_hits or has_expected_outputs:
            status, score = "PARTIAL", 0.6
            feedback = "Some validation/output evidence exists, but explicit acceptance criteria should be added."
        else:
            status, score = "MISSING", 0.1
            feedback = "No clear acceptance criteria, validation rules, or expected outputs were detected."
        return {
            "status": status,
            "score": score,
            "count": len(term_hits),
            "rate": None,
            "feedback": feedback,
            "evidence": term_hits[:12],
        }

    def detect_duplication(self) -> Dict[str, Any]:
        vectors = [_tokens(s) for s in self.sentences]
        pairs = []
        for i in range(len(vectors)):
            for j in range(i + 1, min(i + 80, len(vectors))):
                # Skip almost identical short administrative table rows.
                if abs(len(self.sentences[i]) - len(self.sentences[j])) > 180:
                    continue
                sim = _cosine(vectors[i], vectors[j])
                if sim >= 0.86 and self.sentences[i].lower() != self.sentences[j].lower():
                    pairs.append({
                        "similarity": round(sim, 2),
                        "sentence_1": self.sentences[i][:220],
                        "sentence_2": self.sentences[j][:220],
                    })
        rate = len(pairs) / max(len(self.sentences), 1)
        status, score = _status_from_rate(rate, good_below=0.02, partial_below=0.06)
        return {
            "status": status,
            "score": score,
            "count": len(pairs),
            "rate": round(rate, 3),
            "feedback": "Potential duplicated or highly similar requirement statements detected." if pairs else "No major duplication detected.",
            "evidence": pairs[:8],
        }

    def detect_inconsistency(self) -> Dict[str, Any]:
        issues = []
        # Detect conflicting repeated header values when parser captured lists in future versions.
        for field, value in self.header_fields.items():
            if isinstance(value, list):
                unique = sorted({_clean(v) for v in value if _clean(v)})
                if len(unique) > 1:
                    issues.append({"field": field, "values": unique[:5]})
        # Simple contradiction terms.
        lower = self.text.lower()
        contradiction_patterns = [
            ("archived", "not archived"),
            ("opened\\closed", "archived"),
            ("mandatory", "optional"),
            ("must", "may"),
        ]
        for a, b in contradiction_patterns:
            if a in lower and b in lower:
                issues.append({"pattern": f"Both '{a}' and '{b}' appear; review context for possible inconsistency."})
        if not issues:
            return {
                "status": "PRESENT", "score": 1.0, "count": 0, "rate": 0.0,
                "feedback": "No obvious simple inconsistency detected.", "evidence": []
            }
        score = 0.65 if len(issues) <= 2 else 0.35
        status = "PARTIAL" if score >= 0.6 else "MISSING"
        return {
            "status": status,
            "score": score,
            "count": len(issues),
            "rate": None,
            "feedback": "Potential inconsistency indicators detected; review the evidence manually.",
            "evidence": issues[:8],
        }

    def run_all(self) -> Dict[str, Dict[str, Any]]:
        return {
            "Ambiguity / Vague Language": self.detect_ambiguity(),
            "Non-testable Statements": self.detect_non_testable(),
            "Acceptance Criteria Evidence": self.detect_acceptance_criteria(),
            "Duplication / Similarity": self.detect_duplication(),
            "Potential Inconsistency": self.detect_inconsistency(),
        }


def compute_defect_penalty(defects: Dict[str, Dict[str, Any]]) -> float:
    """Return a conservative penalty from 0 to 10 points."""
    weights = {
        "Ambiguity / Vague Language": 2.0,
        "Non-testable Statements": 2.0,
        "Acceptance Criteria Evidence": 2.5,
        "Duplication / Similarity": 1.5,
        "Potential Inconsistency": 2.0,
    }
    penalty = 0.0
    for name, result in (defects or {}).items():
        quality_score = float(result.get("score", 0.0) or 0.0)
        penalty += weights.get(name, 1.0) * (1.0 - quality_score)
    return round(min(10.0, max(0.0, penalty)), 2)
