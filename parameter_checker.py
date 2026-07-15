"""
parameter_checker.py
Robust CR quality parameter checker for the 24 parameters in
CR_Quality_Parameters_v2.docx.

Each check returns: (status, score, feedback, evidence)
Status values: PRESENT, PARTIAL, MISSING
"""

import re
from typing import Any, Dict, List, Tuple

try:
    import spacy  # optional dependency
    try:
        nlp = spacy.load("en_core_web_sm")
    except Exception:
        nlp = None
except Exception:
    nlp = None


DATE_RE = re.compile(
    r"(" 
    r"\b\d{1,2}(?:st|nd|rd|th)?\s+[A-Za-z]{3,9}\s+\d{4}\b|"  # 13th Feb 2024
    r"\b\d{1,2}[-/]\d{1,2}[-/]\d{2,4}\b|"                  # 07-05-2024
    r"\b\d{4}[-/]\d{1,2}[-/]\d{1,2}\b"                     # 2024-05-07
    r")",
    re.I,
)

ARABIC_RE = re.compile(r"[\u0600-\u06FF]")


FIELD_SYNONYMS = {
    "current_behavior": [
        "current behavior", "current state", "existing behavior", "as-is",
        "before change", "current process", "problem statement", "currently",
        "fixed value", "old behavior", "old process"
    ],
    "desired_behavior": [
        "desired behavior", "proposed change", "to-be", "after change",
        "required change", "need to change", "modify", "update", "add",
        "will be", "should be", "configurable", "validate", "validation",
        "use dispatch score", "maximum allowed"
    ],
    "impact_assessment": [
        "impact", "impacted workflows", "affected workflows", "affected modules",
        "affected systems", "applied on", "downstream systems", "business impact",
        "quality impact", "schedule impact", "budget impact", "resource impact",
        "work orders", "workflows includes"
    ],
    "risk_assessment": [
        "risk", "probability", "likelihood", "mitigation", "dependency",
        "issue", "failure", "constraint", "limitation"
    ],
    "rollback_plan": [
        "rollback", "backout", "revert", "undo", "fallback",
        "reversal plan", "restore", "back-out"
    ],
    "approval_signoff": [
        "approval", "sign-off", "sign off", "approved by", "reviewed by",
        "cab", "approval date", "signed", "authorized", "accepted by"
    ],
    "workload_effort": [
        "workload", "effort", "man-days", "man days", "man￾days",
        "person-days", "hours", "development phase", "delivery phase",
        "uat activities", "business analysis phase"
    ],
}


def _clean(text: Any) -> str:
    text = "" if text is None else str(text)
    text = text.replace("\xa0", " ")
    return re.sub(r"\s+", " ", text).strip()


def _word_count(text: str) -> int:
    return len(re.findall(r"[\w\u0600-\u06FF]+", text or ""))


class ParameterChecker:
    def __init__(self, parsed_data: Dict[str, Any]):
        self.data = parsed_data or {}
        self.header_fields = self.data.get("header_fields", {}) or {}
        self.sections = self.data.get("sections", {}) or {}
        self.tables = self.data.get("tables", []) or []
        self.comments = self.data.get("comments", []) or []
        self.metadata = self.data.get("metadata", {}) or {}
        self.change_types = self.data.get("change_types", []) or []
        paragraphs = self.data.get("paragraphs", []) or []
        table_cells = [
            cell.get("text", "")
            for table in self.tables
            for row in table.get("rows", [])
            for cell in row
            if not cell.get("merged")
        ]
        self.full_text = _clean("\n".join(paragraphs + table_cells))
        self.full_text_lower = self.full_text.lower()

    # ------------------------ helpers ------------------------
    def _find_in_header_fields(self, keys: List[str]) -> str:
        lower_to_key = {k.lower().strip(): k for k in self.header_fields}
        for key in keys:
            real_key = lower_to_key.get(key.lower().strip())
            if real_key:
                value = _clean(self.header_fields.get(real_key, ""))
                if value:
                    return value
        return ""

    def _find_in_sections(self, keywords: List[str]) -> str:
        for heading, paras in self.sections.items():
            if any(kw.lower() in heading.lower() for kw in keywords):
                return _clean(" ".join(paras))
        return ""

    def _section_or_fulltext(self, section_keywords: List[str], fallback_keywords: List[str], window: int = 700) -> str:
        text = self._find_in_sections(section_keywords)
        if text:
            return text
        # fallback: get a window around the first keyword in full document text
        lower = self.full_text_lower
        for kw in fallback_keywords:
            idx = lower.find(kw.lower())
            if idx >= 0:
                start = max(0, idx - 100)
                end = min(len(self.full_text), idx + window)
                return _clean(self.full_text[start:end])
        return ""

    def _find_by_synonyms(self, synonym_key: str, window: int = 900) -> str:
        """Find evidence using flexible, content-driven synonyms instead of exact headings only."""
        keywords = FIELD_SYNONYMS.get(synonym_key, [])
        return self._section_or_fulltext(keywords, keywords, window=window)

    def _table_texts(self) -> List[str]:
        texts = []
        for table in self.tables:
            row_texts = []
            for row in table.get("rows", []):
                row_texts.append(" | ".join(_clean(cell.get("text", "")) for cell in row if not cell.get("merged")))
            texts.append("\n".join(row_texts))
        return texts

    def _find_table_containing(self, keywords: List[str]) -> Tuple[str, Any]:
        for table in self.tables:
            text = "\n".join(
                " | ".join(_clean(cell.get("text", "")) for cell in row if not cell.get("merged"))
                for row in table.get("rows", [])
            )
            lower = text.lower()
            if any(k.lower() in lower for k in keywords):
                return text, table
        return "", None

    def _has_meaningful_value(self, value: str) -> bool:
        return bool(value and value.lower() not in {"n/a", "na", "none", "tbd", "-"})

    # ------------------------ checks ------------------------
    def check_cr_unique_id(self) -> Tuple[str, float, str, Any]:
        value = self._find_in_header_fields(["CR Number", "CR No", "CR ID"])
        if not value:
            m = re.search(r"\bCR-\d{4}-\d+\b", self.full_text, re.I)
            value = m.group(0) if m else ""
        if not value:
            return "MISSING", 0.0, "No CR identifier found.", None
        if re.search(r"\bCR-\d{4}-\d+\b", value, re.I):
            return "PRESENT", 1.0, f"Valid CR identifier found: {value}.", value
        return "PARTIAL", 0.5, f"CR identifier is present but does not follow CR-YYYY-NN format: {value}.", value

    def check_title_subject(self) -> Tuple[str, float, str, Any]:
        value = self._find_in_header_fields(["Subject", "Title"])
        if not value:
            return "MISSING", 0.0, "No title/subject found.", None
        vague_words = {"etc", "change", "update", "modify", "enhancement"}
        words = re.findall(r"[A-Za-z\u0600-\u06FF]+", value)
        vague_only = len(words) <= 3 and any(w.lower() in vague_words for w in words)
        if len(words) >= 4 and not vague_only:
            return "PRESENT", 1.0, f"Specific subject found: {value}.", value
        return "PARTIAL", 0.5, f"Subject exists but should be more specific: {value}.", value

    def check_requestor_info(self) -> Tuple[str, float, str, Any]:
        value = self._find_in_header_fields(["Requester", "Requestor", "Requested by"])
        if not value:
            return "MISSING", 0.0, "No requester/requestor value found.", None
        if len(value) <= 2 or re.fullmatch(r"[A-Z.]+", value):
            return "PARTIAL", 0.4, f"Requester appears anonymous or initials-only: {value}.", value
        # Team names are traceable but less precise than named persons.
        if "team" in value.lower() or "department" in value.lower():
            return "PARTIAL", 0.7, f"Requester is a role/team, not a named person: {value}.", value
        if len(value.split()) >= 2 or ARABIC_RE.search(value):
            return "PRESENT", 1.0, f"Identifiable requester found: {value}.", value
        return "PARTIAL", 0.6, f"Requester value exists but is not a full identifiable name: {value}.", value

    def check_requestor_dept(self) -> Tuple[str, float, str, Any]:
        value = self._find_in_header_fields(["Requester Department", "Requestor Department", "Requestor Dept", "Department"])
        if not value:
            return "MISSING", 0.0, "No requester department specified.", None
        if len(value) >= 2:
            return "PRESENT", 1.0, f"Requester department found: {value}.", value
        return "PARTIAL", 0.5, f"Requester department exists but is too short: {value}.", value

    def check_date_submitted(self) -> Tuple[str, float, str, Any]:
        value = self._find_in_header_fields(["Submission Date", "Date Submitted", "Date"])
        if not value:
            return "MISSING", 0.0, "No submission date found.", None
        if DATE_RE.search(value):
            return "PRESENT", 1.0, f"Submission date found: {value}.", value
        return "PARTIAL", 0.5, f"Date exists but format is not standard: {value}.", value

    def check_version_history(self) -> Tuple[str, float, str, Any]:
        for table in self.tables:
            rows = table.get("rows", [])
            if not rows:
                continue
            table_text = " ".join(cell.get("text", "") for row in rows for cell in row).lower()
            header = " ".join(cell.get("text", "") for cell in rows[0]).lower()
            has_header = any(k in header for k in ["ver", "version", "revision", "performed by", "reviewed by", "comments"])
            has_dates = bool(DATE_RE.search(table_text))
            has_version_numbers = bool(re.search(r"\b0\.\d+\b|\bv\d", table_text))
            if has_header and (has_dates or has_version_numbers):
                entries = max(0, len(rows) - 1)
                return "PRESENT", 1.0, f"Version history table detected with {entries} row(s).", table
        section = self._find_in_sections(["version history", "change log"])
        if section:
            return "PARTIAL", 0.6, "Version history heading exists, but a structured table was not detected.", section[:250]
        return "MISSING", 0.0, "No version history/change log found.", None

    def check_ref_project_name(self) -> Tuple[str, float, str, Any]:
        value = self._find_in_header_fields(["Ref. Project Name", "Project Name"])
        if not value:
            return "MISSING", 0.0, "No reference project name found.", None
        return "PRESENT", 1.0, f"Reference project found: {value}.", value

    def check_ref_project_manager(self) -> Tuple[str, float, str, Any]:
        value = self._find_in_header_fields(["Ref. Project Manager", "Project Manager"])
        if not value:
            return "MISSING", 0.0, "No reference project manager found.", None
        if len(value.split()) >= 2 or ARABIC_RE.search(value):
            return "PRESENT", 1.0, f"Reference project manager found: {value}.", value
        return "PARTIAL", 0.5, f"Project manager value exists but is not a full name: {value}.", value

    def check_related_cr_ref(self) -> Tuple[str, float, str, Any]:
        value = self._find_in_header_fields(["Ref. CR", "Related CR"])
        if not value:
            return "MISSING", 0.0, "No related CR reference found.", None
        if re.search(r"\bCR-\d{4}-\d+\b", value, re.I):
            return "PRESENT", 1.0, f"Related CR reference found: {value}.", value
        return "PARTIAL", 0.5, f"Related reference exists but not in standard CR format: {value}.", value

    def check_application_system_name(self) -> Tuple[str, float, str, Any]:
        value = self._find_in_header_fields(["Application Name", "System Name", "Application"])
        if not value:
            # common WFM CR files may state Application Name: WFM in body text
            m = re.search(r"Application\s*Name\s*[:\-]?\s*([A-Za-z0-9 _/-]+)", self.full_text, re.I)
            value = _clean(m.group(1)) if m else ""
        if not value:
            return "MISSING", 0.0, "No application/system name found.", None
        return "PRESENT", 1.0, f"Application/system found: {value}.", value

    def check_module_name(self) -> Tuple[str, float, str, Any]:
        value = self._find_in_header_fields(["Module Name", "Module"])
        if not value:
            return "MISSING", 0.0, "No module/component name found.", None
        if value.lower() in {"tbd", "none", "n/a", "all", ""}:
            return "PARTIAL", 0.3, f"Module value is generic or blank: {value}.", value
        return "PRESENT", 1.0, f"Module/component found: {value}.", value

    def check_screen_report_name(self) -> Tuple[str, float, str, Any]:
        value = self._find_in_header_fields(["Screen/Report Name", "Screen Name", "Report Name"])
        if not value:
            return "MISSING", 0.0, "No affected screen/report name found.", None
        if value.lower() in {"tbd", "none", "n/a", "all", ""}:
            return "PARTIAL", 0.3, f"Screen/report value is generic or blank: {value}.", value
        return "PRESENT", 1.0, f"Screen/report found: {value}.", value

    def check_change_type_category(self) -> Tuple[str, float, str, Any]:
        value = self._find_in_header_fields(["Change Type", "Category", "Type"])
        evidence = []
        if value:
            evidence.append(value)
        if self.change_types:
            evidence.extend(self.change_types)
        if not evidence:
            # fallback: check table text around known change types and tick symbols
            text, table = self._find_table_containing(["business logic modification", "add new fields", "add new reports", "bug"])
            if text and re.search(r"[✓✔☑√]", text):
                return "PARTIAL", 0.7, "Change type table exists with check marks, but labels could not be fully extracted.", table
            if text:
                return "PARTIAL", 0.6, "Change type/category table exists, but selected options were not machine-readable. Use real checkbox characters or text values.", table
            return "MISSING", 0.0, "No selected change type/category found.", None
        return "PRESENT", 1.0, "Selected change type(s): " + ", ".join(evidence) + ".", evidence

    def check_current_behavior(self) -> Tuple[str, float, str, Any]:
        text = self._find_by_synonyms("current_behavior", window=800)
        if not text:
            desc = self._find_in_sections(["description"])
            if any(k in desc.lower() for k in ["need to change", "modify", "fixed value", "currently", "existing"]):
                wc = _word_count(desc)
                score = 0.7 if wc >= 20 else 0.5
                return "PARTIAL", score, "Current state is implied in Description, but not separated as a formal Current Behavior section.", desc[:250]
            return "MISSING", 0.0, "No current/as-is behavior evidence found. Add the existing behavior or problem statement.", None
        wc = _word_count(text)
        if wc >= 25:
            return "PRESENT", 1.0, f"Current behavior/state described ({wc} words).", text[:250]
        return "PARTIAL", 0.5, "Current behavior exists but is brief and should be more measurable.", text[:250]

    def check_desired_behavior(self) -> Tuple[str, float, str, Any]:
        text = self._find_by_synonyms("desired_behavior", window=1000)
        if not text:
            desc = self._find_in_sections(["description"])
            if any(k in desc.lower() for k in ["need to", "modify", "add", "will be", "applied"]):
                wc = _word_count(desc)
                score = 0.8 if wc >= 30 else 0.6
                return "PARTIAL", score, "Desired behavior is described in Description, but not separated as a formal Desired/Proposed Change section.", desc[:250]
            return "MISSING", 0.0, "No desired/to-be behavior evidence found. Add the proposed change and expected target behavior.", None
        wc = _word_count(text)
        has_verifiable = bool(re.search(r"\d+|configurable|validate|validation|threshold|accepted|maximum|daily|monthly|score|error", text, re.I))
        if wc >= 30 and has_verifiable:
            return "PRESENT", 1.0, f"Desired/proposed behavior is clear and verifiable ({wc} words).", text[:250]
        return "PARTIAL", 0.6, "Desired behavior exists but needs more measurable acceptance details.", text[:250]

    def check_assumptions_constraints(self) -> Tuple[str, float, str, Any]:
        text = self._section_or_fulltext(["assumption", "constraint", "dependencies", "notes"], ["only", "no information", "configured", "default", "can only", "scope"])
        if not text:
            return "MISSING", 0.0, "No assumptions, constraints, dependencies, or notes found.", None
        has_constraint = any(k in text.lower() for k in ["only", "no ", "default", "configured", "can only", "scope", "must", "will be"])
        wc = _word_count(text)
        if has_constraint and wc >= 15:
            return "PRESENT", 1.0, "Assumptions/constraints are stated.", text[:250]
        return "PARTIAL", 0.5, "Assumptions/constraints exist but should be clearer and structured.", text[:250]

    def check_scope_of_work(self) -> Tuple[str, float, str, Any]:
        text = self._find_in_sections(["scope"])
        if not text:
            return "MISSING", 0.0, "No Scope of Work section found.", None
        wc = _word_count(text)
        has_exclusion = any(k in text.lower() for k in ["excluded", "out of scope", "not included", "no information", "only"])
        if wc >= 30 and has_exclusion:
            return "PRESENT", 1.0, f"Scope is detailed and includes boundary/exclusion language ({wc} words).", text[:250]
        if wc >= 30:
            return "PARTIAL", 0.75, "Scope is present but should explicitly state exclusions/out-of-scope items.", text[:250]
        return "PARTIAL", 0.45, f"Scope is present but too brief ({wc} words).", text[:250]

    def check_detailed_description(self) -> Tuple[str, float, str, Any]:
        desc = self._find_in_sections(["description"])
        scope = self._find_in_sections(["scope"])
        text = _clean(desc + " " + scope)
        if not text:
            return "MISSING", 0.0, "No description/functional requirement content found.", None
        wc = _word_count(text)
        if wc >= 100:
            return "PRESENT", 1.0, f"Detailed description and functional content are adequate ({wc} words).", text[:250]
        if wc >= 50:
            return "PARTIAL", 0.7, f"Functional content is useful but should be expanded ({wc} words).", text[:250]
        return "PARTIAL", 0.4, f"Description exists but is too short ({wc} words).", text[:250]

    def check_impact_assessment(self) -> Tuple[str, float, str, Any]:
        text = self._find_by_synonyms("impact_assessment", window=1200)
        if not text:
            return "MISSING", 0.0, (
                "No impact evidence found. Add affected systems/workflows, schedule, "
                "budget/effort, resources/users, and quality/validation impact."
            ), None

        dim_keywords = {
            "systems/workflows": [
                "system", "application", "workflow", "workflows", "module", "screen", "report", "orders", "work orders"
            ],
            "schedule/timeline": [
                "schedule", "timeline", "daily", "monthly", "date", "delivery", "phase", "uat"
            ],
            "budget/effort": [
                "budget", "cost", "effort", "man-day", "man days", "manday", "person-days", "hours"
            ],
            "resources/users": [
                "resource", "team", "fme", "user", "users", "ou", "fo", "business analysis", "development"
            ],
            "quality/validation": [
                "quality", "validation", "validate", "error", "fix", "kpi", "score", "accepted", "maximum"
            ],
        }
        lower_text = text.lower()
        covered = [dimension for dimension, keywords in dim_keywords.items() if any(keyword in lower_text for keyword in keywords)]
        missing = [dimension for dimension in dim_keywords if dimension not in covered]

        if len(covered) == 5:
            return "PRESENT", 1.0, (
                "Impact assessment is strong because it covers systems/workflows, schedule/timeline, "
                "budget/effort, resources/users, and quality/validation."
            ), text[:300]
        if len(covered) >= 3:
            return "PARTIAL", 0.65, (
                f"Impact is partially assessable. Covered: {', '.join(covered)}. "
                f"Missing: {', '.join(missing)}."
            ), text[:300]
        return "PARTIAL", 0.35, (
            f"Impact is mentioned but incomplete. Covered: {', '.join(covered)}. "
            f"Missing: {', '.join(missing)}."
        ), text[:300]

    def check_workload_effort(self) -> Tuple[str, float, str, Any]:
        text, table = self._find_table_containing(FIELD_SYNONYMS["workload_effort"])
        if text:
            numbers = re.findall(r"\b\d+(?:\.\d+)?\b", text)
            has_effort_units = bool(re.search(r"man\s*[-\u2011\u2010\u2013\u2014\ufffe]?\s*days?|person\s*[- ]?days?|hours?", text, re.I))
            has_phase = bool(re.search(r"business analysis|development|delivery|uat|testing|phase", text, re.I))
            if numbers and has_effort_units and has_phase:
                return "PRESENT", 1.0, "Workload/effort table contains numeric estimates, effort units, and phase breakdown.", table
            if numbers and has_effort_units:
                return "PARTIAL", 0.8, "Workload/effort has numeric values and units but should be clearer by phase.", table
            if numbers:
                return "PARTIAL", 0.7, "Workload table has numbers but effort units/phases need clearer formatting.", table
            return "PARTIAL", 0.5, "Workload/effort table exists but numeric estimates are missing.", table
        text = self._find_by_synonyms("workload_effort", window=900)
        if text:
            if re.search(r"\d+", text):
                return "PARTIAL", 0.6, "Effort is mentioned with numbers but not in a structured table.", text[:250]
            return "PARTIAL", 0.3, "Effort evidence exists but has no numeric estimates.", text[:250]
        return "MISSING", 0.0, "No workload/effort estimation evidence found.", None

    def check_risk_assessment(self) -> Tuple[str, float, str, Any]:
        text = self._find_by_synonyms("risk_assessment", window=900)
        if not text:
            return "MISSING", 0.0, "No risk assessment evidence found. Add at least one risk with likelihood/probability and mitigation.", None
        lower = text.lower()
        has_risk = any(k in lower for k in ["risk", "issue", "failure", "dependency", "constraint", "limitation"])
        has_mitigation = any(k in lower for k in ["mitigation", "mitigate", "action", "owner", "probability", "likelihood", "resolve", "avoid"])
        if has_risk and has_mitigation and _word_count(text) >= 20:
            return "PRESENT", 1.0, "Risk assessment includes risk and mitigation/probability content.", text[:250]
        return "PARTIAL", 0.5, "Risk-related content exists but needs probability/likelihood and mitigation details.", text[:250]

    def check_rollback_plan(self) -> Tuple[str, float, str, Any]:
        text = self._find_by_synonyms("rollback_plan", window=900)
        if not text:
            return "MISSING", 0.0, "No rollback/backout plan evidence found. Add revert steps, trigger conditions, and responsible owner.", None
        lower = text.lower()
        has_trigger = any(k in lower for k in ["if", "fail", "trigger", "condition", "when", "error"])
        has_steps = bool(re.search(r"\d+\.|[-*•]", text)) or _word_count(text) >= 25
        has_owner = any(k in lower for k in ["owner", "team", "responsible", "ba", "developer", "support", "fo"])
        if has_trigger and has_steps and has_owner:
            return "PRESENT", 1.0, "Rollback/backout plan has steps, trigger conditions, and owner evidence.", text[:250]
        return "PARTIAL", 0.5, "Rollback/backout evidence exists but needs trigger conditions, step-by-step actions, and owner.", text[:250]

    def check_approval_signoff(self) -> Tuple[str, float, str, Any]:
        text = self._find_by_synonyms("approval_signoff", window=900)
        if not text:
            return "MISSING", 0.0, "No formal approval/sign-off evidence found.", None
        has_name = bool(re.search(r"[A-Z][a-z]+\s+[A-Z][a-z]+", text)) or ARABIC_RE.search(text)
        has_status = any(k in text.lower() for k in ["approved", "reviewed", "rejected", "pending", "signed", "accepted"])
        has_date = bool(DATE_RE.search(text))
        if has_name and has_status and has_date:
            return "PRESENT", 1.0, "Approval/sign-off evidence includes name/status/date.", text[:250]
        if has_name and has_status:
            return "PARTIAL", 0.7, "Reviewer/approval evidence exists but lacks approval date/status completeness.", text[:250]
        return "PARTIAL", 0.35, "Approval/sign-off evidence is incomplete.", text[:250]

    def check_review_decision_log(self) -> Tuple[str, float, str, Any]:
        text = self._find_in_sections(["review decision", "decision log", "review log"])
        if text:
            return "PRESENT", 1.0, "Formal Review Decision Log found.", text[:250]
        if self.comments:
            anonymous = any(c.get("anonymous") for c in self.comments)
            msg = f"{len(self.comments)} Word comment(s) detected but no formal Review Decision Log."
            if anonymous:
                msg += " At least one commenter appears anonymous."
            return "PARTIAL", 0.4, msg, self.comments
        return "MISSING", 0.0, "No Review Decision Log found.", None

    def run_all(self) -> Dict[str, Tuple[str, float, str, Any]]:
        return {
            "CR Unique Identifier": self.check_cr_unique_id(),
            "Title / Subject": self.check_title_subject(),
            "Requestor Information": self.check_requestor_info(),
            "Requestor Department": self.check_requestor_dept(),
            "Date Submitted": self.check_date_submitted(),
            "Version History": self.check_version_history(),
            "Ref. Project Name": self.check_ref_project_name(),
            "Ref. Project Manager": self.check_ref_project_manager(),
            "Related CR Reference": self.check_related_cr_ref(),
            "Application / System Name": self.check_application_system_name(),
            "Module Name": self.check_module_name(),
            "Screen / Report Name": self.check_screen_report_name(),
            "Change Type / Category": self.check_change_type_category(),
            "Current Behavior / State": self.check_current_behavior(),
            "Desired Behavior / Proposed Change": self.check_desired_behavior(),
            "Assumptions and Constraints": self.check_assumptions_constraints(),
            "Scope of Work": self.check_scope_of_work(),
            "Detailed Description / Functional Requirements": self.check_detailed_description(),
            "Impact Assessment": self.check_impact_assessment(),
            "Workload / Effort Estimation": self.check_workload_effort(),
            "Risk Assessment": self.check_risk_assessment(),
            "Rollback / Backout Plan": self.check_rollback_plan(),
            "Approval and Sign-Off": self.check_approval_signoff(),
            "Review Decision Log": self.check_review_decision_log(),
        }
