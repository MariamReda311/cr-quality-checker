# =====================================================
# document_parser.py
# Extracts all content from a CR DOCX file and
# returns a structured dict for the scoring engine.
#
# Output keys:
#   metadata      → document properties (author, dates)
#   header_fields → key→value pairs from header table  ← NEW
#   headings      → list of heading texts in order
#   paragraphs    → list of all non-heading paragraph texts
#   tables        → list of tables (each = list of rows)
#   sections      → dict {heading: [paragraphs under it]}
#   checkboxes    → list of {label, checked} dicts
#   comments      → list of {author, text, date, anonymous}
#   empty_fields  → list of field names detected as empty
# =====================================================

from docx import Document
from docx.oxml.ns import qn
import re
import os


# =====================================================
# MAIN ENTRY POINT
# Called by app.py after file is saved
# =====================================================

def extract_docx_data(file_path):

    result = {
        "metadata":     {},
        "header_fields": {},     # ← NEW KEY added here
        "headings":     [],
        "paragraphs":   [],
        "tables":       [],
        "sections":     {},
        "checkboxes":   [],
        "comments":     [],
        "change_types": [],
        "empty_fields": []
    }

    try:

        doc = Document(file_path)

        # Run each extractor in order
        result["metadata"]      = _extract_metadata(doc, file_path)
        result["header_fields"] = _extract_header_fields_robust(doc)
        result["checkboxes"]    = _extract_checkboxes(doc)
        result["change_types"]  = _extract_change_types_from_tables(doc)
        result["comments"]      = _extract_comments(doc)

        _extract_paragraphs_and_sections(doc, result)
        _extract_tables(doc, result)

        return result

    except Exception as e:

        return {"error": str(e)}


# =====================================================
# METADATA
# Extracts document properties from core_properties.
# These feed the Timeliness and Traceability parameters.
# =====================================================

def _extract_metadata(doc, file_path):

    props = doc.core_properties

    metadata = {
        "author":           props.author            or "",
        "last_modified_by": props.last_modified_by  or "",
        "created":          str(props.created)  if props.created  else "",
        "modified":         str(props.modified) if props.modified else "",
        "revision":         props.revision          or 0,
        "title":            props.title             or "",
        "subject":          props.subject           or "",
        "filename":         os.path.basename(file_path),
        "file_size_kb":     round(os.path.getsize(file_path) / 1024, 1)
    }

    return metadata


# =====================================================
# ✅ NEW FUNCTION — FIX 1
# HEADER FIELDS EXTRACTOR
# =====================================================
# WHY THIS IS NEEDED:
# MTS CR documents store the most important fields
# (CR Number, Subject, Requester, Date Submitted,
# Ref. Project Name, Application Name, etc.) inside
# a TABLE at the top of the document — NOT as paragraphs.
#
# Your original parser only walked doc.paragraphs, so
# it completely missed these fields. The scoring engine
# was trying to find "Requestor:" in paragraph text
# using colon-splits, which never matched because the
# data lives in table cells, not paragraph text.
#
# WHAT THIS FUNCTION DOES:
# It reads the first 3 tables in the document (the
# header tables are always near the top). For each
# table it reads every row. If a row has 2 cells and
# the first cell looks like a label (short text ending
# in a known keyword), it stores:
#   result["header_fields"]["CR Number"] = "CR-2024-100"
#   result["header_fields"]["Subject"]   = "WFM BPM..."
#   etc.
#
# The scoring engine can then do a clean lookup:
#   self.data["header_fields"].get("CR Number", "")
# instead of searching through paragraphs.
#
# HOW IT KNOWS IT'S A LABEL:
# We check if the first cell text (lowercased) contains
# any of the known MTS CR field keywords. If yes, the
# second cell is the value. Empty second cell = missing.
# =====================================================

def _extract_header_fields(doc):
    """
    Reads key→value pairs from the header tables at the
    top of the CR document.

    Returns:
        dict  e.g. {
            "CR Number":            "CR-2024-100",
            "Subject":              "WFM BPM High Availability CR",
            "Requester":            "Islam Khaled",
            "Requester Department": "RA",
            "Submission Date":      "15-09-2023",
            "Ref. Project Name":    "WFM",
            "Ref. Project Manager": "Nada Mohammed",
            "Ref. CR":              "WFM CR #32164 V1",
            "Application Name":     "WFM",
            "Module Name":          "",
            "Screen/Report Name":   ""
        }
    """

    header_fields = {}

    # ── All 24 parameter labels from CR_Quality_Parameters_v2.docx ──
    # These are the exact keywords we look for in the first cell of
    # each table row. Lowercased for case-insensitive matching.
    # Each tuple is (keyword_to_match, canonical_key_to_store).
    #
    # WHY TUPLES: The document may say "Requester" but we want to
    # store it as "Requester" consistently. Some fields have
    # multiple possible labels (e.g. "date" could be "Date" or
    # "Submission Date") so we check the most specific one first.

    label_map = [
        # ── Metadata / Header fields ───────────────────────────────
        ("cr number",           "CR Number"),
        ("cr no",               "CR Number"),          # alternative label
        ("subject",             "Subject"),
        ("title",               "Subject"),            # alternative label
        ("requester department","Requester Department"),
        ("requester dept",      "Requester Department"),
        ("department",          "Requester Department"),
        ("requester",           "Requester"),          # must come AFTER dept
        ("requested by",        "Requester"),          # alternative label
        ("submission date",     "Submission Date"),
        ("date submitted",      "Submission Date"),    # alternative label
        ("ref. project manager","Ref. Project Manager"),
        ("ref. project name",   "Ref. Project Name"),
        ("project manager",     "Ref. Project Manager"),
        ("project name",        "Ref. Project Name"),
        ("ref. cr",             "Ref. CR"),
        ("related cr",          "Ref. CR"),            # alternative label
        ("application name",    "Application Name"),
        ("application",         "Application Name"),
        ("system name",         "Application Name"),   # alternative label
        ("module name",         "Module Name"),
        ("module",              "Module Name"),
        ("screen/report name",  "Screen/Report Name"),
        ("screen / report",     "Screen/Report Name"),
        ("screen name",         "Screen/Report Name"),
        ("report name",         "Screen/Report Name"),
        # ── Body section labels (also captured here if in a table) ─
        ("impact assessment",   "Impact Assessment"),
        ("risk assessment",     "Risk Assessment"),
        ("rollback",            "Rollback / Backout Plan"),
        ("backout plan",        "Rollback / Backout Plan"),
        ("approval",            "Approval and Sign-Off"),
        ("approved by",         "Approval and Sign-Off"),
        ("sign-off",            "Approval and Sign-Off"),
        ("review decision",     "Review Decision Log"),
        ("change type",         "Change Type"),
        ("priority",            "Priority"),
        ("status",              "Status"),
        ("version",             "Version"),
        ("date",                "Date"),               # fallback — catch-all
    ]

    # ── Read only the first 4 tables ──────────────────────────────
    # WHY 4: The header fields are always in the first 1-2 tables
    # of an MTS CR document. Reading all tables would incorrectly
    # pick up values from the Description or Scope tables later.
    tables_to_check = doc.tables[:4]

    for table in tables_to_check:
        for row in table.rows:

            cells = [cell.text.strip() for cell in row.cells]

            # Skip rows with fewer than 2 cells — can't be key→value
            if len(cells) < 2:
                continue

            label_cell = cells[0].lower().strip()
            value_cell = cells[1].strip()

            # ── Deduplicate merged cells ──────────────────────────
            # python-docx repeats the same text for merged cells.
            # If label == value, this is a merged row — skip it.
            if label_cell == cells[1].lower().strip():
                continue

            # ── Match against known labels ────────────────────────
            # We check every known keyword against the label cell.
            # Once we find a match we store it and break to avoid
            # storing the same row under multiple keys.
            for keyword, canonical_key in label_map:
                if keyword in label_cell:
                    # Only store the first match — don't overwrite
                    # an already-found value with a later table row
                    if canonical_key not in header_fields:
                        header_fields[canonical_key] = value_cell
                    break

    return header_fields




def _normalize_cell_text(text):
    """Normalize table cell text for label matching."""
    text = (text or "").replace("\xa0", " ").strip()
    text = re.sub(r"\s+", " ", text)
    return text


def _extract_header_fields_robust(doc):
    """
    Extract key/value fields from CR header tables and two-column metadata rows.
    This version is tolerant of merged cells, blank values, and labels written with
    minor variations such as Screen/Report Name, Requestor Department, or Ref. Project Name.
    """
    header_fields = {}
    label_map = [
        (r"\bcr\s*(number|no|id)\b", "CR Number"),
        (r"\b(subject|title)\b", "Subject"),
        (r"\brequest(?:er|or)\s*department\b|\brequest(?:er|or)\s*dept\b", "Requester Department"),
        (r"\brequest(?:er|or)\b|\brequested\s*by\b", "Requester"),
        (r"\b(submission\s*date|date\s*submitted)\b", "Submission Date"),
        (r"\bref\.?\s*project\s*manager\b|\bproject\s*manager\b", "Ref. Project Manager"),
        (r"\bref\.?\s*project\s*name\b|\bproject\s*name\b", "Ref. Project Name"),
        (r"\b(ref\.?\s*cr|related\s*cr)\b", "Ref. CR"),
        (r"\b(application\s*name|application|system\s*name)\b", "Application Name"),
        (r"\bmodule\s*name\b|\bmodule\b", "Module Name"),
        (r"\bscreen\s*/?\s*report\s*name\b|\bscreen\s*name\b|\breport\s*name\b", "Screen/Report Name"),
        (r"\bchange\s*type\b|\bcategory\b", "Change Type"),
        (r"\bimpact\s*assessment\b", "Impact Assessment"),
        (r"\brisk\s*assessment\b", "Risk Assessment"),
        (r"\brollback\b|\bbackout\s*plan\b", "Rollback / Backout Plan"),
        (r"\bapproval\b|\bapproved\s*by\b|\bsign\s*-?\s*off\b", "Approval and Sign-Off"),
        (r"\breview\s*decision\b|\bdecision\s*log\b", "Review Decision Log"),
    ]
    for table in doc.tables[:6]:
        for row in table.rows:
            raw_cells = [_normalize_cell_text(cell.text) for cell in row.cells]
            # remove consecutive duplicates caused by merged cells
            cells = []
            for c in raw_cells:
                if not cells or c != cells[-1]:
                    cells.append(c)
            if len(cells) < 2:
                continue
            label = cells[0].strip()
            value = cells[1].strip()
            label_l = label.lower()
            if label_l == value.lower():
                continue
            for pattern, key in label_map:
                if re.search(pattern, label_l, flags=re.I):
                    header_fields.setdefault(key, value)
                    break
    return header_fields


def _extract_change_types_from_tables(doc):
    """Extract checked change-type labels from checkbox-style tables."""
    checked_chars = {"✓", "✔", "☑", "■", "▪", "√"}
    change_types = []
    in_change_type_area = False
    candidates = {
        "bug", "appearance modification", "business logic modification",
        "add new fields", "add new reports", "add new screens",
        "add new modules", "integration", "other"
    }
    for table in doc.tables[:8]:
        table_text = " ".join(cell.text.lower() for row in table.rows for cell in row.cells)
        if "change type" in table_text or any(c in table_text for c in candidates):
            in_change_type_area = True
        if not in_change_type_area:
            continue
        for row in table.rows:
            cells = [_normalize_cell_text(cell.text) for cell in row.cells]
            for idx, cell_text in enumerate(cells):
                if any(ch in cell_text for ch in checked_chars):
                    # Prefer the next non-empty cell as the label.
                    label = ""
                    for nxt in cells[idx + 1:]:
                        clean = re.sub(r"[✓✔☑■▪√]", "", nxt).strip()
                        if clean:
                            label = clean
                            break
                    if label:
                        label_l = label.lower()
                        if label_l in candidates or any(k in label_l for k in candidates):
                            if label not in change_types:
                                change_types.append(label)
                else:
                    # Some Word tables store the tick in the same cell as the label.
                    if any(ch in cell_text for ch in checked_chars):
                        clean = re.sub(r"[✓✔☑■▪√]", "", cell_text).strip()
                        if clean and clean not in change_types:
                            change_types.append(clean)
    return change_types

# =====================================================
# PARAGRAPHS AND SECTIONS
# Walks every paragraph in reading order.
# Headings become section keys.
# All other text goes under the current heading.
#
# WHY: The sections dict is the primary input to the
# parameter mapper — it needs to be accurate and
# complete to find where each CR parameter lives.
# =====================================================

def _extract_paragraphs_and_sections(doc, result):

    # Default section for content before first heading
    current_heading = "Preamble"
    result["sections"][current_heading] = []

    for para in doc.paragraphs:

        text = para.text.strip()

        if not text:
            continue

        style = para.style.name

        # ── Heading detection ──────────────────────
        # Catches Heading 1, Heading 2, Heading 3,
        # and also "Title" style which some CRs use
        if style.startswith("Heading") or style == "Title":

            current_heading = text
            result["headings"].append(text)

            # Create section if it doesn't exist yet
            if current_heading not in result["sections"]:
                result["sections"][current_heading] = []

        else:

            # ── Body paragraph ─────────────────────
            # Capture full text and bold runs
            full_text = text
            bold_runs = [
                r.text.strip()
                for r in para.runs
                if r.bold and r.text.strip()
            ]

            result["paragraphs"].append(full_text)
            result["sections"][current_heading].append(full_text)

            # ── Empty field detection ──────────────
            # Detect common CR label patterns where
            # the value part is empty.
            # e.g. "Requested by: " with nothing after
            _check_empty_label_field(full_text, result)


# =====================================================
# ✅ MODIFIED FUNCTION — FIX 2
# EMPTY FIELD CHECKER
# =====================================================
# WHY THIS NEEDED CHANGING:
# Your original function only had 9 patterns covering
# generic labels like "requested by:", "date:", etc.
# This missed almost every real MTS CR field label.
#
# The result was that empty_fields was almost always
# empty, so the empty-field penalty in the scoring
# engine never fired — meaning a CR with blank fields
# got the same score as one with filled fields.
#
# WHAT CHANGED:
# The pattern list has been expanded from 9 to 30
# patterns, covering all 24 parameter labels from
# CR_Quality_Parameters_v2.docx plus common variants.
#
# HOW IT WORKS (unchanged):
# When a paragraph looks like "Label: " with nothing
# after the colon, it means the user left that field
# blank in the document body. We record this in
# result["empty_fields"] so the scorer can penalise it.
#
# NOTE: This only catches fields written as inline
# paragraph text (e.g. "Requester: "). Fields in
# tables are handled by _extract_header_fields() above,
# which captures the value cell directly — an empty
# value cell there also signals a missing field.
# =====================================================

def _check_empty_label_field(text, result):

    # ── Expanded to cover all 24 v2 parameter labels ──────────────
    # Each pattern matches a line that is ONLY a label with nothing
    # after the colon/dash — meaning the value was left blank.
    #
    # Pattern structure:  ^(label text)\s*[:\-]\s*$
    #   ^         = start of line
    #   (...)     = capture group — the label name
    #   \s*[:\-]  = optional spaces then colon or dash
    #   \s*$      = optional spaces then end of line (nothing after)

    label_patterns = [

        # ── Original 9 patterns (kept unchanged) ──────────────────
        r"^(requested\s*by)\s*[:\-]\s*$",
        r"^(approved\s*by)\s*[:\-]\s*$",
        r"^(date)\s*[:\-]\s*$",
        r"^(project\s*manager)\s*[:\-]\s*$",
        r"^(department)\s*[:\-]\s*$",
        r"^(priority)\s*[:\-]\s*$",
        r"^(change\s*type)\s*[:\-]\s*$",
        r"^(version)\s*[:\-]\s*$",
        r"^(status)\s*[:\-]\s*$",

        # ── NEW: All 24 parameter labels from v2 document ─────────

        # P1 — CR Unique Identifier
        r"^(cr\s*number)\s*[:\-]\s*$",
        r"^(cr\s*id)\s*[:\-]\s*$",
        r"^(cr\s*no)\s*[:\-]\s*$",

        # P2 — Title / Subject
        r"^(subject)\s*[:\-]\s*$",
        r"^(title)\s*[:\-]\s*$",

        # P3 — Requestor Information
        r"^(requester)\s*[:\-]\s*$",
        r"^(requestor)\s*[:\-]\s*$",

        # P4 — Requestor Department
        r"^(requester\s*department)\s*[:\-]\s*$",
        r"^(requestor\s*department)\s*[:\-]\s*$",
        r"^(requester\s*dept)\s*[:\-]\s*$",

        # P5 — Date Submitted
        r"^(submission\s*date)\s*[:\-]\s*$",
        r"^(date\s*submitted)\s*[:\-]\s*$",

        # P7 — Ref. Project Name
        r"^(ref\.\s*project\s*name)\s*[:\-]\s*$",
        r"^(project\s*name)\s*[:\-]\s*$",

        # P8 — Ref. Project Manager
        r"^(ref\.\s*project\s*manager)\s*[:\-]\s*$",

        # P9 — Related CR Reference
        r"^(ref\.\s*cr)\s*[:\-]\s*$",
        r"^(related\s*cr)\s*[:\-]\s*$",

        # P10 — Application / System Name
        r"^(application\s*name)\s*[:\-]\s*$",
        r"^(system\s*name)\s*[:\-]\s*$",
        r"^(application)\s*[:\-]\s*$",

        # P11 — Module Name
        r"^(module\s*name)\s*[:\-]\s*$",
        r"^(module)\s*[:\-]\s*$",

        # P12 — Screen / Report Name
        r"^(screen\s*/\s*report\s*name)\s*[:\-]\s*$",
        r"^(screen\s*name)\s*[:\-]\s*$",
        r"^(report\s*name)\s*[:\-]\s*$",

        # P19 — Impact Assessment
        r"^(impact\s*assessment)\s*[:\-]\s*$",

        # P20 — Workload / Effort Estimation
        r"^(workload)\s*[:\-]\s*$",
        r"^(effort\s*estimation)\s*[:\-]\s*$",
        r"^(effort)\s*[:\-]\s*$",

        # P21 — Risk Assessment
        r"^(risk\s*assessment)\s*[:\-]\s*$",
        r"^(risks)\s*[:\-]\s*$",

        # P22 — Rollback / Backout Plan
        r"^(rollback\s*plan)\s*[:\-]\s*$",
        r"^(backout\s*plan)\s*[:\-]\s*$",
        r"^(rollback)\s*[:\-]\s*$",

        # P23 — Approval and Sign-Off
        r"^(approval)\s*[:\-]\s*$",
        r"^(sign\s*off)\s*[:\-]\s*$",
        r"^(sign-off)\s*[:\-]\s*$",

        # P24 — Review Decision Log
        r"^(review\s*decision\s*log)\s*[:\-]\s*$",
        r"^(decision\s*log)\s*[:\-]\s*$",
    ]

    lower = text.lower()

    for pattern in label_patterns:
        match = re.match(pattern, lower)
        if match:
            result["empty_fields"].append({
                "field":    match.group(1),
                "raw_text": text
            })
            break   # ← NEW: stop after first match to avoid
                    # recording the same line multiple times
                    # under different patterns


# =====================================================
# TABLES
# Extracts all tables as lists of rows.
# Empty cells are kept (not skipped) so the scorer
# can detect missing data in structured fields.
#
# Merged cell deduplication: python-docx repeats
# merged cell content for every position. We compare
# each cell to the previous one in the same row and
# mark duplicates so they are not double-counted.
# =====================================================

def _extract_tables(doc, result):

    for table_idx, table in enumerate(doc.tables):

        table_data = {
            "rows":        [],
            "has_empty":   False,
            "empty_cells": [],
            "table_index": table_idx
        }

        for row_idx, row in enumerate(table.rows):

            row_data = []
            prev_cell_text = None

            for col_idx, cell in enumerate(row.cells):

                cell_text = cell.text.strip()

                # Deduplicate merged cells
                # python-docx returns the same text for
                # every cell position inside a merge
                if cell_text == prev_cell_text:
                    row_data.append({
                        "text":   cell_text,
                        "merged": True,
                        "empty":  False
                    })
                else:
                    is_empty = (cell_text == "")

                    row_data.append({
                        "text":   cell_text,
                        "merged": False,
                        "empty":  is_empty
                    })

                    if is_empty:
                        table_data["has_empty"] = True
                        table_data["empty_cells"].append({
                            "row": row_idx,
                            "col": col_idx
                        })

                prev_cell_text = cell_text

            table_data["rows"].append(row_data)

        result["tables"].append(table_data)


# =====================================================
# CHECKBOXES
# Detects checkbox characters in paragraph text.
# Unchecked boxes = unfilled fields in the CR.
#
# Common checkbox characters in Word documents:
#   ☐ (U+2610) = unchecked
#   ☑ (U+2611) = checked
#   ✓ ✔        = checked alternatives
#   □ ■        = sometimes used as checkboxes
# =====================================================

def _extract_checkboxes(doc):

    checkboxes = []

    UNCHECKED = {"☐", "□", "▢"}
    CHECKED   = {"☑", "✓", "✔", "■", "▪"}

    for para in doc.paragraphs:

        text = para.text.strip()

        if not text:
            continue

        # Check every character in the paragraph
        for char in text:

            if char in UNCHECKED or char in CHECKED:

                is_checked = char in CHECKED

                # The label is everything after the checkbox char
                label = text.replace(char, "").strip()

                checkboxes.append({
                    "label":   label,
                    "checked": is_checked,
                    "char":    char
                })

                break  # One checkbox per paragraph line

    return checkboxes


# =====================================================
# WORD COMMENTS
# Extracts reviewer comments from the document XML.
# Comments are a quality signal for the Review
# Decision Log parameter.
#
# Anonymous detection: if the author name is a single
# character, initials only, or empty — flag it.
# This catches the "m" reviewer in CR-2023-76.
# =====================================================

def _extract_comments(doc):

    comments = []

    try:

        # Access the comments part from the document XML
        # This requires going into the underlying package
        comments_part = doc.part.package.part_related_by(
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
        )

        comments_xml = comments_part._element

        # Find all comment elements in the XML
        for comment_elem in comments_xml.findall(
            ".//" + qn("w:comment")
        ):

            author = comment_elem.get(qn("w:author"), "").strip()
            date   = comment_elem.get(qn("w:date"),   "").strip()

            # Extract text from all text runs inside comment
            text_parts = []
            for t in comment_elem.findall(".//" + qn("w:t")):
                if t.text:
                    text_parts.append(t.text)

            comment_text = " ".join(text_parts).strip()

            if not comment_text:
                continue

            # Anonymous detection rules:
            # 1. Empty author
            # 2. Single character (e.g. "m")
            # 3. Only initials (e.g. "A.B." or "AB")
            is_anonymous = (
                not author
                or len(author) <= 2
                or re.match(r"^[A-Z\.]+$", author)
            )

            comments.append({
                "author":    author,
                "text":      comment_text,
                "date":      date,
                "anonymous": is_anonymous
            })

    except Exception:
        # If no comments part exists, return empty list
        # This is normal for CRs without comments
        pass

    return comments