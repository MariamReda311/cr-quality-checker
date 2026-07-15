# CR Quality Measurement System

A Streamlit-based Change Request (CR) document quality measurement system. The tool analyzes `.docx` CR documents, detects 24 CR document parameters, maps them to 12 quality dimensions, and calculates a final **content-driven dimension-weighted quality score**.

## Run the Streamlit App

```bash
pip install -r requirements.txt
streamlit run streamlit_app.py
```

If you use a virtual environment on Windows PowerShell and activation is blocked, run Streamlit directly:

```powershell
.venv\Scripts\python.exe -m streamlit run streamlit_app.py
```

## What the System Measures

The system evaluates 24 CR parameters, including:

- CR Unique Identifier
- Title / Subject
- Requestor Information
- Requestor Department
- Date Submitted
- Version History
- Ref. Project Name
- Ref. Project Manager
- Related CR Reference
- Application / System Name
- Module Name
- Screen / Report Name
- Change Type / Category
- Current Behavior / State
- Desired Behavior / Proposed Change
- Assumptions and Constraints
- Scope of Work
- Detailed Description / Functional Requirements
- Impact Assessment
- Workload / Effort Estimation
- Risk Assessment
- Rollback / Backout Plan
- Approval and Sign-Off
- Review Decision Log

## Quality Measurement Methodology

This project does **not** calculate quality using a simple Must Have / Should Have checklist and does **not** cap the score when a specific field is missing.

Instead, it applies a **content-driven dimension-weighted quality scoring model**:

1. The CR document content is parsed from headings, paragraphs, tables, checkboxes, mixed Arabic/English text, and workload tables.
2. Each CR parameter is detected as **PRESENT**, **PARTIAL**, or **MISSING**.
3. Each parameter contributes to the quality dimensions it affects.
4. Each quality dimension is scored from the detected document evidence.
5. The final quality score is calculated using literature-informed dimension weights.

The final formula is:

```text
Final Quality Score = Σ (Dimension Score × Dimension Weight)
```

## Dimension Weights

Higher weights are assigned to dimensions that requirements-engineering and document-quality literature repeatedly identifies as stronger contributors to requirements quality, especially completeness, clarity/unambiguity, consistency, accuracy/correctness, traceability, and verifiability/testability.

| Dimension | Weight |
|---|---:|
| Completeness | 16% |
| Clarity / Unambiguity | 14% |
| Consistency | 12% |
| Accuracy | 12% |
| Traceability | 10% |
| Verifiability / Testability | 9% |
| Relevance / Fitness for Use | 8% |
| Precision | 6% |
| Validity | 4% |
| Timeliness / Currency | 4% |
| Credibility | 3% |
| Uniqueness | 2% |

## Content-Driven Detection

The checker uses flexible content evidence rather than exact heading-only matching. For example:

- “Impacted workflows” or “affected workflows” can provide partial evidence for **Impact Assessment**.
- “Modify”, “update”, “need to change”, “configurable”, or “validate” can provide evidence for **Desired Behavior / Proposed Change**.
- A workload table with numeric man-days provides evidence for **Workload / Effort Estimation**.
- A workload table without numeric values is treated as **PARTIAL**, not fully present.

## Streamlit Dashboard

The Streamlit interface includes:

- Neon dashboard design inspired by the provided reference image
- Upload and analyze section
- Recent reports
- Final dimension-weighted quality score
- 12-dimension overview
- Weighted dimension score table
- Parameter evidence table
- Weak-dimension recommendations
- CSV and JSON export
- Document evidence Q&A

## Project Structure

```text
CR_Quality_Checker/
├── streamlit_app.py          # Main Streamlit dashboard
├── document_parser.py        # DOCX parser for paragraphs, tables, comments, fields
├── parameter_checker.py      # Content-driven parameter checks
├── dimension_scorer.py       # Dimension mapping and weighted scoring
├── scoring_engine.py         # Full scoring pipeline
├── report_utils.py           # CSV/JSON export
├── rag.py                    # Lightweight document evidence Q&A helper
├── uploads/                  # Sample CR documents
├── tests/                    # Pytest tests
└── requirements.txt
```

## Run Tests

```bash
pytest tests
```

## Notes

The `rag.py` module is a lightweight document evidence helper. It is not a full vector-database RAG implementation unless embeddings and vector retrieval are added later.
