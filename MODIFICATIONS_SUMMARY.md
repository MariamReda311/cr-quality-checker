# CR Quality Checker - Modifications Summary

## Added methodology improvements

1. Added `defect_detector.py` for proposal-aligned NLP checks:
   - Ambiguity / vague language detection
   - Non-testable statement detection
   - Acceptance criteria evidence detection
   - Duplication / similarity detection using cosine similarity
   - Simple potential inconsistency indicators

2. Updated `scoring_engine.py`:
   - Keeps the original parameter-to-dimension scoring model
   - Adds a conservative NLP defect penalty out of 10 points
   - Returns `Base Quality Score`, `Defect Penalty`, `Total Quality Score`, and `defect_results`
   - Adds defect-based recommendations

3. Updated `streamlit_app.py`:
   - Uses relative logo path: `assets/logo.png`
   - Places the logo above the title
   - Fixes broken CSS and indentation risks
   - Forces main content text to white
   - Adds boxed title containers with margin, padding, and spacing
   - Adds a new **Report View** tab for user-friendly uploaded document review
   - Adds a new **NLP Defect Checks** tab
   - Improves upload/status cards and report export area

## Validation

All existing unit tests pass:

```text
7 passed
```

## Run command

```bash
streamlit run streamlit_app.py
```
