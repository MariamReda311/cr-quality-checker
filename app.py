import os
import tempfile
import re
import html
from datetime import datetime
from pathlib import Path

import helpers.date_helper
import helpers.file_helper
import helpers.string_helper
import helpers.validation_helper

import pandas as pd
import streamlit as st
from PIL import Image

from document_parser import extract_docx_data
from scoring_engine import CRScoringEngine
from rag import answer_question, build_rag_summary
from report_utils import quality_report_to_csv, quality_report_to_json
from dimension_scorer import DIMENSION_WEIGHTS

APP_DIR = Path(__file__).resolve().parent
LOGO_PATH = APP_DIR / "assets" / "logo.png"

st.set_page_config(
    page_title="CR Quality Measurement System",
    page_icon=str(LOGO_PATH) if LOGO_PATH.exists() else "📄",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# =========================================================
# Session state
# =========================================================
if "analysis" not in st.session_state:
    st.session_state.analysis = None
if "question_answer" not in st.session_state:
    st.session_state.question_answer = None
if "recent_reports" not in st.session_state:
    st.session_state.recent_reports = []


# =========================================================
# Styling
# =========================================================
def inject_css():
    st.markdown(
        """
        <style>
        @import url('https://fonts.googleapis.com/css2?family=Charis+SIL:ital,wght@0,400;0,700;1,400;1,700&family=Noto+Serif:ital,wght@0,100..900;1,100..900&display=swap');

        :root {
            --bg1: #050711;
            --bg2: #091025;
            --card1: rgba(13, 17, 38, .94);
            --card2: rgba(22, 27, 58, .96);
            --border: rgba(168, 88, 255, .38);
            --muted: #d8d3ef;
            --accent: #00d5ff;
            --accent2: #8a4dff;
        }

        .stApp {
            background: radial-gradient(circle at top left, rgba(125,70,255,.35), transparent 28%),
                        radial-gradient(circle at top right, rgba(0,213,255,.22), transparent 26%),
                        linear-gradient(135deg, var(--bg1) 0%, var(--bg2) 55%, #050711 100%);
            font-family: 'Noto Serif', 'Charis SIL', serif;
        }
        .stApp * {
            font-family: 'Noto Serif', 'Charis SIL', serif !important;
            color: #ffffff !important;
        }
        h1, h2, h3, h4, h5, h6 {
            color: #ffffff !important;
            margin-top: 1rem !important;
            margin-bottom: 0.8rem !important;
        }
        p, span, div, label {
            color: #ffffff !important;
        }
        .stMarkdown, .stCaption {
            color: #ffffff !important;
        }
        header[data-testid="stHeader"], div[data-testid="stToolbar"], #MainMenu, footer {
            visibility: hidden;
            height: 0;
        }
        .block-container {
            max-width: 1320px;
            padding-top: 1.2rem;
            padding-bottom: 2.2rem;
        }
        .site-shell {
            border: 1px solid var(--border);
            border-radius: 28px;
            padding: 30px 34px 34px 34px;
            background: rgba(3, 6, 20, .50);
            box-shadow: 0 28px 90px rgba(0,0,0,.34);
        }
        .hero {
            text-align: center;
            padding: 20px 20px 28px 20px;
            border: 1px solid rgba(255,255,255,.13);
            border-radius: 24px;
            background: linear-gradient(135deg, rgba(255,255,255,.055), rgba(255,255,255,.02));
            margin-bottom: 26px;
        }
        .site-title {
            font-size: 48px;
            font-weight: 900;
            line-height: 1.1;
            margin: 12px 0 14px 0;
            letter-spacing: -.8px;
        }
        .site-sub {
            font-size: 15px;
            line-height: 1.8;
            max-width: 980px;
            margin: 0 auto;
            color: var(--muted) !important;
            text-align: center;
        }
        .section-box {
            border: 1px solid var(--border);
            border-radius: 20px;
            background: linear-gradient(135deg, var(--card1), var(--card2));
            padding: 10px 15px;
            margin: 18px 0 18px 0;
            # box-shadow: 0 18px 30px rgba(0,0,0,.22);
        }
        .section-title {
            display: inline-block;
            font-size: 21px;
            font-weight: 500;
            padding: 12px 20px;
            margin: 0 0 10px 0;
            border-radius: 14px;
            border: 1px solid rgba(255,255,255,.25);
            background: linear-gradient(135deg, rgba(111,60,255,.95), rgba(0,196,232,.75));
            box-shadow: 0 12px 28px rgba(50,65,255,.25);
            color: #ffffff !important;
            letter-spacing: 0.3px;
        }
        .section-help {
            color: #ffffff !important;
            font-size: 14px;
            line-height: 1.7;
            margin-bottom: 16px;
        }
        div[data-testid="stMarkdownContainer"] h1, div[data-testid="stMarkdownContainer"] h2, 
        div[data-testid="stMarkdownContainer"] h3, div[data-testid="stMarkdownContainer"] h4 {
            color: #ffffff !important;
            margin-top: 1.6rem !important;
            margin-bottom: 1rem !important;
            letter-spacing: 0.2px;
        }
        div[data-testid="stMarkdownContainer"] * {
            color: #ffffff !important;
        }
        div[data-testid="stMetric"] {
            background: rgba(255,255,255,.08);
            border: 1px solid rgba(255,255,255,.15);
            border-radius: 18px;
            padding: 18px 20px;
            box-shadow: inset 0 1px 0 rgba(255,255,255,.07);
        }
        div[data-testid="stMetric"] label {
            color: #ffffff !important;
            font-weight: 500 !important;
        }
        div[data-testid="stMetric"] > div:nth-child(2) {
            font-size: 24px !important;
        }
        div[data-testid="stMetric"] > div > div {
            color: #ffffff !important;
            font-size: 20px !important;
        }
        div[data-testid="stMetric"] * {
            color: #ffffff !important;
        }
        .stCaption {
            color: #ffffff !important;
            margin-top: 0.4rem !important;
            margin-bottom: 0.6rem !important;
        }
        .stButton button, .stDownloadButton button {
            background: linear-gradient(135deg,#6f3cff,#00c4e8) !important;
            border: 1px solid rgba(255,255,255,.24) !important;
            border-radius: 14px !important;
            padding: .72rem 1rem !important;
            font-weight: 850 !important;
            box-shadow: 0 10px 26px rgba(60,80,255,.22) !important;
        }
        div[data-testid="stFileUploader"] section {
            border: 1.8px dashed rgba(255,255,255,.60) !important;
            border-radius: 16px !important;
            background: rgba(255,255,255,.06) !important;
            padding: 20px 16px !important;
        }
        div[data-testid="stFileUploader"] section button span{
           display: none !important;
        }
        div[data-testid="stFileUploader"] section button::after {
         content: 'Choose File' !important;
            color: #ffffff !important;
            font-size: 13px !important;
            display: inline-flex !important;
            align-items: center !important;
            gap: 8px !important;
        }
        div[data-testid="stFileUploader"] section button svg {
            display: inline !important;
        }
        button[data-baseweb="tab"] {
            font-weight: 850 !important;
            background: rgba(255,255,255,.06) !important;
            border-radius: 14px 14px 0 0 !important;
            margin-right: 6px !important;
            padding-left: 16px !important;
            padding-right: 16px !important;
        }
        button[data-baseweb="tab"][aria-selected="true"] {
            background: linear-gradient(135deg,#743cff,#00bdd8) !important;
        }
        div[data-baseweb="tab-highlight"] {background: #00d5ff !important;}
        div[data-baseweb="tab-border"] {background: rgba(255,255,255,.15) !important;}
        div[data-testid="stDataFrame"] {
            border: 1px solid rgba(255,255,255,.18);
            border-radius: 14px;
            overflow: hidden;
            background: #11162d;
        }
        .summary-pill {
            display: inline-block;
            padding: 8px 14px;
            border-radius: 999px;
            background: rgba(255,255,255,.11);
            border: 1px solid rgba(255,255,255,.23);
            font-weight: 850;
            margin-top: 8px;
        }
        .score-good {border-color:#16e08d !important; color:#16e08d !important;}
        .score-avg  {border-color:#ffc02a !important; color:#ffc02a !important;}
        .score-bad  {border-color:#ff6070 !important; color:#ff6070 !important;}
        .content-preview {
            white-space: pre-wrap;
            border: 1px solid rgba(255,255,255,.16);
            border-radius: 16px;
            padding: 18px;
            line-height: 1.7;
            background: rgba(255,255,255,.06);
            max-height: 520px;
            overflow-y: auto;
        }
        .mini-card {
            border: 1px solid rgba(255,255,255,.16);
            border-radius: 16px;
            background: rgba(255,255,255,.065);
            padding: 16px 18px;
            margin: 8px 0 14px 0;
        }
        input, textarea, select {
            color: #ffffff !important;
            background: rgba(255,255,255,.08) !important;
        }
        div[data-baseweb="popover"] * {
            color: #ffffff !important;
            background: #1a1f4a !important;
        }
        .stAlert, .stInfo, .stSuccess, .stWarning, .stError {
            border-radius: 16px !important;
        }
        details {
            color: #ffffff !important;
        }
        details > summary {
            color: #ffffff !important;
            cursor: pointer !important;
            padding: 8px 0 !important;
            margin: 0 !important;
            user-select: none !important;
            list-style: none !important;
        }
        details > summary::-webkit-details-marker {
            display: none !important;
        }
        details > summary::marker {
            display: none !important;
        }
        div[data-testid="stExpander"] {
            color: #ffffff !important;
        }
        div[data-testid="stExpander"] button {
            color: #ffffff !important;
        }
         details summary {
            display: flex !important;
            align-items: center !important;
            white-space: normal !important;
        }
        details summary span {
            color: #ffffff !important;
            display: inline !important;
            margin-left: 0px !important;
            
        }
        /* Hide the keyboard_arrow_right icon rendered as text */
        div[data-testid="stExpander"] summary svg {
            display: none !important;
            
        }
        div[data-testid="stExpander"] details > summary > span:first-child {
            display: none !important;
        }
        details > summary > div[data-testid="stExpanderToggleIcon"] {
            display: none !important;
        }
                </style>
        """,
        unsafe_allow_html=True,
    )


inject_css()


# =========================================================
# Helpers
# =========================================================
def analyze_document(uploaded_file):
    if uploaded_file is None:
        return None
    if not uploaded_file.name.lower().endswith(".docx"):
        return {"error": "Please upload a .docx file."}

    with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as tmp:
        tmp.write(uploaded_file.getbuffer())
        tmp.flush()
        temp_path = tmp.name

    try:
        parsed_data = extract_docx_data(temp_path)
    finally:
        try:
            os.remove(temp_path)
        except OSError:
            pass

    if isinstance(parsed_data, dict) and "error" in parsed_data:
        return {"error": parsed_data["error"]}

    engine = CRScoringEngine(parsed_data)
    quality_report = engine.evaluate()
    rag_summary = build_rag_summary(parsed_data)

    return {
        "parsed_data": parsed_data,
        "quality_report": quality_report,
        "rag_summary": rag_summary,
        "filename": uploaded_file.name,
        "timestamp": datetime.now().strftime("%b %d, %Y • %I:%M %p"),
    }


def safe(text):
    return html.escape(str(text or ""))


def score_class(score: float) -> str:
    if score >= 80:
        return "score-good"
    if score >= 60:
        return "score-avg"
    return "score-bad"


def build_dimension_table(report: dict) -> pd.DataFrame:
    table = report.get("dimension_weight_table") or []
    if table:
        df = pd.DataFrame(table)
    else:
        rows = []
        dim_scores = report.get("scores", {}) or {}
        for dim, weight in DIMENSION_WEIGHTS.items():
            score = float(dim_scores.get(dim, 0) or 0)
            rows.append({
                "Dimension": dim,
                "Weight (%)": round(weight * 100, 2),
                "Score (%)": round(score, 2),
                "Contribution to Final Score": round(score * weight, 2),
            })
        df = pd.DataFrame(rows)
    if "Weighted Contribution" in df.columns:
        df = df.rename(columns={"Weighted Contribution": "Contribution to Final Score"})
    return df


def build_parameter_table(report: dict) -> pd.DataFrame:
    rows = []
    for param, data in (report.get("breakdown") or {}).items():
        rows.append({
            "Parameter": param,
            "Status": data.get("status", ""),
            "Score (%)": data.get("score", 0),
            "Feedback": data.get("feedback", ""),
            "Evidence": data.get("evidence", ""),
        })
    return pd.DataFrame(rows)


def build_defect_table(report: dict) -> pd.DataFrame:
    rows = []
    for name, data in (report.get("defect_results") or {}).items():
        rows.append({
            "Defect Check": name,
            "Status": data.get("status", ""),
            "Quality Score (%)": round(float(data.get("score", 0) or 0) * 100, 1),
            "Count": data.get("count", 0),
            "Rate": data.get("rate", ""),
            "Feedback": data.get("feedback", ""),
            "Evidence": str(data.get("evidence", ""))[:600],
        })
    return pd.DataFrame(rows)


def summarize_dimensions(dim_scores: dict):
    ordered = sorted(dim_scores.items(), key=lambda x: float(x[1]), reverse=True)
    strengths = ordered[:3]
    weaknesses = sorted(dim_scores.items(), key=lambda x: float(x[1]))[:3]
    return strengths, weaknesses


def parsed_content_text(parsed_data: dict) -> str:
    paragraphs = parsed_data.get("paragraphs", []) or []
    sections = parsed_data.get("sections", {}) or {}
    chunks = []
    if sections:
        for heading, paras in sections.items():
            if heading:
                chunks.append(f"\n### {heading}")
            chunks.extend(str(p) for p in paras if str(p).strip())
    else:
        chunks.extend(str(p) for p in paragraphs if str(p).strip())
    text = "\n".join(chunks).strip()
    return text or "No paragraph/section text extracted. Check the Header Fields and Tables views below."


def table_to_dataframe(table: dict) -> pd.DataFrame:
    rows = []
    for row in table.get("rows", []) or []:
        rows.append([cell.get("text", "") for cell in row if not cell.get("merged")])
    if not rows:
        return pd.DataFrame()
    width = max(len(r) for r in rows)
    normalized = [r + [""] * (width - len(r)) for r in rows]
    return pd.DataFrame(normalized)


# =========================================================
# Page shell and header
# =========================================================
# st.markdown('<div class="site-shell">', unsafe_allow_html=True)
# st.markdown('<div class="hero">', unsafe_allow_html=True)
if LOGO_PATH.exists():
    left, middle, right = st.columns([2, 1, 2])
    with middle:
        st.image(str(LOGO_PATH), use_container_width=True)
st.markdown(
    """
    <div class="site-title hero" >CR Quality Measurement System</div>
    <div class="site-sub">
        This system evaluates real Change Request documents by extracting their content, detecting required CR parameters,
        checking NLP quality defects, mapping the evidence to quality dimensions, and calculating a weighted quality score.
        The goal is to help business analysts, project managers, and QA teams identify weak CRs before development starts.
    </div>
    """,
    unsafe_allow_html=True,
)
st.markdown('</div>', unsafe_allow_html=True)

st.markdown('<hr>', unsafe_allow_html=True)
# =========================================================
# Upload + Status row
# =========================================================
upload_col, quick_col = st.columns([0.50, 0.50], gap="large")

with upload_col:
    st.markdown('<div style="margin-top: 1.5rem;"><div class="section-title"> Upload & Analyze</div>', unsafe_allow_html=True)
    st.markdown(
        '<div class="section-help">Upload one DOCX Change Request document. The system will parse header fields, sections, tables, '
        'quality parameters, NLP defect checks, recommendations, and a readable report view.</div>',
        unsafe_allow_html=True,
    )
    uploaded_file = st.file_uploader("Choose or drag a .docx file here", type=["docx"])
    analyze_clicked = st.button("Analyze Document", use_container_width=True)
    st.caption("Documents are processed locally in this Streamlit session.")
    st.markdown('</div>', unsafe_allow_html=True)

with quick_col:
    st.markdown('<div style="margin-top: 1.5rem;"><div class="section-title"> Current Status</div>', unsafe_allow_html=True)
    if st.session_state.analysis and "error" not in st.session_state.analysis:
        report = st.session_state.analysis["quality_report"]
        overall = float(report.get("Total Quality Score", 0))
        grade = report.get("Grade", "N/A")
        a, b, c = st.columns(3)
        a.metric("Final Score", f"{overall:.1f}")
        b.metric("Decision", grade)
        c.metric("Defect Penalty", f"{float(report.get('Defect Penalty', 0)):.1f}")
        st.markdown(
            f"<span class='summary-pill {score_class(overall)}'>Current document: {safe(st.session_state.analysis['filename'])}</span>",
            unsafe_allow_html=True,
        )
    else:
        st.info("No document analyzed yet. Upload a file and click Analyze Document.")
        st.markdown("<span class='summary-pill'>Waiting for document</span>", unsafe_allow_html=True)
    st.markdown('</div>', unsafe_allow_html=True)

if analyze_clicked:
    if uploaded_file:
        with st.spinner("Analyzing document content, CR parameters, and NLP quality defects..."):
            analysis = analyze_document(uploaded_file)
            st.session_state.analysis = analysis
            st.session_state.question_answer = None
            if analysis and "error" not in analysis:
                report = analysis["quality_report"]
                st.session_state.recent_reports.insert(0, {
                    "filename": analysis["filename"],
                    "score": report.get("Total Quality Score", 0),
                    "grade": report.get("Grade", "N/A"),
                    "timestamp": analysis["timestamp"],
                })
                st.session_state.recent_reports = st.session_state.recent_reports[:5]
        st.rerun()
    else:
        st.warning("Please upload a DOCX file first.")


# =========================================================
# Top-level tabs
# =========================================================
top_tabs = st.tabs([
    "Report View",
    "Weighted Dimensions",
    "Parameter Evidence",
    "NLP Defect Checks",
    "Recommendations",
    "Document Evidence Q&A",
])

if st.session_state.analysis:
    if "error" in st.session_state.analysis:
        st.error(st.session_state.analysis["error"])
    else:
        analysis = st.session_state.analysis
        parsed = analysis["parsed_data"]
        report = analysis["quality_report"]
        overall = float(report.get("Total Quality Score", 0))
        grade = report.get("Grade", "N/A")
        dim_scores = report.get("scores", {}) or {}
        dim_df = build_dimension_table(report)
        param_df = build_parameter_table(report)
        defect_df = build_defect_table(report)
        strengths, weaknesses = summarize_dimensions(dim_scores)

        with top_tabs[0]:
            st.markdown('<div style="margin-top: 1rem;"><div class="section-title"> Uploaded Document Report View</div>', unsafe_allow_html=True)
            st.markdown(
                '<div class="section-help">This view shows the content that the system extracted from the uploaded CR document. '
                'It helps the user verify that the parser read the correct CR number, subject, sections, and tables before trusting the score.</div>',
                unsafe_allow_html=True,
            )
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Final Score", f"{overall:.1f}/100")
            m2.metric("Grade", grade)
            m3.metric("Base Score", f"{float(report.get('Base Quality Score', overall)):.1f}")
            m4.metric("Defect Penalty", f"{float(report.get('Defect Penalty', 0)):.1f}")

            header_fields = parsed.get("header_fields", {}) or {}
            metadata = parsed.get("metadata", {}) or {}
            h1, h2 = st.columns([1, 1], gap="large")
            with h1:
                st.markdown("### Header Fields Detected")
                if header_fields:
                    st.dataframe(pd.DataFrame([{"Field": k, "Value": v} for k, v in header_fields.items()]), use_container_width=True, hide_index=True)
                else:
                    st.warning("No header fields were detected.")
            with h2:
                st.markdown("### File Metadata")
                meta_rows = [
                    {"Item": "Filename", "Value": analysis["filename"]},
                    {"Item": "Analyzed At", "Value": analysis["timestamp"]},
                    {"Item": "Author", "Value": metadata.get("author", "")},
                    {"Item": "Created", "Value": metadata.get("created", "")},
                    {"Item": "Modified", "Value": metadata.get("modified", "")},
                    {"Item": "Size KB", "Value": metadata.get("file_size_kb", "")},
                ]
                st.dataframe(pd.DataFrame(meta_rows), use_container_width=True, hide_index=True)

            st.markdown(f"<div class='section-title'>Extracted Section Content</div>", unsafe_allow_html=True)
            content = parsed_content_text(parsed)
            st.markdown(f"<div class='content-preview'>{safe(content[:12000])}</div>", unsafe_allow_html=True)

            st.markdown(f"<div class='section-title' style='margin-top: 1rem;margin-bottom: 1rem;'>View extracted tables</div>", unsafe_allow_html=True)
            with st.expander("View extracted tables", expanded=False):
                tables = parsed.get("tables", []) or []
                if not tables:
                    st.info("No tables detected.")
                for i, table in enumerate(tables[:10], start=1):
                    st.markdown(f"**Table {i}**")
                    df = table_to_dataframe(table)
                    if not df.empty:
                        st.dataframe(df, use_container_width=True, hide_index=True)
            st.markdown('</div>', unsafe_allow_html=True)

        with top_tabs[1]:
            st.markdown('<div ><div class="section-title"> Weighted Quality Dimensions</div>', unsafe_allow_html=True)
            k1, k2, k3 = st.columns(3)
            k1.metric("Final Weighted Score", f"{overall:.1f} / 100")
            k2.metric("Decision / Grade", grade)
            k3.metric("Scoring Method", "Σ Dimension × Weight − Defect Penalty")

            st.markdown("### Dimension Weights & Scores")
            st.caption("Each row shows the dimension weight, achieved score, and contribution to the final document quality score.")
            st.dataframe(dim_df, use_container_width=True, hide_index=True)

            st.markdown("### Per-Dimension Progress")
            progress_cols = st.columns(4)
            for i, dim in enumerate(DIMENSION_WEIGHTS.keys()):
                with progress_cols[i % 4]:
                    score = float(dim_scores.get(dim, 0) or 0)
                    weight_pct = round(DIMENSION_WEIGHTS[dim] * 100)
                    st.markdown(f"**{dim}**")
                    st.progress(max(0.0, min(score / 100, 1.0)))
                    st.caption(f"Score: {score:.1f}% | Weight: {weight_pct}%")

            c1, c2 = st.columns(2)
            with c1:
                st.markdown("### Strongest Dimensions")
                for name, value in strengths:
                    st.success(f"**{name}**: {float(value):.1f}%")
            with c2:
                st.markdown("### Weakest Dimensions")
                for name, value in weaknesses:
                    st.warning(f"**{name}**: {float(value):.1f}%")

            st.markdown("### Export Report")
            ex1, ex2 = st.columns(2)
            with ex1:
                st.download_button(
                    "Download CSV Report",
                    data=quality_report_to_csv(report),
                    file_name=f"{os.path.splitext(analysis['filename'])[0]}_quality_report.csv",
                    mime="text/csv",
                    use_container_width=True,
                )
            with ex2:
                st.download_button(
                    "Download JSON Report",
                    data=quality_report_to_json(report),
                    file_name=f"{os.path.splitext(analysis['filename'])[0]}_quality_report.json",
                    mime="application/json",
                    use_container_width=True,
                )
            st.markdown('</div>', unsafe_allow_html=True)

        with top_tabs[2]:
            st.markdown('<div ><div class="section-title"> Parameter Evidence</div>', unsafe_allow_html=True)
            st.caption("Filter and search detected CR parameters, their status, score, feedback, and extracted evidence.")
            f1, f2, f3 = st.columns([1, 1, 2])
            with f1:
                status_filter = st.selectbox("Filter by Status", ["All", "PRESENT", "PARTIAL", "MISSING"])
            with f2:
                min_score = st.slider("Minimum Score (%)", 0, 100, 0, 5)
            with f3:
                search_text = st.text_input("Search parameters / feedback", placeholder="e.g. impact, risk, approval")

            filtered = param_df.copy()
            if not filtered.empty:
                if status_filter != "All":
                    filtered = filtered[filtered["Status"].str.upper() == status_filter]
                filtered = filtered[pd.to_numeric(filtered["Score (%)"], errors="coerce").fillna(0) >= min_score]
                if search_text.strip():
                    q = search_text.strip().lower()
                    mask = filtered.apply(lambda row: q in " ".join(row.astype(str)).lower(), axis=1)
                    filtered = filtered[mask]
            st.caption(f"Showing {len(filtered)} of {len(param_df)} parameters")
            st.dataframe(filtered, use_container_width=True, hide_index=True)

            with st.expander("Quick view: missing & partial items only", expanded=True):
                issue_df = param_df[param_df["Status"].str.upper().isin(["MISSING", "PARTIAL"])] if not param_df.empty else pd.DataFrame()
                if issue_df.empty:
                    st.success("All parameters are present — no gaps detected.")
                else:
                    for _, row in issue_df.iterrows():
                        st.markdown(f"**{row['Parameter']}** — {row['Status']} ({row['Score (%)']}%)")
                        st.caption(row["Feedback"])
                        if str(row.get("Evidence", "")).strip():
                            st.code(str(row["Evidence"])[:350], language=None)
            st.markdown('</div>', unsafe_allow_html=True)

        with top_tabs[3]:
            st.markdown('<div ><div class="section-title"> NLP Defect Checks</div>', unsafe_allow_html=True)
            st.markdown(
                '<div class="section-help">These checks add the proposal-required text-analysis layer: ambiguity, non-testable statements, '
                'acceptance-criteria evidence, duplication/similarity, and simple inconsistency indicators.</div>',
                unsafe_allow_html=True,
            )
            if defect_df.empty:
                st.info("No defect check results available.")
            else:
                st.dataframe(defect_df, use_container_width=True, hide_index=True)
                with st.expander("Detailed defect evidence", expanded=True):
                    for name, data in (report.get("defect_results") or {}).items():
                        st.markdown(f"### {name}")
                        st.caption(data.get("feedback", ""))
                        evidence = data.get("evidence", [])
                        if evidence:
                            for item in evidence[:8]:
                                st.code(str(item), language=None)
                        else:
                            st.success("No evidence of this defect was detected.")
            st.markdown('</div>', unsafe_allow_html=True)

        with top_tabs[4]:
            st.markdown('<div ><div class="section-title">Improvement Recommendations</div>', unsafe_allow_html=True)
            st.caption("Recommendations are prioritised from weak dimensions, missing CR parameters, and NLP defect checks.")
            recs = report.get("recommendations") or []
            if recs:
                for idx, rec in enumerate(recs[:20], 1):
                    st.warning(f"**{idx}.** {rec}")
            else:
                st.success("No critical recommendations — the CR quality evidence is strong.")
            st.markdown('</div>', unsafe_allow_html=True)

        with top_tabs[5]:
            st.markdown('<div ><div class="section-title"> Document Evidence Q&A</div>', unsafe_allow_html=True)
            st.caption("Ask a question about the uploaded CR document. Example: Why is completeness low? What risk information is missing? Who approved this CR?")
            question = st.text_input("Your question", placeholder="Example: Why is completeness low?", key="qa_question_box")
            if st.button("Get Answer", use_container_width=True, key="qa_btn"):
                if question.strip():
                    cr_match = re.search(r"CR-\d{4}-\d+", question)
                    if cr_match:
                        asked_cr = cr_match.group(0)
                        current_filename = analysis["filename"]
                        if asked_cr not in current_filename:
                            st.warning(f"You asked about `{asked_cr}`, but the current document is `{current_filename}`.")
                            st.stop()
                    with st.spinner("Searching document evidence..."):
                        st.session_state.question_answer = answer_question(question, analysis["parsed_data"])
                else:
                    st.warning("Please enter a question.")

            if st.session_state.get("question_answer"):
                ans = st.session_state.question_answer
                st.markdown("**Answer:**")
                st.info(ans["answer"])
                if ans.get("relevant_context"):
                    with st.expander("Source evidence"):
                        for chunk in ans["relevant_context"]:
                            st.markdown(f"- **{chunk['source']}**: {chunk['text'][:240]}...")
            st.markdown('</div>', unsafe_allow_html=True)
else:
    for tab in top_tabs:
        with tab:
            st.info("Upload a Change Request document and click Analyze Document to see results here.")


# =========================================================
# Recent reports at bottom
# =========================================================
if st.session_state.recent_reports:
    st.markdown('<div style="margin-top: 1rem;"><div class="section-title">Recent Reports</div>', unsafe_allow_html=True)
    recent_rows = []
    for rep in st.session_state.recent_reports:
        recent_rows.append({
            "File": rep["filename"],
            "Score": round(float(rep["score"]), 1),
            "Decision": rep["grade"],
            "Time": rep["timestamp"],
        })
    st.dataframe(pd.DataFrame(recent_rows), use_container_width=True, hide_index=True)
    st.markdown('</div>', unsafe_allow_html=True)

st.markdown("</div>", unsafe_allow_html=True)
