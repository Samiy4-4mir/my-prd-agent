import io
import json
import os
import re
from datetime import datetime

import streamlit as st
from docx import Document
from dotenv import load_dotenv
from fpdf import FPDF
from google import genai
from google.genai import types
from google.genai.errors import APIError
from pypdf import PdfReader

load_dotenv()

GOOGLE_API_KEY = os.getenv("GOOGLE_API_KEY")

st.set_page_config(
    page_title="ReqLens — PRD Quality Auditor",
    page_icon="🌿",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
        .stApp {
            background: radial-gradient(circle at top right, #ecfdf5 0%, #f8fafc 45%, #f1f5f9 100%);
        }
        [data-testid="stSidebar"] {
            background: linear-gradient(180deg, #134e4a 0%, #0f172a 100%);
        }
        [data-testid="stSidebar"] * {
            color: #f0fdfa !important;
        }
        .req-banner {
            background: linear-gradient(120deg, #0d9488 0%, #059669 55%, #047857 100%);
            color: #ffffff;
            padding: 22px 26px;
            border-radius: 18px;
            margin-bottom: 18px;
            box-shadow: 0 8px 20px rgba(13, 148, 136, 0.22);
        }
        .req-banner h1 {
            color: #ffffff !important;
            font-size: 1.9rem;
            margin: 0 0 4px 0;
            font-weight: 800;
        }
        .req-banner p {
            color: #ccfbf1;
            margin: 0;
            font-size: 0.98rem;
        }
        .audit-card {
            background: #ffffff;
            color: #0f172a;
            border: 1px solid #cbd5e1;
            border-top: 4px solid #0d9488;
            border-radius: 14px;
            padding: 16px 20px;
            margin-bottom: 14px;
            box-shadow: 0 3px 10px rgba(15, 23, 42, 0.05);
        }
        .audit-card * {
            color: #0f172a;
        }
        .audit-card-high {
            border-top-color: #dc2626;
        }
        .audit-card-medium {
            border-top-color: #d97706;
        }
        .audit-card-low {
            border-top-color: #059669;
        }
        .sev-pill {
            display: inline-block;
            padding: 2px 10px;
            border-radius: 8px;
            font-size: 0.75rem;
            font-weight: 700;
            margin-left: 8px;
        }
        .sev-high {
            background: #fee2e2;
            color: #991b1b;
        }
        .sev-medium {
            background: #fef3c7;
            color: #92400e;
        }
        .sev-low {
            background: #d1fae5;
            color: #065f46;
        }
        .req-snippet {
            background: #f1f5f9;
            border-left: 3px solid #0d9488;
            padding: 9px 13px;
            border-radius: 6px;
            margin: 8px 0 12px 0;
            font-family: monospace;
            font-size: 0.9rem;
            color: #1e293b;
        }
        .kpi-box {
            background: #ffffff;
            border: 1px solid #e2e8f0;
            border-radius: 14px;
            padding: 14px 16px;
            text-align: center;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
        }
        .kpi-num {
            font-size: 1.75rem;
            font-weight: 800;
            color: #0f766e;
            line-height: 1.2;
        }
        .kpi-label {
            font-size: 0.85rem;
            color: #475569;
            margin-top: 2px;
        }
    </style>
    """,
    unsafe_allow_html=True,
)

SYSTEM_PROMPT = """You are a single AI agent analyzing a Product Requirements Document (PRD).
Find:
1. Ambiguous requirements (unclear words like "fast", "quick", "user-friendly", "scalable" with no exact measurement).
2. Inconsistent requirements (two requirements in the PRD that contradict each other).
3. Incomplete requirements (missing inputs, outputs, conditions, or acceptance criteria).

Rules:
- Only analyze what is written in the PRD. Do not invent requirements.
- Distinguish ambiguity (vague wording) from incompleteness (missing details/criteria).
- Do not invent business rules or numbers; use placeholders like [specify time] when suggesting improvements.
- Assign severity ("High", "Medium", or "Low") and explain why.

Return ONLY valid JSON in this exact format:
{
  "prd_overview": "Short summary of the PRD",
  "total_requirements": 0,
  "ambiguous_requirements": [
    {
      "requirement_id": "FR-01",
      "original_text": "Exact text from PRD",
      "reason": "Why it is ambiguous",
      "missing_information": "What is missing",
      "severity": "High",
      "severity_rationale": "Why this severity",
      "clarification_question": "Question for stakeholder",
      "suggested_improvement": "Improved requirement text"
    }
  ],
  "inconsistent_requirements": [
    {
      "requirement_ids": ["FR-01", "FR-02"],
      "conflicting_statements": ["Statement 1", "Statement 2"],
      "reason": "Why they conflict",
      "severity": "High",
      "severity_rationale": "Why this severity",
      "clarification_question": "Question to resolve conflict",
      "suggested_resolution": "Possible resolution without deciding for the user"
    }
  ],
  "incomplete_requirements": [
    {
      "requirement_id": "FR-03",
      "original_text": "Exact text from PRD",
      "missing_information": "What details are missing",
      "reason": "Why it is incomplete",
      "severity": "Medium",
      "severity_rationale": "Why this severity",
      "clarification_question": "Question for stakeholder",
      "suggested_improvement": "Improved requirement text"
    }
  ],
  "analysis_summary": "Overall summary of findings"
}
"""


def sev_badge(severity: str) -> str:
    s = (severity or "Low").strip().capitalize()
    if s == "High":
        return '<span class="sev-pill sev-high">HIGH</span>'
    if s == "Medium":
        return '<span class="sev-pill sev-medium">MEDIUM</span>'
    return '<span class="sev-pill sev-low">LOW</span>'


def sev_card(severity: str) -> str:
    s = (severity or "Low").strip().lower()
    if s in ("high", "medium", "low"):
        return f"audit-card audit-card-{s}"
    return "audit-card audit-card-low"


def extract_text(uploaded_file) -> str:
    name = uploaded_file.name.lower()
    data = uploaded_file.read()
    if not data:
        raise ValueError("Uploaded file is empty.")

    if name.endswith(".txt"):
        return data.decode("utf-8", errors="ignore").strip()

    if name.endswith(".pdf"):
        reader = PdfReader(io.BytesIO(data))
        text = "\n".join((p.extract_text() or "") for p in reader.pages).strip()
        if not text:
            raise ValueError("Could not read text from PDF.")
        return text

    if name.endswith(".docx"):
        doc = Document(io.BytesIO(data))
        lines = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                cells = [c.text.strip() for c in row.cells if c.text.strip()]
                if cells:
                    lines.append(" | ".join(cells))
        text = "\n".join(lines).strip()
        if not text:
            raise ValueError("Could not read text from DOCX.")
        return text

    raise ValueError("Unsupported file type. Please use PDF, DOCX, or TXT.")


def analyze_prd(prd_text: str) -> dict:
    key = API_KEY or os.getenv("GEMINI_API_KEY")
    if not key:
        raise ValueError("API key is missing.")

    client = genai.Client(api_key=key)
    models_to_try = ["gemini-3.8-flash", "gemini-3.8-flash-lite"]
    last_error = None

    response = None
    for model_name in models_to_try:
        try:
            response = client.models.generate_content(
                model=model_name,
                contents=f"Analyze this PRD:\n\n{prd_text}",
                config=types.GenerateContentConfig(
                    system_instruction=SYSTEM_PROMPT,
                    temperature=0.1,
                    response_mime_type="application/json",
                ),
            )
            break
        except APIError as e:
            last_error = e
            if getattr(e, "code", None) == 404:
                continue
            raise

    if response is None:
        raise RuntimeError(f"Could not find an available Gemini model: {last_error}")

    raw = (response.text or "").strip()
    cleaned = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw).strip()
    parsed = json.loads(cleaned)

    return {
        "prd_overview": parsed.get("prd_overview", ""),
        "total_requirements": int(parsed.get("total_requirements", 0) or 0),
        "ambiguous_requirements": parsed.get("ambiguous_requirements") or [],
        "inconsistent_requirements": parsed.get("inconsistent_requirements") or [],
        "incomplete_requirements": parsed.get("incomplete_requirements") or [],
        "analysis_summary": parsed.get("analysis_summary", ""),
    }


def clean_pdf_text(text: str) -> str:
    return (text or "").encode("latin-1", errors="replace").decode("latin-1")


def build_pdf(report: dict) -> bytes:
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()

    pdf.set_font("Helvetica", "B", 15)
    pdf.cell(0, 10, "ReqLens - PRD Audit Report", ln=True)
    pdf.set_font("Helvetica", "", 9)
    pdf.cell(0, 6, clean_pdf_text(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}"), ln=True)
    pdf.ln(4)

    def section(title: str, body: str):
        pdf.set_font("Helvetica", "B", 12)
        pdf.cell(0, 8, clean_pdf_text(title), ln=True)
        pdf.set_font("Helvetica", "", 10)
        pdf.multi_cell(0, 5.5, clean_pdf_text(body))
        pdf.ln(3)

    amb = report["ambiguous_requirements"]
    inc = report["inconsistent_requirements"]
    comp = report["incomplete_requirements"]

    section("1. PRD Overview", report["prd_overview"])
    section(
        "2. Summary Counts",
        f"Total Requirements: {report['total_requirements']}\n"
        f"Ambiguous: {len(amb)} | Inconsistent: {len(inc)} | Incomplete: {len(comp)}",
    )

    amb_lines = [
        f"[{x.get('requirement_id', '')}] ({x.get('severity', '')}) {x.get('original_text', '')}\n"
        f"Reason: {x.get('reason', '')} | Missing: {x.get('missing_information', '')}\n"
        f"Why Severity: {x.get('severity_rationale', '')}\n"
        f"Question: {x.get('clarification_question', '')}\n"
        f"Improvement: {x.get('suggested_improvement', '')}\n"
        for x in amb
    ]
    section("3. Ambiguous Requirements", "\n".join(amb_lines) if amb_lines else "None found.")

    inc_lines = [
        f"[{', '.join(x.get('requirement_ids', []))}] ({x.get('severity', '')})\n"
        f"Conflicts: {' vs '.join(x.get('conflicting_statements', []))}\n"
        f"Reason: {x.get('reason', '')} | Why Severity: {x.get('severity_rationale', '')}\n"
        f"Question: {x.get('clarification_question', '')}\n"
        f"Resolution: {x.get('suggested_resolution', '')}\n"
        for x in inc
    ]
    section("4. Inconsistent Requirements", "\n".join(inc_lines) if inc_lines else "None found.")

    comp_lines = [
        f"[{x.get('requirement_id', '')}] ({x.get('severity', '')}) {x.get('original_text', '')}\n"
        f"Missing: {x.get('missing_information', '')} | Reason: {x.get('reason', '')}\n"
        f"Why Severity: {x.get('severity_rationale', '')}\n"
        f"Question: {x.get('clarification_question', '')}\n"
        f"Improvement: {x.get('suggested_improvement', '')}\n"
        for x in comp
    ]
    section("5. Incomplete Requirements", "\n".join(comp_lines) if comp_lines else "None found.")

    section("6. Final Audit Summary", report["analysis_summary"])
    return bytes(pdf.output())


with st.sidebar:
    st.markdown("## 🌿 ReqLens")
    st.caption("Single-Agent PRD Audit Tool")
    st.markdown("---")
    source_choice = st.radio(
        "Input Source",
        ["Paste PRD Text", "Upload Document"],
    )
    st.markdown("---")
    st.markdown("**Checks Performed:**")
    st.markdown("- Vague / Ambiguous wording")
    st.markdown("- Contradictory statements")
    st.markdown("- Missing criteria / details")
    if "report" in st.session_state:
        st.markdown("---")
        st.download_button(
            "⬇️ Export PDF Report",
            data=build_pdf(st.session_state["report"]),
            file_name="ReqLens_PRD_Audit.pdf",
            mime="application/pdf",
            use_container_width=True,
        )

st.markdown(
    """
    <div class="req-banner">
        <h1>🌿 ReqLens — PRD Quality Auditor</h1>
        <p>Automated single-agent review for requirement clarity, consistency, and completeness.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

prd_text = ""

if source_choice == "Upload Document":
    uploaded = st.file_uploader("Upload PRD File (PDF, DOCX, TXT)", type=["pdf", "docx", "txt"])
    if uploaded is not None:
        try:
            prd_text = extract_text(uploaded)
            st.success(f"Ready: {uploaded.name}")
            with st.expander("View Document Content"):
                st.code(prd_text, language=None)
        except Exception as e:
            st.error(str(e))
else:
    prd_text = st.text_area(
        "Paste Product Requirements Document",
        height=210,
        placeholder="Paste your functional and non-functional requirements here...",
    )

col_btn, col_clear = st.columns([1, 5])
with col_btn:
    run_audit = st.button("Run Audit", type="primary", use_container_width=True)
with col_clear:
    if "report" in st.session_state and st.button("Clear Results"):
        del st.session_state["report"]
        st.rerun()

if run_audit:
    if not prd_text.strip():
        st.warning("Please enter PRD text or upload a file before running the audit.")
    else:
        with st.spinner("Auditing requirements..."):
            try:
                st.session_state["report"] = analyze_prd(prd_text)
            except Exception as e:
                st.error(f"Error: {e}")

if "report" in st.session_state:
    rep = st.session_state["report"]
    amb = rep["ambiguous_requirements"]
    inc = rep["inconsistent_requirements"]
    comp = rep["incomplete_requirements"]

    st.markdown("---")
    st.markdown("### Audit Overview")
    st.markdown(f"**{rep['prd_overview']}**")

    m1, m2, m3, m4 = st.columns(4)
    for col, num, label in [
        (m1, rep["total_requirements"], "Total Requirements"),
        (m2, len(amb), "Ambiguous"),
        (m3, len(inc), "Inconsistent"),
        (m4, len(comp), "Incomplete"),
    ]:
        with col:
            st.markdown(
                f'<div class="kpi-box"><div class="kpi-num">{num}</div><div class="kpi-label">{label}</div></div>',
                unsafe_allow_html=True,
            )

    st.markdown("")
    t_amb, t_inc, t_comp, t_sum = st.tabs(
        [
            f"Ambiguous ({len(amb)})",
            f"Inconsistent ({len(inc)})",
            f"Incomplete ({len(comp)})",
            "Final Summary",
        ]
    )

    with t_amb:
        if not amb:
            st.info("No ambiguous requirements detected.")
        for item in amb:
            st.markdown(
                f"""
                <div class="{sev_card(item.get('severity', ''))}">
                    <div><strong>{item.get('requirement_id', '')}</strong>{sev_badge(item.get('severity', ''))}</div>
                    <div class="req-snippet">{item.get('original_text', '')}</div>
                    <div><strong>Issue:</strong> {item.get('reason', '')}</div>
                    <div><strong>Missing Information:</strong> {item.get('missing_information', '')}</div>
                    <div><strong>Severity Reason:</strong> {item.get('severity_rationale', '')}</div>
                    <div><strong>Clarification Question:</strong> {item.get('clarification_question', '')}</div>
                    <div><strong>Suggested Revision:</strong> {item.get('suggested_improvement', '')}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )

    with t_inc:
        if not inc:
            st.info("No inconsistent requirements detected.")
        for item in inc:
            ids = ", ".join(item.get("requirement_ids", []))
            quotes = "".join(
                f'<div class="req-snippet">{s}</div>' for s in item.get("conflicting_statements", [])
            )
            st.markdown(
                f"""
                <div class="{sev_card(item.get('severity', ''))}">
                    <div><strong>{ids}</strong>{sev_badge(item.get('severity', ''))}</div>
                    {quotes}
                    <div><strong>Conflict Reason:</strong> {item.get('reason', '')}</div>
                    <div><strong>Severity Reason:</strong> {item.get('severity_rationale', '')}</div>
                    <div><strong>Clarification Question:</strong> {item.get('clarification_question', '')}</div>
                    <div><strong>Suggested Resolution:</strong> {item.get('suggested_resolution', '')}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )

    with t_comp:
        if not comp:
            st.info("No incomplete requirements detected.")
        for item in comp:
            st.markdown(
                f"""
                <div class="{sev_card(item.get('severity', ''))}">
                    <div><strong>{item.get('requirement_id', '')}</strong>{sev_badge(item.get('severity', ''))}</div>
                    <div class="req-snippet">{item.get('original_text', '')}</div>
                    <div><strong>Missing Details:</strong> {item.get('missing_information', '')}</div>
                    <div><strong>Reason:</strong> {item.get('reason', '')}</div>
                    <div><strong>Severity Reason:</strong> {item.get('severity_rationale', '')}</div>
                    <div><strong>Clarification Question:</strong> {item.get('clarification_question', '')}</div>
                    <div><strong>Suggested Revision:</strong> {item.get('suggested_improvement', '')}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )

    with t_sum:
        st.markdown(
            f"""
            <div class="audit-card audit-card-low">
                <strong>Overall Audit Summary</strong>
                <p style="margin-top:8px;">{rep["analysis_summary"]}</p>
            </div>
            """,
            unsafe_allow_html=True,
        )
