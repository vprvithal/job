import streamlit as st
import anthropic
import pypdf
import pdfplumber
from docx import Document as DocxDocument
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
import io
import json
import re

# ─── Page Config ────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="AI Resume Tailor",
    page_icon="📄",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ─── Custom CSS ─────────────────────────────────────────────────────────────
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&display=swap');

    html, body, [class*="css"] {
        font-family: 'Inter', sans-serif;
    }

    .main { background: #0f1117; }

    .stApp {
        background: linear-gradient(135deg, #0f1117 0%, #1a1d2e 100%);
    }

    /* Header */
    .hero-header {
        text-align: center;
        padding: 2.5rem 1rem 1.5rem;
        margin-bottom: 1rem;
    }
    .hero-title {
        font-size: 2.8rem;
        font-weight: 700;
        background: linear-gradient(90deg, #6C63FF, #48CAE4, #06D6A0);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        margin-bottom: 0.4rem;
    }
    .hero-sub {
        color: #8b8fa8;
        font-size: 1rem;
        font-weight: 400;
    }

    /* Step indicator */
    .step-bar {
        display: flex;
        justify-content: center;
        gap: 0.5rem;
        margin-bottom: 2rem;
        flex-wrap: wrap;
    }
    .step-item {
        display: flex;
        align-items: center;
        gap: 0.4rem;
        padding: 0.4rem 1rem;
        border-radius: 20px;
        font-size: 0.82rem;
        font-weight: 500;
    }
    .step-active {
        background: linear-gradient(90deg, #6C63FF22, #48CAE422);
        border: 1px solid #6C63FF;
        color: #a8a4ff;
    }
    .step-done {
        background: #06D6A022;
        border: 1px solid #06D6A066;
        color: #06D6A0;
    }
    .step-pending {
        background: #ffffff08;
        border: 1px solid #ffffff15;
        color: #555870;
    }

    /* Cards */
    .card {
        background: #1e2130;
        border: 1px solid #2d3250;
        border-radius: 16px;
        padding: 1.8rem;
        margin-bottom: 1.2rem;
    }
    .card-title {
        font-size: 1rem;
        font-weight: 600;
        color: #c8cad8;
        margin-bottom: 1rem;
        display: flex;
        align-items: center;
        gap: 0.5rem;
    }

    /* Score ring */
    .score-ring-wrap {
        text-align: center;
        padding: 1.5rem;
    }
    .score-big {
        font-size: 4rem;
        font-weight: 700;
        line-height: 1;
    }
    .score-label { color: #8b8fa8; font-size: 0.85rem; margin-top: 0.4rem; }

    /* Verdict banners */
    .verdict-yes {
        background: linear-gradient(90deg, #06D6A015, #06D6A005);
        border: 1px solid #06D6A055;
        border-radius: 12px;
        padding: 1.2rem 1.5rem;
        color: #06D6A0;
        font-weight: 600;
        font-size: 1rem;
        margin: 1rem 0;
    }
    .verdict-no {
        background: linear-gradient(90deg, #FF6B6B15, #FF6B6B05);
        border: 1px solid #FF6B6B55;
        border-radius: 12px;
        padding: 1.2rem 1.5rem;
        color: #FF6B6B;
        font-weight: 600;
        font-size: 1rem;
        margin: 1rem 0;
    }
    .verdict-maybe {
        background: linear-gradient(90deg, #FFB70015, #FFB70005);
        border: 1px solid #FFB70055;
        border-radius: 12px;
        padding: 1.2rem 1.5rem;
        color: #FFB700;
        font-weight: 600;
        font-size: 1rem;
        margin: 1rem 0;
    }

    /* Tags */
    .tag-green {
        display: inline-block;
        background: #06D6A020;
        border: 1px solid #06D6A055;
        color: #06D6A0;
        border-radius: 20px;
        padding: 2px 10px;
        font-size: 0.78rem;
        margin: 2px;
    }
    .tag-red {
        display: inline-block;
        background: #FF6B6B20;
        border: 1px solid #FF6B6B55;
        color: #FF6B6B;
        border-radius: 20px;
        padding: 2px 10px;
        font-size: 0.78rem;
        margin: 2px;
    }
    .tag-blue {
        display: inline-block;
        background: #48CAE420;
        border: 1px solid #48CAE455;
        color: #48CAE4;
        border-radius: 20px;
        padding: 2px 10px;
        font-size: 0.78rem;
        margin: 2px;
    }

    /* Diff view */
    .diff-wrap {
        background: #141620;
        border-radius: 10px;
        padding: 1.2rem;
        font-size: 0.87rem;
        line-height: 1.7;
        color: #c0c4d8;
        max-height: 420px;
        overflow-y: auto;
        white-space: pre-wrap;
        font-family: 'Inter', monospace;
    }

    /* Button overrides */
    .stButton > button {
        background: linear-gradient(90deg, #6C63FF, #48CAE4) !important;
        color: white !important;
        border: none !important;
        border-radius: 10px !important;
        padding: 0.6rem 1.6rem !important;
        font-weight: 600 !important;
        font-size: 0.9rem !important;
        transition: opacity 0.2s !important;
    }
    .stButton > button:hover { opacity: 0.88 !important; }

    .stDownloadButton > button {
        background: linear-gradient(90deg, #06D6A0, #048A81) !important;
        color: white !important;
        border: none !important;
        border-radius: 10px !important;
        padding: 0.6rem 1.6rem !important;
        font-weight: 600 !important;
        width: 100%;
    }

    /* File uploader */
    [data-testid="stFileUploader"] {
        background: #161828 !important;
        border: 2px dashed #2d3250 !important;
        border-radius: 12px !important;
    }

    /* Text inputs */
    .stTextInput input, .stTextArea textarea, .stSelectbox select {
        background: #161828 !important;
        border: 1px solid #2d3250 !important;
        border-radius: 10px !important;
        color: #c8cad8 !important;
    }

    /* Divider */
    hr { border-color: #2d3250 !important; }

    /* Spinner */
    .stSpinner > div { border-top-color: #6C63FF !important; }

    /* Section label */
    .section-label {
        font-size: 0.75rem;
        text-transform: uppercase;
        letter-spacing: 0.1em;
        color: #555870;
        font-weight: 600;
        margin-bottom: 0.5rem;
    }
</style>
""", unsafe_allow_html=True)

# ─── Helpers ────────────────────────────────────────────────────────────────
def extract_text_from_pdf(file_bytes: bytes) -> str:
    text = ""
    try:
        with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
            for page in pdf.pages:
                t = page.extract_text()
                if t:
                    text += t + "\n"
    except Exception:
        reader = pypdf.PdfReader(io.BytesIO(file_bytes))
        for page in reader.pages:
            text += page.extract_text() + "\n"
    return text.strip()

def extract_text_from_docx(file_bytes: bytes) -> str:
    doc = DocxDocument(io.BytesIO(file_bytes))
    return "\n".join(p.text for p in doc.paragraphs if p.text.strip())

def extract_resume_text(uploaded_file) -> str:
    file_bytes = uploaded_file.read()
    name = uploaded_file.name.lower()
    if name.endswith(".pdf"):
        return extract_text_from_pdf(file_bytes)
    elif name.endswith(".docx"):
        return extract_text_from_docx(file_bytes)
    return ""

def get_score_color(score: int) -> str:
    if score >= 75: return "#06D6A0"
    if score >= 50: return "#FFB700"
    return "#FF6B6B"

def make_docx(resume_text: str) -> bytes:
    doc = DocxDocument()
    # Page margins
    for section in doc.sections:
        section.top_margin    = Inches(0.75)
        section.bottom_margin = Inches(0.75)
        section.left_margin   = Inches(1.0)
        section.right_margin  = Inches(1.0)

    lines = resume_text.strip().split("\n")
    for line in lines:
        stripped = line.strip()
        if not stripped:
            doc.add_paragraph("")
            continue
        # Detect heading-like lines (ALL CAPS or ends with ":")
        if stripped.isupper() and len(stripped) < 60:
            p = doc.add_paragraph()
            run = p.add_run(stripped)
            run.bold = True
            run.font.size = Pt(12)
            run.font.color.rgb = RGBColor(0x6C, 0x63, 0xFF)
            p.paragraph_format.space_before = Pt(8)
        elif stripped.startswith(("•", "-", "*")):
            p = doc.add_paragraph(style="List Bullet")
            p.add_run(stripped.lstrip("•-* "))
        else:
            p = doc.add_paragraph(stripped)
            p.paragraph_format.space_after = Pt(2)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.read()

def call_claude(messages, system=""):
    client = anthropic.Anthropic()
    response = client.messages.create(
        model="claude-sonnet-4-20250514",
        max_tokens=4096,
        system=system,
        messages=messages,
    )
    return response.content[0].text

def analyse_fit(resume: str, job_role: str, company: str) -> dict:
    system = """You are an expert talent acquisition consultant and career coach.
Analyse the candidate's resume against the job role and company, and return ONLY valid JSON — no markdown, no explanation.
JSON schema:
{
  "score": <integer 0-100>,
  "verdict": "<YES|NO|MAYBE>",
  "verdict_reason": "<1–2 sentence summary>",
  "strengths": ["<strength 1>", ...],        // 3-5 items
  "gaps": ["<gap 1>", ...],                   // 2-4 items
  "keywords_present": ["<kw>", ...],          // up to 6
  "keywords_missing": ["<kw>", ...],          // up to 6
  "recommendation": "<2-3 sentences of honest career advice>"
}"""
    prompt = f"""Resume:
{resume}

Target Role: {job_role}
Target Company: {company}

Analyse fit and return JSON."""
    raw = call_claude([{"role": "user", "content": prompt}], system=system)
    # Strip any accidental markdown fences
    raw = re.sub(r"```json|```", "", raw).strip()
    return json.loads(raw)

def tailor_resume(resume: str, job_role: str, company: str, job_description: str) -> dict:
    system = """You are a professional resume writer and ATS optimisation specialist.
Rewrite the candidate's resume so it is perfectly tailored to the job description.
Return ONLY valid JSON — no markdown, no explanation.
JSON schema:
{
  "tailored_resume": "<full rewritten resume as plain text with \\n for newlines>",
  "changes_summary": ["<change 1>", ...],     // 4-6 bullet points
  "ats_keywords_added": ["<kw>", ...],        // up to 8
  "ats_score_estimate": <integer 0-100>
}"""
    prompt = f"""Original Resume:
{resume}

Target Role: {job_role}
Target Company: {company}

Job Description:
{job_description}

Rewrite the resume to:
1. Mirror language/keywords from the JD naturally
2. Quantify achievements where possible
3. Reorder sections to match JD priorities
4. Be fully ATS-friendly (no tables, no columns, clear headings)
5. Keep it honest — do not fabricate experience

Return JSON."""
    raw = call_claude([{"role": "user", "content": prompt}], system=system)
    raw = re.sub(r"```json|```", "", raw).strip()
    return json.loads(raw)

# ─── Session State Init ──────────────────────────────────────────────────────
for key in ["step", "resume_text", "analysis", "tailored"]:
    if key not in st.session_state:
        st.session_state[key] = None
if st.session_state.step is None:
    st.session_state.step = 1

# ─── Header ─────────────────────────────────────────────────────────────────
st.markdown("""
<div class="hero-header">
  <div class="hero-title">🎯 AI Resume Tailor</div>
  <div class="hero-sub">Upload → Analyse → Tailor → Download · ATS-optimised in seconds</div>
</div>
""", unsafe_allow_html=True)

# ─── Step Bar ───────────────────────────────────────────────────────────────
steps = [
    ("1", "Upload Resume"),
    ("2", "Fit Analysis"),
    ("3", "Job Description"),
    ("4", "Tailored Resume"),
]

def step_class(idx):
    s = idx + 1
    if s < st.session_state.step:   return "step-done"
    if s == st.session_state.step:  return "step-active"
    return "step-pending"

def step_icon(idx):
    s = idx + 1
    if s < st.session_state.step: return "✓"
    return s

bar_html = '<div class="step-bar">'
for i, (num, label) in enumerate(steps):
    cls = step_class(i)
    icon = step_icon(i)
    bar_html += f'<div class="step-item {cls}"><span>{icon}</span><span>{label}</span></div>'
    if i < len(steps) - 1:
        bar_html += '<div style="color:#2d3250;display:flex;align-items:center;">──</div>'
bar_html += "</div>"
st.markdown(bar_html, unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════════════════════════
# STEP 1 — Upload Resume
# ═══════════════════════════════════════════════════════════════════════════
if st.session_state.step == 1:
    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        st.markdown('<div class="card">', unsafe_allow_html=True)
        st.markdown('<div class="card-title">📎 Upload Your Resume</div>', unsafe_allow_html=True)
        st.markdown('<div class="section-label">Supported formats: PDF, DOCX</div>', unsafe_allow_html=True)
        uploaded = st.file_uploader("", type=["pdf", "docx"], label_visibility="collapsed")

        if uploaded:
            with st.spinner("Reading resume…"):
                text = extract_resume_text(uploaded)
            if text:
                st.session_state.resume_text = text
                st.success(f"✓ Extracted {len(text.split())} words from your resume")
                with st.expander("Preview extracted text"):
                    st.text_area("", text[:2000] + ("…" if len(text) > 2000 else ""),
                                 height=180, disabled=True, label_visibility="collapsed")
            else:
                st.error("Could not extract text. Make sure the file is not scanned/image-only.")

        st.markdown("<br>", unsafe_allow_html=True)
        st.markdown('<div class="section-label">Target Role & Company</div>', unsafe_allow_html=True)
        role    = st.text_input("Job Role", placeholder="e.g. Senior Data Scientist", key="role_input")
        company = st.text_input("Company Name", placeholder="e.g. Google", key="company_input")

        st.markdown("<br>", unsafe_allow_html=True)
        if st.button("Analyse My Fit →", use_container_width=True):
            if not st.session_state.resume_text:
                st.warning("Please upload your resume first.")
            elif not role.strip():
                st.warning("Please enter the job role.")
            elif not company.strip():
                st.warning("Please enter the company name.")
            else:
                with st.spinner("Analysing your fit with AI…"):
                    try:
                        result = analyse_fit(st.session_state.resume_text, role.strip(), company.strip())
                        st.session_state.analysis = result
                        st.session_state.role    = role.strip()
                        st.session_state.company = company.strip()
                        st.session_state.step    = 2
                        st.rerun()
                    except Exception as e:
                        st.error(f"Analysis failed: {e}")
        st.markdown('</div>', unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════════════════════════
# STEP 2 — Fit Analysis
# ═══════════════════════════════════════════════════════════════════════════
elif st.session_state.step == 2:
    a = st.session_state.analysis
    score = a.get("score", 0)
    verdict = a.get("verdict", "MAYBE")
    color = get_score_color(score)

    col_score, col_detail = st.columns([1, 2], gap="large")

    with col_score:
        st.markdown('<div class="card">', unsafe_allow_html=True)
        st.markdown(f"""
        <div class="score-ring-wrap">
          <div class="score-big" style="color:{color}">{score}<span style="font-size:1.5rem">%</span></div>
          <div class="score-label">Compatibility Score</div>
        </div>
        """, unsafe_allow_html=True)

        if verdict == "YES":
            st.markdown(f'<div class="verdict-yes">✅ Strong Fit — Go for it!</div>', unsafe_allow_html=True)
        elif verdict == "NO":
            st.markdown(f'<div class="verdict-no">⚠️ Weak Fit — Consider upskilling first</div>', unsafe_allow_html=True)
        else:
            st.markdown(f'<div class="verdict-maybe">🔶 Partial Fit — Worth applying with a tailored resume</div>', unsafe_allow_html=True)

        st.markdown(f'<p style="color:#8b8fa8;font-size:0.88rem;margin-top:0.8rem">{a.get("verdict_reason","")}</p>', unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)

        st.markdown('<div class="card">', unsafe_allow_html=True)
        st.markdown('<div class="card-title">💡 Career Advice</div>', unsafe_allow_html=True)
        st.markdown(f'<p style="color:#a0a4b8;font-size:0.9rem;line-height:1.6">{a.get("recommendation","")}</p>', unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)

    with col_detail:
        # Strengths & Gaps
        c1, c2 = st.columns(2)
        with c1:
            st.markdown('<div class="card">', unsafe_allow_html=True)
            st.markdown('<div class="card-title">✅ Strengths</div>', unsafe_allow_html=True)
            for s in a.get("strengths", []):
                st.markdown(f'<div style="color:#c0c4d8;font-size:0.88rem;padding:4px 0;border-bottom:1px solid #2d325055">• {s}</div>', unsafe_allow_html=True)
            st.markdown('</div>', unsafe_allow_html=True)
        with c2:
            st.markdown('<div class="card">', unsafe_allow_html=True)
            st.markdown('<div class="card-title">⚠️ Gaps</div>', unsafe_allow_html=True)
            for g in a.get("gaps", []):
                st.markdown(f'<div style="color:#c0c4d8;font-size:0.88rem;padding:4px 0;border-bottom:1px solid #2d325055">• {g}</div>', unsafe_allow_html=True)
            st.markdown('</div>', unsafe_allow_html=True)

        # Keywords
        st.markdown('<div class="card">', unsafe_allow_html=True)
        st.markdown('<div class="card-title">🔑 Keyword Match</div>', unsafe_allow_html=True)
        present = a.get("keywords_present", [])
        missing = a.get("keywords_missing", [])
        if present:
            st.markdown('<div class="section-label">Present in your resume</div>', unsafe_allow_html=True)
            st.markdown(" ".join(f'<span class="tag-green">{k}</span>' for k in present), unsafe_allow_html=True)
        if missing:
            st.markdown('<div class="section-label" style="margin-top:0.8rem">Missing — will be added when tailoring</div>', unsafe_allow_html=True)
            st.markdown(" ".join(f'<span class="tag-red">{k}</span>' for k in missing), unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)
    bcol1, bcol2, bcol3 = st.columns([1, 2, 1])
    with bcol2:
        if verdict in ("YES", "MAYBE"):
            st.markdown('<p style="text-align:center;color:#8b8fa8;font-size:0.88rem;margin-bottom:0.8rem">Paste the job description to get a fully tailored, ATS-optimised resume ↓</p>', unsafe_allow_html=True)
            if st.button("✨ Tailor My Resume →", use_container_width=True):
                st.session_state.step = 3
                st.rerun()
        else:
            st.markdown('<p style="text-align:center;color:#FF6B6B;font-size:0.88rem;margin-bottom:0.8rem">You can still tailor the resume, but consider bridging the skill gaps first.</p>', unsafe_allow_html=True)
            c_yes, c_no = st.columns(2)
            with c_yes:
                if st.button("Tailor Anyway →", use_container_width=True):
                    st.session_state.step = 3
                    st.rerun()
            with c_no:
                if st.button("← Start Over", use_container_width=True):
                    for k in ["step","resume_text","analysis","tailored","role","company"]:
                        st.session_state[k] = None
                    st.session_state.step = 1
                    st.rerun()

# ═══════════════════════════════════════════════════════════════════════════
# STEP 3 — Job Description
# ═══════════════════════════════════════════════════════════════════════════
elif st.session_state.step == 3:
    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        st.markdown('<div class="card">', unsafe_allow_html=True)
        st.markdown('<div class="card-title">📋 Paste Job Description</div>', unsafe_allow_html=True)
        st.markdown('<p style="color:#8b8fa8;font-size:0.85rem;margin-bottom:1rem">Copy the full job posting — requirements, responsibilities, and preferred skills. The more detail, the better your tailored resume will be.</p>', unsafe_allow_html=True)
        jd = st.text_area("", height=320,
                           placeholder="Paste the complete job description here…",
                           label_visibility="collapsed", key="jd_input")
        st.markdown("<br>", unsafe_allow_html=True)
        b1, b2 = st.columns(2)
        with b1:
            if st.button("← Back", use_container_width=True):
                st.session_state.step = 2
                st.rerun()
        with b2:
            if st.button("Generate Tailored Resume →", use_container_width=True):
                if not jd.strip():
                    st.warning("Please paste the job description.")
                else:
                    with st.spinner("AI is rewriting your resume…"):
                        try:
                            result = tailor_resume(
                                st.session_state.resume_text,
                                st.session_state.role,
                                st.session_state.company,
                                jd.strip()
                            )
                            st.session_state.tailored = result
                            st.session_state.step = 4
                            st.rerun()
                        except Exception as e:
                            st.error(f"Tailoring failed: {e}")
        st.markdown('</div>', unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════════════════════════
# STEP 4 — Tailored Resume
# ═══════════════════════════════════════════════════════════════════════════
elif st.session_state.step == 4:
    t = st.session_state.tailored
    tailored_text = t.get("tailored_resume", "")
    ats_score = t.get("ats_score_estimate", 0)
    ats_color = get_score_color(ats_score)

    # Top metrics row
    m1, m2, m3 = st.columns(3)
    with m1:
        st.markdown(f"""<div class="card" style="text-align:center">
            <div style="font-size:2.2rem;font-weight:700;color:{ats_color}">{ats_score}%</div>
            <div style="color:#8b8fa8;font-size:0.82rem">Estimated ATS Score</div>
        </div>""", unsafe_allow_html=True)
    with m2:
        kw = t.get("ats_keywords_added", [])
        st.markdown(f"""<div class="card" style="text-align:center">
            <div style="font-size:2.2rem;font-weight:700;color:#48CAE4">{len(kw)}</div>
            <div style="color:#8b8fa8;font-size:0.82rem">Keywords Added</div>
        </div>""", unsafe_allow_html=True)
    with m3:
        changes = t.get("changes_summary", [])
        st.markdown(f"""<div class="card" style="text-align:center">
            <div style="font-size:2.2rem;font-weight:700;color:#6C63FF">{len(changes)}</div>
            <div style="color:#8b8fa8;font-size:0.82rem">Improvements Made</div>
        </div>""", unsafe_allow_html=True)

    col_left, col_right = st.columns([3, 2], gap="large")

    with col_left:
        # Side-by-side toggle
        view_mode = st.radio("", ["Tailored Resume", "Original Resume"], horizontal=True,
                             label_visibility="collapsed")
        st.markdown('<div class="card">', unsafe_allow_html=True)
        display_text = tailored_text if view_mode == "Tailored Resume" else st.session_state.resume_text
        label_color  = "#06D6A0"      if view_mode == "Tailored Resume" else "#8b8fa8"
        st.markdown(f'<div class="card-title" style="color:{label_color}">{view_mode}</div>', unsafe_allow_html=True)
        st.markdown(f'<div class="diff-wrap">{display_text}</div>', unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)

    with col_right:
        # Changes summary
        st.markdown('<div class="card">', unsafe_allow_html=True)
        st.markdown('<div class="card-title">📝 What Changed</div>', unsafe_allow_html=True)
        for ch in changes:
            st.markdown(f'<div style="color:#c0c4d8;font-size:0.87rem;padding:5px 0;border-bottom:1px solid #2d325055">→ {ch}</div>', unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)

        # ATS Keywords
        st.markdown('<div class="card">', unsafe_allow_html=True)
        st.markdown('<div class="card-title">🎯 ATS Keywords Added</div>', unsafe_allow_html=True)
        st.markdown(" ".join(f'<span class="tag-blue">{k}</span>' for k in kw), unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)

        # Download
        st.markdown('<div class="card">', unsafe_allow_html=True)
        st.markdown('<div class="card-title">⬇️ Download</div>', unsafe_allow_html=True)
        docx_bytes = make_docx(tailored_text)
        fname = f"tailored_resume_{st.session_state.role.replace(' ','_')}_{st.session_state.company.replace(' ','_')}.docx"
        st.download_button(
            label="📄 Download as Word (.docx)",
            data=docx_bytes,
            file_name=fname,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True
        )
        st.markdown('</div>', unsafe_allow_html=True)

        # Start over
        st.markdown("<br>", unsafe_allow_html=True)
        if st.button("🔄 Start New Application", use_container_width=True):
            for k in ["step","resume_text","analysis","tailored","role","company"]:
                st.session_state[k] = None
            st.session_state.step = 1
            st.rerun()
