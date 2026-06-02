# 🎯 AI Resume Tailor — Streamlit App

A Streamlit application that analyses your resume against a job role, scores your fit, and rewrites your resume to be ATS-optimised and tailored to the exact job description.

## Features

- **Resume Upload** — PDF and DOCX supported
- **Fit Analysis** — Compatibility score (0–100%), strengths, gaps, keyword match
- **AI Tailoring** — Full resume rewrite using the job description as a guide
- **ATS Optimisation** — Keywords injected naturally, ATS-friendly formatting
- **Side-by-side View** — Compare original vs tailored resume
- **Download** — Export tailored resume as `.docx`

## Setup

### 1. Install dependencies

```bash
pip install -r requirements.txt
```

### 2. Set your Anthropic API key

```bash
export ANTHROPIC_API_KEY="sk-ant-..."
```

Or create a `.streamlit/secrets.toml`:

```toml
ANTHROPIC_API_KEY = "sk-ant-..."
```

### 3. Run the app

```bash
streamlit run app.py
```

Open http://localhost:8501 in your browser.

## How It Works

1. **Upload** your resume (PDF or DOCX) and enter the job role + company
2. **Analyse** — Claude scores your fit and highlights strengths/gaps/keywords
3. **Paste JD** — Copy the full job description from LinkedIn/company site
4. **Download** — Get your tailored, ATS-optimised resume as a Word document

## Folder Structure

```
resume_tailor/
├── app.py              # Main Streamlit app
├── requirements.txt    # Python dependencies
└── README.md
```
