# app.py — IGCSE Biology Lesson Plan Checker (v1.0, LLM-first)
# Run with:  uv run streamlit run app.py
# Python: 3.11+
#
# Dependencies (install with uv):
#   uv add streamlit python-pptx python-docx PyPDF2 pandas openpyxl pydantic rapidfuzz httpx openai
#
# Environment:
#   export OPENAI_API_KEY=...  # required
#   export OPENAI_MODEL=gpt-4o-mini  # optional (defaults in code)
#
# Data folder layout (place once; users only upload LP files):
#   ./data/
#     syllabus.pdf   # official IGCSE Biology syllabus (2026–2028)
#     scheme.pdf     # IGCSE 0610 Scheme of Work (from 2023)
#     rubric.xlsx    # School rubric (columns: Criteria | Emerging | Proficient | Exemplary | [Weight])

from __future__ import annotations
import io, os, re, json, textwrap, pathlib, typing as t
from dataclasses import dataclass

import streamlit as st
import pandas as pd
from pydantic import BaseModel, Field
from rapidfuzz import fuzz

import httpx
from openai import OpenAI

from PyPDF2 import PdfReader
from pptx import Presentation
from docx import Document as DocxDocument

# ------------------------------
# Config
# ------------------------------
APP_TITLE = "IGCSE Biology — Lesson Plan Checker (LLM)"
DATA_DIR = pathlib.Path(__file__).parent / "data"
SYLLABUS_PATH = DATA_DIR / "syllabus.pdf"
SCHEME_PATH = DATA_DIR / "scheme.pdf"
RUBRIC_PATH = DATA_DIR / "rubric.xlsx"

OPENAI_MODEL = os.environ.get("OPENAI_MODEL", "gpt-4o-mini")
client = OpenAI(api_key=os.environ.get("OPENAI_API_KEY"), http_client=httpx.Client(verify=False))

# Bloom verbs (used as heuristic fallback & to build prompts)
BLOOM_VERBS: dict[str, list[str]] = {
    "Remember": ["define","state","list","label","recall","identify","name"],
    "Understand": ["describe","explain","summarise","classify","discuss"],
    "Apply": ["apply","use","construct","demonstrate","illustrate","calculate"],
    "Analyse": ["analyse","compare","contrast","distinguish","differentiate","justify","debate"],
    "Evaluate": ["evaluate","argue","assess","critique","judge"],
    "Create": ["design","create","compose","plan","propose","develop","construct"]
}


def safe_evidence_list(evs):
    out = []
    for e in evs:
        if isinstance(e, Evidence):
            out.append(e)
        elif isinstance(e, dict):
            out.append(Evidence(**e))
    return out

# ------------------------------
# Data models
# ------------------------------
class Evidence(BaseModel):
    slide: int | None = None
    quote: str

class CriterionScore(BaseModel):
    criterion: str
    score: int  # 1 Emerging, 2 Proficient, 3 Exemplary
    level: str
    weight: float = 1.0
    justification: str = ""
    evidence: list[Evidence] = Field(default_factory=list)

class ExtractedPlan(BaseModel):
    unit_topic: str | None = None
    learning_objectives: list[str] = Field(default_factory=list)
    success_criteria: list[str] = Field(default_factory=list)
    activities: list[dict] = Field(default_factory=list)  # {slide, summary, type}
    assessments: list[dict] = Field(default_factory=list) # {slide, summary, type}
    resources: list[str] = Field(default_factory=list)
    blooms_by_slide: dict[str, list[str]] = Field(default_factory=dict)  # slide -> [Bloom levels]
    sow_alignment: dict[str, list[Evidence]] = Field(default_factory=dict) # code -> evidences

class AnalysisResult(BaseModel):
    overall_pct: float
    bloom_coverage: dict[str, int]
    igcse_alignment: dict[str, list[Evidence]]
    scores: list[CriterionScore]

# ------------------------------
# Utilities
# ------------------------------
@st.cache_data(show_spinner=False)
def read_pdf_text(path: pathlib.Path, max_pages: int | None = None) -> list[str]:
    if not path.exists():
        return []
    with path.open("rb") as f:
        reader = PdfReader(f)
        n = len(reader.pages)
        if max_pages is not None:
            n = min(n, max_pages)
        pages = [(reader.pages[i].extract_text() or "") for i in range(n)]
    return pages

@st.cache_data(show_spinner=False)
def load_rubric(path: pathlib.Path) -> pd.DataFrame | None:
    if not path.exists():
        return None
    df = pd.read_excel(path)
    # Normalize expected columns
    cols = list(df.columns)
    col_map = {}
    for i, name in enumerate(["Criteria","Emerging","Proficient","Exemplary","Weight"]):
        if i < len(cols):
            col_map[cols[i]] = name
    df = df.rename(columns=col_map)
    if "Weight" not in df.columns:
        df["Weight"] = 1.0
    return df

@st.cache_data(show_spinner=False)
def build_sow_index(pages: list[str]) -> dict[str, str]:
    # Simple regex to detect codes like 1.2.7, 1.3.4 etc, keep short snippet
    idx: dict[str,str] = {}
    patt = re.compile(r"\b(\d+\.\d+(?:\.\d+)?)\b")
    for p in pages:
        lines = p.splitlines()
        for i, line in enumerate(lines):
            for m in patt.finditer(line):
                code = m.group(1)
                if len(code) <= 6:  # avoid long numbering
                    snippet = " ".join(lines[max(0,i-2): i+3])
                    idx.setdefault(code, snippet)
    return idx

# ------------------------------
# LP Parsers
# ------------------------------

def parse_pptx(file: io.BytesIO) -> list[dict]:
    pres = Presentation(file)
    slides = []
    for i, s in enumerate(pres.slides, start=1):
        texts = []
        for shape in s.shapes:
            if hasattr(shape, "text") and shape.text:
                t = shape.text.strip()
                if t:
                    texts.append(t)
        slides.append({"slide": i, "text": "\n".join(texts)})
    return slides


def parse_docx(file: io.BytesIO) -> list[dict]:
    doc = DocxDocument(file)
    slides = []
    buff = []
    idx = 1
    for p in doc.paragraphs:
        t = p.text.strip()
        if not t:
            continue
        buff.append(t)
        if any(x in t.lower() for x in ["lesson ","learning objective","success criteria","task ","assessment","plenary"]):
            slides.append({"slide": idx, "text": "\n".join(buff)})
            buff = []
            idx += 1
    if buff:
        slides.append({"slide": idx, "text": "\n".join(buff)})
    return slides

# ------------------------------
# Heuristic helpers (fallback + signal to LLM)
# ------------------------------

def heuristic_bloom_counts(slides: list[dict]) -> dict[str,int]:
    counts = {k:0 for k in BLOOM_VERBS}
    for s in slides:
        low = s["text"].lower()
        for lvl, verbs in BLOOM_VERBS.items():
            if any(re.search(r"\b" + re.escape(v) + r"\b", low) for v in verbs):
                counts[lvl] += 1
    return counts

# ------------------------------
# LLM wrappers
# ------------------------------

def llm_json(messages: list[dict], temperature: float = 0.2, max_tokens: int = 2000) -> dict:
    """Call OpenAI Chat Completions with a strong instruction to return JSON. Robustly extract JSON."""
    resp = client.chat.completions.create(
        model=OPENAI_MODEL,
        temperature=temperature,
        messages=messages,
        response_format={"type": "json_object"}
    )
    txt = resp.choices[0].message.content or "{}"
    try:
        return json.loads(txt)
    except Exception:
        # Fallback: greedy JSON extraction
        m = re.search(r"\{[\s\S]*\}", txt)
        return json.loads(m.group(0)) if m else {}

# ------------------------------
# Prompt builders (SOTA 2025 style: role composition, constraints, JSON schema)
# ------------------------------

EXTRACT_SCHEMA = {
  "type": "object",
  "properties": {
    "unit_topic": {"type": "string"},
    "learning_objectives": {"type": "array", "items": {"type": "string"}},
    "success_criteria": {"type": "array", "items": {"type": "string"}},
    "activities": {"type": "array", "items": {"type": "object", "properties": {
        "slide": {"type": ["integer","null"]},
        "summary": {"type": "string"},
        "type": {"type": "string"}
    }, "required": ["summary"]}},
    "assessments": {"type": "array", "items": {"type": "object", "properties": {
        "slide": {"type": ["integer","null"]},
        "summary": {"type": "string"},
        "type": {"type": "string"}
    }, "required": ["summary"]}},
    "resources": {"type": "array", "items": {"type": "string"}},
    "blooms_by_slide": {"type": "object", "additionalProperties": {"type": "array", "items": {"type": "string"}}},
    "sow_alignment": {"type": "object", "additionalProperties": {"type": "array", "items": {"type": "object", "properties": {
        "slide": {"type": ["integer","null"]},
        "quote": {"type": "string"}
    }, "required": ["quote"]}}}
  },
  "required": ["learning_objectives","activities","assessments","blooms_by_slide"]
}

SCORE_SCHEMA = {
  "type": "object",
  "properties": {
    "scores": {"type": "array", "items": {"type": "object", "properties": {
      "criterion": {"type": "string"},
      "score": {"type": "integer", "minimum": 1, "maximum": 3},
      "level": {"type": "string"},
      "weight": {"type": "number"},
      "justification": {"type": "string"},
      "evidence": {"type": "array", "items": {"type": "object", "properties": {
        "slide": {"type": ["integer","null"]},
        "quote": {"type": "string"}
      }, "required": ["quote"]}}
    }, "required": ["criterion","score","level"]}},
    "bloom_coverage": {"type": "object", "additionalProperties": {"type": "integer"}},
    "igcse_alignment": {"type": "object"}
  },
  "required": ["scores","bloom_coverage"]
}


def build_extract_messages(slides: list[dict], sow_index: dict[str,str], syllabus_pages: list[str]) -> list[dict]:
    # Truncate long slide texts to keep context tight
    slide_summaries = [
        {"slide": s["slide"], "text": (s["text"][:1200] + ("…" if len(s["text"])>1200 else ""))}
        for s in slides
    ]
    sow_hint = "\n".join([f"{k}: {v[:180]}" for k,v in list(sow_index.items())[:60]])
    syllabus_hint = "\n".join([p[:220] for p in syllabus_pages[:10]])

    system = {
        "role": "system",
        "content": (
            "ROLE: Senior Head of Science & QA Inspector.\n"
            "TASK: Extract structured lesson-plan elements and map to IGCSE SOW codes.\n"
            "CRITERIA: Be strict; avoid assumptions; cite slide numbers in evidence.\n"
            "OUTPUT: Valid JSON matching the provided schema. No prose."
        )
    }
    planner = {
        "role": "system",
        "content": (
            "PLANNER: Identify unit/topic, LOs, success criteria, resources; enumerate activities/assessments.\n"
            "BLOOM: For each slide, tag levels among [Remember, Understand, Apply, Analyse, Evaluate, Create].\n"
            "IGCSE MAPPING: Prefer SOW codes that match content; include evidence quotes."
        )
    }
    user = {
        "role": "user",
        "content": json.dumps({
            "slides": slide_summaries,
            "sow_index_hints": sow_hint,
            "syllabus_hints": syllabus_hint,
            "json_schema": EXTRACT_SCHEMA
        })
    }
    return [system, planner, user]


def build_score_messages(extracted: ExtractedPlan, rubric_df: pd.DataFrame, heuristic_bloom: dict[str,int]) -> list[dict]:
    rubric_items = []
    for _, row in rubric_df.iterrows():
        crit = str(row.get("Criteria",""))
        if not crit or crit.lower().startswith("criteria"):
            continue
        rubric_items.append({
            "criterion": crit,
            "emerging": str(row.get("Emerging","")),
            "proficient": str(row.get("Proficient","")),
            "exemplary": str(row.get("Exemplary","")),
            "weight": float(row.get("Weight", 1.0))
        })

    system = {
        "role": "system",
        "content": (
            "ROLE: Rigorous Lesson Plan Scorer for a high-standard school.\n"
            "INSTRUCTIONS: Score EACH rubric criterion strictly (1=Emerging, 2=Proficient, 3=Exemplary).\n"
            "CONSTRAINTS: \n"
            "- Use only evidence present in the slides/extracted data.\n"
            "- Provide at least one slide-referenced quote for each non-1 score.\n"
            "- Penalise missing success criteria, weak alignment, generic tasks, lack of assessment.\n"
            "- Prefer conservative scoring when ambiguous.\n"
            "OUTPUT: Valid JSON per schema."
        )
    }
    critic = {
        "role": "system",
        "content": (
            "CRITIC: Down-score if the plan is superficial, lacks differentiation, or lacks traceable assessment."
        )
    }
    user = {
        "role": "user",
        "content": json.dumps({
            "rubric": rubric_items,
            "extracted": extracted.model_dump(),
            "heuristic_bloom_coverage": heuristic_bloom,
            "json_schema": SCORE_SCHEMA
        })
    }
    return [system, critic, user]

# ------------------------------
# Core pipeline
# ------------------------------

def run_analysis(slides: list[dict], sow_pages: list[str], syllabus_pages: list[str], rubric_df: pd.DataFrame) -> AnalysisResult:
    sow_index = build_sow_index(sow_pages)

    # 1) LLM Extractor (planner role)
    extract_msgs = build_extract_messages(slides, sow_index, syllabus_pages)
    raw_ext = llm_json(extract_msgs, temperature=0.1)
    # Validate & coerce
    extracted = ExtractedPlan(**raw_ext)

    # 2) Bloom coverage (LLM or fallback)
    bloom_counts = {k:0 for k in BLOOM_VERBS}
    for k, vals in (extracted.blooms_by_slide or {}).items():
        for lvl in vals:
            if lvl in bloom_counts:
                bloom_counts[lvl] += 1
    # Fallback if blank
    if sum(bloom_counts.values()) == 0:
        bloom_counts = heuristic_bloom_counts(slides)

    # 3) LLM Scorer (uses rubric + extracted)
    score_msgs = build_score_messages(extracted, rubric_df, bloom_counts)
    scored = llm_json(score_msgs, temperature=0.2)

    # Coerce outputs
    scores: list[CriterionScore] = []
    for item in scored.get("scores", []):
        evs = safe_evidence_list(item.get("evidence", []))[:5]
        # evs = [Evidence(**e) for e in item.get("evidence", [])][:5]
        scores.append(CriterionScore(
            criterion=item.get("criterion",""),
            score=int(item.get("score",1)),
            level=item.get("level",""),
            weight=float(item.get("weight",1.0)),
            justification=item.get("justification",""),
            evidence=evs
        ))

    igcse_alignment = {}
    for code, evs in (extracted.sow_alignment or {}).items():
        igcse_alignment[code] = safe_evidence_list(evs)[:5]

    # Weighted overall
    if not scores:
        return AnalysisResult(overall_pct=0.0, bloom_coverage=bloom_counts, igcse_alignment=igcse_alignment, scores=[])

    total = sum(min(3, max(1, s.score)) * (s.weight or 1.0) for s in scores)
    max_total = sum(3 * (s.weight or 1.0) for s in scores)
    overall = round(100 * total / max_total, 1) if max_total else 0.0

    return AnalysisResult(overall_pct=overall, bloom_coverage=bloom_counts, igcse_alignment=igcse_alignment, scores=scores)

# ------------------------------
# Report builder
# ------------------------------

def build_markdown_report(result: AnalysisResult, file_label: str, extracted: ExtractedPlan | None = None, hod_comments: str = "") -> str:
    md = [f"# Lesson Plan QA Report — {file_label}", ""]
    md.append(f"**Overall Score:** {result.overall_pct}%\n")

    if extracted and (extracted.learning_objectives or extracted.success_criteria):
        md.append("## Stated intentions")
        if extracted.learning_objectives:
            md.append("**Learning Objectives**")
            for x in extracted.learning_objectives[:10]:
                md.append(f"- {x}")
        if extracted.success_criteria:
            md.append("**Success Criteria**")
            for x in extracted.success_criteria[:10]:
                md.append(f"- {x}")
        md.append("")

    md.append("## Per-criterion scores\n")
    for sc in result.scores:
        md.append(f"### {sc.criterion}: {sc.level} ({sc.score}/3)")
        if sc.justification:
            md.append(f"- Justification: {sc.justification}")
        if sc.evidence:
            for ev in sc.evidence:
                tag = f"Slide {ev.slide}: " if ev.slide else ""
                md.append(f"- {tag}{ev.quote}")
        md.append("")

    md.append("## Bloom's taxonomy coverage\n")
    for k, v in result.bloom_coverage.items():
        md.append(f"- {k}: {v} evident slides")

    if result.igcse_alignment:
        md.append("\n## IGCSE alignment (SOW codes)\n")
        for code, evs in result.igcse_alignment.items():
            md.append(f"- **{code}**")
            for ev in evs:
                md.append(f"  - Slide {ev.slide}: {ev.quote}")

    if hod_comments:
        md.append("\n## Head of Department Comments\n")
        md.append(hod_comments)

    return "\n".join(md)

# ------------------------------
# Streamlit UI
# ------------------------------
st.set_page_config(page_title=APP_TITLE, layout="wide")
st.title(APP_TITLE)

with st.sidebar:
    st.markdown("### Upload lesson plan")
    lp_file = st.file_uploader(".pptx or .docx", type=["pptx","docx"], accept_multiple_files=False)

    st.markdown("### Options")
    conservative = st.toggle("Conservative scoring (stricter)", value=True)
    run_btn = st.button("Run LLM Analysis", type="primary", use_container_width=True)

# Pre-load references from ./data
sow_pages = read_pdf_text(SCHEME_PATH, max_pages=None)
syllabus_pages = read_pdf_text(SYLLABUS_PATH, max_pages=None)
rubric_df = load_rubric(RUBRIC_PATH)

missing = []
if not sow_pages: missing.append("scheme.pdf")
if not syllabus_pages: missing.append("syllabus.pdf")
if rubric_df is None: missing.append("rubric.xlsx")
if missing:
    st.warning("Missing in ./data: " + ", ".join(missing) + ". Place these once so users only upload the LP.")

col1, col2 = st.columns([2,1], gap="large")

if run_btn and lp_file is not None and rubric_df is not None and sow_pages and syllabus_pages:
    # Parse LP
    if lp_file.name.lower().endswith(".pptx"):
        slides = parse_pptx(lp_file)
    else:
        slides = parse_docx(lp_file)

    # Heuristic Bloom (in case LLM omits)
    bloom_heur = heuristic_bloom_counts(slides)

    # Run pipeline
    try:
        result = run_analysis(slides, sow_pages, syllabus_pages, rubric_df)
    except Exception as e:
        st.exception(e)
        st.stop()

    with col1:
        st.subheader("Overall")
        st.metric("Overall score", f"{result.overall_pct}%")
        st.progress(min(int(result.overall_pct), 100))

        st.subheader("Per-criterion")
        df_scores = pd.DataFrame([
            {"Criterion": s.criterion, "Level": s.level, "Score": s.score, "Weight": s.weight} for s in result.scores
        ]).set_index("Criterion")
        st.dataframe(df_scores, use_container_width=True)

        st.subheader("Bloom's taxonomy coverage")
        df_bloom = pd.DataFrame({"Level": list(result.bloom_coverage.keys()), "Count": list(result.bloom_coverage.values())})
        st.bar_chart(df_bloom, x="Level", y="Count")

    with col2:
        st.subheader("IGCSE alignment (SOW)")
        if result.igcse_alignment:
            for code, evs in result.igcse_alignment.items():
                st.markdown(f"**{code}**")
                for ev in evs:
                    st.caption(f"Slide {ev.slide}: {ev.quote}")
        else:
            st.info("No explicit SOW alignment detected.")

        st.subheader("Head of Department comments")
        hod_comments = st.text_area("Add your comments (included in export)")

        report_md = build_markdown_report(result, lp_file.name, None, hod_comments)
        st.download_button("Download report (Markdown)", report_md, file_name="lesson_plan_report.md")
        st.download_button("Download raw JSON", json.dumps(result.model_dump(), indent=2), file_name="lesson_plan_analysis.json")

elif run_btn and lp_file is None:
    st.info("Please upload a lesson plan (.pptx/.docx).")
else:
    st.info("Place syllabus.pdf, scheme.pdf, rubric.xlsx in ./data once. Then upload an LP and run.")
