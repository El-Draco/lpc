# app.py — IGCSE Biology Lesson Plan Checker (v1.1, LLM-first + HOD workflow)
# Run with:  uv run streamlit run app.py
# Python: 3.11+
#
# Dependencies (install with uv):
#   uv add streamlit python-pptx python-docx PyPDF2 pandas openpyxl pydantic rapidfuzz httpx openai
#
# Environment:
#   export OPENAI_API_KEY=...  # required
#   export OPENAI_MODEL=gpt-4o-mini  # or your chosen model
#
# Data folder layout (one-time):
#   ./data/
#     syllabus.pdf   # IGCSE Biology syllabus (e.g., 2026–2028)
#     scheme.pdf     # 0610 Scheme of Work (from 2023)
#     rubric.xlsx    # School rubric (Criteria | Emerging | Proficient | Exemplary | [Weight])

from __future__ import annotations
import io, os, re, json, pathlib, typing as t
from dataclasses import dataclass

import streamlit as st
import pandas as pd
from pydantic import BaseModel, Field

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

# Bloom verbs (fallback & prompt signal)
BLOOM_VERBS: dict[str, list[str]] = {
    "Remember": ["define","state","list","label","recall","identify","name"],
    "Understand": ["describe","explain","summarise","classify","discuss"],
    "Apply": ["apply","use","construct","demonstrate","illustrate","calculate"],
    "Analyse": ["analyse","compare","contrast","distinguish","differentiate","justify","debate"],
    "Evaluate": ["evaluate","argue","assess","critique","judge"],
    "Create": ["design","create","compose","plan","propose","develop","construct"],
}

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
    improvements: list[str] = Field(default_factory=list)  # AI next steps
    evidence: list[Evidence] = Field(default_factory=list)

class ExtractedPlan(BaseModel):
    unit_topic: str | None = None
    learning_objectives: list[str] = Field(default_factory=list)
    success_criteria: list[str] = Field(default_factory=list)
    activities: list[dict] = Field(default_factory=list)  # {slide, summary, type}
    assessments: list[dict] = Field(default_factory=list) # {slide, summary, type}
    resources: list[str] = Field(default_factory=list)
    blooms_by_slide: dict[str, list[str]] = Field(default_factory=dict)  # slide -> [Bloom levels]
    sow_alignment: dict[str, list[dict]] = Field(default_factory=dict)   # code -> [{slide, quote}]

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
    # Normalize expected columns order -> names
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
    # Minimal regex index for codes like 1.2.7, 1.3.4 with short window
    idx: dict[str,str] = {}
    patt = re.compile(r"\b(\d+\.\d+(?:\.\d+)?)\b")
    for p in pages:
        lines = p.splitlines()
        for i, line in enumerate(lines):
            for m in patt.finditer(line):
                code = m.group(1)
                if len(code) <= 6:
                    snippet = " ".join(lines[max(0,i-2): i+3])
                    idx.setdefault(code, snippet)
    return idx

# Safer conversion (avoid Evidence(**Evidence))
def safe_evidence_list(items: t.Iterable[t.Any]) -> list[Evidence]:
    out: list[Evidence] = []
    for e in items or []:
        if isinstance(e, Evidence):
            out.append(e)
        elif isinstance(e, dict):
            # tolerate {'slide': None, 'quote': '...'}
            try:
                out.append(Evidence(**e))
            except TypeError:
                # best-effort coercion
                slide = e.get("slide") if isinstance(e.get("slide"), (int, type(None))) else None
                quote = str(e.get("quote", "")).strip()
                if quote:
                    out.append(Evidence(slide=slide, quote=quote))
        else:
            # unknown type -> stringify if sensible
            s = str(e)
            if s:
                out.append(Evidence(slide=None, quote=s))
    return out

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
# Heuristic fallback for Bloom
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
# LLM helpers
# ------------------------------

def llm_json(messages: list[dict], temperature: float = 0.2) -> dict:
    resp = client.chat.completions.create(
        model=OPENAI_MODEL,
        temperature=temperature,
        messages=messages,
        response_format={"type": "json_object"},
    )
    txt = resp.choices[0].message.content or "{}"
    try:
        return json.loads(txt)
    except Exception:
        m = re.search(r"\{[\s\S]*\}", txt)
        return json.loads(m.group(0)) if m else {}

# ------------------------------
# Prompt builders (SOTA 2025 style)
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
      "improvements": {"type": "array", "items": {"type": "string"}},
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
    slide_summaries = [
        {"slide": s["slide"], "text": (s["text"][:1200] + ("…" if len(s["text"])>1200 else ""))}
        for s in slides
    ]
    sow_hint = "\n".join([f"{k}: {v[:180]}" for k,v in list(sow_index.items())[:70]])
    syllabus_hint = "\n".join([p[:220] for p in syllabus_pages[:10]])

    return [
        {"role": "system", "content": (
            "ROLE: Senior Head of Science & QA Inspector.\n"
            "TASK: Extract structured lesson-plan elements and map to IGCSE SOW codes.\n"
            "CRITERIA: Be strict; avoid assumptions; cite slide numbers in evidence.\n"
            "OUTPUT: Valid JSON matching the provided schema. No prose."
        )},
        {"role": "system", "content": (
            "PLANNER: Identify unit/topic, LOs, success criteria, resources; enumerate activities/assessments.\n"
            "BLOOM: For each slide, tag levels among [Remember, Understand, Apply, Analyse, Evaluate, Create].\n"
            "IGCSE MAPPING: Prefer SOW codes that match content; include evidence quotes."
        )},
        {"role": "user", "content": json.dumps({
            "slides": slide_summaries,
            "sow_index_hints": sow_hint,
            "syllabus_hints": syllabus_hint,
            "json_schema": EXTRACT_SCHEMA
        })},
    ]


def build_score_messages(extracted: ExtractedPlan, rubric_df: pd.DataFrame, heuristic_bloom: dict[str,int], conservative: bool) -> list[dict]:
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

    strict_text = "Apply stricter thresholds; when ambiguous, down-score." if conservative else "Use balanced thresholds."

    return [
        {"role": "system", "content": (
            "ROLE: Rigorous Lesson Plan Scorer for a high-standard school.\n"
            f"INSTRUCTIONS: {strict_text} Score EACH rubric criterion strictly (1=Emerging, 2=Proficient, 3=Exemplary).\n"
            "REQUIREMENTS:\n"
            "- Use only evidence present in slides/extracted data.\n"
            "- Provide at least one slide-referenced quote for each non-1 score.\n"
            "- If success criteria are missing or generic, or assessment lacks traceability, reduce scores.\n"
            "- Output JSON only per schema, including a short 'justification', up to 3 targeted 'improvements', and 'evidence'."
        )},
        {"role": "system", "content": (
            "CRITIC: Down-score superficial plans; penalise lack of differentiation or misaligned assessment."
        )},
        {"role": "user", "content": json.dumps({
            "rubric": rubric_items,
            "extracted": extracted.model_dump(),
            "heuristic_bloom_coverage": heuristic_bloom,
            "json_schema": SCORE_SCHEMA
        })},
    ]

# ------------------------------
# Core pipeline
# ------------------------------

def run_analysis(slides: list[dict], sow_pages: list[str], syllabus_pages: list[str], rubric_df: pd.DataFrame, conservative: bool) -> tuple[AnalysisResult, ExtractedPlan]:
    sow_index = build_sow_index(sow_pages)

    # 1) LLM Extractor
    ext_msgs = build_extract_messages(slides, sow_index, syllabus_pages)
    raw_ext = llm_json(ext_msgs, temperature=0.1)
    extracted = ExtractedPlan(**raw_ext)

    # 2) Bloom coverage
    bloom_counts = {k:0 for k in BLOOM_VERBS}
    for k, vals in (extracted.blooms_by_slide or {}).items():
        for lvl in vals:
            if lvl in bloom_counts:
                bloom_counts[lvl] += 1
    if sum(bloom_counts.values()) == 0:
        bloom_counts = heuristic_bloom_counts(slides)

    # 3) LLM Scorer
    score_msgs = build_score_messages(extracted, rubric_df, bloom_counts, conservative)
    scored = llm_json(score_msgs, temperature=0.2)

    scores: list[CriterionScore] = []
    for item in scored.get("scores", []):
        evs = safe_evidence_list(item.get("evidence", []))[:5]
        scores.append(CriterionScore(
            criterion=item.get("criterion",""),
            score=int(item.get("score",1)),
            level=item.get("level",""),
            weight=float(item.get("weight",1.0)),
            justification=item.get("justification",""),
            improvements=[str(x) for x in item.get("improvements", [])][:3],
            evidence=evs,
        ))

    igcse_alignment: dict[str, list[Evidence]] = {}
    for code, evs in (extracted.sow_alignment or {}).items():
        igcse_alignment[code] = safe_evidence_list(evs)[:5]

    if not scores:
        return AnalysisResult(overall_pct=0.0, bloom_coverage=bloom_counts, igcse_alignment=igcse_alignment, scores=[]), extracted

    total = sum(min(3, max(1, s.score)) * (s.weight or 1.0) for s in scores)
    max_total = sum(3 * (s.weight or 1.0) for s in scores)
    overall = round(100 * total / max_total, 1) if max_total else 0.0

    return AnalysisResult(overall_pct=overall, bloom_coverage=bloom_counts, igcse_alignment=igcse_alignment, scores=scores), extracted

# ------------------------------
# Report builder
# ------------------------------

def build_markdown_report(result: AnalysisResult, file_label: str, extracted: ExtractedPlan | None, hod_comments: dict[str,str]) -> str:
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

    md.append("## Per-criterion analysis\n")
    for sc in result.scores:
        md.append(f"### {sc.criterion}: {sc.level} ({sc.score}/3)")
        if sc.justification:
            md.append(f"- **AI justification:** {sc.justification}")
        if sc.evidence:
            md.append("- **Evidence:**")
            for ev in sc.evidence:
                tag = f"Slide {ev.slide}: " if ev.slide else ""
                md.append(f"  - {tag}{ev.quote}")
        if sc.improvements:
            md.append("- **AI next steps:**")
            for tip in sc.improvements:
                md.append(f"  - {tip}")
        hc = (hod_comments or {}).get(sc.criterion, "").strip()
        if hc:
            md.append(f"- **HOD comment:** {hc}")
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

col1, col2 = st.columns([7,5], gap="large")

if run_btn and lp_file is not None and rubric_df is not None and sow_pages and syllabus_pages:
    # Parse LP
    slides = parse_pptx(lp_file) if lp_file.name.lower().endswith(".pptx") else parse_docx(lp_file)

    # Run pipeline
    try:
        result, extracted = run_analysis(slides, sow_pages, syllabus_pages, rubric_df, conservative)
    except Exception as e:
        st.exception(e)
        st.stop()

    with col1:
        st.subheader("Overall")
        st.metric("Overall score", f"{result.overall_pct}%")
        st.progress(min(int(result.overall_pct), 100))

        st.subheader("Per-criterion")
        # Manage HOD comments per criterion in session state
        if "hod_comments" not in st.session_state:
            st.session_state.hod_comments = {}

        for sc in result.scores:
            with st.expander(f"{sc.criterion} — {sc.level} ({sc.score}/3)", expanded=False):
                if sc.justification:
                    st.markdown(f"**AI justification:** {sc.justification}")
                if sc.evidence:
                    st.markdown("**Evidence (slide-linked):**")
                    for ev in sc.evidence:
                        tag = f"Slide {ev.slide}: " if ev.slide else ""
                        st.caption(f"- {tag}{ev.quote}")
                if sc.improvements:
                    st.markdown("**AI next steps:**")
                    for tip in sc.improvements:
                        st.write(f"- {tip}")
                key = f"hod_{sc.criterion}"
                current = st.session_state.hod_comments.get(sc.criterion, "")
                new_val = st.text_area("HOD comment (editable)", value=current, key=key)
                st.session_state.hod_comments[sc.criterion] = new_val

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

        with st.expander("Rubric reference", expanded=False):
            try:
                if rubric_df is not None:
                    for _, row in rubric_df.iterrows():
                        crit = str(row.get("Criteria",""))
                        if not crit or crit.lower().startswith("criteria"):
                            continue
                        st.markdown(f"**{crit}**")
                        st.caption(f"Emerging: {row.get('Emerging','')}")
                        st.caption(f"Proficient: {row.get('Proficient','')}")
                        st.caption(f"Exemplary: {row.get('Exemplary','')}")
            except Exception as e:
                st.warning(f"Could not render rubric: {e}")

        st.subheader("Export")
        report_md = build_markdown_report(result, lp_file.name, extracted, st.session_state.hod_comments)
        st.download_button("Download report (Markdown)", report_md, file_name="lesson_plan_report.md")

        export_payload = {
            "file": lp_file.name,
            "result": result.model_dump(),
            "extracted": extracted.model_dump() if extracted else {},
            "hod_comments": st.session_state.hod_comments,
        }
        st.download_button("Download raw JSON", json.dumps(export_payload, indent=2), file_name="lesson_plan_analysis.json")

elif run_btn and lp_file is None:
    st.info("Please upload a lesson plan (.pptx/.docx).")
else:
    st.info("Place syllabus.pdf, scheme.pdf, rubric.xlsx in ./data once. Then upload an LP and run.")
