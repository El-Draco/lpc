# app.py — IGCSE Biology Lesson Plan Checker (v0.1)
# Run with:  uv run streamlit run app.py
# Python: 3.11+
# Dependencies (install with uv):
#   uv add streamlit python-pptx python-docx PyPDF2 pandas openpyxl pydantic rapidfuzz
# Optional: python-docx-template, reportlab (for nicer exports)

from __future__ import annotations
import io, re, json, textwrap, zipfile
from dataclasses import dataclass
from typing import List, Dict, Tuple, Optional

import streamlit as st
import pandas as pd
from pydantic import BaseModel, Field
from rapidfuzz import fuzz

# File parsers
from PyPDF2 import PdfReader
from pptx import Presentation
from docx import Document as DocxDocument


# ------------------------------
# Domain models
# ------------------------------
class RubricBand(BaseModel):
    name: str
    description: str

class RubricCriterion(BaseModel):
    name: str
    bands: Dict[str, RubricBand]  # keys: Emerging, Proficient, Exemplary
    weight: float = 1.0

class Evidence(BaseModel):
    slide: Optional[int] | None = None
    quote: str

class CriterionScore(BaseModel):
    criterion: str
    score: int  # 1..3 (Emerging..Exemplary)
    level: str
    weight: float
    evidence: List[Evidence] = Field(default_factory=list)
    notes: str = ""

class AnalysisResult(BaseModel):
    overall_pct: float
    bloom_coverage: Dict[str, int]
    igcse_alignment: Dict[str, List[Evidence]]
    scores: List[CriterionScore]


# ------------------------------
# Utilities
# ------------------------------
BLOOM_VERBS = {
    "Remember": ["define","state","list","label","recall","identify","name"],
    "Understand": ["describe","explain","summarise","classify","discuss"],
    "Apply": ["apply","use","construct","demonstrate","illustrate","calculate"],
    "Analyse": ["analyse","compare","contrast","distinguish","differentiate","justify","debate"],
    "Evaluate": ["evaluate","argue","assess","critique","judge"],
    "Create": ["design","create","compose","plan","propose","develop"]
}

KINGDOM_KW = ["prokaryote","protoctist","protist","fungi","plants","animals","virus","viruses","protein coat"]

LO_KEYS = ["learning objective","lo -","lo:","by the end","we will"]
ASSESS_KEYS = ["assessment","plenary","exit ticket","quiz","marking scheme","practice questions","peer","self-assess"]
FLOW_KEYS = ["starter","task 1","task 2","task 3","practice questions","plenary","summary"]
DIFF_KEYS = ["all/most/some","ha","ma","la","differentiation","extension","support"]


def _bloom_levels(text: str) -> set[str]:
    found = set()
    low = text.lower()
    for lvl, verbs in BLOOM_VERBS.items():
        for v in verbs:
            if re.search(r"\\b" + re.escape(v) + r"\\b", low):
                found.add(lvl)
                break
    return found


# ------------------------------
# Extractors
# ------------------------------

def parse_pptx(file: io.BytesIO) -> List[Dict]:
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


def parse_docx(file: io.BytesIO) -> List[Dict]:
    doc = DocxDocument(file)
    # Each paragraph becomes a pseudo-"slide" (we tag section numbers when present)
    slides = []
    buff = []
    slide_idx = 1
    for p in doc.paragraphs:
        t = p.text.strip()
        if not t:
            continue
        buff.append(t)
        if any(x in t.lower() for x in ["lesson plan","learning objective","lo:","success criteria","task "]):
            slides.append({"slide": slide_idx, "text": "\n".join(buff)})
            buff = []
            slide_idx += 1
    if buff:
        slides.append({"slide": slide_idx, "text": "\n".join(buff)})
    return slides


def parse_pdf_text(file: io.BytesIO, max_pages: int | None = None) -> List[str]:
    reader = PdfReader(file)
    n = len(reader.pages)
    if max_pages:
        n = min(n, max_pages)
    return [(reader.pages[i].extract_text() or "") for i in range(n)]


def index_igcse_sow(pages: List[str]) -> Dict[str, str]:
    """Rough indexer: build a map {code -> snippet} for 1.2.* and 1.3.*"""
    idx: Dict[str, str] = {}
    patt = re.compile(r"\b(1\.(?:2|3)\.[1-9])\b")
    for p in pages:
        lines = p.splitlines()
        for i, line in enumerate(lines):
            for m in patt.finditer(line):
                code = m.group(1)
                context = " ".join(lines[max(0, i-2): i+3])
                if code not in idx:
                    idx[code] = context
    return idx


def index_igcse_syllabus(pages: List[str]) -> Dict[str, str]:
    # Not all PDFs extract cleanly; store broad section headers
    idx: Dict[str, str] = {}
    for p in pages:
        if "Characteristics and classification" in p:
            idx["1"] = "1 Characteristics and classification of living organisms"
        if "Genetic modification" in p:
            idx["21.3"] = "21.3 Genetic modification"
    return idx


# ------------------------------
# Scorers
# ------------------------------

def detect_blocks(slides: List[Dict]):
    los, assess, activities, flows, diff = [], [], [], [], []
    for s in slides:
        t = s["text"]
        low = t.lower()
        if any(k in low for k in LO_KEYS):
            los.append(s)
        if any(k in low for k in ASSESS_KEYS):
            assess.append(s)
        if any(k in low for k in ["task","activity","starter","debate","group","pair","investigate","research","construct"]):
            activities.append(s)
        if any(k in low for k in FLOW_KEYS):
            flows.append(s)
        if any(k in low for k in DIFF_KEYS):
            diff.append(s)
    return los, assess, activities, flows, diff


def score_learning_objectives(los: List[Dict]) -> CriterionScore:
    present = len(los) > 0
    specificity = 0
    alignment = 0
    ev = []
    for s in los:
        verbs = _bloom_levels(s["text"])
        if {"Analyse","Evaluate","Apply","Create"} & verbs:
            specificity = max(specificity, 2)
        elif {"Remember","Understand"} & verbs:
            specificity = max(specificity, 1)
        if re.search(r"kingdom|prokaryote|proto[c|k]tist|fungi|plants|animals|virus", s["text"], re.I):
            alignment = 2
        elif re.search(r"classification|features", s["text"], re.I):
            alignment = max(alignment, 1)
        ev.append(Evidence(slide=s["slide"], quote=s["text"][:180]))
    if not present:
        return CriterionScore(criterion="Learning Objectives", score=1, level="Emerging", weight=1.0, evidence=ev)
    if specificity >= 2 and alignment >= 1:
        return CriterionScore(criterion="Learning Objectives", score=3, level="Exemplary", weight=1.0, evidence=ev)
    return CriterionScore(criterion="Learning Objectives", score=2, level="Proficient", weight=1.0, evidence=ev)


def score_assessment(blocks: List[Dict]) -> CriterionScore:
    present = len(blocks) > 0
    has_practice = any("practice" in s["text"].lower() for s in blocks)
    has_ms = any("marking scheme" in s["text"].lower() for s in blocks)
    ev = [Evidence(slide=s["slide"], quote=s["text"][:140]) for s in blocks[:4]]
    if not present:
        return CriterionScore(criterion="Assessment", score=1, level="Emerging", weight=1.0, evidence=ev)
    if has_practice and has_ms:
        return CriterionScore(criterion="Assessment", score=3, level="Exemplary", weight=1.0, evidence=ev)
    return CriterionScore(criterion="Assessment", score=2, level="Proficient", weight=1.0, evidence=ev)


def score_instruction(activities: List[Dict]) -> CriterionScore:
    present = len(activities) > 0
    rich = any(re.search(r"debate|group|pair|card|sort|construct|research", s["text"], re.I) for s in activities)
    ev = [Evidence(slide=s["slide"], quote=s["text"][:140]) for s in activities[:4]]
    if not present:
        return CriterionScore(criterion="Instructional Strategies", score=1, level="Emerging", weight=1.0, evidence=ev)
    if rich:
        return CriterionScore(criterion="Instructional Strategies", score=3, level="Exemplary", weight=1.0, evidence=ev)
    return CriterionScore(criterion="Instructional Strategies", score=2, level="Proficient", weight=1.0, evidence=ev)


def score_content(slides: List[Dict]) -> CriterionScore:
    all_text = "\n".join(s["text"].lower() for s in slides)
    coverage = sum(1 for k in KINGDOM_KW if k in all_text)
    ev = []
    for s in slides:
        if any(k in s["text"].lower() for k in KINGDOM_KW):
            ev.append(Evidence(slide=s["slide"], quote=s["text"][:140]))
    if coverage >= 5 and any(k in all_text for k in ["virus","viruses","protein coat"]):
        return CriterionScore(criterion="Content Integration", score=3, level="Exemplary", weight=1.2, evidence=ev[:6])
    if coverage >= 3:
        return CriterionScore(criterion="Content Integration", score=2, level="Proficient", weight=1.2, evidence=ev[:6])
    return CriterionScore(criterion="Content Integration", score=1, level="Emerging", weight=1.2, evidence=ev[:6])


def score_diff(slides: List[Dict]) -> CriterionScore:
    all_text = "\n".join(s["text"].lower() for s in slides)
    present = any(x in all_text for x in DIFF_KEYS)
    if present:
        return CriterionScore(criterion="Differentiation", score=2, level="Proficient", weight=0.8)
    return CriterionScore(criterion="Differentiation", score=1, level="Emerging", weight=0.8, notes="Add All/Most/Some or HA/MA/LA tasks")


def score_materials(slides: List[Dict]) -> CriterionScore:
    all_text = "\n".join(s["text"].lower() for s in slides)
    has_kw = "keywords" in all_text
    has_res = any(w in all_text for w in ["worksheet","cards","pictures","table","marking scheme"])
    if has_kw and has_res:
        return CriterionScore(criterion="Materials and Resources", score=3, level="Exemplary", weight=0.8)
    if has_kw or has_res:
        return CriterionScore(criterion="Materials and Resources", score=2, level="Proficient", weight=0.8)
    return CriterionScore(criterion="Materials and Resources", score=1, level="Emerging", weight=0.8)


def score_flow(slides: List[Dict]) -> CriterionScore:
    all_text = "\n".join(s["text"].lower() for s in slides)
    count = sum(1 for k in FLOW_KEYS if k in all_text)
    if count >= 3:
        return CriterionScore(criterion="Organisation and Flow", score=3, level="Exemplary", weight=0.8)
    if count >= 1:
        return CriterionScore(criterion="Organisation and Flow", score=2, level="Proficient", weight=0.8)
    return CriterionScore(criterion="Organisation and Flow", score=1, level="Emerging", weight=0.8)


def score_professionalism(slides: List[Dict]) -> CriterionScore:
    all_text = "\n".join(s["text"] for s in slides)
    issues = []
    if "Sample Footer Text" in all_text:
        issues.append("Placeholder footer present")
    if re.search(r"Lesson Plan 2022-2023", all_text):
        issues.append("Inconsistent year labels (2022-2023 vs 2025-2026)")
    if "Keywordsprokaryote" in all_text:
        issues.append("Spacing/formatting issue in 'Keywords'")
    if len(issues) >= 2:
        return CriterionScore(criterion="Professionalism", score=1, level="Emerging", weight=0.6, notes="; ".join(issues))
    if len(issues) == 1:
        return CriterionScore(criterion="Professionalism", score=2, level="Proficient", weight=0.6, notes=issues[0])
    return CriterionScore(criterion="Professionalism", score=3, level="Exemplary", weight=0.6)


# ------------------------------
# IGCSE alignment mapping
# ------------------------------

def map_to_igcse(slides: List[Dict], sow_index: Dict[str,str]) -> Dict[str, List[Evidence]]:
    mapping: Dict[str, List[Evidence]] = {}
    text_all = "\n".join(s["text"].lower() for s in slides)
    # Heuristic anchors
    anchors = {
        "1.3.4": ["five kingdom","animal","plant","fungus","prokaryote","protoctist","kingdom"],
        "1.3.5": ["ferns","flowering plants","dicotyledons","monocotyledons"],
        "1.3.6": ["classify", "classification task"],
        "1.3.7": ["virus","protein coat","genetic material"],
        "1.2.7": ["dna", "sequences of bases", "molecular"],
    }
    for code, kws in anchors.items():
        for s in slides:
            if any(kw in s["text"].lower() for kw in kws):
                mapping.setdefault(code, []).append(Evidence(slide=s["slide"], quote=s["text"][:140]))
    # Keep only codes present in SOW index if available
    if sow_index:
        mapping = {c: ev for c, ev in mapping.items() if any(c in k for k in sow_index.keys()) or c in sow_index}
    return mapping


# ------------------------------
# Rubric loader
# ------------------------------

def load_rubric_from_excel(xls_bytes: bytes) -> List[RubricCriterion]:
    df = pd.read_excel(io.BytesIO(xls_bytes), sheet_name=0)
    # Expect columns: Criteria | Emerging | Proficient | Exemplary
    col_map = {df.columns[0]: "Criteria", df.columns[1]: "Emerging", df.columns[2]: "Proficient", df.columns[3]: "Exemplary"}
    df = df.rename(columns=col_map)
    crits: List[RubricCriterion] = []
    for i in range(1, len(df)):
        row = df.iloc[i]
        name = str(row["Criteria"]).strip()
        if name == "nan" or not name or name.lower().startswith("criteria"):
            continue
        bands = {
            "Emerging": RubricBand(name="Emerging", description=str(row.get("Emerging", "")).strip()),
            "Proficient": RubricBand(name="Proficient", description=str(row.get("Proficient", "")).strip()),
            "Exemplary": RubricBand(name="Exemplary", description=str(row.get("Exemplary", "")).strip()),
        }
        # Optional per-criterion weights could be appended via a 5th column; default 1.0
        crits.append(RubricCriterion(name=name, bands=bands))
    return crits


# ------------------------------
# Core pipeline
# ------------------------------

def analyse_lesson(slides: List[Dict], sow_pages: List[str] | None = None, syllabus_pages: List[str] | None = None) -> AnalysisResult:
    los, assess, activities, flows, diff = detect_blocks(slides)

    scores: List[CriterionScore] = [
        score_learning_objectives(los),
        score_content(slides),
        score_instruction(activities),
        score_assessment(assess),
        score_diff(slides),
        score_materials(slides),
        score_flow(slides),
        score_professionalism(slides),
    ]

    # Bloom coverage
    bloom = {k: 0 for k in BLOOM_VERBS}
    for s in slides:
        lvls = _bloom_levels(s["text"])
        for l in lvls:
            bloom[l] += 1

    sow_index = index_igcse_sow(sow_pages) if sow_pages else {}
    igcse_map = map_to_igcse(slides, sow_index)

    # Weighted overall
    tot = sum(sc.score * sc.weight for sc in scores)
    max_tot = sum(3 * sc.weight for sc in scores)
    overall_pct = round(100 * tot / max_tot, 1) if max_tot else 0.0

    return AnalysisResult(overall_pct=overall_pct, bloom_coverage=bloom, igcse_alignment=igcse_map, scores=scores)


# ------------------------------
# Export helpers
# ------------------------------

def build_markdown_report(result: AnalysisResult, rubric: List[RubricCriterion] | None, file_label: str) -> str:
    md = [f"# Lesson Plan QA Report — {file_label}", ""]
    md.append(f"**Overall Score:** {result.overall_pct}%\n")
    md.append("## Per-criterion scores\n")
    for sc in result.scores:
        md.append(f"### {sc.criterion}: {sc.level} ({sc.score}/3)")
        if sc.notes:
            md.append(f"- Notes: {sc.notes}")
        if sc.evidence:
            for ev in sc.evidence[:5]:
                tag = f"Slide {ev.slide}: " if ev.slide else ""
                md.append(f"- {tag}{ev.quote}")
        md.append("")
    md.append("## Bloom's taxonomy coverage\n")
    for k, v in result.bloom_coverage.items():
        md.append(f"- {k}: {v} evident slides")
    md.append("")
    if result.igcse_alignment:
        md.append("## IGCSE alignment (SOW codes)\n")
        for code, evs in result.igcse_alignment.items():
            md.append(f"- **{code}**")
            for ev in evs[:4]:
                md.append(f"  - Slide {ev.slide}: {ev.quote}")
    if rubric:
        md.append("\n---\n## Rubric reference\n")
        for r in rubric:
            md.append(f"**{r.name}**\n\n- Emerging: {r.bands['Emerging'].description}\n- Proficient: {r.bands['Proficient'].description}\n- Exemplary: {r.bands['Exemplary'].description}\n")
    return "\n".join(md)


# ------------------------------
# Streamlit UI
# ------------------------------
st.set_page_config(page_title="IGCSE Lesson Plan Checker", layout="wide")

st.title("IGCSE Biology — Lesson Plan Checker (v0.1)")

with st.sidebar:
    st.markdown("**Upload inputs**")
    upl_lp = st.file_uploader("Lesson plan (.pptx or .docx)", type=["pptx","docx"], accept_multiple_files=False)
    upl_sow = st.file_uploader("IGCSE Scheme of Work (PDF)", type=["pdf"], accept_multiple_files=False)
    upl_syllabus = st.file_uploader("IGCSE Syllabus (PDF)", type=["pdf"], accept_multiple_files=False)
    upl_rubric = st.file_uploader("Rubric (Excel)", type=["xlsx"], accept_multiple_files=False)

    run_btn = st.button("Run analysis", type="primary", use_container_width=True)

col1, col2 = st.columns([2,1], gap="large")

if run_btn and upl_lp is not None:
    # Parse lesson plan
    if upl_lp.name.lower().endswith(".pptx"):
        slides = parse_pptx(upl_lp)
    else:
        slides = parse_docx(upl_lp)

    sow_pages = parse_pdf_text(upl_sow) if upl_sow else []
    syllabus_pages = parse_pdf_text(upl_syllabus) if upl_syllabus else []

    result = analyse_lesson(slides, sow_pages, syllabus_pages)

    with col1:
        st.subheader("Overall")
        st.metric("Overall score", f"{result.overall_pct}%")
        st.progress(min(int(result.overall_pct), 100))

        st.subheader("Per-criterion")
        df_scores = pd.DataFrame([
            {"Criterion": s.criterion, "Level": s.level, "Score": s.score, "Weight": s.weight} for s in result.scores
        ]).set_index("Criterion")
        st.dataframe(df_scores, use_container_width=True)

        with st.expander("Evidence (per criterion)", expanded=False):
            for sc in result.scores:
                st.markdown(f"**{sc.criterion} — {sc.level} ({sc.score}/3)**")
                for ev in sc.evidence[:6]:
                    tag = f"Slide {ev.slide}: " if ev.slide else ""
                    st.write(f"- {tag}{ev.quote}")

        st.subheader("Bloom's taxonomy coverage")
        df_bloom = pd.DataFrame({"Level": list(result.bloom_coverage.keys()), "Count": list(result.bloom_coverage.values())})
        st.bar_chart(df_bloom, x="Level", y="Count")

    with col2:
        st.subheader("IGCSE alignment (SOW)")
        if result.igcse_alignment:
            for code, evs in result.igcse_alignment.items():
                st.markdown(f"**{code}**")
                for ev in evs[:3]:
                    st.caption(f"Slide {ev.slide}: {ev.quote}")
        else:
            st.info("No explicit SOW code alignment detected. Ensure SOW PDF is uploaded for better mapping.")

        st.subheader("Head of Department comments")
        hod_comments = st.text_area("Add your comments here (will be included in export)")

        # Export
        rubric_model = None
        if upl_rubric is not None:
            try:
                rubric_model = load_rubric_from_excel(upl_rubric.getvalue())
            except Exception as e:
                st.warning(f"Could not parse rubric: {e}")
        report_md = build_markdown_report(result, rubric_model, upl_lp.name)
        st.download_button("Download report (Markdown)", report_md, file_name="lesson_plan_report.md")

        # JSON export (for audit trail)
        st.download_button("Download raw JSON", json.dumps(result.model_dump(), indent=2), file_name="lesson_plan_analysis.json")

else:
    st.info("Upload a lesson plan (.pptx/.docx) and click **Run analysis**.")


# ------------------------------
# Notes
# ------------------------------
# • This v0.1 uses deterministic heuristics for speed and reliability.
# • To add LLM-assisted scoring: after parse, send a structured prompt with slide texts + SOW snippets and ask
#   for per-criterion scoring with justifications and slide references. Then reconcile with heuristics.
# • Extend `map_to_igcse` to index more SOW sections (1.1/1.2/1.3 fully) and include 2026–28 Syllabus crosswalk.
# • Add a docx/pdf export using python-docx/reportlab with school letterhead and signature blocks.
# • Persist HOD comments and historical runs to a SQLite/Sheet for longitudinal QA tracking.

