# app.py — IGCSE Biology Lesson Plan Checker (v6.0, HOD-grade)
# Run: uv run streamlit run app.py
# Python: 3.11+
#
# One-time references (users only upload the LP):
#   ./data/syllabus.pdf
#   ./data/scheme.pdf
#   ./data/rubric.xlsx
#
# Dependencies (minimum):
#   uv add streamlit python-pptx python-docx PyPDF2 pandas openpyxl pydantic httpx openai
# Optional (for OCR of images in PPTX): pillow pytesseract  (and a system tesseract install)
#   uv add pillow pytesseract

from __future__ import annotations
import io, os, re, json, hashlib, time, pathlib, typing as t

import streamlit as st
import pandas as pd
from pydantic import BaseModel, Field

import httpx
from openai import OpenAI
from PyPDF2 import PdfReader
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from docx import Document as DocxDocument

# ==========================
# Config
# ==========================
APP_TITLE   = "IGCSE Biology — Lesson Plan Checker (LLM)"
APP_VERSION = "6.0"

DATA_DIR = pathlib.Path(__file__).parent / "data"
SYLLABUS_PATH = DATA_DIR / "syllabus.pdf"
SCHEME_PATH   = DATA_DIR / "scheme.pdf"
RUBRIC_PATH   = DATA_DIR / "rubric.xlsx"

OPENAI_MODEL = os.environ.get("OPENAI_MODEL", "gpt-4o-mini")
client = OpenAI(api_key=os.environ.get("OPENAI_API_KEY"), http_client=httpx.Client(verify=False))

BLOOM_VERBS: dict[str, list[str]] = {
    "Remember":  ["define","state","list","label","recall","identify","name"],
    "Understand":["describe","explain","summarise","classify","discuss"],
    "Apply":     ["apply","use","construct","demonstrate","illustrate","calculate"],
    "Analyse":   ["analyse","compare","contrast","distinguish","differentiate","justify","debate"],
    "Evaluate":  ["evaluate","argue","assess","critique","judge"],
    "Create":    ["design","create","compose","plan","propose","develop","construct"],
}

AO_KEYS = ["AO1","AO2","AO3"]  # Knowledge; Handling information/problem-solving; Experimental/investigative

# ==========================
# JSON Schemas (fixed)
# ==========================
EXTRACT_SCHEMA = {
  "type": "object",
  "properties": {
    "unit_topic": {"type": "string"},
    "learning_objectives": {"type": "array", "items": {"type": "string"}},
    "success_criteria": {"type": "array", "items": {"type": "string"}},
    "activities": {
      "type": "array",
      "items": {
        "type": "object",
        "properties": {
          "slide": {"type": ["integer", "null"]},
          "summary": {"type": "string"},
          "type": {"type": "string"}
        },
        "required": ["summary"]
      }
    },
    "assessments": {
      "type": "array",
      "items": {
        "type": "object",
        "properties": {
          "slide": {"type": ["integer", "null"]},
          "summary": {"type": "string"},
          "type": {"type": "string"}
        },
        "required": ["summary"]
      }
    },
    "resources": {"type": "array", "items": {"type": "string"}},
    "vocabulary": {"type": "array", "items": {"type": "string"}},
    "literacy_strategies": {"type": "array", "items": {"type": "string"}},
    "blooms_by_slide": {
      "type": "object",
      "additionalProperties": {
        "type": "array",
        "items": {"type": "string"}
      }
    },
    "sow_alignment": {
      "type": "object",
      "additionalProperties": {
        "type": "array",
        "items": {
          "type": "object",
          "properties": {
            "slide": {"type": ["integer", "null"]},
            "quote": {"type": "string"}
          },
          "required": ["quote"]
        }
      }
    },
    "ao_coverage": {
      "type": "object",
      "additionalProperties": {"type": "integer"}
    },
    "lo_traces": {
      "type": "array",
      "items": {
        "type": "object",
        "properties": {
          "lo": {"type": "string"},
          "sc": {"type": ["string", "null"]},
          "activities": {
            "type": "array",
            "items": {
              "type": "object",
              "properties": {
                "slide": {"type": ["integer", "null"]},
                "quote": {"type": "string"}
              },
              "required": ["quote"]
            }
          },
          "assessments": {
            "type": "array",
            "items": {
              "type": "object",
              "properties": {
                "slide": {"type": ["integer", "null"]},
                "quote": {"type": "string"}
              },
              "required": ["quote"]
            }
          },
          "gaps": {"type": "array", "items": {"type": "string"}}
        },
        "required": ["lo"]
      }
    }
  },
  "required": ["learning_objectives", "activities", "assessments", "blooms_by_slide"]
}

SCORE_SCHEMA = {
  "type":"object",
  "properties":{
    "scores":{"type":"array","items":{"type":"object","properties":{
      "criterion":{"type":"string"},
      "score":{"type":"integer","minimum":1,"maximum":3},
      "level":{"type":"string"},
      "weight":{"type":"number"},
      "justification":{"type":"string"},
      "improvements":{"type":"array","items":{"type":"string"}},
      "missing_flags":{"type":"array","items":{"type":"string"}},
      "evidence":{"type":"array","items":{"type":"object","properties":{
        "slide":{"type":["integer","null"]},"quote":{"type":"string"}},"required":["quote"]}}
    },"required":["criterion","score","level"]}},
    "bloom_coverage":{"type":"object","additionalProperties":{"type":"integer"}},
    "ao_coverage":{"type":"object","additionalProperties":{"type":"integer"}}
  },
  "required":["scores","bloom_coverage"]
}

# ==========================
# Models
# ==========================
class Evidence(BaseModel):
    slide: int | None = None
    quote: str

class CriterionScore(BaseModel):
    criterion: str
    score: int
    level: str
    weight: float = 1.0
    justification: str = ""
    improvements: list[str] = Field(default_factory=list)
    missing_flags: list[str] = Field(default_factory=list)
    evidence: list[Evidence] = Field(default_factory=list)

class AnalysisResult(BaseModel):
    overall_pct: float
    bloom_coverage: dict[str, int]
    ao_coverage: dict[str, int]
    igcse_alignment: dict[str, list[Evidence]]
    scores: list[CriterionScore]
    extracted: dict  # raw extracted dict (includes lo_traces, vocabulary, etc.)

# ==========================
# OCR (optional) for images in PPTX
# ==========================
def get_ocr_fn():
    try:
        from PIL import Image
        import pytesseract
        def _ocr(image_bytes: bytes) -> str:
            try:
                img = Image.open(io.BytesIO(image_bytes))
                return pytesseract.image_to_string(img)
            except Exception:
                return ""
        return _ocr
    except Exception:
        return None

# ==========================
# Helpers
# ==========================
@st.cache_data(show_spinner=False)
def read_pdf_text(path: pathlib.Path, max_pages: int | None = None) -> list[str]:
    if not path.exists():
        return []
    with path.open("rb") as f:
        reader = PdfReader(f)
        n = len(reader.pages) if max_pages is None else min(len(reader.pages), max_pages)
        return [(reader.pages[i].extract_text() or "") for i in range(n)]

@st.cache_data(show_spinner=False)
def load_rubric(path: pathlib.Path) -> pd.DataFrame | None:
    if not path.exists():
        return None
    df = pd.read_excel(path)
    cols = list(df.columns)
    col_map = {}
    for i, name in enumerate(["Criteria","Emerging","Proficient","Exemplary","Weight"]):
        if i < len(cols): col_map[cols[i]] = name
    df = df.rename(columns=col_map)
    if "Weight" not in df.columns:
        df["Weight"] = 1.0
    return df

@st.cache_data(show_spinner=False)
def build_sow_index(pages: list[str]) -> dict[str, str]:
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

def safe_evidence_list(items: t.Iterable[t.Any]) -> list[Evidence]:
    out: list[Evidence] = []
    for e in items or []:
        if isinstance(e, Evidence):
            out.append(e)
        elif isinstance(e, dict):
            try:
                out.append(Evidence(**e))
            except Exception:
                slide = e.get("slide") if isinstance(e.get("slide"), (int, type(None))) else None
                quote = str(e.get("quote", "")).strip()
                if quote:
                    out.append(Evidence(slide=slide, quote=quote))
        else:
            s = str(e)
            if s:
                out.append(Evidence(slide=None, quote=s))
    return out

def parse_pptx(file_bytes: bytes, ocr_images: bool) -> list[dict]:
    pres = Presentation(io.BytesIO(file_bytes))
    ocr_fn = get_ocr_fn() if ocr_images else None
    slides = []
    for i, s in enumerate(pres.slides, start=1):
        texts = []
        for shape in s.shapes:
            # Text frames
            if hasattr(shape, "text") and shape.text:
                t = shape.text.strip()
                if t:
                    texts.append(t)
                continue
            # Pictures -> optional OCR
            try:
                if shape.shape_type == MSO_SHAPE_TYPE.PICTURE and ocr_fn:
                    img = shape.image
                    if hasattr(img, "blob"):
                        ocr_txt = ocr_fn(img.blob)
                        if ocr_txt and ocr_txt.strip():
                            texts.append(f"[OCR] {ocr_txt.strip()}")
                    else:
                        texts.append("[Image-based activity]")
                elif shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    texts.append("[Image-based activity]")
            except Exception:
                # Non-fatal; keep moving
                pass
        slides.append({"slide": i, "text": "\n".join([t for t in texts if t])})
    return slides

def parse_docx(file_bytes: bytes) -> list[dict]:
    doc = DocxDocument(io.BytesIO(file_bytes))
    slides, buff, idx = [], [], 1
    for p in doc.paragraphs:
        t = p.text.strip()
        if not t:
            continue
        buff.append(t)
        if any(x in t.lower() for x in ["lesson ","learning objective","success criteria","task ","assessment","plenary"]):
            slides.append({"slide": idx, "text": "\n".join(buff)})
            buff, idx = [], idx+1
    if buff:
        slides.append({"slide": idx, "text": "\n".join(buff)})
    return slides

from pdf2image import convert_from_bytes

def parse_pdf_lp(file_bytes: bytes, ocr_images: bool = True) -> list[dict]:
    """
    Parse a PDF lesson plan.
    - If PDF has a text layer -> use PyPDF2 text.
    - If a page has no text -> fallback to OCR (if enabled).
    """
    reader = PdfReader(io.BytesIO(file_bytes))
    slides = []
    for i, page in enumerate(reader.pages, start=1):
        # Try to get embedded text
        text = page.extract_text() or ""
        if not text.strip() and ocr_images:
            try:
                # Render page to image and OCR
                images = convert_from_bytes(file_bytes, first_page=i, last_page=i, dpi=200)
                ocr_texts = []
                ocr_fn = get_ocr_fn()
                if ocr_fn:
                    for img in images:
                        buf = io.BytesIO()
                        img.save(buf, format="PNG")
                        ocr_texts.append(ocr_fn(buf.getvalue()))
                if ocr_texts:
                    text = "[OCR] " + "\n".join(t.strip() for t in ocr_texts if t and t.strip())
            except Exception as e:
                text = "[Image-based page; OCR failed]"
        slides.append({"slide": i, "text": text})
    return slides


def heuristic_bloom_counts(slides: list[dict]) -> dict[str,int]:
    counts = {k:0 for k in BLOOM_VERBS}
    for s in slides:
        low = s["text"].lower()
        for lvl, verbs in BLOOM_VERBS.items():
            if any(re.search(r"\b" + re.escape(v) + r"\b", low) for v in verbs):
                counts[lvl] += 1
    return counts

def llm_json(messages: list[dict], temperature: float = 0.1) -> dict:
    resp = client.chat.completions.create(
        model=OPENAI_MODEL,
        temperature=temperature,
        top_p=0.1,
        messages=messages,
        response_format={"type": "json_object"},
    )
    txt = resp.choices[0].message.content or "{}"
    try:
        return json.loads(txt)
    except Exception:
        m = re.search(r"\{[\s\S]*\}", txt)
        return json.loads(m.group(0)) if m else {}

def heuristic_ao_coverage(slides: list[dict]) -> dict[str,int]:
    cov = {"AO1":0,"AO2":0,"AO3":0}
    for s in slides:
        txt = s["text"].lower()
        if any(k in txt for k in ["state","define","list","recall"]):
            cov["AO1"] += 1
        if any(k in txt for k in ["analyse","interpret","compare","justify"]):
            cov["AO2"] += 1
        if any(k in txt for k in ["investigate","experiment","practical","measure"]):
            cov["AO3"] += 1
    return cov


# ==========================
# Prompt builders (SOTA, pro tone)
# ==========================
def build_extract_messages(slides: list[dict], sow_index: dict[str,str], syllabus_pages: list[str]) -> list[dict]:
    slide_summaries = [{"slide": s["slide"], "text": (s["text"][:1600] + ("…" if len(s["text"])>1600 else ""))} for s in slides]
    sow_hint = "\n".join([f"{k}: {v[:200]}" for k,v in list(sow_index.items())[:80]])
    syllabus_hint = "\n".join([p[:240] for p in syllabus_pages[:10]])
    return [
        {"role": "system", "content": (
            "ROLE: Senior Head of Science & QA Inspector.\n"
            "TASK: Extract a structured lesson plan representation and map it to IGCSE syllabus & scheme of work.\n"
            "OUTPUT: Valid JSON only per schema. Cite slide numbers. Be strict but capture everything present."
        )},
        {"role": "system", "content": (
            "Include:\n"
            "- unit_topic, learning_objectives, success_criteria, activities, assessments, resources\n"
            "- detect 'Keywords'/'Vocabulary' and 'Literacy' on any slide → put terms in 'vocabulary' and literacy notes in 'literacy_strategies'\n"
            "- blooms_by_slide tagging; sow_alignment {code: [{slide, quote}]}; lo_traces (LO→SC→Activities→Assessments with gaps)\n"
            "- ao_coverage: count how many tasks/assessments hit AO1, AO2, AO3"
            "If a slide contains an image-only element (diagram, question, worksheet), record it as [Image-based activity] even if OCR is partial."
        )},
        {"role": "user", "content": json.dumps({
            "slides": slide_summaries,
            "sow_index_hints": sow_hint,
            "syllabus_hints": syllabus_hint,
            "json_schema": EXTRACT_SCHEMA
        })}
    ]

def build_score_messages(extracted: dict, rubric_df: pd.DataFrame, heuristic_bloom: dict[str,int], conservative: bool) -> list[dict]:
    rubric_items = []
    if rubric_df is not None and not rubric_df.empty:
        for _, row in rubric_df.iterrows():
            crit = str(row.get("Criteria","")).strip()
            if not crit or crit.lower().startswith("criteria"):
                continue
            rubric_items.append({
                "criterion":  crit,
                "emerging":   str(row.get("Emerging","")),
                "proficient": str(row.get("Proficient","")),
                "exemplary":  str(row.get("Exemplary","")),
                "weight":     float(row.get("Weight", 1.0)),
            })

    strict_text = "Apply strict thresholds; when ambiguous, down-score." if conservative else "Use balanced thresholds."

    return [
        {
            "role": "system",
            "content": (
                "ROLE: Senior Head of Science & QA Inspector.\n"
                "TASK: Score EACH rubric criterion for the uploaded lesson plan.\n"
                f"{strict_text}\n\n"
                "Scoring: 1=Emerging, 2=Proficient, 3=Exemplary.\n"
                "Rules:\n"
                "- Vocabulary criterion: 1=no vocab/literacy; 2=keywords listed but not integrated; 3=keywords integrated into SCs/activities/assessments.\n"
                "- If a criterion is scored 2 (Proficient), ALWAYS list what is missing that prevents it from reaching 3.\n"
                "- If scored 1 (Emerging), list what is missing to reach 2 and 3.\n"
                "- If scored 3 (Exemplary), still include at least one refinement opportunity.\n\n"
                "For EACH criterion you MUST return:\n"
                "- justification: 1–2 sentence rationale with slide references if possible.\n"
                "- missing_flags: list of missing evidence/weaknesses. NEVER return ['None'] for scores <3. If 3, return ['Minor refinements possible'].\n"
                "- improvements: exactly 3 actionable steps: one starting with 'Fix-Now:', one with 'Improve-Next:', one with 'Extend:'.\n"
                "Be precise, avoid fluff, and tie comments to IGCSE standards/AOs where relevant."
            )
        },
        {
            "role": "user",
            "content": json.dumps({
                "rubric": rubric_items,
                "extracted": extracted,
                "heuristic_bloom_coverage": heuristic_bloom,
                "json_schema": {
                    "type": "object",
                    "properties": {
                        "scores": {
                            "type": "array",
                            "items": {
                                "type": "object",
                                "properties": {
                                    "criterion": {"type": "string"},
                                    "score": {"type": "integer"},
                                    "level": {"type": "string"},
                                    "justification": {"type": "string"},
                                    "missing_flags": {"type": "array", "items": {"type": "string"}},
                                    "improvements": {"type": "array", "items": {"type": "string"}}
                                },
                                "required": ["criterion","score","level","justification","missing_flags","improvements"]
                            }
                        }
                    },
                    "required": ["scores"]
                }
            })
        }
    ]



# ==========================
# Core pipeline
# ==========================
def run_analysis(slides: list[dict], sow_pages: list[str], syllabus_pages: list[str], rubric_df: pd.DataFrame, conservative: bool) -> AnalysisResult:
    sow_index = build_sow_index(sow_pages)

    # 1) Extract
    raw_ext = llm_json(build_extract_messages(slides, sow_index, syllabus_pages), temperature=0.08)
    extracted: dict = raw_ext if isinstance(raw_ext, dict) else {}

    # 2) Bloom coverage (fallback)
    bloom_counts = {k:0 for k in BLOOM_VERBS}
    for vals in (extracted.get("blooms_by_slide") or {}).values():
        for lvl in vals:
            if lvl in bloom_counts:
                bloom_counts[lvl] += 1
    if sum(bloom_counts.values()) == 0:
        bloom_counts = heuristic_bloom_counts(slides)

    # 3) AO coverage
    ao_cov = {k: int((extracted.get("ao_coverage") or {}).get(k, 0)) for k in AO_KEYS}
    if sum(ao_cov.values()) == 0:
        print("oops")
        ao_cov = heuristic_ao_coverage(slides)

    # 4) Score
    scored = llm_json(build_score_messages(extracted, rubric_df, bloom_counts, conservative), temperature=0.08)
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
            missing_flags=[str(x) for x in item.get("missing_flags", [])][:5],
            evidence=evs
        ))

    # 5) IGCSE alignment map
    igcse_alignment: dict[str, list[Evidence]] = {}
    for code, evs in (extracted.get("sow_alignment") or {}).items():
        igcse_alignment[code] = safe_evidence_list(evs)[:5]

    # 6) Overall
    if not scores:
        return AnalysisResult(
            overall_pct=0.0, bloom_coverage=bloom_counts, ao_coverage=ao_cov,
            igcse_alignment=igcse_alignment, scores=[], extracted=extracted
        )

    tot = sum(min(3, max(1, s.score)) * (s.weight or 1.0) for s in scores)
    max_tot = sum(3 * (s.weight or 1.0) for s in scores)
    overall = round(100 * tot / max_tot, 1) if max_tot else 0.0

    return AnalysisResult(
        overall_pct=overall, bloom_coverage=bloom_counts, ao_coverage=ao_cov,
        igcse_alignment=igcse_alignment, scores=scores, extracted=extracted
    )

# ==========================
# Report builder
# ==========================
def build_markdown_report(result: AnalysisResult, file_label: str, hod_comments: dict[str,str]) -> str:
    md = [f"# Lesson Plan QA Report — {file_label}", "", f"**Overall Score:** {result.overall_pct}%\n"]

    ext = result.extracted or {}
    if ext.get("learning_objectives") or ext.get("success_criteria"):
        md.append("## Stated intentions")
        if ext.get("learning_objectives"):
            md.append("**Learning Objectives**")
            for x in ext["learning_objectives"][:12]:
                md.append(f"- {x}")
        if ext.get("success_criteria"):
            md.append("**Success Criteria**")
            for x in ext["success_criteria"][:12]:
                md.append(f"- {x}")
        if ext.get("vocabulary"):
            md.append("**Vocabulary**")
            md.extend([f"- {w}" for w in ext["vocabulary"][:20]])
        if ext.get("literacy_strategies"):
            md.append("**Literacy strategies**")
            md.extend([f"- {w}" for w in ext["literacy_strategies"][:10]])
        md.append("")

    # Traceability
    if ext.get("lo_traces"):
        md.append("## Traceability (LO → SC → Activities → Assessments)")
        for tr in ext["lo_traces"]:
            md.append(f"**LO:** {tr.get('lo','')}")
            if tr.get("sc"): md.append(f"- SC: {tr['sc']}")
            if tr.get("activities"):
                md.append("- Activities:")
                for ev in tr["activities"]:
                    tag = f"Slide {ev.get('slide')}: " if ev.get("slide") else ""
                    md.append(f"  - {tag}{ev.get('quote','')}")
            if tr.get("assessments"):
                md.append("- Assessments:")
                for ev in tr["assessments"]:
                    tag = f"Slide {ev.get('slide')}: " if ev.get("slide") else ""
                    md.append(f"  - {tag}{ev.get('quote','')}")
            if tr.get("gaps"):
                md.append("- Gaps:")
                for g in tr["gaps"]:
                    md.append(f"  - {g}")
            md.append("")
        md.append("")

    # Per-criterion
    md.append("## Per-criterion analysis\n")
    for sc in result.scores:
        md.append(f"### {sc.criterion}: {sc.level} ({sc.score}/3)")
        if sc.justification: md.append(f"- **Rationale:** {sc.justification}")
        if sc.missing_flags:
            md.append("- **Missing evidence:**")
            for m in sc.missing_flags: md.append(f"  - {m}")
        if sc.evidence:
            md.append("- **Evidence (slide-linked):**")
            for ev in sc.evidence:
                tag = f"Slide {ev.slide}: " if ev.slide else ""
                md.append(f"  - {tag}{ev.quote}")
        if sc.improvements:
            md.append("- **Targeted actions:**")
            for tip in sc.improvements: md.append(f"  - {tip}")
        hc = (hod_comments or {}).get(sc.criterion, "").strip()
        if hc: md.append(f"- **HOD comment:** {hc}")
        md.append("")

    md.append("## Bloom's taxonomy coverage")
    for k, v in result.bloom_coverage.items():
        md.append(f"- {k}: {v} evident slides")

    if result.ao_coverage:
        md.append("\n## Assessment Objectives (AO) coverage")
        for k in AO_KEYS:
            md.append(f"- {k}: {int(result.ao_coverage.get(k,0))} tasks")

    if result.igcse_alignment:
        md.append("\n## IGCSE alignment (SOW codes)")
        for code, evs in result.igcse_alignment.items():
            md.append(f"- **{code}**")
            for ev in evs:
                md.append(f"  - Slide {ev.slide}: {ev.quote}")

    return "\n".join(md)

# ==========================
# Hash & session cache
# ==========================
def _sha256_bytes(*parts: bytes) -> str:
    h = hashlib.sha256()
    for p in parts: h.update(p)
    return h.hexdigest()

def make_analysis_key(lp_bytes: bytes, rubric_df: pd.DataFrame, sow_pages: list[str], syllabus_pages: list[str], model: str, conservative: bool, ocr_images: bool) -> str:
    rubric_bytes = (rubric_df.to_csv(index=False) if rubric_df is not None else "").encode("utf-8")
    sow_bytes    = "\n".join(sow_pages[:60]).encode("utf-8")
    syl_bytes    = "\n".join(syllabus_pages[:60]).encode("utf-8")
    flags        = f"{APP_VERSION}|{model}|{conservative}|ocr={ocr_images}".encode("utf-8")
    return _sha256_bytes(lp_bytes, rubric_bytes, sow_bytes, syl_bytes, flags)

# ==========================
# UI
# ==========================
st.set_page_config(page_title=APP_TITLE, layout="wide")
st.title(f"{APP_TITLE} (v{APP_VERSION})")

with st.sidebar:
    st.markdown("### Upload lesson plan")
    lp_file = st.file_uploader(".pptx, .docx, or .pdf", type=["pptx","docx","pdf"], accept_multiple_files=False)

    st.markdown("### Options")
    conservative = st.toggle("Conservative scoring (stricter)", value=True)
    ocr_images   = st.toggle("OCR images (if available)", value=False)
    force_fresh  = st.toggle("Force fresh analysis (ignore cache)", value=False)

    run_btn = st.button("Run LLM Analysis", type="primary", use_container_width=True)

# References
sow_pages      = read_pdf_text(SCHEME_PATH)
syllabus_pages = read_pdf_text(SYLLABUS_PATH)
rubric_df      = load_rubric(RUBRIC_PATH)

missing = []
if not sow_pages: missing.append("scheme.pdf")
if not syllabus_pages: missing.append("syllabus.pdf")
if rubric_df is None: missing.append("rubric.xlsx")
if missing:
    st.warning("Missing in ./data: " + ", ".join(missing) + ". Place these once so users only upload the LP.")

# Session state
if "analysis_cache"   not in st.session_state: st.session_state.analysis_cache = {}
if "analysis_payload" not in st.session_state: st.session_state.analysis_payload = None
if "analysis_key"     not in st.session_state: st.session_state.analysis_key = None
if "hod_comments"     not in st.session_state: st.session_state.hod_comments = {}

def render_payload(payload: dict):
    # reconstruct models
    result = AnalysisResult(**payload["result"])
    ext = result.extracted or {}
    col1, col2 = st.columns([7,5], gap="large")

    with col1:
        st.subheader("Overall")
        st.metric("Overall score", f"{result.overall_pct}%")
        st.progress(min(int(result.overall_pct), 100))

        if result.ao_coverage:
            st.subheader("Assessment Objectives (AO) coverage")
            df_ao = pd.DataFrame({"AO": AO_KEYS, "Count": [int(result.ao_coverage.get(k,0)) for k in AO_KEYS]})
            st.bar_chart(df_ao, x="AO", y="Count")

        st.subheader("Per-criterion")
        for sc in result.scores:
            warn = f"  ⚠️ {'; '.join(sc.missing_flags[:3])}" if sc.missing_flags else ""
            with st.expander(f"{sc.criterion} — {sc.level} ({sc.score}/3)", expanded=False):
                st.markdown("### Rationale")
                st.write(sc.justification or "No rationale provided")

                st.markdown("### Missing Evidence")
                for m in (sc.missing_flags or ["None"]):
                    st.write(f"- {m}")

                st.markdown("### Targeted Actions")
                if sc.improvements:
                    for tip in sc.improvements:
                        st.write(f"- {tip}")
                else:
                    st.write("- Fix-Now: None")
                    st.write("- Improve-Next: None")
                    st.write("- Extend: None")

                st.markdown("### HOD Comment (editable)")
                key = f"hod_{sc.criterion}"
                current = st.session_state.hod_comments.get(sc.criterion, "")
                st.session_state.hod_comments[sc.criterion] = st.text_area("", value=current, key=key)

        st.subheader("Bloom's taxonomy coverage")
        df_bloom = pd.DataFrame({"Level": list(result.bloom_coverage.keys()), "Count": list(result.bloom_coverage.values())})
        st.bar_chart(df_bloom, x="Level", y="Count")

        if ext.get("lo_traces"):
            st.subheader("Traceability (LO → SC → Activities → Assessments)")
            for tr in ext["lo_traces"]:
                with st.expander(f"LO: {tr.get('lo','')}", expanded=False):
                    if tr.get("sc"): st.markdown(f"**SC:** {tr.get('sc')}")
                    if tr.get("activities"):
                        st.markdown("**Activities:**")
                        for ev in tr["activities"]:
                            tag = f"Slide {ev.get('slide')}: " if ev.get("slide") else ""
                            st.caption(f"- {tag}{ev.get('quote','')}")
                    if tr.get("assessments"):
                        st.markdown("**Assessments:**")
                        for ev in tr["assessments"]:
                            tag = f"Slide {ev.get('slide')}: " if ev.get("slide") else ""
                            st.caption(f"- {tag}{ev.get('quote','')}")
                    if tr.get("gaps"):
                        st.markdown("**Gaps:**")
                        for g in tr["gaps"]:
                            st.write(f"- {g}")

    with col2:
        st.subheader("IGCSE alignment (SOW)")
        if result.igcse_alignment:
            for code, evs in result.igcse_alignment.items():
                st.markdown(f"**{code}**")
                for ev in evs: st.caption(f"Slide {ev.slide}: {ev.quote}")
        else:
            st.info("No explicit SOW alignment detected.")

        if ext.get("vocabulary") or ext.get("literacy_strategies"):
            st.subheader("Vocabulary & Literacy")
            if ext.get("vocabulary"):
                st.markdown("**Keywords**")
                st.caption(", ".join(ext["vocabulary"][:30]))
            if ext.get("literacy_strategies"):
                st.markdown("**Strategies**")
                for s_ in ext["literacy_strategies"][:8]:
                    st.caption(f"- {s_}")

        with st.expander("Rubric reference", expanded=False):
            try:
                if rubric_df is not None:
                    for _, row in rubric_df.iterrows():
                        crit = str(row.get("Criteria","")).strip()
                        if not crit or crit.lower().startswith("criteria"): continue
                        st.markdown(f"**{crit}**")
                        st.caption(f"Emerging: {row.get('Emerging','')}")
                        st.caption(f"Proficient: {row.get('Proficient','')}")
                        st.caption(f"Exemplary: {row.get('Exemplary','')}")
            except Exception as e:
                st.warning(f"Could not render rubric: {e}")

        st.subheader("Export")
        report_md = build_markdown_report(result, payload["file"], st.session_state.hod_comments)
        st.download_button("Download report (Markdown)", report_md, file_name="lesson_plan_report.md")

        export_payload = {
            "file": payload["file"],
            "result": result.model_dump(),
            "hod_comments": st.session_state.hod_comments,
            "analysis_key": st.session_state.analysis_key,
            "created_at": payload.get("created_at"),
            "app_version": APP_VERSION,
        }
        st.download_button("Download raw JSON", json.dumps(export_payload, indent=2), file_name="lesson_plan_analysis.json")

# Show previous payload if present
if st.session_state.analysis_payload is not None:
    render_payload(st.session_state.analysis_payload)

# Run analysis
if run_btn and lp_file is not None and rubric_df is not None and sow_pages and syllabus_pages:
    lp_bytes = lp_file.getvalue() if hasattr(lp_file, "getvalue") else lp_file.read()
    lower = lp_file.name.lower()
    if   lower.endswith(".pptx"): slides = parse_pptx(lp_bytes, ocr_images=ocr_images)
    elif lower.endswith(".docx"): slides = parse_docx(lp_bytes)
    else:                         slides = parse_pdf_lp(lp_bytes, ocr_images=ocr_images)

    key = make_analysis_key(lp_bytes, rubric_df, sow_pages, syllabus_pages, OPENAI_MODEL, conservative, ocr_images)
    if (not force_fresh) and key in st.session_state.analysis_cache:
        st.session_state.analysis_payload = st.session_state.analysis_cache[key]
        st.session_state.analysis_key = key
        st.success("Loaded analysis from cache.")
        st.rerun()
    else:
        with st.spinner("Running analysis with LLM…"):
            result = run_analysis(slides, sow_pages, syllabus_pages, rubric_df, conservative)
        payload = {
            "file": lp_file.name,
            "result": result.model_dump(),
            "created_at": int(time.time()),
        }
        st.session_state.analysis_cache[key] = payload
        st.session_state.analysis_payload = payload
        st.session_state.analysis_key = key
        # initialise per-criterion HOD comments
        st.session_state.hod_comments = {c.criterion: "" for c in result.scores}
        st.success("Analysis complete and cached.")
        st.rerun()

elif run_btn and lp_file is None:
    st.info("Please upload a lesson plan (.pptx/.docx/.pdf).")

if st.session_state.analysis_payload is None:
    st.info("Place syllabus.pdf, scheme.pdf, rubric.xlsx in ./data once. Upload an LP and click Run. Results are cached so you can open/close panels without re-analysis.")
