# app.py — IGCSE Biology Lesson Plan Checker (v7.0)
# Run: uv run streamlit run app.py
# Python: 3.11+
#
# One-time references (users only upload the LP):
#   ./data/syllabus.pdf
#   ./data/scheme.pdf
#   ./data/rubric.xlsx
#
# Env:
#   OPENAI_API_KEY must be set
#   OPENAI_MODEL (optional, default "gpt-4o-mini")
#
# Dependencies:
#   uv add streamlit python-pptx python-docx PyPDF2 pandas openpyxl pydantic httpx openai
# Optional OCR:
#   uv add pillow pytesseract pdf2image
#   (pdf2image requires poppler installed on the system)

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
APP_VERSION = "7.0"

DATA_DIR = pathlib.Path(__file__).parent / "data"
SYLLABUS_PATH = DATA_DIR / "syllabus.pdf"
SCHEME_PATH   = DATA_DIR / "scheme.pdf"
RUBRIC_PATH   = DATA_DIR / "rubric.xlsx"

OPENAI_MODEL = os.environ.get("OPENAI_MODEL", "gpt-4o-mini")
client = OpenAI(api_key=os.environ.get("OPENAI_API_KEY"), http_client=httpx.Client(verify=False))

# ==========================
# Heuristic tables (fallbacks)
# ==========================
BLOOM_VERBS: dict[str, list[str]] = {
    "Remember":  ["define","state","list","label","recall","identify","name"],
    "Understand":["describe","explain","summarise","classify","discuss"],
    "Apply":     ["apply","use","construct","demonstrate","illustrate","calculate"],
    "Analyse":   ["analyse","compare","contrast","distinguish","differentiate","justify","debate"],
    "Evaluate":  ["evaluate","argue","assess","critique","judge"],
    "Create":    ["design","create","compose","plan","propose","develop","construct"],
}
AO_KEYS = ["AO1","AO2","AO3"]  # Knowledge; Handling information/problem-solving; Experimental/investigative

SC_TIER_SYNONYMS = {
    "all":  ["all", "everyone", "must", "baseline"],
    "most": ["most", "should", "typical"],
    "some": ["some", "few", "could", "stretch", "higher achievers"],
}

# ==========================
# JSON Schemas (validated)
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
    },"required":["criterion","score","level","justification","missing_flags","improvements"]}},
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
# OCR helpers (optional)
# ==========================
def get_ocr_fn():
    """Return a callable(image_bytes)->text if pytesseract+PIL are available, else None."""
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

def pdf_page_to_images(file_bytes: bytes, first_page: int, last_page: int, dpi: int = 200):
    """Return list of PIL images for (first_page..last_page), or [] if pdf2image/poppler not available."""
    try:
        from pdf2image import convert_from_bytes
    except Exception:
        return []
    try:
        return convert_from_bytes(file_bytes, first_page=first_page, last_page=last_page, dpi=dpi)
    except Exception:
        return []

# ==========================
# Cacheable helpers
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

# ==========================
# Parsers
# ==========================
def parse_pptx(file_bytes: bytes, ocr_images: bool) -> list[dict]:
    pres = Presentation(io.BytesIO(file_bytes))
    ocr_fn = get_ocr_fn() if ocr_images else None
    slides = []
    for i, s in enumerate(pres.slides, start=1):
        texts = []
        for shape in s.shapes:
            if hasattr(shape, "text") and shape.text:
                t = shape.text.strip()
                if t: texts.append(t)
                continue
            try:
                if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    if ocr_fn and hasattr(shape, "image") and hasattr(shape.image, "blob"):
                        ocr_txt = ocr_fn(shape.image.blob)
                        if ocr_txt and ocr_txt.strip():
                            texts.append(f"[OCR] {ocr_txt.strip()}")
                        else:
                            texts.append("[Image-based activity]")
                    else:
                        texts.append("[Image-based activity]")
            except Exception:
                pass
        slides.append({"slide": i, "text": "\n".join([t for t in texts if t])})
    return slides

def parse_docx(file_bytes: bytes) -> list[dict]:
    doc = DocxDocument(io.BytesIO(file_bytes))
    slides, buff, idx = [], [], 1
    for p in doc.paragraphs:
        t = p.text.strip()
        if not t: continue
        buff.append(t)
        if any(x in t.lower() for x in ["lesson ","learning objective","success criteria","task ","assessment","plenary"]):
            slides.append({"slide": idx, "text": "\n".join(buff)})
            buff, idx = [], idx + 1
    if buff: slides.append({"slide": idx, "text": "\n".join(buff)})
    return slides

def parse_pdf_lp(file_bytes: bytes, ocr_images: bool) -> list[dict]:
    reader = PdfReader(io.BytesIO(file_bytes))
    slides = []
    for i, page in enumerate(reader.pages, start=1):
        text = page.extract_text() or ""
        if not text.strip() and ocr_images:
            images = pdf_page_to_images(file_bytes, first_page=i, last_page=i, dpi=200)
            if images:
                ocr_fn = get_ocr_fn()
                ocr_texts = []
                if ocr_fn:
                    for img in images:
                        buf = io.BytesIO()
                        img.save(buf, format="PNG")
                        ocr_texts.append(ocr_fn(buf.getvalue()))
                if ocr_texts:
                    text = "[OCR] " + "\n".join(t.strip() for t in ocr_texts if t and t.strip())
                else:
                    text = "[Image-based page; OCR unavailable]"
            else:
                text = "[Image-based page; rendering unavailable]"
        elif not text.strip():
            text = "[Image-based page; no text layer]"
        slides.append({"slide": i, "text": text})
    return slides

# ==========================
# Heuristics (fallbacks)
# ==========================
def heuristic_bloom_counts(slides: list[dict]) -> dict[str,int]:
    counts = {k:0 for k in BLOOM_VERBS}
    for s in slides:
        low = s["text"].lower()
        for lvl, verbs in BLOOM_VERBS.items():
            if any(re.search(r"\b" + re.escape(v) + r"\b", low) for v in verbs):
                counts[lvl] += 1
    return counts

def heuristic_ao_coverage(slides: list[dict]) -> dict[str,int]:
    cov = {"AO1":0,"AO2":0,"AO3":0}
    for s in slides:
        txt = s["text"].lower()
        if any(k in txt for k in ["define","state","list","identify","describe","explain","recall"]):
            cov["AO1"] += 1
        if any(k in txt for k in ["analyse","interpret","compare","contrast","justify","evaluate","classify","use a key","dichotomous"]):
            cov["AO2"] += 1
        if any(k in txt for k in ["investigate","experiment","practical","measure","method","variables","results","risk"]):
            cov["AO3"] += 1
    return cov

def heuristic_sc_tiering(success_criteria: list[str]) -> dict:
    text = "\n".join(success_criteria or []).lower()
    return {
        "has_all":  any(w in text for w in SC_TIER_SYNONYMS["all"]),
        "has_most": any(w in text for w in SC_TIER_SYNONYMS["most"]),
        "has_some": any(w in text for w in SC_TIER_SYNONYMS["some"]),
        "count": len(success_criteria or [])
    }


# ==========================
# LLM wrappers
# ==========================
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

# ==========================
# Prompt builders (SOTA)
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
            "- blooms_by_slide tagging; sow_alignment {code: [{slide, quote}]}; ao_coverage; lo_traces (LO→SC→Activities→Assessments with gaps)\n"
            "If a slide contains an image-only element (diagram, question, worksheet), record it as [Image-based activity] even if OCR is partial."
        )},
        {"role": "user", "content": json.dumps({
            "slides": slide_summaries,
            "sow_index_hints": sow_hint,
            "syllabus_hints": syllabus_hint,
            "json_schema": EXTRACT_SCHEMA
        })}
    ]

def build_score_messages(
    extracted: dict,
    rubric_df: pd.DataFrame,
    heuristic_bloom: dict[str,int],
    conservative: bool
) -> list[dict]:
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

    # Pull hints for SC tiering so model is not blind
    sc_tiering = heuristic_sc_tiering(extracted.get("success_criteria", []))

    # LO/SC specific rules from the user
    lo_rules = (
        "Lesson Objective (LO) scoring: judge LO on SMART + syllabus alignment (AO is NOT required). "
        "SMART = Specific (syllabus-linked verbs), Measurable (teacher can track within lesson), "
        "Achievable, Realistic, Time-bound (40–50 min). All students should meet the LO."
    )
    sc_rules = (
        "Success Criteria (SC) scoring: judge as a set (order irrelevant). "
        "Tiering should be evident: baseline criteria for ALL students; one or two higher-order criteria for SOME (stretch). "
        "Use the following scoring rule:\n"
        "- 3 (Exemplary): all students' learning can be measured against the first four SCs aligned to the LO.\n"
        "- 2 (Proficient): most students can be measured against those first four SCs.\n"
        "- 1 (Emerging): few/some students can be measured against those first four SCs.\n"
        "Look for phrasing markers like all/most/some or must/should/could; when absent, infer from measurability and breadth. "
        "SCs must be measurable and explicitly linked to the LO."
    )

    style_rules = (
        "For EACH criterion you MUST return:\n"
        "- justification: 1–2 sentence rationale with slide references if possible.\n"
        "- missing_flags: list of missing evidence/weaknesses. "
        "NEVER return ['None'] for scores <3. If 3, return ['Minor refinements possible'] or a concrete refinement.\n"
        "- improvements: exactly 3 actionable steps: one starting with 'Fix-Now:', one with 'Improve-Next:', one with 'Extend:'.\n"
        "Be precise, avoid fluff, tie comments to IGCSE standards/AOs where relevant."
    )

    return [
        {"role": "system", "content": (
            "ROLE: Rigorous Lesson Plan Scorer for a high-standard school.\n"
            f"{strict_text}\n"
            "Score each rubric criterion (1=Emerging, 2=Proficient, 3=Exemplary).\n"
            "Vocabulary criterion: 1=no vocab/literacy; 2=vocab listed but not integrated; 3=keywords integrated into SCs/activities/assessments.\n"
            + lo_rules + "\n" + sc_rules + "\n" + style_rules
        )},
        {"role":"user","content": json.dumps({
            "rubric": rubric_items,
            "extracted": extracted,
            "heuristic_bloom_coverage": heuristic_bloom,
            "sc_tiering_hint": sc_tiering,
            "json_schema": SCORE_SCHEMA
        })}
    ]

# ==========================
# Core pipeline
# ==========================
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

def run_analysis(
    slides: list[dict],
    sow_pages: list[str],
    syllabus_pages: list[str],
    rubric_df: pd.DataFrame,
    conservative: bool
) -> AnalysisResult:
    sow_index = build_sow_index(sow_pages)

    # 1) Extract (LLM)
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

    # 3) AO coverage (LLM → heuristic fallback)
    ao_cov = {k: int((extracted.get("ao_coverage") or {}).get(k, 0)) for k in AO_KEYS}
    if sum(ao_cov.values()) == 0:
        ao_cov = heuristic_ao_coverage(slides)

    # 4) Score (LLM, with enforced missing_flags + improvements)
    scored = llm_json(build_score_messages(extracted, rubric_df, bloom_counts, conservative), temperature=0.08)

    scores: list[CriterionScore] = []
    for item in scored.get("scores", []):
        evs = safe_evidence_list(item.get("evidence", []))[:6]
        scores.append(CriterionScore(
            criterion=item.get("criterion",""),
            score=int(item.get("score",1)),
            level=item.get("level",""),
            weight=float(item.get("weight",1.0)) if item.get("weight") is not None else 1.0,
            justification=item.get("justification",""),
            improvements=[str(x) for x in item.get("improvements", [])][:3],
            missing_flags=[str(x) for x in item.get("missing_flags", [])][:6],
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
# Report builder (nice structure)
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
        md.append("**Rationale**")
        md.append(f"- {sc.justification or 'No rationale provided'}")
        md.append("**Missing evidence**")
        for m in (sc.missing_flags or ["Minor refinements possible" if sc.score==3 else "None detected (check manually)"]):
            md.append(f"- {m}")
        md.append("**Targeted actions**")
        if sc.improvements:
            for tip in sc.improvements: md.append(f"- {tip}")
        else:
            md.append("- Fix-Now: None")
            md.append("- Improve-Next: None")
            md.append("- Extend: None")
        hc = (hod_comments or {}).get(sc.criterion, "").strip()
        if hc: md.append(f"**HOD comment**\n- {hc}")
        md.append("")

    md.append("## Bloom's taxonomy coverage")
    for k, v in result.bloom_coverage.items():
        md.append(f"- {k}: {v} evident slides")

    if result.ao_coverage:
        md.append("\n## Assessment Objectives (AO) coverage")
        for k in AO_KEYS:
            md.append(f"- {int(result.ao_coverage.get(k,0))} tasks — {k}")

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

def make_analysis_key(
    lp_bytes: bytes,
    rubric_df: pd.DataFrame | None,
    sow_pages: list[str],
    syllabus_pages: list[str],
    model: str,
    conservative: bool,
    ocr_pptx: bool,
    ocr_pdf: bool
) -> str:
    rubric_bytes = (rubric_df.to_csv(index=False) if rubric_df is not None else "").encode("utf-8")
    sow_bytes    = "\n".join(sow_pages[:60]).encode("utf-8")
    syl_bytes    = "\n".join(syllabus_pages[:60]).encode("utf-8")
    flags        = f"{APP_VERSION}|{model}|{conservative}|ocr_pptx={ocr_pptx}|ocr_pdf={ocr_pdf}".encode("utf-8")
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
    ocr_pptx     = st.toggle("OCR images in PPTX (if available)", value=False)
    ocr_pdf      = st.toggle("OCR pages in PDFs (if needed)", value=True)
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
            with st.expander(f"{sc.criterion} — {sc.level} ({sc.score}/3)", expanded=False):
                st.markdown("### Rationale")
                st.write(sc.justification or "No rationale provided")

                st.markdown("### Missing Evidence")
                for m in (sc.missing_flags or ["Minor refinements possible" if sc.score==3 else "None detected (check manually)"]):
                    st.write(f"- {m}")

                st.markdown("### Targeted Actions")
                if sc.improvements:
                    for tip in sc.improvements:
                        st.write(f"- {tip}")
                else:
                    st.write("- Fix-Now: None")
                    st.write("- Improve-Next: None")
                    st.write("- Extend: None")

                st.markdown("### Evidence (slide-linked)")
                if sc.evidence:
                    for ev in sc.evidence:
                        tag = f"Slide {ev.slide}: " if ev.slide else ""
                        st.caption(f"- {tag}{ev.quote}")
                else:
                    st.caption("- (No explicit evidence captured)")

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
                if rubric_df is not None and not rubric_df.empty:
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

# If we already have payload, render it (fast navigation without re-running)
if st.session_state.analysis_payload is not None:
    render_payload(st.session_state.analysis_payload)

# Run analysis
if run_btn and lp_file is not None and rubric_df is not None and sow_pages and syllabus_pages:
    lp_bytes = lp_file.getvalue() if hasattr(lp_file, "getvalue") else lp_file.read()
    lower = lp_file.name.lower()
    if   lower.endswith(".pptx"): slides = parse_pptx(lp_bytes, ocr_images=ocr_pptx)
    elif lower.endswith(".docx"): slides = parse_docx(lp_bytes)
    else:                         slides = parse_pdf_lp(lp_bytes, ocr_images=ocr_pdf)

    key = make_analysis_key(lp_bytes, rubric_df, sow_pages, syllabus_pages, OPENAI_MODEL, conservative, ocr_pptx, ocr_pdf)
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
