import os, json, time, re
import anthropic
import yaml

# ── Model selection ───────────────────────────────────────────────────────────
HAIKU  = "claude-haiku-4-5-20251001"
SONNET = "claude-sonnet-4-6"


def _client():
    key = os.environ.get("ANTHROPIC_API_KEY")
    if not key:
        raise ValueError("ANTHROPIC_API_KEY not set")
    return anthropic.Anthropic(api_key=key)


def _call(system: str, user: str, max_tokens=3000, model=HAIKU) -> tuple[str, dict]:
    """Returns (text, usage_dict). Strips markdown fences."""
    c   = _client()
    msg = c.messages.create(
        model=model, max_tokens=max_tokens, system=system,
        messages=[{"role": "user", "content": user}]
    )
    raw   = msg.content[0].text.strip()
    usage = {"input": msg.usage.input_tokens, "output": msg.usage.output_tokens}
    print(f"[tokens] in={usage['input']} out={usage['output']} model={model}")
    if raw.startswith("```"):
        lines = raw.split("\n")
        end   = -1 if lines[-1].strip() == "```" else len(lines)
        raw   = "\n".join(lines[1:end])
    return raw, usage


# ═══════════════════════════════════════════════════════════════════════════════
# SYSTEM PROMPTS
# ═══════════════════════════════════════════════════════════════════════════════

_SLIDE_TYPES_SPEC = """
Available slide types and required fields:
- hero: headline, subheadline
- data-insight: title, metric (single bold stat), insight, source
- comparison: title, left_label, left_body, right_label, right_body
  (prefix body lines with + for pros, - for cons)
- three-pillars: title, pillars (list of 3: {icon, title, body})
- metrics-grid: title, metrics (list of 6: {number, label, delta})
- timeline: title, events (list 4-6: {year, label})
- quote: quote, attribution, context
- section-break: title, subtitle
- thank-you: title, contact
- agenda: title, items (list of 4-6 strings)
- team: title, members (list 2-4: {name, role, bio})
- process-flow: title, steps (list 3-5: {number, title, body})
- problem-solution: title, problem, solution, result
- full-visual: title, subtitle, bg_color (hex)
- exec-summary: title, points (list 3-5 strings), metric, metric_label
- call-to-action: title, subtitle, cta_primary, cta_secondary, contact
- competitive-matrix: title, features (list), competitors (list: {name, your_product: bool, scores: [bool]})
- case-study: title, client, industry, challenge, solution, result, metric, metric_label
- roadmap: title, quarters ({Q1:[{item,status}], Q2:..., Q3:..., Q4:...}) status: done|in-progress|planned
- appendix: title, items (list strings)
"""

_GENERATE_SYSTEM = f"""Generate a presentation as a YAML list of slide objects.

{_SLIDE_TYPES_SPEC}

HEADLINE RULES — this is the most important part:
Write headlines like a sharp analyst who has one shot to make the audience lean forward.

BAD (label): "Market Overview"
GOOD (insight): "Market grew 47% but we captured only 2% — that gap is the opportunity"

BAD (vague): "Strong Q3 Performance"
GOOD (specific): "Q3 revenue hit $4.2M, up 38% — first quarter we beat forecast"

BAD (generic): "Our Team"
GOOD (memorable): "8 people built $5M ARR without a dedicated sales team"

BAD (safe): "Product Features"
GOOD (confident): "Three decisions that cut churn from 8% to 1.4%"

Every headline should contain a number, a named outcome, or a tension that demands resolution.
Subheadlines add the second sentence — the "so what" or the context.

OTHER RULES:
- Start with hero, end with thank-you or call-to-action
- 5–15 content slides, mix types — do not repeat the same type twice in a row
- Max 6 bullets per slide; each bullet max 12 words
- metrics-grid: exactly 6 metrics with delta like "+38%" or "-12%"
- three-pillars: exactly 3 pillars, each with a single emoji icon
- competitive-matrix: your product column sets your_product: true
- Output RAW YAML only — no markdown fences, no explanation, start with "- type:"
"""

_DOC_SYSTEM = f"""Analyze this document and produce a presentation YAML.

STEP 1 — CLASSIFY the document. Fill these fields exactly:
  doc_type: business_plan|research_paper|meeting_notes|sales_proposal|technical_spec|financial_report|marketing_brief|legal_doc|personal_bio|other
  recommended_purpose: pitch|report|training|proposal|internal|conference
  recommended_audience: executive|investor|technical|client|internal|board
  complexity: simple|moderate|complex
  estimated_slides: 5-15
  key_themes: list of 3-5 strings (the actual themes, not generic labels)
  confidence: 0.0-1.0

STEP 2 — BUILD the presentation. Match slide types to content:
  - exec-summary: use for documents with 3+ key findings
  - data-insight: use for every metric or number that matters
  - competitive-matrix: use if competitors or alternatives are mentioned
  - roadmap: use if timeline, quarters, or phases are mentioned
  - case-study: use if client wins or proof points are described
  - three-pillars: use for any 3-part framework or argument
  - Always: hero first, call-to-action or thank-you last

STEP 3 — HEADLINE QUALITY check before returning:
  Every headline must have a number, a named outcome, or a tension.
  BAD: "Financial Overview" — GOOD: "Revenue up 40%, costs flat — margin expansion is real"
  BAD: "Next Steps" — GOOD: "Three decisions needed in the next 30 days"
  Max 6 bullets per slide, max 12 words each.
  Every data-insight slide needs a specific callout number in the metric field.

Return ONLY valid YAML, starting with "analysis:":
analysis:
  doc_type: ...
  recommended_purpose: ...
  recommended_audience: ...
  complexity: ...
  estimated_slides: ...
  key_themes: [...]
  confidence: 0.0
presentation:
  slides:
    - type: hero
      headline: ...
      subheadline: ...
    ...

{_SLIDE_TYPES_SPEC}
"""

_JUDGE_SYSTEM = """You are a McKinsey presentation coach. Analyze the presentation.
Return ONLY valid JSON (no markdown):
{
  "overall_score": 85,
  "dimensions": {
    "narrative_flow": 8, "clarity": 8, "data_storytelling": 7,
    "audience_fit": 8, "cta_strength": 7, "visual_balance": 8,
    "headline_quality": 9, "pacing": 7
  },
  "strengths": [
    {"point": "specific strength", "slide_ref": "Slide 1"}
  ],
  "improvements": [
    {"point": "specific issue", "action": "specific fix"}
  ],
  "quick_fixes": [
    {"slide": 1, "current": "existing text", "better": "improved text"}
  ],
  "verdict": "STRONG"
}
Provide exactly 3 strengths, 3 improvements, 3-5 quick fixes.
verdict: INVESTOR_READY | STRONG | NEEDS_WORK | REWORK
"""

_REFINE_SYSTEM = """You are a presentation editor. Apply ONLY the requested change.
Return ONLY valid JSON:
{"slides": [...complete updated list...], "changelog": ["description of changes"]}
"""

_SCRIPT_SYSTEM = """Generate a word-for-word presenter script.
Return ONLY valid JSON:
{
  "total_duration_minutes": 15,
  "slides": [
    {
      "slide_number": 1,
      "title": "...",
      "duration_seconds": 90,
      "script": "Good morning everyone...",
      "transition": "Now let's look at...",
      "emphasis": ["key phrase"],
      "audience_question": "Who here has...?"
    }
  ]
}
"""

_TRANSLATE_SYSTEM = """Translate all text values in these slides to {lang}.
Keep all YAML field names in English (they are code).
Translate only the string values.
Return ONLY valid YAML list of slides.
"""

_COMPRESS_SYSTEM = """Compress this presentation to exactly {n} slides.
Merge related slides, cut redundant content, keep highest-impact material.
Return ONLY valid YAML list of slides.
"""

_REMIX_SYSTEM = """Rewrite this presentation for a {to_audience} audience.
Change: tone, vocabulary, depth, emphasis, examples.
Keep: structure, key messages, factual data.
Return ONLY valid YAML list of slides.
"""

_ONE_PAGER_SYSTEM = """Distill this presentation into a single powerful exec-summary slide.
Include the most important metric, 3-5 key points, and a CTA.
Return ONLY valid YAML with a SINGLE slide object (not a list).
"""

_BRAND_SYSTEM = """You are not needed — brand apply is handled by the renderer."""


# ═══════════════════════════════════════════════════════════════════════════════
# SERVICE FUNCTIONS
# ═══════════════════════════════════════════════════════════════════════════════

def _parse_yaml_slides(raw: str) -> list:
    result = yaml.safe_load(raw)
    if isinstance(result, list):
        return result
    raise ValueError(f"Expected YAML list, got {type(result)}")


def generate_slides(prompt: str, audience="", slide_count=8, tone="professional") -> tuple[list, dict]:
    """Returns (slides, usage). Uses Haiku for ≤8 slides, Sonnet for more."""
    model  = HAIKU if slide_count <= 8 else SONNET
    user   = f"Prompt: {prompt}\nAudience: {audience or 'general'}\nSlide count: {slide_count}\nTone: {tone}"
    raw, usage = _call(_GENERATE_SYSTEM, user, max_tokens=3000, model=model)

    try:
        slides = _parse_yaml_slides(raw)
    except Exception as e:
        print(f"[retry] YAML parse failed ({e}), retrying with fix prompt")
        raw2, usage2 = _call(
            "Fix this YAML so it is a valid list of slide objects. Return ONLY the fixed YAML.",
            f"Bad YAML:\n{raw}", max_tokens=3000, model=HAIKU
        )
        usage["input"]  += usage2["input"]
        usage["output"] += usage2["output"]
        slides = _parse_yaml_slides(raw2)

    if len(slides) < 3:
        print("[retry] Too few slides, regenerating")
        raw3, usage3 = _call(_GENERATE_SYSTEM, user + "\nIMPORTANT: generate at least 5 slides.", max_tokens=3000, model=model)
        usage["input"]  += usage3["input"]
        usage["output"] += usage3["output"]
        slides = _parse_yaml_slides(raw3)

    return slides, usage


def analyze_document(text: str, audience_hint="", purpose_hint="") -> tuple[dict, list, dict]:
    """Returns (analysis, slides, usage)."""
    user = f"Document:\n{text[:8000]}"
    if audience_hint and audience_hint.lower() != "auto-detect":
        user += f"\nPreferred audience: {audience_hint}"
    if purpose_hint:
        user += f"\nPreferred purpose: {purpose_hint}"

    raw, usage = _call(_DOC_SYSTEM, user, max_tokens=4000, model=SONNET)
    parsed = yaml.safe_load(raw)
    if not isinstance(parsed, dict):
        raise ValueError("Document analysis returned non-dict YAML")

    analysis = parsed.get("analysis", {})
    slides   = parsed.get("presentation", {}).get("slides", [])
    for s in slides:
        if "headline" in s and "title" not in s:
            s["title"] = s.pop("headline")
        if "subheadline" in s and "subtitle" not in s:
            s["subtitle"] = s.pop("subheadline")

    return analysis, slides, usage


def _extract_json(raw: str) -> dict | list:
    """Parse JSON robustly — handles trailing text and markdown fences."""
    raw = raw.strip()
    # Try direct parse first
    try:
        return json.loads(raw)
    except json.JSONDecodeError:
        pass
    # Extract outermost {...} or [...]
    for pattern in (r'\{[\s\S]*\}', r'\[[\s\S]*\]'):
        m = re.search(pattern, raw)
        if m:
            try:
                return json.loads(m.group(0))
            except json.JSONDecodeError:
                pass
    raise ValueError(f"No valid JSON found in response (first 200 chars): {raw[:200]}")


def judge_slides(slides: list, purpose="", audience="") -> tuple[dict, dict]:
    """Returns (result, usage)."""
    user = f"Purpose: {purpose}\nAudience: {audience}\n\nSlides:\n{json.dumps(slides, indent=2)}"
    raw, usage = _call(_JUDGE_SYSTEM, user, max_tokens=2000, model=HAIKU)
    return _extract_json(raw), usage


def refine_slides(slides: list, instruction: str, context="") -> tuple[list, list, dict]:
    """Returns (updated_slides, changelog, usage)."""
    user = f"Instruction: {instruction}\nContext: {context}\n\nCurrent slides:\n{json.dumps(slides, indent=2)}"
    raw, usage = _call(_REFINE_SYSTEM, user, max_tokens=3000, model=HAIKU)
    result = _extract_json(raw)
    return result.get("slides", slides), result.get("changelog", []), usage


def generate_script(slides: list, duration_min=15, style="professional", speaker_name="") -> tuple[dict, dict]:
    """Returns (script_json, usage)."""
    system = _SCRIPT_SYSTEM
    user   = (f"Speaker: {speaker_name or 'Presenter'}\nStyle: {style}\n"
              f"Duration: {duration_min} minutes\n\nSlides:\n{json.dumps(slides, indent=2)}")
    raw, usage = _call(system, user, max_tokens=3000, model=HAIKU)
    return json.loads(raw), usage


def remix_slides(slides: list, from_audience: str, to_audience: str) -> tuple[list, dict]:
    """Returns (slides, usage)."""
    system = _REMIX_SYSTEM.format(to_audience=to_audience)
    user   = f"Original audience: {from_audience}\n\nSlides:\n{yaml.dump(slides, allow_unicode=True)}"
    raw, usage = _call(system, user, max_tokens=3000, model=HAIKU)
    return _parse_yaml_slides(raw), usage


def compress_slides(slides: list, target_count: int) -> tuple[list, dict]:
    """Returns (slides, usage)."""
    system = _COMPRESS_SYSTEM.format(n=target_count)
    user   = f"Current slides ({len(slides)}):\n{yaml.dump(slides, allow_unicode=True)}"
    raw, usage = _call(system, user, max_tokens=3000, model=HAIKU)
    return _parse_yaml_slides(raw), usage


def translate_slides(slides: list, target_language: str) -> tuple[list, dict]:
    """Returns (slides, usage)."""
    system = _TRANSLATE_SYSTEM.format(lang=target_language)
    user   = yaml.dump(slides, allow_unicode=True)
    raw, usage = _call(system, user, max_tokens=3000, model=HAIKU)
    return _parse_yaml_slides(raw), usage


def generate_one_pager(slides: list, purpose="") -> tuple[dict, dict]:
    """Returns (single_slide_dict, usage)."""
    user = f"Purpose: {purpose}\n\nSlides:\n{json.dumps(slides, indent=2)}"
    raw, usage = _call(_ONE_PAGER_SYSTEM, user, max_tokens=1000, model=HAIKU)
    result = yaml.safe_load(raw)
    if isinstance(result, list):
        result = result[0]
    return result, usage
