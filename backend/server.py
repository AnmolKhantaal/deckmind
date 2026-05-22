from dotenv import load_dotenv
load_dotenv()

import re, time, hashlib, json
from collections import OrderedDict, defaultdict
from io import BytesIO
from typing import Optional

from fastapi import FastAPI, HTTPException, File, UploadFile, Form, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.middleware.gzip import GZipMiddleware
from fastapi.responses import Response, JSONResponse
from pydantic import BaseModel, Field, field_validator

from ai_service import (
    generate_slides, analyze_document, judge_slides,
    refine_slides, generate_script, remix_slides,
    compress_slides, translate_slides, generate_one_pager,
)
from prism import render

# ── App setup ─────────────────────────────────────────────────────────────────
app = FastAPI(title="DeckMind API", version="1.0")

app.add_middleware(GZipMiddleware, minimum_size=2000)
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"], allow_methods=["*"], allow_headers=["*"],
    expose_headers=["X-Doc-Type", "X-Purpose", "X-Audience", "X-Slide-Count",
                    "X-Analysis", "X-Duration-Ms", "X-Tokens"],
)

# ── Security headers + request logging ───────────────────────────────────────
@app.middleware("http")
async def security_and_logging(request: Request, call_next):
    t0       = time.monotonic()
    response = await call_next(request)
    ms       = int((time.monotonic() - t0) * 1000)
    # vibesec: security headers on every response
    response.headers["X-Content-Type-Options"]  = "nosniff"
    response.headers["X-Frame-Options"]          = "DENY"
    response.headers["Referrer-Policy"]          = "strict-origin-when-cross-origin"
    response.headers["Permissions-Policy"]       = "geolocation=(), microphone=(), camera=()"
    response.headers["X-Duration-Ms"]            = str(ms)
    # jeffallan: descriptive log line — no secrets, no request body
    print(f"[{response.status_code}] {request.method} {request.url.path} {ms}ms")
    return response

# ── Simple in-memory rate limiter (vibesec) ───────────────────────────────────
_rl_buckets: dict = defaultdict(lambda: {"count": 0, "reset": 0.0})
_RL_MAX  = 30    # requests per window
_RL_WIN  = 60    # seconds

def _rate_check(request: Request):
    ip  = request.client.host if request.client else "unknown"
    now = time.monotonic()
    b   = _rl_buckets[ip]
    if now > b["reset"]:
        b["count"] = 0
        b["reset"] = now + _RL_WIN
    b["count"] += 1
    if b["count"] > _RL_MAX:
        raise HTTPException(
            status_code=429,
            detail=f"Rate limit reached ({_RL_MAX} requests per minute). Wait and retry."
        )

# ── In-memory deck cache (last 10) ────────────────────────────────────────────
_cache: OrderedDict = OrderedDict()
_CACHE_MAX = 10
_last_slides: list  = []


def _cache_key(*parts) -> str:
    return hashlib.md5("|".join(str(p) for p in parts).encode()).hexdigest()


def _cache_get(key):
    if key in _cache:
        _cache.move_to_end(key)
        return _cache[key]
    return None


def _cache_set(key, value):
    _cache[key] = value
    _cache.move_to_end(key)
    while len(_cache) > _CACHE_MAX:
        _cache.popitem(last=False)


def _set_last(slides: list):
    global _last_slides
    _last_slides = slides


def _pptx(pptx_bytes: bytes, extra: dict = None, filename="deck.pptx") -> Response:
    h = {"Content-Disposition": f"attachment; filename={filename}"}
    if extra:
        h.update(extra)
    return Response(
        content=pptx_bytes,
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        headers=h,
    )

# ── Request models ────────────────────────────────────────────────────────────

_VALID_TONES      = {"professional", "conversational", "sales", "technical", "ted", "formal"}
_VALID_AUDIENCES  = {"executive", "investor", "technical", "client", "internal", "board", "all", ""}
_VALID_LANGUAGES  = {
    "spanish", "french", "german", "japanese", "chinese", "portuguese",
    "arabic", "italian", "korean", "russian", "dutch", "hindi",
}
_MAX_SLIDES = 20

# ── Request models with field validation (vibesec + jeffallan) ────────────────

class GenerateRequest(BaseModel):
    prompt:      str = Field(..., min_length=1, max_length=2000,
                             description="Presentation description")
    audience:    str = Field("", max_length=100)
    slide_count: int = Field(8, ge=1, le=_MAX_SLIDES)
    tone:        str = Field("professional", max_length=50)

    @field_validator("tone")
    @classmethod
    def validate_tone(cls, v: str) -> str:
        return v if v.lower() in _VALID_TONES else "professional"

class JudgeRequest(BaseModel):
    slides:   list = Field(..., min_length=1, max_length=_MAX_SLIDES)
    purpose:  str  = Field("", max_length=200)
    audience: str  = Field("", max_length=100)

class PatchRequest(BaseModel):
    slides: list = Field(..., min_length=1, max_length=_MAX_SLIDES)
    fixes:  list = Field(..., max_length=50)

class RefineRequest(BaseModel):
    slides:      list = Field(..., min_length=1, max_length=_MAX_SLIDES)
    instruction: str  = Field(..., min_length=1, max_length=1000)
    context:     str  = Field("", max_length=500)

class ScriptRequest(BaseModel):
    slides:           list = Field(..., min_length=1, max_length=_MAX_SLIDES)
    duration_minutes: int  = Field(15, ge=1, le=120)
    style:            str  = Field("professional", max_length=50)
    speaker_name:     str  = Field("", max_length=100)

class BrandRequest(BaseModel):
    slides:    list = Field(..., min_length=1, max_length=_MAX_SLIDES)
    brand_kit: dict

    @field_validator("brand_kit")
    @classmethod
    def validate_brand_kit(cls, v: dict) -> dict:
        # Sanitize hex colors — only allow valid #RRGGBB patterns
        for key in ("primary_hex", "accent_hex"):
            if key in v and not re.match(r'^#[0-9A-Fa-f]{6}$', str(v.get(key, ""))):
                v.pop(key, None)
        # Strip any unexpected keys
        allowed = {"primary_hex", "accent_hex", "font_name", "logo_text", "company_name"}
        return {k: str(val)[:100] for k, val in v.items() if k in allowed}

class RemixRequest(BaseModel):
    slides:        list = Field(..., min_length=1, max_length=_MAX_SLIDES)
    from_audience: str  = Field("", max_length=100)
    to_audience:   str  = Field(..., min_length=1, max_length=50)

class CompressRequest(BaseModel):
    slides:       list = Field(..., min_length=1, max_length=_MAX_SLIDES)
    target_count: int  = Field(..., ge=1, le=_MAX_SLIDES)

class TranslateRequest(BaseModel):
    slides:          list = Field(..., min_length=1, max_length=_MAX_SLIDES)
    target_language: str  = Field(..., min_length=1, max_length=50)

    @field_validator("target_language")
    @classmethod
    def validate_language(cls, v: str) -> str:
        if v.lower() not in _VALID_LANGUAGES:
            raise ValueError(
                f"Unsupported language '{v}'. Supported: {', '.join(sorted(_VALID_LANGUAGES))}"
            )
        return v

class OnePagerRequest(BaseModel):
    slides:  list = Field(..., min_length=1, max_length=_MAX_SLIDES)
    purpose: str  = Field("", max_length=200)

# ═══════════════════════════════════════════════════════════════════════════════
# ENDPOINTS
# ═══════════════════════════════════════════════════════════════════════════════

@app.get("/health")
def health():
    return {"status": "ok", "version": "1.0"}


@app.get("/last-slides")
def last_slides():
    return JSONResponse(_last_slides)


# ── POST /generate ────────────────────────────────────────────────────────────
@app.post("/generate")
def generate(req: GenerateRequest, request: Request):
    _rate_check(request)
    ck = _cache_key(req.prompt, req.audience, req.slide_count, req.tone)
    hit = _cache_get(ck)
    if hit:
        slides, pptx_bytes = hit
        _set_last(slides)
        print("[cache] HIT")
        return _pptx(pptx_bytes, {"X-Tokens": "0 (cached)"})

    try:
        slides, usage = generate_slides(req.prompt, req.audience, req.slide_count, req.tone)
    except Exception as e:
        raise HTTPException(500, f"AI generation failed: {e}")
    _set_last(slides)
    try:
        pptx_bytes = render(slides)
    except Exception as e:
        raise HTTPException(500, f"Render failed: {e}")
    _cache_set(ck, (slides, pptx_bytes))
    tokens = usage["input"] + usage["output"]
    return _pptx(pptx_bytes, {"X-Tokens": str(tokens)})


# ── POST /generate-from-doc ───────────────────────────────────────────────────
_MAX_FILE_BYTES = 10 * 1024 * 1024  # 10 MB (vibesec: file size limit)
_ALLOWED_EXT    = {".docx", ".pdf", ".txt"}

@app.post("/generate-from-doc")
async def generate_from_doc(
    request:      Request,
    file:         UploadFile = File(...),
    audience:     str        = Form("Auto-detect"),
    purpose_hint: str        = Form(""),
):
    _rate_check(request)

    # vibesec: sanitize filename — only safe characters
    raw_name    = file.filename or "upload"
    safe_name   = re.sub(r'[^a-zA-Z0-9._-]', '_', raw_name).lower()
    ext         = "." + safe_name.rsplit(".", 1)[-1] if "." in safe_name else ""
    if ext not in _ALLOWED_EXT:
        raise HTTPException(
            400,
            f"File type '{ext or 'unknown'}' is not supported. "
            f"Upload a .docx, .pdf, or .txt file."
        )

    content = await file.read()

    # vibesec: enforce size limit after reading
    if len(content) > _MAX_FILE_BYTES:
        raise HTTPException(
            413,
            f"File is {len(content)//1024//1024}MB — maximum allowed size is 10MB."
        )

    name = safe_name
    if name.endswith(".docx"):
        try:
            from docx import Document
            # vibesec: python-docx's xml parser disables external entities by default
            doc  = Document(BytesIO(content))
            text = "\n".join(p.text for p in doc.paragraphs if p.text.strip())
        except Exception as e:
            raise HTTPException(
                400,
                "Could not read the .docx file. "
                "Make sure it's a valid Word document and not password-protected."
            )
    elif name.endswith(".pdf"):
        try:
            import fitz
            doc  = fitz.open(stream=content, filetype="pdf")
            text = "\n".join(page.get_text() for page in doc)
        except Exception as e:
            raise HTTPException(
                400,
                "Could not read the PDF. "
                "Make sure it's a standard PDF and not encrypted or corrupted."
            )
    elif name.endswith(".txt"):
        try:
            text = content.decode("utf-8", errors="replace")
        except Exception:
            raise HTTPException(400, "Could not decode the text file as UTF-8.")

    # vibesec: validate content before sending to Claude
    if not text.strip():
        raise HTTPException(
            400,
            "The document contains no readable text. "
            "If it's a scanned PDF, try extracting text first."
        )
    # Truncate safely — don't log the content (may contain sensitive data)
    text = text[:8000]

    try:
        analysis, slides, usage = analyze_document(text, audience, purpose_hint)
    except Exception as e:
        raise HTTPException(500, f"AI analysis failed: {e}")
    _set_last(slides)
    try:
        pptx_bytes = render(slides)
    except Exception as e:
        raise HTTPException(500, f"Render failed: {e}")

    analysis_json = json.dumps(analysis)
    return _pptx(pptx_bytes, {
        "X-Doc-Type":    str(analysis.get("doc_type", "")),
        "X-Purpose":     str(analysis.get("recommended_purpose", "")),
        "X-Audience":    str(analysis.get("recommended_audience", "")),
        "X-Slide-Count": str(analysis.get("estimated_slides", len(slides))),
        "X-Analysis":    analysis_json[:500],
        "X-Tokens":      str(usage["input"] + usage["output"]),
    })


# ── POST /judge ───────────────────────────────────────────────────────────────
@app.post("/judge")
def judge(req: JudgeRequest, request: Request):
    _rate_check(request)
    try:
        result, usage = judge_slides(req.slides, req.purpose, req.audience)
    except Exception as e:
        # vibesec: don't expose internal error details (may include API key fragments)
        msg = str(e)
        if "api" in msg.lower() or "key" in msg.lower() or "auth" in msg.lower():
            msg = "AI service authentication failed. Check your ANTHROPIC_API_KEY."
        raise HTTPException(500, f"Evaluation failed: {msg}")
    return JSONResponse(result, headers={"X-Tokens": str(usage["input"] + usage["output"])})


# ── POST /patch ───────────────────────────────────────────────────────────────
@app.post("/patch")
def patch(req: PatchRequest):
    slides = [dict(s) for s in req.slides]
    for fix in req.fixes:
        idx     = int(fix.get("slide", 1)) - 1
        current = str(fix.get("current", ""))
        better  = str(fix.get("better", ""))
        if 0 <= idx < len(slides):
            for key, val in slides[idx].items():
                if isinstance(val, str) and current in val:
                    slides[idx][key] = val.replace(current, better, 1)
    _set_last(slides)
    try:
        pptx_bytes = render(slides)
    except Exception as e:
        raise HTTPException(500, f"Render failed: {e}")
    return _pptx(pptx_bytes, filename="deck_patched.pptx")


# ── POST /chat-refine ─────────────────────────────────────────────────────────
@app.post("/chat-refine")
def chat_refine(req: RefineRequest):
    try:
        slides, changelog, usage = refine_slides(req.slides, req.instruction, req.context)
    except Exception as e:
        raise HTTPException(500, f"Refine failed: {e}")
    _set_last(slides)
    return JSONResponse({"slides": slides, "changelog": changelog},
                        headers={"X-Tokens": str(usage["input"] + usage["output"])})


# ── POST /generate-script ─────────────────────────────────────────────────────
@app.post("/generate-script")
def gen_script(req: ScriptRequest):
    try:
        script_json, usage = generate_script(req.slides, req.duration_minutes, req.style, req.speaker_name)
    except Exception as e:
        raise HTTPException(500, f"Script generation failed: {e}")

    # Build .docx script
    try:
        from docx import Document as DocxDoc
        doc = DocxDoc()
        doc.add_heading(f"Presenter Script — {req.speaker_name or 'Presenter'}", 0)
        doc.add_paragraph(f"Duration: {req.duration_minutes} min | Style: {req.style}")
        doc.add_paragraph("")
        for sl in script_json.get("slides", []):
            doc.add_heading(f"Slide {sl.get('slide_number','')}: {sl.get('title','')}", 1)
            if sl.get("duration_seconds"):
                doc.add_paragraph(f"⏱ {sl['duration_seconds']}s", style="Caption" if "Caption" in [s.name for s in doc.styles] else "Normal")
            doc.add_paragraph(sl.get("script", ""))
            if sl.get("transition"):
                doc.add_paragraph(f"→ Transition: {sl['transition']}")
            if sl.get("audience_question"):
                doc.add_paragraph(f"❓ {sl['audience_question']}")
            doc.add_paragraph("")
        buf = BytesIO()
        doc.save(buf)
        docx_bytes = buf.getvalue()
    except Exception as e:
        raise HTTPException(500, f"Script docx build failed: {e}")

    return Response(
        content=docx_bytes,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={
            "Content-Disposition": "attachment; filename=script.docx",
            "X-Tokens": str(usage["input"] + usage["output"]),
        },
    )


# ── POST /brand-apply ─────────────────────────────────────────────────────────
@app.post("/brand-apply")
def brand_apply(req: BrandRequest):
    _set_last(req.slides)
    try:
        pptx_bytes = render(req.slides, brand=req.brand_kit)
    except Exception as e:
        raise HTTPException(500, f"Brand render failed: {e}")
    return _pptx(pptx_bytes, filename="deck_branded.pptx")


# ── POST /remix ───────────────────────────────────────────────────────────────
@app.post("/remix")
def remix(req: RemixRequest):
    try:
        slides, usage = remix_slides(req.slides, req.from_audience, req.to_audience)
    except Exception as e:
        raise HTTPException(500, f"Remix failed: {e}")
    _set_last(slides)
    try:
        pptx_bytes = render(slides)
    except Exception as e:
        raise HTTPException(500, f"Render failed: {e}")
    return _pptx(pptx_bytes,
                 {"X-Tokens": str(usage["input"] + usage["output"])},
                 filename=f"deck_{req.to_audience}.pptx")


# ── POST /compress ────────────────────────────────────────────────────────────
@app.post("/compress")
def compress(req: CompressRequest):
    try:
        slides, usage = compress_slides(req.slides, req.target_count)
    except Exception as e:
        raise HTTPException(500, f"Compress failed: {e}")
    _set_last(slides)
    try:
        pptx_bytes = render(slides)
    except Exception as e:
        raise HTTPException(500, f"Render failed: {e}")
    return _pptx(pptx_bytes,
                 {"X-Tokens": str(usage["input"] + usage["output"])},
                 filename="deck_compressed.pptx")


# ── POST /translate ───────────────────────────────────────────────────────────
@app.post("/translate")
def translate(req: TranslateRequest):
    try:
        slides, usage = translate_slides(req.slides, req.target_language)
    except Exception as e:
        raise HTTPException(500, f"Translate failed: {e}")
    _set_last(slides)
    try:
        pptx_bytes = render(slides)
    except Exception as e:
        raise HTTPException(500, f"Render failed: {e}")
    lang_slug = req.target_language.lower().replace(" ", "_")
    return _pptx(pptx_bytes,
                 {"X-Tokens": str(usage["input"] + usage["output"])},
                 filename=f"deck_{lang_slug}.pptx")


# ── POST /one-pager ───────────────────────────────────────────────────────────
@app.post("/one-pager")
def one_pager(req: OnePagerRequest):
    try:
        slide_dict, usage = generate_one_pager(req.slides, req.purpose)
    except Exception as e:
        raise HTTPException(500, f"One-pager failed: {e}")
    slides = [slide_dict]
    _set_last(slides)
    try:
        pptx_bytes = render(slides)
    except Exception as e:
        raise HTTPException(500, f"Render failed: {e}")
    return _pptx(pptx_bytes,
                 {"X-Tokens": str(usage["input"] + usage["output"])},
                 filename="deck_onepager.pptx")
