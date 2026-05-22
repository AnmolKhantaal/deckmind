from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
import io

SLIDE_W = 9144000
SLIDE_H = 5143500
PT      = 12700

_DEFAULT_COLORS = {
    "navy":       RGBColor(0x0D, 0x1B, 0x2A),
    "slate":      RGBColor(0x1E, 0x29, 0x3B),
    "blue":       RGBColor(0x00, 0xA8, 0xE8),
    "white":      RGBColor(0xFF, 0xFF, 0xFF),
    "muted":      RGBColor(0x94, 0xA3, 0xB8),
    "dark_body":  RGBColor(0xE2, 0xE8, 0xF0),
    "light_body": RGBColor(0x33, 0x41, 0x55),
    "green":      RGBColor(0x10, 0xB9, 0x81),
    "red":        RGBColor(0xEF, 0x44, 0x44),
    "gray":       RGBColor(0x64, 0x74, 0x8B),
    "card":       RGBColor(0x0F, 0x23, 0x3A),
    "very_dark":  RGBColor(0x0F, 0x17, 0x2A),
    "deco":       RGBColor(0x1E, 0x3A, 0x5F),
    "amber":      RGBColor(0xF5, 0x9E, 0x0B),
    "divider":    RGBColor(0xCB, 0xD5, 0xE1),
    "sidebar":    RGBColor(0x0D, 0x1B, 0x2A),
    "prob_bg":    RGBColor(0x3B, 0x0A, 0x0A),
    "sol_bg":     RGBColor(0x0A, 0x2A, 0x1A),
}

_current_brand: dict = {}


def _hex_to_rgb(h: str) -> RGBColor:
    h = h.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _c(name: str) -> RGBColor:
    if _current_brand:
        if name == "navy"  and _current_brand.get("primary_hex"):
            return _hex_to_rgb(_current_brand["primary_hex"])
        if name == "blue"  and _current_brand.get("accent_hex"):
            return _hex_to_rgb(_current_brand["accent_hex"])
    return _DEFAULT_COLORS.get(name, _DEFAULT_COLORS["white"])


def _font() -> str:
    return _current_brand.get("font_name", "Calibri")


def _brand_name() -> str:
    return _current_brand.get("company_name", "DeckMind")


def _p(pct, total):
    return int(pct * total)


def _bg(slide, color: RGBColor):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def _rect(slide, x, y, w, h, color: RGBColor, border=None, bw=1):
    s = slide.shapes.add_shape(1, x, y, max(w, 1), max(h, 1))
    s.fill.solid()
    s.fill.fore_color.rgb = color
    if border:
        s.line.color.rgb = border
        s.line.width = Pt(bw)
    else:
        s.line.fill.background()
    return s


def _text(slide, x, y, w, h, text, size, bold=False, color=None,
          align=PP_ALIGN.LEFT, italic=False):
    if color is None:
        color = _c("white")
    tb = slide.shapes.add_textbox(x, y, max(w, 1), max(h, 1))
    tf = tb.text_frame
    tf.word_wrap = True
    para = tf.paragraphs[0]
    para.alignment = align
    run = para.add_run()
    run.text = str(text) if text is not None else ""
    run.font.size    = Pt(max(size, 9))
    run.font.bold    = bold
    run.font.italic  = italic
    run.font.color.rgb = color
    run.font.name    = _font()
    return tb


def _mltext(slide, x, y, w, h, text, size, base_color=None, align=PP_ALIGN.LEFT):
    if base_color is None:
        base_color = _c("dark_body")
    if isinstance(text, list):
        text = "\n".join(str(t) for t in text)
    text = str(text) if text else ""
    tb = slide.shapes.add_textbox(x, y, max(w, 1), max(h, 1))
    tf = tb.text_frame
    tf.word_wrap = True
    for i, line in enumerate(text.strip().split("\n")):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = align
        para.space_after = Pt(3)
        s = line.strip()
        col = (_c("green")  if s.startswith(("+", "✓")) else
               _c("red")    if s.startswith(("-", "✗")) else
               base_color)
        run = para.add_run()
        run.text = s
        run.font.size = Pt(max(size, 9))
        run.font.color.rgb = col
        run.font.name = _font()


def _rule(slide, x, y, w=None):
    if w is None:
        w = int(80 * PT)
    _rect(slide, x, y, w, int(3 * PT), _c("blue"))


def _wm(slide):
    _text(slide, _p(0.02, SLIDE_W), _p(0.93, SLIDE_H),
          _p(0.18, SLIDE_W), _p(0.06, SLIDE_H),
          _brand_name(), 8, color=_c("gray"))


def _footer(slide, num):
    _wm(slide)
    if num is not None:
        _text(slide, _p(0.85, SLIDE_W), _p(0.93, SLIDE_H),
              _p(0.13, SLIDE_W), _p(0.06, SLIDE_H),
              str(num), 10, color=_c("gray"), align=PP_ALIGN.RIGHT)


# ── helpers for repeated patterns ────────────────────────────────────────────

def _navy_header(slide, title, h_pct=0.16):
    _rect(slide, 0, 0, SLIDE_W, _p(h_pct, SLIDE_H), _c("navy"))
    _text(slide, _p(0.04, SLIDE_W), _p(0.02, SLIDE_H),
          _p(0.92, SLIDE_W), _p(h_pct - 0.04, SLIDE_H),
          title, 26, bold=True, color=_c("white"), align=PP_ALIGN.CENTER)


def _accent_bar(slide):
    _rect(slide, 0, 0, int(6 * PT), SLIDE_H, _c("blue"))


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE RENDERERS
# ══════════════════════════════════════════════════════════════════════════════

def r_hero(slide, d, num):
    _bg(slide, _c("navy"))
    # Decorative rect bottom-right
    ds = _p(0.65, SLIDE_H)
    _rect(slide, SLIDE_W - ds // 2, SLIDE_H - ds // 2, ds, ds, _c("deco"))

    headline    = d.get("headline", d.get("title", ""))
    subheadline = d.get("subheadline", d.get("subtitle", ""))

    _text(slide, _p(0.06, SLIDE_W), _p(0.25, SLIDE_H),
          _p(0.88, SLIDE_W), _p(0.28, SLIDE_H),
          headline, 44, bold=True, color=_c("white"), align=PP_ALIGN.CENTER)
    _rule(slide, _p(0.40, SLIDE_W), _p(0.555, SLIDE_H))
    _text(slide, _p(0.10, SLIDE_W), _p(0.60, SLIDE_H),
          _p(0.80, SLIDE_W), _p(0.20, SLIDE_H),
          subheadline, 22, color=_c("muted"), align=PP_ALIGN.CENTER)
    _wm(slide)


def r_data_insight(slide, d, num):
    _bg(slide, _c("slate"))
    _accent_bar(slide)

    title   = d.get("title", "")
    metric  = d.get("metric", "")
    insight = d.get("insight", "")
    source  = d.get("source", "")

    _text(slide, _p(0.08, SLIDE_W), _p(0.07, SLIDE_H),
          _p(0.85, SLIDE_W), _p(0.13, SLIDE_H),
          title, 32, bold=True, color=_c("white"))
    _rule(slide, _p(0.08, SLIDE_W), _p(0.21, SLIDE_H))
    _text(slide, _p(0.08, SLIDE_W), _p(0.27, SLIDE_H),
          _p(0.40, SLIDE_W), _p(0.44, SLIDE_H),
          metric, 56, bold=True, color=_c("blue"), align=PP_ALIGN.CENTER)
    _mltext(slide, _p(0.52, SLIDE_W), _p(0.25, SLIDE_H),
            _p(0.44, SLIDE_W), _p(0.58, SLIDE_H),
            insight, 16, base_color=_c("dark_body"))
    _text(slide, _p(0.08, SLIDE_W), _p(0.87, SLIDE_H),
          _p(0.85, SLIDE_W), _p(0.07, SLIDE_H),
          source, 11, color=_c("gray"))
    _footer(slide, num)


def r_comparison(slide, d, num):
    _bg(slide, _c("white"))
    _navy_header(slide, d.get("title", ""), h_pct=0.17)

    ll = d.get("left_label", "")
    lb = d.get("left_body", "")
    rl = d.get("right_label", "")
    rb = d.get("right_body", "")

    _rect(slide, _p(0.04, SLIDE_W), _p(0.20, SLIDE_H),
          _p(0.43, SLIDE_W), _p(0.09, SLIDE_H), _c("green"))
    _text(slide, _p(0.04, SLIDE_W), _p(0.20, SLIDE_H),
          _p(0.43, SLIDE_W), _p(0.09, SLIDE_H),
          ll, 16, bold=True, color=_c("white"), align=PP_ALIGN.CENTER)

    _rect(slide, _p(0.53, SLIDE_W), _p(0.20, SLIDE_H),
          _p(0.43, SLIDE_W), _p(0.09, SLIDE_H), _c("red"))
    _text(slide, _p(0.53, SLIDE_W), _p(0.20, SLIDE_H),
          _p(0.43, SLIDE_W), _p(0.09, SLIDE_H),
          rl, 16, bold=True, color=_c("white"), align=PP_ALIGN.CENTER)

    _rect(slide, _p(0.495, SLIDE_W), _p(0.19, SLIDE_H),
          int(2 * PT), _p(0.73, SLIDE_H), _c("divider"))

    _mltext(slide, _p(0.05, SLIDE_W), _p(0.32, SLIDE_H),
            _p(0.41, SLIDE_W), _p(0.58, SLIDE_H),
            lb, 15, base_color=_c("light_body"))
    _mltext(slide, _p(0.54, SLIDE_W), _p(0.32, SLIDE_H),
            _p(0.41, SLIDE_W), _p(0.58, SLIDE_H),
            rb, 15, base_color=_c("light_body"))
    _footer(slide, num)


def r_three_pillars(slide, d, num):
    _bg(slide, _c("navy"))
    title   = d.get("title", "")
    pillars = (d.get("pillars", []) or [])[:3]

    _text(slide, _p(0.05, SLIDE_W), _p(0.04, SLIDE_H),
          _p(0.90, SLIDE_W), _p(0.13, SLIDE_H),
          title, 32, bold=True, color=_c("white"), align=PP_ALIGN.CENTER)
    _rule(slide, _p(0.40, SLIDE_W), _p(0.19, SLIDE_H))

    positions = [0.04, 0.37, 0.70]
    pw = _p(0.27, SLIDE_W)
    ph = _p(0.65, SLIDE_H)
    for i, p in enumerate(pillars):
        px = _p(positions[i], SLIDE_W)
        py = _p(0.25, SLIDE_H)
        _rect(slide, px, py, pw, ph, _c("slate"), border=_c("blue"), bw=1)
        _text(slide, px, py + _p(0.03, SLIDE_H), pw, _p(0.13, SLIDE_H),
              p.get("icon", "●"), 28, align=PP_ALIGN.CENTER, color=_c("blue"))
        _text(slide, px, py + _p(0.17, SLIDE_H), pw, _p(0.10, SLIDE_H),
              p.get("title", ""), 17, bold=True, color=_c("white"), align=PP_ALIGN.CENTER)
        rw = int(60 * PT)
        _rule(slide, px + (pw - rw) // 2, py + _p(0.29, SLIDE_H), rw)
        _mltext(slide, px + int(4 * PT), py + _p(0.34, SLIDE_H),
                pw - int(8 * PT), _p(0.28, SLIDE_H),
                p.get("body", ""), 12)
    _footer(slide, num)


def r_metrics_grid(slide, d, num):
    _bg(slide, _c("very_dark"))
    _accent_bar(slide)
    title   = d.get("title", "Key Metrics")
    metrics = (d.get("metrics", []) or [])[:6]

    _text(slide, _p(0.08, SLIDE_W), _p(0.05, SLIDE_H),
          _p(0.85, SLIDE_W), _p(0.13, SLIDE_H),
          title, 32, bold=True, color=_c("white"))
    _rule(slide, _p(0.08, SLIDE_W), _p(0.19, SLIDE_H))

    col_xs = [0.08, 0.38, 0.68]
    row_ys = [0.25, 0.58]
    cw = _p(0.27, SLIDE_W)
    ch = _p(0.30, SLIDE_H)
    for i, m in enumerate(metrics):
        cx = _p(col_xs[i % 3], SLIDE_W)
        cy = _p(row_ys[i // 3], SLIDE_H)
        _rect(slide, cx, cy, cw, ch, _c("card"), border=_c("blue"), bw=1)
        _text(slide, cx, cy + _p(0.02, SLIDE_H), cw, _p(0.14, SLIDE_H),
              m.get("number", ""), 34, bold=True, color=_c("blue"), align=PP_ALIGN.CENTER)
        _text(slide, cx, cy + _p(0.16, SLIDE_H), cw, _p(0.09, SLIDE_H),
              m.get("label", ""), 12, color=_c("muted"), align=PP_ALIGN.CENTER)
        delta = str(m.get("delta", "") or "")
        if delta:
            dc = _c("green") if delta.startswith("+") else _c("red")
            _text(slide, cx, cy + _p(0.23, SLIDE_H), cw, _p(0.06, SLIDE_H),
                  delta, 11, color=dc, align=PP_ALIGN.CENTER)
    _footer(slide, num)


def r_timeline(slide, d, num):
    _bg(slide, _c("white"))
    title  = d.get("title", "Timeline")
    events = (d.get("events", []) or [])[:7]

    _rect(slide, 0, 0, SLIDE_W, _p(0.17, SLIDE_H), _c("navy"))
    _text(slide, _p(0.05, SLIDE_W), _p(0.02, SLIDE_H),
          _p(0.90, SLIDE_W), _p(0.13, SLIDE_H),
          title, 28, bold=True, color=_c("white"), align=PP_ALIGN.CENTER)

    if not events:
        _footer(slide, num)
        return
    n        = len(events)
    spine_y  = _p(0.55, SLIDE_H)
    x0       = _p(0.07, SLIDE_W)
    x1       = _p(0.93, SLIDE_W)
    span     = x1 - x0
    _rect(slide, x0, spine_y, span, int(2 * PT), _c("blue"))

    for i, ev in enumerate(events):
        frac  = i / max(n - 1, 1)
        dot_x = int(x0 + frac * span)
        ds    = int(12 * PT)
        _rect(slide, dot_x - ds // 2, spine_y - ds // 2, ds, ds, _c("blue"))
        lw = _p(0.13, SLIDE_W)
        lx = dot_x - lw // 2
        _text(slide, lx, spine_y - _p(0.27, SLIDE_H), lw, _p(0.10, SLIDE_H),
              ev.get("year", ""), 12, bold=True, color=_c("blue"), align=PP_ALIGN.CENTER)
        _text(slide, lx, spine_y + _p(0.05, SLIDE_H), lw, _p(0.24, SLIDE_H),
              ev.get("label", ""), 11, color=_c("light_body"), align=PP_ALIGN.CENTER)
    _footer(slide, num)


def r_quote(slide, d, num):
    _bg(slide, _c("slate"))
    # Decorative large quote mark (simulated opacity via dark-blue)
    _text(slide, _p(-0.01, SLIDE_W), _p(-0.10, SLIDE_H),
          _p(0.30, SLIDE_W), _p(0.55, SLIDE_H),
          "“", 160, bold=True, color=RGBColor(0x00, 0x50, 0x80))

    quote_text  = d.get("quote", "")
    attribution = d.get("attribution", "")
    context     = d.get("context", "")

    _text(slide, _p(0.12, SLIDE_W), _p(0.18, SLIDE_H),
          _p(0.76, SLIDE_W), _p(0.50, SLIDE_H),
          f"“{quote_text}”", 24, italic=True,
          color=_c("dark_body"), align=PP_ALIGN.CENTER)
    _rule(slide, _p(0.40, SLIDE_W), _p(0.72, SLIDE_H))
    _text(slide, _p(0.10, SLIDE_W), _p(0.76, SLIDE_H),
          _p(0.80, SLIDE_W), _p(0.08, SLIDE_H),
          attribution, 16, bold=True, color=_c("blue"), align=PP_ALIGN.CENTER)
    if context:
        _text(slide, _p(0.10, SLIDE_W), _p(0.84, SLIDE_H),
              _p(0.80, SLIDE_W), _p(0.07, SLIDE_H),
              context, 13, color=_c("muted"), align=PP_ALIGN.CENTER)
    _footer(slide, num)


def r_section_break(slide, d, num):
    _bg(slide, _c("blue"))
    title    = d.get("title", "")
    subtitle = d.get("subtitle", "")
    _text(slide, _p(0.05, SLIDE_W), _p(0.28, SLIDE_H),
          _p(0.90, SLIDE_W), _p(0.26, SLIDE_H),
          title, 44, bold=True, color=_c("white"), align=PP_ALIGN.CENTER)
    # White rule on blue bg
    _rect(slide, _p(0.40, SLIDE_W), _p(0.56, SLIDE_H), int(80 * PT), int(3 * PT), _c("white"))
    _text(slide, _p(0.10, SLIDE_W), _p(0.63, SLIDE_H),
          _p(0.80, SLIDE_W), _p(0.15, SLIDE_H),
          subtitle, 22, color=_c("navy"), align=PP_ALIGN.CENTER)
    _text(slide, _p(0.02, SLIDE_W), _p(0.93, SLIDE_H),
          _p(0.18, SLIDE_W), _p(0.06, SLIDE_H),
          _brand_name(), 8, color=_c("navy"))


def r_thank_you(slide, d, num):
    _bg(slide, _c("navy"))
    _rect(slide, SLIDE_W - _p(0.65, SLIDE_H), SLIDE_H - _p(0.65, SLIDE_H) // 2,
          _p(0.65, SLIDE_H), _p(0.65, SLIDE_H), _c("deco"))
    title   = d.get("title", "Thank You")
    contact = d.get("contact", "")
    _text(slide, _p(0.05, SLIDE_W), _p(0.25, SLIDE_H),
          _p(0.90, SLIDE_W), _p(0.28, SLIDE_H),
          title, 44, bold=True, color=_c("white"), align=PP_ALIGN.CENTER)
    _rule(slide, _p(0.40, SLIDE_W), _p(0.56, SLIDE_H))
    _text(slide, _p(0.10, SLIDE_W), _p(0.63, SLIDE_H),
          _p(0.80, SLIDE_W), _p(0.18, SLIDE_H),
          contact, 20, color=_c("muted"), align=PP_ALIGN.CENTER)
    _wm(slide)


def r_agenda(slide, d, num):
    _bg(slide, _c("white"))
    _rect(slide, 0, 0, int(40 * PT), SLIDE_H, _c("navy"))
    title = d.get("title", "Agenda")
    items = (d.get("items", []) or [])[:6]

    _text(slide, int(48 * PT), _p(0.05, SLIDE_H),
          _p(0.88, SLIDE_W), _p(0.13, SLIDE_H),
          title, 32, bold=True, color=_c("navy"))
    _rule(slide, int(48 * PT), _p(0.20, SLIDE_H))

    n     = len(items)
    row_h = 0.64 / max(n, 1)
    for i, item in enumerate(items):
        iy = _p(0.25 + i * row_h, SLIDE_H)
        ih = _p(row_h * 0.85, SLIDE_H)
        _text(slide, int(50 * PT), iy, int(50 * PT), ih,
              str(i + 1).zfill(2), 36, bold=True, color=_c("blue"), align=PP_ALIGN.CENTER)
        _text(slide, int(108 * PT), iy + int(4 * PT), _p(0.80, SLIDE_W), ih,
              str(item), 18, color=_c("light_body"))
    _footer(slide, num)


def r_team(slide, d, num):
    _bg(slide, _c("navy"))
    title   = d.get("title", "Our Team")
    members = (d.get("members", []) or [])[:4]

    _text(slide, _p(0.05, SLIDE_W), _p(0.04, SLIDE_H),
          _p(0.90, SLIDE_W), _p(0.13, SLIDE_H),
          title, 32, bold=True, color=_c("white"), align=PP_ALIGN.CENTER)
    _rule(slide, _p(0.40, SLIDE_W), _p(0.19, SLIDE_H))

    n     = len(members)
    col_w = 0.78 / max(n, 1)
    for i, m in enumerate(members):
        mx  = _p(0.11 + i * col_w, SLIDE_W)
        mw  = _p(col_w * 0.88, SLIDE_W)
        avs = _p(0.11, SLIDE_H)
        avy = _p(0.26, SLIDE_H)
        _rect(slide, mx + (mw - avs) // 2, avy, avs, avs, _c("blue"))
        _text(slide, mx, _p(0.41, SLIDE_H), mw, _p(0.09, SLIDE_H),
              m.get("name", ""), 15, bold=True, color=_c("white"), align=PP_ALIGN.CENTER)
        _text(slide, mx, _p(0.51, SLIDE_H), mw, _p(0.07, SLIDE_H),
              m.get("role", ""), 12, color=_c("blue"), align=PP_ALIGN.CENTER)
        _text(slide, mx, _p(0.59, SLIDE_H), mw, _p(0.28, SLIDE_H),
              m.get("bio", ""), 11, color=_c("muted"), align=PP_ALIGN.CENTER)
    _footer(slide, num)


def r_process_flow(slide, d, num):
    _bg(slide, _c("slate"))
    _accent_bar(slide)
    title = d.get("title", "Our Process")
    steps = (d.get("steps", []) or [])[:5]

    _text(slide, _p(0.08, SLIDE_W), _p(0.05, SLIDE_H),
          _p(0.85, SLIDE_W), _p(0.13, SLIDE_H),
          title, 28, bold=True, color=_c("white"))
    _rule(slide, _p(0.08, SLIDE_W), _p(0.19, SLIDE_H))

    n     = len(steps)
    sw    = 0.80 / max(n, 1)
    for i, step in enumerate(steps):
        sx = _p(0.10 + i * sw, SLIDE_W)
        sy = _p(0.27, SLIDE_H)
        sw_ = _p(sw * 0.85, SLIDE_W)
        sh  = _p(0.57, SLIDE_H)
        _rect(slide, sx, sy, sw_, sh, _c("card"), border=_c("blue"), bw=1)
        _text(slide, sx, sy + _p(0.03, SLIDE_H), sw_, _p(0.14, SLIDE_H),
              step.get("number", str(i + 1).zfill(2)),
              26, bold=True, color=_c("blue"), align=PP_ALIGN.CENTER)
        _text(slide, sx, sy + _p(0.18, SLIDE_H), sw_, _p(0.10, SLIDE_H),
              step.get("title", ""), 13, bold=True, color=_c("white"), align=PP_ALIGN.CENTER)
        _mltext(slide, sx + int(3 * PT), sy + _p(0.30, SLIDE_H),
                sw_ - int(6 * PT), _p(0.25, SLIDE_H),
                step.get("body", ""), 11)
        if i < n - 1:
            ax = sx + sw_ + int(2 * PT)
            ay = sy + sh // 2 - int(8 * PT)
            _text(slide, ax, ay, _p(sw * 0.15, SLIDE_W), int(16 * PT),
                  "→", 18, color=_c("blue"), align=PP_ALIGN.CENTER)
    _footer(slide, num)


def r_problem_solution(slide, d, num):
    _bg(slide, _c("white"))
    _navy_header(slide, d.get("title", "Problem & Solution"))

    problem  = d.get("problem", "")
    solution = d.get("solution", "")
    result   = d.get("result", "")

    _rect(slide, 0, _p(0.18, SLIDE_H), _p(0.45, SLIDE_W), _p(0.73, SLIDE_H), _c("prob_bg"))
    _text(slide, _p(0.03, SLIDE_W), _p(0.20, SLIDE_H),
          _p(0.41, SLIDE_W), _p(0.08, SLIDE_H),
          "❌  The Problem", 15, bold=True, color=_c("red"))
    _mltext(slide, _p(0.04, SLIDE_W), _p(0.30, SLIDE_H),
            _p(0.39, SLIDE_W), _p(0.56, SLIDE_H),
            problem, 15, base_color=_c("dark_body"))

    _text(slide, _p(0.44, SLIDE_W), _p(0.48, SLIDE_H),
          _p(0.12, SLIDE_W), _p(0.10, SLIDE_H),
          "→", 30, bold=True, color=_c("blue"), align=PP_ALIGN.CENTER)

    _rect(slide, _p(0.55, SLIDE_W), _p(0.18, SLIDE_H), _p(0.45, SLIDE_W), _p(0.73, SLIDE_H), _c("sol_bg"))
    _text(slide, _p(0.57, SLIDE_W), _p(0.20, SLIDE_H),
          _p(0.40, SLIDE_W), _p(0.08, SLIDE_H),
          "✓  Our Solution", 15, bold=True, color=_c("green"))
    _mltext(slide, _p(0.58, SLIDE_W), _p(0.30, SLIDE_H),
            _p(0.38, SLIDE_W), _p(0.56, SLIDE_H),
            solution, 15, base_color=_c("dark_body"))

    if result:
        _rect(slide, 0, _p(0.91, SLIDE_H), SLIDE_W, _p(0.09, SLIDE_H), _c("navy"))
        _text(slide, _p(0.05, SLIDE_W), _p(0.91, SLIDE_H),
              _p(0.90, SLIDE_W), _p(0.09, SLIDE_H),
              f"Result: {result}", 14, bold=True, color=_c("blue"), align=PP_ALIGN.CENTER)
    else:
        _footer(slide, num)


def r_full_visual(slide, d, num):
    try:
        bg_col = _hex_to_rgb(d.get("bg_color", "#0D1B2A"))
    except Exception:
        bg_col = _c("navy")
    _bg(slide, bg_col)
    title    = d.get("title", "")
    subtitle = d.get("subtitle", "")
    _text(slide, _p(0.08, SLIDE_W), _p(0.28, SLIDE_H),
          _p(0.84, SLIDE_W), _p(0.30, SLIDE_H),
          title, 48, bold=True, color=_c("white"), align=PP_ALIGN.CENTER)
    if subtitle:
        _text(slide, _p(0.10, SLIDE_W), _p(0.64, SLIDE_H),
              _p(0.80, SLIDE_W), _p(0.18, SLIDE_H),
              subtitle, 22, color=_c("muted"), align=PP_ALIGN.CENTER)
    _wm(slide)


def r_exec_summary(slide, d, num):
    _bg(slide, _c("navy"))
    _accent_bar(slide)
    title        = d.get("title", "Executive Summary")
    points       = d.get("points", []) or []
    metric       = d.get("metric", "")
    metric_label = d.get("metric_label", "")

    _text(slide, _p(0.08, SLIDE_W), _p(0.05, SLIDE_H),
          _p(0.85, SLIDE_W), _p(0.13, SLIDE_H),
          title, 30, bold=True, color=_c("white"))
    _rule(slide, _p(0.08, SLIDE_W), _p(0.19, SLIDE_H))

    if metric:
        _rect(slide, _p(0.68, SLIDE_W), _p(0.22, SLIDE_H),
              _p(0.28, SLIDE_W), _p(0.62, SLIDE_H), _c("card"))
        _text(slide, _p(0.68, SLIDE_W), _p(0.30, SLIDE_H),
              _p(0.28, SLIDE_W), _p(0.30, SLIDE_H),
              metric, 44, bold=True, color=_c("blue"), align=PP_ALIGN.CENTER)
        _text(slide, _p(0.68, SLIDE_W), _p(0.62, SLIDE_H),
              _p(0.28, SLIDE_W), _p(0.12, SLIDE_H),
              metric_label, 13, color=_c("muted"), align=PP_ALIGN.CENTER)

    for i, pt in enumerate(points[:5]):
        py = _p(0.24 + i * 0.12, SLIDE_H)
        _rect(slide, _p(0.08, SLIDE_W), py + int(5 * PT), int(8 * PT), int(8 * PT), _c("blue"))
        _text(slide, _p(0.13, SLIDE_W), py, _p(0.52, SLIDE_W), _p(0.11, SLIDE_H),
              str(pt), 15, color=_c("dark_body"))
    _footer(slide, num)


def r_call_to_action(slide, d, num):
    _bg(slide, _c("navy"))
    _rect(slide, SLIDE_W - _p(0.55, SLIDE_H), SLIDE_H - _p(0.55, SLIDE_H) // 2,
          _p(0.55, SLIDE_H), _p(0.55, SLIDE_H), _c("deco"))
    title         = d.get("title", "Ready to Get Started?")
    subtitle      = d.get("subtitle", "")
    cta_primary   = d.get("cta_primary", "Get Started")
    cta_secondary = d.get("cta_secondary", "Learn More")
    contact       = d.get("contact", "")

    _text(slide, _p(0.05, SLIDE_W), _p(0.18, SLIDE_H),
          _p(0.90, SLIDE_W), _p(0.26, SLIDE_H),
          title, 40, bold=True, color=_c("white"), align=PP_ALIGN.CENTER)
    _rule(slide, _p(0.40, SLIDE_W), _p(0.46, SLIDE_H))
    if subtitle:
        _text(slide, _p(0.10, SLIDE_W), _p(0.50, SLIDE_H),
              _p(0.80, SLIDE_W), _p(0.12, SLIDE_H),
              subtitle, 18, color=_c("muted"), align=PP_ALIGN.CENTER)

    bw = _p(0.22, SLIDE_W)
    bh = _p(0.10, SLIDE_H)
    by = _p(0.65, SLIDE_H)
    _rect(slide, _p(0.27, SLIDE_W), by, bw, bh, _c("blue"))
    _text(slide, _p(0.27, SLIDE_W), by, bw, bh,
          cta_primary, 14, bold=True, color=_c("white"), align=PP_ALIGN.CENTER)
    _rect(slide, _p(0.53, SLIDE_W), by, bw, bh, _c("slate"))
    _text(slide, _p(0.53, SLIDE_W), by, bw, bh,
          cta_secondary, 14, color=_c("white"), align=PP_ALIGN.CENTER)
    if contact:
        _text(slide, _p(0.05, SLIDE_W), _p(0.80, SLIDE_H),
              _p(0.90, SLIDE_W), _p(0.07, SLIDE_H),
              contact, 13, color=_c("muted"), align=PP_ALIGN.CENTER)
    _wm(slide)


def r_competitive_matrix(slide, d, num):
    _bg(slide, _c("white"))
    _navy_header(slide, d.get("title", "Competitive Analysis"))

    features    = d.get("features", []) or []
    competitors = d.get("competitors", []) or []
    if not features or not competitors:
        _footer(slide, num)
        return

    n_feat = len(features[:8])
    n_comp = len(competitors[:5])
    feat_w  = _p(0.22, SLIDE_W)
    comp_w  = _p(0.78 / max(n_comp, 1), SLIDE_W)
    t_start = _p(0.18, SLIDE_H)
    row_h   = _p(0.74 / (n_feat + 1), SLIDE_H)

    # Competitor header row
    for j, comp in enumerate(competitors[:5]):
        cx    = feat_w + j * comp_w
        is_us = comp.get("your_product", False)
        bg    = _c("blue") if is_us else _c("card")
        _rect(slide, cx, t_start, comp_w, row_h, bg)
        _text(slide, cx, t_start, comp_w, row_h,
              comp.get("name", ""), 12, bold=True,
              color=_c("white"), align=PP_ALIGN.CENTER)

    # Feature rows
    for i, feat in enumerate(features[:8]):
        ry     = t_start + (i + 1) * row_h
        row_bg = RGBColor(0xF1, 0xF5, 0xF9) if i % 2 == 0 else _c("white")
        _rect(slide, 0, ry, feat_w, row_h, row_bg)
        _text(slide, int(6 * PT), ry, feat_w - int(6 * PT), row_h,
              str(feat), 11, color=_c("light_body"))
        for j, comp in enumerate(competitors[:5]):
            cx     = feat_w + j * comp_w
            scores = comp.get("scores", [])
            val    = scores[i] if i < len(scores) else None
            _rect(slide, cx, ry, comp_w, row_h, row_bg)
            sym  = ("✓" if val is True else "✗" if val is False else "—")
            scol = (_c("green") if val is True else
                    _c("red")   if val is False else _c("gray"))
            _text(slide, cx, ry, comp_w, row_h,
                  sym, 14, bold=(val is not None), color=scol, align=PP_ALIGN.CENTER)
    _footer(slide, num)


def r_case_study(slide, d, num):
    _bg(slide, _c("slate"))
    _accent_bar(slide)
    client       = d.get("client", "")
    industry     = d.get("industry", "")
    challenge    = d.get("challenge", "")
    solution     = d.get("solution", "")
    result       = d.get("result", "")
    metric       = d.get("metric", "")
    metric_label = d.get("metric_label", "")
    title        = d.get("title", f"{client} Case Study" if client else "Case Study")

    _text(slide, _p(0.08, SLIDE_W), _p(0.05, SLIDE_H),
          _p(0.60, SLIDE_W), _p(0.12, SLIDE_H),
          title, 26, bold=True, color=_c("white"))
    if industry:
        _rect(slide, _p(0.08, SLIDE_W), _p(0.18, SLIDE_H),
              _p(0.14, SLIDE_W), _p(0.07, SLIDE_H), _c("blue"))
        _text(slide, _p(0.08, SLIDE_W), _p(0.18, SLIDE_H),
              _p(0.14, SLIDE_W), _p(0.07, SLIDE_H),
              industry, 11, bold=True, color=_c("white"), align=PP_ALIGN.CENTER)
    if metric:
        _rect(slide, _p(0.73, SLIDE_W), _p(0.05, SLIDE_H),
              _p(0.23, SLIDE_W), _p(0.22, SLIDE_H), _c("card"))
        _text(slide, _p(0.73, SLIDE_W), _p(0.07, SLIDE_H),
              _p(0.23, SLIDE_W), _p(0.12, SLIDE_H),
              metric, 34, bold=True, color=_c("blue"), align=PP_ALIGN.CENTER)
        _text(slide, _p(0.73, SLIDE_W), _p(0.19, SLIDE_H),
              _p(0.23, SLIDE_W), _p(0.07, SLIDE_H),
              metric_label, 10, color=_c("muted"), align=PP_ALIGN.CENTER)

    cols = [("⚠️ Challenge", challenge, _c("prob_bg")),
            ("💡 Solution",  solution,  _c("card")),
            ("🏆 Result",    result,    _c("sol_bg"))]
    cw = _p(0.27, SLIDE_W)
    for i, (lbl, txt, bg) in enumerate(cols):
        cx = _p(0.08 + i * 0.30, SLIDE_W)
        cy = _p(0.30, SLIDE_H)
        ch = _p(0.58, SLIDE_H)
        _rect(slide, cx, cy, cw, ch, bg)
        _text(slide, cx + int(4 * PT), cy + int(5 * PT), cw - int(8 * PT), _p(0.09, SLIDE_H),
              lbl, 12, bold=True, color=_c("blue"))
        _mltext(slide, cx + int(4 * PT), cy + _p(0.13, SLIDE_H),
                cw - int(8 * PT), _p(0.43, SLIDE_H), txt, 13)
    _footer(slide, num)


def r_roadmap(slide, d, num):
    _bg(slide, _c("very_dark"))
    _accent_bar(slide)
    title    = d.get("title", "Product Roadmap")
    quarters = d.get("quarters", {}) or {}

    _text(slide, _p(0.08, SLIDE_W), _p(0.05, SLIDE_H),
          _p(0.85, SLIDE_W), _p(0.13, SLIDE_H),
          title, 28, bold=True, color=_c("white"))
    _rule(slide, _p(0.08, SLIDE_W), _p(0.19, SLIDE_H))

    STATUS = {"done": _c("green"), "in-progress": _c("blue"),
              "in_progress": _c("blue"), "planned": _c("gray")}
    cw   = _p(0.20, SLIDE_W)
    cgap = _p(0.02, SLIDE_W)
    x0   = _p(0.08, SLIDE_W)
    for qi, qname in enumerate(["Q1", "Q2", "Q3", "Q4"]):
        cx = x0 + qi * (cw + cgap)
        _rect(slide, cx, _p(0.22, SLIDE_H), cw, _p(0.07, SLIDE_H), _c("blue"))
        _text(slide, cx, _p(0.22, SLIDE_H), cw, _p(0.07, SLIDE_H),
              qname, 15, bold=True, color=_c("white"), align=PP_ALIGN.CENTER)
        items = quarters.get(qname, []) or []
        for ii, item in enumerate(items[:4]):
            iy   = _p(0.31 + ii * 0.14, SLIDE_H)
            status = item.get("status", "planned") if isinstance(item, dict) else "planned"
            itext  = item.get("item", str(item)) if isinstance(item, dict) else str(item)
            sc     = STATUS.get(status, _c("gray"))
            _rect(slide, cx, iy, cw, _p(0.11, SLIDE_H), _c("card"), border=sc, bw=1)
            _text(slide, cx + int(4 * PT), iy + int(4 * PT), cw - int(8 * PT), _p(0.09, SLIDE_H),
                  itext, 11, color=_c("dark_body"))
    _footer(slide, num)


def r_appendix(slide, d, num):
    _bg(slide, _c("white"))
    _navy_header(slide, d.get("title", "Appendix"))
    items = (d.get("items", []) or [])[:10]
    for i, item in enumerate(items):
        iy = _p(0.21 + i * 0.07, SLIDE_H)
        _text(slide, _p(0.04, SLIDE_W), iy, _p(0.08, SLIDE_W), _p(0.065, SLIDE_H),
              f"A{i + 1}", 13, bold=True, color=_c("blue"))
        _text(slide, _p(0.13, SLIDE_W), iy, _p(0.83, SLIDE_W), _p(0.065, SLIDE_H),
              str(item), 13, color=_c("light_body"))
    _footer(slide, num)


# ── Dispatch ─────────────────────────────────────────────────────────────────

RENDERERS = {
    "hero":               r_hero,
    "data-insight":       r_data_insight,
    "comparison":         r_comparison,
    "three-pillars":      r_three_pillars,
    "metrics-grid":       r_metrics_grid,
    "timeline":           r_timeline,
    "quote":              r_quote,
    "section-break":      r_section_break,
    "thank-you":          r_thank_you,
    "agenda":             r_agenda,
    "team":               r_team,
    "process-flow":       r_process_flow,
    "problem-solution":   r_problem_solution,
    "full-visual":        r_full_visual,
    "exec-summary":       r_exec_summary,
    "call-to-action":     r_call_to_action,
    "competitive-matrix": r_competitive_matrix,
    "case-study":         r_case_study,
    "roadmap":            r_roadmap,
    "appendix":           r_appendix,
}

_NO_NUM = {"hero", "thank-you", "section-break", "full-visual", "call-to-action"}


def render(slides_list: list, brand: dict = None) -> bytes:
    global _current_brand
    _current_brand = brand or {}
    if len(slides_list) > 20:
        print(f"[prism] WARNING: {len(slides_list)} slides — truncating to 20")
        slides_list = slides_list[:20]

    prs = Presentation()
    prs.slide_width  = SLIDE_W
    prs.slide_height = SLIDE_H
    blank = prs.slide_layouts[6]
    n = 1
    for sd in slides_list:
        stype    = str(sd.get("type", "hero")).strip()
        renderer = RENDERERS.get(stype, r_hero)
        slide    = prs.slides.add_slide(blank)
        num      = None if stype in _NO_NUM else n
        try:
            renderer(slide, sd, num)
        except Exception as e:
            print(f"[prism] ERROR on slide type '{stype}': {e}")
            r_hero(slide, {"headline": f"[Error: {stype}]", "subheadline": str(e)}, None)
        if stype not in _NO_NUM:
            n += 1

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()
