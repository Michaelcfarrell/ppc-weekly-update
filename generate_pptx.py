from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
import io

# --- Color palette: Midnight Executive ---
NAVY      = RGBColor(0x1E, 0x27, 0x61)
MID_BLUE  = RGBColor(0x3D, 0x52, 0xA0)
LIGHT_BLUE = RGBColor(0xCA, 0xDC, 0xFC)
WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
NEAR_WHITE = RGBColor(0xF4, 0xF6, 0xFD)
DARK      = RGBColor(0x1A, 0x1A, 0x2E)
GRAY      = RGBColor(0x6C, 0x6C, 0x8A)
GREEN     = RGBColor(0x27, 0xAE, 0x60)
RED       = RGBColor(0xE7, 0x4C, 0x3C)
ROW_ALT   = RGBColor(0xE8, 0xED, 0xFA)

# Soft green/red for delta text on dark backgrounds
DELTA_GREEN = RGBColor(0x66, 0xEE, 0x99)
DELTA_RED   = RGBColor(0xFF, 0x80, 0x80)


def _rect(slide, left, top, width, height, color, send_back=False):
    shape = slide.shapes.add_shape(
        1,  # MSO rectangle
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    if send_back:
        sp = shape._element
        slide.shapes._spTree.remove(sp)
        slide.shapes._spTree.insert(2, sp)
    return shape


def _text(slide, text, left, top, width, height,
          size=12, bold=False, italic=False,
          color=WHITE, align=PP_ALIGN.LEFT, wrap=True):
    txBox = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = str(text)
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return txBox


def _divider(slide, left, top, width, color=LIGHT_BLUE, thickness=0.03):
    _rect(slide, left, top, width, thickness, color)


def _footer(slide, dark=True):
    bg = MID_BLUE if dark else NAVY
    _rect(slide, 0, 5.3, 10, 0.325, bg)
    _text(slide, "STONECUTTER", 8.3, 5.35, 1.5, 0.25,
          size=9, bold=True, color=LIGHT_BLUE, align=PP_ALIGN.RIGHT)


def _header_bar(slide, title, period="", dark_bg=True):
    bg = MID_BLUE if dark_bg else NAVY
    _rect(slide, 0, 0, 10, 0.9, bg)
    _text(slide, title, 0.3, 0.1, 7.5, 0.7, size=24, bold=True, color=WHITE)
    if period:
        _text(slide, period.upper(), 7.3, 0.28, 2.4, 0.35,
              size=10, bold=True, color=LIGHT_BLUE, align=PP_ALIGN.RIGHT)


def _stat_block(slide, label, value, delta, left, top,
                width=2.8, height=1.45, delta_good=None):
    _rect(slide, left, top, width, height, MID_BLUE)

    _text(slide, label.upper(), left + 0.15, top + 0.1, width - 0.3, 0.28,
          size=8, bold=True, color=LIGHT_BLUE, align=PP_ALIGN.CENTER)

    _text(slide, value, left + 0.1, top + 0.33, width - 0.2, 0.6,
          size=26, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    if delta_good is None:
        d_color = LIGHT_BLUE
    elif delta_good:
        d_color = DELTA_GREEN
    else:
        d_color = DELTA_RED

    _text(slide, delta, left + 0.1, top + 0.98, width - 0.2, 0.38,
          size=10, color=d_color, align=PP_ALIGN.CENTER)


# ---------------------------------------------------------------------------
# Slide 1 — Overview
# ---------------------------------------------------------------------------
def slide_overview(prs, data):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _rect(slide, 0, 0, 10, 5.625, NAVY, send_back=True)

    client = data.get("client_name", "Client")
    period = data.get("current_period", "")
    prior  = data.get("prior_period", "prior month")

    _header_bar(slide, f"{client} — {period} Performance Update", dark_bg=True)
    _text(slide, data.get("report_date", ""), 0.3, 0.78, 4, 0.22,
          size=10, color=LIGHT_BLUE)

    _divider(slide, 0.3, 1.12, 9.4)
    _text(slide, "KEY METRICS MTD", 0.3, 1.2, 4, 0.28,
          size=9, bold=True, color=LIGHT_BLUE)

    sales  = data.get("sales", {})
    tacos  = data.get("tacos", {})
    roas_d = data.get("roas", {})

    # Sales stat
    s_val = sales.get("mtd", 0)
    s_pct = sales.get("vs_prior_pct", 0)
    s_str = f"${s_val / 1000:.0f}k" if s_val >= 1000 else f"${s_val:,.0f}"
    s_delta = f"{'+' if s_pct >= 0 else ''}{s_pct:.1f}% vs {prior}"
    _stat_block(slide, "Gross Sales MTD", s_str, s_delta,
                0.45, 1.55, delta_good=(s_pct >= 0))

    # TACoS stat (lower = better)
    t_mtd  = tacos.get("mtd_pct", 0)
    t_pri  = tacos.get("prior_pct", 0)
    t_diff = t_mtd - t_pri
    t_delta = f"{'+' if t_diff >= 0 else ''}{t_diff:.1f} pts vs {prior}"
    _stat_block(slide, "TACoS MTD", f"{t_mtd:.1f}%", t_delta,
                3.6, 1.55, delta_good=(t_diff <= 0))

    # ROAS stat
    r_mtd = roas_d.get("mtd", 0)
    r_pri = roas_d.get("prior", 0)
    r_delta = f"{r_pri:.2f} in {prior}"
    _stat_block(slide, "Overall ROAS", f"{r_mtd:.2f}", r_delta,
                6.75, 1.55, delta_good=(r_mtd >= r_pri))

    # Spend summary line
    daily      = tacos.get("daily_spend", 0)
    daily_pri  = tacos.get("prior_daily_spend", 0)
    pacing     = tacos.get("spend_pacing", 0)
    pri_spend  = tacos.get("prior_month_spend", 0)

    if daily:
        diff = daily - daily_pri
        line = (f"Daily spend avg: ${daily:,.0f}/day"
                f"  ({'↑' if diff >= 0 else '↓'} ${abs(diff):,.0f} vs {prior})")
        _text(slide, line, 0.4, 3.2, 9.2, 0.3, size=11, color=WHITE)

    if pacing and pri_spend:
        mm_pct = (pacing - pri_spend) / pri_spend * 100 if pri_spend else 0
        line2 = (f"Monthly spend pacing: ~${pacing / 1000:.0f}k  "
                 f"({'+' if mm_pct >= 0 else ''}{mm_pct:.0f}% M/M)")
        _text(slide, line2, 0.4, 3.55, 9.2, 0.3, size=11, color=LIGHT_BLUE)

    _footer(slide, dark=True)


# ---------------------------------------------------------------------------
# Slide 2 — Ad Performance
# ---------------------------------------------------------------------------
def slide_ad_performance(prs, data):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _rect(slide, 0, 0, 10, 5.625, NEAR_WHITE, send_back=True)

    period = data.get("current_period", "")
    prior  = data.get("prior_period", "prior month")
    _header_bar(slide, "Ad Performance", period, dark_bg=False)

    tacos  = data.get("tacos", {})
    roas_d = data.get("roas", {})

    # ── Left column: TACoS & Spend ──────────────────────────────────────────
    _text(slide, "TACOS & SPEND", 0.4, 1.05, 4.2, 0.28,
          size=9, bold=True, color=NAVY)
    _divider(slide, 0.4, 1.33, 4.2, color=NAVY)

    spend_rows = [
        (
            "TACoS MTD",
            f"{tacos.get('mtd_pct', 0):.1f}%",
            f"vs {tacos.get('prior_pct', 0):.1f}% in {prior}",
            tacos.get("mtd_pct", 0) <= tacos.get("prior_pct", 0),
        ),
        (
            "Daily Spend Avg",
            f"${tacos.get('daily_spend', 0):,.0f}/day",
            (lambda d=tacos.get('daily_spend', 0),
                    p=tacos.get('prior_daily_spend', 0):
             f"${abs(d - p):,.0f} {'higher' if d >= p else 'lower'} than {prior}")(),
            tacos.get("daily_spend", 0) >= tacos.get("prior_daily_spend", 0),
        ),
        (
            "Monthly Spend Pacing",
            f"~${tacos.get('spend_pacing', 0) / 1000:.0f}k",
            (lambda s=tacos.get('spend_mm_change_pct', 0):
             f"{'+' if s >= 0 else ''}{s:.0f}% M/M")(),
            None,
        ),
    ]

    for i, (label, val, sub, is_good) in enumerate(spend_rows):
        y = 1.45 + i * 0.9
        _text(slide, label, 0.4, y, 4.2, 0.28, size=9, color=GRAY)
        _text(slide, val, 0.4, y + 0.27, 4.2, 0.42, size=18, bold=True, color=DARK)
        if sub:
            sc = GREEN if is_good else RED if is_good is False else GRAY
            _text(slide, sub, 0.4, y + 0.63, 4.2, 0.24, size=9, color=sc)

    # ── Vertical separator ──────────────────────────────────────────────────
    _rect(slide, 4.9, 1.05, 0.03, 3.5, RGBColor(0xCC, 0xCC, 0xDD))

    # ── Right column: ROAS ──────────────────────────────────────────────────
    _text(slide, "ROAS", 5.2, 1.05, 4.4, 0.28, size=9, bold=True, color=NAVY)
    _divider(slide, 5.2, 1.33, 4.4, color=NAVY)

    roas_rows = [
        (
            "Overall ROAS",
            f"{roas_d.get('mtd', 0):.2f}",
            f"vs {roas_d.get('prior', 0):.2f} in {prior}",
            roas_d.get("mtd", 0) >= roas_d.get("prior", 0),
        ),
        (
            "Branded ROAS",
            f"{roas_d.get('branded_mtd', 0):.2f}",
            f"vs {roas_d.get('branded_prior', 0):.2f} in {prior}",
            roas_d.get("branded_mtd", 0) >= roas_d.get("branded_prior", 0),
        ),
        (
            "Branded Investment",
            f"{roas_d.get('branded_pct_of_spend', 0):.1f}% of spend",
            f"~${roas_d.get('branded_spend', 0) / 1000:.1f}k MTD",
            None,
        ),
    ]

    for i, (label, val, sub, is_good) in enumerate(roas_rows):
        y = 1.45 + i * 0.9
        _text(slide, label, 5.2, y, 4.4, 0.28, size=9, color=GRAY)
        _text(slide, val, 5.2, y + 0.27, 4.4, 0.42, size=18, bold=True, color=DARK)
        if sub:
            sc = GREEN if is_good else RED if is_good is False else GRAY
            _text(slide, sub, 5.2, y + 0.63, 4.4, 0.24, size=9, color=sc)

    # ROAS floor note
    floor = roas_d.get("floor_target", 0)
    if floor:
        _text(slide, f"ROAS floor target: {floor:.2f}", 0.4, 4.75, 9.2, 0.28,
              size=10, italic=True, color=GRAY)

    _footer(slide, dark=True)


# ---------------------------------------------------------------------------
# Slide 3 — Product Performance
# ---------------------------------------------------------------------------
def slide_products(prs, data):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _rect(slide, 0, 0, 10, 5.625, NEAR_WHITE, send_back=True)

    period = data.get("current_period", "")
    _header_bar(slide, "Product Performance", f"{period} MTD", dark_bg=False)

    products = [p for p in data.get("products", []) if p.get("name")]

    if not products:
        _text(slide, "No product data entered.", 0.5, 2.8, 9, 0.5,
              size=14, color=GRAY, align=PP_ALIGN.CENTER)
        _footer(slide, dark=True)
        return

    # Column config
    cols   = ["Product", "ROAS MTD", "M/M", "Key Drivers / Notes"]
    starts = [0.3,       2.55,       3.75,  4.95]
    widths = [2.2,       1.15,       1.15,  4.75]

    # Header row
    for label, x, w in zip(cols, starts, widths):
        _text(slide, label.upper(), x, 1.05, w, 0.26, size=8, bold=True, color=NAVY)
    _divider(slide, 0.3, 1.32, 9.4, color=NAVY)

    max_rows  = 8
    row_h     = (5.28 - 1.38) / max_rows

    for i, prod in enumerate(products[:max_rows]):
        y = 1.38 + i * row_h

        if i % 2 == 0:
            _rect(slide, 0.3, y, 9.4, row_h, ROW_ALT)

        name    = prod.get("name", "")
        roas    = prod.get("roas_mtd", "")
        mm      = prod.get("mm_change", "")
        drivers = prod.get("drivers", "")

        # Color-code M/M change
        try:
            mm_val   = float(str(mm).replace("%", "").replace("+", "").strip())
            mm_color = GREEN if mm_val > 0 else RED if mm_val < 0 else GRAY
        except (ValueError, AttributeError):
            mm_color = DARK

        _text(slide, name, starts[0], y + 0.04, widths[0], row_h - 0.06,
              size=11, bold=True, color=DARK)
        _text(slide, roas, starts[1], y + 0.04, widths[1], row_h - 0.06,
              size=11, color=DARK)
        _text(slide, mm, starts[2], y + 0.04, widths[2], row_h - 0.06,
              size=11, bold=True, color=mm_color)
        _text(slide, drivers, starts[3], y + 0.04, widths[3], row_h - 0.06,
              size=9, color=GRAY)

    _footer(slide, dark=True)


# ---------------------------------------------------------------------------
# Slide 4 — Active Tests & Upcoming
# ---------------------------------------------------------------------------
def slide_tests_upcoming(prs, data):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _rect(slide, 0, 0, 10, 5.625, NAVY, send_back=True)

    period = data.get("current_period", "")
    _header_bar(slide, "Active Tests & Upcoming", period, dark_bg=True)

    tests    = [t for t in data.get("tests", []) if t.get("name")]
    upcoming = [u for u in data.get("upcoming", []) if u]

    # ── Left: Active Tests ──────────────────────────────────────────────────
    _text(slide, "ACTIVE TESTS", 0.3, 1.05, 4.5, 0.28,
          size=9, bold=True, color=LIGHT_BLUE)
    _divider(slide, 0.3, 1.33, 4.5, color=LIGHT_BLUE)

    STATUS_COLOR = {
        "Active":    DELTA_GREEN,
        "Paused":    RGBColor(0xFF, 0xC1, 0x07),
        "Completed": LIGHT_BLUE,
    }

    y = 1.42
    for test in tests[:5]:
        if y > 4.9:
            break
        name    = test.get("name", "")
        status  = test.get("status", "Active")
        metrics = test.get("metrics", "")
        notes   = test.get("notes", "")

        sc = STATUS_COLOR.get(status, LIGHT_BLUE)
        _text(slide, f"● {name}", 0.3, y, 4.3, 0.3,
              size=11, bold=True, color=WHITE)
        _text(slide, f"[{status}]", 3.9, y + 0.04, 0.8, 0.22,
              size=8, bold=True, color=sc)
        y += 0.3

        if metrics:
            _text(slide, f"  ○ {metrics}", 0.3, y, 4.3, 0.26, size=9, color=LIGHT_BLUE)
            y += 0.26
        if notes:
            _text(slide, f"  ○ {notes}", 0.3, y, 4.3, 0.26,
                  size=9, color=RGBColor(0xB0, 0xBE, 0xE8))
            y += 0.26
        y += 0.1

    # ── Vertical separator ──────────────────────────────────────────────────
    _rect(slide, 5.05, 1.05, 0.03, 4.1, RGBColor(0x3D, 0x52, 0xA0))

    # ── Right: Upcoming ─────────────────────────────────────────────────────
    _text(slide, "UPCOMING", 5.3, 1.05, 4.35, 0.28,
          size=9, bold=True, color=LIGHT_BLUE)
    _divider(slide, 5.3, 1.33, 4.35, color=LIGHT_BLUE)

    y = 1.42
    for item in upcoming[:9]:
        if y > 4.9:
            break
        _text(slide, f"→  {item}", 5.3, y, 4.35, 0.42, size=10, color=WHITE)
        y += 0.46

    _footer(slide, dark=True)


# ---------------------------------------------------------------------------
# Public entry point
# ---------------------------------------------------------------------------
def create_pptx(data: dict, narrative: str) -> bytes:
    prs = Presentation()
    prs.slide_width  = Inches(10)
    prs.slide_height = Inches(5.625)

    slide_overview(prs, data)
    slide_ad_performance(prs, data)
    slide_products(prs, data)
    slide_tests_upcoming(prs, data)

    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf.read()
