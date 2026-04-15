"""
build_presentation.py
Generates a 12-slide PowerPoint for Aggie Hack 2026.
Run from repo root:
    python scripts/build_presentation.py
"""
from __future__ import annotations
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import pptx.oxml.ns as ns
from lxml import etree

# ── Palette ──────────────────────────────────────────────────────────────────
NAVY       = RGBColor(0x1e, 0x3a, 0x5f)
DARK_NAVY  = RGBColor(0x0f, 0x27, 0x44)
BLUE       = RGBColor(0x3b, 0x82, 0xf6)
GREEN      = RGBColor(0x16, 0xa3, 0x4a)
YELLOW     = RGBColor(0xca, 0x8a, 0x04)
RED        = RGBColor(0xdc, 0x26, 0x26)
LIGHT_BLUE = RGBColor(0xef, 0xf6, 0xff)
WHITE      = RGBColor(0xff, 0xff, 0xff)
GRAY       = RGBColor(0x64, 0x74, 0x8b)
LIGHT_GRAY = RGBColor(0xf1, 0xf5, 0xf9)
DARK_GRAY  = RGBColor(0x1e, 0x29, 0x3b)

OUTPUT_PATH = Path("outputs/aggie_hack_2026_nonprofit_resilience.pptx")

# ── Slide dimensions (widescreen 16:9) ───────────────────────────────────────
W = Inches(13.33)
H = Inches(7.5)


def new_prs() -> Presentation:
    prs = Presentation()
    prs.slide_width  = W
    prs.slide_height = H
    return prs


# ─────────────────────────────────────────────────────────────────────────────
# Low-level helpers
# ─────────────────────────────────────────────────────────────────────────────

def add_rect(slide, x, y, w, h, fill: RGBColor, alpha: int = 255):
    shape = slide.shapes.add_shape(
        pptx.enum.shapes.MSO_SHAPE_TYPE.AUTO_SHAPE if False else 1,  # MSO_SHAPE.RECTANGLE = 1
        Inches(x), Inches(y), Inches(w), Inches(h)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.fill.background()
    if alpha < 255:
        sp = shape._element
        sp.get_or_add_spPr().get_or_add_solidFill().get_or_add_srgbClr().set('val', f'{fill.red:02x}{fill.green:02x}{fill.blue:02x}')
    return shape


def add_textbox(slide, text, x, y, w, h,
                font_size=18, bold=False, color: RGBColor = WHITE,
                align=PP_ALIGN.LEFT, wrap=True, italic=False):
    txb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    txb.word_wrap = wrap
    tf = txb.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    run.font.name = "Calibri"
    return txb


def add_multiline(slide, lines: list[tuple], x, y, w, h, wrap=True):
    """lines = [(text, size, bold, color, align)]"""
    txb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    txb.word_wrap = wrap
    tf = txb.text_frame
    tf.word_wrap = wrap
    first = True
    for (text, size, bold, color, align) in lines:
        if first:
            p = tf.paragraphs[0]
            first = False
        else:
            p = tf.add_paragraph()
        p.alignment = align
        run = p.add_run()
        run.text = text
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = color
        run.font.name = "Calibri"
    return txb


def set_bg(slide, color: RGBColor):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def stat_box(slide, x, y, w, h, value, label,
             val_color=WHITE, bg_color=NAVY, label_color=None):
    if label_color is None:
        label_color = RGBColor(0xba, 0xcc, 0xe3)
    add_rect(slide, x, y, w, h, bg_color)
    # value
    add_textbox(slide, value,
                x + 0.08, y + 0.08, w - 0.16, h * 0.52,
                font_size=28, bold=True, color=val_color,
                align=PP_ALIGN.CENTER)
    # label
    add_textbox(slide, label,
                x + 0.08, y + h * 0.52, w - 0.16, h * 0.46,
                font_size=10, bold=False, color=label_color,
                align=PP_ALIGN.CENTER)


def divider(slide, y_inch, color=BLUE, x=0.4, width=12.53):
    line = slide.shapes.add_shape(1,
        Inches(x), Inches(y_inch), Inches(width), Inches(0.03))
    line.fill.solid()
    line.fill.fore_color.rgb = color
    line.line.fill.background()


def section_tag(slide, text, x, y, bg=BLUE):
    add_rect(slide, x, y, 2.2, 0.28, bg)
    add_textbox(slide, text, x + 0.08, y + 0.02, 2.04, 0.24,
                font_size=9, bold=True, color=WHITE, align=PP_ALIGN.LEFT)


def bullet_list(slide, items: list[str], x, y, w, h,
                size=13, color=DARK_GRAY, indent="  "):
    txb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    txb.word_wrap = True
    tf = txb.text_frame
    tf.word_wrap = True
    first = True
    for item in items:
        if first:
            p = tf.paragraphs[0]
            first = False
        else:
            p = tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_before = Pt(4)
        run = p.add_run()
        run.text = indent + item
        run.font.size = Pt(size)
        run.font.color.rgb = color
        run.font.name = "Calibri"
    return txb


# ─────────────────────────────────────────────────────────────────────────────
# Slides
# ─────────────────────────────────────────────────────────────────────────────

def slide_01_title(prs):
    """Title slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_bg(slide, DARK_NAVY)

    # Left accent bar
    add_rect(slide, 0, 0, 0.25, 7.5, BLUE)

    # Top accent line
    add_rect(slide, 0.25, 0, 13.08, 0.06, BLUE)

    # Main title
    add_textbox(slide, "Nonprofit Resilience Intelligence",
                0.6, 1.4, 9.0, 1.2,
                font_size=44, bold=True, color=WHITE)
    add_textbox(slide, "A Framework for Financial Health, Peer Benchmarking & Funding Risk",
                0.6, 2.55, 9.5, 0.7,
                font_size=18, bold=False, color=RGBColor(0xba, 0xcc, 0xe3))

    divider(slide, 3.4, color=BLUE, x=0.6, width=9.0)

    add_textbox(slide, "Aggie Hack 2026",
                0.6, 3.6, 5.0, 0.4,
                font_size=14, bold=True, color=BLUE)
    add_textbox(slide, "IRS Form 990 Data  ·  2019–2025  ·  134,165 Public Charities  ·  All 50 States",
                0.6, 4.05, 9.0, 0.4,
                font_size=13, bold=False, color=RGBColor(0xba, 0xcc, 0xe3))

    # Right-side stat panel
    add_rect(slide, 10.3, 1.2, 2.7, 5.6, RGBColor(0x17, 0x2a, 0x4a))
    add_textbox(slide, "AT A GLANCE",
                10.45, 1.35, 2.4, 0.3,
                font_size=9, bold=True, color=BLUE, align=PP_ALIGN.CENTER)

    stats = [
        ("134K+", "Organizations"), ("7", "Fiscal Years"),
        ("50", "States Covered"), ("5", "Analytics Modules"),
    ]
    for i, (v, l) in enumerate(stats):
        yy = 1.8 + i * 1.1
        add_textbox(slide, v, 10.35, yy, 2.6, 0.55,
                    font_size=32, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        add_textbox(slide, l, 10.35, yy + 0.52, 2.6, 0.3,
                    font_size=11, color=RGBColor(0xba, 0xcc, 0xe3), align=PP_ALIGN.CENTER)

    # Bottom bar
    add_rect(slide, 0.25, 7.0, 13.08, 0.5, RGBColor(0x17, 0x2a, 0x4a))
    add_textbox(slide, "Fairlight Advisors  ·  Data-Driven Nonprofit Resilience",
                0.4, 7.05, 8.0, 0.4,
                font_size=11, color=GRAY, align=PP_ALIGN.LEFT)


def slide_02_problem(prs):
    """Problem Statement"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, WHITE)
    add_rect(slide, 0, 0, 13.33, 1.1, NAVY)
    section_tag(slide, "BUSINESS PROBLEM", 0.4, 0.2)
    add_textbox(slide, "The Problem We Solve",
                0.4, 0.32, 9.0, 0.6, font_size=26, bold=True, color=WHITE)
    add_textbox(slide, "Slide 2 of 12", 11.8, 0.38, 1.4, 0.35,
                font_size=10, color=RGBColor(0xba, 0xcc, 0xe3), align=PP_ALIGN.RIGHT)

    # Three problem cards
    cards = [
        (NAVY, "📉  Opacity",
         "Nonprofits lack standardized, comparable\nfinancial health metrics. Stakeholders —\ndonors, boards, grantmakers — cannot\neasily compare across organizations."),
        (RGBColor(0x7c, 0x2d, 0x12), "⚡  Funding Fragility",
         "Over 31% of nonprofits rated resilient\nby composite score would go Critical\nunder a combined 30%/50% funding shock,\na structural vulnerability hiding in plain sight."),
        (RGBColor(0x17, 0x4d, 0x30), "🔍  Peer Blindness",
         "Without consistent peer grouping by\nstate, size, and sector, organizations\ncannot benchmark themselves or identify\ntop performers to learn from."),
    ]
    for i, (bg, title, body) in enumerate(cards):
        cx = 0.4 + i * 4.28
        add_rect(slide, cx, 1.4, 4.0, 4.2, bg)
        add_textbox(slide, title, cx + 0.18, 1.55, 3.65, 0.5,
                    font_size=16, bold=True, color=WHITE)
        divider(slide, 2.1, color=WHITE, x=cx + 0.18, width=3.65)
        add_textbox(slide, body, cx + 0.18, 2.25, 3.65, 3.2,
                    font_size=13, color=WHITE, wrap=True)

    add_rect(slide, 0, 5.85, 13.33, 1.65, LIGHT_GRAY)
    add_textbox(slide, "Our Business Question:",
                0.5, 5.95, 4.0, 0.35, font_size=12, bold=True, color=NAVY)
    add_textbox(slide,
        "\"Can we build a transparent, data-driven resilience framework — from IRS 990 filings — "
        "that surfaces financial risk, enables peer comparison, and identifies high-impact "
        "organizations before crises occur?\"",
                0.5, 6.3, 12.3, 0.9, font_size=13, bold=False, color=DARK_GRAY, wrap=True,
                italic=True)


def slide_03_data(prs):
    """Data Overview"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, WHITE)
    add_rect(slide, 0, 0, 13.33, 1.1, NAVY)
    section_tag(slide, "DATA FOUNDATION", 0.4, 0.2)
    add_textbox(slide, "IRS Form 990 — Seven Years of Financial Reality",
                0.4, 0.32, 10.0, 0.6, font_size=26, bold=True, color=WHITE)
    add_textbox(slide, "Slide 3 of 12", 11.8, 0.38, 1.4, 0.35,
                font_size=10, color=RGBColor(0xba, 0xcc, 0xe3), align=PP_ALIGN.RIGHT)

    # Top stat row
    stats = [
        ("134,165", "Organizations"), ("411,222", "Filing Records"),
        ("7", "Fiscal Years\n2019 – 2025"), ("50", "States +\nD.C."),
        ("14", "Financial Fields\nper Filing"),
    ]
    for i, (v, l) in enumerate(stats):
        cx = 0.3 + i * 2.54
        add_rect(slide, cx, 1.3, 2.38, 1.2, NAVY)
        add_textbox(slide, v, cx + 0.05, 1.38, 2.28, 0.6,
                    font_size=26, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        add_textbox(slide, l, cx + 0.05, 1.95, 2.28, 0.45,
                    font_size=10, color=RGBColor(0xba, 0xcc, 0xe3), align=PP_ALIGN.CENTER)

    # Fields extracted
    add_rect(slide, 0.3, 2.7, 6.1, 3.8, LIGHT_GRAY)
    add_textbox(slide, "Key Fields Extracted from Form 990",
                0.5, 2.8, 5.7, 0.35, font_size=13, bold=True, color=NAVY)
    fields = [
        "• EIN  —  unique identifier per organization",
        "• TotalRevenue, TotalExpenses, NetAssets",
        "• TotalContributions  (individual donations)",
        "• GovernmentGrants  (federal + state grants)",
        "• ProgramRevenue  (earned income)",
        "• ProgramExpenses  (mission spending)",
        "• TotalEmployees",
        "• State, FiscalYear",
    ]
    bullet_list(slide, fields, 0.5, 3.2, 5.7, 3.1, size=12,
                color=DARK_GRAY, indent="")

    # Pipeline diagram (text-based)
    add_rect(slide, 6.7, 2.7, 6.3, 3.8, RGBColor(0xf8, 0xfa, 0xfc))
    add_textbox(slide, "Analytics Pipeline",
                6.9, 2.8, 5.9, 0.35, font_size=13, bold=True, color=NAVY)
    steps = [
        ("01", "Extract", "Local IRS 990 XML ZIPs → CSV per year", BLUE),
        ("02", "Clean", "Stack → Remove revoked orgs → Impute zeros", GREEN),
        ("03", "Engineer", "14 features: runway, efficiency, diversity, growth", YELLOW),
        ("04", "Score", "Composite resilience score + tier per org", RGBColor(0x8b, 0x5c, 0xf6)),
        ("05", "Simulate", "Funding shock scenarios A / B / C", RED),
    ]
    for i, (num, title, desc, col) in enumerate(steps):
        yy = 3.25 + i * 0.62
        add_rect(slide, 6.9, yy, 0.35, 0.42, col)
        add_textbox(slide, num, 6.9, yy + 0.04, 0.35, 0.34,
                    font_size=11, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        add_textbox(slide, title, 7.34, yy + 0.04, 1.0, 0.34,
                    font_size=12, bold=True, color=DARK_GRAY)
        add_textbox(slide, desc, 8.38, yy + 0.04, 4.4, 0.34,
                    font_size=11, color=GRAY)


def slide_04_methodology(prs):
    """Methodology"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, WHITE)
    add_rect(slide, 0, 0, 13.33, 1.1, NAVY)
    section_tag(slide, "METHODOLOGY", 0.4, 0.2)
    add_textbox(slide, "Framework Architecture",
                0.4, 0.32, 9.0, 0.6, font_size=26, bold=True, color=WHITE)
    add_textbox(slide, "Slide 4 of 12", 11.8, 0.38, 1.4, 0.35,
                font_size=10, color=RGBColor(0xba, 0xcc, 0xe3), align=PP_ALIGN.RIGHT)

    # Four pillars
    pillars = [
        (NAVY, "PILLAR 1\nFeature Engineering",
         ["cash_runway_months", "revenue_concentration", "program_efficiency",
          "revenue_growth_3yr (CAGR)", "revenue_diversity_index (HHI)",
          "size_band", "peer_group"]),
        (RGBColor(0x17, 0x4d, 0x30), "PILLAR 2\nResilience Scoring",
         ["Min-max normalize within peer group", "Weights: runway 35%, diversity 25%",
          "efficiency 25%, growth 15%",
          "Tiers: Green ≥ 0.65, Yellow 0.35–0.65",
          "Red < 0.35"]),
        (RGBColor(0x7c, 0x2d, 0x12), "PILLAR 3\nFunding Shock Sim",
         ["Scenario A: −30% Gov Grants", "Scenario B: −50% Contributions",
          "Scenario C: Both simultaneously",
          "Post-shock runway in months",
          "Stable > 12 mo, At Risk 3–12, Critical < 3"]),
        (RGBColor(0x44, 0x2d, 0x6f), "PILLAR 4\nPeer Benchmarking",
         ["Peer group = State + Size Band", "ProPublica 990 enrichment",
          "Percentile rank within peer group",
          "Top performer identification",
          "Hidden gems: high-efficiency, low-revenue"]),
    ]
    for i, (bg, title, items) in enumerate(pillars):
        cx = 0.3 + i * 3.21
        add_rect(slide, cx, 1.3, 3.05, 5.5, bg)
        lines = title.split("\n")
        add_textbox(slide, lines[0], cx+0.15, 1.42, 2.75, 0.28,
                    font_size=9, bold=True,
                    color=RGBColor(0xba, 0xcc, 0xe3))
        add_textbox(slide, lines[1] if len(lines)>1 else "", cx+0.15, 1.68, 2.75, 0.45,
                    font_size=15, bold=True, color=WHITE)
        divider(slide, 2.22, WHITE, x=cx+0.15, width=2.75)
        for j, itm in enumerate(items):
            add_textbox(slide, "▸  " + itm, cx+0.15, 2.32+j*0.56, 2.75, 0.5,
                        font_size=11, color=WHITE, wrap=True)

    # Bottom note
    add_rect(slide, 0, 6.95, 13.33, 0.55, LIGHT_GRAY)
    add_textbox(slide,
        "All orgs are treated in one unified general framework — no sector restriction. "
        "Peer groups are defined by State × Size Band (small < $500K, mid $500K–$5M, large > $5M). "
        "This ensures like-for-like comparisons without losing breadth of coverage.",
        0.4, 7.0, 12.5, 0.45, font_size=11, color=GRAY, italic=True)


def slide_05_peer_benchmarking(prs):
    """Peer Benchmarking Framework"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, WHITE)
    add_rect(slide, 0, 0, 13.33, 1.1, NAVY)
    section_tag(slide, "PEER BENCHMARKING", 0.4, 0.2)
    add_textbox(slide, "Defining Meaningful Peer Groups",
                0.4, 0.32, 9.0, 0.6, font_size=26, bold=True, color=WHITE)
    add_textbox(slide, "Slide 5 of 12", 11.8, 0.38, 1.4, 0.35,
                font_size=10, color=RGBColor(0xba, 0xcc, 0xe3), align=PP_ALIGN.RIGHT)

    # Why this peer definition box
    add_rect(slide, 0.3, 1.25, 5.8, 2.3, LIGHT_GRAY)
    add_textbox(slide, "Why State × Size Band?",
                0.5, 1.35, 5.4, 0.35, font_size=14, bold=True, color=NAVY)
    reasons = [
        "• Labor, real-estate & regulatory costs vary dramatically by state",
        "• Small orgs (<$500K) face fundamentally different cash dynamics than large ones",
        "• Size band controls for economies of scale in program delivery",
        "• Geography captures local funding environment (state grants, donor bases)",
        "• Avoids sector over-restriction while keeping comparisons fair",
    ]
    bullet_list(slide, reasons, 0.5, 1.75, 5.4, 1.7, size=12, color=DARK_GRAY, indent="")

    # Size band definition
    add_rect(slide, 6.4, 1.25, 6.6, 2.3, NAVY)
    add_textbox(slide, "Size Band Thresholds",
                6.6, 1.35, 6.2, 0.35, font_size=14, bold=True, color=WHITE)
    bands = [
        ("Small", "TotalRevenue < $500K", "88,914 orgs", GREEN),
        ("Mid", "$500K – $5M", "88,914 orgs", YELLOW),
        ("Large", "> $5M", "45,251 orgs", RED),
    ]
    for i, (name, thresh, n, col) in enumerate(bands):
        add_rect(slide, 6.55, 1.82 + i*0.56, 1.1, 0.44, col)
        add_textbox(slide, name, 6.55, 1.86+i*0.56, 1.1, 0.34,
                    font_size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        add_textbox(slide, thresh, 7.75, 1.88+i*0.56, 3.0, 0.34,
                    font_size=12, color=WHITE)
        add_textbox(slide, n, 10.85, 1.88+i*0.56, 1.9, 0.34,
                    font_size=11, color=RGBColor(0xba, 0xcc, 0xe3), align=PP_ALIGN.RIGHT)

    # ProPublica enrichment
    add_rect(slide, 0.3, 3.75, 12.73, 0.5, BLUE)
    add_textbox(slide, "ProPublica Nonprofit Explorer Integration",
                0.5, 3.82, 8.0, 0.36, font_size=13, bold=True, color=WHITE)
    add_textbox(slide, "Live 990 data · NTEE codes · Revenue trends",
                8.7, 3.82, 4.1, 0.36, font_size=12, color=WHITE, align=PP_ALIGN.RIGHT)

    add_rect(slide, 0.3, 4.35, 12.73, 2.85, LIGHT_GRAY)
    pp_points = [
        "API Endpoint: projects.propublica.org/nonprofits/api/v2/organizations/{EIN}.json  — No API key required",
        "Returns: NTEE code, 501(c) subsection, city/state, and up to 10 years of aggregated 990 financial data",
        "Dashboard auto-fetches: Revenue, Total Expenses, Total Assets per filing year → rendered as bar + line chart",
        "Adds NTEE context to peer group when available, enabling sector-aware benchmarking beyond state+size",
        "Direct link to full ProPublica filing page for drill-down without leaving the dashboard",
    ]
    for i, pt in enumerate(pp_points):
        add_textbox(slide, "▸  " + pt, 0.5, 4.48 + i*0.49, 12.3, 0.42,
                    font_size=12, color=DARK_GRAY, wrap=True)


def slide_06_resilience_model(prs):
    """Resilience Scoring Model"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, WHITE)
    add_rect(slide, 0, 0, 13.33, 1.1, NAVY)
    section_tag(slide, "RESILIENCE MODEL", 0.4, 0.2)
    add_textbox(slide, "Composite Resilience Score — Design & Rationale",
                0.4, 0.32, 9.0, 0.6, font_size=26, bold=True, color=WHITE)
    add_textbox(slide, "Slide 6 of 12", 11.8, 0.38, 1.4, 0.35,
                font_size=10, color=RGBColor(0xba, 0xcc, 0xe3), align=PP_ALIGN.RIGHT)

    # Four component cards
    components = [
        ("35%", "Cash Runway", "NetAssets ÷ (Expenses/12)\nCapped at 24 months\nbefore scaling",
         "How long can the org operate\nwith zero new revenue?", BLUE),
        ("25%", "Revenue Diversity", "Herfindahl-Hirschman Index\nacross Grants, Contributions,\n& Program Revenue",
         "Concentration risk —\nhigher diversity = lower\nfunding fragility", GREEN),
        ("25%", "Program Efficiency", "ProgramExpenses ÷ TotalExpenses\nDirect measure of\nmission alignment",
         "What share of spending\nactually delivers the\nmission?", YELLOW),
        ("15%", "Revenue Growth", "3-Year CAGR of TotalRevenue\nClipped at −50% / +100%\nto prevent outlier dominance",
         "Trajectory signal —\nshrinking orgs face\nincreasing fragility", RED),
    ]
    for i, (wt, name, formula, rationale, col) in enumerate(components):
        cx = 0.3 + i * 3.21
        add_rect(slide, cx, 1.3, 3.05, 0.55, col)
        add_textbox(slide, wt, cx + 0.1, 1.35, 0.75, 0.45,
                    font_size=24, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        add_textbox(slide, name, cx + 0.9, 1.38, 2.05, 0.42,
                    font_size=16, bold=True, color=WHITE)
        add_rect(slide, cx, 1.85, 3.05, 1.85, LIGHT_GRAY)
        add_textbox(slide, formula, cx + 0.12, 1.92, 2.82, 1.7,
                    font_size=11, color=DARK_GRAY, wrap=True)
        add_rect(slide, cx, 3.7, 3.05, 1.0, RGBColor(0xf8, 0xfa, 0xfc))
        add_textbox(slide, "Why it matters:", cx+0.12, 3.75, 2.82, 0.3,
                    font_size=10, bold=True, color=NAVY)
        add_textbox(slide, rationale, cx+0.12, 4.06, 2.82, 0.6,
                    font_size=11, color=GRAY, wrap=True, italic=True)

    # Tier definitions
    add_rect(slide, 0.3, 4.88, 12.73, 0.6, NAVY)
    tiers = [("Green  ≥ 0.65", GREEN), ("Yellow  0.35 – 0.65", YELLOW), ("Red  < 0.35", RED)]
    add_textbox(slide, "Tier Thresholds:", 0.5, 4.95, 2.5, 0.4,
                font_size=13, bold=True, color=WHITE)
    for i, (label, col) in enumerate(tiers):
        cx = 3.2 + i * 3.3
        add_rect(slide, cx, 4.95, 0.15, 0.35, col)
        add_textbox(slide, label, cx + 0.25, 4.97, 2.8, 0.32,
                    font_size=13, color=WHITE)

    # EDA note
    add_rect(slide, 0.3, 5.65, 12.73, 1.65, LIGHT_GRAY)
    add_textbox(slide, "EDA That Led to This Design",
                0.5, 5.72, 4.0, 0.32, font_size=12, bold=True, color=NAVY)
    eda = [
        "• Cash runway showed highest variance between surviving and at-risk orgs → highest weight",
        "• Revenue diversity (HHI) inversely correlated with shock vulnerability — validated by Scenario C outcomes",
        "• Normalization within peer group prevents large-org dominance and makes scores locally comparable",
        "• Growth clipping at −50%/+100% removes pandemic distortions from 2020–2021 filings",
    ]
    bullet_list(slide, eda, 0.5, 6.08, 12.3, 1.15, size=11, color=DARK_GRAY, indent="")


def slide_07_financial_insights(prs):
    """Financial Insights"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, WHITE)
    add_rect(slide, 0, 0, 13.33, 1.1, NAVY)
    section_tag(slide, "FINANCIAL INSIGHTS", 0.4, 0.2)
    add_textbox(slide, "What the Data Reveals About the Sector",
                0.4, 0.32, 9.0, 0.6, font_size=26, bold=True, color=WHITE)
    add_textbox(slide, "Slide 7 of 12", 11.8, 0.38, 1.4, 0.35,
                font_size=10, color=RGBColor(0xba, 0xcc, 0xe3), align=PP_ALIGN.RIGHT)

    # Big number row
    stats = [
        ("0.572", "Avg Resilience\nScore (all orgs)", WHITE, NAVY),
        ("26.3%", "Green Tier\n(35,232 orgs)", WHITE, RGBColor(0x14, 0x63, 0x2d)),
        ("73.1%", "Yellow Tier\n(98,121 orgs)", DARK_GRAY, YELLOW),
        ("0.6%", "Red Tier\n(812 orgs)", WHITE, RED),
    ]
    for i, (v, l, vc, bg) in enumerate(stats):
        stat_box(slide, 0.3 + i*3.21, 1.25, 3.05, 1.35, v, l,
                 val_color=vc, bg_color=bg,
                 label_color=WHITE if vc==WHITE else RGBColor(0x44,0x44,0x44))

    # Revenue trends
    add_rect(slide, 0.3, 2.8, 6.1, 4.0, LIGHT_GRAY)
    add_textbox(slide, "Median Revenue Trend 2019 – 2025",
                0.5, 2.9, 5.7, 0.35, font_size=13, bold=True, color=NAVY)
    yr_data = [
        ("2019", 3.37), ("2020", 3.34), ("2021", 3.21),
        ("2022", 3.23), ("2023", 3.08), ("2024", 2.96), ("2025", 3.05)
    ]
    bar_w = 0.6
    bar_max = max(v for _, v in yr_data)
    for j, (yr, val) in enumerate(yr_data):
        bx = 0.55 + j * 0.76
        bar_h = val / bar_max * 2.5
        add_rect(slide, bx, 5.25 - bar_h, bar_w, bar_h, BLUE)
        add_textbox(slide, yr, bx, 5.3, bar_w, 0.3,
                    font_size=9, color=GRAY, align=PP_ALIGN.CENTER)
        add_textbox(slide, f"${val}M", bx, 5.22 - bar_h - 0.3, bar_w, 0.28,
                    font_size=9, bold=True, color=NAVY, align=PP_ALIGN.CENTER)
    add_textbox(slide, "Median Total Revenue ($M) · 2019–2025",
                0.45, 6.5, 5.8, 0.28, font_size=10, color=GRAY,
                align=PP_ALIGN.CENTER, italic=True)

    # Key insight bullets
    add_rect(slide, 6.6, 2.8, 6.43, 4.0, RGBColor(0xf8, 0xfa, 0xfc))
    add_textbox(slide, "Key Financial Findings",
                6.8, 2.9, 6.0, 0.35, font_size=13, bold=True, color=NAVY)
    insights = [
        "Median org revenue declined ~12% from 2019 to 2024, signaling a broad sector contraction",
        "73% sit in Yellow tier — resilient but vulnerable to any sustained funding disruption",
        "Large orgs (>$5M) represent only 34% of orgs but dominate avg revenue calculations",
        "Program efficiency avg = 83.6% for Green tier vs 36.9% for Yellow — a 2× gap in mission focus",
        "Revenue diversity (HHI) is the most differentiated metric between Green and Red tiers",
        "Cash runway avg: Green = 24+ months; Yellow = 9.2 months; Red = 3.7 months",
    ]
    bullet_list(slide, insights, 6.8, 3.32, 6.0, 3.3, size=12,
                color=DARK_GRAY, indent="▸  ")


def slide_08_shock_simulation(prs):
    """Funding Shock Simulation"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, WHITE)
    add_rect(slide, 0, 0, 13.33, 1.1, NAVY)
    section_tag(slide, "FUNDING RISK", 0.4, 0.2)
    add_textbox(slide, "Funding Shock Simulation — Three Scenarios",
                0.4, 0.32, 9.0, 0.6, font_size=26, bold=True, color=WHITE)
    add_textbox(slide, "Slide 8 of 12", 11.8, 0.38, 1.4, 0.35,
                font_size=10, color=RGBColor(0xba, 0xcc, 0xe3), align=PP_ALIGN.RIGHT)

    # Scenario cards
    scenarios = [
        ("A", "Gov Grant\nCut −30%",
         "Stable: 68,345\nAt Risk: 35,664\nCritical: 29,795",
         "51%", "Stable", GREEN, "Most orgs absorb\na 30% grant cut if\nindividual giving holds"),
        ("B", "Contribution\nCut −50%",
         "Stable: 61,617\nAt Risk: 32,162\nCritical: 40,025",
         "46%", "Stable", YELLOW, "Larger impact than A —\nhalf of contributions\ndrives more org failures"),
        ("C", "Both\nSimultaneous",
         "Stable: 60,501\nAt Risk: 30,698\nCritical: 42,605",
         "45%", "Stable", RED, "Combined shock reveals\n42,605 Critical orgs —\nthe worst-case landscape"),
    ]
    for i, (ltr, title, counts, pct_stable, status, col, note) in enumerate(scenarios):
        cx = 0.3 + i * 4.28
        add_rect(slide, cx, 1.3, 4.1, 0.5, col)
        add_textbox(slide, f"Scenario {ltr}: {title}", cx+0.12, 1.35, 3.86, 0.4,
                    font_size=16, bold=True, color=WHITE)
        add_rect(slide, cx, 1.8, 4.1, 2.2, LIGHT_GRAY)
        add_textbox(slide, counts, cx+0.18, 1.9, 3.72, 2.0,
                    font_size=14, color=DARK_GRAY, wrap=True)
        add_rect(slide, cx, 4.0, 4.1, 0.8, NAVY)
        add_textbox(slide, pct_stable + " Stable", cx+0.18, 4.08, 3.72, 0.38,
                    font_size=22, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        add_rect(slide, cx, 4.8, 4.1, 1.3, RGBColor(0xf8, 0xfa, 0xfc))
        add_textbox(slide, note, cx+0.18, 4.9, 3.72, 1.1,
                    font_size=12, color=GRAY, wrap=True, italic=True)

    # Mismatch callout
    add_rect(slide, 0.3, 6.25, 12.73, 0.85, RGBColor(0xfe, 0xf3, 0xc7))
    add_rect(slide, 0.3, 6.25, 0.08, 0.85, YELLOW)
    add_textbox(slide, "⚠  Score-Stress Mismatch:",
                0.5, 6.3, 3.5, 0.35, font_size=13, bold=True, color=RGBColor(0x78, 0x35, 0x00))
    add_textbox(slide,
        "42,201 orgs (31.5%) carry a Green or Yellow resilience score yet collapse to Critical under Scenario C. "
        "This exposes a structural gap between balance-sheet health and revenue-shock fragility — "
        "a key risk that only stress testing reveals.",
        3.9, 6.3, 9.0, 0.72, font_size=12, color=RGBColor(0x78, 0x35, 0x00), wrap=True)


def slide_09_geo_insights(prs):
    """Geographic Insights"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, WHITE)
    add_rect(slide, 0, 0, 13.33, 1.1, NAVY)
    section_tag(slide, "GEOGRAPHIC INSIGHTS", 0.4, 0.2)
    add_textbox(slide, "State-Level Resilience & Risk Patterns",
                0.4, 0.32, 9.0, 0.6, font_size=26, bold=True, color=WHITE)
    add_textbox(slide, "Slide 9 of 12", 11.8, 0.38, 1.4, 0.35,
                font_size=10, color=RGBColor(0xba, 0xcc, 0xe3), align=PP_ALIGN.RIGHT)

    # Top/bottom score states
    add_rect(slide, 0.3, 1.25, 5.9, 5.55, LIGHT_GRAY)
    add_textbox(slide, "Avg Composite Score by State",
                0.5, 1.35, 5.5, 0.35, font_size=13, bold=True, color=NAVY)

    top_states = [("WV", 0.727), ("WI", 0.701), ("OK", 0.699), ("UT", 0.698), ("KY", 0.691)]
    bot_states = [("CA", 0.462), ("AZ", 0.512), ("PA", 0.516), ("MN", 0.521), ("VA", 0.522)]

    add_textbox(slide, "TOP 5", 0.5, 1.78, 2.5, 0.28, font_size=11, bold=True, color=GREEN)
    for i, (st, sc) in enumerate(top_states):
        add_rect(slide, 0.5, 2.1+i*0.5, sc*4.0, 0.38, GREEN)
        add_textbox(slide, st, 0.52, 2.14+i*0.5, 0.38, 0.3, font_size=12, bold=True, color=WHITE)
        add_textbox(slide, str(sc), 0.5+sc*4.0+0.08, 2.14+i*0.5, 0.6, 0.3,
                    font_size=12, color=DARK_GRAY)

    add_textbox(slide, "BOTTOM 5", 0.5, 4.65, 2.5, 0.28, font_size=11, bold=True, color=RED)
    for i, (st, sc) in enumerate(bot_states):
        add_rect(slide, 0.5, 4.98+i*0.5, sc*4.0, 0.38, RED)
        add_textbox(slide, st, 0.52, 5.02+i*0.5, 0.38, 0.3, font_size=12, bold=True, color=WHITE)
        add_textbox(slide, str(sc), 0.5+sc*4.0+0.08, 5.02+i*0.5, 0.6, 0.3,
                    font_size=12, color=DARK_GRAY)

    # % Critical by state
    add_rect(slide, 6.5, 1.25, 6.53, 5.55, RGBColor(0xf8, 0xfa, 0xfc))
    add_textbox(slide, "% Critical under Scenario C",
                6.7, 1.35, 6.1, 0.35, font_size=13, bold=True, color=NAVY)

    crit_states = [
        ("SD", 18.8, GREEN), ("ND", 20.8, GREEN), ("IA", 22.1, GREEN),
        ("WY", 22.2, GREEN), ("MT", 22.4, GREEN),
        ("UT", 40.1, RED), ("DC", 38.5, RED), ("AZ", 37.9, RED),
        ("NJ", 36.5, RED), ("FL", 36.3, RED),
    ]
    add_textbox(slide, "LEAST VULNERABLE", 6.7, 1.78, 3.0, 0.28,
                font_size=11, bold=True, color=GREEN)
    for i, (st, pct, col) in enumerate(crit_states[:5]):
        bw = pct / 50 * 5.5
        add_rect(slide, 6.7, 2.1+i*0.5, bw, 0.38, col)
        add_textbox(slide, st, 6.72, 2.14+i*0.5, 0.38, 0.3,
                    font_size=12, bold=True, color=WHITE)
        add_textbox(slide, f"{pct}%", 6.7+bw+0.08, 2.14+i*0.5, 0.6, 0.3,
                    font_size=12, color=DARK_GRAY)
    add_textbox(slide, "MOST VULNERABLE", 6.7, 4.65, 3.0, 0.28,
                font_size=11, bold=True, color=RED)
    for i, (st, pct, col) in enumerate(crit_states[5:]):
        bw = pct / 50 * 5.5
        add_rect(slide, 6.7, 4.98+i*0.5, bw, 0.38, col)
        add_textbox(slide, st, 6.72, 5.02+i*0.5, 0.38, 0.3,
                    font_size=12, bold=True, color=WHITE)
        add_textbox(slide, f"{pct}%", 6.7+bw+0.08, 5.02+i*0.5, 0.6, 0.3,
                    font_size=12, color=DARK_GRAY)

    # Insight footer
    add_rect(slide, 0, 6.9, 13.33, 0.6, NAVY)
    add_textbox(slide,
        "Insight: Western mountain states (WV, WI, UT) show highest resilience scores but also high % Critical — "
        "suggesting strong balance sheets with concentrated funding sources. Coastal states (CA, NJ, FL) "
        "show inverse pattern: lower scores + high shock fragility.",
        0.4, 6.95, 12.5, 0.5, font_size=11, color=WHITE, italic=True)


def slide_10_hidden_gems(prs):
    """Hidden Gems"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, WHITE)
    add_rect(slide, 0, 0, 13.33, 1.1, NAVY)
    section_tag(slide, "DEPTH OF SOLUTION", 0.4, 0.2)
    add_textbox(slide, "Hidden Gems — High-Impact, Under-Resourced Nonprofits",
                0.4, 0.32, 10.0, 0.6, font_size=26, bold=True, color=WHITE)
    add_textbox(slide, "Slide 10 of 12", 11.8, 0.38, 1.4, 0.35,
                font_size=10, color=RGBColor(0xba, 0xcc, 0xe3), align=PP_ALIGN.RIGHT)

    # What are hidden gems
    add_rect(slide, 0.3, 1.25, 5.9, 2.65, LIGHT_GRAY)
    add_textbox(slide, "Definition",
                0.5, 1.35, 5.5, 0.32, font_size=13, bold=True, color=NAVY)
    criteria = [
        "✓  Revenue in bottom 25th percentile of peer group",
        "✓  Program efficiency in top 25th percentile",
        "✓  Positive 3-year revenue growth (CAGR > 0)",
        "✓  Green or Yellow resilience tier",
        "✓  At least 5 years of 990 filing history",
    ]
    bullet_list(slide, criteria, 0.5, 1.72, 5.5, 2.1, size=12,
                color=DARK_GRAY, indent="")

    add_rect(slide, 6.5, 1.25, 6.53, 2.65, NAVY)
    add_textbox(slide, "Results: 193 Hidden Gems Identified",
                6.7, 1.35, 6.1, 0.35, font_size=13, bold=True, color=WHITE)
    hg_stats = [
        ("193", "Orgs qualifying", WHITE),
        ("$5.37M", "Avg total revenue", RGBColor(0xba, 0xcc, 0xe3)),
        ("NY, CA, PA", "Top states (19, 19, 15)", RGBColor(0xba, 0xcc, 0xe3)),
    ]
    for i, (v, l, col) in enumerate(hg_stats):
        add_textbox(slide, v, 6.7, 1.82+i*0.65, 2.2, 0.42,
                    font_size=20, bold=True, color=col)
        add_textbox(slide, l, 9.0, 1.9+i*0.65, 3.8, 0.3,
                    font_size=11, color=RGBColor(0xba, 0xcc, 0xe3))

    # What it means for Fairlight
    add_rect(slide, 0.3, 4.1, 12.73, 0.5, BLUE)
    add_textbox(slide, "Value to Fairlight Advisors",
                0.5, 4.17, 4.0, 0.36, font_size=13, bold=True, color=WHITE)

    add_rect(slide, 0.3, 4.6, 12.73, 2.75, LIGHT_GRAY)
    value_points = [
        ("Grant Targeting",
         "Identify organizations delivering outsized impact per dollar spent — direct grant dollars where they compound fastest"),
        ("Capacity Building Candidates",
         "Small orgs with strong growth + high efficiency are ideal targets for capacity-building programs, not just crisis intervention"),
        ("Impact-per-Dollar Metric",
         "ProgramExpenses ÷ TotalRevenue quantifies mission ROI — directly applicable to ESG and impact investing frameworks"),
        ("Consistency Score",
         "1 − (std/mean of revenue growth) measures stable vs volatile growth — ideal for multi-year funding commitments"),
    ]
    for i, (title, desc) in enumerate(value_points):
        cx = 0.45 + (i % 2) * 6.35
        ry = 4.72 + (i // 2) * 1.22
        add_rect(slide, cx, ry, 0.08, 0.95, BLUE)
        add_textbox(slide, title, cx + 0.2, ry + 0.02, 5.9, 0.3,
                    font_size=12, bold=True, color=NAVY)
        add_textbox(slide, desc, cx + 0.2, ry + 0.34, 5.9, 0.6,
                    font_size=11, color=DARK_GRAY, wrap=True)


def slide_11_dashboard(prs):
    """Dashboard Overview"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, WHITE)
    add_rect(slide, 0, 0, 13.33, 1.1, NAVY)
    section_tag(slide, "SOLUTION DELIVERY", 0.4, 0.2)
    add_textbox(slide, "Interactive Dashboard — Decision-Ready Insights",
                0.4, 0.32, 9.0, 0.6, font_size=26, bold=True, color=WHITE)
    add_textbox(slide, "Slide 11 of 12", 11.8, 0.38, 1.4, 0.35,
                font_size=10, color=RGBColor(0xba, 0xcc, 0xe3), align=PP_ALIGN.RIGHT)

    # 5 tabs
    tabs = [
        ("Overview", "KPIs · Tier donuts · Choropleth maps · Size band breakdowns", BLUE),
        ("Resilience", "Score histogram · Radar chart by tier · Score vs runway scatter", GREEN),
        ("Shock Sim", "Scenario A/B/C grouped bars · Runway drop histogram · Stress scatter", RED),
        ("Peer Bench", "Live ProPublica enrichment · Percentile bars · Top performers table", RGBColor(0x8b,0x5c,0xf6)),
        ("Org Explorer", "Full 134K org table · Filter by state/tier/size/outcome · Paginated", YELLOW),
    ]
    for i, (tab, desc, col) in enumerate(tabs):
        cx = 0.3 + i * 2.55
        add_rect(slide, cx, 1.3, 2.45, 0.48, col)
        add_textbox(slide, tab, cx + 0.1, 1.36, 2.25, 0.36,
                    font_size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        add_rect(slide, cx, 1.78, 2.45, 1.6, LIGHT_GRAY)
        add_textbox(slide, desc, cx + 0.1, 1.85, 2.26, 1.48,
                    font_size=11, color=DARK_GRAY, wrap=True)

    # Tech stack
    add_rect(slide, 0.3, 3.58, 12.73, 0.42, NAVY)
    add_textbox(slide, "Tech Stack:",
                0.5, 3.63, 1.5, 0.32, font_size=11, bold=True, color=WHITE)
    add_textbox(slide,
        "Python (pandas, xml.etree, numpy) · Chart.js 4.4 · D3.js + TopoJSON (choropleth maps) · "
        "ProPublica Nonprofit Explorer API · Served via Python http.server · No database required",
        2.1, 3.63, 10.7, 0.32, font_size=11, color=RGBColor(0xba, 0xcc, 0xe3))

    # Key capabilities
    add_rect(slide, 0.3, 4.1, 6.1, 3.2, LIGHT_GRAY)
    add_textbox(slide, "Key Dashboard Capabilities",
                0.5, 4.2, 5.7, 0.32, font_size=13, bold=True, color=NAVY)
    caps = [
        "Full 134,165 org dataset — no sampling for filters or tables",
        "US choropleth maps: avg score + % critical by state (all 50)",
        "Live ProPublica API: 990 history fetched on org selection",
        "Peer benchmarking: percentile rank, peer distribution, top 10",
        "Shock simulation: three scenario comparisons side-by-side",
        "Org Explorer: filter by tier, state, size, outcome simultaneously",
    ]
    bullet_list(slide, caps, 0.5, 4.58, 5.7, 2.65, size=12,
                color=DARK_GRAY, indent="▸  ")

    # How to open it
    add_rect(slide, 6.6, 4.1, 6.43, 3.2, RGBColor(0x17, 0x2a, 0x4a))
    add_textbox(slide, "How to Run",
                6.8, 4.2, 6.0, 0.32, font_size=13, bold=True, color=WHITE)
    run_steps = [
        "1.  cd nonprofit-resilience/outputs",
        "2.  Double-click launch_dashboard.bat",
        "    (starts Python http.server on port 8000)",
        "3.  Browser auto-opens dashboard.html",
        "4.  25 MB JSON loads in ~2 seconds",
        "5.  All charts rendered client-side — no internet required",
        "    (except ProPublica panel + map tiles)",
    ]
    bullet_list(slide, run_steps, 6.8, 4.58, 6.0, 2.65, size=12,
                color=WHITE, indent="")


def slide_12_conclusion(prs):
    """Conclusion & Recommendations"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, DARK_NAVY)
    add_rect(slide, 0, 0, 0.25, 7.5, BLUE)
    add_rect(slide, 0.25, 0, 13.08, 0.06, BLUE)

    section_tag(slide, "CONCLUSIONS & NEXT STEPS", 0.5, 0.2)
    add_textbox(slide, "From Data to Decisions",
                0.5, 0.55, 9.0, 0.8,
                font_size=36, bold=True, color=WHITE)
    add_textbox(slide, "What Fairlight Advisors can do with this framework — today",
                0.5, 1.3, 9.0, 0.4, font_size=15,
                color=RGBColor(0xba, 0xcc, 0xe3), italic=True)

    divider(slide, 1.8, BLUE, x=0.5, width=12.33)

    recs = [
        (BLUE, "Screen Grantees Objectively",
         "Apply resilience tiers and shock thresholds as a first-pass filter. "
         "Orgs in Yellow with high Scenario C runway are the sweet spot — "
         "resilient but not over-resourced."),
        (GREEN, "Find Your Hidden Gems",
         "193 high-efficiency orgs grow steadily on lean budgets. "
         "These are ideal multi-year grant candidates — "
         "impact per dollar already proven, capacity waiting to scale."),
        (YELLOW, "Flag the Mismatch Cohort",
         "42,201 Green/Yellow orgs collapse to Critical under Scenario C. "
         "Proactive outreach before a shock hits protects both the "
         "organizations and the advisor's portfolio."),
        (RED, "Benchmark Before Funding",
         "Peer benchmarking shows relative position within state × size group. "
         "Peer-lagging orgs may need capacity support; peer leaders "
         "deserve expedited funding consideration."),
    ]
    for i, (col, title, body) in enumerate(recs):
        cx = 0.5 + (i % 2) * 6.3
        ry = 2.05 + (i // 2) * 1.85
        add_rect(slide, cx, ry, 0.12, 1.5, col)
        add_textbox(slide, title, cx + 0.25, ry + 0.05, 5.8, 0.4,
                    font_size=15, bold=True, color=WHITE)
        add_textbox(slide, body, cx + 0.25, ry + 0.5, 5.8, 1.0,
                    font_size=12, color=RGBColor(0xba, 0xcc, 0xe3), wrap=True)

    # Bottom bar
    add_rect(slide, 0.25, 5.95, 13.08, 0.06, BLUE)
    add_rect(slide, 0.25, 6.05, 13.08, 1.45, RGBColor(0x17, 0x2a, 0x4a))
    add_textbox(slide, "Reproducibility & Extensibility:",
                0.5, 6.12, 3.5, 0.3, font_size=11, bold=True,
                color=RGBColor(0xba, 0xcc, 0xe3))
    add_textbox(slide,
        "All code is modular Python scripts — swap data source, adjust weights, "
        "add NTEE filtering, or extend to multi-year trend scoring with minimal changes. "
        "Dashboard is self-contained HTML + JSON, deployable to any web server in minutes.",
        0.5, 6.45, 12.0, 0.9, font_size=12, color=WHITE, wrap=True, italic=True)


# ─────────────────────────────────────────────────────────────────────────────
# Main
# ─────────────────────────────────────────────────────────────────────────────
def main():
    OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    prs = new_prs()

    builders = [
        slide_01_title,
        slide_02_problem,
        slide_03_data,
        slide_04_methodology,
        slide_05_peer_benchmarking,
        slide_06_resilience_model,
        slide_07_financial_insights,
        slide_08_shock_simulation,
        slide_09_geo_insights,
        slide_10_hidden_gems,
        slide_11_dashboard,
        slide_12_conclusion,
    ]
    for fn in builders:
        fn(prs)
        print(f"  Built: {fn.__name__}")

    prs.save(str(OUTPUT_PATH))
    print(f"\nSaved -> {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
