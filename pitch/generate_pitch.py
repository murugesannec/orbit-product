"""
Orbit — AI Lead Conversion Platform
Investor Pitch Deck · Seed Round 2026
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from lxml import etree

# ── Brand palette ──────────────────────────────────────────────────────────────
BG      = RGBColor(0x09, 0x0E, 0x1C)   # near-black navy
CARD    = RGBColor(0x11, 0x1C, 0x30)   # card background
CARD2   = RGBColor(0x16, 0x24, 0x3E)   # slightly lighter card
BORDER  = RGBColor(0x1E, 0x3A, 0x60)   # subtle border
BLUE    = RGBColor(0x3D, 0x8E, 0xF5)   # electric blue — primary accent
TEAL    = RGBColor(0x00, 0xC2, 0xCB)   # teal — secondary accent
ORANGE  = RGBColor(0xF4, 0xA2, 0x61)   # orange — highlight / revenue
PURPLE  = RGBColor(0x8B, 0x5C, 0xF6)   # purple — AI elements
GREEN   = RGBColor(0x10, 0xB9, 0x81)   # green — traction / positive
RED     = RGBColor(0xEF, 0x44, 0x44)   # red — problem
WHITE   = RGBColor(0xFF, 0xFF, 0xFF)
LTGRAY  = RGBColor(0xB8, 0xC4, 0xD0)   # muted body text
MIDGRAY = RGBColor(0x55, 0x6B, 0x82)   # very muted
LTBLUE  = RGBColor(0xD6, 0xE8, 0xFD)   # light blue for small text
LTPURP  = RGBColor(0xED, 0xE9, 0xFE)
LTTEAL  = RGBColor(0xCC, 0xF2, 0xF3)
LTORANGE= RGBColor(0xFE, 0xF0, 0xE4)

W = Inches(13.33)
H = Inches(7.5)


# ── Helpers ────────────────────────────────────────────────────────────────────

def new_prs():
    prs = Presentation()
    prs.slide_width  = W
    prs.slide_height = H
    return prs

def blank(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])

def fill_bg(slide, color=BG):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = color

def box(slide, x, y, w, h, fill=None, lc=None, lw=Pt(1), rounded=False):
    s = slide.shapes.add_shape(1, x, y, w, h)
    if fill:
        s.fill.solid(); s.fill.fore_color.rgb = fill
    else:
        s.fill.background()
    if lc:
        s.line.color.rgb = lc; s.line.width = lw
    else:
        s.line.fill.background()
    if rounded:
        sp = s.element
        pg = sp.find(qn('p:spPr')).find(qn('a:prstGeom'))
        if pg is not None:
            pg.attrib['prst'] = 'roundRect'
            al = pg.find(qn('a:avLst'))
            if al is None: al = etree.SubElement(pg, qn('a:avLst'))
            else: al.clear()
            gd = etree.SubElement(al, qn('a:gd'))
            gd.attrib['name'] = 'adj'; gd.attrib['fmla'] = 'val 5000'
    return s

def rbox(slide, x, y, w, h, fill=None, lc=None, lw=Pt(1)):
    return box(slide, x, y, w, h, fill=fill, lc=lc, lw=lw, rounded=True)

def t(slide, text, x, y, w, h, size=Pt(11), bold=False,
      color=WHITE, align=PP_ALIGN.LEFT, wrap=True):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame; tf.word_wrap = wrap
    p  = tf.paragraphs[0]; p.alignment = align
    r  = p.add_run()
    r.text = text; r.font.size = size
    r.font.bold = bold; r.font.color.rgb = color
    return tb

def c(slide, text, x, y, w, h, size=Pt(11), bold=False, color=WHITE):
    return t(slide, text, x, y, w, h, size=size, bold=bold,
             color=color, align=PP_ALIGN.CENTER)

def slide_num(slide, n):
    t(slide, str(n), W - Inches(0.55), H - Inches(0.35), Inches(0.4), Inches(0.28),
      size=Pt(9), color=MIDGRAY, align=PP_ALIGN.RIGHT)

def ah(slide, x1, y, x2, color=MIDGRAY, lw=Pt(1.5)):
    cn = slide.shapes.add_connector(1, x1, y, x2, y)
    cn.line.color.rgb = color; cn.line.width = lw

def glow_line(slide, x, y, w, color):
    box(slide, x, y, w, Pt(2.5), fill=color, lc=color)

def pill(slide, text, x, y, fill, color=WHITE):
    rbox(slide, x, y, Inches(1.5), Inches(0.3), fill=fill, lc=fill)
    c(slide, text, x, y + Inches(0.02), Inches(1.5), Inches(0.28),
      size=Pt(8), bold=True, color=color)


# ── Slide 1: Cover ─────────────────────────────────────────────────────────────

def s1_cover(prs):
    slide = blank(prs)
    fill_bg(slide)

    # Background grid texture (subtle lines)
    for i in range(0, 14):
        box(slide, Inches(i), 0, Pt(0.5), H,
            fill=RGBColor(0x12, 0x1F, 0x38), lc=RGBColor(0x12, 0x1F, 0x38))
    for j in range(0, 9):
        box(slide, 0, Inches(j), W, Pt(0.5),
            fill=RGBColor(0x12, 0x1F, 0x38), lc=RGBColor(0x12, 0x1F, 0x38))

    # Left glow strip
    box(slide, 0, 0, Inches(0.1), H, fill=BLUE, lc=BLUE)

    # Main headline — "Orbit"
    t(slide, "Orbit", Inches(0.7), Inches(1.5), Inches(7), Inches(1.6),
      size=Pt(96), bold=True, color=WHITE)

    # Edition sub-brand pill
    rbox(slide, Inches(0.72), Inches(3.1), Inches(2.2), Inches(0.38),
         fill=BLUE, lc=BLUE)
    t(slide, "  Edu Edition  ·  Starting with EdTech", Inches(0.74), Inches(3.14),
      Inches(2.2), Inches(0.32), size=Pt(9), bold=True, color=WHITE)

    # Tagline
    t(slide, "AI Lead Conversion Platform",
      Inches(0.7), Inches(3.65), Inches(8.5), Inches(0.55),
      size=Pt(22), bold=True, color=TEAL)

    # Sub-tagline
    t(slide, "For every high-touch B2C sales business — starting with training institutes,\nexpanding to real estate, healthcare, insurance, and beyond.",
      Inches(0.7), Inches(4.22), Inches(8.2), Inches(0.72),
      size=Pt(12), color=LTGRAY)

    # Divider
    glow_line(slide, Inches(0.7), Inches(5.05), Inches(4.2), BLUE)

    # Badges row
    rbox(slide, Inches(0.7), Inches(5.28), Inches(2.2), Inches(0.45),
         fill=BORDER, lc=BLUE, lw=Pt(1))
    c(slide, "SEED ROUND  ·  2026", Inches(0.7), Inches(5.31), Inches(2.2), Inches(0.38),
      size=Pt(9.5), bold=True, color=BLUE)

    rbox(slide, Inches(3.1), Inches(5.28), Inches(1.8), Inches(0.45),
         fill=BLUE, lc=BLUE)
    c(slide, "$ 500 K", Inches(3.1), Inches(5.31), Inches(1.8), Inches(0.38),
      size=Pt(11), bold=True, color=WHITE)

    # Right panel — platform editions preview
    px = Inches(9.2)
    rbox(slide, px, Inches(0.88), Inches(3.88), Inches(6.22),
         fill=CARD, lc=BORDER, lw=Pt(1))
    c(slide, "THE PLATFORM", px, Inches(1.0), Inches(3.88), Inches(0.28),
      size=Pt(7.5), bold=True, color=MIDGRAY)

    # AI Core block
    rbox(slide, px + Inches(0.18), Inches(1.38), Inches(3.52), Inches(0.88),
         fill=BLUE, lc=BLUE)
    c(slide, "AI CORE  (C-Orbit engine)", px + Inches(0.18), Inches(1.42), Inches(3.52), Inches(0.3),
      size=Pt(9), bold=True, color=WHITE)
    c(slide, "Lead scoring · Content gen · Call Intelligence · WhatsApp",
      px + Inches(0.18), Inches(1.7), Inches(3.52), Inches(0.48),
      size=Pt(8), color=RGBColor(0xC8, 0xDF, 0xFF))

    # Edition boxes
    editions = [
        ("Orbit Edu",    "Training\nInstitutes", "LIVE",    GREEN,  BLUE),
        ("Orbit Realty", "Real\nEstate",          "2027",    ORANGE, CARD2),
        ("Orbit Health", "Healthcare\nClinics",   "2027",    TEAL,   CARD2),
    ]
    ew = Inches(1.08)
    ex = px + Inches(0.18)
    for name, vertical, status, accent, fill_e in editions:
        rbox(slide, ex, Inches(2.45), ew, Inches(1.55), fill=fill_e, lc=accent, lw=Pt(1.2))
        glow_line(slide, ex, Inches(2.45), ew, accent)
        c(slide, name, ex, Inches(2.55), ew, Inches(0.32), size=Pt(8), bold=True, color=accent)
        c(slide, vertical, ex, Inches(2.88), ew, Inches(0.45), size=Pt(8), color=LTGRAY)
        rbox(slide, ex + Inches(0.08), Inches(3.72), ew - Inches(0.16), Inches(0.22),
             fill=accent, lc=accent)
        c(slide, status, ex + Inches(0.08), Inches(3.73), ew - Inches(0.16), Inches(0.2),
          size=Pt(7), bold=True, color=WHITE)
        ex += ew + Inches(0.18)

    # Expansion hint
    c(slide, "+ Insure · Auto · Events  →  2028+",
      px + Inches(0.18), Inches(4.12), Inches(3.52), Inches(0.28),
      size=Pt(8), color=MIDGRAY)

    # AI features list
    features = [
        ("Lead Scoring",    "HOT / WARM / COLD  ·  ONNX model",    BLUE),
        ("Content Engine",  "WhatsApp · Email · Call Script · SMS", TEAL),
        ("Call Intelligence","Whisper + GPT-4o coaching",           PURPLE),
        ("Dashboard",       "Pipeline · KPIs · AI forecasts",       ORANGE),
    ]
    fy = Inches(4.55)
    for icon_title, detail, accent in features:
        rbox(slide, px + Inches(0.18), fy, Inches(3.52), Inches(0.6),
             fill=CARD2, lc=BORDER, lw=Pt(0.6))
        box(slide, px + Inches(0.18), fy, Inches(0.06), Inches(0.6),
            fill=accent, lc=accent)
        t(slide, icon_title, px + Inches(0.32), fy + Inches(0.06),
          Inches(3.3), Inches(0.28), size=Pt(9), bold=True, color=WHITE)
        t(slide, detail, px + Inches(0.32), fy + Inches(0.32),
          Inches(3.3), Inches(0.24), size=Pt(8), color=LTGRAY)
        fy += Inches(0.68)

    # Footer
    t(slide, "murugesannec@gmail.com  ·  Confidential", Inches(0.7), Inches(7.1),
      Inches(6), Inches(0.3), size=Pt(8.5), color=MIDGRAY)


# ── Slide 2: The Problem ───────────────────────────────────────────────────────

def s2_problem(prs):
    slide = blank(prs)
    fill_bg(slide)
    slide_num(slide, 2)

    # Header
    box(slide, 0, 0, W, Inches(1.05), fill=RGBColor(0x0D, 0x17, 0x2A), lc=BG)
    box(slide, 0, 0, Inches(0.1), Inches(1.05), fill=RED, lc=RED)
    t(slide, "The Problem", Inches(0.25), Inches(0.1), Inches(8), Inches(0.52),
      size=Pt(28), bold=True, color=WHITE)
    t(slide, "50,000+ training institutes in India are running on Excel, WhatsApp, and manual chaos",
      Inches(0.25), Inches(0.62), Inches(11), Inches(0.38),
      size=Pt(13), color=LTGRAY)

    # 3 big stat cards
    stats = [
        ("40%", "of leads never get\na follow-up call", "Manual tracking fails. Hot leads go cold in 24 hours.", RED),
        ("3 hrs", "wasted daily per rep\non WhatsApp copy-paste", "Counsellors manually write the same messages\nhundreds of times a week.", ORANGE),
        ("₹5L+", "lost annually per institute\nto leakage & drop-offs", "No visibility into which students are at risk\nof dropping out before fees are collected.", PURPLE),
    ]
    sw = Inches(3.85)
    sx = Inches(0.3)
    for stat, headline, detail, accent in stats:
        rbox(slide, sx, Inches(1.25), sw, Inches(3.8),
             fill=CARD, lc=accent, lw=Pt(1.5))
        glow_line(slide, sx, Inches(1.25), sw, accent)
        c(slide, stat, sx, Inches(1.55), sw, Inches(1.3),
          size=Pt(68), bold=True, color=accent)
        c(slide, headline, sx, Inches(2.88), sw, Inches(0.7),
          size=Pt(14), bold=True, color=WHITE)
        c(slide, detail, sx, Inches(3.65), sw, Inches(1.3),
          size=Pt(10), color=LTGRAY)
        sx += sw + Inches(0.27)

    # Current state banner
    rbox(slide, Inches(0.3), Inches(5.28), W - Inches(0.6), Inches(0.72),
         fill=RGBColor(0x1A, 0x10, 0x10), lc=RED, lw=Pt(1))
    t(slide, "Current state for most institutes: ",
      Inches(0.55), Inches(5.37), Inches(2.8), Inches(0.45),
      size=Pt(11), bold=True, color=RED)
    t(slide, "WhatsApp groups  ·  Excel lead sheets  ·  Manual fee tracking  ·  No analytics  ·  No AI  ·  No single system",
      Inches(3.3), Inches(5.37), Inches(9.5), Inches(0.45),
      size=Pt(11), color=LTGRAY)

    # Quote
    rbox(slide, Inches(0.3), Inches(6.12), W - Inches(0.6), Inches(0.62),
         fill=CARD, lc=BORDER)
    t(slide, '"We were losing leads every day and had no idea — we only found out when the student joined a competitor."',
      Inches(0.55), Inches(6.2), W - Inches(1.0), Inches(0.48),
      size=Pt(10.5), color=LTGRAY)
    t(slide, "— Head of Sales, Credo Systems (Design Partner)",
      Inches(0.55), Inches(6.55), W - Inches(1.0), Inches(0.3),
      size=Pt(9), color=MIDGRAY)


# ── Slide 3: The Solution ─────────────────────────────────────────────────────

def s3_solution(prs):
    slide = blank(prs)
    fill_bg(slide)
    slide_num(slide, 3)

    box(slide, 0, 0, W, Inches(1.05), fill=RGBColor(0x0A, 0x18, 0x30), lc=BG)
    box(slide, 0, 0, Inches(0.1), Inches(1.05), fill=BLUE, lc=BLUE)
    t(slide, "The Solution", Inches(0.25), Inches(0.1), Inches(5), Inches(0.52),
      size=Pt(28), bold=True, color=WHITE)
    t(slide, "One AI platform, multiple verticals — starting with training institutes",
      Inches(0.25), Inches(0.62), Inches(11), Inches(0.38),
      size=Pt(13), color=LTGRAY)

    # Central product identity
    rbox(slide, Inches(0.3), Inches(1.15), Inches(5.2), Inches(1.3),
         fill=BLUE, lc=BLUE)
    t(slide, "Orbit", Inches(0.55), Inches(1.22), Inches(4.5), Inches(0.8),
      size=Pt(44), bold=True, color=WHITE)
    t(slide, "The AI Lead Conversion Platform",
      Inches(0.55), Inches(2.0), Inches(5.0), Inches(0.38),
      size=Pt(11), color=RGBColor(0xC8, 0xDF, 0xFD))

    # 3 pillars
    pillars = [
        ("SMART CRM", "Leads · Students · Batches\nTrainers · Finance · Reports", BLUE,
         "Replace Excel + manual tracking\nwith a single source of truth"),
        ("AI OUTREACH", "Lead scoring · Content engine\nWhatsApp · Email · Call scripts", TEAL,
         "AI writes the right message,\nfor the right lead, at the right time"),
        ("PLACEMENT ENGINE", "Readiness · Jobs · Interviews\nOutcomes · Alumni", PURPLE,
         "Track every student from\nenrollment to first job"),
    ]
    px = Inches(0.3)
    pw = Inches(4.2)
    for i, (title_p, feat, accent, desc) in enumerate(pillars):
        py = Inches(2.62)
        rbox(slide, px, py, pw, Inches(3.95), fill=CARD, lc=accent, lw=Pt(1.5))
        glow_line(slide, px, py, pw, accent)
        rbox(slide, px + Inches(0.15), py + Inches(0.2), pw - Inches(0.3), Inches(0.35),
             fill=accent, lc=accent)
        c(slide, title_p, px + Inches(0.15), py + Inches(0.22), pw - Inches(0.3), Inches(0.32),
          size=Pt(9), bold=True, color=WHITE)
        t(slide, feat, px + Inches(0.2), py + Inches(0.68), pw - Inches(0.35), Inches(0.85),
          size=Pt(10.5), bold=True, color=WHITE)
        t(slide, desc, px + Inches(0.2), py + Inches(1.6), pw - Inches(0.35), Inches(0.75),
          size=Pt(10), color=LTGRAY)

        # Bottom "who benefits" tag
        rbox(slide, px + Inches(0.15), py + Inches(3.42), pw - Inches(0.3), Inches(0.38),
             fill=CARD2, lc=BORDER)
        labels = [
          ["Sales Rep", "Ops Manager", "Director"],
          ["Sales Rep", "Counsellor", "Director"],
          ["Trainer", "Placement Officer", "Student"],
        ]
        lx = px + Inches(0.22)
        for lb in labels[i]:
            rbox(slide, lx, py + Inches(3.46), Inches(1.08), Inches(0.24),
                 fill=accent, lc=accent)
            c(slide, lb, lx, py + Inches(3.47), Inches(1.08), Inches(0.22),
              size=Pt(7), bold=True, color=WHITE)
            lx += Inches(1.16)
        px += pw + Inches(0.2)


# ── Slide 3b: Platform Architecture ──────────────────────────────────────────

def s3b_platform(prs):
    slide = blank(prs)
    fill_bg(slide)

    box(slide, 0, 0, W, Inches(1.05), fill=RGBColor(0x0A, 0x18, 0x30), lc=BG)
    box(slide, 0, 0, Inches(0.1), Inches(1.05), fill=BLUE, lc=BLUE)
    t(slide, "Platform Architecture", Inches(0.25), Inches(0.1), Inches(7), Inches(0.52),
      size=Pt(28), bold=True, color=WHITE)
    t(slide, "One AI engine. Multiple vertical editions. Compounding data moat.",
      Inches(0.25), Inches(0.62), Inches(11), Inches(0.38),
      size=Pt(13), color=LTGRAY)

    # Orbit brand — top center
    rbox(slide, Inches(4.3), Inches(1.18), Inches(4.9), Inches(0.8),
         fill=BLUE, lc=BLUE)
    c(slide, "ORBIT  — AI Lead Conversion Platform", Inches(4.3), Inches(1.24),
      Inches(4.9), Inches(0.62), size=Pt(14), bold=True, color=WHITE)

    # C-Orbit AI engine block
    rbox(slide, Inches(4.6), Inches(2.18), Inches(4.3), Inches(1.9),
         fill=RGBColor(0x0A, 0x22, 0x3A), lc=TEAL, lw=Pt(2))
    glow_line(slide, Inches(4.6), Inches(2.18), Inches(4.3), TEAL)
    c(slide, "C-Orbit  AI Engine", Inches(4.6), Inches(2.28), Inches(4.3), Inches(0.38),
      size=Pt(12), bold=True, color=TEAL)
    ai_items = ["Lead Scoring (ONNX)", "Content Engine (GPT-4o)", "Call Intelligence (Whisper)", "WhatsApp Automation"]
    aiy = Inches(2.72)
    for ai in ai_items:
        t(slide, f"  ·  {ai}", Inches(4.75), aiy, Inches(4.0), Inches(0.28),
          size=Pt(9), color=LTGRAY)
        aiy += Inches(0.28)

    # Vertical edition boxes
    editions = [
        ("Orbit Edu", "Training Institutes", "LIVE · Credo anchor", GREEN),
        ("Orbit Realty", "Real Estate Agencies", "Q1 2027", ORANGE),
        ("Orbit Health", "Clinics & Hospitals", "Q3 2027", TEAL),
        ("Orbit Insure", "Insurance Advisors", "2028", PURPLE),
    ]
    ex = Inches(0.3)
    ew = Inches(3.1)
    for i, (name_e, desc_e, eta, accent) in enumerate(editions):
        ey = Inches(1.18) + i * Inches(1.52)
        rbox(slide, ex, ey, ew, Inches(1.35), fill=CARD, lc=accent, lw=Pt(1.5))
        glow_line(slide, ex, ey, ew, accent)
        t(slide, name_e, ex + Inches(0.18), ey + Inches(0.12), ew - Inches(0.3), Inches(0.35),
          size=Pt(13), bold=True, color=WHITE)
        t(slide, desc_e, ex + Inches(0.18), ey + Inches(0.5), ew - Inches(0.3), Inches(0.3),
          size=Pt(9.5), color=LTGRAY)
        rbox(slide, ex + Inches(0.18), ey + Inches(0.88), ew - Inches(0.36), Inches(0.28),
             fill=accent, lc=accent)
        c(slide, eta, ex + Inches(0.18), ey + Inches(0.9), ew - Inches(0.36), Inches(0.24),
          size=Pt(8), bold=True, color=WHITE)

    # Arrows from Orbit brand → editions + engine
    box(slide, Inches(3.4), Inches(1.56), Inches(0.9), Pt(1.5), fill=BORDER, lc=BORDER)

    # Bottom note — expansion hint
    rbox(slide, Inches(0.3), Inches(7.08), W - Inches(0.6), Inches(0.4),
         fill=CARD2, lc=BORDER)
    c(slide, "Expansion pipeline: Orbit Auto  ·  Orbit Events  ·  Orbit Finance  — same AI, new verticals",
      Inches(0.3), Inches(7.12), W - Inches(0.6), Inches(0.32),
      size=Pt(9.5), color=MIDGRAY)


# ── Slide 4: How It Works ──────────────────────────────────────────────────────

def s4_how(prs):
    slide = blank(prs)
    fill_bg(slide)
    slide_num(slide, 4)

    box(slide, 0, 0, W, Inches(1.05), fill=RGBColor(0x0A, 0x18, 0x30), lc=BG)
    box(slide, 0, 0, Inches(0.1), Inches(1.05), fill=TEAL, lc=TEAL)
    t(slide, "How It Works", Inches(0.25), Inches(0.1), Inches(6), Inches(0.52),
      size=Pt(28), bold=True, color=WHITE)
    t(slide, "From raw lead to enrolled student — automated end-to-end",
      Inches(0.25), Inches(0.62), Inches(11), Inches(0.38),
      size=Pt(13), color=LTGRAY)

    steps = [
        ("01", "CAPTURE", "Leads flow in from website, WhatsApp, social media, phone calls, walk-ins.\nAll sources, one place. Auto-dedup.", BLUE,
         ["Website form", "WhatsApp", "Social media", "Walk-in", "Referral"]),
        ("02", "AI QUALIFIES", "AI scores every lead 0–100. Auto-categorises HOT / WARM / COLD.\nRep sees their top 10 leads for today — not a list of 500.", TEAL,
         ["ONNX scoring", "GPT-4o analysis", "Priority queue", "Context history"]),
        ("03", "AI ENGAGES", "One click — AI generates the perfect WhatsApp message, email, or call script tailored to this exact lead's profile and history.", ORANGE,
         ["WhatsApp send", "Email draft", "Call script", "SMS template"]),
        ("04", "ENROL & TRACK", "Lead converts. Batch assigned. Attendance tracked. Fees collected. Certificate generated. Placed.", PURPLE,
         ["Batch mgmt", "Attendance", "Certificates", "Placement"]),
    ]

    sw = Inches(3.0)
    sx = Inches(0.22)
    gap = Inches(0.14)

    for i, (num, title_s, desc, accent, tags) in enumerate(steps):
        rbox(slide, sx, Inches(1.18), sw, Inches(5.52), fill=CARD, lc=accent, lw=Pt(1.5))
        # Step number
        rbox(slide, sx + Inches(0.18), Inches(1.38), Inches(0.55), Inches(0.55),
             fill=accent, lc=accent)
        c(slide, num, sx + Inches(0.18), Inches(1.4), Inches(0.55), Inches(0.5),
          size=Pt(12), bold=True, color=WHITE)
        # Title
        t(slide, title_s, sx + Inches(0.82), Inches(1.38), sw - Inches(0.95), Inches(0.55),
          size=Pt(15), bold=True, color=accent)
        # Divider
        glow_line(slide, sx + Inches(0.18), Inches(2.02), sw - Inches(0.32), accent)
        # Description
        t(slide, desc, sx + Inches(0.18), Inches(2.15), sw - Inches(0.32), Inches(1.25),
          size=Pt(9.5), color=LTGRAY)
        # Tags
        ty = Inches(3.52)
        for tag_txt in tags:
            rbox(slide, sx + Inches(0.18), ty, sw - Inches(0.32), Inches(0.32),
                 fill=CARD2, lc=BORDER)
            t(slide, f"  ·  {tag_txt}", sx + Inches(0.22), ty + Inches(0.04),
              sw - Inches(0.38), Inches(0.26), size=Pt(9), color=LTGRAY)
            ty += Inches(0.38)

        # Arrow between steps
        if i < 3:
            c(slide, "→", sx + sw + gap/2 - Inches(0.1), Inches(3.6), Inches(0.2), Inches(0.4),
              size=Pt(18), bold=True, color=accent)

        sx += sw + gap

    # Bottom tagline
    rbox(slide, Inches(0.22), Inches(6.88), W - Inches(0.44), Inches(0.42),
         fill=CARD2, lc=BLUE, lw=Pt(1))
    c(slide, "Built on: Angular 16  ·  Node.js/Express  ·  MySQL  ·  OpenAI GPT-4o  ·  ONNX Runtime  ·  WhatsApp Business API",
      Inches(0.22), Inches(6.92), W - Inches(0.44), Inches(0.35),
      size=Pt(9), color=MIDGRAY)


# ── Slide 5: AI Differentiators ───────────────────────────────────────────────

def s5_ai(prs):
    slide = blank(prs)
    fill_bg(slide)
    slide_num(slide, 5)

    box(slide, 0, 0, W, Inches(1.05), fill=RGBColor(0x0A, 0x18, 0x30), lc=BG)
    box(slide, 0, 0, Inches(0.1), Inches(1.05), fill=PURPLE, lc=PURPLE)
    t(slide, "AI Differentiators", Inches(0.25), Inches(0.1), Inches(7), Inches(0.52),
      size=Pt(28), bold=True, color=WHITE)
    t(slide, "Three AI capabilities that no competitor in this space has built",
      Inches(0.25), Inches(0.62), Inches(11), Inches(0.38),
      size=Pt(13), color=LTGRAY)

    ais = [
        {
            "num": "01", "title": "Lead Intelligence Engine",
            "status": "LIVE", "status_col": GREEN,
            "headline": "Know which 20 leads to call today — out of 500",
            "how": "ONNX ML model scores every lead 0–100 based on behaviour, source, course interest, and engagement history. GPT-4o categorises intent as HOT / WARM / COLD with reasoning. Sales rep opens the app and sees a prioritised action list — not a spreadsheet.",
            "impact": "+35% more leads contacted daily\n(reps stop wasting time on cold leads)",
            "tech": "ONNX Runtime · GPT-4o · MySQL",
            "accent": BLUE,
        },
        {
            "num": "02", "title": "AI Content Engine",
            "status": "LIVE", "status_col": GREEN,
            "headline": "One click → the exact WhatsApp message, email, or call script",
            "how": "Context-aware generation using lead history, course interest, last conversation, and engagement level. Supports 5 output types: WHATSAPP · EMAIL · CALL_SCRIPT · SMS · GENERAL. Feedback loop — agents rate content, system learns what converts.",
            "impact": "3 hrs/day saved per rep\nPersonalised outreach vs. copy-paste",
            "tech": "GPT-4o · WhatsApp Business API",
            "accent": TEAL,
        },
        {
            "num": "03", "title": "Call Intelligence",
            "status": "ROADMAP", "status_col": ORANGE,
            "headline": "AI listens to every sales call and coaches the rep afterwards",
            "how": "Whisper STT transcribes every call recording from MS Teams or uploaded audio. GPT-4o analyses: what worked, missed objections, talk-time ratio, next steps missed. Coaching card generated per call. Manager dashboard shows rep performance trends.",
            "impact": "The original core differentiator —\nno ed-tech CRM has this today",
            "tech": "OpenAI Whisper · GPT-4o · Python FastAPI",
            "accent": PURPLE,
        },
    ]

    aw = Inches(4.1)
    ax = Inches(0.22)
    gap = Inches(0.22)

    for ai in ais:
        accent = ai["accent"]
        rbox(slide, ax, Inches(1.18), aw, Inches(5.88), fill=CARD, lc=accent, lw=Pt(1.5))
        glow_line(slide, ax, Inches(1.18), aw, accent)

        # Number + status
        rbox(slide, ax + Inches(0.18), Inches(1.38), Inches(0.5), Inches(0.5),
             fill=accent, lc=accent)
        c(slide, ai["num"], ax + Inches(0.18), Inches(1.4),
          Inches(0.5), Inches(0.45), size=Pt(11), bold=True, color=WHITE)
        rbox(slide, ax + aw - Inches(1.25), Inches(1.45), Inches(1.1), Inches(0.28),
             fill=ai["status_col"], lc=ai["status_col"])
        c(slide, ai["status"], ax + aw - Inches(1.25), Inches(1.47),
          Inches(1.1), Inches(0.25), size=Pt(8), bold=True, color=WHITE)

        # Title
        t(slide, ai["title"], ax + Inches(0.78), Inches(1.4), aw - Inches(0.9), Inches(0.45),
          size=Pt(13), bold=True, color=accent)

        # Headline
        rbox(slide, ax + Inches(0.18), Inches(1.98), aw - Inches(0.32), Inches(0.5),
             fill=CARD2, lc=BORDER)
        t(slide, f'"{ai["headline"]}"', ax + Inches(0.28), Inches(2.02),
          aw - Inches(0.48), Inches(0.45), size=Pt(10), color=WHITE)

        # How it works
        t(slide, "How it works:", ax + Inches(0.18), Inches(2.6), aw - Inches(0.32), Inches(0.28),
          size=Pt(8.5), bold=True, color=accent)
        t(slide, ai["how"], ax + Inches(0.18), Inches(2.9), aw - Inches(0.32), Inches(1.5),
          size=Pt(8.5), color=LTGRAY)

        # Impact
        rbox(slide, ax + Inches(0.18), Inches(4.52), aw - Inches(0.32), Inches(0.68),
             fill=CARD2, lc=accent, lw=Pt(0.8))
        t(slide, "Business impact:", ax + Inches(0.28), Inches(4.56),
          aw - Inches(0.42), Inches(0.22), size=Pt(8), bold=True, color=accent)
        t(slide, ai["impact"], ax + Inches(0.28), Inches(4.76),
          aw - Inches(0.42), Inches(0.38), size=Pt(8.5), color=WHITE)

        # Tech
        rbox(slide, ax + Inches(0.18), Inches(5.35), aw - Inches(0.32), Inches(0.32),
             fill=BG, lc=BORDER)
        t(slide, f"Tech: {ai['tech']}", ax + Inches(0.28), Inches(5.38),
          aw - Inches(0.42), Inches(0.26), size=Pt(8), color=MIDGRAY)

        ax += aw + gap


# ── Slide 6: Traction ─────────────────────────────────────────────────────────

def s6_traction(prs):
    slide = blank(prs)
    fill_bg(slide)
    slide_num(slide, 6)

    box(slide, 0, 0, W, Inches(1.05), fill=RGBColor(0x06, 0x1A, 0x10), lc=BG)
    box(slide, 0, 0, Inches(0.1), Inches(1.05), fill=GREEN, lc=GREEN)
    t(slide, "Traction", Inches(0.25), Inches(0.1), Inches(5), Inches(0.52),
      size=Pt(28), bold=True, color=WHITE)
    t(slide, "Live with our anchor design partner — not a demo, not a prototype",
      Inches(0.25), Inches(0.62), Inches(11), Inches(0.38),
      size=Pt(13), color=LTGRAY)

    # Anchor customer block
    rbox(slide, Inches(0.3), Inches(1.18), Inches(5.8), Inches(5.62),
         fill=CARD, lc=GREEN, lw=Pt(2))
    glow_line(slide, Inches(0.3), Inches(1.18), Inches(5.8), GREEN)

    rbox(slide, Inches(0.5), Inches(1.38), Inches(5.4), Inches(0.62),
         fill=RGBColor(0x06, 0x2A, 0x18), lc=GREEN, lw=Pt(1))
    c(slide, "ANCHOR CUSTOMER  —  DESIGN PARTNER", Inches(0.5), Inches(1.42),
      Inches(5.4), Inches(0.52), size=Pt(9), bold=True, color=GREEN)

    t(slide, "Credo Systems", Inches(0.5), Inches(2.18), Inches(5.4), Inches(0.62),
      size=Pt(36), bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    t(slide, "IT Training Institute  ·  Chennai  ·  Active since Day 1",
      Inches(0.5), Inches(2.82), Inches(5.4), Inches(0.32),
      size=Pt(11), color=LTGRAY, align=PP_ALIGN.CENTER)

    # What they use
    t(slide, "What they run on Orbit today:",
      Inches(0.5), Inches(3.32), Inches(5.4), Inches(0.3),
      size=Pt(10), bold=True, color=GREEN, align=PP_ALIGN.CENTER)

    used = ["Lead Management + AI scoring", "AI content generation (WhatsApp, Email, Call Script)",
            "Batch & Trainer management", "Zoho Books integration for finance",
            "MS Teams → Google Drive recording pipeline", "Sales & operational reports"]
    uy = Inches(3.72)
    for u in used:
        t(slide, f"  ✓  {u}", Inches(0.6), uy, Inches(5.2), Inches(0.3),
          size=Pt(9.5), color=LTGRAY)
        uy += Inches(0.32)

    # Metrics
    metrics = [
        ("14", "API modules\ndeployed", BLUE),
        ("12", "Angular\nfeature modules", TEAL),
        ("16", "Database\ntables live", ORANGE),
        ("3", "AI models\nrunning", PURPLE),
        ("4", "external\nintegrations", GREEN),
    ]
    mx = Inches(6.35)
    mw = Inches(2.1)
    my = Inches(1.18)
    for i, (num, label_m, accent) in enumerate(metrics):
        if i < 3:
            cx_m = mx + (i % 3) * (mw + Inches(0.18))
            cy_m = my
        else:
            cx_m = mx + (i - 3) * (mw + Inches(0.18)) + Inches(1.14)
            cy_m = my + Inches(1.88)
        rbox(slide, cx_m, cy_m, mw, Inches(1.62), fill=CARD, lc=accent, lw=Pt(1.5))
        glow_line(slide, cx_m, cy_m, mw, accent)
        c(slide, num, cx_m, cy_m + Inches(0.18), mw, Inches(0.9),
          size=Pt(52), bold=True, color=accent)
        c(slide, label_m, cx_m, cy_m + Inches(1.08), mw, Inches(0.48),
          size=Pt(9), color=LTGRAY)

    # What's next for Credo
    rbox(slide, Inches(6.35), Inches(5.0), Inches(6.75), Inches(1.75),
         fill=CARD2, lc=BORDER, lw=Pt(1))
    t(slide, "Phase 0 underway with Credo:", Inches(6.55), Inches(5.12),
      Inches(6.5), Inches(0.3), size=Pt(10), bold=True, color=WHITE)
    next_items = [
        "WhatsApp Business API — one-click send from lead card",
        "Attendance + Certificate generation modules",
        "GPT-4o upgrade + AI Next Best Action",
    ]
    ny = Inches(5.48)
    for ni in next_items:
        t(slide, f"  →  {ni}", Inches(6.55), ny, Inches(6.4), Inches(0.28),
          size=Pt(9.5), color=LTGRAY)
        ny += Inches(0.3)


# ── Slide 7: Market Opportunity ───────────────────────────────────────────────

def s7_market(prs):
    slide = blank(prs)
    fill_bg(slide)
    slide_num(slide, 7)

    box(slide, 0, 0, W, Inches(1.05), fill=RGBColor(0x0A, 0x18, 0x30), lc=BG)
    box(slide, 0, 0, Inches(0.1), Inches(1.05), fill=ORANGE, lc=ORANGE)
    t(slide, "Market Opportunity", Inches(0.25), Inches(0.1), Inches(7), Inches(0.52),
      size=Pt(28), bold=True, color=WHITE)
    t(slide, "Every high-touch B2C sales business runs on WhatsApp + Excel. We're changing that.",
      Inches(0.25), Inches(0.62), Inches(11), Inches(0.38),
      size=Pt(13), color=LTGRAY)

    # Left side — market context
    lx = Inches(0.3)
    lw = Inches(5.6)

    context = [
        ("80,000+", "Training institutes\nacross India", ORANGE),
        ("₹1,200 Cr+", "Annual revenue of the\nprivate training institute sector", BLUE),
        ("< 5%", "Have any CRM or\nops software today", RED),
        ("$50/month", "What they'd pay for\na tool that works", GREEN),
    ]
    cy_m = Inches(1.22)
    cw = (lw - Inches(0.3)) / 2
    for i, (num, label_c, accent) in enumerate(context):
        cx_m2 = lx + (i % 2) * (cw + Inches(0.2))
        cy_m2 = cy_m + (i // 2) * Inches(2.05)
        rbox(slide, cx_m2, cy_m2, cw, Inches(1.82), fill=CARD, lc=accent, lw=Pt(1.5))
        glow_line(slide, cx_m2, cy_m2, cw, accent)
        c(slide, num, cx_m2, cy_m2 + Inches(0.15), cw, Inches(0.88),
          size=Pt(38), bold=True, color=accent)
        c(slide, label_c, cx_m2, cy_m2 + Inches(1.05), cw, Inches(0.65),
          size=Pt(10), color=LTGRAY)

    # Right side — TAM/SAM/SOM
    rx = Inches(6.2)
    rw = W - rx - Inches(0.3)

    t(slide, "MARKET SIZING", rx, Inches(1.22), rw, Inches(0.32),
      size=Pt(10), bold=True, color=MIDGRAY)

    segments = [
        ("TAM", "Total Addressable Market", "$57M / year", "80,000 institutes × $720 avg ACV", LTGRAY,   Inches(3.8)),
        ("SAM", "Serviceable Addressable Market", "$14M / year", "20,000 institutes with 50+ students", BLUE, Inches(2.8)),
        ("SOM", "3-Year Target", "$1.5M ARR", "500 institutes by 2029", GREEN, Inches(1.8)),
    ]
    sy = Inches(1.72)
    for seg, desc_s, size_s, note_s, accent, sw in segments:
        rbox(slide, rx, sy, sw, Inches(1.22), fill=CARD, lc=accent, lw=Pt(1.5))
        rbox(slide, rx, sy, Inches(0.72), Inches(1.22), fill=accent, lc=accent)
        c(slide, seg, rx, sy + Inches(0.22), Inches(0.72), Inches(0.7),
          size=Pt(14), bold=True, color=WHITE)
        t(slide, desc_s, rx + Inches(0.84), sy + Inches(0.1), sw - Inches(0.95), Inches(0.28),
          size=Pt(9), color=LTGRAY)
        t(slide, size_s, rx + Inches(0.84), sy + Inches(0.38), sw - Inches(0.95), Inches(0.45),
          size=Pt(20), bold=True, color=WHITE)
        t(slide, note_s, rx + Inches(0.84), sy + Inches(0.86), sw - Inches(0.95), Inches(0.28),
          size=Pt(8), color=MIDGRAY)
        sy += Inches(1.38)

    # India map note
    rbox(slide, rx, Inches(6.0), rw, Inches(0.68), fill=CARD2, lc=BORDER)
    t(slide, "Focus: India (Phase 1)  ·  Southeast Asia expansion in Year 3  ·  Comparable markets: Indonesia, Bangladesh, Vietnam",
      rx + Inches(0.18), Inches(6.08), rw - Inches(0.3), Inches(0.52),
      size=Pt(9.5), color=LTGRAY)


# ── Slide 8: Business Model ───────────────────────────────────────────────────

def s8_bizmodel(prs):
    slide = blank(prs)
    fill_bg(slide)
    slide_num(slide, 8)

    box(slide, 0, 0, W, Inches(1.05), fill=RGBColor(0x0A, 0x18, 0x30), lc=BG)
    box(slide, 0, 0, Inches(0.1), Inches(1.05), fill=GREEN, lc=GREEN)
    t(slide, "Business Model", Inches(0.25), Inches(0.1), Inches(6), Inches(0.52),
      size=Pt(28), bold=True, color=WHITE)
    t(slide, "SaaS subscription — per institute, monthly billing, annual discounts available",
      Inches(0.25), Inches(0.62), Inches(11), Inches(0.38),
      size=Pt(13), color=LTGRAY)

    tiers = [
        {
            "name": "STARTER", "price": "₹2,499", "period": "/month",
            "target": "Small institutes  ·  < 200 leads/month",
            "accent": BLUE, "highlight": False,
            "features": [
                "✓  Lead management (CRM)",
                "✓  Batch & student tracking",
                "✓  Basic dashboard & reports",
                "✓  Up to 3 users",
                "✗  AI features",
                "✗  WhatsApp integration",
                "✗  Call Intelligence",
            ],
        },
        {
            "name": "GROWTH", "price": "₹7,499", "period": "/month",
            "target": "Active institutes  ·  200–2,000 leads/month",
            "accent": TEAL, "highlight": True,
            "features": [
                "✓  Everything in Starter",
                "✓  AI lead scoring + categorisation",
                "✓  AI content generation (all types)",
                "✓  WhatsApp Business API",
                "✓  Attendance + certificates",
                "✓  Up to 10 users",
                "✗  Call Intelligence",
            ],
        },
        {
            "name": "PRO", "price": "₹18,999", "period": "/month",
            "target": "Large institutes  ·  Unlimited leads",
            "accent": PURPLE, "highlight": False,
            "features": [
                "✓  Everything in Growth",
                "✓  Call Intelligence (Whisper + GPT-4o)",
                "✓  Placement management module",
                "✓  Advanced AI analytics",
                "✓  Unlimited users",
                "✓  Priority support",
                "✓  White-label option",
            ],
        },
    ]

    tw = Inches(3.92)
    tx = Inches(0.28)
    gap_t = Inches(0.22)

    for tier in tiers:
        accent = tier["accent"]
        is_hl  = tier["highlight"]

        bg_c = CARD2 if is_hl else CARD
        lw_t = Pt(2) if is_hl else Pt(1.2)

        rbox(slide, tx, Inches(1.18), tw, Inches(5.78), fill=bg_c, lc=accent, lw=lw_t)
        glow_line(slide, tx, Inches(1.18), tw, accent)

        if is_hl:
            rbox(slide, tx + tw/2 - Inches(0.8), Inches(1.12), Inches(1.6), Inches(0.28),
                 fill=accent, lc=accent)
            c(slide, "MOST POPULAR", tx + tw/2 - Inches(0.8), Inches(1.14), Inches(1.6), Inches(0.24),
              size=Pt(7.5), bold=True, color=WHITE)

        c(slide, tier["name"], tx, Inches(1.35), tw, Inches(0.35),
          size=Pt(11), bold=True, color=accent)
        c(slide, tier["price"], tx, Inches(1.72), tw, Inches(0.75),
          size=Pt(42), bold=True, color=WHITE)
        c(slide, tier["period"], tx, Inches(2.45), tw, Inches(0.28),
          size=Pt(11), color=LTGRAY)
        c(slide, tier["target"], tx, Inches(2.75), tw, Inches(0.38),
          size=Pt(9), color=MIDGRAY)

        glow_line(slide, tx + Inches(0.22), Inches(3.2), tw - Inches(0.44), BORDER)

        fy = Inches(3.35)
        for feat in tier["features"]:
            col_f = WHITE if feat.startswith("✓") else MIDGRAY
            t(slide, feat, tx + Inches(0.22), fy, tw - Inches(0.38), Inches(0.3),
              size=Pt(9.5), color=col_f)
            fy += Inches(0.33)

        tx += tw + gap_t

    # Revenue model note
    rbox(slide, Inches(0.28), Inches(7.1), W - Inches(0.56), Inches(0.35),
         fill=CARD, lc=BORDER)
    c(slide, "Revenue model: Monthly SaaS + Annual plan (2 months free)  ·  Implementation fee: ₹15,000 one-time  ·  Enterprise: custom pricing",
      Inches(0.28), Inches(7.14), W - Inches(0.56), Inches(0.28),
      size=Pt(9), color=MIDGRAY)


# ── Slide 9: Competitive Landscape ────────────────────────────────────────────

def s9_competitive(prs):
    slide = blank(prs)
    fill_bg(slide)
    slide_num(slide, 9)

    box(slide, 0, 0, W, Inches(1.05), fill=RGBColor(0x0A, 0x18, 0x30), lc=BG)
    box(slide, 0, 0, Inches(0.1), Inches(1.05), fill=TEAL, lc=TEAL)
    t(slide, "Competitive Landscape", Inches(0.25), Inches(0.1), Inches(7), Inches(0.52),
      size=Pt(28), bold=True, color=WHITE)
    t(slide, "We occupy the white space — high AI capability, built for high-touch B2C sales verticals",
      Inches(0.25), Inches(0.62), Inches(11), Inches(0.38),
      size=Pt(13), color=LTGRAY)

    # 2x2 matrix
    mx, my = Inches(0.6), Inches(1.15)
    mw, mh = Inches(8.2), Inches(5.9)

    # Quadrant backgrounds
    box(slide, mx, my, mw/2, mh/2, fill=RGBColor(0x0F, 0x1A, 0x2E), lc=BORDER)
    box(slide, mx + mw/2, my, mw/2, mh/2, fill=RGBColor(0x0F, 0x1A, 0x2E), lc=BORDER)
    box(slide, mx, my + mh/2, mw/2, mh/2, fill=RGBColor(0x0F, 0x1A, 0x2E), lc=BORDER)
    # Our quadrant
    box(slide, mx + mw/2, my + mh/2, mw/2, mh/2,
        fill=RGBColor(0x0A, 0x22, 0x1A), lc=GREEN, lw=Pt(1.5))

    # Axis labels
    c(slide, "AI CAPABILITY →", mx, my - Inches(0.3), mw, Inches(0.28),
      size=Pt(9), bold=True, color=MIDGRAY)
    t(slide, "INDUSTRY\nSPECIFICITY\n↑", mx - Inches(0.48), my + mh/2 - Inches(0.3),
      Inches(0.42), Inches(0.75), size=Pt(8), bold=True, color=MIDGRAY,
      align=PP_ALIGN.CENTER)

    # Axis lines
    box(slide, mx, my + mh/2, mw, Pt(1), fill=BORDER, lc=BORDER)
    box(slide, mx + mw/2, my, Pt(1), mh, fill=BORDER, lc=BORDER)

    # Axis end labels
    c(slide, "Low AI", mx, my + mh + Inches(0.08), mw/2, Inches(0.25),
      size=Pt(8), color=MIDGRAY)
    c(slide, "High AI", mx + mw/2, my + mh + Inches(0.08), mw/2, Inches(0.25),
      size=Pt(8), color=MIDGRAY)
    t(slide, "Generic", mx - Inches(0.5), my, Inches(0.45), Inches(0.25),
      size=Pt(8), color=MIDGRAY, align=PP_ALIGN.RIGHT)
    t(slide, "Specific", mx - Inches(0.5), my + mh - Inches(0.25), Inches(0.45), Inches(0.25),
      size=Pt(8), color=MIDGRAY, align=PP_ALIGN.RIGHT)

    # Competitor dots
    competitors = [
        # (name, subtitle, x_frac, y_frac, color)
        ("Excel + WhatsApp",  "Free",           0.06, 0.15, MIDGRAY),
        ("Zoho CRM",          "Generic",        0.28, 0.32, BLUE),
        ("HubSpot",           "Generic",        0.45, 0.38, ORANGE),
        ("LeadSquared",       "Education CRM",  0.32, 0.72, LTGRAY),
        ("Meritto",           "Higher Ed only", 0.18, 0.82, LTGRAY),
    ]
    for name, sub, xf, yf, col in competitors:
        cx_c = mx + mw * xf
        cy_c = my + mh * (1 - yf)
        rbox(slide, cx_c - Inches(0.1), cy_c - Inches(0.1), Inches(0.2), Inches(0.2),
             fill=col, lc=col)
        t(slide, name, cx_c + Inches(0.15), cy_c - Inches(0.15), Inches(1.5), Inches(0.25),
          size=Pt(8.5), bold=True, color=col)
        t(slide, sub, cx_c + Inches(0.15), cy_c + Inches(0.08), Inches(1.5), Inches(0.22),
          size=Pt(7.5), color=MIDGRAY)

    # Our position
    ox = mx + mw * 0.82
    oy = my + mh * 0.1
    rbox(slide, ox - Inches(0.18), oy - Inches(0.18), Inches(0.36), Inches(0.36),
         fill=GREEN, lc=GREEN)
    c(slide, "★", ox - Inches(0.18), oy - Inches(0.2), Inches(0.36), Inches(0.36),
      size=Pt(14), bold=True, color=WHITE)
    t(slide, "Orbit", ox + Inches(0.24), oy - Inches(0.18), Inches(1.8), Inches(0.28),
      size=Pt(11), bold=True, color=GREEN)
    t(slide, "AI-native · vertical-specific", ox + Inches(0.24), oy + Inches(0.1),
      Inches(1.8), Inches(0.22), size=Pt(8), color=LTGRAY)

    # Right — why we win
    rx = Inches(9.1)
    rw = Inches(4.0)
    t(slide, "WHY WE WIN", rx, Inches(1.25), rw, Inches(0.28),
      size=Pt(9), bold=True, color=MIDGRAY)

    reasons = [
        ("Purpose-built", "Every feature designed for\nhigh-touch B2C sales workflows", GREEN),
        ("AI-native", "AI isn't a bolt-on — it's in\nevery part of the product", PURPLE),
        ("WhatsApp-first", "Outreach where institutes\nalready work", TEAL),
        ("Data moat", "Model improves with every\nnew customer added", ORANGE),
    ]
    ry = Inches(1.62)
    for rtitle, rdesc, raccent in reasons:
        rbox(slide, rx, ry, rw, Inches(1.1), fill=CARD, lc=raccent, lw=Pt(1))
        box(slide, rx, ry, Inches(0.06), Inches(1.1), fill=raccent, lc=raccent)
        t(slide, rtitle, rx + Inches(0.18), ry + Inches(0.1), rw - Inches(0.22), Inches(0.3),
          size=Pt(10.5), bold=True, color=WHITE)
        t(slide, rdesc, rx + Inches(0.18), ry + Inches(0.42), rw - Inches(0.22), Inches(0.55),
          size=Pt(9), color=LTGRAY)
        ry += Inches(1.28)


# ── Slide 10: Roadmap ─────────────────────────────────────────────────────────

def s10_roadmap(prs):
    slide = blank(prs)
    fill_bg(slide)
    slide_num(slide, 10)

    box(slide, 0, 0, W, Inches(1.05), fill=RGBColor(0x0A, 0x18, 0x30), lc=BG)
    box(slide, 0, 0, Inches(0.1), Inches(1.05), fill=BLUE, lc=BLUE)
    t(slide, "12-Month Roadmap", Inches(0.25), Inches(0.1), Inches(7), Inches(0.52),
      size=Pt(28), bold=True, color=WHITE)
    t(slide, "Foundation → Revenue multipliers → Scale — funded by this round",
      Inches(0.25), Inches(0.62), Inches(11), Inches(0.38),
      size=Pt(13), color=LTGRAY)

    quarters = [
        {
            "q": "Q3 2026", "theme": "FOUNDATION", "accent": RED,
            "focus": "Close Credo gaps\n+ deploy to production",
            "items": [
                "Fix hardcoded URLs → cloud deploy",
                "Attendance + Certificate modules",
                "Trainer payment automation",
                "Audit trail + security hardening",
                "Upgrade to GPT-4o",
                "Zoho Books decoupling",
            ],
            "milestone": "Credo fully live on cloud",
        },
        {
            "q": "Q4 2026", "theme": "REVENUE GROWTH", "accent": TEAL,
            "focus": "WhatsApp + AI intelligence\n→ prove conversion lift",
            "items": [
                "WhatsApp Business API (one-click send)",
                "Payment reminders automation",
                "AI Next Best Action engine",
                "Revenue forecast dashboard",
                "Onboard 3 paying institutes",
                "Sales rep performance analytics",
            ],
            "milestone": "3 paying customers · ₹7.5L ARR",
        },
        {
            "q": "Q1 2027", "theme": "PLATFORM & SCALE", "accent": PURPLE,
            "focus": "Call Intelligence + Orbit Realty\nalpha launch",
            "items": [
                "Call Intelligence (Whisper + GPT-4o)",
                "AI coaching cards per sales call",
                "Self-serve signup + onboarding",
                "Multi-branch support",
                "Onboard 10 paying institutes",
                "Orbit Realty — alpha (5 real estate agencies)",
            ],
            "milestone": "10 Edu + 5 Realty · ₹30L ARR",
        },
        {
            "q": "Q2 2027", "theme": "MULTI-VERTICAL", "accent": ORANGE,
            "focus": "Orbit Realty GA\n+ Orbit Health beta",
            "items": [
                "Orbit Realty GA (20 agencies)",
                "Orbit Health beta (5 clinics)",
                "ONNX model retrain on cross-vertical data",
                "API / integration marketplace",
                "Onboard 20 Edu institutes",
                "Series A preparation",
            ],
            "milestone": "20 Edu + 20 Realty + 5 Health → Series A",
        },
    ]

    qw = (W - Inches(0.56)) / 4
    qx = Inches(0.28)

    for q in quarters:
        accent = q["accent"]
        rbox(slide, qx, Inches(1.18), qw - Inches(0.12), Inches(5.95),
             fill=CARD, lc=accent, lw=Pt(1.5))
        # Header
        box(slide, qx, Inches(1.18), qw - Inches(0.12), Inches(0.72), fill=accent, lc=accent)
        c(slide, q["q"], qx, Inches(1.22), qw - Inches(0.12), Inches(0.3),
          size=Pt(9), color=RGBColor(0xDD, 0xEE, 0xFF))
        c(slide, q["theme"], qx, Inches(1.5), qw - Inches(0.12), Inches(0.32),
          size=Pt(10.5), bold=True, color=WHITE)

        t(slide, q["focus"], qx + Inches(0.14), Inches(2.02), qw - Inches(0.3), Inches(0.58),
          size=Pt(9), color=LTGRAY)

        glow_line(slide, qx + Inches(0.14), Inches(2.68), qw - Inches(0.28), accent)

        iy = Inches(2.8)
        for item in q["items"]:
            t(slide, f"  ·  {item}", qx + Inches(0.1), iy, qw - Inches(0.22), Inches(0.3),
              size=Pt(8.5), color=WHITE)
            iy += Inches(0.32)

        # Milestone tag at bottom
        rbox(slide, qx + Inches(0.1), Inches(6.62), qw - Inches(0.28), Inches(0.38),
             fill=accent, lc=accent)
        c(slide, q["milestone"], qx + Inches(0.1), Inches(6.65), qw - Inches(0.28), Inches(0.32),
          size=Pt(8), bold=True, color=WHITE)

        qx += qw


# ── Slide 11: Team ────────────────────────────────────────────────────────────

def s11_team(prs):
    slide = blank(prs)
    fill_bg(slide)
    slide_num(slide, 11)

    box(slide, 0, 0, W, Inches(1.05), fill=RGBColor(0x0A, 0x18, 0x30), lc=BG)
    box(slide, 0, 0, Inches(0.1), Inches(1.05), fill=TEAL, lc=TEAL)
    t(slide, "Team", Inches(0.25), Inches(0.1), Inches(5), Inches(0.52),
      size=Pt(28), bold=True, color=WHITE)
    t(slide, "Builders with domain depth — product thinking + engineering + customer intimacy",
      Inches(0.25), Inches(0.62), Inches(11), Inches(0.38),
      size=Pt(13), color=LTGRAY)

    members = [
        ("Founder / CEO", "Product & Strategy", "• Vision for Orbit platform\n• Deep domain knowledge in EdTech\n• Close relationship with Credo\n  (design partner)", BLUE),
        ("CTO / Co-Founder", "[Add name]", "• Full-stack architecture\n• AI/ML system design\n• Built the Credo CRM foundation\n  from scratch", TEAL),
        ("Head of Sales", "[Hire with funding]", "• EdTech B2B sales\n• Institute network in Tamil Nadu\n• Targets: 20 customers in Yr 1", GREEN),
        ("AI / Backend Engineer", "[Hire with funding]", "• WhatsApp API integration\n• Call Intelligence (Whisper)\n• GPT-4o pipeline engineering", PURPLE),
    ]

    tw = Inches(3.0)
    tx = Inches(0.3)
    gap_m = Inches(0.28)

    for role, name, bio, accent in members:
        rbox(slide, tx, Inches(1.2), tw, Inches(4.5), fill=CARD, lc=accent, lw=Pt(1.5))
        # Avatar placeholder
        rbox(slide, tx + tw/2 - Inches(0.55), Inches(1.38), Inches(1.1), Inches(1.1),
             fill=accent, lc=accent)
        c(slide, name[0] if name and name != "[Add name]" and name != "[Hire with funding]" else "?",
          tx + tw/2 - Inches(0.55), Inches(1.5), Inches(1.1), Inches(0.8),
          size=Pt(30), bold=True, color=WHITE)
        c(slide, name, tx, Inches(2.62), tw, Inches(0.35),
          size=Pt(12), bold=True, color=WHITE)
        c(slide, role, tx, Inches(2.98), tw, Inches(0.28),
          size=Pt(9), color=accent)
        glow_line(slide, tx + Inches(0.18), Inches(3.32), tw - Inches(0.32), accent)
        t(slide, bio, tx + Inches(0.18), Inches(3.48), tw - Inches(0.32), Inches(1.95),
          size=Pt(9.5), color=LTGRAY)
        tx += tw + gap_m

    # Advisory note
    rbox(slide, Inches(0.3), Inches(5.88), W - Inches(0.6), Inches(0.68),
         fill=CARD2, lc=BORDER)
    c(slide, "Open to advisors with EdTech / SaaS / B2B sales experience in India.",
      Inches(0.3), Inches(5.98), W - Inches(0.6), Inches(0.48),
      size=Pt(11), color=LTGRAY)


# ── Slide 12: The Ask ─────────────────────────────────────────────────────────

def s12_ask(prs):
    slide = blank(prs)
    fill_bg(slide)
    slide_num(slide, 12)

    # Full dark header
    box(slide, 0, 0, W, Inches(1.05), fill=RGBColor(0x0A, 0x18, 0x30), lc=BG)
    box(slide, 0, 0, Inches(0.1), Inches(1.05), fill=GREEN, lc=GREEN)
    t(slide, "The Ask", Inches(0.25), Inches(0.1), Inches(5), Inches(0.52),
      size=Pt(28), bold=True, color=WHITE)
    t(slide, "Seed round to go from 1 customer to 20, and from product to platform",
      Inches(0.25), Inches(0.62), Inches(11), Inches(0.38),
      size=Pt(13), color=LTGRAY)

    # Big number
    rbox(slide, Inches(0.3), Inches(1.22), Inches(5.5), Inches(2.5),
         fill=CARD, lc=GREEN, lw=Pt(2))
    glow_line(slide, Inches(0.3), Inches(1.22), Inches(5.5), GREEN)
    c(slide, "$500,000", Inches(0.3), Inches(1.38), Inches(5.5), Inches(1.4),
      size=Pt(72), bold=True, color=GREEN)
    c(slide, "SEED ROUND", Inches(0.3), Inches(2.75), Inches(5.5), Inches(0.38),
      size=Pt(12), bold=True, color=LTGRAY)

    # What we'll achieve
    rbox(slide, Inches(0.3), Inches(3.92), Inches(5.5), Inches(2.88),
         fill=CARD2, lc=BORDER)
    t(slide, "What this unlocks — 12 months:", Inches(0.5), Inches(4.05),
      Inches(5.1), Inches(0.3), size=Pt(10), bold=True, color=WHITE)
    outcomes = [
        ("20", "paying institute customers", GREEN),
        ("₹50L", "ARR (~$60K) — Series A ready", GREEN),
        ("3", "AI features shipped (WhatsApp · Next Best Action · Call Intelligence)", TEAL),
        ("1", "self-serve onboarding funnel live", BLUE),
    ]
    oy = Inches(4.45)
    for num_o, label_o, accent in outcomes:
        rbox(slide, Inches(0.5), oy, Inches(0.62), Inches(0.42), fill=accent, lc=accent)
        c(slide, num_o, Inches(0.5), oy + Inches(0.02), Inches(0.62), Inches(0.38),
          size=Pt(13), bold=True, color=WHITE)
        t(slide, label_o, Inches(1.22), oy + Inches(0.07), Inches(4.4), Inches(0.32),
          size=Pt(9.5), color=WHITE)
        oy += Inches(0.52)

    # Use of funds
    rx = Inches(6.1)
    rw = Inches(6.98)
    t(slide, "USE OF FUNDS", rx, Inches(1.3), rw, Inches(0.28),
      size=Pt(9), bold=True, color=MIDGRAY)

    funds = [
        ("40%  —  $200K", "Engineering",   "WhatsApp API · Call Intelligence · Self-serve onboarding", BLUE,   Inches(2.0)),
        ("30%  —  $150K", "Sales & BD",    "1 sales hire · demo events · institute network outreach",   GREEN,  Inches(1.5)),
        ("20%  —  $100K", "Marketing",     "Content · SEO · case studies · partnership program",        TEAL,   Inches(1.0)),
        ("10%  —   $50K", "Operations",    "Cloud infra · tools · legal · accounting",                  ORANGE, Inches(0.5)),
    ]
    fy_f = Inches(1.68)
    bar_total_w = rw - Inches(0.1)
    for label_f, category, detail, accent, bar_w in funds:
        rbox(slide, rx, fy_f, rw, Inches(0.88), fill=CARD, lc=BORDER)
        box(slide, rx, fy_f, bar_w, Inches(0.88), fill=accent, lc=accent)
        box(slide, rx, fy_f, bar_w, Inches(0.88),
            fill=RGBColor(0x00, 0x00, 0x00), lc=RGBColor(0x00, 0x00, 0x00))  # dark overlay
        rbox(slide, rx, fy_f, bar_w, Inches(0.88), fill=None, lc=accent, lw=Pt(0))

        # Redraw as partial fill
        rbox(slide, rx, fy_f, rw, Inches(0.88), fill=CARD, lc=BORDER, lw=Pt(0.8))
        box(slide, rx, fy_f + Inches(0.06), bar_w, Inches(0.76), fill=accent, lc=accent)

        t(slide, category, rx + Inches(0.14), fy_f + Inches(0.08),
          Inches(1.4), Inches(0.3), size=Pt(10), bold=True, color=WHITE)
        t(slide, label_f, rx + Inches(0.14), fy_f + Inches(0.42),
          Inches(1.8), Inches(0.3), size=Pt(9), bold=True, color=WHITE)
        t(slide, detail, rx + Inches(2.05), fy_f + Inches(0.22),
          rw - Inches(2.2), Inches(0.5), size=Pt(9), color=WHITE)
        fy_f += Inches(1.05)

    # Contact / CTA
    rbox(slide, Inches(0.3), Inches(6.9), W - Inches(0.6), Inches(0.48),
         fill=BLUE, lc=BLUE)
    c(slide, "murugesannec@gmail.com  ·  Let's build the AI platform for every high-touch B2C sales business.",
      Inches(0.3), Inches(6.96), W - Inches(0.6), Inches(0.38),
      size=Pt(11), bold=True, color=WHITE)


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    prs = new_prs()
    s1_cover(prs)
    s2_problem(prs)
    s3_solution(prs)
    s3b_platform(prs)
    s4_how(prs)
    s5_ai(prs)
    s6_traction(prs)
    s7_market(prs)
    s8_bizmodel(prs)
    s9_competitive(prs)
    s10_roadmap(prs)
    s11_team(prs)
    s12_ask(prs)

    out = "/Users/murugesan/git-repos/instituteOS-product/pitch/Orbit_Investor_Pitch_2026.pptx"
    prs.save(out)
    print(f"Saved: {out}  ({len(prs.slides)} slides)")

if __name__ == "__main__":
    main()
