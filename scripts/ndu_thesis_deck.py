#!/usr/bin/env python3
"""
NDU-themed PhD Thesis Theme deck generator.

Produces: NDU-PhD-Thesis-Theme.pptx
Topic   : Chinese Governance System, Decision-Making, State Capacity,
          Strategic Governance and Lessons for Pakistan
Branding: National Defence University (NDU), Islamabad
          — green field, gold border, tri-service shield, crescent & star,
          khaki accents, serif typography (official NDU identity colours).
"""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.oxml.ns import qn

# ---------------------------------------------------------------- palette --
GREEN_DK  = RGBColor(0x0B, 0x3D, 0x24)   # deep NDU green (dark slides)
GREEN     = RGBColor(0x01, 0x41, 0x1C)   # Pakistan national green (brand)
GREEN_MD  = RGBColor(0x14, 0x60, 0x3C)
GREEN_LT  = RGBColor(0x1E, 0x7A, 0x4F)
OLIVE     = RGBColor(0xA8, 0x86, 0x2C)
GOLD      = RGBColor(0xC9, 0xA2, 0x27)   # NDU gold
GOLD_LT   = RGBColor(0xE3, 0xC5, 0x67)
KHAKI     = RGBColor(0xC3, 0xB0, 0x91)
KHAKI_DK  = RGBColor(0x8A, 0x77, 0x52)
CREAM     = RGBColor(0xFB, 0xF8, 0xF1)
PAPER     = RGBColor(0xFD, 0xFB, 0xF4)
INK       = RGBColor(0x2D, 0x2A, 0x26)
GRAY      = RGBColor(0x5A, 0x57, 0x4F)
WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
BLUE_AF   = RGBColor(0x2E, 0x5F, 0xA3)   # tri-service shield
RED_ARM   = RGBColor(0xC8, 0x10, 0x2E)
NAVY      = RGBColor(0x12, 0x2A, 0x4C)

SERIF = "Georgia"
SANS  = "Arial"

EMU_IN = 914400

prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]


def slide():
    return prs.slides.add_slide(BLANK)


def rect(s, x, y, w, h, fill=None, line=None, line_w=1.0, shape=MSO_SHAPE.RECTANGLE):
    sp = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    sp.shadow.inherit = False
    if fill is None:
        sp.fill.background()
    else:
        sp.fill.solid()
        sp.fill.fore_color.rgb = fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line
        sp.line.width = Pt(line_w)
    return sp


def text(s, x, y, w, h, runs, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
         space_after=0, line_spacing=1.0):
    """runs: list of paragraphs; each paragraph is list of (text, size, bold,
    color, italic, font, spacing)."""
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for i, para in enumerate(runs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(space_after)
        p.line_spacing = line_spacing
        for (t, size, bold, color, italic, font, spacing) in para:
            r = p.add_run()
            r.text = t
            r.font.size = Pt(size)
            r.font.bold = bold
            r.font.italic = italic
            r.font.color.rgb = color
            r.font.name = font
            if spacing:
                r._r.get_or_add_rPr().set("spc", str(spacing))
    return tb


def R(t, size=12, bold=False, color=INK, italic=False, font=SANS, spacing=0):
    return (t, size, bold, color, italic, font, spacing)


def arrow_connector(s, x1, y1, x2, y2, color=GOLD, w=2.0):
    conn = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                                  Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    conn.shadow.inherit = False
    conn.line.color.rgb = color
    conn.line.width = Pt(w)
    ln = conn.line._get_or_add_ln()
    ln.append(ln.makeelement(qn("a:tailEnd"),
                             {"type": "triangle", "w": "med", "len": "med"}))
    return conn


# ------------------------------------------------------------- NDU badge --
def draw_badge(s, cx, cy, d, dark=False):
    """Vector rendition of the NDU emblem: green field bordered in gold,
    crescent & star, tri-service shield with crossed-pen/sword spirit."""
    bg = GREEN_DK if dark else GREEN
    bite = GREEN_DK if dark else CREAM

    ring = rect(s, cx - d / 2, cy - d / 2, d, d, fill=GOLD, shape=MSO_SHAPE.OVAL)
    rect(s, cx - d * 0.44, cy - d * 0.44, d * 0.88, d * 0.88,
         fill=bg, shape=MSO_SHAPE.OVAL)

    # crescent (two overlapping ovals)
    cw, chh = d * 0.30, d * 0.30
    cx0, cy0 = cx - d * 0.12 - cw / 2, cy - d * 0.20 - chh / 2
    rect(s, cx0, cy0, cw, chh, fill=GOLD, shape=MSO_SHAPE.OVAL)
    rect(s, cx0 + d * 0.065, cy0 - d * 0.045, d * 0.28, d * 0.28,
         fill=bg, shape=MSO_SHAPE.OVAL)

    # star
    rect(s, cx + d * 0.045, cy - d * 0.275, d * 0.17, d * 0.17,
         fill=GOLD, shape=MSO_SHAPE.STAR_5_POINT)

    # shield
    W, H = d * 0.52, d * 0.56
    sx, sy = cx - W / 2, cy + d * 0.10 - H / 2
    W = int(W * EMU_IN); H = int(H * EMU_IN)
    sx = int(sx * EMU_IN); sy = int(sy * EMU_IN)

    outline = [(0, 0), (W, 0), (int(0.72 * W), int(0.74 * H)),
               (W // 2, H), (int(0.28 * W), int(0.74 * H))]

    def px(pts):
        return [(sx + a, sy + b) for a, b in pts]

    def poly(pts, fill):
        ff = s.shapes.build_freeform(pts[0][0], pts[0][1])
        ff.add_line_segments(pts[1:], close=True)
        sp = ff.convert_to_shape()
        sp.shadow.inherit = False
        sp.fill.solid()
        sp.fill.fore_color.rgb = fill
        sp.line.fill.background()
        return sp

    def inset(pts, f, center):
        cx0, cy0 = center
        return [(int(cx0 + (x_ - cx0) * f), int(cy0 + (y_ - cy0) * f))
                for x_, y_ in pts]

    frame = poly(px(outline), GOLD)
    centroid = (W // 2, int(0.40 * H))
    stripes = [
        ([(0, 0), (W // 3, 0), (W // 2, int(0.93 * H)), (int(0.28 * W), int(0.74 * H))], BLUE_AF),
        ([(W // 3, 0), (2 * W // 3, 0), (W // 2, int(0.93 * H))], RED_ARM),
        ([(2 * W // 3, 0), (W, 0), (int(0.72 * W), int(0.74 * H)), (W // 2, int(0.93 * H))], NAVY),
    ]
    for pts, col in stripes:
        poly(px(inset(pts, 0.88, centroid)), col)
    return ring


# ------------------------------------------------------------- furniture --
def footer(s, num):
    rect(s, 0.55, 7.08, 12.23, 0.012, fill=GOLD_LT)
    text(s, 0.55, 7.14, 8.0, 0.3,
         [[R("PhD Thesis Theme  •  National Defence University, Islamabad",
             8.5, False, KHAKI_DK)]])
    text(s, 11.6, 7.14, 1.18, 0.3,
         [[R(f"{num:02d}", 9, True, GREEN, font=SERIF)]],
         align=PP_ALIGN.RIGHT)


def content_slide(num, kicker, title):
    s = slide()
    rect(s, 0, 0, 13.333, 7.5, fill=CREAM)
    rect(s, 0, 0, 13.333, 1.02, fill=GREEN_DK)
    rect(s, 0, 1.02, 13.333, 0.045, fill=GOLD)
    text(s, 0.55, 0.07, 10.8, 0.28,
         [[R(f"{num:02d}  |  {kicker.upper()}", 9.5, True, GOLD_LT, False, SANS, 120)]])
    text(s, 0.55, 0.33, 10.8, 0.62,
         [[R(title, 21, True, WHITE, False, SERIF)]])
    draw_badge(s, 12.55, 0.51, 0.62, dark=True)
    footer(s, num)
    return s


# ================================================================= SLIDE 1 =
s = slide()
rect(s, 0, 0, 13.333, 7.5, fill=GREEN_DK)
rect(s, 0, 7.28, 13.333, 0.22, fill=GOLD)
rect(s, 0.28, 0.28, 12.773, 6.94, fill=None, line=GOLD, line_w=1.6)

draw_badge(s, 6.667, 1.16, 1.62, dark=True)
text(s, 1.0, 2.12, 11.333, 0.34,
     [[R("NATIONAL DEFENCE UNIVERSITY", 17, True, GOLD_LT, False, SERIF, 220)]],
     align=PP_ALIGN.CENTER)
text(s, 1.0, 2.44, 11.333, 0.26,
     [[R("I S L A M A B A D", 9.5, False, KHAKI, False, SANS, 260)]],
     align=PP_ALIGN.CENTER)
rect(s, 5.55, 2.86, 2.23, 0.016, fill=GOLD)
text(s, 1.0, 3.02, 11.333, 0.3,
     [[R("DOCTOR OF PHILOSOPHY  •  PROPOSED THESIS THEME", 11, True, KHAKI, False, SANS, 160)]],
     align=PP_ALIGN.CENTER)

text(s, 0.9, 3.42, 11.533, 1.7,
     [[R("Chinese Governance System, Decision-Making,", 27, True, WHITE, False, SERIF)],
      [R("State Capacity and Strategic Governance:", 27, True, WHITE, False, SERIF)],
      [R("Lessons for Pakistan", 27, True, GOLD_LT, False, SERIF)]],
     align=PP_ALIGN.CENTER, line_spacing=1.12)

text(s, 1.0, 5.28, 11.333, 0.3,
     [[R("A proposed theme for doctoral research in Strategic Studies", 12.5, False, KHAKI, True, SERIF)]],
     align=PP_ALIGN.CENTER)

text(s, 2.4, 5.85, 4.2, 0.9,
     [[R("[Rank / Full Name]", 12.5, True, WHITE)],
      [R("PhD Scholar", 10.5, False, KHAKI)],
      [R("Faculty of Contemporary Studies / ISSRA", 9.5, False, KHAKI)]],
     align=PP_ALIGN.CENTER)
text(s, 6.73, 5.85, 4.2, 0.9,
     [[R("Supervisor: [Rank / Name]", 12.5, True, WHITE)],
      [R("Co-Supervisor: [Rank / Name]", 10.5, False, KHAKI)],
      [R("National Defence University, Islamabad", 9.5, False, KHAKI)]],
     align=PP_ALIGN.CENTER)

text(s, 1.0, 6.86, 11.333, 0.34,
     [[R("\u201cAnd taught man that which he knew not\u201d", 10.5, False, GOLD_LT, True, SERIF),
       R("  —  Al-Qur\u2019an 96:5  (University Motto)", 9, False, KHAKI, False, SANS)]],
     align=PP_ALIGN.CENTER)

# ================================================================= SLIDE 2 =
s = content_slide(2, "The Thesis Theme", "The Core Theme — One Sentence")
rect(s, 0.55, 1.32, 12.23, 2.02, fill=PAPER, line=GOLD, line_w=1.25)
rect(s, 0.55, 1.32, 0.12, 2.02, fill=GREEN)
text(s, 0.92, 1.52, 11.6, 0.3,
     [[R("THE THESIS THEME", 10, True, GOLD, False, SANS, 200)]])
text(s, 0.92, 1.84, 11.62, 1.4,
     [[R("Pakistan\u2019s strategic ambition currently exceeds its state capacity. China "
         "demonstrates how a state can convert governance and decision-making into sustained "
         "strategic outcomes. This thesis opens that conversion process \u2014 and distils "
         "selectively applicable lessons for Pakistan\u2019s strategic governance.",
         16.5, False, GREEN_DK, True, SERIF)]], line_spacing=1.12)

text(s, 0.55, 3.52, 12.23, 0.3,
     [[R("THE CONVERSION CHAIN \u2014 ONE CAUSAL SEQUENCE", 10.5, True, KHAKI_DK, False, SANS, 180)]],
     align=PP_ALIGN.CENTER)

boxes = [
    ("1", "GOVERNANCE SYSTEM", "institutions, party-state, rule of law, cadre system", GREEN_DK),
    ("2", "DECISION-MAKING", "planning, consensus, policy pilots, feedback", GREEN),
    ("3", "STATE CAPACITY", "extractive \u2022 administrative \u2022 mobilizational", GREEN_LT),
    ("4", "STRATEGIC GOVERNANCE", "long-horizon goals, adaptation, delivery", OLIVE),
    ("5", "LESSONS FOR PAKISTAN", "selective adaptation, institutional redesign", GOLD),
]
bx, bw, bh = 0.55, 2.09, 1.52
gap = (12.23 - 5 * bw - 4 * 0.34) / 10
y0 = 3.86
for i, (n, t, sub, col) in enumerate(boxes):
    x = bx + gap + i * (bw + 0.34 + 2 * gap)
    rect(s, x, y0, bw, bh, fill=col)
    rect(s, x, y0, bw, 0.055, fill=GOLD_LT)
    text(s, x + 0.14, y0 + 0.13, bw - 0.28, 0.3, [[R(n, 13, True, GOLD_LT, False, SERIF)]])
    text(s, x + 0.14, y0 + 0.44, bw - 0.28, 0.62,
         [[R(t, 11.5, True, WHITE, False, SANS)]], line_spacing=0.95)
    text(s, x + 0.14, y0 + 0.86, bw - 0.28, 0.6,
         [[R(sub, 8.5, False, RGBColor(0xF0, 0xE9, 0xD8), False, SANS)]], line_spacing=0.95)
    if i < 4:
        rect(s, x + bw + gap, y0 + bh / 2 - 0.13, 0.34, 0.26,
             fill=GOLD, shape=MSO_SHAPE.RIGHT_ARROW)

text(s, 0.55, 5.62, 12.23, 0.55,
     [[R("Selective adaptation \u2014 not replication. Every lesson must pass through Pakistan\u2019s "
         "political economy, security environment and institutional culture.",
         12.5, False, KHAKI_DK, True, SERIF)]], align=PP_ALIGN.CENTER)

rect(s, 0.55, 6.32, 12.23, 0.6, fill=GREEN_DK)
text(s, 0.8, 6.32, 11.8, 0.6,
     [[R("From \u201chow China governs\u201d to \u201chow Pakistan could govern better\u201d \u2014 "
         "an NDU strategic-studies lens.", 12.5, True, GOLD_LT, False, SERIF)]],
     anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)

# ================================================================= SLIDE 3 =
s = content_slide(3, "Context & Rationale", "Why This Topic, Why Now")

def bullets(s, x, y, w, h, items, size=11.5, gap=7):
    paras = []
    for it in items:
        lead, rest, sub = it
        if sub:
            paras.append([R("\u2013  ", size - 0.5, True, KHAKI_DK),
                          R(lead, size - 0.5, True, GREEN_MD),
                          R(rest, size - 0.5, False, GRAY)])
        else:
            paras.append([R("\u25AA  ", size, True, GOLD),
                          R(lead, size, True, INK),
                          R(rest, size, False, INK)])
    return text(s, x, y, w, h, paras, space_after=gap, line_spacing=1.04)

text(s, 0.55, 1.28, 5.95, 0.3,
     [[R("THE STRATEGIC MOMENT  (per NSP environment)", 10.5, True, GREEN, False, SANS, 60)]])
bullets(s, 0.55, 1.62, 5.95, 4.6, [
    ("Transition towards multi-polarity ", "gives Pakistan greater diplomatic space \u2014 but also new coercive instruments (lawfare, sanctions, tariffs) demanding greater state resilience.", False),
    ("US\u2013China strategic competition ", "is the principal driver of great-power contestation; China is Pakistan\u2019s most consequential strategic partner (CPEC, corridors, diplomacy).", False),
    ("NSP\u2019s own conclusion: ", "\u201cgovernance deficits and weak policy implementation widen the gap between national ambition and state capacity.\u201d", False),
    ("The theme answers that gap ", "by studying the state that closed a comparable gap within a generation.", False),
])

text(s, 6.83, 1.28, 5.95, 0.3,
     [[R("THE PAKISTAN PROBLEM", 10.5, True, GREEN, False, SANS, 60)]])
bullets(s, 6.83, 1.62, 5.95, 4.6, [
    ("Policy discontinuity ", "across political cycles; weak implementation and inter-agency coordination.", False),
    ("Narrow fiscal base ", "and external dependence constrain strategic autonomy (NSP: economic vulnerabilities).", False),
    ("Institutional friction ", "\u2014 polarisation, erosion of public trust, capacity deficit in planning and delivery.", False),
    ("Ambition\u2013capacity gap: ", "grand strategies exist (NSP, 5Es, Vision 2025) \u2014 consistent delivery lags.", False),
])

rect(s, 0.55, 6.28, 12.23, 0.72, fill=PAPER, line=GOLD, line_w=1.25)
rect(s, 0.55, 6.28, 0.12, 0.72, fill=GREEN)
text(s, 0.95, 6.28, 11.6, 0.72,
     [[R("Central question of the theme:  ", 12, True, GREEN_DK, False, SERIF),
       R("if China converts governance into strategic outcomes at scale, what \u2014 specifically \u2014 "
         "can Pakistan learn?", 12, True, GREEN_DK, True, SERIF)]],
     anchor=MSO_ANCHOR.MIDDLE)

# ================================================================= SLIDE 4 =
s = content_slide(4, "Why China", "China as the Comparator State")

text(s, 0.55, 1.28, 5.95, 0.3,
     [[R("WHAT CHINA DEMONSTRATES", 10.5, True, GREEN, False, SANS, 60)]])
bullets(s, 0.55, 1.62, 5.95, 3.7, [
    ("14 consecutive Five-Year Plans ", "since 1953 \u2014 policy continuity across successive leadership generations.", False),
    ("Whole-of-state decision-making: ", "plan \u2192 pilot \u2192 evaluate \u2192 scale, with built-in feedback loops.", False),
    ("Cadre system: ", "meritocratic selection with promotion incentives tied to delivery of targets.", False),
    ("Poverty alleviation at scale: ", "~800 million people lifted out of poverty since reform and opening (1978).", False),
    ("Strategic governance: ", "Two Centenary Goals, 2035 vision, national strategies cascaded into plans.", False),
])

text(s, 6.83, 1.28, 5.95, 0.3,
     [[R("WHY THE COMPARISON HOLDS", 10.5, True, GREEN, False, SANS, 60)]])
bullets(s, 6.83, 1.62, 5.95, 3.7, [
    ("Strategic partnership: ", "Pakistan\u2019s deepest institutional exposure to Chinese governance comes through CPEC and corridor diplomacy.", False),
    ("Planning affinity: ", "both states centralise national-security and development planning at the strategic level.", False),
    ("A documented transformation: ", "China itself moved from a low-capacity agrarian state to a developmental powerhouse \u2014 the trajectory Pakistan aspires to.", False),
    ("Academic access: ", "five decades of China-studies scholarship plus NDU\u2019s own exchange and research links.", False),
])

rect(s, 0.55, 5.6, 12.23, 1.3, fill=KHAKI, line=None)
rect(s, 0.55, 5.6, 0.12, 1.3, fill=GREEN)
text(s, 0.95, 5.74, 11.6, 0.3,
     [[R("ANALYTICAL CAVEAT", 10, True, GREEN_DK, False, SANS, 160)]])
text(s, 0.95, 6.02, 11.6, 0.8,
     [[R("Party-state versus parliamentary federation; scale, demographics and history differ fundamentally. "
         "This thesis does not argue for institutional imitation \u2014 lessons must pass an adaptation "
         "filter before they are admissible for Pakistan.", 11.5, False, INK, False, SANS)]],
     line_spacing=1.08)

# ================================================================= SLIDE 5 =
s = content_slide(5, "Research Gap", "The Gap in the Literature")

cards = [
    ("SILOED SCHOLARSHIP",
     "China-governance studies and Pakistan strategic studies rarely meet; each speaks to its own community."),
    ("MISSING LINKAGE",
     "State-capacity theory (Mann, Evans, Skocpol) is seldom applied to the contemporary China\u2192Pakistan transfer problem."),
    ("BROKEN CHAIN",
     "Governance \u2192 decision-making \u2192 state capacity \u2192 strategic governance is never studied as one integrated causal chain."),
    ("NO FRAMEWORK",
     "No systematic lesson-drawing model (Rose; Dolowitz & Marsh) exists for Pakistan\u2019s strategic governance."),
]
pos = [(0.55, 1.32), (6.83, 1.32), (0.55, 3.05), (6.83, 3.05)]
for (t, d), (x, y) in zip(cards, pos):
    rect(s, x, y, 5.95, 1.55, fill=PAPER, line=KHAKI, line_w=1.0)
    rect(s, x, y, 0.1, 1.55, fill=GOLD)
    text(s, x + 0.32, y + 0.18, 5.4, 0.3, [[R(t, 11.5, True, GREEN, False, SANS, 100)]])
    text(s, x + 0.32, y + 0.5, 5.4, 0.95, [[R(d, 10.5, False, GRAY, False, SANS)]], line_spacing=1.05)

rect(s, 0.55, 4.95, 12.23, 1.85, fill=GREEN_DK)
rect(s, 0.55, 4.95, 12.23, 0.05, fill=GOLD)
text(s, 0.95, 5.12, 11.4, 0.3,
     [[R("GAP STATEMENT", 10, True, GOLD_LT, False, SANS, 180)]])
text(s, 0.95, 5.42, 11.4, 1.3,
     [[R("No integrated study explains how China\u2019s governance system produces state capacity and "
         "strategic governance \u2014 and what that means, selectively, for Pakistan.",
         16, True, WHITE, False, SERIF)],
      [R("This thesis fills that space at the junction of comparative governance and strategic studies.",
         11, False, KHAKI, True, SERIF)]], line_spacing=1.15)

# ================================================================= SLIDE 6 =
s = content_slide(6, "Research Questions", "One Central Question, Four Sub-Questions")

rect(s, 0.55, 1.32, 12.23, 1.5, fill=PAPER, line=GOLD, line_w=1.25)
rect(s, 0.55, 1.32, 0.12, 1.5, fill=GREEN)
text(s, 0.95, 1.44, 11.6, 0.3,
     [[R("CENTRAL RESEARCH QUESTION", 10, True, GOLD, False, SANS, 180)]])
text(s, 0.95, 1.76, 11.6, 1.0,
     [[R("How does China\u2019s governance system and decision-making machinery generate state capacity "
         "and strategic governance \u2014 and which of its mechanisms offer transferable lessons "
         "for Pakistan?", 15.5, True, GREEN_DK, False, SERIF)]], line_spacing=1.12)

rqs = [
    ("RQ-1", "What is the institutional design and operating logic of China\u2019s governance system at the strategic level?",
     "architecture of party-state, planning bodies, rule of law, cadre management"),
    ("RQ-2", "How does Chinese decision-making work \u2014 planning, consensus-building, piloting and feedback \u2014 and how does it sustain policy continuity?",
     "the Five-Year Plan process; policy experimentation"),
    ("RQ-3", "How is state capacity built (extractive, administrative, mobilizational, infrastructural) and converted into strategic outcomes?",
     "capacity inputs \u2192 outputs: reform, poverty reduction, BRI"),
    ("RQ-4", "Under what conditions can these mechanisms be adapted to Pakistan\u2019s political economy, security environment and institutional culture?",
     "the adaptation filter; policy-transfer feasibility"),
]
y = 3.0
for n, q, sub in rqs:
    rect(s, 0.55, y, 1.28, 0.92, fill=GREEN)
    text(s, 0.55, y, 1.28, 0.92, [[R(n, 12.5, True, GOLD_LT, False, SERIF)]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    rect(s, 1.83, y, 10.95, 0.92, fill=WHITE, line=KHAKI, line_w=0.75)
    text(s, 2.05, y + 0.08, 10.55, 0.5, [[R(q, 11, True, INK, False, SANS)]], line_spacing=1.0)
    text(s, 2.05, y + 0.58, 10.55, 0.3, [[R(sub, 9, False, KHAKI_DK, True, SANS)]])
    y += 1.0

# ================================================================= SLIDE 7 =
s = content_slide(7, "Objectives", "Research Objectives")

objs = [
    ("01", "Analyse the institutional design and evolution of China\u2019s governance system (1978\u2013present, emphasis 2012\u2013 )."),
    ("02", "Examine Chinese decision-making mechanisms \u2014 planning cycles, consensus-building, policy pilots and feedback loops."),
    ("03", "Assess the sources and instruments of Chinese state capacity and its conversion into strategic outcomes."),
    ("04", "Evaluate strategic governance in practice through strategic episodes: Five-Year Plans, reform & opening, BRI and CPEC."),
    ("05", "Distil a selective, context-sensitive lessons framework for Pakistan\u2019s strategic governance."),
    ("06", "Offer policy-relevant recommendations for institutional capacity-building and NSP implementation in Pakistan."),
]
for i, (n, o) in enumerate(objs):
    x = 0.55 if i < 3 else 6.83
    y = 1.42 + (i % 3) * 1.82
    rect(s, x, y, 5.95, 1.68, fill=WHITE, line=KHAKI, line_w=0.75)
    rect(s, x, y, 5.95, 0.055, fill=GOLD)
    text(s, x + 0.25, y + 0.2, 1.2, 0.8, [[R(n, 24, True, GOLD, False, SERIF)]])
    text(s, x + 1.05, y + 0.24, 4.7, 1.35, [[R(o, 10.5, False, INK, False, SANS)]], line_spacing=1.06)

# ================================================================= SLIDE 8 =
s = content_slide(8, "Conceptual Framework", "Governance \u2192 Decision \u2192 Capacity \u2192 Strategy \u2192 Lessons")

fw = [
    ("GOVERNANCE SYSTEM", ["party-state architecture", "institutions & rule of law", "cadre & incentive system"], GREEN_DK),
    ("DECISION-MAKING", ["Five-Year Plan cycles", "consensus-building", "pilots & feedback loops"], GREEN),
    ("STATE CAPACITY", ["extractive / fiscal", "administrative", "mobilizational"], GREEN_LT),
    ("STRATEGIC GOVERNANCE", ["long-horizon goals", "adaptive steering", "delivery & evaluation"], OLIVE),
    ("LESSONS FOR PAKISTAN", ["adaptation filter", "institutional redesign", "planning discipline"], GOLD),
]
bx, bw, bh = 0.55, 2.09, 2.5
gap = (12.23 - 5 * bw - 4 * 0.34) / 10
y0 = 1.5
for i, (t, subs, col) in enumerate(fw):
    x = bx + gap + i * (bw + 0.34 + 2 * gap)
    rect(s, x, y0, bw, bh, fill=col)
    rect(s, x, y0, bw, 0.055, fill=GOLD_LT)
    text(s, x + 0.12, y0 + 0.12, bw - 0.24, 0.28,
         [[R(f"{i+1}.  {t}", 10, True, WHITE, False, SANS)]])
    paras = [[R("\u2022  " + sub, 8.8, False, RGBColor(0xF0, 0xE9, 0xD8))] for sub in subs]
    text(s, x + 0.14, y0 + 0.52, bw - 0.26, bh - 0.7, paras, space_after=5, line_spacing=1.0)
    if i < 4:
        rect(s, x + bw + gap, y0 + bh / 2 - 0.13, 0.34, 0.26,
             fill=GOLD, shape=MSO_SHAPE.RIGHT_ARROW)

# feedback loop under the chain
x1c = bx + gap + 0 * (bw + 0.34 + 2 * gap) + bw / 2
x5c = bx + gap + 4 * (bw + 0.34 + 2 * gap) + bw / 2
ly = 5.55
arrow_connector(s, x5c, y0 + bh, x5c, ly, color=KHAKI_DK, w=1.5)
arrow_connector(s, x5c, ly, x1c, ly, color=KHAKI_DK, w=1.5)
arrow_connector(s, x1c, ly, x1c, y0 + bh, color=KHAKI_DK, w=1.5)
text(s, 0.55, 5.68, 12.23, 0.3,
     [[R("policy learning & adjustment loop \u2014 evaluation feeds back into design", 9.5, False, KHAKI_DK, True, SANS)]],
     align=PP_ALIGN.CENTER)

rect(s, 0.55, 6.12, 12.23, 0.78, fill=GREEN_DK)
text(s, 0.95, 6.12, 11.4, 0.78,
     [[R("The framework links what is usually studied separately: institutions, decisions, capacity and "
         "strategy \u2014 then applies an explicit adaptation filter for Pakistan.", 11.5, True, GOLD_LT, False, SERIF)]],
     anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)

# ================================================================= SLIDE 9 =
s = content_slide(9, "Theoretical Anchors", "Theories the Thesis Stands On")

theories = [
    ("DEVELOPMENTAL STATE", "Chalmers Johnson; Peter Evans \u2014 state-led industrial transformation as a deliberate governance project."),
    ("STATE CAPACITY", "Michael Mann \u2014 despotic vs infrastructural power; Evans \u2014 \u201cembedded autonomy\u201d of the capable state."),
    ("STRATEGIC GOVERNANCE", "Long-horizon steering, policy integration and delivery \u2014 extending strategic management from firms to states."),
    ("POLICY TRANSFER", "Rose (1991); Dolowitz & Marsh (2000) \u2014 lesson-drawing, voluntary transfer, adaptation and failure risks."),
    ("INSTITUTIONALISM", "Historical institutionalism; North\u2019s path dependence \u2014 institutions explain what transfers, and what sticks."),
]
y = 1.4
for t, d in theories:
    rect(s, 0.55, y, 3.1, 0.98, fill=GREEN)
    text(s, 0.75, y, 2.7, 0.98, [[R(t, 11, True, GOLD_LT, False, SANS)]],
         anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.0)
    rect(s, 3.65, y, 9.13, 0.98, fill=WHITE, line=KHAKI, line_w=0.75)
    text(s, 3.9, y, 8.65, 0.98, [[R(d, 10.5, False, INK, False, SANS)]],
         anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.04)
    y += 1.08

# ================================================================= SLIDE 10 =
s = content_slide(10, "Methodology", "How the Study Will Be Conducted")

cols = [
    ("APPROACH", [
        ("Qualitative comparative design:", " China as the deep case; Pakistan as the receptor context."),
        ("Process tracing", " to open the causal chain from institutions to outcomes."),
        ("Within-case comparison", " across three eras: 1978\u201392, 1993\u20132012, 2013\u2013present."),
        ("Lesson-drawing frame", " (Rose) to screen what is transferable \u2014 and what is not."),
    ]),
    ("METHODS", [
        ("Process tracing of strategic episodes:", " Reform & Opening (1978); the Five-Year Plan system; BRI and CPEC."),
        ("Elite interviews", " \u2014 retired Pakistani policymakers and diplomats; China scholars and practitioners."),
        ("Document analysis", " \u2014 plan documents, white papers, speeches, NSP and Pakistan planning archives."),
        ("Triangulation", " of interviews, documents and secondary data."),
    ]),
    ("DATA, ETHICS & LIMITS", [
        ("Sources:", " NDU library and research resources; open-source Chinese policy documents (English)."),
        ("Ethics:", " informed consent, anonymisation, review-board clearance."),
        ("Limits:", " field-access constraints; translation bias; single-country depth over breadth."),
        ("Validation:", " expert review of the lessons framework before finalisation."),
    ]),
]
for i, (t, items) in enumerate(cols):
    x = 0.55 + i * 4.19
    rect(s, x, 1.32, 3.95, 5.5, fill=PAPER, line=KHAKI, line_w=1.0)
    rect(s, x, 1.32, 3.95, 0.5, fill=GREEN)
    text(s, x + 0.2, 1.32, 3.6, 0.5, [[R(t, 12, True, GOLD_LT, False, SANS, 60)]],
         anchor=MSO_ANCHOR.MIDDLE)
    paras = []
    for lead, rest in items:
        paras.append([R("\u25AA  ", 10, True, GOLD),
                      R(lead + " ", 10, True, GREEN_MD),
                      R(rest, 10, False, GRAY)])
    text(s, x + 0.22, 2.0, 3.55, 4.7, paras, space_after=9, line_spacing=1.05)

# ================================================================= SLIDE 11 =
s = content_slide(11, "Scope & Delimitations", "What the Thesis Covers \u2014 and What It Does Not")

rect(s, 0.55, 1.32, 5.95, 4.9, fill=PAPER, line=KHAKI, line_w=1.0)
rect(s, 0.55, 1.32, 5.95, 0.5, fill=GREEN)
text(s, 0.75, 1.32, 5.6, 0.5, [[R("SCOPE", 12, True, GOLD_LT, False, SANS, 60)]],
     anchor=MSO_ANCHOR.MIDDLE)
bullets(s, 0.78, 2.02, 5.5, 4.1, [
    ("Level of analysis: ", "the strategic level \u2014 national planning, security and development.", False),
    ("Period: ", "1978\u20132024, with emphasis on the Xi-era strategic-governance reforms (2012\u2013 ).", False),
    ("Domains: ", "governance system, decision-making, state capacity, strategic governance.", False),
    ("Cases: ", "Five-Year Plans; reform & opening; BRI; CPEC as a Pakistan-relevant test bed.", False),
    ("Output: ", "a transferable design-principles framework \u2014 not a blueprint for replication.", False),
], size=10.5, gap=8)

rect(s, 6.83, 1.32, 5.95, 4.9, fill=PAPER, line=KHAKI, line_w=1.0)
rect(s, 6.83, 1.32, 5.95, 0.5, fill=GREEN)
text(s, 7.03, 1.32, 5.6, 0.5, [[R("DELIMITATIONS", 12, True, GOLD_LT, False, SANS, 60)]],
     anchor=MSO_ANCHOR.MIDDLE)
bullets(s, 7.06, 2.02, 5.5, 4.1, [
    ("Excludes ", "military operations, force development and detailed party politics.", False),
    ("Economics enters ", "only as it bears on state capacity and strategic delivery.", False),
    ("Analytical, not normative: ", "the thesis does not endorse China\u2019s political system.", False),
    ("Not a full comparative study: ", "depth on China rather than breadth across many states.", False),
    ("Transferability claims ", "are conditional \u2014 bounded by Pakistan\u2019s federalism, political economy and security environment.", False),
], size=10.5, gap=8)

rect(s, 0.55, 6.38, 12.23, 0.6, fill=GREEN_DK)
text(s, 0.95, 6.38, 11.4, 0.6,
     [[R("Positioning: comparative governance \u00d7 strategic studies \u00d7 policy transfer \u2014 Pakistan-facing.",
        11.5, True, GOLD_LT, False, SERIF)]],
     anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)

# ================================================================= SLIDE 12 =
s = content_slide(12, "Chapter Scheme", "Proposed Structure of the Thesis")

chapters = [
    ("Ch 1", "Introduction", "problem statement, central question, significance, structure", "Sem 1"),
    ("Ch 2", "Literature Review & Theoretical Framework", "developmental state, state capacity, policy transfer, institutionalism", "Sem 1"),
    ("Ch 3", "China\u2019s Governance System & Decision-Making", "institutional architecture; the plan system; piloting and feedback", "Sem 2"),
    ("Ch 4", "State Capacity: Sources, Instruments, Outcomes", "fiscal, administrative, mobilizational capacity; conversion mechanisms", "Sem 2\u20133"),
    ("Ch 5", "Strategic Governance in Practice", "Five-Year Plans, reform & opening, BRI and CPEC episodes", "Sem 3\u20134"),
    ("Ch 6", "Lessons for Pakistan: Framework & Recommendations", "adaptation filter, policy recommendations, conclusion", "Sem 4\u20135"),
]
y = 1.42
for n, t, d, sem in chapters:
    rect(s, 0.55, y, 1.05, 0.78, fill=GREEN)
    text(s, 0.55, y, 1.05, 0.78, [[R(n, 12, True, GOLD_LT, False, SERIF)]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    rect(s, 1.6, y, 9.6, 0.78, fill=WHITE, line=KHAKI, line_w=0.75)
    text(s, 1.82, y + 0.07, 9.3, 0.32, [[R(t, 11.5, True, GREEN_DK, False, SANS)]])
    text(s, 1.82, y + 0.4, 9.3, 0.3, [[R(d, 9, False, GRAY, True, SANS)]])
    rect(s, 11.2, y, 1.58, 0.78, fill=KHAKI)
    text(s, 11.2, y, 1.58, 0.78, [[R(sem, 10, True, GREEN_DK, False, SANS)]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    y += 0.88

# ================================================================= SLIDE 13 =
s = content_slide(13, "Significance", "Why the Thesis Matters")

sigs = [
    ("ACADEMIC", [
        "Bridges comparative governance and strategic studies in a Pakistan-facing frame.",
        "Extends state-capacity theory to a contemporary China\u2192Pakistan transfer problem.",
        "First integrated lesson-drawing framework for Pakistan\u2019s strategic governance.",
    ]),
    ("POLICY", [
        "Informs NSP implementation and the institutional reform agenda.",
        "Supports a planning culture: medium-term plans, policy pilots, evaluation.",
        "Strengthens CPEC/SIFC governance and whole-of-nation delivery mechanisms.",
    ]),
    ("INSTITUTIONAL & PARTNERSHIP", [
        "Sits squarely within NDU\u2019s strategic-studies mission and PhD programme.",
        "Deepens mutual understanding inside the Pakistan\u2013China strategic partnership.",
        "Builds a body of Pakistan-generated knowledge on Chinese governance.",
    ]),
]
for i, (t, items) in enumerate(sigs):
    y = 1.32 + i * 1.86
    rect(s, 0.55, y, 2.5, 1.72, fill=GREEN)
    text(s, 0.7, y, 2.2, 1.72, [[R(t, 11, True, GOLD_LT, False, SANS)]],
         anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.0)
    rect(s, 3.05, y, 9.73, 1.72, fill=WHITE, line=KHAKI, line_w=0.75)
    paras = []
    for it in items:
        paras.append([R("\u25AA  ", 10.5, True, GOLD), R(it, 10.5, False, INK)])
    text(s, 3.3, y + 0.16, 9.2, 1.45, paras, space_after=6, line_spacing=1.05)

# ================================================================= SLIDE 14 =
s = content_slide(14, "Work Plan", "Three-Year Research Timeline")

phases = [
    ("PHASE 1", "Foundation", "Proposal defence; literature review; theoretical framework finalised.", "Semester 1"),
    ("PHASE 2", "Data Collection", "Document collection; elite interviews; NDU and partner resources; field engagement.", "Semesters 2\u20133"),
    ("PHASE 3", "Analysis & Drafting", "Process tracing; chapter drafting; supervisor reviews and revision.", "Semesters 4\u20135"),
    ("PHASE 4", "Completion", "Final review; pre-defence seminar; defence and publication plan.", "Semester 6"),
]
y = 1.45
for p, t, d, sem in phases:
    rect(s, 0.55, y, 2.0, 1.1, fill=GREEN_DK)
    text(s, 0.7, y, 1.75, 0.35, [[R(p, 10, True, GOLD_LT, False, SANS, 80)]])
    text(s, 0.7, y + 0.34, 1.75, 0.7, [[R(t, 12.5, True, WHITE, False, SERIF)]], line_spacing=0.95)
    rect(s, 2.55, y, 8.2, 1.1, fill=WHITE, line=KHAKI, line_w=0.75)
    text(s, 2.8, y + 0.12, 7.75, 0.85, [[R(d, 10.5, False, INK, False, SANS)]],
         anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.05)
    rect(s, 10.75, y, 2.03, 1.1, fill=KHAKI)
    text(s, 10.75, y, 2.03, 1.1, [[R(sem, 10, True, GREEN_DK, False, SANS)]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    y += 1.28

# ================================================================= SLIDE 15 =
s = slide()
rect(s, 0, 0, 13.333, 7.5, fill=GREEN_DK)
rect(s, 0, 0, 13.333, 0.22, fill=GOLD)
rect(s, 0.28, 0.5, 12.773, 6.72, fill=None, line=GOLD, line_w=1.6)

draw_badge(s, 6.667, 1.7, 1.5, dark=True)
text(s, 1.0, 2.85, 11.333, 0.9, [[R("THANK YOU", 40, True, WHITE, False, SERIF, 160)]],
     align=PP_ALIGN.CENTER)
rect(s, 5.85, 3.72, 1.63, 0.016, fill=GOLD)
text(s, 1.0, 3.9, 11.333, 0.35,
     [[R("Questions & Discussion", 16, False, GOLD_LT, True, SERIF)]], align=PP_ALIGN.CENTER)
text(s, 0.9, 4.55, 11.533, 1.0,
     [[R("Chinese Governance System, Decision-Making, State Capacity and", 14, False, KHAKI, False, SANS)],
      [R("Strategic Governance \u2014 Lessons for Pakistan", 14, False, KHAKI, False, SANS)]],
     align=PP_ALIGN.CENTER, line_spacing=1.15)
text(s, 1.0, 6.35, 11.333, 0.4,
     [[R("\u201cAnd taught man that which he knew not\u201d", 10.5, False, GOLD_LT, True, SERIF),
       R("  —  Al-Qur\u2019an 96:5", 9, False, KHAKI, False, SANS)]],
     align=PP_ALIGN.CENTER)
text(s, 1.0, 6.72, 11.333, 0.3,
     [[R("National Defence University  •  Islamabad", 9, False, KHAKI, False, SANS, 120)]],
     align=PP_ALIGN.CENTER)

# ------------------------------------------------------------- notes ------
s2 = prs.slides[1]
s2.notes_slide.notes_text_frame.text = (
    "Thesis theme in one sentence: Pakistan's strategic ambition exceeds its state "
    "capacity; China demonstrates the conversion of governance into strategic outcomes; "
    "this thesis distils selectively applicable lessons. Emphasise 'selective adaptation, "
    "not replication' as the defining position of the thesis."
)
s6 = prs.slides[5]
s6.notes_slide.notes_text_frame.text = (
    "Central RQ plus four sub-questions map one-to-one onto the conceptual framework: "
    "RQ1 -> governance system; RQ2 -> decision-making; RQ3 -> state capacity; "
    "RQ4 -> the adaptation filter / lessons for Pakistan."
)

prs.core_properties.title = "Chinese Governance System, Decision-Making, State Capacity and Strategic Governance: Lessons for Pakistan"
prs.core_properties.author = "PhD Scholar, National Defence University, Islamabad"
prs.core_properties.subject = "NDU-themed PhD thesis proposal deck"
prs.core_properties.keywords = "NDU, China, governance, state capacity, strategic governance, Pakistan, PhD"

OUT = "/home/user/PPTAI/NDU-PhD-Thesis-Theme.pptx"
prs.save(OUT)
print(f"Saved {OUT} with {len(prs.slides.__iter__.__self__._sldIdLst)} slides")
