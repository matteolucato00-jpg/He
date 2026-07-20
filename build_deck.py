"""
Hedgepoint Business Case deck generator.
Strategic Hedging for an Arabica Coffee Producer - 15 slides, English.
Implements the Hedgepoint visual design system.
"""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
import os

ASSETS = "/projects/sandbox/assets"

# ---------------------------------------------------------------------------
# PALETTE
# ---------------------------------------------------------------------------
ORANGE      = RGBColor(0xE3, 0x7A, 0x1F)
ORANGE_DEEP = RGBColor(0xB8, 0x5F, 0x14)
ORANGE_LT   = RGBColor(0xF4, 0xB2, 0x67)
ORANGE_SOFT = RGBColor(0xFF, 0xF5, 0xE9)
BLACK       = RGBColor(0x0A, 0x0A, 0x0A)
WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
GRAY1       = RGBColor(0xF5, 0xF5, 0xF5)
GRAY2       = RGBColor(0x8C, 0x8C, 0x8C)
GREEN       = RGBColor(0x4C, 0xB8, 0x89)
RED         = RGBColor(0xE8, 0x5D, 0x4A)
BLUE        = RGBColor(0x3D, 0x7F, 0xCC)
GREEN_SOFT  = RGBColor(0xEC, 0xF7, 0xF1)
RED_SOFT    = RGBColor(0xFD, 0xEC, 0xE9)

FONT = "Calibri"   # widely available geometric-friendly sans; Inter fallback

# ---------------------------------------------------------------------------
# GEOMETRY (16:9 -> 13.333 x 7.5 in)
# ---------------------------------------------------------------------------
SW = Inches(13.333)
SH = Inches(7.5)
MARGIN = Inches(0.62)          # ~5% side margin
TOPBAR_H = Inches(0.16)        # orange top bar
CONTENT_W = SW - 2 * MARGIN

prs = Presentation()
prs.slide_width = SW
prs.slide_height = SH
BLANK = prs.slide_layouts[6]


# ---------------------------------------------------------------------------
# LOW-LEVEL HELPERS
# ---------------------------------------------------------------------------
def _set_fill(shape, color):
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()


def add_rect(slide, x, y, w, h, color, line_color=None, line_w=None):
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, h)
    shp.shadow.inherit = False
    shp.fill.solid()
    shp.fill.fore_color.rgb = color
    if line_color is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line_color
        shp.line.width = line_w or Pt(0.75)
    return shp


def add_text(slide, x, y, w, h, runs, align=PP_ALIGN.LEFT,
             anchor=MSO_ANCHOR.TOP, line_spacing=1.0, wrap=True,
             space_after=Pt(2)):
    """runs: list of paragraphs; each paragraph is a list of (text,size,color,bold,italic,spacing)."""
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.vertical_anchor = anchor
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    for i, para in enumerate(runs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        p.space_after = space_after
        p.space_before = Pt(0)
        for seg in para:
            text, size, color, bold, italic = seg[0], seg[1], seg[2], seg[3], seg[4]
            r = p.add_run()
            r.text = text
            r.font.size = Pt(size)
            r.font.color.rgb = color
            r.font.bold = bold
            r.font.italic = italic
            r.font.name = FONT
            if len(seg) > 5 and seg[5] is not None:
                _set_letter_spacing(r, seg[5])
    return tb


def _set_letter_spacing(run, pts):
    rPr = run._r.get_or_add_rPr()
    rPr.set("spc", str(int(pts * 100)))


def bg(slide, color):
    add_rect(slide, 0, 0, SW, SH, color)


def topbar(slide, color=ORANGE):
    add_rect(slide, 0, 0, SW, TOPBAR_H, color)


def footer(slide, page, total=15, dark=False):
    col = WHITE if dark else GRAY2
    line_col = RGBColor(0x3A, 0x2A, 0x18) if dark else GRAY1
    y = SH - Inches(0.52)
    add_rect(slide, MARGIN, y, CONTENT_W, Pt(0.75), line_col)
    add_text(slide, MARGIN, y + Inches(0.04), Inches(8), Inches(0.3),
             [[("Hedgepoint Global Markets  |  Business Case - Sales & Trading", 9, col, False, False)]])
    add_text(slide, SW - MARGIN - Inches(2), y + Inches(0.04), Inches(2), Inches(0.3),
             [[(f"{page:02d} / {total}", 9, col, True, False)]], align=PP_ALIGN.RIGHT)


def title_block(slide, label, title, subtitle=None, y=Inches(0.5)):
    """Section label (orange) + H0 title + orange divider + optional subtitle."""
    add_text(slide, MARGIN, y, CONTENT_W, Inches(0.3),
             [[(label.upper(), 11, ORANGE, True, False, 2.0)]])
    add_text(slide, MARGIN, y + Inches(0.28), CONTENT_W, Inches(0.6),
             [[(title, 30, BLACK, True, False)]])
    # orange divider
    add_rect(slide, MARGIN, y + Inches(0.92), Inches(2.2), Pt(3), ORANGE)
    if subtitle:
        add_text(slide, MARGIN, y + Inches(1.0), CONTENT_W, Inches(0.35),
                 [[(subtitle, 13, GRAY2, False, True)]])
    return y + Inches(1.45 if subtitle else 1.15)


def marker_header(slide, x, y, w, text, color=ORANGE, size=13):
    """Vertical bar + section header (H3)."""
    add_rect(slide, x, y + Inches(0.02), Inches(0.06), Inches(0.24), color)
    add_text(slide, x + Inches(0.16), y, w, Inches(0.32),
             [[(text, size, BLACK, True, False)]])


def callout_black(slide, x, y, w, label, text, h=Inches(0.85)):
    box = add_rect(slide, x, y, w, h, BLACK)
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.2)
    tf.margin_right = Inches(0.2)
    tf.margin_top = Inches(0.08)
    tf.margin_bottom = Inches(0.08)
    p = tf.paragraphs[0]
    if label:
        r = p.add_run(); r.text = label + "   "
        r.font.size = Pt(11); r.font.bold = True; r.font.color.rgb = ORANGE; r.font.name = FONT
    r = p.add_run(); r.text = text
    r.font.size = Pt(13); r.font.bold = True; r.font.color.rgb = WHITE; r.font.name = FONT
    return box


def callout_soft(slide, x, y, w, label, lines, h=None, accent=ORANGE, fill=ORANGE_SOFT):
    if h is None:
        h = Inches(0.5 + 0.26 * len(lines))
    add_rect(slide, x, y, w, h, fill)
    add_rect(slide, x, y, Inches(0.06), h, accent)
    tb = slide.shapes.add_textbox(x + Inches(0.18), y + Inches(0.1), w - Inches(0.32), h - Inches(0.18))
    tf = tb.text_frame; tf.word_wrap = True
    tf.margin_left = 0; tf.margin_right = 0; tf.margin_top = 0; tf.margin_bottom = 0
    first = True
    if label:
        p = tf.paragraphs[0]
        r = p.add_run(); r.text = label
        r.font.size = Pt(11); r.font.bold = True; r.font.color.rgb = accent; r.font.name = FONT
        p.space_after = Pt(3)
        first = False
    for ln in lines:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        r = p.add_run(); r.text = ln
        r.font.size = Pt(11); r.font.color.rgb = BLACK; r.font.name = FONT
        p.space_after = Pt(2); p.line_spacing = 1.05
    return tb


def kpi(slide, x, y, w, number, label, color=ORANGE, num_size=44, lbl_size=11, align=PP_ALIGN.LEFT):
    add_text(slide, x, y, w, Inches(0.8),
             [[(number, num_size, color, True, False)]], align=align)
    add_text(slide, x, y + Inches(0.72), w, Inches(0.3),
             [[(label.upper(), lbl_size, GRAY2, True, False, 1.2)]], align=align)


def styled_table(slide, x, y, w, headers, rows, col_widths, row_h=Inches(0.34),
                 head_h=Inches(0.4), highlight_row=None, highlight_col=ORANGE,
                 body_size=10, head_size=10):
    n_rows = len(rows) + 1
    n_cols = len(headers)
    total_h = head_h + row_h * len(rows)
    gtbl = slide.shapes.add_table(n_rows, n_cols, x, y, w, total_h)
    tbl = gtbl.table
    tbl.first_row = False
    tbl.horz_banding = False
    # remove default style banding by setting our own fills
    for ci, cw in enumerate(col_widths):
        tbl.columns[ci].width = cw
    tbl.rows[0].height = head_h
    for ri in range(len(rows)):
        tbl.rows[ri + 1].height = row_h
    # header
    for ci, htext in enumerate(headers):
        cell = tbl.cell(0, ci)
        cell.fill.solid(); cell.fill.fore_color.rgb = BLACK
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.08); cell.margin_right = Inches(0.06)
        cell.margin_top = Inches(0.02); cell.margin_bottom = Inches(0.02)
        p = cell.text_frame.paragraphs[0]
        r = p.add_run(); r.text = htext.upper()
        r.font.size = Pt(head_size); r.font.bold = True; r.font.color.rgb = WHITE; r.font.name = FONT
    # body
    for ri, row in enumerate(rows):
        is_hl = (highlight_row is not None and ri == highlight_row)
        for ci, val in enumerate(row):
            cell = tbl.cell(ri + 1, ci)
            cell.fill.solid()
            if is_hl:
                cell.fill.fore_color.rgb = ORANGE_SOFT
            else:
                cell.fill.fore_color.rgb = WHITE if ri % 2 == 0 else GRAY1
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.08); cell.margin_right = Inches(0.06)
            cell.margin_top = Inches(0.02); cell.margin_bottom = Inches(0.02)
            p = cell.text_frame.paragraphs[0]
            r = p.add_run(); r.text = val
            r.font.size = Pt(body_size); r.font.name = FONT
            r.font.color.rgb = BLACK
            if is_hl and ci == 0:
                r.font.bold = True; r.font.color.rgb = ORANGE_DEEP
    return gtbl


def bullet_box(slide, x, y, w, h, items, size=11, color=BLACK, bullet="-",
               header=None, header_color=BLACK, line_spacing=1.1, gap=Pt(4)):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame; tf.word_wrap = True
    tf.margin_left = 0; tf.margin_right = 0; tf.margin_top = 0; tf.margin_bottom = 0
    first = True
    if header:
        p = tf.paragraphs[0]
        r = p.add_run(); r.text = header
        r.font.size = Pt(size + 1); r.font.bold = True; r.font.color.rgb = header_color; r.font.name = FONT
        p.space_after = Pt(5)
        first = False
    for it in items:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.line_spacing = line_spacing
        p.space_after = gap
        # allow (text, bold) tuples
        if isinstance(it, tuple):
            txt, bold = it
        else:
            txt, bold = it, False
        r = p.add_run(); r.text = f"{bullet}  {txt}" if bullet else txt
        r.font.size = Pt(size); r.font.color.rgb = color; r.font.name = FONT
        r.font.bold = bold
    return tb


def arrow(slide, x, y, size=Inches(0.4), color=ORANGE):
    a = slide.shapes.add_shape(MSO_SHAPE.CHEVRON, x, y, size, size)
    a.shadow.inherit = False
    _set_fill(a, color)
    return a


def pic_fit(slide, path, x, y, w, h):
    """Add picture fit within box preserving aspect ratio, centered."""
    from PIL import Image
    iw, ih = Image.open(path).size
    ar = iw / ih
    box_ar = w / h
    if ar > box_ar:
        new_w = w
        new_h = int(w / ar)
    else:
        new_h = h
        new_w = int(h * ar)
    nx = x + (w - new_w) // 2
    ny = y + (h - new_h) // 2
    return slide.shapes.add_picture(path, nx, ny, new_w, new_h)


print("Design system helpers loaded.")



# ===========================================================================
# SLIDE 1 - COVER
# ===========================================================================
s = prs.slides.add_slide(BLANK)
bg(s, ORANGE)
# deep gradient effect via overlay rectangle bottom-right
add_rect(s, Inches(6.5), Inches(3.2), Inches(6.833), Inches(4.3), ORANGE_DEEP)
add_rect(s, 0, 0, SW, SH, ORANGE)  # base
# subtle deep band
tri = s.shapes.add_shape(MSO_SHAPE.RIGHT_TRIANGLE, Inches(7.5), Inches(3.0), Inches(5.833), Inches(4.5))
tri.rotation = 0
_set_fill(tri, ORANGE_DEEP)
tri.fill.fore_color.rgb = ORANGE_DEEP
tri.line.fill.background()
# logo text
add_text(s, MARGIN, Inches(0.5), Inches(6), Inches(0.5),
         [[("HEDGEPOINT", 20, WHITE, True, False), (" \u00bb", 20, BLACK, True, False)]])
# black vertical accent bar left of title
add_rect(s, MARGIN, Inches(2.55), Inches(0.09), Inches(2.1), BLACK)
add_text(s, MARGIN + Inches(0.3), Inches(2.5), Inches(9.5), Inches(2.4),
         [[("STRATEGIC HEDGING", 40, WHITE, True, False)],
          [("FOR AN ARABICA COFFEE PRODUCER", 40, WHITE, True, False)]],
         line_spacing=1.02)
add_rect(s, MARGIN + Inches(0.3), Inches(4.35), Inches(1.6), Pt(3), BLACK)
add_text(s, MARGIN + Inches(0.3), Inches(4.5), Inches(9), Inches(0.8),
         [[("Protecting the Floor, Preserving the Climate-Driven Upside", 17, WHITE, False, True)]])
# credentials block
add_text(s, MARGIN + Inches(0.3), Inches(5.7), Inches(9), Inches(1.2),
         [[("BUSINESS CASE - SALES & TRADING INTERNSHIP 2026", 12, WHITE, True, False, 1.5)],
          [("Candidate: Matteo Lucato", 12, WHITE, False, False)],
          [("19 July 2026", 12, WHITE, False, False)],
          [("Confidential - For Discussion Purposes Only", 11, RGBColor(0xFF,0xE4,0xC9), False, True)]],
         line_spacing=1.15, space_after=Pt(3))
footer(s, 1, dark=True)

# ===========================================================================
# SLIDE 2 - EXECUTIVE SUMMARY
# ===========================================================================
s = prs.slides.add_slide(BLANK)
bg(s, WHITE); topbar(s)
cy = title_block(s, "Executive Summary", "The 60-Second Thesis")
# three columns
col_w = (CONTENT_W - Inches(0.5)) / 3
xs = [MARGIN, MARGIN + col_w + Inches(0.25), MARGIN + 2*(col_w + Inches(0.25))]
heads = ["CLIENT", "MARKET SHAPE", "RECOMMENDATION"]
bodies = [
    ["Arabica coffee producer", "50,000 bags", "Crop 26/27", "Aug 2026 - Mar 2027"],
    ["Bearish base case", "+ bullish tail", "(El Nino risk)", "Two-sided, asymmetric"],
    ["BLENDED HEDGE", "50% Put option", "+ 50% Sell Accumulator", "with Floor"],
]
box_top = cy
box_h = Inches(1.95)
for x, hd, bd in zip(xs, heads, bodies):
    add_rect(s, x, box_top, col_w, box_h, GRAY1)
    add_rect(s, x, box_top, Inches(0.06), box_h, ORANGE)
    marker_header(s, x + Inches(0.1), box_top + Inches(0.14), col_w, hd)
    bullet_box(s, x + Inches(0.26), box_top + Inches(0.6), col_w - Inches(0.4), Inches(1.2),
               bd, size=11, bullet=None, line_spacing=1.15)
# impact callout
imp_y = box_top + box_h + Inches(0.25)
callout_soft(s, MARGIN, imp_y, CONTENT_W, "IMPACT",
             ["Floor guaranteed on 100% of hedged volume",
              "70-80% of a climate rally captured through the Accumulator",
              "Zero margin-call exposure under any realistic scenario"],
             h=Inches(1.35))
callout_black(s, MARGIN, imp_y + Inches(1.5), CONTENT_W,
              "THESIS", "Protect the floor. Ride the tail.", h=Inches(0.7))
footer(s, 2)

# ===========================================================================
# SLIDE 3 - CLIENT PROFILE
# ===========================================================================
s = prs.slides.add_slide(BLANK)
bg(s, WHITE); topbar(s)
cy = title_block(s, "Client Profile", "Who We Are Serving")
# left KPI panel
lw = Inches(3.6)
add_rect(s, MARGIN, cy, lw, Inches(3.0), GRAY1)
add_rect(s, MARGIN, cy, Inches(0.06), Inches(3.0), ORANGE)
bullet_box(s, MARGIN + Inches(0.28), cy + Inches(0.25), lw - Inches(0.5), Inches(1.2),
           ["Cerrado Mineiro, Minas Gerais", "Family-owned, 3rd generation",
            "Pre-financing already contracted"], size=11, line_spacing=1.2)
kpi(s, MARGIN + Inches(0.28), cy + Inches(1.7), lw - Inches(0.5), "50,000", "Bags at risk", num_size=48)
# right table
rx = MARGIN + lw + Inches(0.4)
rw = CONTENT_W - lw - Inches(0.4)
styled_table(s, rx, cy, rw,
             ["Dimension", "Reality"],
             [["Business", "Arabica coffee producer"],
              ["Volume", "50,000 bags (crop 26/27)"],
              ["Horizon", "Aug 2026 - Mar 2027 (7 months)"],
              ["Financial", "Pre-financing OK, NO margin room"],
              ["Sophistication", "Understands basic options"],
              ["Objective", "Protect from a fall, don't cap a rally"]],
             [Inches(1.9), rw - Inches(1.9)], row_h=Inches(0.42), body_size=11)
# key insight
callout_black(s, MARGIN, cy + Inches(3.25), CONTENT_W,
              "KEY INSIGHT",
              "His constraint is NOT sophistication - it is CASH FLOW. Any product needing margin calls fails the first filter.",
              h=Inches(0.75))
footer(s, 3)

# ===========================================================================
# SLIDE 4 - THE REAL QUESTION
# ===========================================================================
s = prs.slides.add_slide(BLANK)
bg(s, WHITE); topbar(s)
cy = title_block(s, "Diagnosis", "What the Client Is Really Asking")
half = (CONTENT_W - Inches(1.0)) / 2
# left box
add_text(s, MARGIN, cy, half, Inches(0.3),
         [[("ON THE SURFACE", 11, GRAY2, True, False, 1.5)]])
lb_y = cy + Inches(0.4)
add_rect(s, MARGIN, lb_y, half, Inches(2.4), GRAY1)
add_text(s, MARGIN + Inches(0.3), lb_y + Inches(0.6), half - Inches(0.6), Inches(1.4),
         [[("\u201cHow do I hedge", 20, BLACK, True, False)],
          [("my coffee?\u201d", 20, BLACK, True, False)],
          [("", 6, BLACK, False, False)],
          [("The standard opening line.", 12, GRAY2, False, True)]], line_spacing=1.1)
# center arrow
arrow(s, MARGIN + half + Inches(0.28), lb_y + Inches(0.95), size=Inches(0.5))
# right box
rx = MARGIN + half + Inches(1.0)
add_text(s, rx, cy, half, Inches(0.3),
         [[("WHAT HE'S REALLY SAYING", 11, ORANGE, True, False, 1.5)]])
add_rect(s, rx, lb_y, half, Inches(2.4), ORANGE_SOFT)
add_rect(s, rx, lb_y, Inches(0.06), Inches(2.4), ORANGE)
bullet_box(s, rx + Inches(0.3), lb_y + Inches(0.3), half - Inches(0.5), Inches(1.9),
           [("1.  \u201cMy margin is shrinking.\u201d", True),
            ("2.  \u201cI don't want to miss the climate rally.\u201d", True),
            ("3.  \u201cI can't afford a margin call.\u201d (subtext)", True)],
           size=13, bullet=None, line_spacing=1.15, gap=Pt(12))
callout_black(s, MARGIN, lb_y + Inches(2.65), CONTENT_W,
              "TRANSLATION",
              "He needs INSURANCE, not a FORWARD SALE. Same price outcome - a completely different product.",
              h=Inches(0.75))
footer(s, 4)

# ===========================================================================
# SLIDE 5 - MARKET LANDSCAPE
# ===========================================================================
s = prs.slides.add_slide(BLANK)
bg(s, WHITE); topbar(s)
cy = title_block(s, "Market Landscape", "Arabica Coffee - Q3 2026", "A two-sided market: bearish base, bullish tail")
half = (CONTENT_W - Inches(0.5)) / 2
# bearish
add_rect(s, MARGIN, cy, half, Inches(2.35), RED_SOFT)
add_rect(s, MARGIN, cy, Inches(0.06), Inches(2.35), RED)
marker_header(s, MARGIN + Inches(0.1), cy + Inches(0.14), half, "BEARISH BASE (~60%)", color=RED)
bullet_box(s, MARGIN + Inches(0.28), cy + Inches(0.62), half - Inches(0.5), Inches(1.6),
           ["Brazil 26/27 record crop", "Rebuilding global stocks",
            "Producer selling pressure in Q3 harvest", "Strong USD (firm DXY)"],
           size=11, line_spacing=1.15)
# bullish
rx = MARGIN + half + Inches(0.5)
add_rect(s, rx, cy, half, Inches(2.35), ORANGE_SOFT)
add_rect(s, rx, cy, Inches(0.06), Inches(2.35), ORANGE)
marker_header(s, rx + Inches(0.1), cy + Inches(0.14), half, "BULLISH TAIL (~40%)", color=ORANGE)
bullet_box(s, rx + Inches(0.28), cy + Inches(0.62), half - Inches(0.5), Inches(1.6),
           ["El Nino intensification in Q3'26", "Vietnam Robusta supply risk",
            "Colombian mild-arabica threat", "Cross-elasticity price support"],
           size=11, line_spacing=1.15)
# probability chart
ch_y = cy + Inches(2.55)
pic_fit(s, f"{ASSETS}/prob_dist.png", MARGIN, ch_y, CONTENT_W, Inches(1.55))
add_text(s, MARGIN, ch_y + Inches(1.55), CONTENT_W, Inches(0.3),
         [[("Source: Hedgepoint Market Intelligence Q2/Q3 2026 Update; NOAA; IRI.", 9, GRAY2, False, True)]])
footer(s, 5)

# ===========================================================================
# SLIDE 6 - BEARISH BASE CASE
# ===========================================================================
s = prs.slides.add_slide(BLANK)
bg(s, WHITE); topbar(s)
cy = title_block(s, "Bearish Fundamentals", "Why the Base Case Points Down")
lw = Inches(6.0)
styled_table(s, MARGIN, cy, lw,
             ["Factor", "Signal", "Source"],
             [["Brazil 26/27 crop", "Record", "Hedgepoint MI"],
              ["Global stocks", "Rebuilding", "Hedgepoint MI"],
              ["Producer selling", "High in Q3", "Seasonal"],
              ["USD Index (DXY)", "Firm", "Macro Q2/Q3"]],
             [Inches(2.6), Inches(1.8), Inches(1.6)], row_h=Inches(0.45), body_size=11)
# chart right
rx = MARGIN + lw + Inches(0.4)
rw = CONTENT_W - lw - Inches(0.4)
pic_fit(s, f"{ASSETS}/price_chart.png", rx, cy - Inches(0.1), rw, Inches(2.7))
callout_soft(s, MARGIN, cy + Inches(2.35), lw, "COST OF INACTION",
             ["Without a hedge, average realized price is projected",
              "below current forward levels through the delivery window."],
             h=Inches(1.1))
footer(s, 6)

# ===========================================================================
# SLIDE 7 - BULLISH TAIL
# ===========================================================================
s = prs.slides.add_slide(BLANK)
bg(s, WHITE); topbar(s)
cy = title_block(s, "Bullish Tail", "El Nino - The Structural Wildcard")
lw = Inches(4.4)
pic_fit(s, f"{ASSETS}/elnino.png", MARGIN, cy, lw, Inches(2.7))
add_text(s, MARGIN, cy + Inches(2.7), lw, Inches(0.35),
         [[("El Nino probability, Q3 2026 (NOAA / IRI)", 9, GRAY2, False, True)]])
# right column
rx = MARGIN + lw + Inches(0.4)
rw = CONTENT_W - lw - Inches(0.4)
bullet_box(s, rx, cy, rw, Inches(1.2),
           ["Past strong El Ninos drove Arabica up 20-40% within 3-6 months when SE-Asia / Central-America supply was compromised."],
           size=12, bullet=None, header="HISTORICAL PRECEDENT", header_color=ORANGE, line_spacing=1.2)
# second-order effect chain
so_y = cy + Inches(1.15)
add_rect(s, rx, so_y, rw, Inches(1.7), GRAY1)
add_rect(s, rx, so_y, Inches(0.06), Inches(1.7), ORANGE)
bullet_box(s, rx + Inches(0.28), so_y + Inches(0.18), rw - Inches(0.5), Inches(1.5),
           [("SECOND-ORDER EFFECT", True),
            ("Vietnam Robusta shortfall  >  Arabica substitution demand  >  cross-elastic price support")],
           size=11, bullet=None, line_spacing=1.25, gap=Pt(6))
callout_black(s, MARGIN, cy + Inches(3.25), CONTENT_W,
              "THE CONVEXITY POINT",
              "This upside is the single most valuable optionality in the client's portfolio. We MUST NOT cap it.",
              h=Inches(0.75))
footer(s, 7)

# ===========================================================================
# SLIDE 8 - TECHNICAL READ
# ===========================================================================
s = prs.slides.add_slide(BLANK)
bg(s, WHITE); topbar(s)
cy = title_block(s, "Technical Analysis", "Where Price Is Now")
lw = Inches(6.4)
pic_fit(s, f"{ASSETS}/price_chart.png", MARGIN, cy, lw, Inches(2.9))
# right - regime framework
rx = MARGIN + lw + Inches(0.4)
rw = CONTENT_W - lw - Inches(0.4)
frame = [("Regime", "Downtrend, decelerating"),
         ("Structure", "Lower highs losing conviction"),
         ("Zone", "Multi-year support being tested"),
         ("Trigger", "Awaiting rejection / breakout confirm")]
fy = cy
for k, v in frame:
    add_rect(s, rx, fy, Inches(0.06), Inches(0.62), ORANGE)
    add_text(s, rx + Inches(0.16), fy, rw - Inches(0.2), Inches(0.62),
             [[(k.upper(), 10, ORANGE, True, False, 1.0)], [(v, 11, BLACK, False, False)]],
             line_spacing=1.0, space_after=Pt(0))
    fy += Inches(0.72)
# RSI note
callout_soft(s, MARGIN, cy + Inches(3.05), lw, "RSI",
             ["Potential bullish divergence: price makes lower lows,",
              "the indicator does not follow."], h=Inches(0.95), fill=GRAY1)
callout_black(s, rx, cy + Inches(3.05), rw,
              "VERDICT", "Selling futures at multi-year support is textbook bad timing.",
              h=Inches(0.95))
footer(s, 8)

# ===========================================================================
# SLIDE 9 - VOLATILITY READ
# ===========================================================================
s = prs.slides.add_slide(BLANK)
bg(s, WHITE); topbar(s)
cy = title_block(s, "Volatility", "Reading the Options Market")
lw = Inches(6.2)
pic_fit(s, f"{ASSETS}/vol.png", MARGIN, cy, lw, Inches(2.9))
rx = MARGIN + lw + Inches(0.4)
rw = CONTENT_W - lw - Inches(0.4)
add_rect(s, rx, cy, rw, Inches(2.9), GRAY1)
add_rect(s, rx, cy, Inches(0.06), Inches(2.9), ORANGE)
bullet_box(s, rx + Inches(0.28), cy + Inches(0.22), rw - Inches(0.5), Inches(2.5),
           [("When implied vol is RICH:", True),
            "Buying naked Puts is expensive",
            "Selling optionality via Accumulator is attractive",
            "",
            ("Strategic choice: BLEND, don't overpay", True)],
           size=11, bullet=None, line_spacing=1.15, gap=Pt(7))
callout_soft(s, MARGIN, cy + Inches(3.1), CONTENT_W, "STRATEGIC IMPLICATION",
             ["We BUY protection on 50% (Put) and SELL optionality on the other 50% (Accumulator).",
              "Net premium spend is materially lower than a plain vanilla Put on 100% of the volume."],
             h=Inches(1.15))
footer(s, 9)

# ===========================================================================
# SLIDE 10 - ALTERNATIVES CONSIDERED
# ===========================================================================
s = prs.slides.add_slide(BLANK)
bg(s, WHITE); topbar(s)
cy = title_block(s, "Decision Framework", "Alternatives Considered - and Why We Rejected Them")
styled_table(s, MARGIN, cy, CONTENT_W,
             ["Alternative", "Assessment", ""],
             [["Short futures (100%)", "Triggers margin calls on a rally - fails cash-flow constraint", "X"],
              ["Plain Put (100%)", "Overpays premium - IV is currently rich vs 1Y median", "X"],
              ["Knock-Out Put", "Barrier kills protection precisely when the market moves adversely", "X"],
              ["Accumulator only (no floor)", "No downside protection - base case leaves client naked", "X"],
              ["BLENDED HEDGE (Put + Accumulator)", "Cash-flow compatible / exploits vol / preserves El Nino upside", "OK"]],
             [Inches(3.4), CONTENT_W - Inches(4.2), Inches(0.8)],
             row_h=Inches(0.5), body_size=11, highlight_row=4)
callout_black(s, MARGIN, cy + Inches(3.05), CONTENT_W,
              "SELECTION LOGIC",
              "Every alternative was rejected for a specific reason tied to a specific client characteristic. This is elimination by fit.",
              h=Inches(0.75))
footer(s, 10)

# ===========================================================================
# SLIDE 11 - RECOMMENDED SOLUTION
# ===========================================================================
s = prs.slides.add_slide(BLANK)
bg(s, WHITE); topbar(s)
cy = title_block(s, "Recommendation", "The Blended Hedge - Structure Overview")
# total volume banner
add_rect(s, MARGIN, cy, CONTENT_W, Inches(0.55), BLACK)
add_text(s, MARGIN, cy + Inches(0.06), CONTENT_W, Inches(0.42),
         [[("50,000 BAGS TOTAL VOLUME  -  SPLIT 50 / 50", 18, WHITE, True, False)]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
half = (CONTENT_W - Inches(0.5)) / 2
leg_y = cy + Inches(0.75)
leg_h = Inches(2.55)
# Leg A
add_rect(s, MARGIN, leg_y, half, leg_h, GRAY1)
add_rect(s, MARGIN, leg_y, half, Inches(0.5), ORANGE)
add_text(s, MARGIN, leg_y + Inches(0.05), half, Inches(0.4),
         [[("LEG A  -  25,000 BAGS (50%)", 13, WHITE, True, False)]], align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
bullet_box(s, MARGIN + Inches(0.28), leg_y + Inches(0.65), half - Inches(0.5), Inches(1.8),
           [("PUT OPTION (ICE KC)", True),
            "Strike ~5% out-of-the-money",
            "Staggered expiries: Aug/26, Nov/26, Mar/27",
            "Purpose: floor guarantee, zero margin risk"],
           size=11, bullet=None, line_spacing=1.15, gap=Pt(6))
# Leg B
rx = MARGIN + half + Inches(0.5)
add_rect(s, rx, leg_y, half, leg_h, GRAY1)
add_rect(s, rx, leg_y, half, Inches(0.5), ORANGE_DEEP)
add_text(s, rx, leg_y + Inches(0.05), half, Inches(0.4),
         [[("LEG B  -  25,000 BAGS (50%)", 13, WHITE, True, False)]], align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
bullet_box(s, rx + Inches(0.28), leg_y + Inches(0.65), half - Inches(0.5), Inches(1.8),
           [("WEEKLY SELL ACCUMULATOR WITH FLOOR", True),
            "Base sell at the forward curve",
            "Enhancement ~10% above spot",
            "Floor prevents runaway accumulation",
            "Purpose: capture climate upside, weekly discipline"],
           size=11, bullet=None, line_spacing=1.15, gap=Pt(6))
callout_black(s, MARGIN, leg_y + leg_h + Inches(0.15), CONTENT_W,
              "HOW THE LEGS INTERACT",
              "Leg A pays when the market falls; Leg B pays when it rises. Together they cover both tails without capping either.",
              h=Inches(0.72))
footer(s, 11)

# ===========================================================================
# SLIDE 12 - PAYOFF SCENARIOS
# ===========================================================================
s = prs.slides.add_slide(BLANK)
bg(s, WHITE); topbar(s)
cy = title_block(s, "Payoff Analysis", "How the Structure Behaves - Three Scenarios",
                 "Anchor 160c/lb  |  Put strike 152c (~5% OTM)  |  Accum. base 160c  |  Enhancement 176c")
# two charts side by side
half = (CONTENT_W - Inches(0.5)) / 2
pic_fit(s, f"{ASSETS}/payoff_profile.png", MARGIN, cy, half, Inches(2.7))
pic_fit(s, f"{ASSETS}/scenario_bars.png", MARGIN + half + Inches(0.5), cy, half, Inches(2.7))
# scenario summary table
sy = cy + Inches(2.8)
styled_table(s, MARGIN, sy, CONTENT_W,
             ["Scenario", "Market path", "Blended avg", "Unhedged", "Delta"],
             [["Bearish (30%)", "-15% (~135c)", "~149c", "135c", "+14c  (protected)"],
              ["Base (50%)", "+/-5% (152-168c)", "~158c", "160c", "-2c  (insurance cost)"],
              ["Bullish (20%)", "+25% (~200c)", "~185c", "200c", "-15c  (but zero margin calls)"]],
             [Inches(2.0), Inches(2.6), Inches(1.9), Inches(1.6), CONTENT_W - Inches(8.1)],
             row_h=Inches(0.42), body_size=11)
callout_black(s, MARGIN, sy + Inches(1.55), CONTENT_W,
              "THE MATH", "Same expected price (~160.6c). ~40% less outcome volatility. That is 'protect the floor, ride the tail' in numbers.",
              h=Inches(0.62))
footer(s, 12)

# ===========================================================================
# SLIDE 13 - RISKS
# ===========================================================================
s = prs.slides.add_slide(BLANK)
bg(s, WHITE); topbar(s)
cy = title_block(s, "Risk Ownership", "Named Risks - For Both Sides of the Trade")
half = (CONTENT_W - Inches(0.5)) / 2
box_h = Inches(3.0)
# client
add_rect(s, MARGIN, cy, half, box_h, RED_SOFT)
add_rect(s, MARGIN, cy, Inches(0.06), box_h, RED)
marker_header(s, MARGIN + Inches(0.1), cy + Inches(0.14), half, "FOR THE CLIENT", color=RED)
bullet_box(s, MARGIN + Inches(0.28), cy + Inches(0.6), half - Inches(0.5), Inches(2.3),
           ["Put premium is real cash outflow, even if unexercised  (mitigant: 50% notional, OTM, staggered)",
            "Accumulator drift in a persistent downtrend  (mitigant: Floor caps accumulation)",
            "Basis risk: ICE Arabica vs Cerrado physical  (mitigant: local basis hedge if desired)"],
           size=11, line_spacing=1.12, gap=Pt(9))
# hedgepoint
rx = MARGIN + half + Inches(0.5)
add_rect(s, rx, cy, half, box_h, ORANGE_SOFT)
add_rect(s, rx, cy, Inches(0.06), box_h, ORANGE)
marker_header(s, rx + Inches(0.1), cy + Inches(0.14), half, "FOR HEDGEPOINT", color=ORANGE)
bullet_box(s, rx + Inches(0.28), cy + Inches(0.6), half - Inches(0.5), Inches(2.3),
           ["Book concentration if many producers run similar structures - short-vol book  (mitigant: dynamic re-hedge on delta/vega)",
            "Counterparty / physical delivery risk  (mitigant: KYC, credit review, physical guarantee)",
            "Reputational risk on a structured product  (mitigant: full suitability documentation)"],
           size=11, line_spacing=1.12, gap=Pt(9))
callout_black(s, MARGIN, cy + box_h + Inches(0.15), CONTENT_W,
              "PRINCIPLE", "Risks named upfront beat risks discovered under fire. Consultative sales owns the downside, not just the upside.",
              h=Inches(0.62))
footer(s, 13)

# ===========================================================================
# SLIDE 14 - WHY NOW
# ===========================================================================
s = prs.slides.add_slide(BLANK)
bg(s, WHITE); topbar(s)
cy = title_block(s, "Execution Timing", "Why This Structure, Why This Week")
col_w = (CONTENT_W - Inches(1.0)) / 3
xs = [MARGIN, MARGIN + col_w + Inches(0.5), MARGIN + 2*(col_w + Inches(0.5))]
cards = [("1", "TECHNICAL", ["Price near multi-year support", "> Bad time to lock a forward"]),
         ("2", "VOLATILITY", ["IV elevated but not extreme", "> Accumulator enhancement well priced"]),
         ("3", "FUNDAMENTAL", ["El Nino window (Q3'26) matches delivery cycle", "> Timing is not coincidental"])]
card_h = Inches(2.35)
for x, (num, hd, lines) in zip(xs, cards):
    add_rect(s, x, cy, col_w, card_h, GRAY1)
    add_rect(s, x, cy, col_w, Inches(0.08), ORANGE)
    add_text(s, x + Inches(0.25), cy + Inches(0.2), col_w - Inches(0.4), Inches(0.7),
             [[(num, 40, ORANGE, True, False)]])
    add_text(s, x + Inches(0.25), cy + Inches(0.95), col_w - Inches(0.4), Inches(0.35),
             [[(hd, 13, BLACK, True, False, 1.0)]])
    bullet_box(s, x + Inches(0.25), cy + Inches(1.35), col_w - Inches(0.45), Inches(0.9),
               lines, size=10.5, bullet=None, line_spacing=1.15, gap=Pt(5))
    if x != xs[-1]:
        arrow(s, x + col_w + Inches(0.08), cy + Inches(0.95), size=Inches(0.35))
callout_soft(s, MARGIN, cy + card_h + Inches(0.25), CONTENT_W, "INVALIDATION TRIGGER",
             ["IF implied vol collapses > 20% before execution, THEN rebalance toward more Put, less Accumulator.",
              "We do NOT abandon the thesis - we RECALIBRATE the allocation."],
             h=Inches(1.15))
footer(s, 14)

# ===========================================================================
# SLIDE 15 - CONCLUSION
# ===========================================================================
s = prs.slides.add_slide(BLANK)
bg(s, ORANGE)
tri = s.shapes.add_shape(MSO_SHAPE.RIGHT_TRIANGLE, Inches(7.5), Inches(3.0), Inches(5.833), Inches(4.5))
_set_fill(tri, ORANGE_DEEP); tri.fill.fore_color.rgb = ORANGE_DEEP; tri.line.fill.background()
add_text(s, MARGIN, Inches(0.55), CONTENT_W, Inches(0.3),
         [[("CLOSING", 11, WHITE, True, False, 2.0)]])
add_text(s, MARGIN, Inches(0.85), CONTENT_W, Inches(0.7),
         [[("The Ask", 38, WHITE, True, False)]])
add_rect(s, MARGIN, Inches(1.7), Inches(2.0), Pt(3), BLACK)
# white content panel
add_rect(s, MARGIN, Inches(2.0), Inches(7.8), Inches(4.0), WHITE)
bullet_box(s, MARGIN + Inches(0.35), Inches(2.25), Inches(7.2), Inches(3.6),
           [("RECOMMENDATION", True),
            "Approve the Blended Hedge on 50,000 bags of Arabica coffee.",
            "",
            ("EXPECTED OUTCOME", True),
            "Downside floor guaranteed on ~50% of the crop",
            "Full physical upside retained on the other ~50%",
            "Zero margin calls under any realistic scenario",
            "",
            ("NEXT STEPS", True),
            "1. Indicative pricing from the Trading desk",
            "2. Suitability documentation",
            "3. Staggered execution over 2-3 weeks",
            "4. Weekly monitoring cadence during the delivery window"],
           size=11.5, bullet=None, line_spacing=1.1, gap=Pt(3))
# quote box on right
callout_black(s, Inches(8.7), Inches(2.5), Inches(4.0),
              "", "The best hedge is not the cheapest one - it is the one the client can live with, in every scenario.",
              h=Inches(1.8))
add_text(s, Inches(8.7), Inches(4.7), Inches(4.0), Inches(1.2),
         [[("THANK YOU", 26, WHITE, True, False)], [("Questions?", 15, RGBColor(0xFF,0xE4,0xC9), False, True)]],
         line_spacing=1.1)
footer(s, 15, dark=True)

# ---------------------------------------------------------------------------
OUT_FILE = "/projects/sandbox/Hedgepoint_Arabica_Hedging_Business_Case.pptx"
prs.save(OUT_FILE)
print("Saved:", OUT_FILE, "with", len(prs.slides._sldIdLst), "slides")
