#!/usr/bin/env python3
"""
Generate Hedgepoint Business Case PowerPoint (.pptx) presentation.
Creates a valid OOXML .pptx file using only stdlib (zipfile + xml).
"""
import zipfile
import os
from xml.etree.ElementTree import Element, SubElement, tostring

# Constants
EMU = 914400  # EMUs per inch
SLIDE_W = int(13.333 * EMU)  # 16:9 widescreen
SLIDE_H = int(7.5 * EMU)

# Hedgepoint colors (RGB hex without #)
ORANGE = 'E37A1F'
ORANGE_DEEP = 'B85F14'
BLACK = '0A0A0A'
WHITE = 'FFFFFF'
GRAY1 = 'F5F5F5'
GRAY2 = '8C8C8C'
GREEN = '4CB889'
RED = 'E85D4A'
BLUE = '3D7FCC'

OUTPUT = '/projects/sandbox/Hedgepoint_Business_Case.pptx'

# Namespace map
NS = {
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
}

def ns(prefix, tag):
    return f'{{{NS[prefix]}}}{tag}'


def make_txBody(texts, font_size=1100, bold=False, color=BLACK, align='l'):
    """Create a txBody element with paragraphs."""
    txBody = Element(ns('a','txBody'))
    bodyPr = SubElement(txBody, ns('a','bodyPr'), wrap='square', rtlCol='0')
    SubElement(txBody, ns('a','lstStyle'))
    for txt in texts:
        p = SubElement(txBody, ns('a','p'))
        pPr = SubElement(p, ns('a','pPr'), algn=align)
        r = SubElement(p, ns('a','r'))
        rPr = SubElement(r, ns('a','rPr'), lang='en-US', sz=str(font_size), dirty='0')
        if bold:
            rPr.set('b', '1')
        solidFill = SubElement(rPr, ns('a','solidFill'))
        SubElement(solidFill, ns('a','srgbClr'), val=color)
        SubElement(r, ns('a','t')).text = txt
    return txBody


def make_shape(name, x, y, w, h, texts, font_size=1100, bold=False, color=BLACK, align='l', bg_color=None):
    """Create a shape (sp) element with text."""
    sp = Element(ns('p','sp'))
    nvSpPr = SubElement(sp, ns('p','nvSpPr'))
    cNvPr = SubElement(nvSpPr, ns('p','cNvPr'), id='0', name=name)
    SubElement(nvSpPr, ns('p','cNvSpPr'))
    SubElement(nvSpPr, ns('p','nvPr'))
    spPr = SubElement(sp, ns('p','spPr'))
    xfrm = SubElement(spPr, ns('a','xfrm'))
    SubElement(xfrm, ns('a','off'), x=str(x), y=str(y))
    SubElement(xfrm, ns('a','ext'), cx=str(w), cy=str(h))
    SubElement(spPr, ns('a','prstGeom'), prst='rect')
    if bg_color:
        solidFill = SubElement(spPr, ns('a','solidFill'))
        SubElement(solidFill, ns('a','srgbClr'), val=bg_color)
    txBody = make_txBody(texts, font_size, bold, color, align)
    sp.append(txBody)
    return sp


def make_orange_bar(y=0):
    """Top orange bar element."""
    return make_shape('bar', 0, y, SLIDE_W, int(0.04*SLIDE_H), [], bg_color=ORANGE)


def make_footer(slide_num, total=15):
    """Footer with branding and slide number."""
    footer_y = SLIDE_H - int(0.06*SLIDE_H)
    texts = [f'Hedgepoint Global Markets \u2014 Business Case                    {slide_num} / {total}']
    return make_shape('footer', int(0.05*SLIDE_W), footer_y, int(0.9*SLIDE_W), int(0.04*SLIDE_H),
                      texts, font_size=800, color=GRAY2, align='l')


def build_slide_xml(shapes):
    """Build complete slide XML."""
    sld = Element(ns('p','sld'))
    sld.set('xmlns:a', NS['a'])
    sld.set('xmlns:r', NS['r'])
    sld.set('xmlns:p', NS['p'])
    cSld = SubElement(sld, ns('p','cSld'))
    spTree = SubElement(cSld, ns('p','spTree'))
    nvGrpSpPr = SubElement(spTree, ns('p','nvGrpSpPr'))
    SubElement(nvGrpSpPr, ns('p','cNvPr'), id='1', name='')
    SubElement(nvGrpSpPr, ns('p','cNvGrpSpPr'))
    SubElement(nvGrpSpPr, ns('p','nvPr'))
    grpSpPr = SubElement(spTree, ns('p','grpSpPr'))
    xfrm = SubElement(grpSpPr, ns('a','xfrm'))
    SubElement(xfrm, ns('a','off'), x='0', y='0')
    SubElement(xfrm, ns('a','ext'), cx=str(SLIDE_W), cy=str(SLIDE_H))
    SubElement(xfrm, ns('a','chOff'), x='0', y='0')
    SubElement(xfrm, ns('a','chExt'), cx=str(SLIDE_W), cy=str(SLIDE_H))
    for shape in shapes:
        spTree.append(shape)
    return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + tostring(sld, encoding='unicode').encode('utf-8')


# ============================================================
# SLIDE CONTENT DEFINITIONS
# ============================================================

def slide_01_cover():
    """Slide 1 - Cover"""
    shapes = []
    # Full orange background
    shapes.append(make_shape('bg', 0, 0, SLIDE_W, SLIDE_H, [], bg_color=ORANGE))
    # Title block
    shapes.append(make_shape('title', int(0.08*SLIDE_W), int(0.25*SLIDE_H), int(0.7*SLIDE_W), int(0.15*SLIDE_H),
        ['STRATEGIC HEDGING FOR AN', 'ARABICA COFFEE PRODUCER'],
        font_size=3200, bold=True, color=WHITE, align='l'))
    shapes.append(make_shape('subtitle', int(0.08*SLIDE_W), int(0.45*SLIDE_H), int(0.7*SLIDE_W), int(0.08*SLIDE_H),
        ['Protecting the Floor, Preserving the Climate-Driven Upside'],
        font_size=1600, color=WHITE, align='l'))
    # Divider line (thin bar)
    shapes.append(make_shape('divider', int(0.08*SLIDE_W), int(0.43*SLIDE_H), int(0.08*SLIDE_W), int(0.005*SLIDE_H),
        [], bg_color=BLACK))
    # Bottom info
    shapes.append(make_shape('info', int(0.08*SLIDE_W), int(0.75*SLIDE_H), int(0.7*SLIDE_W), int(0.15*SLIDE_H),
        ['BUSINESS CASE \u2014 SALES & TRADING',
         'Candidate: [Your Name]',
         'Date: [Date]',
         'Confidential \u2014 For Discussion Purposes Only'],
        font_size=1000, color=WHITE, align='l'))
    # Logo text
    shapes.append(make_shape('logo', int(0.08*SLIDE_W), int(0.05*SLIDE_H), int(0.3*SLIDE_W), int(0.05*SLIDE_H),
        ['Hedgepoint\u00bb Global Markets'],
        font_size=1200, bold=True, color=WHITE, align='l'))
    return build_slide_xml(shapes)


def slide_02_executive_summary():
    """Slide 2 - Executive Summary"""
    shapes = [make_orange_bar(), make_footer(2)]
    shapes.append(make_shape('label', int(0.05*SLIDE_W), int(0.06*SLIDE_H), int(0.5*SLIDE_W), int(0.03*SLIDE_H),
        ['EXECUTIVE SUMMARY'], font_size=1000, bold=True, color=ORANGE))
    shapes.append(make_shape('title', int(0.05*SLIDE_W), int(0.09*SLIDE_H), int(0.7*SLIDE_W), int(0.05*SLIDE_H),
        ['The 60-Second Thesis'], font_size=2400, bold=True, color=BLACK))
    # Three columns
    col_w = int(0.28*SLIDE_W)
    col_y = int(0.20*SLIDE_H)
    col_h = int(0.30*SLIDE_H)
    shapes.append(make_shape('col1', int(0.05*SLIDE_W), col_y, col_w, col_h,
        ['CLIENT', '', 'Arabica Coffee Producer', '50,000 bags', 'Aug/26 \u2013 Mar/27', 'No margin-call tolerance'],
        font_size=1000, color=BLACK, bg_color=GRAY1))
    shapes.append(make_shape('col2', int(0.35*SLIDE_W), col_y, col_w, col_h,
        ['MARKET SHAPE', '', 'Bearish base case', '(Brazil record crop)', '', 'Bullish tail risk', '(El Ni\u00f1o Q3 2026)'],
        font_size=1000, color=BLACK, bg_color=GRAY1))
    shapes.append(make_shape('col3', int(0.65*SLIDE_W), col_y, col_w, col_h,
        ['RECOMMENDATION', '', 'BLENDED HEDGE:', '50% Put Option', '+ 50% Sell Accumulator', 'with Floor'],
        font_size=1000, color=BLACK, bg_color=GRAY1))
    # Impact box
    shapes.append(make_shape('impact', int(0.05*SLIDE_W), int(0.55*SLIDE_H), int(0.88*SLIDE_W), int(0.18*SLIDE_H),
        ['\u2713 Floor guaranteed on 100% of hedged volume',
         '\u2713 70\u201380% of climate rally captured through Accumulator',
         '\u2713 Zero margin-call exposure under any realistic scenario'],
        font_size=1100, color=BLACK, bg_color=GRAY1))
    # Tagline
    shapes.append(make_shape('tagline', int(0.05*SLIDE_W), int(0.78*SLIDE_H), int(0.88*SLIDE_W), int(0.06*SLIDE_H),
        ['"PROTECT THE FLOOR. RIDE THE TAIL."'],
        font_size=1400, bold=True, color=WHITE, align='c', bg_color=BLACK))
    return build_slide_xml(shapes)


def slide_03_client_profile():
    """Slide 3 - Client Profile"""
    shapes = [make_orange_bar(), make_footer(3)]
    shapes.append(make_shape('label', int(0.05*SLIDE_W), int(0.06*SLIDE_H), int(0.5*SLIDE_W), int(0.03*SLIDE_H),
        ['CLIENT PROFILE'], font_size=1000, bold=True, color=ORANGE))
    shapes.append(make_shape('title', int(0.05*SLIDE_W), int(0.09*SLIDE_H), int(0.7*SLIDE_W), int(0.05*SLIDE_H),
        ['Who We Are Serving'], font_size=2400, bold=True, color=BLACK))
    # KPI
    shapes.append(make_shape('kpi', int(0.05*SLIDE_W), int(0.18*SLIDE_H), int(0.3*SLIDE_W), int(0.12*SLIDE_H),
        ['50,000'], font_size=4400, bold=True, color=ORANGE, align='c'))
    shapes.append(make_shape('kpi_label', int(0.05*SLIDE_W), int(0.30*SLIDE_H), int(0.3*SLIDE_W), int(0.04*SLIDE_H),
        ['BAGS AT RISK'], font_size=1000, bold=True, color=BLACK, align='c'))
    # Table
    table_x = int(0.38*SLIDE_W)
    row_h = int(0.045*SLIDE_H)
    rows = [
        ('Business', 'Arabica coffee producer, Cerrado Mineiro'),
        ('Volume', '50,000 bags (~3,000 metric tons)'),
        ('Horizon', 'Aug/26 \u2013 Mar/27 (~7 months)'),
        ('Financial', 'Pre-financing OK; NO margin room'),
        ('Sophistication', 'Basic options literacy'),
        ('Objective', '"Protect from fall, don\'t cap climate rally"'),
    ]
    # Header
    shapes.append(make_shape('th', table_x, int(0.18*SLIDE_H), int(0.55*SLIDE_W), row_h,
        ['DIMENSION                              REALITY'],
        font_size=900, bold=True, color=WHITE, bg_color=BLACK))
    for i, (dim, val) in enumerate(rows):
        y = int(0.18*SLIDE_H) + row_h*(i+1)
        bg = GRAY1 if i % 2 == 0 else None
        shapes.append(make_shape(f'row{i}', table_x, y, int(0.55*SLIDE_W), row_h,
            [f'{dim}:  {val}'], font_size=900, color=BLACK, bg_color=bg))
    # Key insight box
    shapes.append(make_shape('insight', int(0.05*SLIDE_W), int(0.72*SLIDE_H), int(0.88*SLIDE_W), int(0.10*SLIDE_H),
        ['KEY INSIGHT: His constraint is NOT sophistication \u2014 it is CASH FLOW.',
         'Any product requiring margin calls fails the first filter.'],
        font_size=1100, bold=True, color=WHITE, bg_color=BLACK))
    return build_slide_xml(shapes)


def slide_04_real_question():
    """Slide 4 - The Real Question"""
    shapes = [make_orange_bar(), make_footer(4)]
    shapes.append(make_shape('label', int(0.05*SLIDE_W), int(0.06*SLIDE_H), int(0.5*SLIDE_W), int(0.03*SLIDE_H),
        ['DIAGNOSIS'], font_size=1000, bold=True, color=ORANGE))
    shapes.append(make_shape('title', int(0.05*SLIDE_W), int(0.09*SLIDE_H), int(0.8*SLIDE_W), int(0.05*SLIDE_H),
        ['What the Client Is Really Asking'], font_size=2400, bold=True, color=BLACK))
    # Left box - surface
    shapes.append(make_shape('surface_h', int(0.05*SLIDE_W), int(0.20*SLIDE_H), int(0.38*SLIDE_W), int(0.04*SLIDE_H),
        ['ON THE SURFACE'], font_size=1100, bold=True, color=ORANGE))
    shapes.append(make_shape('surface', int(0.05*SLIDE_W), int(0.25*SLIDE_H), int(0.38*SLIDE_W), int(0.15*SLIDE_H),
        ['"How do I hedge my coffee?"', '', '(Standard opening \u2014', ' simple question, complex need)'],
        font_size=1100, color=BLACK, bg_color=GRAY1))
    # Right box - real
    shapes.append(make_shape('real_h', int(0.50*SLIDE_W), int(0.20*SLIDE_H), int(0.44*SLIDE_W), int(0.04*SLIDE_H),
        ['WHAT HE\'S REALLY SAYING'], font_size=1100, bold=True, color=ORANGE))
    shapes.append(make_shape('real', int(0.50*SLIDE_W), int(0.25*SLIDE_H), int(0.44*SLIDE_W), int(0.25*SLIDE_H),
        ['1. "My margin is shrinking."',
         '',
         '2. "I don\'t want to miss the climate rally."',
         '',
         '3. "I can\'t afford a margin call."'],
        font_size=1100, color=BLACK, bg_color=GRAY1))
    # Arrow
    shapes.append(make_shape('arrow', int(0.44*SLIDE_W), int(0.30*SLIDE_H), int(0.05*SLIDE_W), int(0.04*SLIDE_H),
        ['\u00bb'], font_size=2800, bold=True, color=ORANGE, align='c'))
    # Translation box
    shapes.append(make_shape('translation', int(0.05*SLIDE_W), int(0.60*SLIDE_H), int(0.88*SLIDE_W), int(0.15*SLIDE_H),
        ['TRANSLATION FOR THE DESK:',
         '',
         'He needs INSURANCE, not a FORWARD SALE.',
         'Same price outcome \u2014 completely different product.',
         'This is a Sales conversation, not a Trading conversation.'],
        font_size=1100, color=WHITE, bg_color=BLACK))
    return build_slide_xml(shapes)


def slide_05_market_landscape():
    """Slide 5 - Market Landscape"""
    shapes = [make_orange_bar(), make_footer(5)]
    shapes.append(make_shape('label', int(0.05*SLIDE_W), int(0.06*SLIDE_H), int(0.5*SLIDE_W), int(0.03*SLIDE_H),
        ['MARKET LANDSCAPE'], font_size=1000, bold=True, color=ORANGE))
    shapes.append(make_shape('title', int(0.05*SLIDE_W), int(0.09*SLIDE_H), int(0.8*SLIDE_W), int(0.05*SLIDE_H),
        ['Arabica Coffee \u2014 Q3 2026'], font_size=2400, bold=True, color=BLACK))
    # Two-sided market header
    shapes.append(make_shape('header', int(0.05*SLIDE_W), int(0.17*SLIDE_H), int(0.88*SLIDE_W), int(0.04*SLIDE_H),
        ['A TWO-SIDED MARKET'], font_size=1400, bold=True, color=WHITE, align='c', bg_color=ORANGE))
    # Bearish column
    shapes.append(make_shape('bear_h', int(0.05*SLIDE_W), int(0.23*SLIDE_H), int(0.42*SLIDE_W), int(0.04*SLIDE_H),
        ['BEARISH BASE (60% probability)'], font_size=1100, bold=True, color=RED))
    shapes.append(make_shape('bear', int(0.05*SLIDE_W), int(0.28*SLIDE_H), int(0.42*SLIDE_W), int(0.25*SLIDE_H),
        ['\u2022 Brazil 26/27 record crop',
         '\u2022 Rebuilding global stocks',
         '\u2022 Producer selling pressure in Q3 harvest',
         '\u2022 Strong USD (DXY firm)',
         '\u2022 Coffee fundamentals "mostly bearish"'],
        font_size=1000, color=BLACK, bg_color=GRAY1))
    # Bullish column
    shapes.append(make_shape('bull_h', int(0.52*SLIDE_W), int(0.23*SLIDE_H), int(0.42*SLIDE_W), int(0.04*SLIDE_H),
        ['BULLISH TAIL (40% probability)'], font_size=1100, bold=True, color=GREEN))
    shapes.append(make_shape('bull', int(0.52*SLIDE_W), int(0.28*SLIDE_H), int(0.42*SLIDE_W), int(0.25*SLIDE_H),
        ['\u2022 El Ni\u00f1o intensification Q3\'26 (97% NOAA)',
         '\u2022 Vietnam Robusta at risk',
         '\u2022 Colombia mild Arabica threatened',
         '\u2022 Cross-elasticity price support',
         '\u2022 Harvest delay in Brazil (rain)'],
        font_size=1000, color=BLACK, bg_color=GRAY1))
    # Source
    shapes.append(make_shape('source', int(0.05*SLIDE_W), int(0.56*SLIDE_H), int(0.88*SLIDE_W), int(0.03*SLIDE_H),
        ['Source: Hedgepoint Market Intelligence Q2/Q3 2026; NOAA; IRI.'],
        font_size=800, color=GRAY2))
    # Insight
    shapes.append(make_shape('insight', int(0.05*SLIDE_W), int(0.62*SLIDE_H), int(0.88*SLIDE_W), int(0.12*SLIDE_H),
        ['FUNDAMENTAL READ:',
         'Base case bearish, tail case bullish. This asymmetric shape is exactly',
         'what an option-based hedge is built for \u2014 not futures.'],
        font_size=1100, color=WHITE, bg_color=BLACK))
    return build_slide_xml(shapes)


def slide_06_bearish_base():
    """Slide 6 - Bearish Base Case"""
    shapes = [make_orange_bar(), make_footer(6)]
    shapes.append(make_shape('label', int(0.05*SLIDE_W), int(0.06*SLIDE_H), int(0.5*SLIDE_W), int(0.03*SLIDE_H),
        ['BEARISH FUNDAMENTALS'], font_size=1000, bold=True, color=ORANGE))
    shapes.append(make_shape('title', int(0.05*SLIDE_W), int(0.09*SLIDE_H), int(0.8*SLIDE_W), int(0.05*SLIDE_H),
        ['Why the Base Case Points Down'], font_size=2400, bold=True, color=BLACK))
    # Table
    row_h = int(0.055*SLIDE_H)
    tx = int(0.05*SLIDE_W)
    tw = int(0.88*SLIDE_W)
    shapes.append(make_shape('th', tx, int(0.18*SLIDE_H), tw, row_h,
        ['FACTOR                                    SIGNAL              SOURCE'],
        font_size=900, bold=True, color=WHITE, bg_color=BLACK))
    rows = [
        'Brazil 26/27 crop                        \u25bc Record            Hedgepoint MI',
        'Global stocks trajectory                  \u25bc Rebuilding        Hedgepoint MI',
        'Producer selling pressure                 \u25bc High Q3/Q4        Seasonal',
        'USD Index (DXY)                           \u25bc Firm              Macro Q2/Q3',
        'Harvest delay (rain in Brazil)            \u25b2 Short-term vol    Weather',
    ]
    for i, row in enumerate(rows):
        y = int(0.18*SLIDE_H) + row_h*(i+1)
        bg = GRAY1 if i % 2 == 0 else None
        shapes.append(make_shape(f'r{i}', tx, y, tw, row_h, [row], font_size=900, color=BLACK, bg_color=bg))
    # Cost of inaction
    shapes.append(make_shape('cost', int(0.05*SLIDE_W), int(0.62*SLIDE_H), int(0.88*SLIDE_W), int(0.12*SLIDE_H),
        ['COST OF INACTION:',
         'Without a hedge, average realized price is projected BELOW current',
         'forward levels through the delivery window (Aug/26 \u2013 Mar/27).'],
        font_size=1100, color=WHITE, bg_color=BLACK))
    return build_slide_xml(shapes)


def slide_07_bullish_tail():
    """Slide 7 - Bullish Tail (El Nino)"""
    shapes = [make_orange_bar(), make_footer(7)]
    shapes.append(make_shape('label', int(0.05*SLIDE_W), int(0.06*SLIDE_H), int(0.5*SLIDE_W), int(0.03*SLIDE_H),
        ['BULLISH TAIL'], font_size=1000, bold=True, color=ORANGE))
    shapes.append(make_shape('title', int(0.05*SLIDE_W), int(0.09*SLIDE_H), int(0.8*SLIDE_W), int(0.05*SLIDE_H),
        ['El Ni\u00f1o \u2014 The Structural Wildcard'], font_size=2400, bold=True, color=BLACK))
    # Probability KPIs
    shapes.append(make_shape('noaa', int(0.05*SLIDE_W), int(0.20*SLIDE_H), int(0.20*SLIDE_W), int(0.12*SLIDE_H),
        ['97%'], font_size=4400, bold=True, color=ORANGE, align='c'))
    shapes.append(make_shape('noaa_l', int(0.05*SLIDE_W), int(0.32*SLIDE_H), int(0.20*SLIDE_W), int(0.03*SLIDE_H),
        ['NOAA probability'], font_size=900, color=GRAY2, align='c'))
    shapes.append(make_shape('iri', int(0.27*SLIDE_W), int(0.20*SLIDE_H), int(0.20*SLIDE_W), int(0.12*SLIDE_H),
        ['98%'], font_size=4400, bold=True, color=ORANGE, align='c'))
    shapes.append(make_shape('iri_l', int(0.27*SLIDE_W), int(0.32*SLIDE_H), int(0.20*SLIDE_W), int(0.03*SLIDE_H),
        ['IRI probability'], font_size=900, color=GRAY2, align='c'))
    # Effects
    shapes.append(make_shape('effects', int(0.52*SLIDE_W), int(0.20*SLIDE_H), int(0.42*SLIDE_W), int(0.30*SLIDE_H),
        ['EFFECTS ON COFFEE CROPS:',
         '',
         '\u2022 Caf\u00e9: Rains during Brazilian harvest; drier',
         '  climate in Central America and Asia',
         '',
         '\u2022 Historical precedent: strong El Ni\u00f1o \u2192',
         '  20\u201340% Arabica rally in 3\u20136 months',
         '',
         '\u2022 Second-order: Vietnam Robusta shortfall \u2192',
         '  substitution demand for Arabica'],
        font_size=1000, color=BLACK, bg_color=GRAY1))
    # Convexity point
    shapes.append(make_shape('convex', int(0.05*SLIDE_W), int(0.62*SLIDE_H), int(0.88*SLIDE_W), int(0.12*SLIDE_H),
        ['THE CONVEXITY POINT:',
         'This upside is the single most valuable optionality in the client\'s portfolio.',
         'We MUST NOT cap it. \u2014 Futures would destroy this value.'],
        font_size=1100, color=WHITE, bg_color=BLACK))
    return build_slide_xml(shapes)


def slide_08_technical():
    """Slide 8 - Technical Analysis"""
    shapes = [make_orange_bar(), make_footer(8)]
    shapes.append(make_shape('label', int(0.05*SLIDE_W), int(0.06*SLIDE_H), int(0.5*SLIDE_W), int(0.03*SLIDE_H),
        ['TECHNICAL ANALYSIS'], font_size=1000, bold=True, color=ORANGE))
    shapes.append(make_shape('title', int(0.05*SLIDE_W), int(0.09*SLIDE_H), int(0.8*SLIDE_W), int(0.05*SLIDE_H),
        ['Where Price Is Now'], font_size=2400, bold=True, color=BLACK))
    # Framework boxes
    fw_y = int(0.18*SLIDE_H)
    fw_h = int(0.06*SLIDE_H)
    fw_w = int(0.20*SLIDE_W)
    labels = ['REGIME', 'STRUCTURE', 'ZONES', 'TRIGGERS']
    descs = ['Downtrend\ndecelerating', 'Lower highs\nlosing conviction',
             'Multi-year\nsupport tested', 'Waiting for\nrejection/confirm']
    for i, (lab, desc) in enumerate(zip(labels, descs)):
        x = int(0.05*SLIDE_W) + i * int(0.235*SLIDE_W)
        shapes.append(make_shape(f'fw{i}', x, fw_y, fw_w, fw_h,
            [lab], font_size=1000, bold=True, color=WHITE, align='c', bg_color=ORANGE))
        shapes.append(make_shape(f'fwd{i}', x, fw_y + fw_h, fw_w, int(0.08*SLIDE_H),
            desc.split('\n'), font_size=900, color=BLACK, align='c', bg_color=GRAY1))
    # Chart description
    shapes.append(make_shape('chart', int(0.05*SLIDE_W), int(0.38*SLIDE_H), int(0.88*SLIDE_W), int(0.22*SLIDE_H),
        ['KC ARABICA \u2014 DAILY CHART (Illustrative)',
         '',
         '\u2022 Price approaching structural support (tested 2024\u20132025)',
         '\u2022 Sequence of lower highs losing conviction',
         '\u2022 RSI showing potential BULLISH DIVERGENCE:',
         '   Price makes lower lows, RSI makes higher lows',
         '',
         '\u2022 Implication: selling futures at support = bad timing',
         '\u2022 Asymmetric structure is the technically correct answer'],
        font_size=1000, color=BLACK, bg_color=GRAY1))
    # Timing verdict
    shapes.append(make_shape('verdict', int(0.05*SLIDE_W), int(0.65*SLIDE_H), int(0.88*SLIDE_W), int(0.10*SLIDE_H),
        ['TIMING VERDICT: Selling futures at a multi-year support is textbook bad timing.',
         'Asymmetric structures are the technically correct answer for this setup.'],
        font_size=1100, color=WHITE, bg_color=BLACK))
    return build_slide_xml(shapes)


def slide_09_volatility():
    """Slide 9 - Volatility Read"""
    shapes = [make_orange_bar(), make_footer(9)]
    shapes.append(make_shape('label', int(0.05*SLIDE_W), int(0.06*SLIDE_H), int(0.5*SLIDE_W), int(0.03*SLIDE_H),
        ['VOLATILITY'], font_size=1000, bold=True, color=ORANGE))
    shapes.append(make_shape('title', int(0.05*SLIDE_W), int(0.09*SLIDE_H), int(0.8*SLIDE_W), int(0.05*SLIDE_H),
        ['Reading the Options Market'], font_size=2400, bold=True, color=BLACK))
    # Left - vol description
    shapes.append(make_shape('vol_desc', int(0.05*SLIDE_W), int(0.18*SLIDE_H), int(0.42*SLIDE_W), int(0.30*SLIDE_H),
        ['IMPLIED vs. REALIZED VOLATILITY:',
         '',
         '\u2022 Implied vol currently ELEVATED vs. 1Y median',
         '',
         '\u2022 Market already pricing climate uncertainty',
         '',
         '\u2022 El Ni\u00f1o signal \u2192 typical vol premium in softs',
         '',
         '\u2022 Vol has NOT reached extreme levels yet',
         '  (room for further increase if shock materializes)'],
        font_size=1000, color=BLACK, bg_color=GRAY1))
    # Right - decision matrix
    shapes.append(make_shape('matrix_h', int(0.52*SLIDE_W), int(0.18*SLIDE_H), int(0.42*SLIDE_W), int(0.04*SLIDE_H),
        ['DECISION MATRIX (when IV is rich)'], font_size=1000, bold=True, color=WHITE, bg_color=ORANGE))
    shapes.append(make_shape('matrix', int(0.52*SLIDE_W), int(0.22*SLIDE_H), int(0.42*SLIDE_W), int(0.26*SLIDE_H),
        ['\u2717 Buying naked Puts \u2192 EXPENSIVE',
         '   (overpay for vol you\'re buying)',
         '',
         '\u2713 Selling optionality via Accumulator \u2192 ATTRACTIVE',
         '   (get paid for vol you\'re selling)',
         '',
         '\u21d2 STRATEGIC CHOICE:',
         '   BLEND \u2014 don\'t overpay on full volume'],
        font_size=1000, color=BLACK, bg_color=GRAY1))
    # Strategic implication
    shapes.append(make_shape('strat', int(0.05*SLIDE_W), int(0.55*SLIDE_H), int(0.88*SLIDE_W), int(0.12*SLIDE_H),
        ['STRATEGIC IMPLICATION:',
         'We BUY protection on 50% (Put) and SELL optionality on the other 50% (Accumulator).',
         'Net premium spend is materially lower than a plain vanilla Put on 100%.'],
        font_size=1100, color=WHITE, bg_color=BLACK))
    # Quote
    shapes.append(make_shape('quote', int(0.05*SLIDE_W), int(0.72*SLIDE_H), int(0.88*SLIDE_W), int(0.06*SLIDE_H),
        ['"When vol is rich, we don\'t pay it in full \u2014 we blend."'],
        font_size=1200, bold=True, color=ORANGE, align='c'))
    return build_slide_xml(shapes)


def slide_10_alternatives():
    """Slide 10 - Alternatives Considered"""
    shapes = [make_orange_bar(), make_footer(10)]
    shapes.append(make_shape('label', int(0.05*SLIDE_W), int(0.06*SLIDE_H), int(0.5*SLIDE_W), int(0.03*SLIDE_H),
        ['DECISION FRAMEWORK'], font_size=1000, bold=True, color=ORANGE))
    shapes.append(make_shape('title', int(0.05*SLIDE_W), int(0.09*SLIDE_H), int(0.88*SLIDE_W), int(0.05*SLIDE_H),
        ['Alternatives Considered \u2014 and Why We Rejected Them'], font_size=2200, bold=True, color=BLACK))
    # Table
    row_h = int(0.085*SLIDE_H)
    tx = int(0.05*SLIDE_W)
    tw = int(0.88*SLIDE_W)
    shapes.append(make_shape('th', tx, int(0.17*SLIDE_H), tw, int(0.04*SLIDE_H),
        ['ALTERNATIVE                                    REJECTED BECAUSE'],
        font_size=900, bold=True, color=WHITE, bg_color=BLACK))
    rows = [
        ('Short Futures (100%)', 'Triggers margin calls on rally. Fails cash-flow constraint.', RED),
        ('Plain Put (100%)', 'Overpays premium \u2014 IV currently rich vs. 1Y median.', RED),
        ('Knock-Out Put', 'Barrier kills protection when market moves adversely.', RED),
        ('Accumulator only (no floor)', 'No downside protection \u2014 base case leaves client naked.', RED),
    ]
    for i, (alt, reason, col) in enumerate(rows):
        y = int(0.21*SLIDE_H) + row_h*i
        bg = GRAY1 if i % 2 == 0 else None
        shapes.append(make_shape(f'alt{i}', tx, y, tw, row_h,
            [f'\u2717  {alt}', f'     {reason}'],
            font_size=950, color=BLACK, bg_color=bg))
    # Winner row
    win_y = int(0.21*SLIDE_H) + row_h*4
    shapes.append(make_shape('winner', tx, win_y, tw, row_h,
        ['\u2713  BLENDED HEDGE (Put + Accumulator with Floor)',
         '     \u2713 Cash-flow compatible  \u2713 Exploits vol environment  \u2713 Preserves El Ni\u00f1o optionality'],
        font_size=1000, bold=True, color=WHITE, bg_color=ORANGE))
    # Selection logic
    shapes.append(make_shape('logic', int(0.05*SLIDE_W), int(0.75*SLIDE_H), int(0.88*SLIDE_W), int(0.08*SLIDE_H),
        ['SELECTION LOGIC: Every alternative was rejected for a reason tied to a specific',
         'client characteristic. This is not preference \u2014 it is elimination by fit.'],
        font_size=1000, color=WHITE, bg_color=BLACK))
    return build_slide_xml(shapes)


def slide_11_recommendation():
    """Slide 11 - Recommended Solution"""
    shapes = [make_orange_bar(), make_footer(11)]
    shapes.append(make_shape('label', int(0.05*SLIDE_W), int(0.06*SLIDE_H), int(0.5*SLIDE_W), int(0.03*SLIDE_H),
        ['RECOMMENDATION'], font_size=1000, bold=True, color=ORANGE))
    shapes.append(make_shape('title', int(0.05*SLIDE_W), int(0.09*SLIDE_H), int(0.8*SLIDE_W), int(0.05*SLIDE_H),
        ['The Blended Hedge \u2014 Structure Overview'], font_size=2400, bold=True, color=BLACK))
    # Total volume KPI
    shapes.append(make_shape('vol_kpi', int(0.25*SLIDE_W), int(0.16*SLIDE_H), int(0.50*SLIDE_W), int(0.05*SLIDE_H),
        ['50,000 BAGS TOTAL VOLUME'], font_size=1400, bold=True, color=ORANGE, align='c'))
    # Leg A box
    leg_y = int(0.25*SLIDE_H)
    leg_h = int(0.38*SLIDE_H)
    shapes.append(make_shape('legA_h', int(0.05*SLIDE_W), leg_y, int(0.42*SLIDE_W), int(0.04*SLIDE_H),
        ['LEG A \u2014 25,000 BAGS (50%)'], font_size=1000, bold=True, color=WHITE, bg_color=ORANGE))
    shapes.append(make_shape('legA', int(0.05*SLIDE_W), leg_y+int(0.04*SLIDE_H), int(0.42*SLIDE_W), leg_h-int(0.04*SLIDE_H),
        ['PUT OPTION (ICE Arabica \u2014 KC)',
         '',
         '\u2022 Strike: ~5% out-of-the-money (~152\u00a2/lb)',
         '\u2022 Staggered expiries: Aug/26, Nov/26, Mar/27',
         '\u2022 Premium paid upfront',
         '',
         'PURPOSE:',
         '\u25aa Floor guarantee',
         '\u25aa Zero margin-call risk',
         '\u25aa If market falls \u2192 exercise',
         '\u25aa If market rallies \u2192 abandon (lose premium only)'],
        font_size=950, color=BLACK, bg_color=GRAY1))
    # Leg B box
    shapes.append(make_shape('legB_h', int(0.52*SLIDE_W), leg_y, int(0.42*SLIDE_W), int(0.04*SLIDE_H),
        ['LEG B \u2014 25,000 BAGS (50%)'], font_size=1000, bold=True, color=WHITE, bg_color=ORANGE))
    shapes.append(make_shape('legB', int(0.52*SLIDE_W), leg_y+int(0.04*SLIDE_H), int(0.42*SLIDE_W), leg_h-int(0.04*SLIDE_H),
        ['WEEKLY SELL ACCUMULATOR WITH FLOOR',
         '',
         '\u2022 Base sell price: forward curve (~160\u00a2/lb)',
         '\u2022 Enhancement level: +10% above spot (~176\u00a2/lb)',
         '\u2022 Floor: prevents runaway accumulation',
         '',
         'PURPOSE:',
         '\u25aa Capture climate upside week by week',
         '\u25aa Disciplined execution (not timing-dependent)',
         '\u25aa If market rises \u2192 enhancement activates',
         '\u25aa If market falls \u2192 floor prevents catastrophe'],
        font_size=950, color=BLACK, bg_color=GRAY1))
    # Interaction
    shapes.append(make_shape('interact', int(0.05*SLIDE_W), int(0.68*SLIDE_H), int(0.88*SLIDE_W), int(0.08*SLIDE_H),
        ['HOW THE LEGS INTERACT: Leg A pays when market FALLS. Leg B pays when market RISES.',
         'Together, they cover BOTH tails without capping either.'],
        font_size=1100, color=WHITE, bg_color=BLACK))
    return build_slide_xml(shapes)


def slide_12_payoff():
    """Slide 12 - Payoff Scenarios"""
    shapes = [make_orange_bar(), make_footer(12)]
    shapes.append(make_shape('label', int(0.05*SLIDE_W), int(0.06*SLIDE_H), int(0.5*SLIDE_W), int(0.03*SLIDE_H),
        ['PAYOFF ANALYSIS'], font_size=1000, bold=True, color=ORANGE))
    shapes.append(make_shape('title', int(0.05*SLIDE_W), int(0.09*SLIDE_H), int(0.88*SLIDE_W), int(0.05*SLIDE_H),
        ['How the Structure Behaves \u2014 Three Scenarios'], font_size=2200, bold=True, color=BLACK))
    # Reference line
    shapes.append(make_shape('ref', int(0.05*SLIDE_W), int(0.15*SLIDE_H), int(0.88*SLIDE_W), int(0.03*SLIDE_H),
        ['Ref. forward: 160\u00a2/lb  |  Put strike: 152\u00a2  |  Accum. base: 160\u00a2  |  Enhancement: 176\u00a2'],
        font_size=900, color=GRAY2))
    # Three scenario columns
    col_w = int(0.28*SLIDE_W)
    col_y = int(0.20*SLIDE_H)
    col_h = int(0.45*SLIDE_H)
    # Bearish
    shapes.append(make_shape('bear_h', int(0.05*SLIDE_W), col_y, col_w, int(0.04*SLIDE_H),
        ['BEARISH (30% prob.)'], font_size=1000, bold=True, color=WHITE, align='c', bg_color=RED))
    shapes.append(make_shape('bear', int(0.05*SLIDE_W), col_y+int(0.04*SLIDE_H), col_w, col_h,
        ['Market: ~135\u00a2/lb (\u221215%)',
         'Driver: Record crop confirms',
         '',
         'Leg A (Put): EXERCISED at 152\u00a2',
         '\u2192 Floor secured',
         '',
         'Leg B (Accum.): Floor activates',
         '\u2192 Sells at floor level (~140\u00a2)',
         '',
         '\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500',
         'AVG REALIZED: ~149\u00a2/lb',
         'vs. Unhedged: 135\u00a2',
         'DELTA: +14\u00a2 \u2713'],
        font_size=850, color=BLACK, bg_color=GRAY1))
    # Base
    shapes.append(make_shape('base_h', int(0.35*SLIDE_W), col_y, col_w, int(0.04*SLIDE_H),
        ['BASE CASE (50% prob.)'], font_size=1000, bold=True, color=WHITE, align='c', bg_color=GRAY2))
    shapes.append(make_shape('base', int(0.35*SLIDE_W), col_y+int(0.04*SLIDE_H), col_w, col_h,
        ['Market: 152\u2013168\u00a2/lb (\u00b15%)',
         'Driver: Sideways, mild pressure',
         '',
         'Leg A (Put): Expires cheap',
         '\u2192 Small premium loss (~3\u00a2)',
         '',
         'Leg B (Accum.): Sells at base',
         '\u2192 160\u00a2, rare enhancement',
         '',
         '\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500',
         'AVG REALIZED: ~158\u00a2/lb',
         'vs. Unhedged: 160\u00a2',
         'DELTA: \u22121.5\u00a2 (cost of insurance)'],
        font_size=850, color=BLACK, bg_color=GRAY1))
    # Bullish
    shapes.append(make_shape('bull_h', int(0.65*SLIDE_W), col_y, col_w, int(0.04*SLIDE_H),
        ['BULLISH TAIL (20% prob.)'], font_size=1000, bold=True, color=WHITE, align='c', bg_color=GREEN))
    shapes.append(make_shape('bull', int(0.65*SLIDE_W), col_y+int(0.04*SLIDE_H), col_w, col_h,
        ['Market: ~200\u00a2/lb (+25%)',
         'Driver: El Ni\u00f1o materializes',
         '',
         'Leg A (Put): Abandoned',
         '\u2192 Lose premium only (~3\u00a2)',
         '',
         'Leg B (Accum.): Enhancement!',
         '\u2192 Locks 176\u00a2 weekly',
         '',
         '\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500',
         'AVG REALIZED: ~185\u00a2/lb',
         'vs. Unhedged: 200\u00a2',
         'DELTA: \u221215\u00a2 (but NO margin calls)'],
        font_size=850, color=BLACK, bg_color=GRAY1))
    # Math insight
    shapes.append(make_shape('math', int(0.05*SLIDE_W), int(0.72*SLIDE_H), int(0.88*SLIDE_W), int(0.10*SLIDE_H),
        ['EXPECTED VALUE: Blended 160.7\u00a2 vs. Unhedged 160.5\u00a2 \u2014 Almost identical MEAN.',
         'VARIANCE: Blended \u03c3\u224814\u00a2 vs. Unhedged \u03c3\u224824\u00a2 \u2014 40% LESS volatility of outcome.',
         'Same expected price. Radically different risk profile. This is what "protect the floor" means in numbers.'],
        font_size=1000, color=WHITE, bg_color=BLACK))
    return build_slide_xml(shapes)


def slide_13_risks():
    """Slide 13 - Risks"""
    shapes = [make_orange_bar(), make_footer(13)]
    shapes.append(make_shape('label', int(0.05*SLIDE_W), int(0.06*SLIDE_H), int(0.5*SLIDE_W), int(0.03*SLIDE_H),
        ['RISK OWNERSHIP'], font_size=1000, bold=True, color=ORANGE))
    shapes.append(make_shape('title', int(0.05*SLIDE_W), int(0.09*SLIDE_H), int(0.88*SLIDE_W), int(0.05*SLIDE_H),
        ['Named Risks \u2014 For Both Sides of the Trade'], font_size=2200, bold=True, color=BLACK))
    # Client risks
    shapes.append(make_shape('cli_h', int(0.05*SLIDE_W), int(0.18*SLIDE_H), int(0.42*SLIDE_W), int(0.04*SLIDE_H),
        ['FOR THE CLIENT'], font_size=1000, bold=True, color=WHITE, bg_color=RED))
    shapes.append(make_shape('cli', int(0.05*SLIDE_W), int(0.22*SLIDE_H), int(0.42*SLIDE_W), int(0.35*SLIDE_H),
        ['1. Put premium is real cash outflow',
         '   even if unexercised',
         '   Mitigant: 50% notional only, OTM strike',
         '',
         '2. Accumulator drift in persistent downtrend',
         '   Mitigant: Floor feature caps downside',
         '   accumulation',
         '',
         '3. Basis risk: ICE Arabica vs. Cerrado',
         '   physical premium',
         '   Mitigant: basis lock available separately'],
        font_size=950, color=BLACK, bg_color=GRAY1))
    # Hedgepoint risks
    shapes.append(make_shape('hp_h', int(0.52*SLIDE_W), int(0.18*SLIDE_H), int(0.42*SLIDE_W), int(0.04*SLIDE_H),
        ['FOR HEDGEPOINT'], font_size=1000, bold=True, color=WHITE, bg_color=ORANGE))
    shapes.append(make_shape('hp', int(0.52*SLIDE_W), int(0.22*SLIDE_H), int(0.42*SLIDE_W), int(0.35*SLIDE_H),
        ['1. Book concentration \u2014 structural',
         '   short-vol if many similar deals',
         '   Mitigant: dynamic delta/vega re-hedge',
         '',
         '2. Counterparty / credit risk',
         '   Physical delivery commitment',
         '   Mitigant: KYC, credit line, guarantees',
         '',
         '3. Reputational risk on structured product',
         '   Mitigant: full suitability documentation',
         '   and risk disclosure'],
        font_size=950, color=BLACK, bg_color=GRAY1))
    # Principle
    shapes.append(make_shape('principle', int(0.05*SLIDE_W), int(0.62*SLIDE_H), int(0.88*SLIDE_W), int(0.10*SLIDE_H),
        ['PRINCIPLE: Risks named upfront > risks discovered under fire.',
         'Consultative sales owns the downside, not just the upside.'],
        font_size=1100, color=WHITE, bg_color=BLACK))
    return build_slide_xml(shapes)


def slide_14_why_now():
    """Slide 14 - Why Now"""
    shapes = [make_orange_bar(), make_footer(14)]
    shapes.append(make_shape('label', int(0.05*SLIDE_W), int(0.06*SLIDE_H), int(0.5*SLIDE_W), int(0.03*SLIDE_H),
        ['EXECUTION TIMING'], font_size=1000, bold=True, color=ORANGE))
    shapes.append(make_shape('title', int(0.05*SLIDE_W), int(0.09*SLIDE_H), int(0.8*SLIDE_W), int(0.05*SLIDE_H),
        ['Why This Structure, Why This Week'], font_size=2400, bold=True, color=BLACK))
    # Three pillars
    pil_w = int(0.27*SLIDE_W)
    pil_y = int(0.18*SLIDE_H)
    pil_h = int(0.35*SLIDE_H)
    pillars = [
        ('1. TECHNICAL', ['Price near multi-year support', '', '\u21d2 Bad time to lock a forward',
         '\u21d2 Good time for asymmetric', '  structures']),
        ('2. VOLATILITY', ['IV elevated but not extreme', '', '\u21d2 Accumulator enhancement',
         '  attractively priced', '\u21d2 Put affordable (not cheap)']),
        ('3. FUNDAMENTAL', ['El Ni\u00f1o window = Q3 2026', '= Client delivery cycle', '',
         '\u21d2 Timing alignment is NOT', '  coincidental']),
    ]
    for i, (hdr, lines) in enumerate(pillars):
        x = int(0.05*SLIDE_W) + i * int(0.31*SLIDE_W)
        shapes.append(make_shape(f'ph{i}', x, pil_y, pil_w, int(0.04*SLIDE_H),
            [hdr], font_size=1000, bold=True, color=WHITE, align='c', bg_color=ORANGE))
        shapes.append(make_shape(f'pb{i}', x, pil_y+int(0.04*SLIDE_H), pil_w, pil_h,
            lines, font_size=950, color=BLACK, bg_color=GRAY1))
    # Arrows between pillars
    for i in range(2):
        ax = int(0.05*SLIDE_W) + (i+1)*int(0.31*SLIDE_W) - int(0.03*SLIDE_W)
        shapes.append(make_shape(f'arr{i}', ax, int(0.30*SLIDE_H), int(0.03*SLIDE_W), int(0.05*SLIDE_H),
            ['\u00bb'], font_size=2000, bold=True, color=ORANGE, align='c'))
    # Invalidation trigger
    shapes.append(make_shape('invalid', int(0.05*SLIDE_W), int(0.60*SLIDE_H), int(0.88*SLIDE_W), int(0.15*SLIDE_H),
        ['INVALIDATION TRIGGER:',
         '',
         'IF: Implied vol collapses > 20% before execution',
         'THEN: Rebalance toward more Put, less Accumulator (e.g. 70/30)',
         '',
         'We do NOT abandon the thesis. We RECALIBRATE the allocation.'],
        font_size=1050, color=WHITE, bg_color=BLACK))
    return build_slide_xml(shapes)


def slide_15_conclusion():
    """Slide 15 - Conclusion"""
    shapes = []
    # Full orange background (like cover for symmetry)
    shapes.append(make_shape('bg', 0, 0, SLIDE_W, SLIDE_H, [], bg_color=ORANGE))
    # Logo
    shapes.append(make_shape('logo', int(0.08*SLIDE_W), int(0.05*SLIDE_H), int(0.3*SLIDE_W), int(0.04*SLIDE_H),
        ['Hedgepoint\u00bb Global Markets'], font_size=1100, bold=True, color=WHITE))
    # Section label
    shapes.append(make_shape('label', int(0.08*SLIDE_W), int(0.12*SLIDE_H), int(0.3*SLIDE_W), int(0.03*SLIDE_H),
        ['CLOSING'], font_size=1000, bold=True, color=WHITE))
    # Title
    shapes.append(make_shape('title', int(0.08*SLIDE_W), int(0.16*SLIDE_H), int(0.5*SLIDE_W), int(0.06*SLIDE_H),
        ['The Ask'], font_size=3200, bold=True, color=WHITE))
    # Content box (white on orange)
    shapes.append(make_shape('content', int(0.08*SLIDE_W), int(0.25*SLIDE_H), int(0.80*SLIDE_W), int(0.40*SLIDE_H),
        ['RECOMMENDATION:',
         'Approve the Blended Hedge on 50,000 bags of Arabica coffee.',
         '',
         'EXPECTED OUTCOME:',
         '\u2713 Downside floor guaranteed on ~50% of crop',
         '\u2713 Full physical upside retained on the other ~50%',
         '\u2713 Zero margin calls under any realistic scenario',
         '',
         'NEXT STEPS:',
         '1. Indicative pricing from Trading desk',
         '2. Suitability documentation and disclosures',
         '3. Staggered execution \u2014 2 to 3 weeks',
         '4. Weekly monitoring cadence during delivery window'],
        font_size=1100, color=BLACK, bg_color=WHITE))
    # Quote
    shapes.append(make_shape('quote', int(0.08*SLIDE_W), int(0.70*SLIDE_H), int(0.80*SLIDE_W), int(0.08*SLIDE_H),
        ['"The best hedge is not the cheapest one \u2014 it is the one',
         'the client can actually live with, in every scenario."'],
        font_size=1300, bold=True, color=WHITE, align='c'))
    # Thank you
    shapes.append(make_shape('thanks', int(0.08*SLIDE_W), int(0.82*SLIDE_H), int(0.80*SLIDE_W), int(0.08*SLIDE_H),
        ['THANK YOU', 'Questions?'],
        font_size=1800, bold=True, color=WHITE, align='c'))
    # Footer
    shapes.append(make_shape('foot', int(0.05*SLIDE_W), int(0.93*SLIDE_H), int(0.88*SLIDE_W), int(0.04*SLIDE_H),
        ['Hedgepoint Global Markets \u2014 Business Case                    15 / 15'],
        font_size=800, color=WHITE))
    return build_slide_xml(shapes)


# ============================================================
# PPTX ASSEMBLY (OOXML ZIP structure)
# ============================================================

def create_pptx():
    """Assemble the complete .pptx file."""
    slides_data = [
        slide_01_cover(),
        slide_02_executive_summary(),
        slide_03_client_profile(),
        slide_04_real_question(),
        slide_05_market_landscape(),
        slide_06_bearish_base(),
        slide_07_bullish_tail(),
        slide_08_technical(),
        slide_09_volatility(),
        slide_10_alternatives(),
        slide_11_recommendation(),
        slide_12_payoff(),
        slide_13_risks(),
        slide_14_why_now(),
        slide_15_conclusion(),
    ]
    num_slides = len(slides_data)

    # [Content_Types].xml
    content_types = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    content_types += '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    content_types += '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    content_types += '<Default Extension="xml" ContentType="application/xml"/>'
    content_types += '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
    for i in range(1, num_slides+1):
        content_types += f'<Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
    content_types += '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
    content_types += '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
    content_types += '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
    content_types += '</Types>'

    # _rels/.rels
    root_rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    root_rels += '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    root_rels += '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
    root_rels += '</Relationships>'

    # ppt/_rels/presentation.xml.rels
    pres_rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    pres_rels += '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    for i in range(1, num_slides+1):
        pres_rels += f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{i}.xml"/>'
    pres_rels += f'<Relationship Id="rId{num_slides+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>'
    pres_rels += f'<Relationship Id="rId{num_slides+2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>'
    pres_rels += '</Relationships>'

    # presentation.xml
    pres_xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    pres_xml += '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
    pres_xml += f'<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId{num_slides+1}"/></p:sldMasterIdLst>'
    pres_xml += '<p:sldIdLst>'
    for i in range(1, num_slides+1):
        pres_xml += f'<p:sldId id="{255+i}" r:id="rId{i}"/>'
    pres_xml += '</p:sldIdLst>'
    pres_xml += f'<p:sldSz cx="{SLIDE_W}" cy="{SLIDE_H}"/>'
    pres_xml += f'<p:notesSz cx="{SLIDE_H}" cy="{SLIDE_W}"/>'
    pres_xml += '</p:presentation>'

    return slides_data, content_types, root_rels, pres_rels, pres_xml


def get_slide_layout():
    """Minimal slideLayout1.xml"""
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank">
<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
</p:sldLayout>'''


def get_slide_master():
    """Minimal slideMaster1.xml"""
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
</p:sldMaster>'''


def get_theme():
    """Minimal theme with Hedgepoint colors."""
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Hedgepoint">
<a:themeElements>
<a:clrScheme name="Hedgepoint">
<a:dk1><a:srgbClr val="{BLACK}"/></a:dk1>
<a:lt1><a:srgbClr val="{WHITE}"/></a:lt1>
<a:dk2><a:srgbClr val="1F1F1F"/></a:dk2>
<a:lt2><a:srgbClr val="{GRAY1}"/></a:lt2>
<a:accent1><a:srgbClr val="{ORANGE}"/></a:accent1>
<a:accent2><a:srgbClr val="{ORANGE_DEEP}"/></a:accent2>
<a:accent3><a:srgbClr val="{GREEN}"/></a:accent3>
<a:accent4><a:srgbClr val="{RED}"/></a:accent4>
<a:accent5><a:srgbClr val="{BLUE}"/></a:accent5>
<a:accent6><a:srgbClr val="{GRAY2}"/></a:accent6>
<a:hlink><a:srgbClr val="{ORANGE}"/></a:hlink>
<a:folHlink><a:srgbClr val="{ORANGE_DEEP}"/></a:folHlink>
</a:clrScheme>
<a:fontScheme name="Hedgepoint">
<a:majorFont><a:latin typeface="Inter"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
<a:minorFont><a:latin typeface="Inter"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
</a:fontScheme>
<a:fmtScheme name="Office">
<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
</a:fmtScheme>
</a:themeElements>
</a:theme>'''


def get_slide_rels(slide_num):
    """Relationship file for each slide."""
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>'''


def get_slide_master_rels():
    """Relationship file for slide master."""
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>'''


def get_slide_layout_rels():
    """Relationship file for slide layout."""
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>'''


# ============================================================
# MAIN - Write the .pptx file
# ============================================================

if __name__ == '__main__':
    slides_data, content_types, root_rels, pres_rels, pres_xml = create_pptx()
    num_slides = len(slides_data)

    with zipfile.ZipFile(OUTPUT, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', content_types)
        z.writestr('_rels/.rels', root_rels)
        z.writestr('ppt/presentation.xml', pres_xml)
        z.writestr('ppt/_rels/presentation.xml.rels', pres_rels)
        z.writestr('ppt/theme/theme1.xml', get_theme())
        z.writestr('ppt/slideMasters/slideMaster1.xml', get_slide_master())
        z.writestr('ppt/slideMasters/_rels/slideMaster1.xml.rels', get_slide_master_rels())
        z.writestr('ppt/slideLayouts/slideLayout1.xml', get_slide_layout())
        z.writestr('ppt/slideLayouts/_rels/slideLayout1.xml.rels', get_slide_layout_rels())

        for i, slide_xml in enumerate(slides_data, 1):
            z.writestr(f'ppt/slides/slide{i}.xml', slide_xml)
            z.writestr(f'ppt/slides/_rels/slide{i}.xml.rels', get_slide_rels(i))

    file_size = os.path.getsize(OUTPUT)
    print(f'SUCCESS: Created {OUTPUT}')
    print(f'  Slides: {num_slides}')
    print(f'  File size: {file_size:,} bytes ({file_size/1024:.1f} KB)')
