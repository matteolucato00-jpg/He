#!/usr/bin/env python3
"""Hedgepoint Business Case - v2 generator with real vector charts.
Builds a valid .pptx from scratch using only stdlib (zipfile + string XML)."""
import zipfile, os

EMU = 914400
SLIDE_W = int(13.333 * EMU)
SLIDE_H = int(7.5 * EMU)

# Hedgepoint palette
ORANGE = 'E37A1F'
ORANGE_D = 'B85F14'
ORANGE_L = 'FBEBD9'
BLACK = '141414'
INK = '1A1A1A'
WHITE = 'FFFFFF'
GRAY1 = 'F4F4F4'
GRAY2 = '8C8C8C'
GRAY3 = 'D9D9D9'
GREEN = '2FA36B'
RED = 'D65440'
BLUE = '3D7FCC'
FONT = 'Arial'

OUT = '/projects/sandbox/Hedgepoint_Business_Case.pptx'

_id = [1]
def nid():
    _id[0] += 1
    return _id[0]

def esc(s):
    return (s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
             .replace('"', '&quot;'))

def E(v):  # percent of width
    return int(v * SLIDE_W)
def Y(v):  # percent of height
    return int(v * SLIDE_H)
def PT(p): # points to EMU (line width)
    return int(p * 12700)



def runs(paras):
    """paras: list of dicts {t, sz, b, color, algn, spc, it}."""
    out = []
    for p in paras:
        t = p.get('t', '')
        sz = p.get('sz', 1100)
        b = '1' if p.get('b') else '0'
        it = '1' if p.get('it') else '0'
        color = p.get('color', INK)
        algn = p.get('algn', 'l')
        spc = p.get('spc', 300)
        out.append(
            f'<a:p><a:pPr algn="{algn}"><a:spcBef><a:spcPts val="{spc}"/></a:spcBef></a:pPr>'
            f'<a:r><a:rPr lang="en-US" sz="{sz}" b="{b}" i="{it}" dirty="0">'
            f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
            f'<a:latin typeface="{FONT}"/></a:rPr>'
            f'<a:t>{esc(t)}</a:t></a:r></a:p>')
    if not out:
        out.append('<a:p><a:endParaRPr lang="en-US"/></a:p>')
    return ''.join(out)


def box(x, y, w, h, paras, fill=None, rounded=False, anchor='t',
        line=None, line_w=1, lIns=91440, tIns=54864, shadow=False):
    """Rectangle/roundRect text box."""
    geom = 'roundRect' if rounded else 'rect'
    fillxml = f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>' if fill else '<a:noFill/>'
    linexml = ''
    if line:
        linexml = f'<a:ln w="{PT(line_w)}"><a:solidFill><a:srgbClr val="{line}"/></a:solidFill></a:ln>'
    adj = '<a:avLst><a:gd name="adj" fmla="val 6000"/></a:avLst>' if rounded else '<a:avLst/>'
    return (
        f'<p:sp><p:nvSpPr><p:cNvPr id="{nid()}" name="b"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'
        f'<a:prstGeom prst="{geom}">{adj}</a:prstGeom>{fillxml}{linexml}</p:spPr>'
        f'<p:txBody><a:bodyPr wrap="square" lIns="{lIns}" tIns="{tIns}" rIns="{lIns}" '
        f'bIns="{tIns}" anchor="{anchor}"><a:normAutofit/></a:bodyPr><a:lstStyle/>'
        f'{runs(paras)}</p:txBody></p:sp>')



def accent_bar(x, y, h, color=ORANGE, w=None):
    """Thin vertical accent bar."""
    w = w or E(0.006)
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{nid()}" name="acc"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
            f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill></p:spPr>'
            f'<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>')


def hline(x, y, w, color=GRAY3, wpt=1):
    return (f'<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="{nid()}" name="l"/><p:cNvCxnSpPr/>'
            f'<p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="{x}" y="{y}"/>'
            f'<a:ext cx="{w}" cy="0"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom>'
            f'<a:ln w="{PT(wpt)}"><a:solidFill><a:srgbClr val="{color}"/></a:solidFill></a:ln>'
            f'</p:spPr></p:cxnSp>')


def top_bar():
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{nid()}" name="tb"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{SLIDE_W}" cy="{Y(0.018)}"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
            f'<a:solidFill><a:srgbClr val="{ORANGE}"/></a:solidFill></p:spPr>'
            f'<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>')


def header(label, title):
    """Standard slide header: orange label + bold title + accent + divider."""
    s = [top_bar()]
    s.append(box(E(0.05), Y(0.07), E(0.9), Y(0.035),
                 [{'t': label, 'sz': 1050, 'b': True, 'color': ORANGE, 'spc': 0}], lIns=0))
    s.append(box(E(0.05), Y(0.105), E(0.9), Y(0.07),
                 [{'t': title, 'sz': 2600, 'b': True, 'color': BLACK, 'spc': 0}], lIns=0))
    s.append(hline(E(0.05), Y(0.185), E(0.16), ORANGE, 2.5))
    return s


def footer(n, total=15):
    return box(E(0.05), Y(0.94), E(0.9), Y(0.04),
               [{'t': f'Hedgepoint Global Markets  \u2014  Business Case          {n} / {total}',
                 'sz': 800, 'color': GRAY2, 'spc': 0}], lIns=0)



def polyline(px, py, pw, ph, pts, color, wpt=3, dash=False):
    """Draw a polyline. pts: list of (rx,ry) relative to path box (0..pw, 0..ph)."""
    path = f'<a:moveTo><a:pt x="{pts[0][0]}" y="{pts[0][1]}"/></a:moveTo>'
    for (rx, ry) in pts[1:]:
        path += f'<a:lnTo><a:pt x="{rx}" y="{ry}"/></a:lnTo>'
    dashxml = '<a:prstDash val="dash"/>' if dash else '<a:prstDash val="solid"/>'
    return (
        f'<p:sp><p:nvSpPr><p:cNvPr id="{nid()}" name="pl"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr><a:xfrm><a:off x="{px}" y="{py}"/><a:ext cx="{pw}" cy="{ph}"/></a:xfrm>'
        f'<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>'
        f'<a:rect l="0" t="0" r="0" b="0"/><a:pathLst>'
        f'<a:path w="{pw}" h="{ph}">{path}</a:path></a:pathLst></a:custGeom>'
        f'<a:noFill/><a:ln w="{PT(wpt)}" cap="rnd">'
        f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>{dashxml}'
        f'<a:round/></a:ln></p:spPr>'
        f'<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>')


def data_pts(pw, ph, xs, ys, xmin, xmax, ymin, ymax):
    """Map data to relative path coords (y inverted)."""
    out = []
    for x, y in zip(xs, ys):
        rx = int((x - xmin) / (xmax - xmin) * pw)
        ry = int(ph - (y - ymin) / (ymax - ymin) * ph)
        out.append((rx, ry))
    return out


def marker(cx, cy, r, color):
    """Small filled circle marker (cx,cy = center absolute EMU)."""
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{nid()}" name="m"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{cx-r}" y="{cy-r}"/><a:ext cx="{2*r}" cy="{2*r}"/></a:xfrm>'
            f'<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>'
            f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
            f'<a:ln w="{PT(1)}"><a:solidFill><a:srgbClr val="{WHITE}"/></a:solidFill></a:ln>'
            f'</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>')



def vbar(x, y, w, h, color, rounded=True):
    """Vertical bar (rectangle)."""
    geom = 'roundRect' if rounded else 'rect'
    adj = '<a:avLst><a:gd name="adj" fmla="val 12000"/></a:avLst>' if rounded else '<a:avLst/>'
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{nid()}" name="bar"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'
            f'<a:prstGeom prst="{geom}">{adj}</a:prstGeom>'
            f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill></p:spPr>'
            f'<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>')


def zone_rect(x, y, w, h, color, alpha=30):
    """Semi-transparent shaded zone."""
    a = int(alpha * 1000)
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{nid()}" name="z"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
            f'<a:solidFill><a:srgbClr val="{color}"><a:alpha val="{a}"/></a:srgbClr></a:solidFill>'
            f'</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>')


def chart_frame(px, py, pw, ph, bg=WHITE):
    """Plot background + left/bottom axis lines."""
    s = [box(px, py, pw, ph, [], fill=bg, line=GRAY3, line_w=1)]
    s.append(hline(px, py + ph, pw, GRAY2, 1.25))              # x axis
    s.append(hline(px, py, 0, GRAY2, 0))                       # placeholder
    # y axis as thin vertical rect
    s.append(f'<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="{nid()}" name="ya"/><p:cNvCxnSpPr/>'
             f'<p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="{px}" y="{py}"/>'
             f'<a:ext cx="0" cy="{ph}"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom>'
             f'<a:ln w="{PT(1.25)}"><a:solidFill><a:srgbClr val="{GRAY2}"/></a:solidFill></a:ln>'
             f'</p:spPr></p:cxnSp>')
    return s


def legend_item(x, y, color, label):
    s = [box(x, y, E(0.025), Y(0.02), [], fill=color, rounded=True)]
    s.append(box(x + E(0.03), y - Y(0.008), E(0.22), Y(0.035),
                 [{'t': label, 'sz': 900, 'color': INK, 'spc': 0}], lIns=0, anchor='ctr'))
    return s



def slide_xml(shapes):
    body = ''.join(shapes)
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:cSld><p:spTree>'
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/>'
        f'<a:ext cx="{SLIDE_W}" cy="{SLIDE_H}"/><a:chOff x="0" y="0"/>'
        f'<a:chExt cx="{SLIDE_W}" cy="{SLIDE_H}"/></a:xfrm></p:grpSpPr>'
        f'{body}</p:spTree></p:cSld>'
        '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>')


def full_bg(color):
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{nid()}" name="bg"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{SLIDE_W}" cy="{SLIDE_H}"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
            f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill></p:spPr>'
            f'<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>')



def s01_cover():
    s = [full_bg(ORANGE_D)]
    # darker diagonal band via a big rounded rect accent
    s.append(box(0, 0, E(0.62), SLIDE_H, [], fill=ORANGE))
    s.append(box(E(0.07), Y(0.06), E(0.5), Y(0.05),
                 [{'t': 'Hedgepoint \u00bb  GLOBAL MARKETS', 'sz': 1200, 'b': True, 'color': WHITE, 'spc': 0}], lIns=0))
    s.append(accent_bar(E(0.07), Y(0.30), Y(0.20), BLACK, E(0.008)))
    s.append(box(E(0.09), Y(0.28), E(0.8), Y(0.20),
                 [{'t': 'STRATEGIC HEDGING FOR', 'sz': 3400, 'b': True, 'color': WHITE, 'spc': 0},
                  {'t': 'AN ARABICA COFFEE PRODUCER', 'sz': 3400, 'b': True, 'color': WHITE, 'spc': 200}], lIns=0))
    s.append(box(E(0.09), Y(0.50), E(0.72), Y(0.07),
                 [{'t': 'Protecting the Floor, Preserving the Climate-Driven Upside',
                   'sz': 1500, 'it': True, 'color': WHITE, 'spc': 0}], lIns=0))
    s.append(hline(E(0.09), Y(0.49), E(0.30), WHITE, 1.5))
    s.append(box(E(0.09), Y(0.80), E(0.8), Y(0.15),
                 [{'t': 'BUSINESS CASE  \u2014  SALES & TRADING INTERNSHIP 2026', 'sz': 1050, 'b': True, 'color': WHITE, 'spc': 0},
                  {'t': 'Candidate: [Your Name]   \u00b7   [Date]', 'sz': 1000, 'color': WHITE, 'spc': 200},
                  {'t': 'Confidential \u2014 For Discussion Purposes Only', 'sz': 850, 'color': ORANGE_L, 'spc': 120}], lIns=0))
    return slide_xml(s)



def kpi_card(x, y, w, h, big, small, accent=ORANGE):
    s = [box(x, y, w, h, [], fill=GRAY1, rounded=True)]
    s.append(accent_bar(x, y + Y(0.02), h - Y(0.04), accent, E(0.005)))
    s.append(box(x + E(0.01), y + Y(0.015), w - E(0.02), h * 0.6,
                 [{'t': big, 'sz': 3200, 'b': True, 'color': accent, 'spc': 0, 'algn': 'ctr'}], anchor='ctr', lIns=0))
    s.append(box(x + E(0.01), y + h * 0.62, w - E(0.02), h * 0.34,
                 [{'t': small, 'sz': 950, 'b': True, 'color': INK, 'spc': 0, 'algn': 'ctr'}], anchor='t', lIns=0))
    return s


def label_card(x, y, w, h, title, lines, tcolor=ORANGE, fill=GRAY1):
    s = [box(x, y, w, h, [], fill=fill, rounded=True)]
    s.append(box(x + E(0.008), y + Y(0.018), w - E(0.016), Y(0.04),
                 [{'t': title, 'sz': 1150, 'b': True, 'color': tcolor, 'spc': 0}]))
    paras = [{'t': ln, 'sz': 1000, 'color': INK, 'spc': 260} for ln in lines]
    s.append(box(x + E(0.008), y + Y(0.06), w - E(0.016), h - Y(0.07), paras))
    return s


def callout(x, y, w, h, lines, fill=BLACK, tcolor=WHITE, title=None, tsize=1050):
    s = [box(x, y, w, h, [], fill=fill, rounded=True)]
    s.append(accent_bar(x, y + Y(0.012), h - Y(0.024), ORANGE, E(0.006)))
    paras = []
    if title:
        paras.append({'t': title, 'sz': 1100, 'b': True, 'color': ORANGE, 'spc': 0})
    for ln in lines:
        paras.append({'t': ln, 'sz': tsize, 'color': tcolor, 'spc': 220})
    s.append(box(x + E(0.015), y, w - E(0.025), h, paras, anchor='ctr'))
    return s



def s02_exec():
    s = header('EXECUTIVE SUMMARY', 'The 60-Second Thesis')
    cw = E(0.283); cy = Y(0.22); ch = Y(0.34); gap = E(0.022)
    x0 = E(0.05)
    s += label_card(x0, cy, cw, ch, 'CLIENT',
                    ['Arabica coffee producer', '50,000 bags', 'Aug/26 \u2013 Mar/27',
                     'No margin-call tolerance'])
    s += label_card(x0 + cw + gap, cy, cw, ch, 'MARKET SHAPE',
                    ['Bearish base case', '(Brazil record crop)', '+ Bullish tail risk',
                     '(El Ni\u00f1o, Q3 2026)'])
    s += label_card(x0 + 2 * (cw + gap), cy, cw, ch, 'RECOMMENDATION',
                    ['BLENDED HEDGE:', '50% Put Option', '+ 50% Sell Accumulator', 'with Floor'],
                    tcolor=ORANGE, fill=ORANGE_L)
    s += callout(E(0.05), Y(0.585), E(0.9), Y(0.19),
                 ['\u2713  Floor guaranteed on 100% of hedged volume',
                  '\u2713  70\u201380% of the climate rally captured via the Accumulator',
                  '\u2713  Zero margin-call exposure under any realistic scenario'],
                 title='IMPACT')
    s.append(box(E(0.05), Y(0.80), E(0.9), Y(0.08),
                 [{'t': '\u201cPROTECT THE FLOOR.  RIDE THE TAIL.\u201d', 'sz': 1600, 'b': True,
                   'color': ORANGE, 'spc': 0, 'algn': 'ctr'}], anchor='ctr'))
    s.append(footer(2))
    return slide_xml(s)



def data_row(x, y, w, h, dim, val, idx):
    fill = GRAY1 if idx % 2 == 0 else WHITE
    s = [box(x, y, w, h, [], fill=fill)]
    s.append(box(x + E(0.01), y, E(0.16), h,
                 [{'t': dim, 'sz': 950, 'b': True, 'color': INK, 'spc': 0}], anchor='ctr', lIns=0))
    s.append(box(x + E(0.19), y, w - E(0.20), h,
                 [{'t': val, 'sz': 950, 'color': INK, 'spc': 0}], anchor='ctr', lIns=0))
    return s


def s03_client():
    s = header('CLIENT PROFILE', 'Who We Are Serving')
    # KPI on left
    s += kpi_card(E(0.05), Y(0.22), E(0.26), Y(0.40), '50,000', 'BAGS AT RISK\n(~3,000 mt)')
    # table on right
    tx = E(0.35); tw = E(0.60); ty = Y(0.22); rh = Y(0.062)
    s.append(box(tx, ty, tw, rh, [], fill=BLACK))
    s.append(box(tx + E(0.01), ty, E(0.16), rh, [{'t': 'DIMENSION', 'sz': 900, 'b': True, 'color': WHITE, 'spc': 0}], anchor='ctr', lIns=0))
    s.append(box(tx + E(0.19), ty, tw - E(0.20), rh, [{'t': 'REALITY', 'sz': 900, 'b': True, 'color': WHITE, 'spc': 0}], anchor='ctr', lIns=0))
    rows = [('Business', 'Arabica coffee producer, Cerrado Mineiro'),
            ('Volume', '50,000 bags (~3,000 metric tons)'),
            ('Horizon', 'Aug/26 \u2013 Mar/27 (~7 months)'),
            ('Financial', 'Pre-financing OK; NO margin-call room'),
            ('Sophistication', 'Basic options literacy'),
            ('Objective', 'Protect from a fall; keep climate upside')]
    for i, (d, v) in enumerate(rows):
        s += data_row(tx, ty + rh * (i + 1), tw, rh, d, v, i)
    s += callout(E(0.05), Y(0.80), E(0.9), Y(0.11),
                 ['His constraint is NOT sophistication \u2014 it is CASH FLOW.',
                  'Any product requiring margin calls fails the first filter.'],
                 title='KEY INSIGHT')
    s.append(footer(3))
    return slide_xml(s)



def arrow_right(x, y, w, h, color=ORANGE):
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{nid()}" name="ar"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'
            f'<a:prstGeom prst="rightArrow"><a:avLst/></a:prstGeom>'
            f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill></p:spPr>'
            f'<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>')


def s04_question():
    s = header('DIAGNOSIS', 'What the Client Is Really Asking')
    s += label_card(E(0.05), Y(0.22), E(0.36), Y(0.34), 'ON THE SURFACE',
                    ['\u201cHow do I hedge', 'my coffee?\u201d', '', '(Standard opening \u2014',
                     'simple question,', 'complex need)'])
    s.append(arrow_right(E(0.435), Y(0.35), E(0.06), Y(0.08), ORANGE))
    s += label_card(E(0.52), Y(0.22), E(0.43), Y(0.34), "WHAT HE'S REALLY SAYING",
                    ['1.  \u201cMy margin is shrinking.\u201d', '',
                     "2.  \u201cI don't want to miss the climate rally.\u201d", '',
                     "3.  \u201cI can't afford a margin call.\u201d"])
    s += callout(E(0.05), Y(0.61), E(0.9), Y(0.20),
                 ['He needs INSURANCE, not a FORWARD SALE.',
                  'Same price outcome \u2014 completely different product.',
                  'This is a Sales conversation, not a Trading conversation.'],
                 title='TRANSLATION FOR THE DESK')
    s.append(footer(4))
    return slide_xml(s)



def s05_market():
    s = header('MARKET LANDSCAPE', 'Arabica Coffee \u2014 Q3 2026')
    # Two columns
    s += label_card(E(0.05), Y(0.21), E(0.44), Y(0.34), 'BEARISH BASE  (60%)',
                    ['\u2022 Brazil 26/27 record crop',
                     '\u2022 Rebuilding global stocks',
                     '\u2022 Producer selling pressure (harvest)',
                     '\u2022 Strong USD (DXY firm)',
                     '\u2022 Fundamentals mostly bearish'], tcolor=RED)
    s += label_card(E(0.51), Y(0.21), E(0.44), Y(0.34), 'BULLISH TAIL  (40%)',
                    ['\u2022 El Ni\u00f1o intensification (97% NOAA)',
                     '\u2022 Vietnam Robusta at risk',
                     '\u2022 Colombia mild Arabica threatened',
                     '\u2022 Cross-elasticity price support',
                     '\u2022 Brazil harvest delay (rain)'], tcolor=GREEN)
    # probability distribution horizontal bars
    bx = E(0.05); by = Y(0.585); maxw = E(0.42)
    labels = [('Lateral / mild fall', 50, GRAY2), ('Sharp fall', 30, RED), ('Rally (El Ni\u00f1o)', 20, GREEN)]
    s.append(box(bx, by - Y(0.05), E(0.9), Y(0.04),
                 [{'t': '6-MONTH PROBABILITY DISTRIBUTION (illustrative)', 'sz': 950, 'b': True, 'color': INK, 'spc': 0}], lIns=0))
    for i, (lab, val, col) in enumerate(labels):
        yy = by + i * Y(0.075)
        s.append(box(bx, yy, E(0.22), Y(0.06), [{'t': lab, 'sz': 950, 'color': INK, 'spc': 0}], anchor='ctr', lIns=0))
        s.append(vbar(bx + E(0.23), yy + Y(0.012), int(maxw * val / 100), Y(0.036), col))
        s.append(box(bx + E(0.23) + int(maxw * val / 100) + E(0.005), yy, E(0.08), Y(0.06),
                     [{'t': f'{val}%', 'sz': 1050, 'b': True, 'color': col, 'spc': 0}], anchor='ctr', lIns=0))
    s += callout(E(0.51), Y(0.585), E(0.44), Y(0.27),
                 ['Base case bearish, tail case bullish.',
                  'This asymmetric shape is exactly what an',
                  'option-based hedge is built for \u2014 not futures.'],
                 title='FUNDAMENTAL READ')
    s.append(box(E(0.05), Y(0.885), E(0.9), Y(0.03),
                 [{'t': 'Source: Hedgepoint Market Intelligence Q2/Q3 2026; NOAA; IRI.', 'sz': 800, 'color': GRAY2, 'spc': 0}], lIns=0))
    s.append(footer(5))
    return slide_xml(s)



def s06_bearish():
    s = header('BEARISH FUNDAMENTALS', 'Why the Base Case Points Down')
    # Left: factor list
    s += label_card(E(0.05), Y(0.21), E(0.42), Y(0.50), 'FACTORS',
                    ['\u25bc  Brazil 26/27 crop \u2014 Record',
                     '\u25bc  Global stocks \u2014 Rebuilding',
                     '\u25bc  Producer selling \u2014 High Q3/Q4',
                     '\u25bc  USD Index (DXY) \u2014 Firm',
                     '\u25b2  Harvest delay (rain) \u2014 Short-term vol',
                     '',
                     'Sources: Hedgepoint MI; seasonal;',
                     'macro Q2/Q3.'], tcolor=RED)
    # Right: price line chart (declining)
    px, py, pw, ph = E(0.52), Y(0.24), E(0.43), Y(0.42)
    s += chart_frame(px, py, pw, ph)
    xs = list(range(12))
    ys = [252, 248, 240, 235, 226, 218, 205, 198, 188, 176, 165, 158]
    ma = [255, 252, 249, 245, 240, 234, 228, 221, 214, 206, 198, 190]
    pmin, pmax = 150, 260
    pts = data_pts(pw, ph, xs, ys, 0, 11, pmin, pmax)
    ma_pts = data_pts(pw, ph, xs, ma, 0, 11, pmin, pmax)
    # support zone
    s.append(zone_rect(px, py + int(ph * (1 - (162 - pmin) / (pmax - pmin))),
                       pw, int(ph * (12 / (pmax - pmin))), GREEN, 22))
    s.append(polyline(px, py, pw, ph, ma_pts, GRAY2, 1.5, dash=True))
    s.append(polyline(px, py, pw, ph, pts, ORANGE, 3))
    s.append(marker(px + pts[-1][0], py + pts[-1][1], E(0.006), ORANGE))
    s.append(box(px, py - Y(0.045), pw, Y(0.04), [{'t': 'KC ARABICA \u2014 PRICE (\u00a2/lb, illustrative)', 'sz': 900, 'b': True, 'color': INK, 'spc': 0}], lIns=0))
    s += legend_item(px + E(0.02), py + ph + Y(0.03), ORANGE, 'Price')
    s += legend_item(px + E(0.16), py + ph + Y(0.03), GRAY2, '200-day MA')
    s += callout(E(0.05), Y(0.75), E(0.9), Y(0.13),
                 ['Without a hedge, average realized price is projected BELOW current',
                  'forward levels through the delivery window (Aug/26 \u2013 Mar/27).'],
                 title='COST OF INACTION')
    s.append(footer(6))
    return slide_xml(s)



def s07_elnino():
    s = header('BULLISH TAIL', 'El Ni\u00f1o \u2014 The Structural Wildcard')
    # Left: KPIs + ENSO bar chart
    s += kpi_card(E(0.05), Y(0.21), E(0.20), Y(0.24), '97%', 'NOAA probability')
    s += kpi_card(E(0.27), Y(0.21), E(0.20), Y(0.24), '98%', 'IRI probability')
    # ENSO intensity bar chart (increasing probability of strong El Nino by month)
    px, py, pw, ph = E(0.05), Y(0.53), E(0.42), Y(0.30)
    s += chart_frame(px, py, pw, ph)
    months = ['J', 'A', 'S', 'O', 'N', 'D', 'J', 'F', 'M']
    vals = [30, 38, 47, 55, 62, 68, 72, 76, 78]
    n = len(vals); bw = int(pw / n * 0.6); gap = pw / n
    for i, v in enumerate(vals):
        bh = int(ph * v / 100)
        bxp = px + int(i * gap + (gap - bw) / 2)
        col = ORANGE if i >= 6 else ORANGE_D
        s.append(vbar(bxp, py + ph - bh, bw, bh, col))
        s.append(box(bxp - E(0.005), py + ph + Y(0.005), bw + E(0.01), Y(0.03),
                     [{'t': months[i], 'sz': 750, 'color': GRAY2, 'spc': 0, 'algn': 'ctr'}], lIns=0))
    s.append(box(px, py - Y(0.045), pw, Y(0.04),
                 [{'t': 'PROB. OF STRONG EL NI\u00d1O BY MONTH (%)', 'sz': 850, 'b': True, 'color': INK, 'spc': 0}], lIns=0))
    # Right: effects
    s += label_card(E(0.52), Y(0.21), E(0.43), Y(0.42), 'EFFECTS ON COFFEE',
                    ['\u2022 Rains during Brazilian harvest;',
                     '  drier climate in Asia & Central America',
                     '\u2022 Historical: strong El Ni\u00f1o \u2192',
                     '  20\u201340% Arabica rally in 3\u20136 months',
                     '\u2022 2nd-order: Vietnam Robusta shortfall',
                     '  \u2192 substitution demand for Arabica'])
    s += callout(E(0.52), Y(0.66), E(0.43), Y(0.17),
                 ['The single most valuable optionality',
                  'in the client portfolio. We MUST NOT cap it.'],
                 title='THE CONVEXITY POINT')
    s.append(footer(7))
    return slide_xml(s)



def s08_technical():
    s = header('TECHNICAL ANALYSIS', 'Where Price Is Now')
    # framework chips
    chips = [('REGIME', 'Downtrend\ndecelerating'), ('STRUCTURE', 'Lower highs\nlosing conviction'),
             ('ZONES', 'Multi-year\nsupport tested'), ('TRIGGERS', 'Awaiting\nconfirmation')]
    cw = E(0.215); x0 = E(0.05)
    for i, (h, d) in enumerate(chips):
        x = x0 + i * (cw + E(0.013))
        s.append(box(x, Y(0.21), cw, Y(0.05), [{'t': h, 'sz': 1000, 'b': True, 'color': WHITE, 'spc': 0, 'algn': 'ctr'}], fill=ORANGE, rounded=True, anchor='ctr'))
        s.append(box(x, Y(0.265), cw, Y(0.075), [{'t': ln, 'sz': 850, 'color': INK, 'spc': 60, 'algn': 'ctr'} for ln in d.split('\n')], fill=GRAY1, rounded=True, anchor='ctr'))
    # price chart with lower highs + support zone
    px, py, pw, ph = E(0.05), Y(0.37), E(0.60), Y(0.40)
    s += chart_frame(px, py, pw, ph)
    xs = list(range(13))
    ys = [180, 240, 205, 232, 200, 224, 195, 210, 175, 190, 168, 178, 160]
    pmin, pmax = 150, 250
    pts = data_pts(pw, ph, xs, ys, 0, 12, pmin, pmax)
    s.append(zone_rect(px, py + int(ph * (1 - (170 - pmin) / (pmax - pmin))), pw, int(ph * (12 / (pmax - pmin))), GREEN, 22))
    s.append(polyline(px, py, pw, ph, pts, ORANGE, 2.5))
    s.append(marker(px + pts[-1][0], py + pts[-1][1], E(0.006), ORANGE))
    s.append(box(px + E(0.30), py + Y(0.01), E(0.28), Y(0.04), [{'t': 'Support zone (2024\u201325)', 'sz': 800, 'color': GREEN, 'spc': 0, 'b': True}], lIns=0))
    s += label_card(E(0.68), Y(0.37), E(0.27), Y(0.40), 'RSI SIGNAL',
                    ['Bullish divergence:', 'price makes lower', 'lows, RSI makes', 'higher lows.', '',
                     'Selling futures at', 'support = bad timing.'])
    s += callout(E(0.05), Y(0.80), E(0.9), Y(0.11),
                 ['Asymmetric structures are the technically correct answer for this setup \u2014',
                  'protection with retained upside beats a short futures entry at support.'],
                 title='TIMING VERDICT')
    s.append(footer(8))
    return slide_xml(s)



def s09_vol():
    s = header('VOLATILITY', 'Reading the Options Market')
    # implied vs realized vol chart
    px, py, pw, ph = E(0.05), Y(0.24), E(0.52), Y(0.44)
    s += chart_frame(px, py, pw, ph)
    xs = list(range(10))
    iv = [34, 33, 36, 38, 37, 40, 42, 41, 43, 44]
    rv = [28, 27, 29, 28, 30, 29, 31, 30, 32, 31]
    med = [35] * 10
    vmin, vmax = 20, 48
    s.append(polyline(px, py, pw, ph, data_pts(pw, ph, xs, med, 0, 9, vmin, vmax), GRAY3, 1.5, dash=True))
    s.append(polyline(px, py, pw, ph, data_pts(pw, ph, xs, rv, 0, 9, vmin, vmax), GRAY2, 2))
    s.append(polyline(px, py, pw, ph, data_pts(pw, ph, xs, iv, 0, 9, vmin, vmax), ORANGE, 3))
    s.append(box(px, py - Y(0.045), pw, Y(0.04), [{'t': 'IMPLIED vs. REALIZED VOL \u2014 KC (%, illustrative)', 'sz': 900, 'b': True, 'color': INK, 'spc': 0}], lIns=0))
    s += legend_item(px + E(0.02), py + ph + Y(0.03), ORANGE, 'Implied vol')
    s += legend_item(px + E(0.17), py + ph + Y(0.03), GRAY2, 'Realized vol')
    s += legend_item(px + E(0.32), py + ph + Y(0.03), GRAY3, '1Y median')
    # right decision matrix
    s += label_card(E(0.60), Y(0.24), E(0.35), Y(0.34), 'WHEN IV IS RICH',
                    ['\u2717  Buying naked Puts', '    \u2192 expensive', '',
                     '\u2713  Selling optionality', '    via Accumulator', '    \u2192 attractive', '',
                     '\u21d2  BLEND \u2014 don\u2019t overpay'])
    s += callout(E(0.05), Y(0.79), E(0.9), Y(0.12),
                 ['We BUY protection on 50% (Put) and SELL optionality on 50% (Accumulator).',
                  'Net premium is materially lower than a plain vanilla Put on 100%.'],
                 title='STRATEGIC IMPLICATION')
    s.append(footer(9))
    return slide_xml(s)



def s10_alternatives():
    s = header('DECISION FRAMEWORK', 'Alternatives Considered \u2014 and Why We Rejected Them')
    tx, tw, ty, rh = E(0.05), E(0.9), Y(0.21), Y(0.088)
    s.append(box(tx, ty, E(0.30), rh, [{'t': 'ALTERNATIVE', 'sz': 950, 'b': True, 'color': WHITE, 'spc': 0}], fill=BLACK, anchor='ctr'))
    s.append(box(tx + E(0.30), ty, tw - E(0.30), rh, [{'t': 'REJECTED BECAUSE', 'sz': 950, 'b': True, 'color': WHITE, 'spc': 0}], fill=BLACK, anchor='ctr'))
    rows = [('Short Futures (100%)', 'Triggers margin calls on a rally. Fails the cash-flow constraint.'),
            ('Plain Put (100%)', 'Overpays premium \u2014 implied vol is currently rich vs. 1Y median.'),
            ('Knock-Out Put', 'Barrier kills protection precisely when the market moves adversely.'),
            ('Accumulator only (no floor)', 'No downside protection \u2014 base case leaves the client naked.')]
    for i, (a, r) in enumerate(rows):
        yy = ty + rh * (i + 1)
        fill = GRAY1 if i % 2 == 0 else WHITE
        s.append(box(tx, yy, E(0.30), rh, [{'t': '\u2717  ' + a, 'sz': 950, 'b': True, 'color': RED, 'spc': 0}], fill=fill, anchor='ctr'))
        s.append(box(tx + E(0.30), yy, tw - E(0.30), rh, [{'t': r, 'sz': 950, 'color': INK, 'spc': 0}], fill=fill, anchor='ctr'))
    yy = ty + rh * 5
    s.append(box(tx, yy, E(0.30), rh, [{'t': '\u2713  BLENDED HEDGE', 'sz': 1000, 'b': True, 'color': WHITE, 'spc': 0}], fill=ORANGE, anchor='ctr'))
    s.append(box(tx + E(0.30), yy, tw - E(0.30), rh, [{'t': '\u2713 Cash-flow compatible   \u2713 Exploits vol   \u2713 Preserves El Ni\u00f1o upside', 'sz': 950, 'b': True, 'color': WHITE, 'spc': 0}], fill=ORANGE, anchor='ctr'))
    s += callout(E(0.05), Y(0.79), E(0.9), Y(0.11),
                 ['Every alternative was rejected for a reason tied to a specific client',
                  'characteristic. This is not preference \u2014 it is elimination by fit.'],
                 title='SELECTION LOGIC')
    s.append(footer(10))
    return slide_xml(s)



def leg_card(x, y, w, h, tag, prod, lines, purpose):
    s = [box(x, y, w, h, [], fill=GRAY1, rounded=True, line=ORANGE, line_w=1.5)]
    s.append(box(x, y, w, Y(0.05), [{'t': tag, 'sz': 1050, 'b': True, 'color': WHITE, 'spc': 0, 'algn': 'ctr'}], fill=ORANGE, rounded=True, anchor='ctr'))
    s.append(box(x + E(0.015), y + Y(0.055), w - E(0.03), Y(0.045), [{'t': prod, 'sz': 1150, 'b': True, 'color': BLACK, 'spc': 0}]))
    paras = [{'t': ln, 'sz': 950, 'color': INK, 'spc': 200} for ln in lines]
    s.append(box(x + E(0.015), y + Y(0.10), w - E(0.03), h - Y(0.20), paras))
    s.append(box(x + E(0.015), y + h - Y(0.085), w - E(0.03), Y(0.07),
                 [{'t': 'PURPOSE: ' + purpose, 'sz': 900, 'b': True, 'color': ORANGE_D, 'spc': 0}], anchor='ctr'))
    return s


def s11_reco():
    s = header('RECOMMENDATION', 'The Blended Hedge \u2014 Structure Overview')
    s.append(box(E(0.05), Y(0.205), E(0.9), Y(0.055),
                 [{'t': '50,000 BAGS  \u2014  TOTAL VOLUME', 'sz': 1500, 'b': True, 'color': ORANGE, 'spc': 0, 'algn': 'ctr'}], anchor='ctr'))
    s += leg_card(E(0.05), Y(0.28), E(0.44), Y(0.46), 'LEG A \u2014 25,000 BAGS (50%)', 'PUT OPTION (ICE Arabica / KC)',
                  ['\u2022 Strike ~5% OTM (~152\u00a2/lb)', '\u2022 Staggered expiries:', '  Aug/26 \u00b7 Nov/26 \u00b7 Mar/27',
                   '\u2022 If market falls \u2192 exercise', '\u2022 If market rises \u2192 abandon', '  (lose premium only)'],
                  'Floor guarantee \u00b7 zero margin risk')
    s += leg_card(E(0.51), Y(0.28), E(0.44), Y(0.46), 'LEG B \u2014 25,000 BAGS (50%)', 'WEEKLY SELL ACCUMULATOR + FLOOR',
                  ['\u2022 Base sell: forward (~160\u00a2/lb)', '\u2022 Enhancement: +10% (~176\u00a2)', '\u2022 Floor caps accumulation',
                   '\u2022 If market rises \u2192 enhancement', '\u2022 If market falls \u2192 floor', '  prevents catastrophe'],
                  'Capture upside \u00b7 weekly discipline')
    s += callout(E(0.05), Y(0.775), E(0.9), Y(0.125),
                 ['Leg A pays when the market FALLS. Leg B pays when the market RISES.',
                  'Together they cover BOTH tails without capping either.'],
                 title='HOW THE LEGS INTERACT')
    s.append(footer(11))
    return slide_xml(s)



def scen_mini(x, y, w, h, title, col, path, avg, delta, dcol):
    s = [box(x, y, w, h, [], fill=GRAY1, rounded=True)]
    s.append(box(x, y, w, Y(0.04), [{'t': title, 'sz': 900, 'b': True, 'color': WHITE, 'spc': 0, 'algn': 'ctr'}], fill=col, rounded=True, anchor='ctr'))
    s.append(box(x + E(0.01), y + Y(0.045), w - E(0.02), Y(0.05), [{'t': path, 'sz': 850, 'color': INK, 'spc': 0}], anchor='ctr'))
    s.append(box(x + E(0.01), y + h - Y(0.06), w - E(0.02), Y(0.055),
                 [{'t': avg, 'sz': 1200, 'b': True, 'color': ORANGE, 'spc': 0, 'algn': 'ctr'},
                  {'t': delta, 'sz': 850, 'b': True, 'color': dcol, 'spc': 60, 'algn': 'ctr'}], anchor='ctr'))
    return s


def s12_payoff():
    s = header('PAYOFF ANALYSIS', 'How the Structure Behaves \u2014 Three Scenarios')
    # payoff chart
    px, py, pw, ph = E(0.05), Y(0.24), E(0.52), Y(0.46)
    s += chart_frame(px, py, pw, ph)
    xs = [100, 120, 135, 140, 152, 160, 176, 200, 220, 240]
    bl = [146, 146, 146, 146, 156, 158.5, 174.5, 186.5, 196.5, 206.5]
    unh_pts = data_pts(pw, ph, [100, 240], [100, 240], 100, 240, 100, 240)
    bl_pts = data_pts(pw, ph, xs, bl, 100, 240, 100, 240)
    s.append(polyline(px, py, pw, ph, unh_pts, GRAY2, 2, dash=True))
    s.append(polyline(px, py, pw, ph, bl_pts, ORANGE, 3.5))
    # strike marker line
    s.append(box(px, py - Y(0.045), pw, Y(0.04), [{'t': 'REALIZED vs. MARKET PRICE (\u00a2/lb)', 'sz': 900, 'b': True, 'color': INK, 'spc': 0}], lIns=0))
    s += legend_item(px + E(0.02), py + ph + Y(0.03), ORANGE, 'Blended hedge')
    s += legend_item(px + E(0.20), py + ph + Y(0.03), GRAY2, 'Unhedged')
    # three mini scenario cards on right
    rx = E(0.60); rw = E(0.35); rh = Y(0.135)
    s += scen_mini(rx, Y(0.24), rw, rh, 'BEARISH (30%)', RED, 'Market ~135\u00a2 (\u221215%)', 'Avg  ~149\u00a2', 'vs. unhedged  +14\u00a2 \u2713', GREEN)
    s += scen_mini(rx, Y(0.395), rw, rh, 'BASE CASE (50%)', GRAY2, 'Market 152\u2013168\u00a2 (\u00b15%)', 'Avg  ~158\u00a2', 'vs. unhedged  \u22121.5\u00a2', GRAY2)
    s += scen_mini(rx, Y(0.55), rw, rh, 'BULLISH TAIL (20%)', GREEN, 'Market ~200\u00a2 (+25%)', 'Avg  ~185\u00a2', 'no margin calls', GREEN)
    s += callout(E(0.05), Y(0.755), E(0.9), Y(0.145),
                 ['Expected value: Blended 160.7\u00a2 vs. Unhedged 160.5\u00a2 \u2014 almost identical MEAN.',
                  'Std deviation: Blended ~14\u00a2 vs. Unhedged ~24\u00a2 \u2014 about 40% LESS outcome volatility.',
                  'Same expected price, radically different risk. That is what \u201cprotect the floor\u201d means in numbers.'],
                 title='THE MATHEMATICAL POINT')
    s.append(footer(12))
    return slide_xml(s)



def s13_risks():
    s = header('RISK OWNERSHIP', 'Named Risks \u2014 For Both Sides of the Trade')
    s += label_card(E(0.05), Y(0.21), E(0.44), Y(0.55), 'FOR THE CLIENT',
                    ['1. Put premium = real cash outflow', '    Mitigant: 50% notional, OTM strike', '',
                     '2. Accumulator drift in downtrend', '    Mitigant: Floor caps accumulation', '',
                     '3. Basis risk (ICE vs. Cerrado)', '    Mitigant: local basis lock available'], tcolor=RED)
    s += label_card(E(0.51), Y(0.21), E(0.44), Y(0.55), 'FOR HEDGEPOINT',
                    ['1. Book concentration (short-vol)', '    Mitigant: dynamic delta/vega hedge', '',
                     '2. Counterparty / credit risk', '    Mitigant: KYC, credit line, guarantees', '',
                     '3. Reputational (structured product)', '    Mitigant: full suitability docs'], tcolor=ORANGE)
    s += callout(E(0.05), Y(0.79), E(0.9), Y(0.11),
                 ['Risks named upfront beat risks discovered under fire.',
                  'Consultative Sales owns the downside, not just the upside.'],
                 title='PRINCIPLE')
    s.append(footer(13))
    return slide_xml(s)


def s14_whynow():
    s = header('EXECUTION TIMING', 'Why This Structure, Why This Week')
    pillars = [('1. TECHNICAL', ['Price near multi-year', 'support', '', '\u2192 Bad time to lock', '  a forward']),
               ('2. VOLATILITY', ['IV elevated but not', 'extreme', '', '\u2192 Accumulator', '  attractively priced']),
               ('3. FUNDAMENTAL', ['El Ni\u00f1o window (Q3\u201926)', '= delivery cycle', '', '\u2192 Timing is not', '  coincidental'])]
    cw = E(0.285)
    for i, (h, lines) in enumerate(pillars):
        x = E(0.05) + i * (cw + E(0.022))
        s.append(box(x, Y(0.22), cw, Y(0.05), [{'t': h, 'sz': 1050, 'b': True, 'color': WHITE, 'spc': 0, 'algn': 'ctr'}], fill=ORANGE, rounded=True, anchor='ctr'))
        s.append(box(x, Y(0.275), cw, Y(0.30), [{'t': ln, 'sz': 1000, 'color': INK, 'spc': 200} for ln in lines], fill=GRAY1, rounded=True))
        if i < 2:
            s.append(arrow_right(x + cw + E(0.001), Y(0.38), E(0.02), Y(0.05), ORANGE))
    s += callout(E(0.05), Y(0.615), E(0.9), Y(0.27),
                 ['IF: implied vol collapses > 20% before execution',
                  'THEN: rebalance toward more Put, less Accumulator (e.g. 70/30)',
                  '',
                  'We do NOT abandon the thesis. We RECALIBRATE the allocation.'],
                 title='INVALIDATION TRIGGER')
    s.append(footer(14))
    return slide_xml(s)



def s15_close():
    s = [full_bg(ORANGE)]
    s.append(box(E(0.07), Y(0.06), E(0.5), Y(0.05),
                 [{'t': 'Hedgepoint \u00bb  GLOBAL MARKETS', 'sz': 1150, 'b': True, 'color': WHITE, 'spc': 0}], lIns=0))
    s.append(accent_bar(E(0.07), Y(0.16), Y(0.07), BLACK, E(0.008)))
    s.append(box(E(0.09), Y(0.155), E(0.7), Y(0.08),
                 [{'t': 'The Ask', 'sz': 3400, 'b': True, 'color': WHITE, 'spc': 0}], lIns=0))
    # white content card
    s.append(box(E(0.07), Y(0.27), E(0.86), Y(0.42), [], fill=WHITE, rounded=True))
    s.append(box(E(0.10), Y(0.29), E(0.80), Y(0.38),
                 [{'t': 'RECOMMENDATION', 'sz': 1100, 'b': True, 'color': ORANGE, 'spc': 0},
                  {'t': 'Approve the Blended Hedge on 50,000 bags of Arabica coffee.', 'sz': 1100, 'color': INK, 'spc': 150},
                  {'t': 'EXPECTED OUTCOME', 'sz': 1100, 'b': True, 'color': ORANGE, 'spc': 350},
                  {'t': '\u2713  Downside floor guaranteed on ~50% of crop', 'sz': 1050, 'color': INK, 'spc': 150},
                  {'t': '\u2713  Full physical upside retained on the other ~50%', 'sz': 1050, 'color': INK, 'spc': 120},
                  {'t': '\u2713  Zero margin calls under any realistic scenario', 'sz': 1050, 'color': INK, 'spc': 120},
                  {'t': 'NEXT STEPS', 'sz': 1100, 'b': True, 'color': ORANGE, 'spc': 350},
                  {'t': '1. Indicative pricing  2. Suitability docs  3. Staggered execution  4. Weekly monitoring', 'sz': 1000, 'color': INK, 'spc': 150}]))
    s.append(box(E(0.07), Y(0.71), E(0.86), Y(0.10),
                 [{'t': '\u201cThe best hedge is not the cheapest one \u2014 it is the one the', 'sz': 1300, 'b': True, 'it': True, 'color': WHITE, 'spc': 0, 'algn': 'ctr'},
                  {'t': 'client can actually live with, in every scenario.\u201d', 'sz': 1300, 'b': True, 'it': True, 'color': WHITE, 'spc': 60, 'algn': 'ctr'}]))
    s.append(box(E(0.07), Y(0.83), E(0.86), Y(0.09),
                 [{'t': 'THANK YOU', 'sz': 1900, 'b': True, 'color': WHITE, 'spc': 0, 'algn': 'ctr'},
                  {'t': 'Questions?', 'sz': 1200, 'color': ORANGE_L, 'spc': 60, 'algn': 'ctr'}]))
    return slide_xml(s)



def _layout():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">'
            '<p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/>'
            '<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>'
            '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>')


def _master():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            '<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>'
            '<a:effectLst/></p:bgPr></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/>'
            '<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>'
            '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" '
            'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" '
            'hlink="hlink" folHlink="folHlink"/>'
            '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
            '<p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles></p:sldMaster>')



def _theme():
    c = {'dk1': BLACK, 'lt1': WHITE, 'dk2': '1F1F1F', 'lt2': GRAY1,
         'a1': ORANGE, 'a2': ORANGE_D, 'a3': GREEN, 'a4': RED, 'a5': BLUE, 'a6': GRAY2}
    return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Hedgepoint">'
            f'<a:themeElements><a:clrScheme name="Hedgepoint">'
            f'<a:dk1><a:srgbClr val="{c["dk1"]}"/></a:dk1><a:lt1><a:srgbClr val="{c["lt1"]}"/></a:lt1>'
            f'<a:dk2><a:srgbClr val="{c["dk2"]}"/></a:dk2><a:lt2><a:srgbClr val="{c["lt2"]}"/></a:lt2>'
            f'<a:accent1><a:srgbClr val="{c["a1"]}"/></a:accent1><a:accent2><a:srgbClr val="{c["a2"]}"/></a:accent2>'
            f'<a:accent3><a:srgbClr val="{c["a3"]}"/></a:accent3><a:accent4><a:srgbClr val="{c["a4"]}"/></a:accent4>'
            f'<a:accent5><a:srgbClr val="{c["a5"]}"/></a:accent5><a:accent6><a:srgbClr val="{c["a6"]}"/></a:accent6>'
            f'<a:hlink><a:srgbClr val="{ORANGE}"/></a:hlink><a:folHlink><a:srgbClr val="{ORANGE_D}"/></a:folHlink>'
            f'</a:clrScheme><a:fontScheme name="Hedgepoint">'
            f'<a:majorFont><a:latin typeface="{FONT}"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>'
            f'<a:minorFont><a:latin typeface="{FONT}"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>'
            f'</a:fontScheme><a:fmtScheme name="Office">'
            f'<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
            f'<a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
            f'<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
            f'<a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
            f'<a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
            f'<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle>'
            f'<a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
            f'<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
            f'<a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>'
            f'</a:fmtScheme></a:themeElements></a:theme>')



def build():
    slides = [s01_cover(), s02_exec(), s03_client(), s04_question(), s05_market(),
              s06_bearish(), s07_elnino(), s08_technical(), s09_vol(), s10_alternatives(),
              s11_reco(), s12_payoff(), s13_risks(), s14_whynow(), s15_close()]
    n = len(slides)

    ct = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
          '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
          '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
          '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>']
    for i in range(1, n + 1):
        ct.append(f'<Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>')
    ct.append('</Types>')

    root_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                 '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                 '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
                 '</Relationships>')
    return slides, n, ''.join(ct), root_rels



def main():
    slides, n, content_types, root_rels = build()

    pres_rels = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                 '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">']
    for i in range(1, n + 1):
        pres_rels.append(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{i}.xml"/>')
    pres_rels.append(f'<Relationship Id="rId{n+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>')
    pres_rels.append(f'<Relationship Id="rId{n+2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>')
    pres_rels.append('</Relationships>')

    pres = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            f'<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId{n+1}"/></p:sldMasterIdLst>'
            '<p:sldIdLst>']
    for i in range(1, n + 1):
        pres.append(f'<p:sldId id="{255+i}" r:id="rId{i}"/>')
    pres.append(f'</p:sldIdLst><p:sldSz cx="{SLIDE_W}" cy="{SLIDE_H}" type="screen16x9"/>'
                f'<p:notesSz cx="{SLIDE_H}" cy="{SLIDE_W}"/></p:presentation>')

    sld_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
                '</Relationships>')
    master_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
                   '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
                   '</Relationships>')
    layout_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
                   '</Relationships>')

    with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', content_types)
        z.writestr('_rels/.rels', root_rels)
        z.writestr('ppt/presentation.xml', ''.join(pres))
        z.writestr('ppt/_rels/presentation.xml.rels', ''.join(pres_rels))
        z.writestr('ppt/theme/theme1.xml', _theme())
        z.writestr('ppt/slideMasters/slideMaster1.xml', _master())
        z.writestr('ppt/slideMasters/_rels/slideMaster1.xml.rels', master_rels)
        z.writestr('ppt/slideLayouts/slideLayout1.xml', _layout())
        z.writestr('ppt/slideLayouts/_rels/slideLayout1.xml.rels', layout_rels)
        for i, sx in enumerate(slides, 1):
            z.writestr(f'ppt/slides/slide{i}.xml', sx)
            z.writestr(f'ppt/slides/_rels/slide{i}.xml.rels', sld_rels)
    print(f'SUCCESS: {OUT}  ({n} slides, {os.path.getsize(OUT):,} bytes)')


if __name__ == '__main__':
    main()
