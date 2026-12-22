import json, copy
from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.util import Emu, Pt, Inches
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.oxml.ns import qn
from anim import Timeline

A = 'assets/'
OUT = '/home/user/git_test/2027_Kapak_Gundem.pptx'
SERIF = 'MB Corpo A Title Cond Office'
SANS = 'MB Corpo S Text Office Light'
SANS_R = 'MB Corpo S Text Office'
INK = RGBColor(0x1B, 0x1F, 0x24)      # dark charcoal
PAPER = RGBColor(0xF4, 0xF3, 0xF0)    # warm off-white (ODMD)
SLATE = RGBColor(0x5B, 0x66, 0x73)

prs = Presentation()
prs.slide_width, prs.slide_height = Emu(12192000), Emu(6858000)
SW, SH = 13.333, 7.5
BLANK = prs.slide_layouts[6]
PX = 12192000 / 3840  # EMU per px of the 3840 cover


def I(v):
    return Emu(int(v * 914400))


def px(v):
    return Emu(int(v * PX))


# ---------------------------------------------------------------- helpers
def textbox(slide, x, y, w, h, runs, size, font=SANS, color=PAPER, align='l', spacing=0, anchor='t',
            line=None, name=None):
    """runs: list of paragraphs; each paragraph list of (text, dict(i=,b=,font=,size=,color=,spc=))."""
    tb = slide.shapes.add_textbox(I(x), I(y), I(w), I(h))
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = {'t': MSO_ANCHOR.TOP, 'm': MSO_ANCHOR.MIDDLE, 'b': MSO_ANCHOR.BOTTOM}[anchor]
    if isinstance(runs, str):
        runs = [[(runs, {})]]
    for pi, para in enumerate(runs):
        p = tf.paragraphs[0] if pi == 0 else tf.add_paragraph()
        p.alignment = {'l': PP_ALIGN.LEFT, 'c': PP_ALIGN.CENTER, 'r': PP_ALIGN.RIGHT}[align]
        if line:
            p.line_spacing = line
        if isinstance(para, str):
            para = [(para, {})]
        for t, o in para:
            r = p.add_run()
            r.text = t
            f = r.font
            f.size = Pt(o.get('size', size))
            f.name = o.get('font', font)
            f.italic = o.get('i', False)
            f.bold = o.get('b', False)
            f.color.rgb = o.get('color', color)
            spc = o.get('spc', spacing)
            if spc:
                r._r.get_or_add_rPr().set('spc', str(int(spc)))
            if o.get('alpha') is not None:
                sf = r._r.get_or_add_rPr().find(qn('a:solidFill'))
                clr = sf[0]
                a = etree.SubElement(clr, qn('a:alpha'))
                a.set('val', str(int(o['alpha'] * 1000)))
    return tb


def rect(slide, x, y, w, h, color, alpha=100, shape=MSO_SHAPE.RECTANGLE, name=None):
    s = slide.shapes.add_shape(shape, I(x), I(y), I(w), I(h))
    s.line.fill.background()
    s.fill.solid()
    s.fill.fore_color.rgb = color
    if alpha < 100:
        clr = s._element.spPr.find(qn('a:solidFill'))[0]
        a = etree.SubElement(clr, qn('a:alpha'))
        a.set('val', str(int(alpha * 1000)))
    s.shadow.inherit = False
    if name:
        s.name = name
    return s


def gradient_rect(slide, x, y, w, h, stops, angle=90, name=None):
    """stops: list of (pos 0-100, hex, alpha 0-100). angle in degrees (90 = top->bottom)."""
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, I(x), I(y), I(w), I(h))
    s.line.fill.background()
    s.shadow.inherit = False
    spPr = s._element.spPr
    for tag in ('a:solidFill', 'a:noFill', 'a:gradFill'):
        e = spPr.find(qn(tag))
        if e is not None:
            spPr.remove(e)
    gs = ''.join(f'<a:gs pos="{int(p * 1000)}"><a:srgbClr val="{c}"><a:alpha val="{int(al * 1000)}"/></a:srgbClr></a:gs>'
                 for p, c, al in stops)
    g = etree.fromstring(
        f'<a:gradFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" rotWithShape="1">'
        f'<a:gsLst>{gs}</a:gsLst><a:lin ang="{int(angle * 60000)}" scaled="0"/></a:gradFill>')
    # insert after prstGeom
    geom = spPr.find(qn('a:prstGeom'))
    geom.addnext(g)
    if name:
        s.name = name
    return s


def hline(slide, x, y, w, color=PAPER, weight=0.75, alpha=100, name=None):
    ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, I(x), I(y), I(x + w), I(y))
    ln.line.color.rgb = color
    ln.line.width = Pt(weight)
    if alpha < 100:
        clr = ln.line._get_or_add_ln().find(qn('a:solidFill'))[0]
        a = etree.SubElement(clr, qn('a:alpha'))
        a.set('val', str(int(alpha * 1000)))
    if name:
        ln.name = name
    return ln


def vline(slide, x, y, h, color=PAPER, weight=0.75, alpha=100):
    ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, I(x), I(y), I(x), I(y + h))
    ln.line.color.rgb = color
    ln.line.width = Pt(weight)
    if alpha < 100:
        clr = ln.line._get_or_add_ln().find(qn('a:solidFill'))[0]
        a = etree.SubElement(clr, qn('a:alpha'))
        a.set('val', str(int(alpha * 1000)))
    return ln


def pic(slide, path, x, y, w=None, h=None, name=None):
    p = slide.shapes.add_picture(path, I(x), I(y), I(w) if w else None, I(h) if h else None)
    if name:
        p.name = name
    return p


def finish(slide, tl, transition='fade', notes=None):
    sld = slide._element
    old = sld.find(qn('p:timing'))
    if old is not None:
        sld.remove(old)
    tr = sld.find(qn('p:transition'))
    if tr is not None:
        sld.remove(tr)
    trans = {'fade': '<p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="slow"><p:fade/></p:transition>',
             'push': '<p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="slow"><p:push dir="u"/></p:transition>',
             'black': '<p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="slow"><p:fade thruBlk="1"/></p:transition>'}[transition]
    ext = sld.find(qn('p:extLst'))
    t_el = etree.fromstring(trans)
    tm_el = etree.fromstring(tl.xml())
    if ext is not None:
        ext.addprevious(t_el)
        ext.addprevious(tm_el)
    else:
        sld.append(t_el)
        sld.append(tm_el)
    if notes:
        slide.notes_slide.notes_text_frame.text = notes


def label(slide, x, y, w, text, color=PAPER, size=10, align='l', alpha=None, name=None):
    return textbox(slide, x, y, w, 0.3, [[(text.upper(), {'alpha': alpha} if alpha else {})]], size,
                   font=SANS_R, color=color, align=align, spacing=380, name=name)

