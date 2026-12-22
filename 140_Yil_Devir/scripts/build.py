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
OUT = '/home/user/git_test/140_Yil_Inovasyon.pptx'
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


# ================================================================ SLIDE 1 — KAPAK
B = json.load(open('boxes.json'))
s = prs.slides.add_slide(BLANK)
tl = Timeline()
bg = pic(s, A + 'cover_plate.jpg', 0, 0, SW, SH, name='Arka plan')
tl.scale(bg.shape_id, 0, 18000, 106, loop=True, autorev=True)

order = ['car1886', 'car1902', 'car1936', 'car1955', 'car1980', 'car2026']
years = ['1886', '1902', '1936', '1955', '1980', '2026']
rail_x = 243 * 3840 / 3840  # px
for i, (n, yr) in enumerate(zip(order, years)):
    x0, y0, x1, y1 = B[n]
    car = s.shapes.add_picture(A + n + '.png', px(x0), px(y0), px(x1 - x0), px(y1 - y0))
    car.name = f'Araç {yr}'
    d = 500 + i * 260
    tl.fade_up(car.shape_id, d, dur=1100, rise=0.025)
    # year label on the rail (rotated, reads bottom-to-top like the original)
    cy = (y0 + y1) / 2 / 288  # inches
    if n == 'car1886':
        cy = 0.62
    tb = textbox(s, 0.84 - 0.36, cy - 0.11, 0.72, 0.22, [[(yr, {})]], 10, font=SANS_R, color=PAPER,
                 align='c', spacing=300, anchor='m', name=f'Yıl {yr}')
    tb.rotation = 270
    tl.fade_in(tb.shape_id, d + 150, dur=700, text=True)
# rail segments between labels
ys = []
for n in order:
    x0, y0, x1, y1 = B[n]
    ys.append(0.62 if n == 'car1886' else (y0 + y1) / 2 / 288)
for i in range(len(ys) - 1):
    a, b = ys[i] + 0.42, ys[i + 1] - 0.42
    if b > a:
        ln = vline(s, 0.84, a, b - a, PAPER, 0.75, alpha=85)
        tl.wipe_in(ln.shape_id, 650 + i * 260, dur=500, direction='down')

# star + title + logo (right side)
x0, y0, x1, y1 = B['star']
star = s.shapes.add_picture(A + 'star.png', px(x0), px(y0), px(x1 - x0), px(y1 - y0))
star.name = 'Yıldız'
tl.fade_in(star.shape_id, 2200, dur=1200)
cx = 9.66
t1 = textbox(s, cx - 2.6, 2.86, 5.2, 0.6, [[('MERCEDES-BENZ’İN', {})]], 33, font=SERIF, color=PAPER, align='c', anchor='b', name='Başlık 1')
t2 = textbox(s, cx - 2.6, 3.42, 5.2, 0.8, [[('140 YILLIK', {})]], 54, font=SERIF, color=PAPER, align='c', anchor='m', name='Başlık 2')
t3 = textbox(s, cx - 2.9, 4.16, 5.8, 0.5, [[('İNOVASYON YOLCULUĞU', {})]], 32, font=SERIF, color=PAPER, align='c', anchor='t', name='Başlık 3')
for k, t in enumerate((t1, t2, t3)):
    tl.fade_up(t.shape_id, 2500 + k * 220, dur=1100, rise=0.03, text=True)
lg = pic(s, A + 'logo140_white.png', 2517 / 288, 1801 / 288, w=(3055 - 2517) / 288, name='140 logo')
tl.fade_in(lg.shape_id, 3500, dur=1200)
finish(s, tl, 'black', notes='Kapak. Araçlar 1886’dan 2026’ya sırayla belirir; arka plan 18 sn’de yavaşça nefes alır.')

# ================================================================ SLIDE 2 — MANİFESTO (kayan kolaj)
s = prs.slides.add_slide(BLANK)
tl = Timeline()
cw = SW * 1.12
ch = cw * 1350 / 2400
col = pic(s, A + 'collage.jpg', 0, (SH - ch) / 2, cw, ch, name='Kolaj')
tl.move(col.shape_id, 0, 22000, -(cw - SW) / SW, 0, loop=True, autorev=True, accel=40000, decel=40000)
ov = rect(s, 0, 0, SW, SH, RGBColor(0x0B, 0x0D, 0x10), alpha=64, name='Karartma')
gradient_rect(s, 0, 0, SW, SH, [(0, '0B0D10', 0), (50, '0B0D10', 35), (100, '0B0D10', 0)], angle=0, name='Orta koyulaştırma')
l1 = label(s, 0, 1.95, SW, '140 Years of Innovation', color=RGBColor(0xB9,0xBB,0xBE), size=10, align='c')
h1 = textbox(s, 1.2, 2.35, SW - 2.4, 0.85, [[('140 yıldır otomobilin tarihini yazıyoruz.', {})]], 44, font=SERIF, align='c', anchor='m', name='Manifesto 1')
h2 = textbox(s, 1.2, 3.15, SW - 2.4, 0.85, [[('Şimdi sıra ', {}), ('360° iletişimde.', {'i': True})]], 44, font=SERIF, align='c', anchor='m', name='Manifesto 2')
dv = hline(s, SW / 2 - 0.35, 4.35, 0.7, PAPER, 0.75, alpha=70)
q = textbox(s, 2, 4.6, SW - 4, 0.5, [[('«The love of inventing never ends.»', {'i': True})]], 22, font=SERIF, align='c', name='Alıntı')
qa = label(s, 0, 5.2, SW, '— Carl Benz', color=RGBColor(0xB9,0xBB,0xBE), size=10, align='c')
tl.fade_in(l1.shape_id, 400, 900, text=True)
tl.fade_up(h1.shape_id, 700, 1200, 0.03, text=True)
tl.fade_up(h2.shape_id, 1100, 1200, 0.03, text=True)
tl.wipe_in(dv.shape_id, 1900, 700, 'left')
tl.fade_in(q.shape_id, 2300, 1200, text=True)
tl.fade_in(qa.shape_id, 2700, 1000, text=True)
finish(s, tl, 'fade', notes='Kolaj arkada 22 sn’de yavaşça kayar (AMG deck kapanışındaki gibi).')

# ---- "ODMD 140 Years – Redesign" slaytının alt timeline'ı (çizgi, yıllar, araç bayrak yarışı) birebir
import io
REDESIGN = '/root/.claude/uploads/300a4eb6-6649-537d-a638-9c1479cac58b/50080457-ODMD_140_Years_-_Redesign.pptx'
FONTMAP = {'Instrument Serif': SERIF, 'IBM Plex Sans Light': SANS, 'IBM Plex Sans': SANS_R}
PNS = '{http://schemas.openxmlformats.org/presentationml/2006/main}'


def add_redesign_timeline(s, first_spid=9, off=1000):
    src = Presentation(REDESIGN).slides[0]
    rmap = {}
    for rId, rel in src.part.rels.items():
        if rel.reltype.endswith('/image'):
            _, rmap[rId] = s.part.get_or_add_image_part(io.BytesIO(rel.target_part.blob))

    def port(el):
        x = etree.tostring(el, encoding='unicode')
        for k in sorted(FONTMAP, key=len, reverse=True):
            x = x.replace(f'typeface="{k}"', f'typeface="{FONTMAP[k]}"')
        e = etree.fromstring(x)
        for node in e.iter():
            for att in (qn('r:embed'), qn('r:link'), qn('r:id')):
                if node.get(att) in rmap:
                    node.set(att, rmap[node.get(att)])
            if node.tag in (PNS + 'spTgt', PNS + 'bldP') and int(node.get('spid')) >= first_spid:
                node.set('spid', str(int(node.get('spid')) + off))
        return e

    # shapes
    tree = s.shapes._spTree
    for sh in src.shapes:
        if sh.shape_id >= first_spid:
            e = port(sh._element)
            e.find('.//' + PNS + 'cNvPr').set('id', str(sh.shape_id + off))
            tree.append(e)
    # timing: effects of the redesign that target those shapes
    dst_tm = s._element.find(qn('p:timing'))
    nxt = max(int(c.get('id')) for c in dst_tm.iter(PNS + 'cTn')) + 1
    grp = [c for c in dst_tm.iter(PNS + 'cTn') if c.get('id') == '4'][0].find(PNS + 'childTnLst')
    src_grp = [c for c in src._element.iter(PNS + 'cTn') if c.get('id') == '4'][0].find(PNS + 'childTnLst')
    for par in src_grp:
        spid = int(next(par.iter(PNS + 'spTgt')).get('spid'))
        if spid < first_spid:
            continue
        e = port(par)
        for c in e.iter(PNS + 'cTn'):
            c.set('id', str(nxt)); nxt += 1
        grp.append(e)
    bl = dst_tm.find(PNS + 'bldLst')
    if bl is None:
        bl = etree.SubElement(dst_tm, PNS + 'bldLst')
    for b in src._element.find(qn('p:timing')).iter(PNS + 'bldP'):
        if int(b.get('spid')) >= first_spid:
            bl.append(port(b))


# ================================================================ SLIDE 3 — 140 YEARS INTRO (video arka plan)
s = prs.slides.add_slide(BLANK)
tl = Timeline()
mv = s.shapes.add_movie(A + 'classic.mp4', 0, 0, prs.slide_width, prs.slide_height,
                        poster_frame_image=A + 'classic_poster.jpg', mime_type='video/mp4')
mv.name = 'Arka plan video'
tl.play_video(mv.shape_id, 13958)
rect(s, 0, 0, SW, SH, RGBColor(0x0B, 0x0D, 0x10), alpha=52, name='Karartma')
gradient_rect(s, 0, 0, SW, SH, [(0, '0B0D10', 10), (55, '0B0D10', 45), (100, '0B0D10', 75)], angle=90, name='Alt koyulaştırma')
lw = 5.4
lg = pic(s, A + 'logo140_white.png', (SW - lw) / 2, 1.0, w=lw, name='140 logo')
dv = hline(s, SW / 2 - 2.0, 2.55, 4.0, PAPER, 0.75, alpha=80)
p1 = textbox(s, 1.9, 2.95, SW - 3.8, 1.0, [[
    ('Mercedes-Benz olarak ', {}), ('“140 Yıllık İnovasyon”', {'font': SANS_R, 'b': True}),
    (' sloganıyla tüm dünyada ve Türkiye’de otomobilin icadının 140. yılını kutladık.', {})]],
    20, font=SANS, align='c', line=1.15, name='Paragraf 1')
p2 = textbox(s, 1.9, 4.15, SW - 3.8, 1.3, [[
    ('Bu özel yılı; acentelerimizden basın mensuplarına, marka elçilerimizden çalışanlarımıza kadar tüm paydaşlarımızı kapsayan ', {}),
    ('360 derece', {'font': SANS_R, 'b': True}), (' bir iletişim ve deneyim yaklaşımıyla kutladık.', {})]],
    20, font=SANS, align='c', line=1.15, name='Paragraf 2')
tl.fade_up(lg.shape_id, 500, 1300, 0.03)
tl.wipe_in(dv.shape_id, 1300, 900, 'left')
tl.fade_up(p1.shape_id, 1800, 1100, 0.025, text=True)
tl.fade_up(p2.shape_id, 2400, 1100, 0.025, text=True)
finish(s, tl, 'fade', notes='Arka plandaki klasik araç videosu sessiz ve döngüde oynar. Alttaki çizgide araçlar 1886’dan '
                            '1980’e bayrak yarışı gibi devreder; yıllar sırayla yanar, 2026’da bugünün aracı park eder.')
add_redesign_timeline(s)

# ================================================================ SLIDE 5 — 360° İLETİŞİM
import math


def circle(slide, cx, cy, r, weight, alpha=100, dash=None, name=None, fill=None, fill_alpha=100):
    sh = slide.shapes.add_shape(MSO_SHAPE.OVAL, I(cx - r), I(cy - r), I(2 * r), I(2 * r))
    if fill is None:
        sh.fill.background()
    else:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
        if fill_alpha < 100:
            a = etree.SubElement(sh._element.spPr.find(qn('a:solidFill'))[0], qn('a:alpha'))
            a.set('val', str(fill_alpha * 1000))
    sh.shadow.inherit = False
    if weight:
        sh.line.color.rgb = PAPER
        sh.line.width = Pt(weight)
        ln = sh.line._get_or_add_ln()
        if alpha < 100:
            a = etree.SubElement(ln.find(qn('a:solidFill'))[0], qn('a:alpha'))
            a.set('val', str(alpha * 1000))
        if dash:
            d = etree.SubElement(ln, qn('a:prstDash'))
            d.set('val', dash)
    else:
        sh.line.fill.background()
    if name:
        sh.name = name
    return sh


def pill(slide, cx, cy, text, name):
    lines = text.split('\n')
    longest = max(len(l) for l in lines)
    w = 0.3 + 0.072 * longest
    h = 0.34 if len(lines) == 1 else 0.52
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, I(cx - w / 2), I(cy - h / 2), I(w), I(h))
    sh.adjustments[0] = 0.5
    sh.fill.solid()
    sh.fill.fore_color.rgb = RGBColor(0x1A, 0x1D, 0x22)
    sh.line.color.rgb = PAPER
    sh.line.width = Pt(0.5)
    a = etree.SubElement(sh.line._get_or_add_ln().find(qn('a:solidFill'))[0], qn('a:alpha'))
    a.set('val', '40000')
    sh.shadow.inherit = False
    sh.name = name
    tf = sh.text_frame
    tf.margin_left = tf.margin_right = I(0.08)
    tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.word_wrap = True
    for i, ln_ in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.CENTER
        p.line_spacing = 0.95
        r = p.add_run()
        r.text = ln_
        r.font.size = Pt(10.5)
        r.font.name = SANS
        r.font.color.rgb = PAPER
    return sh


GROUPS = [
    ('01', 'Ürün İletişimi\n& Lansmanlar', ['S-Serisi Dünya Prömiyeri', 'C 200 4MATIC 140th Year Edition', '140. Yıl Doğu Ekspresi', 'Özel İndirimler']),
    ('02', 'Marka Deneyimi\n& İş Birlikleri', ['140 Year Festival', '140 Years. 140 Places.', 'Klasik Araç Sergileme', 'MB Müzesi Stuttgart', 'Sanat İş Birliği', 'Kırmızı Çocuklar Derneği Bağışı']),
    ('03', 'Medya & Dijital\nİletişim', ['Dijital Kampanya & İş Birlikleri', 'SEO & SEM', 'Sektörel Medya', 'Açıkhava']),
    ('04', 'Müşteri Deneyimi\n& İç İletişim', ['Müşteri & Acente Etkinlikleri', 'OneWeb / CRM', 'Şirket Etkinliği', 'İç İletişim']),
]


def arc(slide, cx, cy, r, a0, a1, weight, color=PAPER, alpha=100, name=None):
    sh = slide.shapes.add_shape(MSO_SHAPE.ARC, I(cx - r), I(cy - r), I(2 * r), I(2 * r))
    sh.fill.background()
    sh.shadow.inherit = False
    av = sh._element.spPr.find(qn('a:prstGeom')).find(qn('a:avLst'))
    for c in list(av):
        av.remove(c)
    for nm, v in (('adj1', a0), ('adj2', a1)):
        g = etree.SubElement(av, qn('a:gd'))
        g.set('name', nm)
        g.set('fmla', f'val {int(v * 60000) % 21600000}')
    sh.line.color.rgb = color
    sh.line.width = Pt(weight)
    if name:
        sh.name = name
    return sh


s = prs.slides.add_slide(BLANK)
tl = Timeline()
# background: event photos flowing fast enough that every one is seen
rect(s, 0, 0, SW, SH, RGBColor(0x07, 0x08, 0x0A), name='Arka plan')
WALL = [['p2_image5.png', 'p2_image3.jpeg', 'de_f_train.jpg', 'p2_image8.jpeg', 'p2_image4.png', 'f_kamp1.jpg'],
        ['p2_image11.jpeg', 'de_f_cube.jpg', 'f_muze_halit.jpg', 'p2_image13.png', 'p2_image7.jpeg', 'tile_c200.jpg', 'p2_image10.jpeg'],
        ['p2_image14.jpeg', 'f_melis.jpg', 'p2_image12.png', 'f_canyon.jpg', 'f_kamp2.jpg', 'de_f_road.jpg']]
RH, G = 2.42, 0.07
for row, lst in enumerate(WALL):
    ry = -0.1 + row * (RH + G)
    ws = [RH * Image.open(A + f).width / Image.open(A + f).height for f in lst]
    tot = sum(ws) + G * (len(ws) - 1)
    dirn = 1 if row % 2 == 0 else -1
    shift = (tot - SW) / SW
    x = -(tot - SW) if dirn > 0 else 0
    for f, w in zip(lst, ws):
        ph = pic(s, A + f, x, ry, w, RH, name=f'Duvar {f}')
        tl.fade_in(ph.shape_id, 0, 900)
        tl.move(ph.shape_id, 0, 12000, dirn * shift, 0, loop=True, autorev=True, accel=25000, decel=25000)
        x += w + G
rect(s, 0, 0, SW, SH, RGBColor(0x0B, 0x0D, 0x10), alpha=38, name='Hafif karartma')
gradient_rect(s, 0, 0, SW, 1.75, [(0, '0B0D10', 80), (100, '0B0D10', 0)], angle=90, name='Üst koyulaştırma')
gradient_rect(s, 6.4, 0, SW - 6.4, SH, [(0, '0B0D10', 0), (22, '0B0D10', 72), (100, '0B0D10', 80)], angle=0, name='Liste arkası')
lb = label(s, 0.7, 0.55, 6, '360° İletişim Stratejisi', color=RGBColor(0xD0, 0xD1, 0xD3), size=10)
tt = textbox(s, 0.7, 0.8, 8, 0.8, [[('Tek yıl, ', {}), ('her temas noktası.', {'i': True})]], 38, font=SERIF, name='Başlık')
tl.fade_in(lb.shape_id, 200, 800, text=True)
tl.fade_up(tt.shape_id, 350, 1000, 0.03, text=True)

CX, CY, R = 3.75, 4.45, 1.95
disc = circle(s, CX, CY, R + 0.32, 0, fill=RGBColor(0x0B, 0x0D, 0x10), fill_alpha=62, name='Halka zemin')
tl.fade_in(disc.shape_id, 300, 900)
base = circle(s, CX, CY, R, 0.75, alpha=35, name='Halka taban')
tl.fade_in(base.shape_id, 500, 900)
dots = circle(s, CX, CY, R + 0.32, 1.0, alpha=55, dash='sysDot', name='Halka noktalı')
tl.fade_in(dots.shape_id, 700, 900)
tl.spin(dots.shape_id, 700, 60000)
inner = circle(s, CX, CY, R - 0.42, 0.5, alpha=25, name='İç halka')
tl.fade_in(inner.shape_id, 800, 900)
c360 = textbox(s, CX - 1.4, CY - 0.62, 2.8, 0.95, [[('360°', {})]], 60, font=SERIF, align='c', anchor='m', name='360')
cl = label(s, CX - 1.4, CY + 0.33, 2.8, 'İletişim', color=RGBColor(0xD0, 0xD1, 0xD3), size=9, align='c')
tl.fade_up(c360.shape_id, 900, 1000, 0.02, text=True)
tl.fade_in(cl.shape_id, 1200, 800, text=True)

GX = [7.05, 10.0]
GY = [1.95, 4.45]
T = 1700
for k, (num, gname, items) in enumerate(GROUPS):
    ar = arc(s, CX, CY, R, 270 + 90 * k + 3, 270 + 90 * k + 87, 3.0, name=f'Grup yayı {num}')
    mid = math.radians(270 + 90 * k + 45)
    nx, ny = CX + (R + 0.62) * math.cos(mid), CY + (R + 0.62) * math.sin(mid)
    nl = textbox(s, nx - 0.3, ny - 0.15, 0.6, 0.3, [[(num, {})]], 11, font=SANS_R, align='c', anchor='m', spacing=200,
                 name=f'Grup no {num}')
    gx, gy = GX[k % 2], GY[k // 2]
    rule = hline(s, gx, gy, 2.75, PAPER, 0.75, alpha=60)
    gnum = label(s, gx, gy + 0.14, 1, num, color=RGBColor(0xD0, 0xD1, 0xD3), size=9)
    gt = textbox(s, gx, gy + 0.36, 3.0, 0.62, [[(ln_, {})] for ln_ in gname.split('\n')], 19, font=SERIF, line=0.95,
                 name=f'Grup {num}')
    lst = textbox(s, gx, gy + 1.0, 2.95, 1.4, [[(it, {})] for it in items], 11.5, font=SANS,
                  color=RGBColor(0xE6, 0xE7, 0xE8), line=1.22, name=f'Grup listesi {num}')
    d = T + k * 1100
    tl.wipe_in(ar.shape_id, d, 700, 'right' if k in (1, 2) else 'left')
    tl.fade_in(nl.shape_id, d + 100, 600, text=True)
    tl.wipe_in(rule.shape_id, d, 700, 'left')
    tl.fade_in(gnum.shape_id, d + 150, 600, text=True)
    tl.fade_up(gt.shape_id, d + 200, 800, 0.02, text=True)
    tl.fade_up(lst.shape_id, d + 400, 900, 0.02, text=True)
finish(s, tl, 'fade', notes='16 iletişim kanalı 4 gruba ayrıldı; halkadaki her yay sağdaki grupla eş zamanlı yanar. '
                            'Arkada etkinlik fotoğrafları üç şerit halinde akar (12 sn’de bir tam tur).')

# ================================================================ SLIDE 6 — NELER Mİ BAŞARDIK? (KPI sayaçları)
def fmt(v, dec):
    return (f'{v:.{dec}f}').replace('.', ',')


def counter(slide, tl, x, y, w, target, dec, unit, start, frames=30, step=45, size=40, name='Sayaç'):
    """AMG/ODMD technique: stacked text frames shown one after another (ease-out)."""
    shapes = []
    vals = []
    for k in range(frames + 1):
        t = k / frames
        e = 1 - (1 - t) ** 3
        vals.append(round(target * e, dec))
    vals[-1] = target
    for k, v in enumerate(vals):
        tb = textbox(slide, x, y, w, 0.75, [[(fmt(v, dec), {}), (unit, {'size': size * 0.5, 'font': SANS})]],
                     size, font=SERIF, anchor='b', name=f'{name} {k}')
        tl.appear(tb.shape_id, start + k * step, text=True)
        if k < len(vals) - 1:
            tl.disappear(tb.shape_id, start + (k + 1) * step, text=True)
        shapes.append(tb)
    return shapes


PROJECTS = [
    ('01', '140. Yıl Kampanyası', 'Dijital film', ('video', 'tile_kamp'), 'kampanya_film', None,
     [(4.29, 2, ' M', 'Toplam izlenme'), (55.7, 1, ' M', 'Toplam gösterim')]),
    ('02', 'Doğu Ekspresi', 'GLC & GLB lansmanı', ('video', 'tile_glc'), 'glc_film', 'Bir lansmana kaç şehir sığar?',
     [(11.1, 1, ' M', 'Toplam erişim'), (31.7, 1, ' M TL', 'Toplam reklam değeri')]),
    ('03', '140 Years. 140 Places.', 'İstanbul', ('video', 'tile_melis'), 'places_film', 'Tek şehir, iki kıta, 24 saat.',
     [(410, 0, ' K', 'Toplam izlenme'), (11.3, 1, ' M', 'Toplam gösterim')]),
    ('04', 'C 200 4MATIC', '140th Year Edition', ('image', 'tile_c200.jpg'), None, None,
     [(140, 0, '', 'Sınırlı sayıda stok')]),
]
FILMS = {'kampanya_film': ('140. Yıl Kampanyası', 110033, 'kampanya_film_poster.jpg'),
         'glc_film': ('Doğu Ekspresi  ·  GLC & GLB', 54144, 'glc_film_poster.jpg'),
         'places_film': ('140 Years. 140 Places.  ·  İstanbul', 20033, 'places_full_poster.jpg')}
links = []   # (shape, film key)


def link_rect(slide, x, y, w, h, name):
    """Almost invisible shape that catches clicks (fully transparent shapes do not)."""
    r = rect(slide, x, y, w, h, RGBColor(0, 0, 0), alpha=1, name=name)
    return r


s = prs.slides.add_slide(BLANK)
kpi_slide = s
tl = Timeline()
gradient_rect(s, 0, 0, SW, SH, [(0, '15181D', 100), (100, '07080A', 100)], angle=90, name='Arka plan')
lb = label(s, 0.55, 0.55, 6, 'Sonuçlar', color=RGBColor(0xB9, 0xBB, 0xBE), size=10)
tt = textbox(s, 0.55, 0.8, 8, 0.8, [[('Neler mi ', {}), ('başardık?', {'i': True})]], 38, font=SERIF, name='Başlık')
tl.fade_in(lb.shape_id, 200, 800, text=True)
tl.fade_up(tt.shape_id, 350, 1000, 0.03, text=True)
CW, GAP, X0 = 2.86, 0.3, 0.55
for k, (num, t1, t2, media, film, tag, kpis) in enumerate(PROJECTS):
    x = X0 + k * (CW + GAP)
    y = 1.9
    d = 700 + k * 350
    vh = CW * 9 / 16
    if media[0] == 'video':
        m = s.shapes.add_movie(A + media[1] + '.mp4', I(x), I(y), I(CW), I(vh),
                               poster_frame_image=A + media[1] + '_poster.jpg', mime_type='video/mp4')
        m.name = f'Video {num}'
        tl.play_video(m.shape_id, 10000, delay=d)
        tl.video_loop.append(m.shape_id)
    else:
        m = pic(s, A + media[1], x, y, CW, vh, name=f'Görsel {num}')
    tl.fade_up(m.shape_id, d, 900, 0.02)
    if tag:
        sh = gradient_rect(s, x, y + vh * 0.45, CW, vh * 0.55, [(0, '000000', 0), (100, '000000', 70)], angle=90, name=f'Etiket gölge {num}')
        tg = textbox(s, x + 0.14, y + vh - 0.42, CW - 0.28, 0.32, [[(tag, {'i': True})]], 13, font=SERIF, anchor='b', name=f'Etiket {num}')
        tl.fade_in(sh.shape_id, d + 500, 700, text=True)
        tl.fade_up(tg.shape_id, d + 700, 800, 0.015, text=True)
    nl = label(s, x, y + vh + 0.22, 1, num, color=RGBColor(0x8E, 0x93, 0x99), size=9)
    ti = textbox(s, x, y + vh + 0.45, CW, 0.75, [[(t1, {})], [(t2, {'i': True, 'color': RGBColor(0xB9, 0xBB, 0xBE)})]],
                 17, font=SERIF, line=1.0, name=f'Proje {num}')
    rl = hline(s, x, y + vh + 1.3, CW, PAPER, 0.75, alpha=35)
    tl.fade_in(nl.shape_id, d + 200, 700, text=True)
    tl.fade_up(ti.shape_id, d + 250, 900, 0.02, text=True)
    tl.wipe_in(rl.shape_id, d + 400, 800, 'left')
    for j, (val, dec, unit, lab) in enumerate(kpis):
        ky = y + vh + 1.38 + j * 1.15
        counter(s, tl, x, ky, CW, val, dec, unit, start=2300 + k * 300 + j * 250, name=f'KPI {num}-{j}')
        kl = label(s, x, ky + 0.8, CW, lab, color=RGBColor(0xB9, 0xBB, 0xBE), size=9)
        tl.fade_in(kl.shape_id, 2300 + k * 300 + j * 250, 600, text=True)
    if k:
        vl = vline(s, x - GAP / 2, 1.9, 4.9, PAPER, 0.5, alpha=15)
        tl.fade_in(vl.shape_id, 600, 800)
finish(s, tl, 'fade', notes='Rakamlar 0’dan sayarak çıkar (≈1,4 sn). Kartlardaki videolar sessiz döngüde oynar. '
                            'Videolar ekranda kendiliğinden döner; tıklama gerekmez.')

# ================================================================ SLIDE 7 — TEŞEKKÜRLER (akan fotoğraf duvarı)
s = prs.slides.add_slide(BLANK)
tl = Timeline()
rect(s, 0, 0, SW, SH, RGBColor(0x07, 0x08, 0x0A), name='Arka plan')
WALL = [['p2_image4.png', 'p2_image3.jpeg', 'p2_image8.jpeg', 'de_f_train.jpg', 'p2_image5.png', 'p2_image14.jpeg'],
        ['p2_image7.jpeg', 'p2_image13.png', 'de_f_cube.jpg', 'p2_image11.jpeg', 'p2_image10.jpeg', 'tile_c200.jpg'],
        ['p2_image12.png', 'f_canyon.jpg', 'f_kamp2.jpg', 'f_melis.jpg', 'de_f_road.jpg', 'f_kamp1.jpg']]
RH, G = 2.42, 0.07
for row, lst in enumerate(WALL):
    ry = -0.1 + row * (RH + G)
    ws = [RH * Image.open(A + f).width / Image.open(A + f).height for f in lst]
    tot = sum(ws) + G * (len(ws) - 1)
    dirn = 1 if row % 2 == 0 else -1
    shift = (tot - SW) / SW            # travel the full extra width of the strip
    x = 0 if dirn > 0 else SW - tot
    x = -(tot - SW) if dirn > 0 else 0
    for f, w in zip(lst, ws):
        ph = pic(s, A + f, x, ry, w, RH, name=f'Akış {f}')
        tl.fade_in(ph.shape_id, 0, 900)
        tl.move(ph.shape_id, 0, 14000, dirn * shift, 0, loop=True, autorev=True, accel=30000, decel=30000)
        x += w + G
rect(s, 0, 0, SW, SH, RGBColor(0x07, 0x08, 0x0A), alpha=30, name='Hafif karartma')
gradient_rect(s, 0, 2.5, SW, 2.5, [(0, '07080A', 0), (30, '07080A', 72), (70, '07080A', 72), (100, '07080A', 0)], angle=90, name='Orta bant')
tt = textbox(s, 0, 2.75, SW, 1.1, [[('Teşekkürler.', {})]], 60, font=SERIF, align='c', anchor='m', name='Teşekkürler')
st = textbox(s, 0, 3.85, SW, 0.5, [[('140 yıl. Ve yolculuk ', {}), ('devam ediyor.', {'i': True})]], 22, font=SERIF,
             color=RGBColor(0xD0, 0xD1, 0xD3), align='c', name='Alt başlık')
lg = pic(s, A + 'logo140_white.png', (SW - 1.6) / 2, 4.5, w=1.6, name='140 logo')
tl.fade_up(tt.shape_id, 900, 1300, 0.03, text=True)
tl.fade_up(st.shape_id, 1400, 1100, 0.02, text=True)
tl.fade_in(lg.shape_id, 2000, 1100)
finish(s, tl, 'black', notes='Teşekkür: yapılan işlerin fotoğrafları üç şerit halinde zıt yönlere akar.')

prs.save(OUT)
print('saved', OUT)
