"""Opt3 360° slide: drop the bottom photo strip, add an auto-advancing tour of the 16 ring items."""
import sys, copy
sys.path.insert(0, '/tmp/claude-0/s/459197891523/scratchpad/k27/build')
from common import *  # noqa  (Presentation, Timeline, qn, etree, pic, rect, I, ...)

P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
AS = '/tmp/claude-0/s/459197891523/scratchpad/r360/card/'

# item name (= label shape name), photo file or None, nicer caption
ITEMS = [
    ('OneWeb/CRM', None), ('Açıkhava', 'acikhava.jpg'), ('140 PLACES', 'places.jpg'),
    ('140. Yıl Doğu Ekspresi Tren Yolculuğu', 'dogu.jpg'), ('Dijital Kampanya & iş birlikleri', 'kampanya.jpg'),
    ('C 200 4MATIC 140th Year Edition', 'c200.jpg'), ('Sektörel medya', None), ('İç İletişim', 'iciletisim.jpg'),
    ('SEO & SEM', None), ('Şirket Etkinliği', None), ('Sanat İş Birliği', None),
    ('Müşteri& Acente Etkinlikleri', None), ('S-Serisi Dünya Prömiyeri', 'sclass.jpg'),
    ('Klasik Araç Sergileme', None), ('MB Müzesi Stuttgart', 'muze.jpg'), ('Özel İndirimler', None),
]
T0, STEP, XF = 3200, 500, 200           # 3 s after the Boğaz clip starts, 1.3 s per item
SHIFT = 0.45                              # ring block moved down into the freed space
CX, CY, D = 4.93, 1.653 + SHIFT, 3.472     # video circle


def run_props(el, size=None, bold=None, alpha=None, color='FFFFFF'):
    for r in el.iter(qn('a:rPr')):
        if size: r.set('sz', str(size))
        if bold is not None: r.set('b', '1' if bold else '0')
        sf = r.find(qn('a:solidFill'))
        if sf is not None:
            r.remove(sf)
        sf = etree.SubElement(r, qn('a:solidFill'))
        c = etree.SubElement(sf, qn('a:srgbClr')); c.set('val', color)
        if alpha: etree.SubElement(c, qn('a:alpha')).set('val', str(alpha))
        r.remove(sf); r.insert(0, sf)


def tb(slide, x, y, w, h, text, size, font='Arial', bold=False, color='FFFFFF', align='ctr', name=None, alpha=None):
    s = slide.shapes.add_textbox(I(x), I(y), I(w), I(h))
    if name: s.name = name
    tf = s.text_frame
    bp = tf._txBody.find(qn('a:bodyPr'))
    for k in ('lIns', 'tIns', 'rIns', 'bIns'): bp.set(k, '0')
    bp.set('anchor', 'ctr'); bp.set('wrap', 'square')
    p = tf.paragraphs[0]; p._p.get_or_add_pPr().set('algn', align)
    r = p.add_run(); r.text = text
    rp = r._r.get_or_add_rPr(); rp.set('lang', 'tr-TR'); rp.set('sz', str(int(size * 100)))
    if bold: rp.set('b', '1')
    sf = etree.SubElement(rp, qn('a:solidFill')); c = etree.SubElement(sf, qn('a:srgbClr')); c.set('val', color)
    if alpha: etree.SubElement(c, qn('a:alpha')).set('val', str(alpha))
    for t in ('a:latin', 'a:ea', 'a:cs'):
        etree.SubElement(rp, qn(t)).set('typeface', font)
    return s


def oval(slide, x, y, d, fill=None, line=None, lw=1.0, name=None, alpha=None):
    s = slide.shapes.add_shape(MSO_SHAPE.OVAL, I(x), I(y), I(d), I(d))
    if name: s.name = name
    s.shadow.inherit = False
    if fill:
        s.fill.solid(); s.fill.fore_color.rgb = RGBColor.from_string(fill)
        if alpha:
            etree.SubElement(s.fill._xPr.find(qn('a:solidFill'))[0], qn('a:alpha')).set('val', str(alpha))
    else:
        s.fill.background()
    if line:
        s.line.color.rgb = RGBColor.from_string(line); s.line.width = Pt(lw)
    else:
        s.line.fill.background()
    st = s._element.find(qn('p:style'))
    if st is not None: s._element.remove(st)
    return s


from PIL import ImageFont
FONT = ImageFont.truetype('/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf', 100)


import os
CD = '/tmp/claude-0/s/459197891523/scratchpad/r360/cardc/'


def main(src, dst):
    prs = Presentation(src)
    slide = prs.slides[0]
    tree = slide.shapes._spTree
    by = {sh.name: sh for sh in slide.shapes}
    # shrink the ring block a little and centre it, so the photo cards can orbit around it
    S, C0, C1 = 0.8, (6.67, 3.39), (6.67, 4.2)
    E = 914400
    T = lambda x, y: (C1[0] + (x - C0[0]) * S, C1[1] + (y - C0[1]) * S)
    labels = {nm for nm, _ in ITEMS}
    dots = {}
    for k, (nm, _) in enumerate(ITEMS):
        d = by[f'Nokta {k + 1}']; l = by[nm]
        dots[nm] = (d.left, d.top, l.left - d.left, l.top - d.top)
    for sh in slide.shapes:
        nm = sh.name
        if nm in ('Arka plan', 'Perde', 'Başlık') or nm.startswith('Foto') or nm in labels:
            continue
        x, y = sh.left / E, sh.top / E
        park = 20.8333 if nm.startswith('360 kare') else 0.0
        nx, ny = T(x, y - park)
        sh.left, sh.top = I(nx), I(ny + park)
        sh.width, sh.height = I(sh.width / E * S), I(sh.height / E * S)
        if nm.startswith('360'):
            for r in sh._element.iter(qn('a:rPr')):
                if r.get('sz'): r.set('sz', str(int(int(r.get('sz')) * S)))
    for nm in labels:
        dl, dt, ox, oy = dots[nm]
        d = by[f'Nokta {[n for n, _ in ITEMS].index(nm) + 1}']
        by[nm].left, by[nm].top = d.left + ox, d.top + oy

    # 1) remove bottom photo strip + its animations
    old = [sh for sh in slide.shapes if sh.name.startswith('Foto')]
    ids = {str(sh.shape_id) for sh in old}
    for sh in old:
        tree.remove(sh._element)
    timing = slide._element.find(P + 'timing')
    grp = [c for c in timing.iter(P + 'cTn') if c.get('id') == '4'][0].find(P + 'childTnLst')
    for par in list(grp):
        if any(t.get('spid') in ids for t in par.iter(P + 'spTgt')):
            grp.remove(par)
    bldlst = timing.find(P + 'bldLst')
    for b in list(bldlst):
        if b.get('spid') in ids:
            bldlst.remove(b)
    # drop media-only leftovers pointing to removed shapes, if any
    for par in list(timing.iter(P + 'video')):
        t = next(par.iter(P + 'spTgt'))
        if t.get('spid') in ids:
            par.getparent().remove(par)

    tl = Timeline()
    # existing build groups per text shape, so new effects get fresh grpIds
    for b in bldlst:
        s = int(b.get('spid')); tl._grp[s] = max(tl._grp.get(s, -1), int(b.get('grpId')))

    n = len(ITEMS)
    import math
    from PIL import Image as PI
    RX, RY, ECX, ECY, PW = 5.3, 2.54, 6.67, 4.2, 2.6
    CW, CH = 2.1, 1.35
    sp_ = lambda v: math.copysign(abs(v) ** (2 / PW), v)
    # equal spacing along the curve, item 1 and 16 symmetric around 12 o'clock
    M = 4000
    pts = [(ECX + RX * sp_(math.sin(2 * math.pi * j / M)), ECY - RY * sp_(math.cos(2 * math.pi * j / M))) for j in range(M + 1)]
    cum = [0.0]
    for a, b in zip(pts, pts[1:]):
        cum.append(cum[-1] + math.hypot(b[0] - a[0], b[1] - a[1]))
    L = cum[-1]
    def at(dist):
        dist %= L
        j = next(k for k, v in enumerate(cum) if v >= dist)
        return pts[j], 2 * math.pi * j / M
    SLOT = [at(L * (k + 0.5) / 16) for k in range(16)]
    os.makedirs(CD, exist_ok=True)
    for i, (name, photo) in enumerate(ITEMS):
        t = T0 + i * STEP
        end = t + STEP
        last = i == n - 1
        lab = by[name]
        dot = by[f'Nokta {i + 1}']
        dx, dy = dot.left / 914400 + 0.04, dot.top / 914400 + 0.04
        right = i < 8
        lx, ly, lw_ = lab.left / 914400, lab.top / 914400, lab.width / 914400
        lyc = ly + 0.125

        (ex, ey), th = SLOT[i]
        if i == 3:
            ey -= 0.36          # keep the long Doğu Ekspresi label clear
        cx, cy = ex - CW / 2, ey - CH / 2
        ux, uy = math.sin(th), -math.cos(th) * RY / RX            # outward direction
        nrm = math.hypot(ux, uy); ux, uy = ux / nrm * 0.35, uy / nrm * 0.35
        sx, sy = cx - ux, cy - uy                                 # start a bit inward, glide out

        if photo:
            im = PI.open(AS + photo).convert('RGB')
            W, H = im.size; R = CW / CH
            if W / H > R: nw, nh = int(H * R), H
            else: nw, nh = W, int(W / R)
            im = im.crop(((W - nw) // 2, (H - nh) // 2, (W - nw) // 2 + nw, (H - nh) // 2 + nh)).resize((780, int(780 / R)))
            g = PI.new('L', (1, im.height))
            for yy in range(im.height):
                f = max(0.0, (yy / im.height - 0.5) / 0.5)
                g.putpixel((0, yy), 0)
            shade = PI.new('RGB', im.size, (8, 12, 18))
            im = PI.composite(shade, im, g.resize(im.size))
            fn = f'{CD}c{i + 1:02d}.jpg'; im.save(fn, quality=92)
            card = pic(slide, fn, sx, sy, CW, CH, name=f'Tur {i + 1:02d} kart')
            cap = None
        else:
            card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, I(sx), I(sy), I(CW), I(CH))
            card.name = f'Tur {i + 1:02d} kart'
            st = card._element.find(qn('p:style')); card._element.remove(st)
            card.fill.solid(); card.fill.fore_color.rgb = RGBColor(0x1E, 0x29, 0x36)
            cap = slide.shapes.add_textbox(I(sx + 0.12), I(sy + 0.1), I(CW - 0.24), I(CH - 0.2))
            cap.name = f'Tur {i + 1:02d} kart yazı'
        card.line.color.rgb = RGBColor(0xFF, 0xFF, 0xFF); card.line.width = Pt(0.5)
        etree.SubElement(card.line._ln.find(qn('a:solidFill'))[0], qn('a:alpha')).set('val', '70000')
        eff = etree.SubElement(card._element.spPr, qn('a:effectLst'))
        sh = etree.SubElement(eff, qn('a:outerShdw')); sh.set('blurRad', str(I(0.16))); sh.set('dist', str(I(0.05)))
        sh.set('dir', '5400000'); sh.set('algn', 'ctr'); sh.set('rotWithShape', '0')
        c = etree.SubElement(sh, qn('a:srgbClr')); c.set('val', '000000'); etree.SubElement(c, qn('a:alpha')).set('val', '45000')

        if cap is not None:
          tf = cap.text_frame; tf.word_wrap = True
          bp = tf._txBody.find(qn('a:bodyPr'))
          for kk in ('lIns', 'tIns', 'rIns', 'bIns'): bp.set(kk, '0')
          bp.set('anchor', 'b' if photo else 'just')
          lines = ((f'{i + 1:02d}', 7 if photo else 18, 'Arial' if photo else 'Georgia', False, 70000),
                   (name, 7.5 if photo else 9.5, 'Arial' if photo else 'Georgia', bool(photo), None))
          for j, (txt, sz, fnt, bold, al) in enumerate(lines):
              p = tf.paragraphs[0] if j == 0 else tf.add_paragraph()
              p._p.get_or_add_pPr().set('algn', 'l')
              r = p.add_run(); r.text = txt
              rp = r._r.get_or_add_rPr(); rp.set('lang', 'tr-TR'); rp.set('sz', str(int(sz * 100)))
              if bold: rp.set('b', '1')
              sf = etree.SubElement(rp, qn('a:solidFill')); cc = etree.SubElement(sf, qn('a:srgbClr')); cc.set('val', 'FFFFFF')
              if al: etree.SubElement(cc, qn('a:alpha')).set('val', str(al))
              for tt in ('a:latin', 'a:ea', 'a:cs'):
                  etree.SubElement(rp, qn(tt)).set('typeface', fnt)

        # --- active item glows in place (kept BELOW the photo cards, nothing white on top of a photo)
        hl = copy.deepcopy(lab._element)
        nid = max(int(e.get('id')) for e in tree.iter(qn('p:cNvPr'))) + 1
        hl.find('.//' + qn('p:cNvPr')).set('id', str(nid))
        hl.find('.//' + qn('p:cNvPr')).set('name', f'Tur {i + 1:02d} ışıltı')
        run_props(hl, size=1150, bold=True)
        for r in hl.iter(qn('a:rPr')):
            eff = etree.Element(qn('a:effectLst'))
            gl = etree.SubElement(eff, qn('a:glow')); gl.set('rad', str(int(Pt(7))))
            gc = etree.SubElement(gl, qn('a:srgbClr')); gc.set('val', '9FD8E0')
            etree.SubElement(gc, qn('a:alpha')).set('val', '55000')
            r.find(qn('a:solidFill')).addnext(eff)
        lab._element.addnext(hl)
        gdot = oval(slide, dx - 0.08, dy - 0.08, 0.16, fill='FFFFFF', name=f'Tur {i + 1:02d} ışıltı nokta')
        ge = gdot._element.spPr.find(qn('a:effectLst'))
        if ge is None:
            ge = etree.SubElement(gdot._element.spPr, qn('a:effectLst'))
        gl = etree.SubElement(ge, qn('a:glow')); gl.set('rad', str(int(Pt(9))))
        gc = etree.SubElement(gl, qn('a:srgbClr')); gc.set('val', '9FD8E0'); etree.SubElement(gc, qn('a:alpha')).set('val', '60000')
        dot._element.addnext(gdot._element)

        for p_, tx in ((card, False),) + (((cap, True),) if cap is not None else ()):
            tl.fade_in(p_.shape_id, t + 30, 180, text=tx)
            tl.move(p_.shape_id, t + 30, 300, ux / SW, uy / SH, decel=100000, text=tx)
        tl.fade_out(lab.shape_id, t, 100, text=True)
        tl.fade_in(nid, t, 150, text=True)
        tl.fade_in(gdot.shape_id, t, 150)
        hold = end + (500 if last else 0)
        tl.fade_out(nid, hold, 400 if last else 120, text=True)
        tl.fade_out(gdot.shape_id, hold, 400 if last else 120)
        tl.fade_in(lab.shape_id, hold, 400 if last else 120, text=True)

    # merge new effects into the slide's auto-start group
    new = etree.fromstring(tl.xml())
    srcg = [c for c in new.iter(P + 'cTn') if c.get('id') == '4'][0].find(P + 'childTnLst')
    nxt = max(int(c.get('id')) for c in timing.iter(P + 'cTn')) + 1
    for par in list(srcg):
        for c in par.iter(P + 'cTn'):
            c.set('id', str(nxt)); nxt += 1
        grp.append(par)
    nb = new.find(P + 'bldLst')
    if nb is not None:
        for b in list(nb):
            bldlst.append(b)
    prs.save(dst)
    print('saved', dst)


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
