"""Ana destenin 4. slaytına (360° İletişim) 360° turu gömer.
Akış: halka ortada açılır -> 16 kalem x 0,7 sn tur, fotoğraflar açılır -> halka sola kayar, 4 grup listesi gelir.
Tura özel şekiller düzenleme görünümünde slaytın 8 inç ALTINDA durur; animasyon onları yerine taşır.
Kullanım: python build360_entegre.py kaynak.pptx cikti.pptx"""
import sys, os, io, math
from PIL import Image
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Pt
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from common import (textbox, rect, pic, I, RGBColor, SERIF, SANS, SW, SH, MSO_SHAPE)
from anim import Timeline
AS = os.path.join(HERE, '..', 'assets')
CARDS, DECK = os.path.join(AS, '360_kartlar'), os.path.join(AS, 'deck')

CX, CY, R = 3.75, 4.45, 1.95            # halkanın slayttaki son yeri
TX = SW / 2                             # turdaki merkez (aynı yükseklik)
OFF = TX - CX
PARK = 8.0
STEP, T0 = 700, 3200                    # video 0,2 sn'de başlar, tur 3 sn sonra
PAPER = RGBColor(0xF4, 0xF3, 0xF0)
# (ad, foto, (x, y, w, h), yatay kırpma odağı)
# (temsili) = kalemin kendi fotoğrafı yok; desteden kampanya görseli kondu, gerçeği gelince değişecek
GROUPS = [
    [('S-Serisi\nDünya Prömiyeri', 'sclass.jpg', (7.95, .5, 2.35, 1.1), .5),
     ('C 200 4MATIC\n140th Year Edition', 'c200.jpg', (10.4, .5, 2.25, 1.1), .55),
     ('140. Yıl\nDoğu Ekspresi', 'dogu.jpg', (8.95, 1.7, 2.2, 1.1), .5),
     ('Özel\nİndirimler', 'indirim.jpg', (11.25, 1.7, 1.4, 1.1), .5)],             # temsili
    [('140 Year\nFestival', 'festival.jpg', (9.05, 2.9, 3.6, 1.6), .5),
     ('140 Years.\n140 Places.', 'places.jpg', (11.05, 4.6, 1.6, 1.1), .5),
     ('Klasik Araç\nSergileme', 'klasik.jpg', (8.85, 5.8, 1.3, 1.15), .5),
     ('MB Müzesi\nStuttgart', 'muze.jpg', (9.05, 4.6, 1.9, 1.1), .5),
     ('Kırmızı Çocuklar\nDerneği Bağışı', 'kirmizi.jpg', (10.25, 5.8, 2.4, 1.15), .5)],
    [('Dijital Kampanya\n& İş Birlikleri', 'kampanya.jpg', (2.75, 5.85, 1.6, 1.1), .5),
     ('SEO & SEM', 'seo.jpg', (.7, 5.85, 1.95, 1.1), .5),                           # temsili
     ('Sektörel\nMedya', 'sektorel.jpg', (1.85, 4.29, 2.5, 1.46), .5),             # gazete küpürü (364 px: daha büyük kullanma)
     ('Açıkhava', 'acikhava.jpg', (.7, 4.29, 1.05, 1.46), .5)],
    [('OneWeb / CRM', 'oneweb.jpg', (2.9, 3.12, 1.45, 1.07), .95),                  # temsili
     ('Şirket\nEtkinliği', 'sirket.jpg', (.7, 1.95, 2.1, 2.24), .5),
     ('İç İletişim', 'iciletisim.jpg', (2.9, 1.95, 1.45, 1.07), .5)],
]
CIKAN = ('Müşteri & Acente Etkinlikleri', 'Sanat İş Birliği')     # kullanıcı isteğiyle turdan ve son listeden çıktı
N = sum(map(len, GROUPS))
T1 = T0 + N * STEP
CARD_OUT = T1 + 700
GLIDE, GLIDE_D = T1 + 900, 1300
LISTS = GLIDE + 650
clamp = lambda v: max(0.0, min(1.0, v))
smooth = lambda u: (lambda u: u * u * u * (u * (6 * u - 15) + 10))(clamp(u))
glide = lambda t: OFF * (1 - smooth((t - GLIDE) / GLIDE_D))


class TL(Timeline):
    def effect(self, spid, start, dur, text=False, fx=None, fy=None, keys=(), filt=None, fdur=500, vis=True):
        """Tek giriş efekti: görünür yap + isteğe bağlı filtre + mutlak zamana bağlı konum eğrisi (inç)."""
        b = self._set(spid, 'visible') if vis else ''
        if filt:
            b += (f'<p:animEffect transition="in" filter="{filt}"><p:cBhvr><p:cTn id="{{ID}}" dur="{fdur}"/><p:tgtEl>'
                  f'<p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>')
        for ax, f, full in (('x', fx, SW), ('y', fy, SH)):
            if f is None:
                continue
            ks = sorted({start, start + dur, *(k for k in keys if start < k < start + dur)})
            tav = ''.join(f'<p:tav tm="{round((k - start) / dur * 100000)}"><p:val><p:strVal val="#ppt_{ax}'
                          f'{f(k) / full:+.5f}"/></p:val></p:tav>' for k in ks)
            b += (f'<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="{{ID}}" dur="{dur}" '
                  f'fill="hold"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_{ax}'
                  f'</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst>{tav}</p:tavLst></p:anim>')
        self._wrap(0, 'entr', 0, start, b, spid, text)


GK = [GLIDE + GLIDE_D * i / 24 for i in range(25)]
UP = lambda t: -PARK


def main(src, dst):
    prs = Presentation(src)
    s = prs.slides[3]
    by = {sh.name: sh for sh in s.shapes}
    old = s._element.find(qn('p:timing'))
    s._element.remove(old)
    tl = TL()
    for sh in s.shapes:                       # "İLETIŞIM" -> "İLETİŞİM"
        if sh.has_text_frame:
            for t in sh._element.iter(qn('a:t')):
                t.text = t.text.replace('İLETIŞIM', 'İLETİŞİM').replace('STRATEJISI', 'STRATEJİSİ')

    n = 0
    for sh in s.shapes:
        if sh.name.startswith('Grup listesi'):
            for q in list(sh.text_frame.paragraphs):
                if q.text.strip() in CIKAN:
                    q._p.getparent().remove(q._p); n += 1
    assert n == len(CIKAN), n

    # --- akan duvar: mevcut hareket aynen
    rows = {}
    for sh in s.shapes:
        if sh.name.startswith('Duvar'):
            rows.setdefault(round(sh.top / 914400, 1), []).append(sh)
    for r, (_, lst) in enumerate(sorted(rows.items())):
        tot = (max(p.left + p.width for p in lst) - min(p.left for p in lst)) / 914400
        for p in lst:
            tl.fade_in(p.shape_id, 0, 900)
            tl.move(p.shape_id, 0, 12000, (1 if r % 2 == 0 else -1) * (tot - SW) / SW, 0, loop=True, autorev=True,
                    accel=25000, decel=25000)
    before = lambda ref, el: ref._element.addprevious(el._element)

    veil = rect(s, 0, PARK, SW, SH, RGBColor(0x0B, 0x0D, 0x10), alpha=50, name='Tur karartma')
    before(by['TextBox 24'], veil)
    tl.effect(veil.shape_id, 0, CARD_OUT + 2000, fy=UP, filt='fade', fdur=900)
    tl.fade_out(veil.shape_id, CARD_OUT, 1300)

    tl.fade_in(by['TextBox 24'].shape_id, 200, 800, text=True)
    tl.fade_up(by['Başlık'].shape_id, 350, 1000, 0.03, text=True)

    # --- halka: ortada açılır, turdan sonra yerine kayar
    def ring(sh, start, filt='fade', fdur=900, text=False):
        tl.effect(sh.shape_id, start, GLIDE + GLIDE_D - start, text=text, fx=glide, keys=GK, filt=filt, fdur=fdur)
    ring(by['Halka zemin'], 300)
    ring(by['Halka taban'], 500)
    ring(by['Halka noktalı'], 700)
    tl.spin(by['Halka noktalı'].shape_id, 700, 60000)
    ring(by['İç halka'], 800)
    vr = R - 0.42
    mv = s.shapes.add_movie(os.path.join(DECK, 'bosphorus_daire.mp4'), I(CX - vr), I(CY - vr), I(2 * vr), I(2 * vr),
                            poster_frame_image=os.path.join(DECK, 'bosphorus_daire_poster.jpg'), mime_type='video/mp4')
    s._element.remove(s._element.find(qn('p:timing')))
    mv.name = 'Video (Boğaz)'
    mv._element.spPr.find(qn('a:prstGeom')).set('prst', 'ellipse')
    vv = rect(s, CX - vr, CY - vr, 2 * vr, 2 * vr, RGBColor(0x0B, 0x0D, 0x10), alpha=56, shape=MSO_SHAPE.OVAL,
              name='Video perdesi')
    before(by['İç halka'], mv); before(by['İç halka'], vv)
    ring(mv, 200); ring(vv, 200)
    tl.play_video(mv.shape_id, 7567, delay=200)

    # --- merkez: sayaç + aktif kalemin adı
    ring(by['360'], T1 + 450, 'fade', 600, text=True)
    lab = by['TextBox 31']
    tl.effect(lab.shape_id, 1000, T0 - 1000, text=True, fx=lambda t: OFF, filt='fade', fdur=700)
    tl.fade_out(lab.shape_id, T0 - 180, 180, text=True)
    ring(lab, T1 + 650, 'fade', 500, text=True)

    marks = []                                # (derece, zaman)
    k = 0
    starts = []
    for g, items in enumerate(GROUPS):
        starts.append(T0 + k * STEP)
        marks.append((90 * g, T0 + k * STEP)); k += len(items)
    marks.append((360, T1))

    def t_at(deg):
        for (a, ta), (b, tb) in zip(marks, marks[1:]):
            if deg <= b:
                return ta + (tb - ta) * (deg - a) / (b - a)

    def deg_at(t):
        for (a, ta), (b, tb) in zip(marks, marks[1:]):
            if t <= tb:
                return a + (b - a) * clamp((t - ta) / (tb - ta))
        return 360.0

    # tur sırasında halkanın içi koyulaşır, kalemin adı büyük ve ortada; sayaç üstünde küçük durur
    dark = rect(s, TX - vr, CY - vr + PARK, 2 * vr, 2 * vr, RGBColor(0x0B, 0x0D, 0x10), alpha=62, shape=MSO_SHAPE.OVAL, name='Tur iç karartma')
    before(by['İç halka'], dark)
    tl.effect(dark.shape_id, T0 - 500, T1 - T0 + 1200, fy=UP, filt='fade', fdur=500)
    tl.fade_out(dark.shape_id, T1, 600)
    z = textbox(s, TX - 1.4, CY - 0.62 + PARK, 2.8, 0.95, [[('0°', {})]], 60, font=SERIF, align='c', anchor='m', name='Tur açılış 0')
    tl.effect(z.shape_id, 900, T0 - 900, text=True, fy=UP, filt='fade', fdur=900)
    tl.fade_out(z.shape_id, T0 - 250, 250, text=True)
    for d in range(0, 360, 5):
        f = textbox(s, TX - .8, CY - 1.12 + PARK, 1.6, .36, [[(f'{d}°', {})]], 18, font=SERIF, align='c', anchor='m',
                    name=f'Tur sayaç {d:03d}', color=RGBColor(0xD0, 0xD1, 0xD3))
        a, b = round(t_at(d)), round(t_at(d + 5))
        tl.effect(f.shape_id, a, b - a + 200, text=True, fy=UP, filt='fade' if d == 0 else None, fdur=200)
        tl.disappear(f.shape_id, b, text=True)

    # --- dört yay tam sayaç hızında çizilir
    for g, items in enumerate(GROUPS):
        full = len(items) * STEP * 4
        ring(by[f'Grup yayı 0{g + 1}'], starts[g] - g * len(items) * STEP, 'wheel(1)', full)
        ring(by[f'Grup no 0{g + 1}'], starts[g], 'fade', 500, text=True)

    # --- yayın ucunda giden ışık
    dot = rect(s, TX - .06, CY - .06 + PARK, .12, .12, RGBColor(255, 255, 255), shape=MSO_SHAPE.OVAL, name='Tur ışığı')
    ef = dot._element.spPr.find(qn('a:effectLst'))
    gl = etree.SubElement(ef, qn('a:glow')); gl.set('rad', str(int(Pt(11))))
    c = etree.SubElement(gl, qn('a:srgbClr')); c.set('val', '9FD8E0'); etree.SubElement(c, qn('a:alpha')).set('val', '60000')
    ang = lambda t: math.radians(deg_at(t))
    tl.effect(dot.shape_id, T0 - 300, T1 - T0 + 900, filt='fade', fdur=300, keys=[t_at(d) for d in range(0, 361, 5)],
              fx=lambda t: R * math.sin(ang(t)), fy=lambda t: -PARK - R * math.cos(ang(t)))
    tl.fade_out(dot.shape_id, T1 + 50, 400)

    # --- kalemler ve fotoğraflar
    k = 0
    for items in GROUPS:
        for name, photo, box, focus in items:
            t = T0 + k * STEP; k += 1
            last = k == N
            nm = textbox(s, TX - 1.5, CY - .62 + PARK, 3.0, 1.3, [[(ln, {})] for ln in name.split('\n')], 30, font=SERIF,
                         align='c', anchor='m', line=.95, name=f'Tur {k:02d} ad', color=RGBColor(255, 255, 255))
            nm.text_frame.word_wrap = False
            hold = STEP - 130 + (450 if last else 0)
            tl.effect(nm.shape_id, t, hold + 200, text=True, filt='fade', fdur=200, keys=[t + 40 * i for i in range(1, 9)],
                      fy=lambda u, t=t: -PARK + .1 * (1 - clamp((u - t) / 320)) ** 3)
            tl.fade_out(nm.shape_id, t + hold, 130, text=True)
            if not photo:
                continue
            x, y, w, h = box
            im = Image.open(os.path.join(CARDS, photo)).convert('RGB')
            W, H = im.size; ar = w / h
            if photo == 'c200.jpg':           # alttaki yarım 140 logosu kırpılsın
                H = int(H * .88)
            cw, ch = (int(H * ar), H) if W / H > ar else (W, int(W / ar))
            x0, y0 = int((W - cw) * focus), (H - ch) // 2
            buf = io.BytesIO(); im.crop((x0, y0, x0 + cw, y0 + ch)).save(buf, 'JPEG', quality=93); buf.seek(0)
            card = pic(s, buf, x, y + PARK, w, h, name=f'Tur {k:02d} foto')
            card._element.nvPicPr.cNvPr.set('descr', name.replace('\n', ' '))
            card.line.color.rgb = RGBColor(255, 255, 255); card.line.width = Pt(.5)
            etree.SubElement(card.line._ln.find(qn('a:solidFill'))[0], qn('a:alpha')).set('val', '45000')
            dx, dy = x + w / 2 - TX, y + h / 2 - CY
            n = math.hypot(dx, dy); dx, dy = dx / n, dy / n
            # merkezden dışa yumuşak kayma, sonra çok yavaş süzülme
            end = CARD_OUT + 900
            path = lambda u, t=t, end=end: -.55 * (1 - clamp((u - t) / 1000)) ** 3 + .05 * clamp((u - t) / (end - t))
            tl.effect(card.shape_id, t, end - t, filt='fade', fdur=600, keys=[t + 1000 * i / 14 for i in range(1, 15)],
                      fx=lambda u, p=path, d=dx: p(u) * d, fy=lambda u, p=path, d=dy: p(u) * d - PARK)
            # halkanın geçeceği sol taraf önce boşalır
            tl.fade_out(card.shape_id, CARD_OUT + (0 if x < TX else 200), 500)

    # --- 4 grup listesi: destedeki hareketin aynısı, daha sıkı aralıkla
    seq = [('Connector 34', 'TextBox 35'), ('Connector 40', 'TextBox 41'), ('Connector 46', 'TextBox 47'),
           ('Connector 52', 'TextBox 53')]
    for g, (rule, num) in enumerate(seq):
        d = LISTS + g * 300
        tl.wipe_in(by[rule].shape_id, d, 700, 'left')
        tl.fade_in(by[num].shape_id, d + 100, 600, text=True)
        tl.fade_up(by[f'Grup 0{g + 1}'].shape_id, d + 150, 800, .02, text=True)
        tl.fade_up(by[f'Grup listesi 0{g + 1}'].shape_id, d + 300, 900, .02, text=True)

    s._element.find(qn('p:transition')).addnext(etree.fromstring(tl.xml()))
    s.notes_slide.notes_text_frame.text = (
        f'Slayt kendiliğinden akar, tıklama gerekmez. İlk {T1 / 1000:.0f} saniyede halka ortada 0’dan 360°’ye döner; {N} çalışma '
        f'0,7 saniye arayla geçer. Ardından halka sola kayar ve dört grup listesi gelir '
        f'(yaklaşık {(LISTS + 2100) / 1000:.0f}. saniyede slayt son hâlindedir).')
    prs.save(dst)
    print('T1', T1, 'glide', GLIDE, 'lists', LISTS, 'done', LISTS + 2100)


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
