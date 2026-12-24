"""Ana destenin 4. slaytına (360° İletişim) 360° turu gömer.
Akış (tıklamasız): halka ortada açılır -> 16 kalem kronolojik, STEP arayla; ad ve tarih ortada, fotoğraf çevrede -> 360° İLETİŞİM.
Tura özel şekiller düzenleme görünümünde slaytın 8 inç ALTINDA durur; animasyon onları yerine taşır.
Kullanım: python build360_entegre.py kaynak.pptx cikti.pptx"""
import sys, os, io, math, copy
from PIL import Image
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Pt
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from common import (textbox, rect, pic, I, RGBColor, SERIF, SANS, SW, SH, MSO_SHAPE)
from build_inovasyon import TL as ClickTL
AS = os.path.join(HERE, '..', 'assets')
CARDS, DECK = os.path.join(AS, '360_kartlar'), os.path.join(AS, 'deck')

CX, CY, R = 3.75, 4.45, 1.95            # halkanın slayttaki son yeri
TX = SW / 2                             # turdaki merkez (aynı yükseklik)
OFF = TX - CX
PARK = 8.0
STEP, T0 = 650, 1100                    # kalem aralığı ve ilk kalem (ms)
PAPER = RGBColor(0xF4, 0xF3, 0xF0)
# Kalemler kronolojik; halka kesintisiz döner, kalem başına eşit pay düşer.
# (ad, tarih, foto, (x, y, w, h), yatay kırpma odağı)
# (temsili) = kalemin kendi fotoğrafı yok; desteden kampanya görseli kondu, gerçeği gelince değişecek
ITEMS = [
    ('S-Serisi\nDünya Prömiyeri', '29 Ocak 2026', 'sclass.jpg', (7.95, .5, 2.35, 1.1), .5),
    ('Çalışanlarımıza Özel\n140. Yıl Kutlaması', '7 Mayıs 2026', 'sirket.jpg', (10.4, .5, 2.25, 1.1), .5),
    ('140. Yıl\nDoğu Ekspresi', '11–15 Mayıs 2026', 'dogu.jpg', (8.95, 1.7, 1.8, 1.1), .5),
    ('C 200 4MATIC\n140th Year Edition', 'Haziran 2026', 'c200.jpg', (10.85, 1.7, 1.8, 1.1), .55),
    ('140. Yıla Özel %14\nEn Yakıt Şarj İndirimi', 'Haziran – Aralık 2026', 'en_yakit.jpg', (9.05, 2.9, 1.3, 1.6), .1),
    ('140 Years.\n140 Places.', 'İstanbul, 3–7 Eylül 2026', 'places.jpg', (10.45, 2.9, 2.2, 1.6), .5),
    ('İç İletişim', 'Eylül – Ekim 2026', 'iciletisim.jpg', (9.05, 4.6, 1.5, 1.1), .5),
    ('Klasik Araç\nSergileme', 'Eylül 2026', 'klasik.jpg', (10.65, 4.6, 2.0, 1.1), .5),
    ('OneWeb / CRM', 'Eylül 2026', 'oneweb.jpg', (8.85, 5.8, 1.3, 1.15), .95),                         # temsili
    ('The 140\nFestival', '17–18 Ekim 2026', 'festival.jpg', (.7, 1.95, 3.65, 1.65), .5),
    ('MB Müzesi\nStuttgart', 'Aralık 2026', 'muze.jpg', (.7, 3.7, 1.75, 1.05), .5),
    ('Kırmızı Çocuklar\nDerneği Bağışı', 'Aralık 2026', 'kirmizi.jpg', (10.25, 5.8, 2.4, 1.15), .5),
    # yıl boyunca sürenler
    ('Dijital Kampanya\n& İş Birlikleri', 'Yıl boyunca', 'kampanya.jpg', (2.55, 3.7, 1.8, 1.05), .5),
    ('SEO & SEM', 'Yıl boyunca', 'seo.jpg', (2.3, 6.15, 2.05, .8), .5),                          # temsili
    ('Sektörel\nMedya', 'Yıl boyunca', 'sektorel.jpg', (2.3, 4.85, 2.05, 1.2), .5),               # gazete küpürü (364 px: daha büyük kullanma)
    ('Açıkhava', 'Yıl boyunca', 'acikhava.jpg', (.7, 4.85, 1.5, 2.1), .5),
]

SEQ = [('Connector 34', 'TextBox 35'), ('Connector 40', 'TextBox 41'), ('Connector 46', 'TextBox 47'),
       ('Connector 52', 'TextBox 53')]          # (çizgi, numara)
N = len(ITEMS)
clamp = lambda v: max(0.0, min(1.0, v))


class TL(ClickTL):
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

    # açılıştaki dört grup listesi kaldırıldı (kullanıcı isteği); halka baştan ortada
    for sh in list(s.shapes):
        if sh.name.startswith(('Grup 0', 'Grup listesi', 'Grup no', 'Liste arkası')) or sh.name in sum(SEQ, ()):
            sh._element.getparent().remove(sh._element)
        elif sh.name.startswith(('Halka', 'İç halka', 'Grup yayı')) or sh.name in ('360', 'TextBox 31'):
            sh.left += I(OFF)

    # --- akan duvar: mevcut hareket aynen
    rows = {}
    for sh in s.shapes:
        if sh.name.startswith('Duvar'):
            rows.setdefault(round(sh.top / 914400, 1), []).append(sh)
    for r, (_, lst) in enumerate(sorted(rows.items())):
        tot = (max(p.left + p.width for p in lst) - min(p.left for p in lst)) / 914400
        for p in lst:
            tl.fade_in(p.shape_id, 0, 600)
            tl.move(p.shape_id, 0, 12000, (1 if r % 2 == 0 else -1) * (tot - SW) / SW, 0, loop=True, autorev=True,
                    accel=25000, decel=25000)
    before = lambda ref, el: ref._element.addprevious(el._element)

    veil = rect(s, 0, 0, SW, SH, RGBColor(0x0B, 0x0D, 0x10), alpha=50, name='Tur karartma')
    before(by['TextBox 24'], veil)
    vr = R - 0.42
    mv = s.shapes.add_movie(os.path.join(DECK, 'bosphorus_daire.mp4'), I(TX - vr), I(CY - vr), I(2 * vr), I(2 * vr),
                            poster_frame_image=os.path.join(DECK, 'bosphorus_daire_poster.jpg'), mime_type='video/mp4')
    s._element.remove(s._element.find(qn('p:timing')))
    mv.name = 'Video (Boğaz)'
    mv._element.spPr.find(qn('a:prstGeom')).set('prst', 'ellipse')
    vv = rect(s, TX - vr, CY - vr, 2 * vr, 2 * vr, RGBColor(0x0B, 0x0D, 0x10), alpha=56, shape=MSO_SHAPE.OVAL,
              name='Video perdesi')
    dark = rect(s, TX - vr, CY - vr + PARK, 2 * vr, 2 * vr, RGBColor(0x0B, 0x0D, 0x10), alpha=62, shape=MSO_SHAPE.OVAL, name='Tur iç karartma')
    for q in (mv, vv, dark):
        before(by['İç halka'], q)

    T1 = T0 + N * STEP                                       # halka tamamlanır
    # ========== açılış: halka ortada
    tl.fade_in(veil.shape_id, 0, 600)
    tl.fade_in(by['TextBox 24'].shape_id, 100, 600, text=True)
    tl.fade_up(by['Başlık'].shape_id, 200, 700, 0.03, text=True)
    rings = [mv, vv, by['Halka zemin'], by['Halka taban'], by['Halka noktalı'], by['İç halka']]
    for q, t in zip(rings, (100, 100, 150, 250, 350, 400)):
        tl.fade_in(q.shape_id, t, 600)
    tl.spin(by['Halka noktalı'].shape_id, 350, 60000)
    tl.play_video(mv.shape_id, 7567, delay=100)
    tl.effect(dark.shape_id, 300, 500, fy=UP, filt='fade', fdur=500)
    tl.fade_out(dark.shape_id, T1 + 500, 500)
    z = textbox(s, TX - 1.4, CY - 0.47 + PARK, 2.8, 0.95, [[('0°', {})]], 60, font=SERIF, align='c', anchor='m', name='Tur açılış 0')
    tl.effect(z.shape_id, 400, 400, text=True, fy=UP, filt='fade', fdur=400)
    tl.fade_out(z.shape_id, T0 - 120, 180, text=True)

    # ========== halka kesintisiz döner: dört yay, uçtaki ışık ve sayaç aynı hızda
    for g in range(4):
        tl.effect(by[f'Grup yayı 0{g + 1}'].shape_id, T0, T1 - T0, filt='wheel(1)', fdur=T1 - T0)
    dot = rect(s, TX - .06, CY - .06 + PARK, .12, .12, RGBColor(255, 255, 255), shape=MSO_SHAPE.OVAL, name='Tur ışığı')
    ef = dot._element.spPr.find(qn('a:effectLst'))
    gl = etree.SubElement(ef, qn('a:glow')); gl.set('rad', str(int(Pt(11))))
    c = etree.SubElement(gl, qn('a:srgbClr')); c.set('val', '9FD8E0'); etree.SubElement(c, qn('a:alpha')).set('val', '60000')
    ang = lambda t: 2 * math.pi * clamp((t - T0) / (T1 - T0))
    tl.effect(dot.shape_id, T0, T1 - T0, filt='fade', fdur=200, keys=[T0 + (T1 - T0) * q / 72 for q in range(1, 72)],
              fx=lambda t: R * math.sin(ang(t)), fy=lambda t: -PARK - R * math.cos(ang(t)))
    tl.fade_out(dot.shape_id, T1 + 100, 400)
    for d in range(0, 361, 5):
        f = textbox(s, TX - .8, CY - 1.17 + PARK, 1.6, .36, [[(f'{d}°', {})]], 18, font=SERIF, align='c', anchor='m', name=f'Tur sayaç {d:03d}',
                    color=RGBColor(0xD0, 0xD1, 0xD3))
        t = T0 + (T1 - T0) * d / 360
        tl.effect(f.shape_id, round(t), 40, text=True, fy=UP)
        if d < 360:
            tl.disappear(f.shape_id, round(t + (T1 - T0) / 72), text=True)
        else:
            tl.fade_out(f.shape_id, T1 + 350, 250, text=True)

    def yazi(paras, y, h, size, font, t0, t1, name, color=RGBColor(255, 255, 255), line=.95):
        tb = textbox(s, TX - 1.5, y + PARK, 3.0, h, paras, size, font=font, align='c', anchor='m', line=line, name=name, color=color)
        tb.text_frame.word_wrap = False
        tl.effect(tb.shape_id, t0, 280, text=True, filt='fade', fdur=180, keys=[t0 + 35 * i for i in range(1, 8)],
                  fy=lambda u: -PARK + .08 * (1 - clamp((u - t0) / 280)) ** 3)
        tl.fade_out(tb.shape_id, t1 - 110, 110, text=True)

    # ========== kalemler ve fotoğraflar
    for k, (name, tarih, photo, box, focus) in enumerate(ITEMS):
        t0 = T0 + k * STEP
        t1 = t0 + STEP + (450 if k == N - 1 else 0)
        sat = name.split('\n')
        yazi([[(ln, {})] for ln in sat], CY - .76, 1.15, min(30, int(30 * 18.5 / max(map(len, sat)))), SERIF, t0, t1, f'Tur {k + 1:02d} ad')
        yazi([[(tarih, {})]], CY + .44, .34, 15, SANS, t0, t1, f'Tur {k + 1:02d} tarih', RGBColor(0xE6, 0xE7, 0xE8))
        x, y, w, h = box
        im = Image.open(os.path.join(CARDS, photo)).convert('RGB')
        W, H = im.size; ar = w / h
        if photo == 'c200.jpg':           # alttaki yarım 140 logosu kırpılsın
            H = int(H * .88)
        cw, ch = (int(H * ar), H) if W / H > ar else (W, int(W / ar))
        x0, y0 = int((W - cw) * focus), (H - ch) // 2
        buf = io.BytesIO(); im.crop((x0, y0, x0 + cw, y0 + ch)).save(buf, 'JPEG', quality=93); buf.seek(0)
        card = pic(s, buf, x, y, w, h, name=f'Tur {k + 1:02d} foto')
        card._element.nvPicPr.cNvPr.set('descr', name.replace('\n', ' '))
        card.line.color.rgb = RGBColor(255, 255, 255); card.line.width = Pt(.5)
        etree.SubElement(card.line._ln.find(qn('a:solidFill'))[0], qn('a:alpha')).set('val', '45000')
        dx, dy = x + w / 2 - TX, y + h / 2 - CY
        n = math.hypot(dx, dy); dx, dy = dx / n, dy / n
        path = lambda u: -.55 * (1 - clamp((u - t0) / 900)) ** 3          # merkezden dışa yumuşak kayma
        tl.effect(card.shape_id, t0, 900, filt='fade', fdur=450, keys=[t0 + 900 * i / 14 for i in range(1, 14)],
                  fx=lambda u: path(u) * dx, fy=lambda u: path(u) * dy)

    # ========== kapanış: ortada 360° İLETİŞİM
    tl.fade_in(by['360'].shape_id, T1 + 600, 500, text=True)
    tl.fade_in(by['TextBox 31'].shape_id, T1 + 750, 500, text=True)

    s._element.find(qn('p:transition')).addnext(etree.fromstring(tl.xml()))
    s.notes_slide.notes_text_frame.text = (
        f'Tıklama gerekmez. Halka ortada açılır ve 0’dan 360°’ye döner; {N} çalışma tarih sırasıyla {STEP / 1000:.2f} saniye arayla çevresinde açılır. '
        f'Yaklaşık {(T1 + 1250) / 1000:.0f}. saniyede slayt son hâlindedir.')
    prs.save(dst)
    print('kalem', N, 'tıklama', len(tl.cuts))


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
