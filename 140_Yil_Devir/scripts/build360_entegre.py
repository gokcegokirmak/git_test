"""Ana destenin 4. slaytına (360° İletişim) 360° turu gömer.
Akış: halka solda, 4 grup listesi sağda açılır -> 1. tıklama: listeler çekilir, halka ortaya kayar (0°) ->
her tıklama bir kalem, kronolojik: halka (360° = 2026) o tarihe kadar dolar, ad ve tarih ortada, fotoğraf çevrede -> son tıklama 'Yıl boyunca', 360°.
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
from common import (textbox, rect, pic, I, RGBColor, SERIF, SANS, SANS_R, SW, SH, MSO_SHAPE)
from build_inovasyon import TL as ClickTL
AS = os.path.join(HERE, '..', 'assets')
CARDS, DECK = os.path.join(AS, '360_kartlar'), os.path.join(AS, 'deck')

CX, CY, R = 3.75, 4.45, 1.95            # halkanın slayttaki son yeri
TX = SW / 2                             # turdaki merkez (aynı yükseklik)
OFF = TX - CX
PARK = 8.0
GLIDE, GLIDE_D = 250, 1300               # 1. tıklamadan sonra halkanın ortaya kayması
turn = lambda deg: 500 + 8 * deg         # halkanın dönme süresi (ms): uzun yol daha uzun sürer
PAPER = RGBColor(0xF4, 0xF3, 0xF0)
# Halka bir takvim yılıdır: 360° = 2026. Kalemler kronolojik; derece = tarihin yıldaki yeri.
# (ad, tarih, derece, yanan ay (1-12), foto, (x, y, w, h), yatay kırpma odağı)
# (temsili) = kalemin kendi fotoğrafı yok; desteden kampanya görseli kondu, gerçeği gelince değişecek
ITEMS = [
    ('S-Serisi\nDünya Prömiyeri', '29 Ocak 2026', 28, 1, 'sclass.jpg', (7.95, .5, 2.35, 1.1), .5),
    ('Şirket\nEtkinliği', '7 Mayıs 2026', 125, 5, 'sirket.jpg', (10.4, .5, 2.25, 1.1), .5),
    ('140. Yıl\nDoğu Ekspresi', '11–15 Mayıs 2026', 133, 5, 'dogu.jpg', (8.95, 1.7, 1.8, 1.1), .5),
    ('C 200 4MATIC\n140th Year Edition', 'Haziran 2026', 150, 6, 'c200.jpg', (10.85, 1.7, 1.8, 1.1), .55),
    ('Özel\nİndirimler', 'Haziran – Aralık 2026', 164, 6, 'indirim.jpg', (9.05, 2.9, 1.3, 1.6), .5),            # temsili
    ('140 Years.\n140 Places.', 'İstanbul, 3–7 Eylül 2026', 245, 9, 'places.jpg', (10.45, 2.9, 2.2, 1.6), .5),
    ('İç İletişim', 'Eylül – Ekim 2026', 250, 9, 'iciletisim.jpg', (9.05, 4.6, 1.5, 1.1), .5),
    ('Klasik Araç\nSergileme', 'Eylül 2026', 257, 9, 'klasik.jpg', (10.65, 4.6, 2.0, 1.1), .5),
    ('OneWeb / CRM', 'Eylül 2026', 265, 9, 'oneweb.jpg', (8.85, 5.8, 1.3, 1.15), .95),                         # temsili
    ('The 140\nFestival', '17–18 Ekim 2026', 286, 10, 'festival.jpg', (.7, 1.95, 3.65, 1.65), .5),
    # ayı henüz bilinmiyor: halka ilerlemez, yalnız "2026" yazar
    ('MB Müzesi\nStuttgart', '2026', 286, None, 'muze.jpg', (.7, 3.7, 1.75, 1.05), .5),
    ('Kırmızı Çocuklar\nDerneği Bağışı', '2026', 286, None, 'kirmizi.jpg', (10.25, 5.8, 2.4, 1.15), .5),
]
# son tıklama: yıl boyunca sürenler birlikte gelir, halka 360°'ye tamamlanır
YIL = [('Dijital Kampanya & İş Birlikleri', 'kampanya.jpg', (2.55, 3.7, 1.8, 1.05), .5),
       ('SEO & SEM', 'seo.jpg', (2.3, 6.15, 2.05, .8), .5),                          # temsili
       ('Sektörel Medya', 'sektorel.jpg', (2.3, 4.85, 2.05, 1.2), .5),               # gazete küpürü (364 px: daha büyük kullanma)
       ('Açıkhava', 'acikhava.jpg', (.7, 4.85, 1.5, 2.1), .5)]
AYLAR = 'OCA ŞUB MAR NİS MAY HAZ TEM AĞU EYL EKİ KAS ARA'.split()
YENI_AD = {'140 Year Festival': 'The 140 Festival'}
CIKAN = ('Müşteri & Acente Etkinlikleri', 'Sanat İş Birliği')     # kullanıcı isteğiyle turdan ve son listeden çıktı
SEQ = [('Connector 34', 'TextBox 35'), ('Connector 40', 'TextBox 41'), ('Connector 46', 'TextBox 47'),
       ('Connector 52', 'TextBox 53')]          # (çizgi, numara)
N = len(ITEMS) + len(YIL)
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

    n = 0
    for sh in s.shapes:
        if sh.name.startswith('Grup listesi'):
            for q in list(sh.text_frame.paragraphs):
                if q.text.strip() in CIKAN:
                    q._p.getparent().remove(q._p); n += 1
    assert n == len(CIKAN), n
    for sh in s.shapes:
        if sh.name.startswith('Grup listesi'):
            for t in sh._element.iter(qn('a:t')):
                t.text = YENI_AD.get(t.text, t.text)

    # grup başlıkları: çizgi başlığın ALTINDA, listenin üstünde; 2. grubun adı değişti (kullanıcı isteği)
    ln = [t for t in by['Grup 02']._element.iter(qn('a:t'))]
    assert ''.join(t.text for t in ln) == 'Marka Deneyimi& İş Birlikleri', [t.text for t in ln]
    ln[0].text, ln[1].text = 'Marka Deneyimi &', 'Kurumsal Sosyal Sorumluluk'
    by['Grup 02'].width = I(3.3)                  # uzun satır yedek yazı tipinde de bölünmesin
    by['Grup 02'].text_frame.word_wrap = False
    for g, (rule, num) in enumerate(SEQ):
        head = by[f'Grup 0{g + 1}']
        by[num].top -= I(.17); head.top -= I(.17)
        by[rule].top = by[f'Grup listesi 0{g + 1}'].top - I(.09)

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
    vr = R - 0.42
    mv = s.shapes.add_movie(os.path.join(DECK, 'bosphorus_daire.mp4'), I(CX - vr), I(CY - vr), I(2 * vr), I(2 * vr),
                            poster_frame_image=os.path.join(DECK, 'bosphorus_daire_poster.jpg'), mime_type='video/mp4')
    s._element.remove(s._element.find(qn('p:timing')))
    mv.name = 'Video (Boğaz)'
    mv._element.spPr.find(qn('a:prstGeom')).set('prst', 'ellipse')
    vv = rect(s, CX - vr, CY - vr, 2 * vr, 2 * vr, RGBColor(0x0B, 0x0D, 0x10), alpha=56, shape=MSO_SHAPE.OVAL,
              name='Video perdesi')
    dark = rect(s, TX - vr, CY - vr + PARK, 2 * vr, 2 * vr, RGBColor(0x0B, 0x0D, 0x10), alpha=62, shape=MSO_SHAPE.OVAL, name='Tur iç karartma')
    for q in (mv, vv, dark):
        before(by['İç halka'], q)

    # ========== açılış: halka solda, dört grup listesi sağda
    tl.fade_in(by['TextBox 24'].shape_id, 200, 800, text=True)
    tl.fade_up(by['Başlık'].shape_id, 350, 1000, 0.03, text=True)
    rings = [mv, vv, by['Halka zemin'], by['Halka taban'], by['Halka noktalı'], by['İç halka']]
    for q, t in zip(rings, (200, 200, 300, 500, 700, 800)):
        tl.fade_in(q.shape_id, t, 900)
    tl.spin(by['Halka noktalı'].shape_id, 700, 60000)
    tl.play_video(mv.shape_id, 7567, delay=200)
    tl.fade_in(by['360'].shape_id, 700, 700, text=True)
    tl.fade_in(by['TextBox 31'].shape_id, 900, 700, text=True)
    for g in range(4):                                       # dört yay tek çizgi gibi dolanır
        tl.effect(by[f'Grup yayı 0{g + 1}'].shape_id, 700, 2000, filt='wheel(1)', fdur=2000)
        tl.fade_in(by[f'Grup no 0{g + 1}'].shape_id, 800 + 500 * g, 500, text=True)
    for g, (rule, num) in enumerate(SEQ):
        d = 1100 + g * 350
        tl.wipe_in(by[rule].shape_id, d + 250, 700, 'left')
        tl.fade_in(by[num].shape_id, d, 600, text=True)
        tl.fade_up(by[f'Grup 0{g + 1}'].shape_id, d + 50, 800, .02, text=True)
        tl.fade_up(by[f'Grup listesi 0{g + 1}'].shape_id, d + 400, 900, .02, text=True)

    # ========== 1. tıklama: listeler çekilir, halka ortaya kayar
    tl.click()
    for g, (rule, num) in enumerate(SEQ):
        tl.fade_out(by[rule].shape_id, 60 * g, 350)
        for q in (num, f'Grup 0{g + 1}', f'Grup listesi 0{g + 1}'):
            tl.fade_out(by[q].shape_id, 60 * g, 350, text=True)
        tl.fade_out(by[f'Grup yayı 0{g + 1}'].shape_id, 0, 350)
        tl.fade_out(by[f'Grup no 0{g + 1}'].shape_id, 0, 350, text=True)
    for q in ('360', 'TextBox 31'):
        tl.fade_out(by[q].shape_id, 0, 350, text=True)
    for q in rings:
        tl.move(q.shape_id, GLIDE, GLIDE_D, OFF / SW, 0, accel=40000, decel=60000)
    tl.effect(veil.shape_id, 200, 1000, fy=UP, filt='fade', fdur=1000)
    end0 = GLIDE + GLIDE_D
    tl.effect(dark.shape_id, end0 - 150, 500, fy=UP, filt='fade', fdur=500)
    z = textbox(s, TX - 1.4, CY - 0.47 + PARK, 2.8, 0.95, [[('0°', {})]], 60, font=SERIF, align='c', anchor='m', name='Tur açılış 0')
    tl.effect(z.shape_id, end0, 600, text=True, fy=UP, filt='fade', fdur=600)

    # ay adları halkanın iç bandında, saat kadranı gibi
    aylar = []
    for q, ad in enumerate(AYLAR):
        g = math.radians(30 * q + 15)
        for ton in ('soluk', 'parlak'):
            tb = textbox(s, TX + 1.74 * math.sin(g) - .3, CY - 1.74 * math.cos(g) - .11 + PARK, .6, .22, [[(ad, {})]], 9, font=SANS_R, align='c', anchor='m',
                         name=f'Ay {ad} {ton}', color=RGBColor(0xF4, 0xF3, 0xF0) if ton == 'parlak' else RGBColor(0x8C, 0x90, 0x95))
            tb.text_frame.word_wrap = False
            aylar.append(tb)
        tl.effect(aylar[-2].shape_id, end0 + 40 * q, 500, text=True, fy=UP, filt='fade', fdur=500)
    yanan = set()

    def yak(q, t):
        if q not in yanan:
            yanan.add(q)
            tl.effect(aylar[2 * q + 1].shape_id, t, 400, text=True, fy=UP, filt='fade', fdur=400)

    # ========== her tıklama bir kalem
    arcs = by['Grup yayı 01']._element

    def arc(a, b):
        """Taban halkasının üstünde a-b derece arası beyaz yay parçası (slaydın altında bekler)."""
        nid = max(int(q.get('id')) for q in s._element.iter() if str(q.tag).endswith('}cNvPr')) + 1
        el = copy.deepcopy(arcs); c = el.nvSpPr.cNvPr; c.set('id', str(nid)); c.set('name', f'Tur yayı {a:.1f}-{b:.1f}')
        off = el.spPr.find(qn('a:xfrm')).find(qn('a:off'))
        off.set('x', str(int(off.get('x')) + I(OFF))); off.set('y', str(int(off.get('y')) + I(PARK)))
        for gd, v in zip(el.spPr.iter(qn('a:gd')), (a, b)):
            gd.set('fmla', f'val {round(((v - 90) % 360) * 60000)}')
        before(dot, type('E', (), {'_element': el}))
        return nid

    dot = rect(s, TX - .06, CY - .06 + PARK, .12, .12, RGBColor(255, 255, 255), shape=MSO_SHAPE.OVAL, name='Tur ışığı')
    ef = dot._element.spPr.find(qn('a:effectLst'))
    gl = etree.SubElement(ef, qn('a:glow')); gl.set('rad', str(int(Pt(11))))
    c = etree.SubElement(gl, qn('a:srgbClr')); c.set('val', '9FD8E0'); etree.SubElement(c, qn('a:alpha')).set('val', '60000')

    def kart(k, name, photo, box, focus, t0=100):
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
        path = lambda u: -.55 * (1 - clamp((u - t0) / 1000)) ** 3 + .05 * clamp((u - t0) / 9000)
        tl.effect(card.shape_id, t0, 9000, filt='fade', fdur=600, keys=[t0 + 1000 * i / 14 for i in range(1, 15)],
                  fx=lambda u: path(u) * dx, fy=lambda u: path(u) * dy - PARK)

    def yazi(paras, y, h, size, font, t0, name, color=RGBColor(255, 255, 255), line=.95):
        tb = textbox(s, TX - 1.5, y + PARK, 3.0, h, paras, size, font=font, align='c', anchor='m', line=line, name=name, color=color)
        tb.text_frame.word_wrap = False
        tl.effect(tb.shape_id, t0, 450, text=True, filt='fade', fdur=350, keys=[t0 + 45 * i for i in range(1, 10)],
                  fy=lambda u: -PARK + .1 * (1 - clamp((u - t0) / 450)) ** 3)
        return tb

    prev, sayac, a = [z], None, 0
    for k, (name, tarih, b, ay, photo, box, focus) in enumerate(ITEMS + [(None, None, 360, None, None, None, None)], 1):
        tl.click()
        for q in prev:
            tl.fade_out(q.shape_id, 0, 180, text=True)
        # halka bu tarihe kadar dolar: yay parçaları, uçtaki ışık ve sayaç birlikte
        T = turn(b - a)
        if b > a:
            P = max(3, math.ceil((b - a) / 7))
            for q in range(P):
                u, v = a + (b - a) * q / P, a + (b - a) * (q + 1) / P
                tl.effect(arc(u, min(v + .4, 359.99)), round(T * q / P), 60, fy=UP, filt='fade', fdur=60)
            pos = lambda t, a=a, b=b: math.radians(a + (b - a) * clamp(t / T))
            kn = max(12, math.ceil((b - a) / 5))
            tl.effect(dot.shape_id, 0, round(T), filt='fade' if k == 1 else None, fdur=200, keys=[T * q / kn for q in range(1, kn)],
                      fx=lambda t: R * math.sin(pos(t)), fy=lambda t: -PARK - R * math.cos(pos(t)))
            if sayac is not None:
                tl.disappear(sayac.shape_id, 0, text=True)
            F = min(14, max(4, (b - a) // 3))
            for q in range(F + 1):
                if q == 0 and k == 1:
                    continue
                sayac = textbox(s, TX - .8, CY - 1.17 + PARK, 1.6, .36, [[(f'{round(a + (b - a) * q / F)}°', {})]], 18, font=SERIF, align='c', anchor='m',
                                name=f'Tur sayaç {k:02d}.{q}', color=RGBColor(0xD0, 0xD1, 0xD3))
                tl.effect(sayac.shape_id, round(T * q / F), 40, text=True, fy=UP)
                if q < F:
                    tl.disappear(sayac.shape_id, round(T * (q + 1) / F), text=True)
        if name:
            if ay:
                yak(ay - 1, round(T * .7))
            nm = yazi([[(ln, {})] for ln in name.split('\n')], CY - .76, 1.15, 30, SERIF, 150, f'Tur {k:02d} ad')
            dt = yazi([[(tarih, {})]], CY + .44, .34, 15, SANS, 300, f'Tur {k:02d} tarih', RGBColor(0xE6, 0xE7, 0xE8))
            prev = [nm, dt]
            kart(k, name, photo, box, focus)
        else:
            for q in range(12):
                yak(q, round(T * clamp((30 * q + 15 - a) / (b - a))) + 100)
            yazi([[('Yıl boyunca', {'i': True})]], CY - .72, .6, 32, SERIF, 150, 'Tur yıl boyunca')
            yazi([[(q[0], {})] for q in YIL], CY - .02, 1.0, 12, SANS, 350, 'Tur yıl boyunca liste', RGBColor(0xE6, 0xE7, 0xE8), 1.15)
            for q, (ad, ph, bx, fo) in enumerate(YIL):
                kart(k + q, ad, ph, bx, fo, 100 + 220 * q)
        a = b

    s._element.find(qn('p:transition')).addnext(etree.fromstring(tl.xml()))
    s.notes_slide.notes_text_frame.text = (
        f'Açılışta halka solda, dört grup listesi sağdadır. İlk tıklamada halka ortaya kayar; halka 2026 takvimidir (360° = bir yıl). '
        f'Sonraki {len(ITEMS)} tıklamada çalışmalar tarih sırasıyla açılır, son tıklamada yıl boyunca süren {len(YIL)} çalışma birlikte gelir ve halka '
        f'360°’ye tamamlanır. Toplam {len(tl.cuts)} tıklama.')
    prs.save(dst)
    print('kalem', N, 'tıklama', len(tl.cuts))


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
