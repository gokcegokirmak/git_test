"""2. slayttan sonra 'inovasyon yolculuğu' slaytını ekler. Kullanım: python build_inovasyon.py kaynak.pptx cikti.pptx
Yıl, kilometre sayacı gibi döner; her inovasyon kendi yönünden sahneye girer; alttaki ışık çizgisi bir sonraki
slaytın zaman çizgisiyle aynı yerdedir. Sahneler düzenleme görünümünde slaytın 8 inç altında bekler."""
import sys, os
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Pt
from common import textbox, rect, pic, hline, gradient_rect, finish, I, RGBColor, SERIF, SANS, SW, SH, MSO_SHAPE
from anim import Timeline
IMG = os.path.join(HERE, '..', 'assets', 'inovasyon')
WHITE, SOFT = RGBColor(255, 255, 255), RGBColor(0xD6, 0xDE, 0xE7)
PARK = 8.0
FIRST, DUR, T0 = 3600, 3000, 900        # ilk sahne, diğer sahneler (ms), başlangıç
LINE_Y = 6.5
# yıl, görsel kutusu (x, y, w), giriş: R sağdan / L soldan / Z yakınlaşma, başlık, açıklama
SCENES = [
    ('1886', (1.5, -.1, 12.0), 'R', 'Kimse istemedi.\nBenz yine de yaptı.',
     'Carl Benz, DRP 37435 numaralı patenti aldı: otomobilin doğum belgesi. Üç teker, 0,75 beygir, saatte 16\u00a0km.'),
    ('1888', (2.9, .6, 10.6), 'Z', 'Dünya kanıt istedi.\nBertha yola çıktı.',
     'Bertha Benz, Mannheim’dan Pforzheim’a 104\u00a0km sürdü: tarihin ilk yol testi.'),
    ('1901', (1.9, -.05, 11.5), 'R', 'Atların devri kapandı.\nYerine bu geldi.',
     'Wilhelm Maybach, Mercedes 35 PS’i tasarladı: alçak ağırlık merkezi, petek radyatör, modern şasi.'),
    ('1926', (4.35, .55, 9.2), 'Z', 'İki rakip. Tek vizyon.\nTek yıldız.',
     'Benz & Cie. ile Daimler-Motoren-Gesellschaft birleşti: Mercedes-Benz doğdu.'),
    ('1934', (1.4, -.2, 12.0), 'L', 'Dünya izlerken\nMercedes kazanıyordu.',
     '750 kg sınırı için boyası kazınan gövde, çıplak alüminyumla parladı: Gümüş Oklar çağı başladı.'),
    ('1936', (4.5, .9, 8.9), 'R', 'Herkes hızı kovaladı.\nMercedes menzili sordu.',
     '260 D: dünyanın ilk seri üretim dizel binek otomobili. Daha uzun menzil, daha az yakıt.'),
    ('1950', (4.55, .85, 8.8), 'R', 'Merkezde\nher zaman insan var.',
     'Güvenli yolcu kabini ve kontrollü ezilme bölgeleri: modern otomobil güvenliğinin başlangıcı.'),
    ('1978', (4.8, .9, 8.4), 'R', 'Kontrol yoksa\ngüç hiçbir şey.',
     'ABS, S-Serisi ile sahneye çıktı: acil frende bile direksiyon hâkimiyeti sürücüde.'),
    ('1990', (2.3, -.4, 12.4), 'L', 'Ya otomobil, sürücüyü\ndüzeltebilseydi?',
     'Bosch ile geliştirilen ESP, kontrol kaybını sürücüden önce algılayıp milisaniyeler içinde düzeltiyor.'),
    ('2006', (3.95, .55, 9.5), 'Z', '140 yılın cevapları\ntek çatı altında.',
     'Mercedes-Benz Müzesi Stuttgart’ta açıldı: 9\u00a0kat, 160\u00a0araç, çift sarmal mimari.'),
    ('2013', (4.1, .55, 9.5), 'L', 'Bertha’nın yolu.\nBu kez eller serbest.',
     'S 500 Intelligent Drive, 1888 rotasını otonom sürdü: Mannheim’dan Pforzheim’a 100\u00a0km.'),
    ('2021', (.75, -.75, 12.6), 'R', 'Elektrik çağı\ngelmiyordu. Geldi.',
     'EQS: 0,20 Cd ile dünyanın en aerodinamik seri üretim otomobili. 770\u00a0km’ye varan menzil.'),
    ('2023', (4.2, .55, 9.5), 'L', 'Otomobil sürüyor.\nMercedes imzalıyor.',
     'Seviye 3 DRIVE PILOT, Almanya ve Nevada’da onaylandı: dünyada bir ilk.'),
]
clamp = lambda v: max(0., min(1., v))
out3 = lambda u: 1 - (1 - clamp(u)) ** 3
in2 = lambda u: clamp(u) ** 2
io = lambda u: (lambda u: u * u * (3 - 2 * u))(clamp(u))
xyear = lambda y: 1.39 + (y - 1886) * (11.53 - 1.39) / 140      # sonraki slaytın 1886 ve 2026 noktaları


class TL(Timeline):
    def fx(self, spid, start, dur, text=False, x=None, y=None, w=None, h=None, keys=(), fade=0, filt='fade'):
        """Görünür yap + geçiş + mutlak zamana bağlı eğriler. x,y inç kayma; w,h ölçek katsayısı."""
        start, dur = round(start), round(dur)
        b = self._set(spid, 'visible')
        if fade:
            b += (f'<p:animEffect transition="in" filter="{filt}"><p:cBhvr><p:cTn id="{{ID}}" dur="{fade}"/><p:tgtEl>'
                  f'<p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>')
        for ax, f in (('x', x), ('y', y), ('w', w), ('h', h)):
            if f is None:
                continue
            ks = sorted({start, start + dur, *(round(k) for k in keys if start < k < start + dur)})
            val = ((lambda k: f'#ppt_{ax}{f(k) / (SW if ax == "x" else SH):+.5f}') if ax in 'xy'
                   else (lambda k: f'#ppt_{ax}*{f(k):.4f}'))
            tav, seen = '', set()
            for k in ks:
                tm = round((k - start) / dur * 100000)
                if tm not in seen:
                    seen.add(tm); tav += f'<p:tav tm="{tm}"><p:val><p:strVal val="{val(k)}"/></p:val></p:tav>'
            b += (f'<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="{{ID}}" dur="{dur}" '
                  f'fill="hold"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_{ax}'
                  f'</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst>{tav}</p:tavLst></p:anim>')
        self._wrap(0, 'entr', 0, start, b, spid, text)


def main(src, dst):
    prs = Presentation(src)
    s = prs.slides.add_slide(prs.slides[1].slide_layout)
    lst = prs.slides._sldIdLst
    el = lst[-1]; lst.remove(el); lst.insert(2, el)
    tl = TL()
    n = len(SCENES)
    ts = [T0 + (0 if i == 0 else FIRST + (i - 1) * DUR) for i in range(n + 1)]
    TF = ts[n]                                            # final sahnesi
    END = TF + 6000

    # --- zemin, açılan gün ışığı, sis
    pic(s, f'{IMG}/zemin.jpg', 0, 0, SW, SH, name='Zemin')
    li = pic(s, f'{IMG}/isik.png', 0, 0, SW, SH, name='Gün ışığı')
    tl.fade_in(li.shape_id, T0, TF - T0)
    fog = pic(s, f'{IMG}/sis.png', -3.5, -1.0, 17.5, 9.8, name='Sis')
    tl.fade_in(fog.shape_id, 0, 1500)
    tl.move(fog.shape_id, 0, 16000, .22, 0, loop=True, autorev=True, accel=30000, decel=30000)

    # --- sahne görselleri
    for i, (yr, (x, y, w), mode, head, desc) in enumerate(SCENES + [('final', (2.0, .2, 11.2), 'Z', '', '')]):
        t, last = ts[i], i == n
        pk = 0 if last else PARK                          # final sahnesi yerinde durur (küçük resim/PDF boş kalmasın)
        e = END if last else ts[i + 1] + 250              # görsel bir sonraki sahneyle iç içe geçer
        im = pic(s, f'{IMG}/{yr}.png', x, y + pk, w, name=f'{yr} görsel')
        im._element.nvPicPr.cNvPr.set('descr', (yr + ': ' + head.replace('\n', ' ')) if head else 'Örtülü otomobil')
        sg = {'R': 1, 'L': -1, 'Z': 0}[mode]
        ex = 0 if last else 700
        keys = [t + 900 * k / 10 for k in range(11)] + [e - ex + ex * k / 7 for k in range(8)]
        px = lambda k, t=t, e=e, sg=sg, ex=ex: sg * (2.6 * (1 - out3((k - t) / 900)) - .30 * clamp((k - t) / (e - t))
                                                    - (2.8 * in2((k - e + ex) / ex) if ex else 0))
        if mode == 'Z':
            sc = lambda k, t=t, e=e, ex=ex: (.86 + .14 * out3((k - t) / 900) + .05 * clamp((k - t) / (e - t))
                                            + (.22 * in2((k - e + ex) / ex) if ex else 0))
        else:
            sc = lambda k, t=t, e=e: 1 + .03 * clamp((k - t) / (e - t))
        tl.fx(im.shape_id, t, e - t, x=px, y=lambda k, pk=pk: -pk, w=sc, h=sc, keys=keys, fade=900 if last else 650)
        if not last:
            tl.fade_out(im.shape_id, e - 480, 480)

    # --- sahne geçişinde yoldan geçen ışık huzmesi
    for i in range(1, n + 1):
        d = 1 if (SCENES + [(0, 0, 'R')])[i][2] != 'L' else -1
        st = gradient_rect(s, SW / 2 - 3.5, 4.95 + PARK, 7.0, .035,
                           [(0, 'BFE9F5', 0), (50, 'FFFFFF', 95), (100, 'BFE9F5', 0)], angle=0, name=f'Huzme {i:02d}')
        a = ts[i] - 260
        tl.fx(st.shape_id, a, 620, x=lambda k, a=a, d=d: d * (10.6 - 21.2 * io((k - a) / 620)), y=lambda k: -PARK,
              keys=[a + 62 * k for k in range(1, 10)])
        tl.disappear(st.shape_id, a + 620)

    # --- yıl: kilometre sayacı (değişmeyen hane yerinde kalır)
    years = [(yr, ts[i]) for i, (yr, *_) in enumerate(SCENES)]
    years += [('2024', TF - 100), ('2025', TF + 450)]
    YX, YY, PITCH, YH = .62, .55, .98, 2.1
    for p in range(4):
        runs = []
        for yr, t in years:
            if not runs or runs[-1][0] != yr[p]:
                runs.append([yr[p], t])
        for j, (dg, t) in enumerate(runs):
            a = t + (3 - p) * 70 - (150 if j else 0)
            b = runs[j + 1][1] + (3 - p) * 70 - 150 if j + 1 < len(runs) else (TF + 1500 if p == 3 else None)
            pk = PARK if b else 0
            tb = textbox(s, YX + p * PITCH, YY + pk, PITCH, YH, [[(dg, {})]], 150, font=SERIF, color=WHITE, align='c',
                         anchor='m', name=f'Sayaç hane{p + 1} {j + 1:02d} ({dg})')
            tb.text_frame.word_wrap = False
            fast = p == 3 and t >= TF - 100
            r = 260 if fast else 420
            stop = (b + r) if b else a + r
            pos = lambda k, a=a, b=b, r=r, pk=pk: -pk + 1.7 * (1 - io((k - a) / r)) - (1.7 * io((k - b) / r) if b else 0)
            ks = [a + r * k / 8 for k in range(9)] + ([b + r * k / 8 for k in range(9)] if b else [])
            tl.fx(tb.shape_id, a, stop - a, text=True, y=pos, keys=ks, fade=int(r * .8))
            if b:
                tl.fade_out(tb.shape_id, b, int(r * .8), text=True)
    # boş kalan son hane: 2026'yı bekleyen ışık
    q = TF + 1750
    seam = gradient_rect(s, YX + 3.5 * PITCH - .025, YY + .3, .05, 1.5,
                         [(0, 'BFE9F5', 0), (50, 'FFFFFF', 100), (100, 'BFE9F5', 0)], angle=90, name='2026 bekleyen ışık')
    tl.fx(seam.shape_id, q, 700, h=lambda k: .05 + .95 * out3((k - q) / 700), keys=[q + 70 * k for k in range(1, 10)], fade=300)

    # --- metinler
    for i, (yr, _, _, head, desc) in enumerate(SCENES + [('final', 0, 0, '140 yıllık sorular.\nCevaplar yeni başlıyor.', None)]):
        t = ts[i] + (1900 if i == n else 0)
        for txt, yy, hh, sz, fnt, dly, col, nm in ((head, 3.2, 1.2, 34, SERIF, 280, WHITE, 'başlık'),
                                                   (desc, 4.55, 1.4, 16, SANS, 480, SOFT, 'açıklama')):
            if not txt:
                continue
            pk = 0 if i == n else PARK
            tb = textbox(s, .78, yy + pk, 4.6 if sz > 20 else 4.1, hh, [[(ln, {})] for ln in txt.split('\n')], sz, font=fnt, color=col,
                         line=.98 if sz > 20 else 1.12, name=f'{yr} {nm}')
            a = t + dly
            b = None if i == n else ts[i + 1] - 230
            tl.fx(tb.shape_id, a, (b + 200 if b else a + 700) - a, text=True, keys=[a + 70 * k for k in range(1, 11)],
                  y=lambda k, a=a, pk=pk: -pk + .22 * (1 - out3((k - a) / 700)), fade=500)
            if b:
                tl.fade_out(tb.shape_id, b, 200, text=True)

    # --- ışık çizgisi: konumu bir sonraki slaytın zaman çizgisiyle aynı
    base = hline(s, .78, LINE_Y, 11.78, WHITE, .75, alpha=22, name='Yol çizgisi')
    tl.wipe_in(base.shape_id, 200, 1000, 'left')
    stops = [xyear(int(yr)) for yr, *_ in SCENES] + [xyear(2026)]
    prev = .78
    for i, xs in enumerate(stops):
        t = ts[i] - (0 if i == 0 else 150)
        sgm = hline(s, prev, LINE_Y, xs - prev, WHITE, 1.5, alpha=85, name=f'Yol ışığı {i + 1:02d}')
        d = 700 if i < n else 1700
        tl.wipe_in(sgm.shape_id, t, d, 'left')
        if i < n:
            tick = rect(s, xs - .03, LINE_Y - .03, .06, .06, WHITE, shape=MSO_SHAPE.OVAL, name=f'Durak {SCENES[i][0]}')
            tl.fade_in(tick.shape_id, t + d - 150, 300)
        prev = xs
    dot = rect(s, xyear(2026) - .06, LINE_Y - .06, .12, .12, WHITE, shape=MSO_SHAPE.OVAL, name='Yol ışığı ucu')
    ef = dot._element.spPr.find(qn('a:effectLst'))
    g = etree.SubElement(ef, qn('a:glow')); g.set('rad', str(int(Pt(12))))
    c = etree.SubElement(g, qn('a:srgbClr')); c.set('val', '9FD8E0'); etree.SubElement(c, qn('a:alpha')).set('val', '65000')
    keys = []
    for i in range(n + 1):
        t, d = ts[i] - (0 if i == 0 else 150), (700 if i < n else 1700)
        keys += [t + d * k / 5 for k in range(6)]

    def dotx(k):
        pos = .78
        for i, xs in enumerate(stops):
            t, d = ts[i] - (0 if i == 0 else 150), (700 if i < n else 1700)
            if k >= t:
                pos = pos + (xs - pos) * clamp((k - t) / d)
        return pos - stops[-1]
    tl.fx(dot.shape_id, T0 - 200, TF + 1550 - T0 + 200, x=dotx, keys=keys, fade=300)
    halo = rect(s, xyear(2026) - .15, LINE_Y - .15, .30, .30, WHITE, shape=MSO_SHAPE.OVAL, name='2026 halkası')
    halo.fill.background(); halo.line.color.rgb = RGBColor(0x9F, 0xD8, 0xE0); halo.line.width = Pt(1)
    tl.fade_in(halo.shape_id, TF + 1700, 500)
    tl.scale(halo.shape_id, TF + 2200, 1100, 150, loop=True, autorev=True)

    finish(s, tl, 'fade', notes=(
        f'Slayt kendiliğinden akar, tıklama gerekmez (yaklaşık {(TF + 3600) / 1000:.0f} sn). 1886’dan 2023’e 13 inovasyon; yıl kilometre '
        'sayacı gibi döner. Sonda sayaç 2025’te durur, son hane ışığa dönüşür ve 2026’yı bir sonraki slayta bırakır.'))
    prs.save(dst)
    print('final', TF, 'oturma', TF + 3600, 'şekil', len(s.shapes))


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
