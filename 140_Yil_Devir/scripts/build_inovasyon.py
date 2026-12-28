"""2. slayttan sonra 'İnovasyon Yolculuğu' slaytını ekler. Kullanım: python build_inovasyon.py kaynak.pptx cikti.pptx
Tek sayfa: ortada zaman çizgisi, yıllar sırayla üstüne ve altına yerleşir ve ekranda kalır. 1886 slaytla gelir, HER TIKLAMA bir yıl ekler.
Son yıl 2026 (S-Serisi, kırmızı ışık şeridi). Eski '2026 / Şimdi sıra bizde' slaytı yok: 2026'dan sonraki tıklama 360° slaytını açar."""
import sys, os
from io import BytesIO
import numpy as np
from PIL import Image
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn
from common import textbox, label, rect, pic, hline, finish, RGBColor, SERIF, SANS, SW, SH, MSO_SHAPE, PAPER
from anim import Timeline
IMG = os.path.join(HERE, '..', 'assets', 'inovasyon')
BODY, MUTED = RGBColor(0xD0, 0xD1, 0xD3), RGBColor(0xB9, 0xBB, 0xBE)      # destedeki metin grileri
PARK, LINE_Y = 8.0, 6.5
# yıl, kırpma (x0, x1, y0: kaynağın oranı), giriş: R sağdan / L soldan / Z yakınlaşma, metin (\n sonrası italik), açıklama (konuşmacı notunda)
SCENES = [
    ('1886', (0.46, 1.0, 0.27), 'R', 'Carl Benz, dünyanın ilk otomobilinin\npatentini aldı.',
     'Carl Benz, motorlu üç tekerlekli aracı için patent başvurusu yaptı. Bu belge, otomobilin doğum belgesi kabul ediliyor.'),
    ('1888', (0.46, 0.98, 0.26), 'Z', 'Bertha Benz, Mannheim’dan Pforzheim’a 104\u00a0km giderek otomobille\ntarihin ilk uzun yolculuğunu yaptı.',
     'Carl Benz’in eşi Bertha Benz, iki oğluyla Mannheim’dan Pforzheim’a 104\u00a0km yol yaptı. Otomobilin günlük hayatta kullanılabileceğini herkese o gösterdi.'),
    ('1926', (0.17, 0.93, 0.06), 'Z', '100 yıl önce Daimler ve Benz şirketleri birleşti ve\nMercedes-Benz markası doğdu.',
     'Otomobilin iki öncüsü Benz & Cie. ile Daimler-Motoren-Gesellschaft güçlerini birleştirdi. İki rakip tek yıldızda buluştu.'),
    ('1936', (0.13, 0.87, 0.1), 'R', 'Dünyanın seri üretilen ilk dizel otomobili\nMercedes-Benz 260\u00a0D tanıtıldı.',
     '260 D, dünyanın seri üretilen ilk dizel binek otomobili oldu. Artık daha az yakıtla daha uzun yol gitmek mümkündü.'),
    ('1978', (0.05, 0.98, 0.02), 'R', 'S-Serisi’nde tanıtılan dünyanın ilk dijital ABS’i, ani frende bile\ndireksiyon hâkimiyetini sürücüye bıraktı.',
     'S-Serisi ile tanıtılan ABS, fren sırasında tekerleklerin kilitlenmesini önledi. Sürücü, ani frende de otomobile yön verebildi.'),
    ('2006', (0.13, 0.89, 0.05), 'Z', 'Stuttgart’ta Mercedes-Benz Müzesi açıldı ve markanın tarihine yön veren\n160 araç tek çatı altında toplandı.',
     'Mercedes-Benz Müzesi Stuttgart’ta kapılarını açtı. 9\u00a0kata yayılan 160\u00a0araç, otomobilin ilk günden bugüne uzanan hikâyesini anlatıyor.'),
    ('2013', (0.22, 0.8, 0.23), 'L', 'S\u00a0500 Intelligent Drive, Bertha Benz’in 1888’de geçtiği yaklaşık 100\u00a0km’lik rotayı\notonom olarak tamamladı.',
     'S\u00a0500 Intelligent Drive, Bertha Benz’in 1888’de geçtiği Mannheim–Pforzheim rotasını 125\u00a0yıl sonra otonom sürüşle tamamladı.'),
    ('2021', (0.45, 1.0, 0.28), 'R', 'Mercedes-Benz, tamamen elektrikli lüks sedanı EQS’i tanıttı. EQS, tek şarjla\n770\u00a0km’ye varan menzil sunuyor.',
     'Tamamen elektrikli EQS, 770\u00a0km’ye varan menzil sundu. 0,20 sürtünme katsayısıyla, tanıtıldığında dünyanın en aerodinamik seri üretim otomobiliydi.'),
    ('2023', (0.05, 0.67, 0.23), 'L', 'Mercedes-Benz, DRIVE PILOT ile Seviye\u00a03 otonom sürüş için\nAlmanya’da ve Nevada’da onay alan ilk üretici oldu.',
     'DRIVE PILOT, uygun koşullarda sürüşü tamamen üstleniyor. Mercedes-Benz, Seviye 3 otonom sürüş için Almanya’da ve Nevada’da onay alan ilk üretici oldu.'),
    ('2026', None, 'R', '40’tan fazla modelle Mercedes-Benz tarihinin\nen kapsamlı lansman programı gerçekleştirildi.',
     'Yeni S-Serisi, 140. yılın ilk günü olan 29 Ocak 2026’da dünyaya tanıtıldı.'),
]
clamp = lambda v: max(0., min(1., v))
out3 = lambda u: 1 - (1 - clamp(u)) ** 3
io = lambda u: (lambda u: u * u * (3 - 2 * u))(clamp(u))
# büyük 2026: bir sonraki slayt birebir aynı yerde, aynı boyda başlar (build_2026.py bunları kullanır)
YH, YS = 2.1, 150
BIG, BIG_CY = 1.64, 1.98


def big_year(s, name):
    """2026 tek metin kutusu: rakam aralığı fontun kendi aralığı, destedeki başlıklarla aynı doku."""
    tb = textbox(s, 1, BIG_CY - YH * BIG / 2, SW - 2, YH * BIG, [[('2026', {})]], round(YS * BIG), font=SERIF, align='c', anchor='m', name=name)
    tb.text_frame.word_wrap = False
    return tb


xyear = lambda y: 1.39 + (y - 1886) * (11.53 - 1.39) / 140      # sonraki slaytın 1886 ve 2026 noktaları


class TL(Timeline):
    """Efektleri tıklama gruplarına ayırır; 0. grup slaytla birlikte başlar."""
    def __init__(self):
        super().__init__(); self.cuts = []

    def click(self):
        self.cuts.append(len(self.effects))

    def fx(self, spid, start, dur, text=False, x=None, y=None, w=None, fade=0):
        start, dur = round(start), round(dur)
        b = self._set(spid, 'visible')
        if fade:
            b += (f'<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{{ID}}" dur="{fade}"/><p:tgtEl>'
                  f'<p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>')
        b += self._curves(spid, dur, x, y, w)
        self._wrap(0, 'entr', 0, start, b, spid, text)

    @staticmethod
    def _curves(spid, dur, x, y, w):
        """x, y: inç kayma; w: ölçek. Hepsi 0-1 arası ilerlemenin fonksiyonu."""
        b = ''
        for ax, f in (('x', x), ('y', y), ('w', w), ('h', w)):
            if f is None:
                continue
            tav = ''.join(
                f'<p:tav tm="{k * 5000}"><p:val><p:strVal val="#ppt_{ax}'
                + (f'{f(k / 20) / (SW if ax == "x" else SH):+.5f}' if ax in 'xy' else f'*{f(k / 20):.4f}')
                + '"/></p:val></p:tav>' for k in range(21))
            b += (f'<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="{{ID}}" dur="{dur}" '
                  f'fill="hold"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_{ax}'
                  f'</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst>{tav}</p:tavLst></p:anim>')
        return b

    def leave(self, spid, start, dur, text=False, y=None, fade=None):
        """Solarak çık (isteğe bağlı dikey hareketle)."""
        b = (f'<p:animEffect transition="out" filter="fade"><p:cBhvr><p:cTn id="{{ID}}" dur="{fade or dur}"/><p:tgtEl>'
             f'<p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>' + self._curves(spid, dur, None, y, None)
             + self._set(spid, 'hidden').replace('<p:cond delay="0"/>', f'<p:cond delay="{dur - 1}"/>'))
        self._wrap(0, 'exit', 0, round(start), b, spid, text)

    def xml(self):
        x = super().xml()
        if not self.cuts:
            return x
        # tek grubu tıklama gruplarına böl
        P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
        r = etree.fromstring(x)
        ids = {c.get('id'): c for c in r.iter(P + 'cTn')}
        inner, seq = ids['4'].find(P + 'childTnLst'), ids['2'].find(P + 'childTnLst')
        pars = list(inner)
        for a, b in zip(self.cuts, self.cuts[1:] + [len(pars)]):
            g = etree.fromstring(
                '<p:par xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cTn id="0" fill="hold">'
                '<p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="0" fill="hold">'
                '<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst/></p:cTn></p:par></p:childTnLst></p:cTn></p:par>')
            slot = list(g.iter(P + 'childTnLst'))[-1]
            for q in pars[a:b]:
                slot.append(q)
            slot[0][0].set('nodeType', 'clickEffect')
            seq.append(g)
        for k, c in enumerate(r.iter(P + 'cTn'), 1):
            c.set('id', str(k))
        # onBegin koşulundaki p:tn, ana sıraya (id 2) işaret eder; belge sırasında id 2 korunur
        return etree.tostring(r, encoding='unicode')


KARARTMA = 58                    # kolajın üstündeki perde (%)
# tek sayfa düzeni (inç): üst sırada 5, alt sırada 4 yıl
X0, STEP, MID, IW, IH = .55, 1.135, 3.9, 2.2, 1.38
ROW = [dict(yr=.72, head=1.27, img=2.4), dict(yr=4.0, head=4.55, img=5.68)]


YUMUSAK = {'1886': .15, '1888': .24, '2013': .2, '2023': .15}         # zemini dolu görsellerde geniş kenar geçişi


def kirp(yr, x0, x1, y0):
    """Özneyi kırpar, kenarları zemine doğru yumuşatır."""
    im = Image.open(f'{IMG}/{yr}.png').convert('RGBA')
    W, H = im.size
    w = (x1 - x0) * W; h = w * IH / IW
    im = im.crop(tuple(round(v) for v in (x0 * W, y0 * H, x0 * W + w, y0 * H + h)))
    a = np.asarray(im).astype(float)
    ramp = lambda n, f: np.clip(np.minimum(np.arange(n), np.arange(n)[::-1]) / (n * f), 0, 1)
    sm = lambda v: v * v * (3 - 2 * v)
    f = YUMUSAK.get(yr, .09)
    a[..., 3] *= sm(ramp(im.width, f))[None, :] * sm(ramp(im.height, f * 1.25))[:, None]
    buf = BytesIO(); Image.fromarray(a.astype('uint8')).save(buf, 'PNG'); buf.seek(0)
    return buf


def main(src, dst):
    prs = Presentation(src)
    s = prs.slides.add_slide(prs.slides[1].slide_layout)
    lst = prs.slides._sldIdLst
    el = lst[-1]; lst.remove(el); lst.insert(2, el)
    # eski '140 Years of Innovation' (2026) slaytı çıkar
    k = next(i for i, q in enumerate(prs.slides) if any(z.name == 'Paragraf 1' for z in q.shapes))
    gone = lst[k]; prs.part.drop_rel(gone.get(qn('r:id'))); lst.remove(gone)
    tl, n = TL(), len(SCENES)
    cx = [X0 + STEP * i for i in range(n)]                     # duraklar

    # ---------- şekiller (z sırası: zemin, görseller, çizgi, metin)
    fon = pic(s, os.path.join(IMG, '..', 'basari', 'fon_kolaj.jpg'), 0, -.17, SW + .6, (SW + .6) * 9 / 16, name='Fon kolaj')   # 7. slayttaki kayan araç kolajı
    rect(s, 0, 0, SW, SH, RGBColor(0x0B, 0x0D, 0x10), alpha=KARARTMA, name='Karartma')
    imgs = []
    for i, (yr, box, _, head, _) in enumerate(SCENES):
        if yr == '2026':                       # kendi görseli: araç + ayrı kırmızı ışık şeridi (gorsel_2026.py)
            q = (cx[i] - .3, ROW[i % 2]['img'] - .16, 2.75, 2.75 * .626)
            im = pic(s, f'{IMG}/2026.png', *q, name='2026 görsel')
            serit = pic(s, f'{IMG}/2026_serit.png', *q, name='2026 ışık şeridi')
        else:
            im = pic(s, kirp(yr, *box), cx[i] - .06, ROW[i % 2]['img'], IW, IH, name=f'{yr} görsel')
        im._element.nvPicPr.cNvPr.set('descr', yr + ': ' + head.replace('\n', ' '))
        imgs.append(im)
    base = hline(s, X0, MID, SW - 2 * X0, PAPER, .75, alpha=25, name='Zaman çizgisi')
    segs = [hline(s, cx[i - 1], MID, STEP, PAPER, 1.25, alpha=80, name=f'Çizgi {i}') for i in range(1, n)]
    dots = [rect(s, c - .045, MID - .045, .09, .09, PAPER, shape=MSO_SHAPE.OVAL, name=f'Durak {i + 1}') for i, c in enumerate(cx)]
    ey = label(s, X0, .42, 6, '140 Years of Innovation', color=BODY, size=10, name='Üst etiket')
    texts = []
    for i, (yr, _, _, head, _) in enumerate(SCENES):
        r, (a, b) = ROW[i % 2], head.split('\n')
        t = [textbox(s, cx[i], r['yr'], 2.3, .55, [[(yr, {})]], 36, font=SERIF, anchor='m', name=f'{yr} yıl'),
             textbox(s, cx[i], r['head'], 2.16, 1.15, [[(a + ' ', {}), (b, {'i': True})]], 13.5, font=SERIF, color=BODY, line=.98, name=f'{yr} başlık')]
        texts.append(t)
    # ---------- animasyon: her yıl ~0,65 sn'de yerine oturur
    tl.move(fon.shape_id, 0, 16000, -.04, 0, loop=True, autorev=True, accel=40000, decel=40000)
    tl.fade_in(ey.shape_id, 100, 500, text=True)
    tl.wipe_in(base.shape_id, 100, 700, 'left')
    for i, (yr, _, mode, _, _) in enumerate(SCENES):
        if i:
            tl.click()
            tl.wipe_in(segs[i - 1].shape_id, 0, 260, 'left')
        o = 0 if i else 300                       # 1886 slayt geçişinden sonra başlar
        sg = {'R': 1, 'L': -1, 'Z': 0}[mode]
        im = imgs[i].shape_id
        tl.fx(im, o + 60, 650, fade=300, x=(lambda u: sg * .9 * (1 - out3(u))) if sg else None,
              w=(lambda u: 1.22 - .22 * out3(u)) if not sg else None)
        tl.scale(im, o + 710, 3600, 106, loop=True, autorev=True)      # yerine oturunca da canlı kalır
        if yr == '2026':                       # ışık şeridi aracın üstünden akar, sonra hafifçe nefes alır
            tl.wipe_in(serit.shape_id, 450, 900, 'left')
            tl.scale(serit.shape_id, 1400, 2600, 109, loop=True, autorev=True)
        tl.fade_in(dots[i].shape_id, o + 180, 200)
        for j, t in enumerate(texts[i]):
            tl.fx(t.shape_id, o + 100 + 90 * j, 450, text=True, fade=300, y=lambda u: .14 * (1 - out3(u)))

    finish(s, tl, 'fade', notes=(
        f'1886 kendiliğinden gelir. Her tıklama bir yıl ekler, gelenler ekranda kalır ({n - 1} tıklama). '
        'Bir sonraki tıklama doğrudan 360° slaytına geçer.\n\n' + '\n'.join(f'{a[0]}: {a[4]}' for a in SCENES)))
    prs.save(dst)
    print('tıklama', len(tl.cuts), 'şekil', len(s.shapes))


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
