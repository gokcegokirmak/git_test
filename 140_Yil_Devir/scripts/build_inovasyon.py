"""2. slayttan sonra 'İnovasyon Yolculuğu' slaytını ekler. Kullanım: python build_inovasyon.py kaynak.pptx cikti.pptx
1886 slaytla birlikte gelir; sonra HER TIKLAMA bir sonraki yılı getirir. Renkler destenin nötr koyu grileri.
Bekleyen sahneler düzenleme görünümünde slaytın 8 inç altında durur; final sahnesi yerindedir."""
import sys, os, re
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn
from common import textbox, label, rect, pic, hline, finish, RGBColor, SERIF, SANS, SW, SH, MSO_SHAPE, PAPER
from anim import Timeline
IMG = os.path.join(HERE, '..', 'assets', 'inovasyon')
BODY, MUTED = RGBColor(0xD0, 0xD1, 0xD3), RGBColor(0xB9, 0xBB, 0xBE)      # destedeki metin grileri
PARK, LINE_Y = 8.0, 6.5
# yıl, görsel kutusu (x, y, w), giriş: R sağdan / L soldan / Z yakınlaşma, başlık (ikinci satır italik), açıklama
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
io = lambda u: (lambda u: u * u * (3 - 2 * u))(clamp(u))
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
                f'<p:tav tm="{k * 10000}"><p:val><p:strVal val="#ppt_{ax}'
                + (f'{f(k / 10) / (SW if ax == "x" else SH):+.5f}' if ax in 'xy' else f'*{f(k / 10):.4f}')
                + '"/></p:val></p:tav>' for k in range(11))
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


def main(src, dst):
    prs = Presentation(src)
    s = prs.slides.add_slide(prs.slides[1].slide_layout)
    lst = prs.slides._sldIdLst
    el = lst[-1]; lst.remove(el); lst.insert(2, el)
    tl, n = TL(), len(SCENES)
    ALL = SCENES + [('2026', (2.0, .2, 11.2), 'Z', '140 yıllık sorular.\nCevaplar yeni başlıyor.', None)]

    # ---------- şekiller (z sırası: zemin, görseller, çizgi, metin)
    pic(s, f'{IMG}/zemin.jpg', 0, 0, SW, SH, name='Zemin')
    imgs, texts = [], []
    for i, (yr, (x, y, w), mode, head, desc) in enumerate(ALL):
        im = pic(s, f'{IMG}/{"final" if i == n else yr}.png', x, y + (0 if i == n else PARK), w, name=f'{yr} görsel')
        im._element.nvPicPr.cNvPr.set('descr', 'Örtülü otomobil' if i == n else yr + ': ' + head.replace('\n', ' '))
        imgs.append(im)
    base = hline(s, .78, LINE_Y, 11.78, PAPER, .75, alpha=25, name='Zaman çizgisi')
    stops = [xyear(int(a[0])) for a in ALL]
    segs, dots = [], []
    for i, xs in enumerate(stops):
        p0 = .78 if i == 0 else stops[i - 1]
        segs.append(hline(s, p0, LINE_Y, xs - p0, PAPER, 1.25, alpha=80, name=f'Çizgi {ALL[i][0]}'))
    for i, xs in enumerate(stops):
        d = rect(s, xs - .04, LINE_Y - .04, .08, .08, PAPER, alpha=35 if i == n else 100, shape=MSO_SHAPE.OVAL, name=f'Durak {ALL[i][0]}')
        dots.append(d)
    ey = label(s, .7, .55, 6, '140 Years of Innovation', color=BODY, size=10, name='Üst etiket')
    for i, (yr, _, _, head, desc) in enumerate(ALL):
        pk = 0 if i == n else PARK
        a, b = head.split('\n')
        t = [textbox(s, .7, 3.25 + pk, 4.7, 1.2, [[(a, {})], [(b, {'i': True})]], 32, font=SERIF, line=.98, name=f'{yr} başlık')]
        if desc:
            t.append(textbox(s, .7, 4.55 + pk, 4.1, 1.4, [[(desc, {})]], 16, font=SANS, color=BODY, line=1.12, name=f'{yr} açıklama'))
        texts.append(t)
    # yıl haneleri: değişmeyen hane yerinde kalır, değişen hane sayaç gibi yuvarlanır
    YX, YY, PITCH, YH, ROLL, RD = .54, .85, .98, 2.1, 1.7, 520
    digits = {}                                   # sahne -> [(hane, giren, çıkan)]
    cur = [None] * 4
    for i, a in enumerate(ALL):
        digits[i] = []
        for p in range(4):
            if cur[p] is None or cur[p][0] != a[0][p]:
                fin = all(q[0][p] == a[0][p] for q in ALL[i:])          # finalde ekranda kalacak
                ghost = i == n and p == 3                               # 2026'nın 6'sı: silik, sonraki slayta bırakılır
                pk = 0 if fin else PARK
                tb = textbox(s, YX + p * PITCH, YY + pk, PITCH, YH, [[(a[0][p], {'alpha': 16} if ghost else {})]], 150, font=SERIF,
                             align='c', anchor='m', name=f'Yıl {a[0]} hane {p + 1}')
                tb.text_frame.word_wrap = False
                digits[i].append((p, (tb, pk), cur[p][1] if cur[p] else None))
                cur[p] = (a[0][p], (tb, pk))

    # ---------- animasyon
    tl.fade_in(ey.shape_id, 200, 800, text=True)
    tl.wipe_in(base.shape_id, 200, 1000, 'left')
    for i, (yr, _, mode, head, desc) in enumerate(ALL):
        if i:
            tl.click()
            tl.leave(imgs[i - 1].shape_id, 0, 550)
            for t in texts[i - 1]:
                tl.leave(t.shape_id, 0, 300, text=True)
        o = 0 if i else 500                       # 1886 slayt geçişinden sonra başlar
        pk = 0 if i == n else PARK
        sg = {'R': 1, 'L': -1, 'Z': 0}[mode]
        im = imgs[i]
        tl.fx(im.shape_id, o + (200 if i else 0), 1300, fade=900, x=(lambda u: sg * 1.1 * (1 - out3(u))) if sg else None,
              y=lambda u: -pk, w=(lambda u: .93 + .07 * out3(u)) if not sg else None)
        tl.scale(im.shape_id, o + (200 if i else 0), 14000, 104, accel=0, decel=60000)      # çok yavaş yakınlaşma
        for p, (tb, dp), old in digits[i]:
            d = o + (3 - p) * 70
            if old:
                tl.leave(old[0].shape_id, d, RD, text=True, fade=260, y=lambda u, q=old[1]: -q - ROLL * io(u))
            tl.fx(tb.shape_id, d, RD, text=True, fade=RD, y=lambda u, q=dp: -q + ROLL * (1 - io(u)))
        for j, t in enumerate(texts[i]):
            tl.fx(t.shape_id, o + 350 + 200 * j, 800, text=True, fade=650, y=lambda u: -pk + .2 * (1 - out3(u)))
        tl.wipe_in(segs[i].shape_id, o + 100, 700, 'left')
        tl.fade_in(dots[i].shape_id, o + 650, 300)

    finish(s, tl, 'fade', notes=(
        f'1886 kendiliğinden gelir. Her tıklama bir sonraki yılı getirir (toplam {n} tıklama). Son tıklamada örtülü otomobil ve '
        'silik 2026 görünür; bir sonraki tıklama 2026’ya giden slayta geçer.'))
    prs.save(dst)
    print('tıklama', len(tl.cuts), 'şekil', len(s.shapes))


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
