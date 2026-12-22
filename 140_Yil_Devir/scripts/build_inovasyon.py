"""2. slayttan sonra 'İnovasyon Yolculuğu' slaytını ekler. Kullanım: python build_inovasyon.py kaynak.pptx cikti.pptx
1886 slaytla birlikte gelir; sonra HER TIKLAMA bir sonraki yılı getirir. Renkler destenin nötr koyu grileri.
Son tıklamada sayaç 2024, 2025, 2026 diye ilerler; 2026 büyüyerek ortaya gelir ve ekranda tek başına kalır.
Bekleyen sahneler düzenleme görünümünde slaytın 8 inç altında durur; büyük 2026 yerindedir."""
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
    ('1886', (1.5, -.1, 12.0), 'R', 'Her şey tek bir\npatentle başladı.',
     'Carl Benz, motorlu üç tekerlekli aracı için patent başvurusu yaptı. 37435 numaralı bu belge, otomobilin doğum belgesi kabul ediliyor.'),
    ('1888', (2.9, .6, 10.6), 'Z', 'İlk uzun yolculuğa\nbir kadın çıktı.',
     'Carl Benz’in eşi Bertha Benz, iki oğluyla Mannheim’dan Pforzheim’a 104\u00a0km yol yaptı. Otomobilin günlük hayatta kullanılabileceğini herkese o gösterdi.'),
    ('1901', (1.9, -.05, 11.5), 'R', 'Modern otomobilin\nilk örneği doğdu.',
     'Wilhelm Maybach’ın tasarladığı Mercedes 35 PS, alçak gövdesi ve petek radyatörüyle at arabası görünümünü geride bıraktı. Sonraki otomobillere örnek oldu.'),
    ('1926', (4.35, .55, 9.2), 'Z', 'İki rakip\ntek yıldızda buluştu.',
     'Otomobilin iki öncüsü Benz & Cie. ile Daimler-Motoren-Gesellschaft güçlerini birleştirdi. Mercedes-Benz markası böyle doğdu.'),
    ('1934', (1.4, -.2, 12.0), 'L', 'Gümüş Oklar\nefsanesi başladı.',
     '750\u00a0kg sınırını aşmamak için yarış otomobilinin boyası kazındı, altından gümüş rengi alüminyum gövde çıktı. Bu renk, Mercedes-Benz’in pistlerdeki simgesi oldu.'),
    ('1936', (4.5, .9, 8.9), 'R', 'Dizel motor\nbinek otomobile girdi.',
     '260 D, dünyanın seri üretilen ilk dizel binek otomobili oldu. Artık daha az yakıtla daha uzun yol gitmek mümkündü.'),
    ('1951', (4.55, .85, 8.8), 'R', 'Otomobil, insanı\nkorumak için tasarlandı.',
     'Mercedes-Benz, ezilme bölgesi fikri için patent başvurusu yaptı: Çarpışmada ön ve arka bölümler darbeyi emiyor, sağlam kabin yolcuyu koruyor.'),
    ('1978', (4.8, .9, 8.4), 'R', 'En sert frende bile\nkontrol sürücüde.',
     'S-Serisi ile tanıtılan ABS, fren sırasında tekerleklerin kilitlenmesini önledi. Sürücü, ani frende de otomobile yön verebildi.'),
    ('1995', (2.3, -.4, 12.4), 'L', 'Otomobil, savrulmayı\nönlemeyi öğrendi.',
     'Bosch ile geliştirilen ESP, otomobilin kaymaya başladığını sürücüden önce fark ediyor. Milisaniyeler içinde devreye girip aracı yeniden dengeliyor.'),
    ('2006', (3.95, .55, 9.5), 'Z', 'Otomobilin tarihi\ntek çatı altında.',
     'Mercedes-Benz Müzesi Stuttgart’ta kapılarını açtı. 9\u00a0kata yayılan 160\u00a0araç, otomobilin ilk günden bugüne uzanan hikâyesini anlatıyor.'),
    ('2013', (4.1, .55, 9.5), 'L', 'Bertha’nın yolunda,\nbu kez otonom.',
     'S\u00a0500 Intelligent Drive, Bertha Benz’in 1888’de geçtiği Mannheim–Pforzheim rotasını 125\u00a0yıl sonra otonom sürüşle tamamladı.'),
    ('2021', (.75, -.75, 12.6), 'R', 'Lüks sınıf\nelektrikle buluştu.',
     'Tamamen elektrikli EQS, 770\u00a0km’ye varan menzil sundu. 0,20 sürtünme katsayısıyla, tanıtıldığında dünyanın en aerodinamik seri üretim otomobiliydi.'),
    ('2023', (4.2, .55, 9.5), 'L', 'Direksiyonu artık\notomobil devralabiliyor.',
     'DRIVE PILOT, uygun koşullarda sürüşü tamamen üstleniyor. Mercedes-Benz, Seviye 3 otonom sürüş için Almanya’da ve Nevada’da onay alan ilk üretici oldu.'),
]
clamp = lambda v: max(0., min(1., v))
out3 = lambda u: 1 - (1 - clamp(u)) ** 3
io = lambda u: (lambda u: u * u * (3 - 2 * u))(clamp(u))
# büyük 2026: bir sonraki slayt birebir aynı yerde, aynı boyda başlar (build_2026.py bunları kullanır)
YX, YY, PITCH, YH, YS = .54, .85, .98, 2.1, 150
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


def main(src, dst):
    prs = Presentation(src)
    s = prs.slides.add_slide(prs.slides[1].slide_layout)
    lst = prs.slides._sldIdLst
    el = lst[-1]; lst.remove(el); lst.insert(2, el)
    tl, n = TL(), len(SCENES)
    ALL = SCENES

    # ---------- şekiller (z sırası: zemin, görseller, çizgi, metin)
    pic(s, f'{IMG}/zemin.jpg', 0, 0, SW, SH, name='Zemin')
    imgs, texts = [], []
    for i, (yr, (x, y, w), mode, head, desc) in enumerate(ALL):
        im = pic(s, f'{IMG}/{yr}.png', x, y + PARK, w, name=f'{yr} görsel')
        im._element.nvPicPr.cNvPr.set('descr', yr + ': ' + head.replace('\n', ' '))
        imgs.append(im)
    base = hline(s, .78, LINE_Y, 11.78, PAPER, .75, alpha=25, name='Zaman çizgisi')
    stops = [xyear(int(a[0])) for a in ALL] + [xyear(2026)]
    segs, dots = [], []
    for i, xs in enumerate(stops):
        p0 = .78 if i == 0 else stops[i - 1]
        segs.append(hline(s, p0, LINE_Y, xs - p0, PAPER, 1.25, alpha=80, name=f'Çizgi {(ALL + [("2026",)])[i][0]}'))
    for i, xs in enumerate(stops):
        d = rect(s, xs - .04, LINE_Y - .04, .08, .08, PAPER, shape=MSO_SHAPE.OVAL, name=f'Durak {(ALL + [("2026",)])[i][0]}')
        dots.append(d)
    ey = label(s, .7, .55, 6, '140 Years of Innovation', color=BODY, size=10, name='Üst etiket')
    for i, (yr, _, _, head, desc) in enumerate(ALL):
        pk = PARK
        a, b = head.split('\n')
        t = [textbox(s, .7, 3.25 + pk, 4.7, 1.2, [[(a, {})], [(b, {'i': True})]], 32, font=SERIF, line=.98, name=f'{yr} başlık')]
        if desc:
            t.append(textbox(s, .7, 4.55 + pk, 4.1, 1.4, [[(desc, {})]], 16, font=SANS, color=BODY, line=1.12, name=f'{yr} açıklama'))
        texts.append(t)
    # yıl haneleri: değişmeyen hane yerinde kalır, değişen hane sayaç gibi yuvarlanır
    ROLL, RD = 1.7, 520
    digits = {}                                   # sahne -> [(hane, giren, çıkan)]
    cur = [None] * 4
    for i, a in enumerate(ALL + [('2024',), ('2025',), ('2026',)]):
        digits[i] = []
        for p in range(4):
            if cur[p] is None or cur[p][0] != a[0][p]:
                pk = PARK
                tb = textbox(s, YX + p * PITCH, YY + pk, PITCH, YH, [[(a[0][p], {})]], YS, font=SERIF,
                             align='c', anchor='m', name=f'Yıl {a[0]} hane {p + 1}')
                tb.text_frame.word_wrap = False
                digits[i].append((p, (tb, pk), cur[p][1] if cur[p] else None))
                cur[p] = (a[0][p], (tb, pk))
    big = big_year(s, 'Büyük 2026')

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
        pk = PARK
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

    # ---------- son tıklama: 2023 -> 2024 -> 2025 -> 2026, sonra 2026 büyüyerek öne çıkar
    tl.click()
    tl.leave(imgs[-1].shape_id, 0, 700)
    for t in texts[-1]:
        tl.leave(t.shape_id, 0, 300, text=True)
    tl.leave(ey.shape_id, 0, 500, text=True)
    tl.wipe_in(segs[n].shape_id, 100, 1900, 'left')
    for k, (d, rd) in enumerate(((0, 480), (560, 520), (1160, 700))):       # giderek ağırlaşan sayaç
        for p, (tb, dp), old in digits[n + k]:
            tl.leave(old[0].shape_id, d, rd, text=True, fade=rd // 2, y=lambda u, q=old[1]: -q - ROLL * io(u))
            tl.fx(tb.shape_id, d, rd, text=True, fade=rd, y=lambda u, q=dp: -q + ROLL * (1 - io(u)))
    tl.fade_in(dots[n].shape_id, 1800, 300)
    G0 = 2150
    def ease(u):                                 # ilk 225 ms yerinde durur (sayaçtan tek parça 2026'ya geçiş), sonra büyür
        u = max(0, (u - .15) / .85)
        return io(u) * .7 + out3(u) * .3
    dx, dy = YX + 2 * PITCH - SW / 2, YY + YH / 2 - BIG_CY
    tl.fx(big.shape_id, G0, 1500, text=True, fade=220, x=lambda u: dx * (1 - ease(u)), y=lambda u: dy * (1 - ease(u)),
          w=lambda u: 1 / BIG + (1 - 1 / BIG) * ease(u))
    for p in range(4):
        tl.leave(cur[p][1][0].shape_id, G0, 220, text=True)

    finish(s, tl, 'fade', notes=(
        f'1886 kendiliğinden gelir. Her tıklama bir sonraki yılı getirir (toplam {n} tıklama). Son tıklamada sayaç 2024, 2025, '
        '2026 diye ilerler ve 2026 büyür. Bir sonraki tıklamada yeni slayt aynı 2026 ile başlar.'))
    prs.save(dst)
    print('tıklama', len(tl.cuts), 'şekil', len(s.shapes))


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
