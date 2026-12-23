"""Teşekkür slaytından önce 'Medya Yansımaları' slaytını ekler. Kullanım: python build_medya.py kaynak.pptx cikti.pptx
Akış: başlık -> küpürler giderek hızlanan ritimle üst üste iner -> kolaj geri çekilip kararır -> iki KPI sayarak gelir.
KPI değerleri KPIS içindedir; değer None ise slaytta XX,X görünür."""
import sys, os, math
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
from PIL import Image
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Pt
from common import textbox, label, rect, pic, finish, RGBColor, SERIF, SANS, SANS_R, SW, SH
from build_inovasyon import TL, IMG, out3
AS = os.path.join(HERE, '..', 'assets', 'medya')
DECK = os.path.join(HERE, '..', 'assets', 'deck')
INK, BODY = RGBColor(0x0B, 0x0D, 0x10), RGBColor(0xD0, 0xD1, 0xD3)
ACCENT, WHITE = RGBColor(0xFF, 0x5A, 0x36), RGBColor(0xF4, 0xF3, 0xF0)      # vurgu: mercan
# etiket, değer, ondalık, birim
KPIS = [('TOPLAM ERİŞİM', 26.4, 1, 'M+'), ('TOPLAM REKLAM EŞDEĞERİ', 46.5, 1, 'M+ TL')]
DPI = 144                               # 1920 px ekranda küpür kendi çözünürlüğünden büyük gösterilmez
PARK, VID = 8.0, 13933                  # VID: videonun süresi (ms)
# dosya, merkez x, y, son açı, geldiği yön (derece; 0 sağ, 90 aşağı) — sıra = iniş sırası (son inen en üstte)
CLIPS = [
    ('yuzde-20', 6.7, 3.75, -4, 90), ('yildizi-parliyor', 10.0, 2.9, -6, 0),
    ('her-detayi-kusursuz', 9.7, 6.2, 5, 60), ('genclik-asisi', 1.3, 2.9, -8, 200), ('cok-iddiali', 6.2, 1.0, 4, 270),
    ('yildizin-140-yillik-seruveni', 12.3, 4.3, 8, 10), ('s-serisi-yenilendi', 4.2, 6.7, -5, 110),
    ('ajansoto', 10.4, .7, 5, 300), ('voltaji-yukseltiyor', .9, 5.9, 8, 150), ('zirveye-teknoloji', 12.6, 1.4, -7, 330),
    ('2700-parca', 2.8, 1.0, -5, 240), ('turkiye-yollarinda', 7.3, 5.4, -3, 80),
    ('gelecege-yolculuk', 10.6, 4.5, -6, 0), ('elektrikli-dogu-ekspresi', 2.7, 4.7, -7, 180),
    ('bir-yildizin-yolculugu', 8.9, 3.2, 5, 315), ('icadin-140-yili', 11.9, 5.85, -5, 30), ('gorkemli-lansman', 4.6, 3.1, -4, 225), ('trende-bir-gece', 6.75, 3.9, 3, 90),
]
START, GAP0, GAP1, FLY = 2500, 620, 170, 620      # ilk iniş, aralık baştan sona hızlanır, uçuş süresi
# final yağmuru: aynı küpürler ilk kolajın üstüne makineli tüfek hızında yeniden iner
RAIN = [
    ('yildizi-parliyor', 2.3, 2.2, 6), ('turkiye-yollarinda', 10.9, 2.4, -7), ('her-detayi-kusursuz', 6.4, 6.1, -4), ('cok-iddiali', 11.4, 6.1, 8),
    ('genclik-asisi', 4.9, 2.0, 9), ('ajansoto', 2.2, 6.4, -6), ('voltaji-yukseltiyor', 8.4, 2.1, -9), ('yuzde-20', 1.7, 4.3, 5),
    ('s-serisi-yenilendi', 9.3, 5.0, -5), ('gelecege-yolculuk', 4.6, 5.2, -8), ('zirveye-teknoloji', 12.5, 3.6, 7), ('2700-parca', 7.0, 1.2, 5),
    ('yildizin-140-yillik-seruveni', 11.0, 4.2, -6), ('icadin-140-yili', 1.1, 1.8, -9), ('bir-yildizin-yolculugu', 3.2, 3.6, 7), ('yildizi-parliyor', 8.6, 6.4, 4),
    ('elektrikli-dogu-ekspresi', 9.8, 3.1, 6), ('cok-iddiali', 4.4, 1.1, -5), ('ajansoto', 10.8, .8, -4), ('turkiye-yollarinda', 2.3, 5.6, 5),
    ('gelecege-yolculuk', 11.4, 5.1, 6), ('bir-yildizin-yolculugu', 8.9, 4.4, -5), ('icadin-140-yili', 4.5, 4.9, -7), ('gorkemli-lansman', 6.6, 3.7, -3),
]
RG0, RG1, RFLY = 150, 65, 300                     # yağmurun aralığı (baş, son) ve uçuş süresi


def tilt(tl, spid, start, dur, deg):
    tl._wrap(8, 'emph', 0, start, f'<p:animRot by="{round(deg * 60000)}"><p:cBhvr><p:cTn id="{{ID}}" dur="{dur}" decel="100000" fill="hold"/>'
             f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr></p:animRot>', spid, False)


def fmt(v, dec):
    return f'{v:,.{dec}f}'.replace(',', ' ').replace('.', ',').replace(' ', '.')


def frames(val, dec, n=30):
    if val is None:                               # değer bekleniyor: rakamlar döner, XX,X'te durur
        t = '0' * 2 + (',' + '0' * dec if dec else '')
        return [t.replace('0', str((k * 7) % 10)) for k in range(n)] + [t.replace('0', 'X')]
    return [fmt(val * (1 - (1 - k / n) ** 3), dec) for k in range(n + 1)]


def main(src, dst):
    prs = Presentation(src)
    s = prs.slides.add_slide(prs.slides[1].slide_layout)
    lst = prs.slides._sldIdLst
    el = lst[-1]; lst.remove(el); lst.insert(len(lst) - 1, el)      # Teşekkürler'den hemen önce
    tl, n = TL(), len(CLIPS)

    pic(s, f'{IMG}/zemin.jpg', 0, 0, SW, SH, name='Zemin')
    # arka plan: 4. slayttaki klasik araç videosu, karartılmış
    mv = s.shapes.add_movie(f'{DECK}/classic.mp4', 0, 0, prs.slide_width, prs.slide_height, poster_frame_image=f'{DECK}/classic_poster.jpg', mime_type='video/mp4')
    s._element.remove(s._element.find(qn('p:timing')))
    mv.name = 'Arka plan video'
    rect(s, 0, 0, SW, SH, INK, alpha=68, name='Video karartma')
    o1 = textbox(s, 1, .5 + PARK, SW - 2, 1.1, [[('140 yıllık hikâye,', {})]], 62, font=SERIF, align='c', anchor='m', name='Açılış 1')
    o2 = textbox(s, 1, 1.45 + PARK, SW - 2, 1.1, [[('yıl boyunca manşetlerdeydi.', {'i': True})]], 62, font=SERIF, align='c', anchor='m', name='Açılış 2')

    # iniş zamanları: aralık GAP0'dan GAP1'e kısalır, son küpür küçük bir nefesten sonra gelir
    ts, t = [], START
    for k in range(n):
        ts.append(round(t)); t += GAP0 + (GAP1 - GAP0) * min(1, (k + 1) / (n * .6)) ** .7
    ts[-1] += 260
    rs, t = [], ts[-1] + FLY + 350                # yağmurun iniş zamanları
    for k in range(len(RAIN)):
        rs.append(round(t)); t += RG0 + (RG1 - RG0) * min(1, k / 10)
    rs[-1] += 160
    BACK = rs[-1] + RFLY + 750                    # kolajın geri çekilmesi
    # küpür kaydı: dosya, x, y, açı, yön, iniş, uçuş, yağmur mu
    ALL = [(*c, t, FLY, False) for c, t in zip(CLIPS, ts)]
    ALL += [(f, x, y, a, (k * 137) % 360, t, RFLY, True) for k, ((f, x, y, a), t) in enumerate(zip(RAIN, rs))]
    shapes, dims = [], []
    for k, (f, cx, cy, a, _, t, _, rain) in enumerate(ALL):
        if k in (5, 11, n):                          # yeni dalga gelirken altta kalanlar koyulaşır, derinlik oluşur
            dims.append((t, rect(s, 0, 0, SW, SH, INK, alpha=30, name=f'Derinlik {len(dims) + 1}')))
        W, H = Image.open(f'{AS}/{f}.png').size
        w, h = W / DPI, H / DPI
        p = pic(s, f'{AS}/{f}.png', cx - w / 2, cy - h / 2, w, h, name=f'Yağmur {k + 1 - n:02d}' if rain else f'Küpür {k + 1:02d}')
        p._element.nvPicPr.cNvPr.set('descr', 'Basın küpürü: ' + f.replace('-', ' '))
        th = -14 if a > 0 else 14                 # girişteki ek açı
        p.rotation = a + th
        sp = p._element.spPr
        for old in sp.findall(qn('a:effectLst')):
            sp.remove(old)
        ef = etree.SubElement(sp, qn('a:effectLst'))
        sh = etree.SubElement(ef, qn('a:outerShdw')); sh.set('blurRad', '63500' if rain else '127000'); sh.set('dist', '38100'); sh.set('dir', '5400000'); sh.set('rotWithShape', '0')
        c = etree.SubElement(sh, qn('a:srgbClr')); c.set('val', '000000'); etree.SubElement(c, qn('a:alpha')).set('val', '55000')
        shapes.append((p, th))
    veil = rect(s, 0, 0, SW, SH, INK, alpha=88, name='Kolaj karartma')

    ey = label(s, .55, .55, 8, 'MEDYA YANSIMALARIMIZ', color=BODY, size=10, name='Üst etiket')
    hd = textbox(s, .55, .8, 12.2, .8, [[('140 yıllık hikâye, ', {}), ('yıl boyunca ', {'i': True}), ('manşetlerdeydi.', {'i': True, 'color': ACCENT})]], 38, font=SERIF, name='Başlık')
    col = [(SW / 2 - 5.9, 5.6), (SW / 2 + .3, 5.6)]
    div = rect(s, SW / 2 - .005, 2.9, .01, 2.45, RGBColor(255, 255, 255), alpha=35, name='Ayraç')
    glows = [pic(s, f'{AS}/vurgu-isima.png', x + w / 2 - 3.6, 1.65, 7.2, 4.0, name=f'Işıma {k + 1}') for k, (x, w) in enumerate(col)]
    nums, labs, marks = [], [], []
    for (lb, val, dec, unit), (x, w) in zip(KPIS, col):
        fr = frames(val, dec); seq = []
        for k, v in enumerate(fr):
            tb = textbox(s, x, 2.6 + (0 if k == len(fr) - 1 else PARK), w, 2.0, [[(v, {'color': ACCENT}), (' ' + unit, {'size': 48, 'color': WHITE})]], 125, font=SERIF, align='c',
                         anchor='m', name=f'{lb.title()} {k}')
            tb.text_frame.word_wrap = False
            seq.append(tb)
        nums.append(seq)
        mw = 3.3 + .29 * (len(unit) - 2)
        marks.append(pic(s, f'{AS}/vurgu-cizgi.png', x + (w - mw) / 2, 4.54, mw, .22, name=f'Altı çizili {lb.title()}'))
        labs.append(textbox(s, x, 4.94, w, .4, [[(lb, {})]], 16, font=SANS_R, color=WHITE, align='c', spacing=300, name=f'Etiket {lb.title()}'))
    alt = textbox(s, 0, 6.25, SW, .4, [[('Online, dijital ve basılı medya toplamı', {})]], 14, font=SANS, color=BODY, align='c', name='Kapsam')

    # ---------- animasyon
    up = lambda u: -PARK + .22 * (1 - out3(u))
    tl.fx(o1.shape_id, 500, 1000, text=True, fade=800, y=up)
    tl.fx(o2.shape_id, 1350, 1000, text=True, fade=800, y=up)
    for o in (o1, o2):
        tl.leave(o.shape_id, ts[2], 500, text=True, y=lambda u: -PARK)
    for (p, th), (_, cx, cy, a, ang, t, fly, rain) in zip(shapes, ALL):
        r = math.radians(ang); dx, dy = 5.2 * math.cos(r), 4.2 * math.sin(r)
        tl.fx(p.shape_id, t, fly, fade=80 if rain else 160, x=lambda u, d=dx: d * (1 - out3(u)), y=lambda u, d=dy: d * (1 - out3(u)),
              w=lambda u: 1 + .55 * (1 - out3(u)))
        tilt(tl, p.shape_id, t, fly, -th)
        # hepsi tek düzlem gibi geri çekilir
        z = .93
        tl.move(p.shape_id, BACK, 1900, (SW / 2 - cx) * (1 - z) / SW, (SH / 2 - cy) * (1 - z) / SH, accel=30000, decel=70000)
        tl.scale(p.shape_id, BACK, 1900, z * 100, accel=30000, decel=70000)
    for t, d in dims:
        tl.fade_in(d.shape_id, t, 700)
    tl.play_video(mv.shape_id, VID)
    tl.fade_in(veil.shape_id, BACK, 1600)
    K0 = BACK + 1100
    tl.fade_in(ey.shape_id, K0, 800, text=True)
    tl.fade_up(hd.shape_id, K0 + 100, 1000, .03, text=True)
    tl.fade_in(div.shape_id, K0 + 500, 900)
    for i, (seq, lb) in enumerate(zip(nums, labs)):
        t0, m, D = K0 + 500 + 350 * i, len(seq), 2300
        at = [round(t0 + (0 if k == 0 else 350 + (D - 350) * k / (m - 1))) for k in range(m)]
        for k, tb in enumerate(seq):
            pk = 0 if k == m - 1 else PARK
            if k == 0:
                tl.fx(tb.shape_id, at[0], 500, text=True, fade=500, y=lambda u: -PARK)
            elif k == m - 1:                      # son değer yerine vurarak oturur
                tl.fx(tb.shape_id, at[k], 520, text=True, y=lambda u: 0, w=lambda u: 1 + .14 * (1 - out3(u)))
            else:
                tl.fx(tb.shape_id, at[k], 60, text=True, y=lambda u: -PARK)
            if k < m - 1:
                tl.disappear(tb.shape_id, at[k + 1], text=True)
        # ışıma sayaçla birlikte büyür, son değerde parlar; kalem değerin altını çizer
        tl.fade_in(glows[i].shape_id, t0, D)
        tl.scale(glows[i].shape_id, at[-1], 420, 118, autorev=True)
        tl.wipe_in(marks[i].shape_id, at[-1] + 120, 550, 'left')
        tl.fade_up(lb.shape_id, t0 + 300, 900, .02, text=True)
    tl.fade_in(alt.shape_id, K0 + 2600, 900, text=True)
    end = K0 + 3500
    finish(s, tl, 'fade', notes=(f'Kendiliğinden akar. {n} küpür giderek hızlanarak üst üste iner, ardından küpürler çok hızlı bir final sekansıyla yeniden yağar (yaklaşık {rs[-1] / 1000 + .3:.0f}. saniyede biter), kolaj geri çekilip '
                                 f'kararır ve iki toplam değer sayarak gelir (yaklaşık {end / 1000:.0f}. saniyede slayt son hâlindedir).'))
    prs.save(dst)
    print('inişler', ts, 'geri', BACK, 'KPI', K0, 'son', end)


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
