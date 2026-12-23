"""Teşekkür slaytından önce 'Medya Yansımaları' slaytını ekler. Kullanım: python build_medya.py kaynak.pptx cikti.pptx
Akış: başlık -> küpürler giderek hızlanan ritimle üst üste iner -> kolaj solda yığına toplanır, zemin aydınlık stüdyoya döner -> sağda iki KPI sayarak gelir.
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
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
PILE, PX, PY, PS = (3.5, 3.75), .33, .55, .74      # solda toplanan yığın: merkez, konum sıkışması, küpür ölçeği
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
# sosyal medya ekran görüntüleri (assets/medya/dijital, scripts/dijital_hazirla.py): gazete küpürlerinin ARASINA serpilir
# ilk sayı: CLIPS içinde kaçıncı küpürden sonra ineceği
DIJITAL = [
    (1, 'motor1turkiye', 3.4, 3.4, 6, 180), (2, 'fastandbold-patent', 12.2, 4.9, 7, 20), (4, 'emreozpeynirci-yildizlar', 8.4, 5.3, -5, 90),
    (5, 'mahmuthayirlioglu', 3.0, 5.6, -7, 140), (6, 'otomobil', 8.6, 1.5, 6, 290), (8, 'hakanchelik', 5.6, 4.6, 5, 100),
    (9, 'ozlemgusar', 11.5, 2.6, -6, 340), (10, 'taylanozgurdil', 1.1, 3.9, 5, 190), (12, 'emreozpeynirci-porsche', 4.7, 1.7, -6, 250),
    (13, 'dogankabak', 9.3, 5.9, 6, 70), (14, 'w111-heckflosse', 7.4, 2.0, -5, 280), (15, 'maybach-320b', 1.6, 6.0, 7, 160),
    (16, 'fastandbold-s-serisi', 10.6, 3.6, -6, 0),
]
DIJITAL_RAIN = [
    (1, 'hakanchelik', 9.0, 3.2, 6), (2, 'taylanozgurdil', 3.6, 5.7, -6), (4, 'w111-heckflosse', 12.4, 5.2, 8), (6, 'emreozpeynirci-porsche', 6.4, 2.6, -5),
    (8, 'maybach-320b', 11.8, 1.6, 6), (10, 'fastandbold-s-serisi', 5.7, 5.6, 5), (12, 'ozlemgusar', 1.2, 5.6, 7), (14, 'otomobil', 7.5, 4.9, -7),
    (16, 'motor1turkiye', 10.3, 2.3, 5), (18, 'dogankabak', 6.0, 2.2, 5),
    # son üçü finaldeki yığının kenarlarında üstte kalır
    (21, 'mahmuthayirlioglu', 12.3, 1.9, 6), (22, 'emreozpeynirci-yildizlar', 1.2, 5.3, -6), (23, 'fastandbold-patent', 12.2, 5.7, 7),
]
DDPI = 2 * 135                          # görseller 2 kat büyütülmüş hazırlanır


def serpistir(ana, ek):
    out = []
    for k, c in enumerate(ana, 1):
        out.append(c); out += [('dijital/' + e[1], *e[2:]) for e in ek if e[0] == k]
    assert len(out) == len(ana) + len(ek)
    return out


START, GAP0, GAP1, FLY = 2400, 330, 125, 480      # ilk iniş, aralık baştan sona hızlanır, uçuş süresi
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


def path(tl, spid, start, fly, gather, gdur, fade, off, dx, dy):
    """Tek efektte üç evre: uçarak gelir, kolajdaki yerinde durur, yığındaki (slayttaki gerçek) yerine toplanır."""
    tot = gather - start + gdur
    io = lambda u: u * u * u * (u * (6 * u - 15) + 10)
    tm = [fly * k / 12 for k in range(13)] + [gather - start + gdur * k / 16 for k in range(17)]
    def at(t):
        if t <= fly:
            q = 1 - out3(t / fly); return off[0] + dx * q, off[1] + dy * q, (1 + .55 * q) / PS
        q = 1 - io(min(1, max(0, (t - (gather - start)) / gdur)))
        return off[0] * q, off[1] * q, 1 + (1 / PS - 1) * q
    b = tl._set(spid, 'visible') + (f'<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{{ID}}" dur="{fade}"/><p:tgtEl>'
                                    f'<p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>')
    for ax, i in (('x', 0), ('y', 1), ('w', 2), ('h', 2)):
        tav = ''.join(f'<p:tav tm="{round(t / tot * 100000)}"><p:val><p:strVal val="#ppt_{ax}'
                      + (f'{at(t)[i] / (SW if ax == "x" else SH):+.5f}' if i < 2 else f'*{at(t)[2]:.4f}') + '"/></p:val></p:tav>' for t in tm)
        b += (f'<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="{{ID}}" dur="{round(tot)}" fill="hold"/><p:tgtEl>'
              f'<p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_{ax}</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst>{tav}</p:tavLst></p:anim>')
    tl._wrap(0, 'entr', 0, start, b, spid, False)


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
    clips, rainy = serpistir(CLIPS, DIJITAL), serpistir(RAIN, DIJITAL_RAIN)
    tl, n = TL(), len(clips)

    pic(s, f'{IMG}/zemin.jpg', 0, 0, SW, SH, name='Zemin')
    # arka plan: 4. slayttaki klasik araç videosu, karartılmış
    mv = s.shapes.add_movie(f'{DECK}/classic.mp4', 0, 0, prs.slide_width, prs.slide_height, poster_frame_image=f'{DECK}/classic_poster.jpg', mime_type='video/mp4')
    s._element.remove(s._element.find(qn('p:timing')))
    mv.name = 'Arka plan video'
    rect(s, 0, 0, SW, SH, INK, alpha=68, name='Video karartma')
    studio = pic(s, f'{AS}/studyo.jpg', 0, 0, SW, SH, name='Stüdyo zemini')
    o1 = textbox(s, 1, .5 + PARK, SW - 2, 1.1, [[('140 yıllık hikâye,', {})]], 62, font=SERIF, align='c', anchor='m', name='Açılış 1')
    o2 = textbox(s, 1, 1.45 + PARK, SW - 2, 1.1, [[('yıl boyunca manşetlerdeydi.', {'i': True})]], 62, font=SERIF, align='c', anchor='m', name='Açılış 2')

    # iniş zamanları: aralık GAP0'dan GAP1'e kısalır, son küpür küçük bir nefesten sonra gelir
    ts, t = [], START
    for k in range(n):
        ts.append(round(t)); t += GAP0 + (GAP1 - GAP0) * min(1, (k + 1) / (n * .6)) ** .7
    ts[-1] += 260
    rs, t = [], ts[-1] + FLY + 350                # yağmurun iniş zamanları
    for k in range(len(rainy)):
        rs.append(round(t)); t += RG0 + (RG1 - RG0) * min(1, k / 10)
    rs[-1] += 160
    BACK = rs[-1] + RFLY + 750                    # kolajın geri çekilmesi
    # küpür kaydı: dosya, x, y, açı, yön, iniş, uçuş, yağmur mu
    ALL = [(*c, t, FLY, False) for c, t in zip(clips, ts)]
    ALL += [(f, x, y, a, (k * 137) % 360, t, RFLY, True) for k, ((f, x, y, a), t) in enumerate(zip(rainy, rs))]
    shapes, dims = [], []
    for k, (f, cx, cy, a, _, t, _, rain) in enumerate(ALL):
        if k in (9, 19, n):                          # yeni dalga gelirken altta kalanlar koyulaşır, derinlik oluşur
            dims.append((t, rect(s, 0, PARK, SW, SH, INK, alpha=30, name=f'Derinlik {len(dims) + 1}')))
        W, H = Image.open(f'{AS}/{f}.png').size
        dj = f.startswith('dijital/'); dpi = DDPI if dj else DPI
        w, h = W / dpi * PS, H / dpi * PS
        fx, fy = PILE[0] + (cx - SW / 2) * PX, PILE[1] + (cy - SH / 2) * PY
        p = pic(s, f'{AS}/{f}.png', fx - w / 2, fy - h / 2, w, h, name=f'Yağmur {k + 1 - n:02d}' if rain else f'Küpür {k + 1:02d}')
        p._element.nvPicPr.cNvPr.set('descr', ('Sosyal medya paylaşımı: ' + f[8:] if dj else 'Basın küpürü: ' + f).replace('-', ' '))
        th = -14 if a > 0 else 14                 # girişteki ek açı
        p.rotation = a + th
        sp = p._element.spPr
        for old in sp.findall(qn('a:effectLst')):
            sp.remove(old)
        ef = etree.SubElement(sp, qn('a:effectLst'))
        sh = etree.SubElement(ef, qn('a:outerShdw')); sh.set('blurRad', '63500' if rain else '127000'); sh.set('dist', '38100'); sh.set('dir', '5400000'); sh.set('rotWithShape', '0')
        c = etree.SubElement(sh, qn('a:srgbClr')); c.set('val', '000000'); etree.SubElement(c, qn('a:alpha')).set('val', '55000')
        shapes.append((p, th, (cx - fx, cy - fy)))

    X, CW = 7.45, 5.3                             # sağ sütun
    ey = label(s, X, .72, CW, 'MEDYA YANSIMALARIMIZ', color=WHITE, size=10, name='Üst etiket')
    hd = textbox(s, X, 0.98, SW - X - .1, 1.15, [[('140 yıllık hikâye,', {})], [('yıl boyunca manşetlerdeydi.', {'i': True})]], 29, font=SERIF, color=WHITE, line=.98, name='Başlık')
    nums, labs, lines = [], [], []
    for (lb, val, dec, unit), y in zip(KPIS, (2.38, 4.5)):
        lines.append(rect(s, X, y, CW, .012, WHITE, alpha=55, name=f'Çizgi {lb.title()}'))
        fr = frames(val, dec); seq = []
        for k, v in enumerate(fr):
            tb = textbox(s, X, y + .1 + (0 if k == len(fr) - 1 else PARK), SW - X, 1.3, [[(v, {}), (' ' + unit, {'size': 44})]], 102, font=SERIF, color=WHITE,
                         anchor='m', name=f'{lb.title()} {k}')
            seq.append(tb)
        nums.append(seq)
        labs.append(textbox(s, X, y + 1.6, CW, .35, [[(lb, {})]], 13, font=SANS_R, color=WHITE, spacing=300, name=f'Etiket {lb.title()}'))
    alt = textbox(s, X, 6.72, CW, .35, [[('Online, dijital ve basılı medya toplamı', {})]], 13, font=SANS, color=WHITE, name='Kapsam')

    # ---------- animasyon
    up = lambda u: -PARK + .22 * (1 - out3(u))
    tl.fx(o1.shape_id, 500, 1000, text=True, fade=800, y=up)
    tl.fx(o2.shape_id, 1350, 1000, text=True, fade=800, y=up)
    for o in (o1, o2):
        tl.leave(o.shape_id, ts[3], 450, text=True, y=lambda u: -PARK)
    for k, ((p, th, off), (_, cx, cy, a, ang, t, fly, rain)) in enumerate(zip(shapes, ALL)):
        r = math.radians(ang)
        path(tl, p.shape_id, t, fly, BACK + 9 * k, 1500, 80 if rain else 160, off, 5.2 * math.cos(r), 4.2 * math.sin(r))
        tilt(tl, p.shape_id, t, fly, -th)
    for t, d in dims:
        tl.fx(d.shape_id, t, 700, fade=700, y=lambda u: -PARK)
        tl.leave(d.shape_id, BACK, 700, y=lambda u: -PARK)
    tl.play_video(mv.shape_id, VID)
    tl.fade_in(studio.shape_id, BACK, 1300)
    K0 = BACK + 1350
    tl.fade_in(ey.shape_id, K0, 800, text=True)
    tl.fade_up(hd.shape_id, K0 + 100, 1000, .03, text=True)
    for i, (seq, lb) in enumerate(zip(nums, labs)):
        t0, m, D = K0 + 450 + 600 * i, len(seq), 2300
        at = [round(t0 + (0 if k == 0 else 350 + (D - 350) * k / (m - 1))) for k in range(m)]
        for k, tb in enumerate(seq):
            pk = 0 if k == m - 1 else PARK
            if k == 0:
                tl.fx(tb.shape_id, at[0], 500, text=True, fade=500, y=lambda u: -PARK)
            elif k == m - 1:                      # son değer yerine vurarak oturur
                tl.fx(tb.shape_id, at[k], 520, text=True, y=lambda u: 0, w=lambda u: 1 + .1 * (1 - out3(u)))
            else:
                tl.fx(tb.shape_id, at[k], 60, text=True, y=lambda u: -PARK)
            if k < m - 1:
                tl.disappear(tb.shape_id, at[k + 1], text=True)
        tl.wipe_in(lines[i].shape_id, t0 - 150, 900, 'left')
        tl.fade_up(lb.shape_id, t0 + 300, 900, .02, text=True)
    tl.fade_in(alt.shape_id, K0 + 3100, 900, text=True)
    end = K0 + 4000
    finish(s, tl, 'fade', notes=(f'Kendiliğinden akar. {len(CLIPS)} gazete küpürü ve {len(DIJITAL)} sosyal medya paylaşımı karışık sırayla, giderek hızlanarak üst üste iner, ardından küpürler çok hızlı bir final sekansıyla yeniden yağar (yaklaşık {rs[-1] / 1000 + .3:.0f}. saniyede biter), kolaj solda bir yığına toplanırken '
                                 f'zemin aydınlanır ve sağda iki toplam değer sayarak gelir (yaklaşık {end / 1000:.0f}. saniyede slayt son hâlindedir).'))
    prs.save(dst)
    print('inişler', ts, 'geri', BACK, 'KPI', K0, 'son', end)


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
