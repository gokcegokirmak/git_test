"""6. slayt 'Neler başardık': eskisinin yerine geçer. Kullanım: python build_basari.py kaynak.pptx cikti.pptx
Tıklamasız akış: başlık -> beş proje sırayla büyük sahnede (video, açıklama, sayan rakamlar) -> beşi bir arada özet.
Sahne nesneleri yerlerinde durur; düzenleme görünümünde özet zemininin altında kalırlar."""
import sys, os
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
import numpy as np
from PIL import Image
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn
from common import textbox, label, rect, pic, finish, I, RGBColor, SERIF, SANS, SANS_R, SW, SH
from build_inovasyon import TL, out3
AS, DECK = (os.path.join(HERE, '..', 'assets', d) for d in ('basari', 'deck'))
WHITE, SOFT = RGBColor(0xFF, 0xFF, 0xFF), RGBColor(0xE6, 0xE7, 0xE9)
TITLE = ('140. yılımızı kutlamakla kalmadık,', 'tarihimize yeni sayfalar ekledik.')
# ad, başlık, açıklama, medya, video süresi (ms; None = fotoğraf), KPI: (ön ek, değer, ondalık, birim, etiket); değer None = sabit metin
ITEMS = [
    ('140. Yıl Kampanyası', '140 yıllık hikâyemizi milyonlara ulaştırdık.',
     'Yıl boyunca farklı iletişim kanallarında hayata geçirdiğimiz kampanyamızla geniş kitlelere ulaştık.',
     'tile_kamp', 9000, [('', 4.29, 2, 'M', 'Toplam izlenme'), ('', 55.7, 1, 'M', 'Toplam gösterim')]),
    ('Doğu Ekspresi', 'Misafirlerimizle zamanda yolculuğa çıktık.',
     'GLC ve GLB lansmanımızı iki günlük benzersiz bir deneyime dönüştürerek marka tarihimizle misafirlerimizi buluşturduk.',
     'tile_glc', 10000, [('', 11.1, 1, 'M', 'Toplam erişim'), ('', 31.7, 1, 'M TL', 'Reklam değeri')]),
    ('140 Years. 140 Places.', 'İstanbul’u dünya sahnesine taşıdık.',
     'Altı kıtada 140 şehri kapsayan global yolculuğun İstanbul ayağını hayata geçirdik ve global çekimler arasında ilk üçe girdik.',
     'tile_melis', 10000, [('Top 3', None, 0, '', 'Global başarı'), ('', 410, 0, 'B', 'Toplam izlenme'), ('', 11.3, 1, 'M', 'Toplam gösterim')]),
    ('C 200 4MATIC 140th Year Edition', '140 yıllık mirasımızı özel bir modele taşıdık.',
     '140. yılımıza özel, sınırlı sayıda sunduğumuz modelimizle müşterilerimize ayrıcalıklı bir ürün deneyimi sunduk.',
     'tile_c200.jpg', None, [('', 140, 0, '', 'Sınırlı sayıda araç')]),
    ('En Yakıt İş Birliği', 'Elektrikli mobiliteyi de kutlamalarımıza dahil ettik.',
     'En Yakıt iş birliğimizle 140. yılımıza özel şarj avantajını müşterilerimizle buluşturduk.',
     'en_yakit.jpg', None, [('%', 14, 0, '', 'Şarj indirimi')]),
]
INTRO, HOLD, STEPS = 3600, [6800, 7000, 7600, 6400, 6400], 20      # açılış, projelerin ekranda kalma süresi (ms), sayaç adımı


def zemin():
    """Medya slaytındaki stüdyonun geniş, orta gri hâli (beyaz yazı her yerde okunur)."""
    w, h = 1920, 1080
    y, x = np.mgrid[0:1:h * 1j, 0:1:w * 1j]
    sm = lambda t: np.clip(t, 0, 1) ** 2 * (3 - 2 * np.clip(t, 0, 1))
    L = 74 + 38 * np.exp(-(((x - .42) / .42) ** 2 + ((y - .5) / .5) ** 2))
    L *= (1 - .22 * sm((.16 - y) / .16)) * (1 - .22 * sm((y - .82) / .18))
    L += np.random.default_rng(140).normal(0, 1.1, (h, w))
    Image.fromarray(np.clip(np.dstack([L * .955, L * .995, L * 1.04]), 0, 255).astype(np.uint8)).save(f'{AS}/zemin.jpg', quality=95)


def media(prs, s, f, dur, x, y, w, h, name):
    if dur:
        m = s.shapes.add_movie(f'{DECK}/{f}.mp4', I(x), I(y), I(w), I(h), poster_frame_image=f'{DECK}/{f}_poster.jpg', mime_type='video/mp4')
        t = s._element.find(qn('p:timing'))
        if t is not None:
            s._element.remove(t)
        m.name = name
    else:
        m = pic(s, f'{AS}/{f}', x, y, w, h, name=name)
        iw, ih = Image.open(f'{AS}/{f}').size
        c = 1 - (iw / (w / h)) / ih                          # oranı bozmadan dikeyde kırp
        if c > .002:
            m.crop_top, m.crop_bottom = c * .6, c * .4
    m._element.nvPicPr.cNvPr.set('descr', name)
    m.line.color.rgb = WHITE; m.line.width = 12700
    return m


def stop(tl, spid, at):
    tl.effects.append(f'<p:par><p:cTn id="{{ID}}" presetID="3" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="withEffect"><p:stCondLst>'
                      f'<p:cond delay="{at}"/></p:stCondLst><p:childTnLst><p:cmd type="call" cmd="stop"><p:cBhvr><p:cTn id="{{ID}}" dur="1" fill="hold"/>'
                      f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par>')


def kpi_frames(k):
    pre, v, dec, _, _ = k
    if v is None:
        return [pre]
    return [pre + f'{v * (1 - (1 - j / STEPS) ** 3):.{dec}f}'.replace('.', ',') for j in range(STEPS + 1)]


def main(src, dst):
    zemin()
    prs = Presentation(src)
    lst = prs.slides._sldIdLst
    old = next(i for i, q in enumerate(prs.slides) if any(z.has_text_frame and z.text_frame.text == 'Neler mi başardık?' for z in q.shapes))
    s = prs.slides.add_slide(prs.slides[old].slide_layout)
    new = lst[-1]; lst.remove(new); lst.insert(old, new)
    gone = lst[old + 1]; prs.part.drop_rel(gone.get(qn('r:id'))); lst.remove(gone)
    tl, n = TL(), len(ITEMS)

    # ---------- sahne
    pic(s, f'{AS}/zemin.jpg', 0, 0, SW, SH, name='Zemin')
    intro = [textbox(s, .7, 2.65 + .95 * k, SW - 1.4, .95, [[(t, {'i': k == 1})]], 50, font=SERIF, color=WHITE, align='c', anchor='m', name=f'Açılış {k + 1}')
             for k, t in enumerate(TITLE)]
    MX, MY, MW, MH, X, CW = .7, 1.5, 6.6, 3.7125, 7.85, 4.85
    SEG = (SW - 1.4 - .25 * (n - 1)) / n
    nav, scene = [], []
    for i, it in enumerate(ITEMS):                           # alttaki bölüm çizgileri: "sayfalar"
        x = MX + i * (SEG + .25)
        nm = it[0].replace(' 140th Year Edition', '')
        nav.append((rect(s, x, 6.3, SEG, .012, WHITE, alpha=35, name=f'Bölüm çizgisi {i + 1}'),
                    textbox(s, x, 6.42, SEG, .3, [[(f'0{i + 1}  {nm}', {'alpha': 55})]], 11, font=SANS_R, color=WHITE, name=f'Bölüm {i + 1}'),
                    rect(s, x, 6.29, SEG, .03, WHITE, name=f'Bölüm ilerleme {i + 1}'),
                    textbox(s, x, 6.42, SEG, .3, [[(f'0{i + 1}  {nm}', {})]], 11, font=SANS_R, color=WHITE, name=f'Bölüm etkin {i + 1}')))
    for i, (nm, hd, ds, f, dur, kp) in enumerate(ITEMS):
        w = 5.4 if f == 'en_yakit.jpg' else MW               # küçük kaynak: büyütüp bulanıklaştırma
        h = w * 333 / 500 if f == 'en_yakit.jpg' else MH
        m = media(prs, s, f, dur, MX + (MW - w) / 2, MY + (MH - h) / 2, w, h, f'Sahne medya {i + 1}')
        tx = [textbox(s, X, 1.5, CW, .3, [[(f'0{i + 1}', {'alpha': 70}), ('   ' + nm, {})]], 13, font=SANS_R, color=WHITE, name=f'Sahne ad {i + 1}'),
              textbox(s, X, 1.86, CW, 1.05, [[(hd, {'i': True})]], 30, font=SERIF, color=WHITE, line=.95, name=f'Sahne başlık {i + 1}'),
              textbox(s, X, 3.0, CW, 1.05, [[(ds, {})]], 15, font=SANS, color=WHITE, line=1.08, name=f'Sahne açıklama {i + 1}')]
        ln = rect(s, X, 4.02, CW, .012, WHITE, alpha=55, name=f'Sahne çizgi {i + 1}')
        ks, kw = [], CW / max(2, len(kp))
        for j, k in enumerate(kp):
            big, sm = (38, 20) if len(kp) == 3 else (50, 26) if len(kp) == 2 else (54, 26)
            seq = [textbox(s, X + j * kw, 4.2, kw + (0 if j < len(kp) - 1 else .4), .8, [[(v, {}), (' ' + k[3] if k[3] else '', {'size': sm})]], big, font=SERIF, color=WHITE,
                           anchor='b', name=f'Sahne KPI {i + 1}.{j + 1} {q}') for q, v in enumerate(kpi_frames(k))]
            ks.append((seq, textbox(s, X + j * kw, 5.06, kw, .3, [[(k[4], {})]], 12, font=SANS_R, color=WHITE, name=f'Sahne KPI etiket {i + 1}.{j + 1}')))
        scene.append((m, tx, ln, ks))

    # ---------- özet (slaytın durağan hâli)
    gz = pic(s, f'{AS}/zemin.jpg', 0, 0, SW, SH, name='Özet zemini')
    ot = textbox(s, .55, .5, SW - 1.1, 1.1, [[(TITLE[0], {})], [(TITLE[1], {'i': True})]], 32, font=SERIF, color=WHITE, line=.95, name='Başlık')
    CWD, GAP = 2.25, (SW - 1.1 - 5 * 2.25) / 4
    cols = []
    for i, (nm, hd, ds, f, dur, kp) in enumerate(ITEMS):
        x = .55 + i * (CWD + GAP)
        m = media(prs, s, f, dur, x, 1.95, CWD, CWD * 9 / 16, f'Görsel {i + 1}: {nm}')
        a = [textbox(s, x, 3.4, CWD, .5, [[(f'0{i + 1}  ', {'alpha': 70}), (nm.split(' 140th')[0], {})]] + ([[('140th' + nm.split(' 140th')[1], {})]] if ' 140th' in nm else []), 11.5, font=SANS_R, color=WHITE, name=f'Proje {i + 1}'),
             textbox(s, x, 3.86, CWD, .6, [[(hd, {'i': True})]], 16, font=SERIF, color=WHITE, line=.95, name=f'Proje başlık {i + 1}'),
             textbox(s, x, 4.68, CWD, 1.0, [[(ds, {})]], 10.5, font=SANS, color=SOFT, line=1.05, name=f'Proje açıklama {i + 1}')]
        ln = rect(s, x, 5.72, CWD, .012, WHITE, alpha=55, name=f'Çizgi {i + 1}')
        for j, k in enumerate(kp):
            a.append(textbox(s, x, 5.82 + .42 * j, 1.45, .4, [[(kpi_frames(k)[-1], {}), (' ' + k[3] if k[3] else '', {'size': 14})]], 25, font=SERIF, color=WHITE, anchor='m', name=f'KPI {i + 1}.{j + 1}'))
            a.append(textbox(s, x + 1.05, 5.82 + .42 * j, CWD - 1.05, .4, [[(k[4], {})]], 10, font=SANS_R, color=SOFT, align='r', anchor='m', name=f'KPI etiket {i + 1}.{j + 1}'))
        cols.append((m, a, ln))

    # ---------- animasyon
    side = lambda u: .3 * (1 - out3(u))
    rise = lambda u: .16 * (1 - out3(u))
    for k, t in enumerate(intro):
        tl.fx(t.shape_id, 400 + 700 * k, 1000, text=True, fade=800, y=rise)
        tl.leave(t.shape_id, INTRO - 450, 450, text=True)
    for k, (b, t, _, _) in enumerate(nav):
        tl.wipe_in(b.shape_id, INTRO + 60 * k, 600, 'left'); tl.fade_in(t.shape_id, INTRO + 60 * k, 600, text=True)
    T = INTRO
    for i, ((m, tx, ln, ks), it) in enumerate(zip(scene, ITEMS)):
        end = T + HOLD[i]
        tl.fade_in(m.shape_id, T, 700)
        if it[4]:
            tl.play_video(m.shape_id, it[4], delay=T); tl.video_loop.append(m.shape_id)
        for q, t in enumerate(tx):
            tl.fx(t.shape_id, T + 200 + 130 * q, 850, text=True, fade=600, x=side)
        tl.wipe_in(ln.shape_id, T + 650, 700, 'left')
        tl.wipe_in(nav[i][2].shape_id, T, HOLD[i] - 200, 'left'); tl.fade_in(nav[i][3].shape_id, T, 500, text=True)
        out = [m.shape_id], [t.shape_id for t in tx]
        for j, (seq, lb) in enumerate(ks):
            t0, c = T + 900 + 250 * j, len(seq)
            tl.fx(lb.shape_id, t0, 700, text=True, fade=600, x=side); out[1].append(lb.shape_id)
            at = [t0 + round(1500 * q / max(1, c - 1)) for q in range(c)]
            for q, tb in enumerate(seq):
                if c == 1:
                    tl.fx(tb.shape_id, t0, 700, text=True, fade=500, w=lambda u: 1 + .12 * (1 - out3(u)))
                elif q == 0:
                    tl.fade_in(tb.shape_id, at[0], 60, text=True)
                else:
                    tl.fx(tb.shape_id, at[q], 40, text=True, y=lambda u: 0)
                if q < c - 1:
                    tl.disappear(tb.shape_id, at[q + 1], text=True)
            out[1].append(seq[-1].shape_id)
        for o in out[1]:
            tl.leave(o, end - 350, 350, text=True)
        tl.leave(ln.shape_id, end - 350, 350); tl.leave(m.shape_id, end - 350, 450)
        if it[4]:
            stop(tl, m.shape_id, end + 120)
        if i < n - 1:
            tl.leave(nav[i][3].shape_id, end - 200, 350, text=True)
        T = end
    tl.fade_in(gz.shape_id, T, 700)
    tl.fx(ot.shape_id, T + 350, 900, text=True, fade=700, y=rise)
    for i, ((m, a, ln), it) in enumerate(zip(cols, ITEMS)):
        t = T + 650 + 170 * i
        tl.fade_in(m.shape_id, t, 700)
        if it[4]:
            tl.play_video(m.shape_id, it[4], delay=t); tl.video_loop.append(m.shape_id)
        tl.wipe_in(ln.shape_id, t + 350, 600, 'left')
        for q, b in enumerate(a):
            tl.fx(b.shape_id, t + 120 + 50 * q, 800, text=True, fade=600, y=rise)
    end = T + 650 + 170 * n + 1200
    finish(s, tl, 'fade', notes=(f'Kendiliğinden akar, tıklama gerekmez. Başlıktan sonra beş proje sırayla büyük sahnede oynar (her biri 6-8 saniye), '
                                 f'ardından beşi bir arada özetlenir (yaklaşık {end / 1000:.0f}. saniye). Videolar sessiz döner.'))
    prs.save(dst)
    print('özet', T, 'son', end)


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
