"""'Neler başardık' slaytları (eski 6. slaytın yerine üç slayt). Kullanım: python build_basari.py kaynak.pptx cikti.pptx
6: her tıklamada bir proje büyük sahnede. 7: beş proje tek sayfada. 8: yalnız ilk üç proje, üç eş kart. 7 ve 8 birbirinin alternatifi.
Fonlar ve kare videolar basari_medya.py ile üretilir."""
import sys, os
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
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
     'tile_kamp', 9000, [('', 28, 0, 'M', 'Toplam izlenme'), ('', 86.4, 1, 'M', 'Toplam gösterim')]),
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
STEPS, PARK = 20, 8.0      # sayaç adımı; ara kareler slaydın altında bekler


def media(prs, s, f, dur, x, y, w, h, name, vdir=DECK):
    if dur:
        m = s.shapes.add_movie(f'{vdir}/{f}.mp4', I(x), I(y), I(w), I(h), poster_frame_image=f'{vdir}/{f}_poster.jpg', mime_type='video/mp4')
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


def count(tl, seq, t0, dur=1500):
    """Ara kareler aşağıdan yerine alınır, son kare gerçek konumundadır."""
    c = len(seq); at = [round(t0 + dur * q / max(1, c - 1)) for q in range(c)]
    for q, tb in enumerate(seq):
        last = q == c - 1
        if last:
            tl.fx(tb.shape_id, at[q], 450, text=True, fade=400 if c == 1 else 0, y=lambda u: 0, w=lambda u: 1 + .08 * (1 - out3(u)))
        else:
            tl.fx(tb.shape_id, at[q], 40, text=True, y=lambda u: -PARK)
            tl.disappear(tb.shape_id, at[q + 1], text=True)


def drift(tl, spid, at):
    """Fon ağır ağır yaklaşır, uzaklaşır."""
    tl.scale(spid, at, 14000, 112, loop=True, autorev=True)


side = lambda u: .3 * (1 - out3(u))
rise = lambda u: .16 * (1 - out3(u))


def sahneler(prs, s):
    """Tıklamalı slayt: her tıklamada bir proje. Projeler üst üste durur (01 en üstte); öndeki çözülünce sıradaki görünür."""
    tl, n = TL(), len(ITEMS)
    MX, MY, MW, MH, X, CW = .7, 1.5, 6.6, 3.7125, 7.85, 4.85
    SEG = (SW - 1.4 - .25 * (n - 1)) / n
    scene = [None] * n
    for i in reversed(range(n)):
        nm, hd, ds, f, dur, kp = ITEMS[i]
        bg = pic(s, f'{AS}/fon_{i + 1}.jpg', 0, 0, SW, SH, name=f'Fon {i + 1}')
        w = 5.4 if f == 'en_yakit.jpg' else MW               # küçük kaynak: büyütüp bulanıklaştırma
        h = w * 333 / 500 if f == 'en_yakit.jpg' else MH
        m = media(prs, s, f, dur, MX + (MW - w) / 2, MY + (MH - h) / 2, w, h, f'Sahne medya {i + 1}')
        tx = [textbox(s, X, 1.5, CW, .3, [[(f'0{i + 1}', {'alpha': 75}), ('   ' + nm, {})]], 13, font=SANS_R, color=WHITE, name=f'Sahne ad {i + 1}'),
              textbox(s, X, 1.86, CW, 1.05, [[(hd, {'i': True})]], 30, font=SERIF, color=WHITE, line=.95, name=f'Sahne başlık {i + 1}'),
              textbox(s, X, 3.0, CW, 1.05, [[(ds, {})]], 15, font=SANS, color=WHITE, line=1.08, name=f'Sahne açıklama {i + 1}')]
        ln = rect(s, X, 4.02, CW, .012, WHITE, alpha=60, name=f'Sahne çizgi {i + 1}')
        ks, kw = [], CW / max(2, len(kp))
        for j, k in enumerate(kp):
            big, sm = (38, 20) if len(kp) == 3 else (50, 26) if len(kp) == 2 else (54, 26)
            fr = kpi_frames(k)
            seq = [textbox(s, X + j * kw, 4.2 + (0 if q == len(fr) - 1 else PARK), kw + (0 if j < len(kp) - 1 else .4), .8,
                           [[(v, {}), (' ' + k[3] if k[3] else '', {'size': sm})]], big, font=SERIF, color=WHITE, anchor='b', name=f'Sahne KPI {i + 1}.{j + 1} {q}') for q, v in enumerate(fr)]
            ks.append((seq, textbox(s, X + j * kw, 5.06, kw, .3, [[(k[4], {})]], 12, font=SANS_R, color=WHITE, name=f'Sahne KPI etiket {i + 1}.{j + 1}')))
        scene[i] = (bg, m, tx, ln, ks)
    nav = []
    for i, it in enumerate(ITEMS):
        x = MX + i * (SEG + .25); nm = it[0].replace(' 140th Year Edition', '')
        nav.append((rect(s, x, 6.3, SEG, .012, WHITE, alpha=40, name=f'Bölüm çizgisi {i + 1}'),
                    textbox(s, x, 6.42, SEG, .3, [[(f'0{i + 1}  {nm}', {'alpha': 65})]], 11, font=SANS_R, color=WHITE, name=f'Bölüm {i + 1}'),
                    rect(s, x, 6.285, SEG, .035, WHITE, name=f'Bölüm etkin çizgi {i + 1}'),
                    textbox(s, x, 6.42, SEG, .3, [[(f'0{i + 1}  {nm}', {})]], 11, font=SANS_R, color=WHITE, name=f'Bölüm etkin {i + 1}')))
    intro = [textbox(s, .7, 2.65 + .95 * k + PARK, SW - 1.4, .95, [[(t, {'i': k == 1})]], 50, font=SERIF, color=WHITE, align='c', anchor='m', name=f'Açılış {k + 1}')
             for k, t in enumerate(TITLE)]

    drift(tl, scene[0][0].shape_id, 0)
    for k, t in enumerate(intro):
        tl.fx(t.shape_id, 400 + 700 * k, 1000, text=True, fade=800, y=lambda u: -PARK + rise(u))
    for i, it in enumerate(ITEMS):
        bg, m, tx, ln, ks = scene[i]
        tl.click()
        if i == 0:
            for t in intro:
                tl.leave(t.shape_id, 0, 400, text=True, y=lambda u: -PARK)
            for k, (b, t, _, _) in enumerate(nav):
                tl.wipe_in(b.shape_id, 150 + 60 * k, 600, 'left'); tl.fade_in(t.shape_id, 150 + 60 * k, 600, text=True)
        else:
            pb, pm, pt, pl, pk = scene[i - 1]
            tl.leave(pb.shape_id, 0, 900); tl.leave(pm.shape_id, 0, 500); tl.leave(pl.shape_id, 0, 300)
            for t in pt + [q for sq, lb in pk for q in (sq[-1], lb)]:
                tl.leave(t.shape_id, 0, 300, text=True)
            if ITEMS[i - 1][4]:
                stop(tl, pm.shape_id, 600)
            tl.leave(nav[i - 1][2].shape_id, 0, 400); tl.leave(nav[i - 1][3].shape_id, 0, 400, text=True)
            drift(tl, bg.shape_id, 0)
        T = 350
        tl.fade_in(m.shape_id, T, 700)
        if it[4]:
            tl.play_video(m.shape_id, it[4], delay=T); tl.video_loop.append(m.shape_id)
        tl.wipe_in(nav[i][2].shape_id, T, 700, 'left'); tl.fade_in(nav[i][3].shape_id, T, 500, text=True)
        for q, t in enumerate(tx):
            tl.fx(t.shape_id, T + 150 + 130 * q, 850, text=True, fade=600, x=side)
        tl.wipe_in(ln.shape_id, T + 550, 700, 'left')
        for j, (seq, lb) in enumerate(ks):
            tl.fx(lb.shape_id, T + 750 + 200 * j, 700, text=True, fade=600, x=side)
            count(tl, seq, T + 750 + 200 * j)
    finish(s, tl, 'fade', notes='Başlık kendiliğinden gelir. Her tıklamada bir proje açılır (5 tıklama), videolar sessiz döner. Altıncı tıklama beş projenin bir arada olduğu slayta geçer.')


def kolaj_fon(tl, s):
    bg = pic(s, f'{AS}/fon_kolaj.jpg', 0, -.17, SW + .6, (SW + .6) * 9 / 16, name='Fon kolaj')   # 2. slayttaki araç kolajı, koyu
    tl.move(bg.shape_id, 0, 16000, -.04, 0, loop=True, autorev=True, accel=40000, decel=40000)


def kpi_satir(s, i, j, k, x, y, w, h, pt, birim, ad):
    """Sayacın kareleri; son kare yerinde, diğerleri slaydın altında."""
    fr = kpi_frames(k)
    return [textbox(s, x, y + (0 if q == len(fr) - 1 else PARK), w, h, [[(v, {}), (' ' + k[3] if k[3] else '', {'size': birim})]], pt, font=SERIF, color=WHITE, anchor='m',
                    name=f'{ad} {i + 1}.{j + 1} {q}') for q, v in enumerate(fr)]


def tek_sayfa(prs, s):
    """Beş proje aynı anda çıkar ve oynar. Tek satır başlık, 4:3 görseller; yazı blokları arasında belirgin boşluk."""
    tl, n = TL(), len(ITEMS)
    kolaj_fon(tl, s)
    MX, W = .55, 2.24
    GAP = (SW - 2 * MX - n * W) / (n - 1)
    ot = textbox(s, MX, .42, SW - 2 * MX, .6, [[(TITLE[0] + ' ', {}), (TITLE[1], {'i': True})]], 29, font=SERIF, color=WHITE, anchor='m', name='Başlık')
    KARE = ['dort_kamp', 'dort_glc', 'dort_melis', 'dort_c200.jpg', 'dort_en_yakit.jpg']
    cols = []
    for i, (nm, hd, ds, _, dur, kp) in enumerate(ITEMS):
        x = MX + i * (W + GAP)
        m = media(prs, s, KARE[i], dur, x, 1.28, W, W * .75, f'Görsel {i + 1}: {nm}', AS)
        a = [textbox(s, x, 3.17, W, .25, [[(nm.replace(' 140th Year Edition', ''), {})]], 11.5, font=SANS_R, color=WHITE, name=f'Proje {i + 1}'),
             textbox(s, x, 3.5, W, .62, [[(hd, {'i': True})]], 16, font=SERIF, color=WHITE, line=.98, name=f'Proje başlık {i + 1}'),
             textbox(s, x, 4.33, W, .95, [[(ds, {})]], 10.5, font=SANS, color=WHITE, line=1.1, name=f'Proje açıklama {i + 1}')]
        ln = rect(s, x, 5.5, W, .012, WHITE, alpha=60, name=f'Çizgi {i + 1}')
        ks = []
        for j, k in enumerate(kp):
            y = 5.62 + .47 * j
            ks.append(kpi_satir(s, i, j, k, x, y, 1.45, .44, 26, 14, 'KPI'))
            a.append(textbox(s, x + .8, y, W - .8, .44, [[(k[4], {})]], 10, font=SANS_R, color=WHITE, align='r', anchor='m', name=f'KPI etiket {i + 1}.{j + 1}'))
        cols.append((m, a, ln, ks))
    tl.fx(ot.shape_id, 300, 900, text=True, fade=700, y=rise)
    for (m, a, ln, ks), it in zip(cols, ITEMS):              # hepsi aynı anda
        tl.fade_in(m.shape_id, 700, 800)
        if it[4]:
            tl.play_video(m.shape_id, it[4], delay=700); tl.video_loop.append(m.shape_id)
        for q, b in enumerate(a):
            tl.fx(b.shape_id, 950 + 80 * min(q, 3), 900, text=True, fade=700, y=rise)
        tl.wipe_in(ln.shape_id, 1200, 800, 'left')
        for seq in ks:
            count(tl, seq, 1300, 1900)
    finish(s, tl, 'fade', notes='Alternatif 1, beş proje. Tıklama gerekmez: hepsi aynı anda çıkar, videolar sessiz döner, rakamlar birlikte sayar.')


def uc_proje(prs, s):
    """Yalnız ilk üç proje: üç eş kart. Her kart aynı sırada okunur (görsel, ad, başlık, açıklama, rakamlar) ve kendi çerçevesiyle ayrılır."""
    tl = TL()
    kolaj_fon(tl, s)
    W, GAP, Y0, H, P = 3.84, .32, 1.45, 5.6, .26
    MX = (SW - 3 * W - 2 * GAP) / 2; IH = W * 9 / 16
    ot = textbox(s, MX, .45, SW - 2 * MX, .7, [[(TITLE[0] + ' ', {}), (TITLE[1], {'i': True})]], 32, font=SERIF, color=WHITE, anchor='m', name='Başlık')
    for i, (nm, hd, ds, f, dur, kp) in enumerate(ITEMS[:3]):
        x = MX + i * (W + GAP); t0 = 600 + 200 * i; tx, tw = x + P, W - 2 * P
        kart = rect(s, x, Y0, W, H, RGBColor(0x0B, 0x0D, 0x10), alpha=72, name=f'Kart {i + 1}')
        kart.line.color.rgb = WHITE; kart.line.width = 9525
        etree.SubElement(kart.line._ln.find(qn('a:solidFill'))[0], qn('a:alpha')).set('val', '45000')
        m = media(prs, s, f, dur, x, Y0, W, IH, f'Görsel {i + 1}: {nm}')
        m.line.fill.background()
        y = Y0 + IH
        a = [textbox(s, tx, y + .2, tw, .26, [[(nm, {})]], 12.5, font=SANS_R, color=WHITE, name=f'Proje {i + 1}'),
             textbox(s, tx, y + .5, tw, .72, [[(hd, {'i': True})]], 21, font=SERIF, color=WHITE, line=.98, name=f'Proje başlık {i + 1}'),
             textbox(s, tx, y + 1.34, tw, .75, [[(ds, {})]], 11, font=SANS, color=WHITE, line=1.05, name=f'Proje açıklama {i + 1}')]
        ln = rect(s, tx, y + 2.26, tw, .012, WHITE, alpha=60, name=f'Çizgi {i + 1}')
        tl.fade_in(kart.shape_id, t0, 700); tl.fade_in(m.shape_id, t0, 700)
        tl.play_video(m.shape_id, dur, delay=t0); tl.video_loop.append(m.shape_id)
        tl.wipe_in(ln.shape_id, t0 + 400, 800, 'left')
        kw = tw / len(kp)
        for j, k in enumerate(kp):
            uc = len(kp) == 3
            seq = kpi_satir(s, i, j, k, tx + j * kw, y + 2.36, kw + (.2 if j == len(kp) - 1 else 0), .56, 28 if uc else 38, 14 if uc else 19, 'KPI')
            a.append(textbox(s, tx + j * kw, y + 2.94, kw + .05, .26, [[(k[4], {})]], 9.5 if uc else 10.5, font=SANS_R, color=WHITE, name=f'KPI etiket {i + 1}.{j + 1}'))
            count(tl, seq, t0 + 500, 1800)
        for q, t in enumerate(a):
            tl.fx(t.shape_id, t0 + 150 + 80 * min(q, 3), 900, text=True, fade=700, y=rise)
    tl.fx(ot.shape_id, 300, 900, text=True, fade=700, y=rise)
    finish(s, tl, 'fade', notes='Alternatif 2, ilk üç proje. Tıklama gerekmez: kartlar soldan sağa art arda açılır, videolar sessiz döner, rakamlar sayar.')


def main(src, dst):
    prs = Presentation(src)
    lst = prs.slides._sldIdLst
    old = next(i for i, q in enumerate(prs.slides) if any(z.has_text_frame and z.text_frame.text == 'Neler mi başardık?' for z in q.shapes))
    lay = prs.slides[old].slide_layout
    for k, f in enumerate((sahneler, tek_sayfa, uc_proje)):
        s = prs.slides.add_slide(lay); f(prs, s)
        new = lst[-1]; lst.remove(new); lst.insert(old + k, new)
    gone = lst[old + 3]; prs.part.drop_rel(gone.get(qn('r:id'))); lst.remove(gone)
    prs.save(dst)


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
