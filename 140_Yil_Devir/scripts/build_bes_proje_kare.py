"""'Neler başardık' beş proje, kare görselli sürüm: kullanıcının kendi destesinde kullandığı düzen ve kendi yazı düzeltmeleri. Tek slaytlık dosya üretir.
C 200 görselinde "140 Years of Innovation" logosu tam görünür (p2_image6.jpeg'den yeni kare kadraj, araç kesilmez).
Kullanım: python build_bes_proje_kare.py kaynak.pptx cikti.pptx   (kaynak: 140_Yil_Inovasyon.pptx)"""
import sys, os
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
from PIL import Image
from pptx import Presentation
from pptx.oxml.ns import qn
import build_basari as B
from build_basari import *
import hizlandir
AS = os.path.join(HERE, '..', 'assets', 'basari')
ITEMS = [list(q) for q in B.ITEMS]
ITEMS[2][5] = [(a, v, d, 'K' if v == 410 else u, e) for a, v, d, u, e in ITEMS[2][5]]
ITEMS[3][0] = 'C 200 4MATIC'
ITEMS[3][5] = [('140.', None, 0, 'Yıl', 'Özel Serisi')]


def tek_sayfa(prs, s):
    """Beş proje aynı anda çıkar ve oynar; arkada ağır ağır kayan araç kolajı."""
    tl = TL()
    bg = pic(s, f'{AS}/fon_kolaj.jpg', 0, -.17, SW + .6, (SW + .6) * 9 / 16, name='Fon kolaj')   # 2. slayttaki araç kolajı, koyu
    ot = textbox(s, .55, .42, SW - 1.1, 1.05, [[(TITLE[0], {})], [(TITLE[1], {'i': True})]], 30, font=SERIF, color=WHITE, line=.95, name='Başlık')
    W, GAP = 2.3, (SW - 1.1 - 5 * 2.3) / 4
    KARE = ['kare_kamp', 'kare_glc', 'kare_melis', 'kare_c200_logo.jpg', 'kare_en_yakit.jpg']
    cols = []
    for i, (nm, hd, ds, _, dur, kp) in enumerate(ITEMS):
        x = .55 + i * (W + GAP)
        m = media(prs, s, KARE[i], dur, x, 1.62, W, W, f'Görsel {i + 1}: {nm}', AS)
        a = [textbox(s, x, 4.04, W, .25, [[(f'0{i + 1}  ', {'alpha': 75}), (nm, {})]], 11.5, font=SANS_R, color=WHITE, name=f'Proje {i + 1}'),
             textbox(s, x, 4.32, W, .6, [[(hd, {'i': True})]], 16, font=SERIF, color=WHITE, line=.95, name=f'Proje başlık {i + 1}'),
             textbox(s, x, 5.08, W, .8, [[(ds, {})]], 10.5, font=SANS, color=WHITE, line=1.0, name=f'Proje açıklama {i + 1}')]
        ln = rect(s, x, 5.93, W, .012, WHITE, alpha=60, name=f'Çizgi {i + 1}')
        ks = []
        for j, k in enumerate(kp):
            y = 5.97 + .41 * j; fr = kpi_frames(k)
            ks.append([textbox(s, x, y + (0 if q == len(fr) - 1 else PARK), 1.45, .4, [[(v, {}), (' ' + k[3] if k[3] else '', {'size': 14})]], 25, font=SERIF, color=WHITE, anchor='m',
                               name=f'KPI {i + 1}.{j + 1} {q}') for q, v in enumerate(fr)])
            a.append(textbox(s, x + 1.05, y, W - 1.05, .4, [[(k[4], {})]], 10, font=SANS_R, color=WHITE, align='r', anchor='m', name=f'KPI etiket {i + 1}.{j + 1}'))
        cols.append((m, a, ln, ks))
    tl.move(bg.shape_id, 0, 16000, -.04, 0, loop=True, autorev=True, accel=40000, decel=40000)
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
    finish(s, tl, 'fade', notes='Tıklama gerekmez: beş proje aynı anda çıkar, videolar sessiz döner, rakamlar birlikte sayar.')


def main(src, dst):
    Image.open(f'{HERE}/../assets/deck/p2_image6.jpeg').convert('RGB').crop((328, 110, 884, 666)).save(f'{AS}/kare_c200_logo.jpg', quality=95)
    prs = Presentation(src); lst = prs.slides._sldIdLst
    s = prs.slides.add_slide(prs.slides[1].slide_layout); tek_sayfa(prs, s)
    for el in list(lst)[:-1]:
        prs.part.drop_rel(el.get(qn('r:id'))); lst.remove(el)
    prs.save(dst); hizlandir.main(dst, dst)


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
