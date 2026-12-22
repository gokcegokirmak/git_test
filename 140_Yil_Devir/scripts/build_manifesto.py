"""2. slayt: manifesto + Carl Benz sözü -> tıklama -> söz çekilir, 'Peki her şey nasıl başladı?' gelir, kolaj 3. slaydın zeminine kararır.
Kullanım: python build_manifesto.py kaynak.pptx cikti.pptx   (kaynak: build_2026.py çıktısı)"""
import sys, os
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
from lxml import etree
from pptx import Presentation
from pptx.util import Inches
from common import pic, SW, SH
from build_inovasyon import TL, IMG, out3, io
P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
DOWN = .35          # soru + manifesto ekranda ortalansın diye blok kayması
LIFT = .75          # söz, düzenleme görünümünde sorunun altında durur; oynarken bu kadar yukarıda belirir
PARK = 8.0          # kararma zemini oynatılana kadar slaydın altında bekler


def main(src, dst):
    prs = Presentation(src)
    s = prs.slides[1]
    by = {x.name: x for x in s.shapes}
    ust, m1, m2, cizgi, soz, imza = (by[n] for n in ('TextBox 4', 'Manifesto 1', 'Manifesto 2', 'Connector 7', 'Alıntı', 'TextBox 9'))
    for x in (ust, m1, m2, cizgi, soz, imza):
        x.top += Inches(DOWN)
    r = m2.text_frame.paragraphs[0].runs
    r[0].text, r[1].text = 'Peki her şey ', 'nasıl başladı?'
    zemin = pic(s, f'{IMG}/zemin.jpg', 0, PARK, SW, SH, name='Kararma zemini')
    ust._element.addprevious(zemin._element)

    tl = TL()
    tl.move(by['Kolaj'].shape_id, 0, 22000, -.12, 0, loop=True, autorev=True, accel=40000, decel=40000)
    tl.fade_in(ust.shape_id, 400, 900, text=True)
    tl.fade_up(m1.shape_id, 700, 1200, .03, text=True)
    for x, d, t in ((cizgi, 2100, False), (soz, 2400, True), (imza, 2800, True)):
        tl.fx(x.shape_id, d, 1100, text=t, fade=1100, y=lambda u: -LIFT + .1 * (1 - out3(u)))
    tl.click()
    for x, t in ((soz, True), (imza, True), (cizgi, False)):
        tl.leave(x.shape_id, 0, 600, text=t, y=lambda u: -LIFT - .12 * io(u))
    tl.fade_up(m2.shape_id, 550, 1200, .03, text=True)
    tl.fx(zemin.shape_id, 1500, 2600, fade=2600, y=lambda u: -PARK)
    old = s._element.find(P + 'timing')
    old.getparent().replace(old, etree.fromstring(tl.xml()))
    s.notes_slide.notes_text_frame.text = (
        'Manifesto ve Carl Benz’in sözü kendiliğinden gelir. Tıklayınca söz çekilir, yerine “Peki her şey nasıl başladı?” gelir ve '
        'fotoğraflar yavaşça kararır. Bir sonraki tıklama aynı zeminde 1886’yı açar.')
    prs.save(dst)


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
