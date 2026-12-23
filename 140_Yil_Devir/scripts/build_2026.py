"""4. slayt: 2026 -> 'Şimdi sıra bizde.' -> mesaj; alttaki zaman çizgisi ve araçlar kalır, hızı SPEED ile ayarlanır.
Kullanım: python build_2026.py kaynak.pptx cikti.pptx   (kaynak: build_inovasyon.py çıktısı)"""
import sys, os
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn
from common import textbox, pic, SERIF, SANS, SANS_R, SW, SH
from build_inovasyon import TL, big_year, IMG, BIG_CY
P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
_B = {'b': True, 'font': SANS_R}
MESAJ = [[('Bu tarihi yılı, ', {}), ('360 derece', _B), (' kurguladığımız kapsamlı iletişim çalışmalarımızla', {})],
         [('1000 paydaşımızla', _B), (' birlikte anlatmayı başardık!', {})]]
SHRINK, SHRINK_D = 800, 1100                      # 2026 büyük açılır, sonra küçülüp yerine oturur
SMALL, SMALL_CY = .50, 1.65                        # oturduğu boy (büyüğe oranı) ve yüksekliği
OPEN, LINE, GO, SPEED = 1800, 2600, 3500, .75      # başlık, çizginin gelişi, aracın kalkışı, süre katsayısı (1 = ilk hız, küçük = hızlı)


def main(src, dst):
    prs = Presentation(src)
    s = prs.slides[3]
    by = {x.name: x for x in s.shapes}
    assert 'Paragraf 1' in by and 'Not 1886' in by, 'beklenen slayt değil'
    timing = s._element.find(P + 'timing')
    main_grp = [c for c in timing.iter(P + 'cTn') if c.get('id') == '4'][0].find(P + 'childTnLst')
    bld = timing.find(P + 'bldLst')
    # 1) eski logo, ayraç, paragraflar ve 1886 patent notu çıkar
    gone = set()
    for nm in ('140 logo', 'Connector 5', 'Paragraf 1', 'Paragraf 2', 'Not 1886'):
        gone.add(str(by[nm].shape_id)); by[nm]._element.getparent().remove(by[nm]._element)
    for par in list(main_grp):
        if next(par.iter(P + 'spTgt')).get('spid') in gone:
            main_grp.remove(par)
    for b in list(bld):
        if b.get('spid') in gone:
            bld.remove(b)
    # 2) zaman çizgisi: yolculuk yeni akışa ötelenir ve SPEED ile hızlanır/yavaşlar (kendi içindeki eşzamanlılık aynı kalır)
    cars = {str(x.shape_id) for x in s.shapes if x.name.startswith('Araç')}
    for par in main_grp:
        c = par[0]; sp = next(c.iter(P + 'spTgt')).get('spid')
        if int(sp) < 1009:
            continue
        cond = c.find(P + 'stCondLst')[0]; d = int(cond.get('delay'))
        if sp in cars or d >= 2500:
            cond.set('delay', str(round(GO + (d - 1700) * SPEED)))
            if sp in cars or by['Zaman çizgisi (aydınlık)'].shape_id == int(sp):
                for k in c.iter(P + 'cTn'):
                    if k is not c and k.get('dur') and int(k.get('dur')) > 1:
                        k.set('dur', str(round(int(k.get('dur')) * SPEED)))
                    for q in (k.findall(P + 'stCondLst/' + P + 'cond') if k is not c else []):
                        if int(q.get('delay')) > 1:
                            q.set('delay', str(round(int(q.get('delay')) * SPEED)))
        else:
            cond.set('delay', str(LINE + d - 1100))
    # 3) yeni içerik: önceki slaydın zemini ve aynı 2026
    thread = by['!!thread']._element
    zemin = pic(s, f'{IMG}/zemin.jpg', 0, 0, SW, SH, name='Açılış zemini')
    thread.addprevious(zemin._element)
    big = big_year(s, '2026')
    h = textbox(s, 1.5, 2.62, SW - 3, .9, [[('Şimdi sıra ', {}), ('bizde.', {'i': True})]], 48, font=SERIF, align='c', anchor='m', name='Şimdi sıra bizde')
    m = textbox(s, 1.4, 3.8, SW - 2.8, .9, MESAJ, 20, font=SANS, align='c', line=1.2, name='Mesaj')
    tl = TL()
    tl.move(big.shape_id, SHRINK, SHRINK_D, 0, (SMALL_CY - BIG_CY) / SH, text=True, accel=35000, decel=65000)
    tl.scale(big.shape_id, SHRINK, SHRINK_D, SMALL * 100, text=True, accel=35000, decel=65000)
    tl.fade_out(zemin.shape_id, SHRINK, 1700)
    tl.fade_up(h.shape_id, OPEN, 900, .03, text=True)
    tl.fade_up(m.shape_id, OPEN + 1100, 900, .02, text=True)
    new = etree.fromstring(tl.xml())
    # kelime kelime geliş
    for c in new.iter(P + 'cTn'):
        if c.get('presetClass') == 'entr' and next(c.iter(P + 'spTgt')).get('spid') in (str(h.shape_id), str(m.shape_id)):
            pct = '22000' if next(c.iter(P + 'spTgt')).get('spid') == str(h.shape_id) else '9000'
            it = etree.Element(P + 'iterate'); it.set('type', 'wd'); etree.SubElement(it, P + 'tmPct').set('val', pct)
            c.find(P + 'stCondLst').addnext(it)
    ng = [c for c in new.iter(P + 'cTn') if c.get('id') == '4'][0].find(P + 'childTnLst')
    for par in reversed(list(ng)):
        main_grp.insert(0, par)
    for b in list(new.find(P + 'bldLst')):
        bld.append(b)
    for k, c in enumerate(timing.iter(P + 'cTn'), 1):
        c.set('id', str(k))
    end = max(int(p_[0].find(P + 'stCondLst')[0].get('delay')) for p_ in main_grp)
    s.notes_slide.notes_text_frame.text = (
        'Kendiliğinden akar. Önceki slaydın büyük 2026’sıyla başlar, 2026 küçülüp yerine oturur; “Şimdi sıra bizde.” ve mesaj kelime kelime gelir. '
        f'Araçlar yaklaşık {GO / 1000:.0f}. saniyede yola çıkar, 1886’dan 2026’ya bayrak yarışı gibi devreder (≈{end / 1000 + .5:.0f} sn).')
    prs.save(dst)
    print('son efekt', end)


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
