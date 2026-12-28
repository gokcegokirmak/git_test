"""360° İletişim, liste düzeni: halka solda, dört grup listesi sağda. Tıklama yok; duvar, noktalı halka ve video sürekli hareket eder.
Tek slaytlık ayrı dosya üretir. Kullanım: python build360_liste.py main.pptx cikti.pptx"""
import sys, os
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn
from common import rect, I, SW, MSO_SHAPE
from build360_entegre import TL, INK, CX0 as CX, CY0 as CY, R0 as R, DECK
from hizlandir import TR
AD = {'140 Year Festival': 'The 140 Festival', 'Özel İndirimler': '140. Yıla Özel %14 En Yakıt Şarj İndirimi',
      'Şirket Etkinliği': 'Çalışanlarımıza Özel 140. Yıl Kutlaması'}                       # kullanıcının seçtiği adlar
CIKAN = ('Müşteri & Acente Etkinlikleri', 'Sanat İş Birliği')
SEQ = [('Connector 34', 'TextBox 35'), ('Connector 40', 'TextBox 41'), ('Connector 46', 'TextBox 47'), ('Connector 52', 'TextBox 53')]


def main(src, dst):
    prs = Presentation(src)
    s = prs.slides[3]
    lst = prs.slides._sldIdLst
    for k, el in enumerate(list(lst)):
        if k != 3:
            prs.part.drop_rel(el.get(qn('r:id'))); lst.remove(el)
    by = {q.name: q for q in s.shapes}
    s._element.remove(s._element.find(qn('p:timing')))
    kalan = dict.fromkeys([*AD, *CIKAN])
    for q in s.shapes:
        if not q.has_text_frame:
            continue
        for p in list(q.text_frame.paragraphs):
            t = p.text.strip()
            if t in CIKAN:
                p._p.getparent().remove(p._p); kalan.pop(t)
            elif t in AD:
                p.runs[0].text = AD[t]; kalan.pop(t)
                for r in p.runs[1:]:
                    r.text = ''
        for t in q._element.iter(qn('a:t')):
            t.text = t.text.replace('İLETIŞIM', 'İLETİŞİM').replace('STRATEJISI', 'STRATEJİSİ')
    assert not kalan, kalan
    ln = list(by['Grup 02']._element.iter(qn('a:t')))
    ln[0].text, ln[1].text = 'Marka Deneyimi &', 'Kurumsal Sosyal Sorumluluk'
    for g, (rule, num) in enumerate(SEQ, 1):
        by[num].top -= I(.17); by[f'Grup 0{g}'].top -= I(.17)
        by[rule].top = by[f'Grup listesi 0{g}'].top - I(.09)
        by[f'Grup 0{g}'].width = by[f'Grup listesi 0{g}'].width = I(3.28)

        for n in (rule, num, f'Grup 0{g}', f'Grup listesi 0{g}'):       # uzun ad yandaki sütuna değmesin
            by[n].left += I(-.2 if g % 2 else .13)

    tl, rows = TL(), {}
    for q in s.shapes:
        if q.name.startswith('Duvar'):
            rows.setdefault(round(q.top / 914400, 1), []).append(q)
    for r, (_, ps) in enumerate(sorted(rows.items())):
        tot = (max(p.left + p.width for p in ps) - min(p.left for p in ps)) / 914400
        for p in ps:
            tl.move(p.shape_id, 0, 12000, (1 if r % 2 == 0 else -1) * (tot - SW) / SW, 0, loop=True, autorev=True, accel=25000, decel=25000)
    vr = R - .42
    mv = s.shapes.add_movie(os.path.join(DECK, 'bosphorus_daire.mp4'), I(CX - vr), I(CY - vr), I(2 * vr), I(2 * vr),
                            poster_frame_image=os.path.join(DECK, 'bosphorus_daire_poster.jpg'), mime_type='video/mp4')
    s._element.remove(s._element.find(qn('p:timing')))
    mv.name = 'Video (Boğaz)'; mv._element.spPr.find(qn('a:prstGeom')).set('prst', 'ellipse')
    vv = rect(s, CX - vr, CY - vr, 2 * vr, 2 * vr, INK, alpha=52, shape=MSO_SHAPE.OVAL, name='Video perdesi')
    for q in (mv, vv):
        by['İç halka']._element.addprevious(q._element)

    # hepsi birden, ~1 sn
    tl.fade_in(by['TextBox 24'].shape_id, 0, 400, text=True)
    tl.fade_up(by['Başlık'].shape_id, 0, 500, .02, text=True)
    for q in (mv, vv, by['Halka zemin'], by['Halka taban'], by['Halka noktalı'], by['İç halka']):
        tl.fade_in(q.shape_id, 0, 400)
    tl.spin(by['Halka noktalı'].shape_id, 0, 60000)
    tl.play_video(mv.shape_id, 7567, delay=0)
    for n in ('360', 'TextBox 31'):
        tl.fade_in(by[n].shape_id, 150, 450, text=True)
    for g, (rule, num) in enumerate(SEQ, 1):
        tl.effect(by[f'Grup yayı 0{g}'].shape_id, 0, 900, filt='wheel(1)', fdur=900)
        tl.wipe_in(by[rule].shape_id, 250, 500, 'left')
        for n in (f'Grup no 0{g}', num, f'Grup 0{g}', f'Grup listesi 0{g}'):
            tl.fade_up(by[n].shape_id, 200, 550, .015, text=True)
    tr = s._element.find(qn('p:transition'))
    tr.addnext(etree.fromstring(tl.xml())); tr.getparent().replace(tr, etree.fromstring(TR))
    s.notes_slide.notes_text_frame.text = 'Tıklama yok: sayfa yaklaşık 1 saniyede bütünüyle açılır; arkadaki fotoğraflar, halka ve video hareket etmeye devam eder.'
    prs.save(dst)


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
