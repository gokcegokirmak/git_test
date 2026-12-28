"""360° İletişim: iki alternatif slayt, arka arkaya. A: halka + kalemler + fotoğraflar. B: halka + kalemler, fotoğrafsız.
Tıklama yok, sayfa tek seferde (~1 sn) açılır; video, akan duvar ve halka hareketi sürer. Tarih yok.
Kullanım: python build360_entegre.py kaynak.pptx cikti.pptx"""
import sys, os, io, math, copy
from PIL import Image
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Pt
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from common import (textbox, rect, pic, I, RGBColor, SERIF, SW, SH, MSO_SHAPE)
from build_inovasyon import TL as ClickTL
AS = os.path.join(HERE, '..', 'assets')
CARDS, DECK = os.path.join(AS, '360_kartlar'), os.path.join(AS, 'deck')
CX0, CY0, R0 = 3.75, 4.45, 1.95         # halkanın kaynak destedeki yeri
TX = SW / 2
WHITE, INK = RGBColor(255, 255, 255), RGBColor(0x0B, 0x0D, 0x10)
# (ad, foto, A'daki kutu (x, y, w, h), yatay odak). Sıra kronolojik; halkanın tepesinden saat yönünde: ilk 8 sağda, son 8 solda aşağıdan yukarı
ITEMS = [
    ('S-Serisi\nDünya Prömiyeri', 'sclass.jpg', (9.35, 0.45, 1.75, 1.25), .5),
    ('Çalışanlarımıza Özel\n140. Yıl Kutlaması', 'sirket.jpg', (11.18, 0.45, 1.75, 1.25), .5),
    ('140. Yıl\nDoğu Ekspresi', 'dogu_gece.jpg', (10.33, 1.78, 2.6, 1.4), 1),
    ('140. Yıla Özel Seri:\nC 200 4MATIC\n140th Edition', 'c200_orta.jpg', (11.13, 5.89, 1.8, 1.15), .5),
    ('140. Yıla Özel %14\nEn Yakıt Şarj İndirimi', 'en_yakit.jpg', (10.33, 3.26, 1.2, 0.8), .5),
    ('140 Years.\n140 Places.', 'places.jpg', (10.33, 4.135, 1.2, 0.8), .5),
    ('İç İletişim', 'kule.jpg', (11.61, 3.26, 1.32, 2.55), .505),
    ('Klasik Araç\nSergileme', 'klasik_tam.jpg', (10.33, 5.01, 1.2, 0.8), .5),
    ('OneWeb / CRM', None, None, .95),                     # temsili
    ('The 140 Festival\nStuttgart', 'festival.jpg', (0.4, 5.44, 2.6, 1.6), .5),
    ('MB Müzesi\nStuttgart', 'muze_tam.jpg', (1.63, 4.26, 1.47, 1.1), .5),
    ('Kırmızı Çocuklar\nDerneği Bağışı', 'kirmizi_logo.png', (0.4, 4.26, 1.15, 1.1), .5),
    ('Dijital Kampanya\n& İş Birlikleri', None, None, .5),
    ('SEO & SEM', 'seo.jpg', (3.08, 5.44, 1.27, 1.6), .5),                                # temsili
    ('Sektörel\nMedya', 'sektorel_glc.jpg', (1.67, 3.03, 1.43, 1.15), .5),                    # gazete küpürü (GLC/GLB lansmanı, 508 px)
    ('Açıkhava', 'acikhava.jpg', (.4, 3.03, 1.19, 1.15), .5),
]
# Dijital Kampanya & İş Birlikleri: kampanyadaki üç ismin fotoğrafları (halkada ayrı kalem değiller)
EK_FOTO = [('Dijital iş birliği 1', 'isbirligi_1.jpg', (0.4, 1.75, 2.04, 1.2), .5),
           ('Dijital iş birliği 2', 'isbirligi_2.jpg', (2.52, 1.75, 1.83, 1.2), .5),
           ('Melis İşiten', 'isbirligi_melis.jpg', (8.95, 5.89, 2.1, 1.15), .5)]
N = len(ITEMS)
# halka yarıçapı, merkez y, yazıların uzak durduğu yarıçap, satır aralığı, yazı kutusu, punto, İLETİŞİM puntosu, duvar karartması (%)
DUZEN = {'A': dict(r=1.42, cy=4.2, rl=1.80, dy=.70, h=.44, pt=14, il=13, veil=70),
         'B': dict(r=1.95, cy=4.25, rl=2.5, dy=.74, h=.32, pt=18, il=17, veil=44)}
# A'da yer dar: yalnız bu uzun adlar iki satır kalır. B'de hepsi tek satır (kullanıcı: iki satırlılar paragraf gibi okunuyor)
IKI_SATIR = ('Çalışanlarımıza', '140. Yıla Özel', 'The 140 Festival', 'Kırmızı', 'Dijital')
SIL = ('Grup 0', 'Grup listesi', 'Grup no', 'Liste arkası', 'Connector')
# B'nin akan duvarı, soldan sağa. 1. ve 3. şerit sağa akar (açılışta listenin SONU görünür), 2. şerit sola akar (listenin BAŞI görünür)
DUVAR_B = [['+medya/2700-parca.png', 'f_kamp1', 'p2_image5', 'p2_image3', 'de_f_train', 'p2_image8', '+medya/turkiye-yollarinda.png', 'p2_image4', '+360_kartlar/en_yakit.jpg'],
           ['p2_image10', 'p2_image11', '+360_kartlar/kirmizi_logo.png', 'de_f_cube', '+medya/yuzde-20.png', 'f_muze_halit', 'p2_image13', 'p2_image7', 'tile_c200'],
           ['f_kamp2', 'f_canyon', 'de_f_road', '+medya/cok-iddiali.png', 'f_melis', 'p2_image14', '+medya/yildizi-parliyor.png', 'p2_image12']]
clamp = lambda v: max(0.0, min(1.0, v))


class TL(ClickTL):
    def effect(self, spid, start, dur, text=False, fx=None, fy=None, keys=(), filt=None, fdur=500, vis=True):
        """Tek giriş efekti: görünür yap + isteğe bağlı filtre + mutlak zamana bağlı konum eğrisi (inç)."""
        b = self._set(spid, 'visible') if vis else ''
        if filt:
            b += (f'<p:animEffect transition="in" filter="{filt}"><p:cBhvr><p:cTn id="{{ID}}" dur="{fdur}"/><p:tgtEl>'
                  f'<p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>')
        for ax, f, full in (('x', fx, SW), ('y', fy, SH)):
            if f is None:
                continue
            ks = sorted({start, start + dur, *(k for k in keys if start < k < start + dur)})
            tav = ''.join(f'<p:tav tm="{round((k - start) / dur * 100000)}"><p:val><p:strVal val="#ppt_{ax}'
                          f'{f(k) / full:+.5f}"/></p:val></p:tav>' for k in ks)
            b += (f'<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="{{ID}}" dur="{dur}" '
                  f'fill="hold"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_{ax}'
                  f'</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst>{tav}</p:tavLst></p:anim>')
        self._wrap(0, 'entr', 0, start, b, spid, text)


def kopya(prs, src):
    """Slaytı görselleriyle birlikte çoğaltır, hemen ardına koyar."""
    new = prs.slides.add_slide(src.slide_layout)
    for el in list(new.shapes._spTree)[2:]:
        new.shapes._spTree.remove(el)
    for el in list(src.shapes._spTree)[2:]:
        e = copy.deepcopy(el)
        for b in e.iter(qn('a:blip')):
            rid = b.get(qn('r:embed'))
            b.set(qn('r:embed'), new.part.relate_to(src.part.related_part(rid), src.part.rels[rid].reltype))
        new.shapes._spTree.append(e)
    new._element.append(copy.deepcopy(src._element.find(qn('p:transition'))))
    lst = prs.slides._sldIdLst
    k = [q for q in prs.slides].index(src); el = lst[-1]; lst.remove(el); lst.insert(k + 1, el)
    return new


def foto(s, name, photo, box, focus):
    x, y, w, h = box
    if photo == 'kirmizi_logo.png':                       # logo: beyaz kart, etrafında boşluk
        lg = Image.open(os.path.join(CARDS, photo)).convert('RGB')
        W = int(lg.width / .78); im = Image.new('RGB', (W, int(W * h / w)), 'white')
        im.paste(lg, ((W - lg.width) // 2, (im.height - lg.height) // 2))
    else:
        im = Image.open(os.path.join(CARDS, photo)).convert('RGB')
        W, H = im.size; ar = w / h
        cw, ch = (int(H * ar), H) if W / H > ar else (W, int(W / ar))
        x0, y0 = int((W - cw) * focus), (H - ch) // 2
        im = im.crop((x0, y0, x0 + cw, y0 + ch))
    buf = io.BytesIO(); im.save(buf, 'JPEG', quality=93); buf.seek(0)
    c = pic(s, buf, x, y, w, h, name='Foto ' + name.replace('\n', ' '))
    c._element.nvPicPr.cNvPr.set('descr', name.replace('\n', ' '))
    c.line.color.rgb = WHITE; c.line.width = Pt(.5)
    etree.SubElement(c.line._ln.find(qn('a:solidFill'))[0], qn('a:alpha')).set('val', '45000')
    return c


def duvar_b(s):
    """Fotoğrafsız seçeneğin duvarını yeniden dizer; '+' ile başlayanlar yeni eklenir (beyaz kâğıtlar yazıyı boğmasın diye kısılır)."""
    eski = [q for q in s.shapes if q.name.startswith('Duvar')]
    bul = {q.name[6:].rsplit('.', 1)[0]: q for q in eski}
    top, H, g = sorted({q.top for q in eski}), eski[0].height, I(.07)
    son = eski[-1]._element.getnext()
    for r, ad in enumerate(DUVAR_B):
        sira = []
        for a in ad:
            if a[0] != '+':
                sira.append(bul.pop(a)); continue
            im = Image.open(os.path.join(AS, a[1:])).convert('RGBA')
            z = Image.new('RGBA', im.size, 'white'); z.alpha_composite(im); im = z.convert('RGB')
            if 'kirmizi' in a:
                k = Image.new('RGB', (int(im.width * 1.3), int(im.height * 1.3)), 'white')
                k.paste(im, (int(im.width * .15), int(im.height * .15))); im = k
            if r == 0 and 'medya' in a:                   # üst şerit ekrandan 0,1 inç taşar: manşet kesilmesin
                k = Image.new('RGB', (im.width, int(im.height * 1.08)), 'white'); k.paste(im, (0, int(im.height * .07))); im = k
            if 'en_yakit' not in a:
                im = im.point(lambda v: int(v * .72))
            buf = io.BytesIO(); im.save(buf, 'JPEG', quality=93); buf.seek(0)
            q = pic(s, buf, 0, 0, H / 914400 * im.width / im.height, H / 914400, name='Duvar ' + os.path.basename(a))
            son.addprevious(q._element); sira.append(q)
        W = sum(q.width for q in sira) + g * (len(sira) - 1)
        x = 0 if r == 1 else I(SW) - W
        for q in sira:
            q.left, q.top = round(x), top[r]; x += q.width + g
    assert not bul, bul


def kur(s, tip):
    d = DUZEN[tip]; R, CY, k = d['r'], d['cy'], d['r'] / R0
    old = s._element.find(qn('p:timing'))
    if old is not None:
        s._element.remove(old)
    tl = TL()
    for sh in list(s.shapes):
        if sh.has_text_frame:
            for t in sh._element.iter(qn('a:t')):
                t.text = t.text.replace('İLETIŞIM', 'İLETİŞİM').replace('STRATEJISI', 'STRATEJİSİ')
        if sh.name.startswith(SIL) or sh.name in ('TextBox 35', 'TextBox 41', 'TextBox 47', 'TextBox 53'):
            sh._element.getparent().remove(sh._element)
        elif sh.name.startswith(('Halka', 'İç halka', 'Grup yayı')):      # merkeze taşı, yeni yarıçapa ölçekle
            w = sh.width * k
            sh.left, sh.top, sh.width, sh.height = round(I(TX) - w / 2), round(I(CY) - w / 2), round(w), round(w)
    by = {sh.name: sh for sh in s.shapes}
    by['360'].left, by['TextBox 31'].left = I(TX - 1.4), I(TX - 1.4)
    by['360'].top, by['TextBox 31'].top = I(CY - .66), I(CY + .27)
    for r in by['TextBox 31'].text_frame.paragraphs[0].runs:
        r.font.size = Pt(d['il']); r.font.color.rgb = WHITE

    # akan duvar
    if tip == 'B':
        duvar_b(s)
    rows = {}
    for sh in s.shapes:
        if sh.name.startswith('Duvar'):
            rows.setdefault(round(sh.top / 914400, 1), []).append(sh)
    for r, (_, lst) in enumerate(sorted(rows.items())):
        tot = (max(p.left + p.width for p in lst) - min(p.left for p in lst)) / 914400
        for p in lst:
            tl.move(p.shape_id, 0, 12000 if tip == 'A' else round((tot - SW) * 1000), (1 if r % 2 == 0 else -1) * (tot - SW) / SW, 0, loop=True, autorev=True, accel=25000, decel=25000)
    before = lambda ref, el: ref._element.addprevious(el._element)
    veil = rect(s, 0, 0, SW, SH, INK, alpha=d['veil'], name='Karartma 360')
    before(by['TextBox 24'], veil)
    vr = by['İç halka'].width / 914400 / 2
    mv = s.shapes.add_movie(os.path.join(DECK, 'bosphorus_daire.mp4'), I(TX - vr), I(CY - vr), I(2 * vr), I(2 * vr),
                            poster_frame_image=os.path.join(DECK, 'bosphorus_daire_poster.jpg'), mime_type='video/mp4')
    s._element.remove(s._element.find(qn('p:timing')))
    mv.name = 'Video (Boğaz)'
    mv._element.spPr.find(qn('a:prstGeom')).set('prst', 'ellipse')
    vv = rect(s, TX - vr, CY - vr, 2 * vr, 2 * vr, INK, alpha=58, shape=MSO_SHAPE.OVAL, name='Video perdesi')
    for q in (mv, vv):
        before(by['İç halka'], q)

    # ========== hepsi birden açılır
    tl.fade_in(by['TextBox 24'].shape_id, 0, 400, text=True)
    tl.fade_up(by['Başlık'].shape_id, 0, 500, .02, text=True)
    for q in (mv, vv, by['Halka zemin'], by['Halka taban'], by['Halka noktalı'], by['İç halka']):
        tl.fade_in(q.shape_id, 0, 400)
    tl.spin(by['Halka noktalı'].shape_id, 0, 60000)
    tl.play_video(mv.shape_id, 7567, delay=0)
    for g in range(4):
        tl.effect(by[f'Grup yayı 0{g + 1}'].shape_id, 0, 900, filt='wheel(1)', fdur=900)
    tl.fade_in(by['360'].shape_id, 150, 450, text=True)
    tl.fade_in(by['TextBox 31'].shape_id, 150, 450, text=True)
    out = lambda u: (1 - clamp((u - 150) / 650)) ** 3
    keys = [150 + 65 * i for i in range(1, 10)]
    h = d['h']
    halka_ustu = by['360']._element                       # kılavuzlar yazıların altında, halkanın üstünde
    for i, (name, photo, box, focus) in enumerate(ITEMS):
        sag = i < N // 2; row = i if sag else N - 1 - i
        dy = (row - 3.5) * d['dy']; sg = 1 if sag else -1
        yk = max(abs(dy) - h / 2, 0)                      # yazının halkaya en yakın kenarı dış halkanın dışında kalır
        x = max(math.sqrt(max(d['rl'] ** 2 - yk ** 2, 0)) + .12, .5)
        nx, ny = x / math.hypot(x, dy), dy / math.hypot(x, dy)
        dot = rect(s, TX + sg * R * nx - .04, CY + R * ny - .04, .08, .08, WHITE, shape=MSO_SHAPE.OVAL, name=f'Durak {i + 1:02d}')
        tl.fade_in(dot.shape_id, 250, 350)
        # noktadan yazıya ince kılavuz: her kalem ayrı okunur
        cn = s.shapes.add_connector(1, I(TX + sg * (R * nx + .04)), I(CY + R * ny), I(TX + sg * (x - .09)), I(CY + dy))
        cn.name = f'Kılavuz {i + 1:02d}'; cn.line.color.rgb = WHITE; cn.line.width = Pt(.75)
        etree.SubElement(cn.line._ln.find(qn('a:solidFill'))[0], qn('a:alpha')).set('val', '55000')
        halka_ustu.addprevious(cn._element)
        tl.fade_in(cn.shape_id, 350, 400)
        w = 2.3 if tip == 'A' else 3.95
        sat = name.split('\n') if tip == 'A' and name.startswith(IKI_SATIR) else [name.replace('\n', ' ')]
        if 'Seri:' in name and tip == 'B':
            sat = ['140. Yıla Özel Seri:', 'C 200 4MATIC 140th Edition']
        tb = textbox(s, TX + x if sag else TX - x - w, CY + dy - h / 2, w, h, [[(t, {})] for t in sat], d['pt'], font=SERIF, color=WHITE,
                     align='l' if sag else 'r', anchor='m', line=.92, name=f'Kalem {i + 1:02d}')
        tl.effect(tb.shape_id, 150, 650, text=True, filt='fade', fdur=450, keys=keys, fx=lambda u, a=sg * nx: -.3 * a * out(u), fy=lambda u, a=ny: -.3 * a * out(u))
    for name, photo, box, focus in ([q for q in ITEMS + EK_FOTO if q[1]] if tip == 'A' else []):
        p = foto(s, name, photo, box, focus)
        ax, ay = box[0] + box[2] / 2 - TX, box[1] + box[3] / 2 - CY; m = math.hypot(ax, ay)
        tl.effect(p.shape_id, 150, 650, filt='fade', fdur=400, keys=keys, fx=lambda u, a=ax / m: -.5 * a * out(u), fy=lambda u, a=ay / m: -.5 * a * out(u))
    s._element.find(qn('p:transition')).addnext(etree.fromstring(tl.xml()))
    s.notes_slide.notes_text_frame.text = (f'360° slaytı, seçenek {tip} ({"fotoğraflı" if tip == "A" else "fotoğrafsız"}). Tıklama yok; sayfa yaklaşık 1 saniyede bütünüyle açılır. '
                                           f'Halkanın çevresinde {N} çalışma vardır.')


def main(src, dst):
    prs = Presentation(src)
    a = prs.slides[3]
    b = kopya(prs, a)
    kur(a, 'A'); kur(b, 'B')
    prs.save(dst)
    print('kalem', N)


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
