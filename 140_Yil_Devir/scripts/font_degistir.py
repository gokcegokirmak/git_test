"""Son desteyi (kullanıcının kısa versiyonu) kurumsal fontlardan Times New Roman + Arial'a çevirir (ikisi de Windows ve Mac'te standart). Yalnız slayt XML'indeki yazılar ve tema fontu değişir;
animasyon, görsel ve videolar aynen kalır. Kurumsal başlık fontu daha dar olduğu için Times'ın harf aralığı puntoyla orantılı sıkılır.
Kullanım: python font_degistir.py kaynak.pptx cikti.pptx"""
import copy, re, sys, zipfile
from lxml import etree
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'; P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
FONT = {'MB Corpo A Title Cond Office': 'Times New Roman', 'MB Corpo S Text Office': 'Arial', 'MB Corpo S Text Office Light': 'Arial'}
I = 914400


def yaz(ext, off, x=None, y=None, w=None, h=None):
    for e, k, v in ((off, 'x', x), (off, 'y', y), (ext, 'cx', w), (ext, 'cy', h)):
        if v is not None: e.set(k, str(round(v * I)))


def bol(tx, once):
    """Tek satırlık yazıyı verilen sözcükten önce iki satıra böler (kendi biçimiyle)."""
    r = next(q for q in tx.iter(A + 'r') if once in q.find(A + 't').text)
    t = r.find(A + 't'); k = t.text.index(once); r2 = copy.deepcopy(r)
    t.text, r2.find(A + 't').text = t.text[:k].rstrip(), t.text[k:]
    br = etree.Element(A + 'br'); br.append(copy.deepcopy(r.find(A + 'rPr')))
    r.addnext(br); br.addnext(r2)


def duzenle(n, r):
    for l in r.iter(A + 'latin', A + 'ea', A + 'cs', A + 'sym'):
        l.set('typeface', FONT.get(l.get('typeface'), l.get('typeface')))
    for sp in r.iter(P + 'sp', P + 'pic'):
        c = sp.find(f'.//{P}cNvPr'); ad = c.get('name'); xf = sp.find(f'{P}spPr/{A}xfrm')
        if xf is None:
            continue
        ext, off, tx = xf.find(A + 'ext'), xf.find(A + 'off'), sp.find(P + 'txBody')
        X, Y, W, H = (int(e.get(k)) / I for e, k in ((off, 'x'), (off, 'y'), (ext, 'cx'), (ext, 'cy')))
        t = ''.join(q.text or '' for q in tx.iter(A + 't')) if tx is not None else ''
        pr = list(tx.iter(A + 'rPr', A + 'endParaRPr')) if tx is not None else []
        punto = lambda s: [q.set('sz', str(round(s * 100))) for q in pr]
        if n in (2, 3, 4, 6) and pr and pr[0].get('sz') == '1000':
            punto(12)
        if n == 3:                                   # görseller biraz küçülür, yazıya yer açılır
            ust = Y < 3.8
            if ad.endswith('görsel') or 'şeridi' in ad:
                yaz(ext, off, X + W * .06, 2.64 if ust else 6.1, W * .88, H * .88)
            elif ad == 'Üst etiket':
                yaz(ext, off, y=.28)
            elif ad.endswith(' yıl'):
                punto(40); yaz(ext, off, y=.54 if ust else 3.98)
            elif ad.endswith(' başlık'):
                punto(16); yaz(ext, off, y=1.1 if ust else 4.56, h=1.5)
                for br in list(tx.iter(A + 'br')):   # cümle içindeki elle konmuş satır sonu
                    p, k = br.getparent(), list(br.getparent()).index(br)
                    q = [q for q in p[:k] if q.tag == A + 'r'][-1].find(A + 't')
                    q.text = q.text.rstrip() + ' '; p.remove(br)
        if n == 4 and abs(W - 3.95) < .02:
            punto(20)
            if t.startswith('Çalışan'): yaz(ext, off, w=4.65)
            if '%14' in t: bol(tx, 'En Yakıt'); yaz(ext, off, y=Y + H / 2 - .28, w=4.04, h=.56)
            if 'Özel Seri' in t:                     # iki satır: '140. Yıla Özel Seri:' / 'C 200 4MATIC 140th Edition'
                yaz(ext, off, w=4.04)
                a, b = [[q for q in g.iter(A + 't')] for g in tx.findall(A + 'p')][:2]
                ust, alt = ''.join(q.text for q in a).split('Seri:'); b[0].text = alt.strip() + ' ' + b[0].text.lstrip()
                a[0].text = ust + 'Seri:'
                for q in a[1:]: q.text = ''
        if n == 5:
            if ad == 'Başlık': yaz(ext, off, y=.36)
            elif ad.startswith('Kart '): yaz(ext, off, y=1.3, h=5.87)
            elif ad.startswith('Görsel '): yaz(ext, off, y=1.3)
            elif ad.startswith('Proje başlık'): punto(22); yaz(ext, off, y=3.92, h=.76)
            elif ad.startswith('Proje açıklama'): punto(12.5); yaz(ext, off, y=4.79, h=1)
            elif ad.startswith('Proje '): punto(14); yaz(ext, off, y=3.59, h=.3)
            elif ad.startswith('KPI etiket 3'): punto(10); yaz(ext, off, y=6.58)
            elif ad.startswith('KPI etiket'): punto(12); yaz(ext, off, y=6.58)

    for q in r.iter(A + 'rPr'):                      # başlık fontu: harf aralığı sıkı (büyük puntoda %3, küçükte %1,5)
        l = q.find(A + 'latin')
        if l is not None and l.get('typeface') == 'Times New Roman' and not q.get('spc'):
            s = int(q.get('sz') or 1800); q.set('spc', str(-round(s * (.03 if s >= 2600 else .015))))


def main(src, dst):
    zi = zipfile.ZipFile(src)
    with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zo:
        for n in zi.infolist():
            d = zi.read(n); m = re.fullmatch(r'ppt/slides/slide(\d+)\.xml', n.filename)
            if m:
                r = etree.fromstring(d); duzenle(int(m[1]), r)
                d = etree.tostring(r, xml_declaration=True, encoding='UTF-8', standalone=True)
            elif n.filename == 'ppt/theme/theme1.xml':
                r = etree.fromstring(d)
                for k, f in (('majorFont', 'Times New Roman'), ('minorFont', 'Arial')):
                    r.find(f'.//{A}{k}/{A}latin').set('typeface', f)
                d = etree.tostring(r, xml_declaration=True, encoding='UTF-8', standalone=True)
            zo.writestr(copy.copy(n), d, compress_type=n.compress_type)


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
