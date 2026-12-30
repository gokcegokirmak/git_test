"""Son desteyi (kullanıcının kısa versiyonu) kurumsal fontlardan Times New Roman + Arial'a çevirir (ikisi de Windows ve Mac'te standart). Yalnız slayt XML'indeki yazılar ve tema fontu değişir;
animasyon, görsel ve videolar aynen kalır. Kurumsal başlık fontu daha dar olduğu için Times'ın harf aralığı puntoyla orantılı sıkılır.
Kullanım: python font_degistir.py kaynak.pptx cikti.pptx"""
import copy, re, sys, zipfile
from lxml import etree
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'; P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
FONT = {'MB Corpo A Title Cond Office': 'Times New Roman', 'MB Corpo S Text Office': 'Arial', 'MB Corpo S Text Office Light': 'Arial'}
I = 914400


def duzenle(n, r):
    for l in r.iter(A + 'latin', A + 'ea', A + 'cs', A + 'sym'):
        l.set('typeface', FONT.get(l.get('typeface'), l.get('typeface')))
    for q in r.iter(A + 'rPr'):                      # başlık fontu: harf aralığı sıkı (büyük puntoda %3, küçükte %1,5)
        l = q.find(A + 'latin')
        if l is not None and l.get('typeface') == 'Times New Roman' and not q.get('spc'):
            s = int(q.get('sz') or 1800); q.set('spc', str(-round(s * (.03 if s >= 2600 else .015))))
    for sp in r.iter(P + 'sp'):                      # punto ve yerleşim aynı; yalnız üç yazıya ufak ayar
        tx = sp.find(P + 'txBody'); ad = sp.find(f'.//{P}cNvPr').get('name')
        t = ''.join(q.text or '' for q in tx.iter(A + 't')) if tx is not None else ''
        if n == 3 and ad == '2006 başlık':           # cümle içindeki elle konmuş satır sonu
            for br in list(tx.iter(A + 'br')):
                q = br.getprevious().find(A + 't'); q.text = q.text.rstrip() + ' '; br.getparent().remove(br)
        if n == 4 and t.startswith('Çalışanlarımıza'):
            sp.find(f'{P}spPr/{A}xfrm/{A}ext').set('cx', str(round(4.4 * I)))
        if n == 4 and '%14' in t:                    # '140. Yıla Özel %14' / 'En Yakıt Şarj İndirimi'
            q = next(q for q in tx.iter(A + 'r') if 'En Yakıt' in q.find(A + 't').text)
            k = q.find(A + 't').text.index('En Yakıt'); q2 = copy.deepcopy(q)
            q2.find(A + 't').text = q2.find(A + 't').text[k:]; q.find(A + 't').text = q.find(A + 't').text[:k].rstrip()
            br = etree.Element(A + 'br'); br.append(copy.deepcopy(q.find(A + 'rPr'))); q.addnext(br); br.addnext(q2)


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
