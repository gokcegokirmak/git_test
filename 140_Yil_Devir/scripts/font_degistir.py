"""Son desteyi (kullanıcının kısa versiyonu) kurumsal fontlardan Garamond + Segoe UI'ye çevirir. Yalnız slayt XML'indeki yazılar ve tema fontu değişir;
animasyon, görsel ve videolar aynen kalır. Dar satırlara, font bulunamazsa gelecek daha geniş bir yedek font (Times/Georgia) için pay bırakılır.
Kullanım: python font_degistir.py kaynak.pptx cikti.pptx"""
import copy, re, sys, zipfile
from lxml import etree
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'; P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
FONT = {'MB Corpo A Title Cond Office': 'Garamond', 'MB Corpo S Text Office': 'Segoe UI', 'MB Corpo S Text Office Light': 'Segoe UI'}
I = 914400


def duzenle(n, r):
    for l in r.iter(A + 'latin', A + 'ea', A + 'cs', A + 'sym'):
        l.set('typeface', FONT.get(l.get('typeface'), l.get('typeface')))
    for sp in r.iter(P + 'sp'):
        tx, ext = sp.find(P + 'txBody'), sp.find(f'{P}spPr/{A}xfrm/{A}ext')
        if tx is None or ext is None:
            continue
        t = ''.join(q.text or '' for q in tx.iter(A + 't')); w = int(ext.get('cx')) / I
        pr = [q for q in tx.iter(A + 'rPr', A + 'endParaRPr')]
        if n == 3 and abs(w - 2.16) < .02:
            for br in list(tx.iter(A + 'br')):        # cümle içindeki elle konmuş satır sonu
                p, k = br.getparent(), list(br.getparent()).index(br)
                onceki = [q for q in p[:k] if q.tag == A + 'r'][-1].find(A + 't')
                onceki.text = onceki.text.rstrip() + ' '; p.remove(br)
        if n == 4 and abs(w - 3.95) < .02:
            for q in pr: q.set('sz', '1700')
            if '%14' in t: ext.set('cx', str(round(4.04 * I)))
            if t.startswith('Çalışan'): ext.set('cx', str(round(4.4 * I)))
        if n == 5 and w > 12 and t.startswith('140. yılımızı'):
            for q in pr: q.set('sz', '2900')
        if n == 5 and abs(w - 3.32) < .02:
            for q in pr:
                if q.get('sz') == '2100': q.set('sz', '2000')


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
                for k, f in (('majorFont', 'Garamond'), ('minorFont', 'Segoe UI')):
                    r.find(f'.//{A}{k}/{A}latin').set('typeface', f)
                d = etree.tostring(r, xml_declaration=True, encoding='UTF-8', standalone=True)
            zo.writestr(copy.copy(n), d, compress_type=n.compress_type)


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
