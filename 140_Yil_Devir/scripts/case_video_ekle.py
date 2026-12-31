"""7. slayttaki 'BURAYA CASE VİDEOSU EKLENECEK' yazısının yerine videoyu tam ekran gömer; slayt açılınca otomatik başlar.
Diğer slaytlar aynen kopyalanır. Kullanım: python case_video_ekle.py kaynak.pptx video.mp4 poster.jpg cikti.pptx"""
import copy, sys, zipfile
from lxml import etree
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'; P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
S7, REL = 'ppt/slides/slide7.xml', 'ppt/slides/_rels/slide7.xml.rels'
PIC = f'''<p:pic xmlns:p="{P}" xmlns:a="{A}" xmlns:r="{R}"><p:nvPicPr><p:cNvPr id="4" name="Case videosu"><a:hlinkClick r:id="" action="ppaction://media"/></p:cNvPr>
<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr><a:videoFile r:link="rId3"/><p:extLst><p:ext uri="{{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}}">
<p14:media xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" r:embed="rId2"/></p:ext></p:extLst></p:nvPr></p:nvPicPr>
<p:blipFill><a:blip r:embed="rId4"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{{w}}" cy="{{h}}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'''
TIM = f'''<p:timing xmlns:p="{P}"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>
<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst><p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst><p:childTnLst>
<p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="5" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="afterEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>
<p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn id="6" dur="{{ms}}" fill="hold"/><p:tgtEl><p:spTgt spid="4"/></p:tgtEl></p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn>
<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>
<p:video><p:cMediaNode vol="80000"><p:cTn id="7" fill="hold" display="0"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="4"/></p:tgtEl></p:cMediaNode></p:video>
</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>'''


def main(src, video, poster, dst, ms=222000):
    zi = zipfile.ZipFile(src); q = lambda t: f'{{{P}}}{t}'; temiz = etree.XMLParser(remove_blank_text=True)
    sz = etree.fromstring(zi.read('ppt/presentation.xml')).find(q('sldSz'))
    with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zo:
        for n in zi.infolist():
            d = zi.read(n)
            if n.filename == S7:
                r = etree.fromstring(d); tree = r.find(f'{q("cSld")}/{q("spTree")}')
                yer = [s for s in tree.findall(q('sp')) if 'CASE VİDEOSU' in ''.join(s.itertext())]
                assert len(yer) == 1 and r.find(q('timing')) is None
                tree.replace(yer[0], etree.fromstring(PIC.replace('{w}', sz.get('cx')).replace('{h}', sz.get('cy')), temiz))
                r.find(q('clrMapOvr')).addnext(etree.fromstring(TIM.replace('{ms}', str(ms)), temiz))
                d = etree.tostring(r, xml_declaration=True, encoding='UTF-8', standalone=True)
            elif n.filename == REL:
                ek = ''.join(f'<Relationship Id="{i}" Type="{t}" Target="../media/{f}"/>' for i, t, f in (
                    ('rId2', 'http://schemas.microsoft.com/office/2007/relationships/media', 'case_video.mp4'),
                    ('rId3', R + '/video', 'case_video.mp4'), ('rId4', R + '/image', 'case_poster.jpg')))
                d = d.replace(b'</Relationships>', ek.encode() + b'</Relationships>')
            zo.writestr(copy.copy(n), d, compress_type=n.compress_type)
        zo.write(video, 'ppt/media/case_video.mp4', zipfile.ZIP_STORED); zo.write(poster, 'ppt/media/case_poster.jpg')


if __name__ == '__main__':
    main(*sys.argv[1:5])
