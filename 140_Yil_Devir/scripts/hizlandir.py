"""SON ADIM: sunum akışını seriler. Slayt geçişini kısaltır, her slaydın animasyonlarını kendi içinde orantılı hızlandırır.
Düzen, sıra ve hareketlerin tipi değişmez; döngüler, videolar ve ağır zemin hareketleri aynı hızda kalır.
Kullanım: python hizlandir.py kaynak.pptx cikti.pptx"""
import re, sys
from lxml import etree
from pptx import Presentation
P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
GECIS = 400                                       # slaytlar arası geçiş (ms)
# slayt: süre katsayısı (1 = script'teki süre). 4 ve 5 kendi scriptlerinde ayarlı; 3'ün son tıklaması da (build_inovasyon)
HIZ = {1: .7, 2: .65, 3: .8, 6: .7, 7: .75, 8: .85, 9: .7}
SON_GRUP_HARIC = {3}
TR = ('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
      '<mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14"><p:transition spd="med" p14:dur="%d"><p:fade/></p:transition></mc:Choice>'
      '<mc:Fallback><p:transition spd="fast"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>' % GECIS)


def olcekle(par, k):
    for c in par.iter(P + 'cTn'):
        if not c.get('presetClass'):
            continue
        durs = [int(q.get('dur')) for q in c.iter(P + 'cTn') if (q.get('dur') or '').isdigit()]
        agir = c.get('repeatCount') == 'indefinite' or c.get('presetClass') == 'mediacall' or (c.get('presetClass') in ('emph', 'path') and max(durs or [0]) >= 6000)
        for q in c.iter(P + 'cTn'):
            if q is not c and agir:
                continue
            if (q.get('dur') or '').isdigit() and int(q.get('dur')) > 1:
                q.set('dur', str(max(2, round(int(q.get('dur')) * k))))
            for d in q.findall(f'{P}stCondLst/{P}cond'):
                if (d.get('delay') or '').isdigit() and int(d.get('delay')) > 1:
                    d.set('delay', str(round(int(d.get('delay')) * k)))


def main(src, dst):
    prs = Presentation(src)
    for n, s in enumerate(prs.slides, 1):
        e = s._element
        t = e.find(P + 'transition'); t.getparent().replace(t, etree.fromstring(TR))
        if n in HIZ:
            seq = [c for c in e.iter(P + 'cTn') if c.get('nodeType') == 'mainSeq'][0].find(P + 'childTnLst')
            g = list(seq)
            for par in g[:-1] if n in SON_GRUP_HARIC else g:
                olcekle(par, HIZ[n])
            nt = s.notes_slide.notes_text_frame              # notlardaki saniyeler de güncellensin
            nt.text = re.sub(r'(\d+)(?=\. saniye)', lambda q: str(round(int(q[1]) * HIZ[n])), nt.text)
    prs.save(dst)


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
