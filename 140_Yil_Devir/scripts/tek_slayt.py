"""Desteden tek slaytı ayrı dosya yapar. Kullanım: python tek_slayt.py kaynak.pptx slayt_no cikti.pptx"""
import sys
from pptx import Presentation
from pptx.oxml.ns import qn
src, no, dst = sys.argv[1], int(sys.argv[2]), sys.argv[3]
prs = Presentation(src); lst = prs.slides._sldIdLst
for i, el in enumerate(list(lst), 1):
    if i != no:
        prs.part.drop_rel(el.get(qn('r:id'))); lst.remove(el)
prs.save(dst)
