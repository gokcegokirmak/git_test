"""Kullanıcının gönderdiği sosyal medya ekran görüntülerini (kaynaklar/dijital) hazırlar: siyah kenarlar kırpılır, köşeler telefon
ekranı gibi yuvarlanır. Kaynaklar 165-240 px geniş; 2 kat pürüzsüz büyütme yalnızca köşe ve döndürme kalitesi içindir."""
import os, glob
import numpy as np
from PIL import Image, ImageDraw
R = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..')
UST = {'hakanchelik': 6}                          # üstte ince beyaz çizgi kalanlar
for f in sorted(glob.glob(f'{R}/kaynaklar/dijital/*.png')):
    ad = os.path.splitext(os.path.basename(f))[0]
    im = Image.open(f).convert('RGB'); a = np.asarray(im).max(2) > 28
    c, r = np.where(a.mean(0) > .3)[0], np.where(a.mean(1) > .18)[0]
    im = im.crop((c[0], max(r[0], UST.get(ad, 0)), c[-1] + 1, r[-1] + 1))
    W, H = im.size
    im = im.resize((W * 2, H * 2), Image.LANCZOS)
    m = Image.new('L', (W * 8, H * 8), 0); ImageDraw.Draw(m).rounded_rectangle((0, 0, W * 8 - 1, H * 8 - 1), W * 8 * .055, fill=255)
    im.putalpha(m.resize(im.size, Image.LANCZOS)); im.save(f'{R}/assets/medya/dijital/{ad}.png')
    print(ad, (W, H))
