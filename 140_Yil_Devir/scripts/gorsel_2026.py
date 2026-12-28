"""İnovasyon slaydının 2026 görseli: dünya prömiyeri fotoğrafındaki S-Serisi, diğer yılların görsel dilinde: saten gri gövde,
karartılmış kendi zemini, yumuşak eriyen kenarlar, ince gri hava akışı çizgileri.
Çıktı: assets/inovasyon/2026.png (araç) ve 2026_serit.png (ayrı katman, soldan sağa açılır)."""
import os, cv2
import numpy as np
from PIL import Image, ImageDraw, ImageFilter
A = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..')
S = 2; W, H = 860, 540                              # çizim ölçeği, sahne
X0, Y0 = 20, 0                                       # sahnenin fotoğraftaki sol üst köşesi
src = Image.open(f'{A}/kaynaklar/sohbet_gorselleri/s_serisi_dunya_promiyeri.webp').convert('RGB').crop((600, 700, 1500, 1240))
rgb = np.asarray(src)
POLY = [(143, 290), (150, 255), (160, 226), (188, 200), (260, 176), (338, 155), (385, 118), (430, 86), (520, 69), (600, 72), (660, 82), (690, 98),
        (716, 122), (752, 146), (762, 205), (752, 252), (738, 271), (712, 270), (690, 262), (522, 374), (506, 425), (468, 452), (420, 448),
        (372, 452), (270, 432), (165, 388), (146, 345)]
m = Image.new('L', src.size, 0); ImageDraw.Draw(m).polygon(POLY, fill=255); m = np.asarray(m)
k = lambda n: np.ones((n, n), np.uint8)
g = np.full(m.shape, cv2.GC_BGD, np.uint8)
g[cv2.dilate(m, k(9)) > 0] = cv2.GC_PR_BGD; g[m > 0] = cv2.GC_PR_FGD; g[cv2.erode(m, k(19)) > 0] = cv2.GC_FGD
cv2.grabCut(cv2.cvtColor(rgb, cv2.COLOR_RGB2BGR), g, None, np.zeros((1, 65)), np.zeros((1, 65)), 6, cv2.GC_INIT_WITH_MASK)
cut = np.where((g == 1) | (g == 3), 255, 0).astype(np.uint8)
cut[:150] = m[:150]                                  # tavan: koyu kalabalığın önünde elle çizilen sınır
cut = cv2.morphologyEx(cv2.morphologyEx(cut, cv2.MORPH_OPEN, k(5)), cv2.MORPH_CLOSE, k(9))
n, lb, st, _ = cv2.connectedComponentsWithStats(cut); cut = np.where(lb == 1 + st[1:, 4].argmax(), 255, 0).astype(np.uint8)
cut = cv2.GaussianBlur(cv2.erode(cut, k(3)), (0, 0), 1.1).astype(float) / 255
y = np.asarray(src.convert('L')).astype(np.float32) / 255
# gövde: gürültüsü alınmış, parlak yerleri bastırılmış saten gri; üst kenarlarda yumuşak ışık
d = cv2.bilateralFilter(y, 7, .09, 5)
cam = Image.new('L', src.size, 0); dr = ImageDraw.Draw(cam)
dr.polygon([(345, 153), (388, 120), (432, 92), (564, 98), (545, 180), (440, 168)], fill=255)      # ön cam
dr.polygon([(556, 178), (570, 128), (608, 92), (670, 92), (706, 126), (640, 148)], fill=255)     # yan camlar
cam = cv2.GaussianBlur(np.asarray(cam).astype(np.float32) / 255, (0, 0), 3)
govde = .045 + .66 * (1 - np.exp(-1.25 * d ** 1.15))
det = y - cv2.GaussianBlur(y, (0, 0), 3)
govde = govde * (1 - cam) + (.03 + .24 * (1 - np.exp(-1.6 * d))) * cam + .55 * det
ust = cv2.GaussianBlur(cut, (0, 0), 16); ust = np.clip((np.roll(ust, -14, 0) - np.roll(ust, 14, 0)) * 1.0, 0, 1)
govde += .20 * ust * (1 - .6 * cam)
yy, xx = np.mgrid[0:y.shape[0], 0:y.shape[1]].astype(np.float32)
govde += .17 * np.exp(-((xx - 345 + (yy - 205) * .9) / 105) ** 2 - ((yy - 205) / 34) ** 2) * (1 - cam) + .06 * np.exp(-((xx - 620) / 110) ** 2 - ((yy - 215) / 60) ** 2)   # kaput ve kapı
# zemin: fotoğrafın kendi sahnesi, koyu; kalabalık belirsiz
zem = cv2.GaussianBlur(y, (0, 0), 1.2) * .28 + .012
uzak = cv2.GaussianBlur(y, (0, 0), 9) * .34 + .015
t = np.clip((yy - 190) / 50, 0, 1)
zem = zem * t + uzak * (1 - t)
L = (zem * (1 - cut) + govde * cut)[Y0:Y0 + H, X0:X0 + W]


def cizgiler(fs, blur):
    """Eğri demeti -> 0-1 parlaklık."""
    im = Image.new('L', (W * S, H * S), 0); dd = ImageDraw.Draw(im)
    for f, a, w in fs:
        q = np.linspace(0, W, 260)
        dd.line([(v * S, f(v) * S) for v in q], fill=int(255 * a), width=w, joint='curve')
    im = im.filter(ImageFilter.GaussianBlur(blur)).resize((W, H), Image.LANCZOS)
    return np.asarray(im).astype(float) / 255


Y, X = np.mgrid[0:H, 0:W].astype(float); u, v = X / W, Y / H
roof = lambda q: 207 - 150 * np.exp(-((q - 545) / 225) ** 2)
akis = [((lambda q, i=i: roof(q) - 4 - i * 3.4 - np.clip((q - 630) / 220, 0, 1) ** 1.5 * (i - 4) * 7), .6 - .04 * i, 2) for i in range(9)]
L = np.clip(L + .5 * cizgiler(akis, .9) * (1 - cut[Y0:Y0 + H, X0:X0 + W]), 0, 1)
sm = lambda q: np.clip(q, 0, 1) ** 2 * (3 - 2 * np.clip(q, 0, 1))
dis = np.sqrt(((X - W / 2) / (W * .5)) ** 2 + ((Y - H * .53) / (H * .5)) ** 2)
alfa = sm((1.04 - dis) / .42) * sm(np.minimum(u, 1 - u) / .1) * sm(np.minimum(v, 1 - v) / .1)
alfa = np.maximum(alfa, cut[Y0:Y0 + H, X0:X0 + W] * sm(np.minimum(u, 1 - u) / .06))
Image.fromarray((np.dstack([L] * 3 + [alfa]).clip(0, 1) * 255).astype(np.uint8), 'RGBA').save(f'{A}/assets/inovasyon/2026.png')
# ince gri ışık çizgisi: önde alçak, kapının üstünden yükselir, arkada söner
orta = lambda q: 317 + 36 * np.sin((q - 85) / 118) - 195 / (1 + np.exp(-(q - 575) / 62)) + 45 / (1 + np.exp(-(q - 760) / 26))
ser = [((lambda q, i=i: orta(q) + (i - 3) * (1.5 + 5 * np.sin((q + 65) / 170 + .4) ** 2)), 1 if i == 3 else .6, 5 if i == 3 else 3) for i in range(7)]
a = np.clip(cizgiler(ser, .9) * .85 + .5 * cizgiler(ser, 12), 0, 1) * sm(np.minimum(u / .2, (1 - u) / .16))
Image.fromarray((np.dstack([np.full((H, W), .86)] * 3 + [a]).clip(0, 1) * 255).astype(np.uint8), 'RGBA').save(f'{A}/assets/inovasyon/2026_serit.png')
