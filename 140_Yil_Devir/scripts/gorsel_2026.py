"""İnovasyon slaydının 2026 görseli: dünya prömiyeri fotoğrafındaki S-Serisi, siyah-beyaz; duman çizgileri ve kırmızı ışık şeridi elde çizilir.
Çıktı: assets/inovasyon/2026.png (araç) ve 2026_serit.png (ayrı katman, soldan sağa açılır)."""
import os, cv2
import numpy as np
from PIL import Image, ImageDraw, ImageFilter
A = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..')
S = 2; W, H = 1000, 626                              # çizim ölçeği, sahne
OX, OY = 45, 120                                     # aracın sahnedeki kayması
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
y = np.asarray(src.convert('L')).astype(float) / 255
y = np.clip(y, 0, 1) ** .72 * .98                    # koyu gövdenin hatları okunur
car, al = np.zeros((H, W)), np.zeros((H, W))
car[OY:OY + 480, OX:OX + 900] = y[:480, :900]; al[OY:OY + 480, OX:OX + 900] = cut[:480, :900]


def cizgiler(fs, wd, blur, seed=1):
    """Eğri demeti -> 0-1 parlaklık."""
    im = Image.new('L', (W * S, H * S), 0); d = ImageDraw.Draw(im)
    for f, a, w in fs:
        x = np.linspace(0, W, 260); p = [(q * S, f(q) * S) for q in x]
        d.line(p, fill=int(255 * a), width=w, joint='curve')
    im = im.filter(ImageFilter.GaussianBlur(blur)).resize((W, H), Image.LANCZOS)
    return np.asarray(im).astype(float) / 255


xx, yy = np.meshgrid(np.arange(W), np.arange(H)); u = xx / W
rng = np.random.default_rng(4)
# hava akışı: kaputtan tavana, arkada dağılır
roof = lambda x: 325 - 150 * np.exp(-((x - 610) / 235) ** 2)
akis = [((lambda x, i=i: roof(x) - 6 - i * 3.2 - np.clip((x - 700) / 300, 0, 1) ** 1.5 * (i - 7) * 7 + 5 * np.sin(x / 60 + i * .35)), .8 - .03 * i, 2) for i in range(17)]
ak = cizgiler(akis, 1, .8) + .5 * cizgiler(akis, 1, 7)
nz = sum(cv2.resize(rng.random((3 * 2 ** o, 5 * 2 ** o)), (W, H), interpolation=cv2.INTER_CUBIC) / 2 ** o for o in range(6)) / 1.97
duman = np.clip((nz - .47) * 4, 0, 1) * np.exp(-((yy - roof(xx) + 28) / 48) ** 2) * np.clip((u - .45) / .3, 0, 1)
duman = cv2.GaussianBlur(duman, (0, 0), 3)
zemin = .20 * np.exp(-((xx - 500) / 330) ** 2 - ((yy - 545) / 34) ** 2)      # aracın altında hafif ışık
golge = np.exp(-((xx - 450) / 290) ** 2 - ((yy - 520) / 26) ** 2)
arka = np.clip(.62 * ak * np.clip(u / .25, 0, 1) + .5 * duman + zemin, 0, 1)
L = arka * (1 - al) + car * al
kenar = lambda v, a, b: np.clip(np.minimum(v - 0, 1 - v) / a, 0, 1) ** b
env = kenar(u, .16, 1.3) * kenar(yy / H, .13, 1.3)
alfa = np.clip(np.maximum(al, np.maximum(arka * 1.35, .75 * golge) * env), 0, 1)
out = np.dstack([np.clip(L / np.maximum(alfa, .02) if False else np.where(al > .5, L, np.clip(arka * 1.1 / np.maximum(alfa, .05), 0, 1)), 0, 1)] * 3 + [alfa])
Image.fromarray((out * 255).astype(np.uint8), 'RGBA').save(f'{A}/assets/inovasyon/2026.png')
# kırmızı şerit: önde alçak, kapının üstünden yükselir, arkada söner
orta = lambda x: 432 + 42 * np.sin((x - 150) / 118) - 210 / (1 + np.exp(-(x - 640) / 62)) + 55 / (1 + np.exp(-(x - 850) / 30))
ser = [((lambda x, i=i: orta(x) + (i - 6) * (1.2 + 5.5 * np.sin(x / 170 + .4) ** 2)), 1 if i in (5, 6, 7) else .65, 6 if i == 6 else 3) for i in range(13)]
r = np.clip(cizgiler(ser, 2, .9) * 1.15, 0, 1); gl = cizgiler(ser, 2, 16)
f = np.clip(np.minimum(u / .2, (1 - u) / .14), 0, 1) ** 1.2
a = np.clip(r + 1.1 * gl, 0, 1) * f
hot = np.clip(r - .72, 0, 1) * 1.6
Image.fromarray((np.dstack([np.full((H, W), 1.), .07 + .55 * hot, .09 + .5 * hot, a]).clip(0, 1) * 255).astype(np.uint8), 'RGBA').save(f'{A}/assets/inovasyon/2026_serit.png')
