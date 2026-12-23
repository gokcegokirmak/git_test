"""Medya slaytının vurgu görselleri: mercan ışıma ve fırça/kalem altı çizgisi. Kullanım: python vurgu_gorselleri.py"""
import os
import numpy as np
from PIL import Image
O = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'assets', 'medya')
RGB = (0xFF, 0x5A, 0x36)
rng = np.random.default_rng(140)


def save(alpha, name):
    h, w = alpha.shape
    im = np.zeros((h, w, 4), np.uint8); im[..., :3] = RGB; im[..., 3] = np.clip(alpha, 0, 255)
    Image.fromarray(im).save(f'{O}/{name}.png', optimize=True)


# ışıma: yumuşak elips, bantlaşmasın diye ince gren
h, w = 500, 900
y, x = np.mgrid[-1:1:h * 1j, -1:1:w * 1j]
r = np.clip(np.hypot(x, y), 0, 1)
g = (np.cos(r * np.pi) + 1) / 2
save(np.where(g > .004, g ** 1.5 * 74 + rng.uniform(-1, 1, (h, w)), 0), 'vurgu-isima')

# kalem çizgisi: hafif kavisli, kenarları düzensiz, sonu incelen tek hamle
W, H, S = 1500, 90, 2
X = np.linspace(0, 1, W * S); Y = np.arange(H * S)[:, None]
wob = lambda n, a: np.interp(X, np.linspace(0, 1, n), rng.uniform(-a, a, n))
mid = H * S * (.56 - .16 * np.sin(X * np.pi * .9)) + wob(9, 3)
half = H * S * .17 * np.clip(X / .015, 0, 1) ** .5 * (1 - .72 * X ** 2.2) * np.clip((1 - X) / .02, 0, 1) ** .5
top, bot = mid - half + wob(60, 1.6), mid + half + wob(60, 1.6)
a = np.clip(Y - top, 0, 1) * np.clip(bot - Y, 0, 1) * 255
im = Image.fromarray(a.astype(np.uint8)).resize((W, H), Image.LANCZOS)
save(np.asarray(im).astype(float), 'vurgu-cizgi')
