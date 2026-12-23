"""Medya slaytının stüdyo fonu: kapaktaki ışık düzeni, nötr gri. Kullanım: python studyo_zemin.py"""
import os
import numpy as np
from PIL import Image
W, H = 1920, 1080
y, x = np.mgrid[0:1:H * 1j, 0:1:W * 1j]
sm = lambda t: np.clip(t, 0, 1) ** 2 * (3 - 2 * np.clip(t, 0, 1))
L = 94 + 122 * np.exp(-(((x - .27) / .30) ** 2)) * (.6 + .4 * np.exp(-(((y - .5) / .45) ** 2)))
L *= (1 - .30 * sm((.16 - y) / .16)) * (1 - .26 * sm((y - .82) / .18)) * (1 - .16 * sm((x - .8) / .2))
L += np.random.default_rng(140).normal(0, 1.1, (H, W))
Image.fromarray(np.clip(np.dstack([L * .955, L * .995, L * 1.04]), 0, 255).astype(np.uint8)).save(
    os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'assets', 'medya', 'studyo.jpg'), quality=95)
