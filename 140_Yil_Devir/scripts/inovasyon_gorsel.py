"""Ajans PDF'indeki maskeli görselleri 'ışık katmanı' PNG'ye çevirir (siyah = saydam, renk yok: nötr gri)."""
import sys, numpy as np
from PIL import Image, ImageDraw, ImageFilter
from concurrent.futures import ProcessPoolExecutor
SRC, OUT = sys.argv[1], sys.argv[2]
JOBS = {'1886': 'p12_1', '1888': 'p13_10', '1901': 'p15_18', '1926': 'p18_41', '1934': 'p20_49', '1936': 'p22_73',
        '1950': 'p23_82', '1978': 'p25_96', '1990': 'p28_118', '2006': 'p31_131', '2013': 'p32_139', '2021': 'p29_129',
        '2023': 'p34_159', 'final': 'p37_169'}


def key(job):
    y, f = job
    a = np.asarray(Image.open(f'{SRC}/{f}.png')).astype(float) / 255
    rgb, m = a[..., :3], a[..., 3]
    # kenarda kesilen görsellerde yumuşak bitiş
    h, w = m.shape
    e = lambda n, k: np.clip(np.minimum(np.arange(n), np.arange(n)[::-1]) / (k * n), 0, 1)
    ed = lambda v: v * v * (3 - 2 * v)
    m = m * ed(e(w, .07))[None, :] * ed(e(h, .09))[:, None]
    if y == 'final':                      # soldaki kalabalık metnin altında kalmasın
        m = m * ed(np.clip((np.arange(w) / w - .29) / .22, 0, 1))[None, :]
    if y == '2023':                       # yalnız gökyüzündeki iki neon izi karanlığa döner, araca dokunulmaz
        pm = Image.new('L', (w, h)); d = ImageDraw.Draw(pm)
        for poly in ([(8, 54), (14.2, 54), (15, 47), (24, 41), (40, 20), (37, 10), (28, 14), (14, 32), (8, 46)],
                     [(42.6, 39), (45.6, 42.4), (54, 32), (51, 28.5)]):
            d.polygon([(a * w / 100, b * h / 100) for a, b in poly], fill=255)
        pm = np.asarray(pm.filter(ImageFilter.GaussianBlur(2)))[..., None] / 255
        rgb = rgb * (1 - pm) + (8 / 255) * pm
    # renk tamamen alınır (düz parlaklık), leke veya sınır oluşmaz
    rgb = (rgb @ np.array([.30, .59, .11]))[..., None] * np.array([.985, .995, 1.0])
    rgb = rgb * m[..., None]
    rgb = np.clip(rgb * 1.22, 0, 1)
    al = rgb.max(-1)
    col = np.where(al[..., None] > 0, rgb / np.maximum(al[..., None], 1e-4), 1)
    # gövde koyuluğu: maskenin içi zemini hafifçe koyulaştırsın, araç "havada" kalmasın
    base = m * .45
    oa = al + base * (1 - al)
    col = np.where(oa[..., None] > 0, (col * al[..., None]) / np.maximum(oa[..., None], 1e-4), 0)
    im = Image.fromarray((np.dstack([col, oa]) * 255).round().astype('uint8'), 'RGBA')
    im.save(f'{OUT}/{y}.png', optimize=True)
    return y, im.size


if __name__ == '__main__':
    with ProcessPoolExecutor() as ex:
        print(list(ex.map(key, JOBS.items())))
    W, H = 1920, 1080
    yy, xx = np.mgrid[0:H, 0:W]; xx = xx / W; yy = yy / H
    rng = np.random.default_rng(1)
    # stüdyo zemini: destenin ölçülen koyu grileri (#1B1F24, #202429) arasında, ufuk çizgisi yumuşak
    g = np.exp(-(((xx - .64) / .50) ** 2 + ((yy - .52) / .50) ** 2))
    floor = 1 / (1 + np.exp(-(yy - .70) / .035)) * np.exp(-((xx - .64) / .55) ** 2) * np.clip((1.05 - yy) / .35, 0, 1)
    base = np.array([15, 17, 19]) + np.array([31, 33, 36]) * g[..., None] + np.array([13, 14, 15]) * floor[..., None]
    Image.fromarray(np.clip(base + rng.normal(0, 1.0, (H, W, 1)), 0, 255).astype('uint8')).save(f'{OUT}/zemin.jpg', quality=95)
