"""Ajans PDF'indeki maskeli görselleri 'ışık katmanı' PNG'ye çevirir (siyah = saydam, kırmızı -> buz mavisi)."""
import sys, numpy as np
from PIL import Image, ImageFilter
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
    red = np.clip((rgb[..., 0] - np.maximum(rgb[..., 1], rgb[..., 2])) / (rgb[..., 0] + .02) * 2.6 - .2, 0, 1)[..., None]
    v = rgb.max(-1, keepdims=True)
    rgb = rgb * (1 - red) + v * np.array([.50, .86, .96]) * red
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
    def lerp(a, b, t): return np.array(a) * (1 - t)[..., None] + np.array(b) * t[..., None]
    g = np.exp(-(((xx - .66) / .42) ** 2 + ((yy - .50) / .46) ** 2))
    bg = lerp((15, 21, 30), (50, 66, 86), g) * (1 - .35 * np.clip((yy - .8) / .2, 0, 1))[..., None]
    Image.fromarray(np.clip(bg + rng.normal(0, 1.1, (H, W, 1)), 0, 255).astype('uint8')).save(f'{OUT}/zemin.jpg', quality=94)
    # gün ışığı: slayt boyunca yavaşça açılır
    g2 = np.exp(-(((xx - .78) / .5) ** 2 + ((yy - .55) / .5) ** 2))
    al = np.clip(g2 * 105 + rng.normal(0, 1, (H, W)), 0, 255).astype('uint8')
    im = np.dstack([np.full((H, W), 138), np.full((H, W), 165), np.full((H, W), 194), al]).astype('uint8')
    Image.fromarray(im, 'RGBA').resize((1280, 720)).save(f'{OUT}/isik.png', optimize=True)
    # sis (ajansın duman dokusu)
    s = np.asarray(Image.open(f'{SRC}/sis_kaynak.png').convert('L')).astype(float)
    h, w = s.shape
    ed = lambda n, k: np.clip(np.minimum(np.arange(n), np.arange(n)[::-1]) / (k * n), 0, 1)
    al = np.clip(s * 1.0, 0, 120) * ed(w, .25)[None, :] * ed(h, .2)[:, None]
    im = np.dstack([np.full((h, w), 190), np.full((h, w), 208), np.full((h, w), 226), al]).astype('uint8')
    Image.fromarray(im, 'RGBA').filter(ImageFilter.GaussianBlur(3)).save(f'{OUT}/sis.png', optimize=True)
