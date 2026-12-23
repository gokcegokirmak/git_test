"""'Neler başardık' slaytlarının fonları ve kare videoları. Kullanım: python basari_medya.py"""
import os, subprocess
import numpy as np
from PIL import Image
A = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'assets'); D, B = A + '/deck/', A + '/basari/'
# fon sahneleri: film, saniye (hepsi 1920x1080, net)
SRC = [('kampanya_film', 87.6), ('glc_film', 28.4), ('places_full', 11.4), ('kampanya_film', 48.0), ('glc_film', 46.5)]


def tone(im, mean, bottom=.30):
    """Sahneyi karartır, parlak yerleri bastırır; sağdaki yazı alanı ve alt kısım biraz daha koyudur."""
    a = np.asarray(im).astype(float); h, w, _ = a.shape
    a *= mean / a.mean()
    a = 150 * (1 - np.exp(-a / 150))
    x = np.linspace(0, 1, w)[None, :, None]; y = np.linspace(0, 1, h)[:, None, None]
    sm = lambda t: np.clip(t, 0, 1) ** 2 * (3 - 2 * np.clip(t, 0, 1))
    a *= (1 - .55 * sm((x - .38) / .3)) if bottom < .4 else 1
    a *= 1 - bottom * (sm((y - .5) / .4) if bottom < .4 else sm((y - .3) / .32))
    return Image.fromarray(np.clip(a, 0, 255).astype(np.uint8))


def still(f, t):
    ff('-ss', str(t), '-i', f'{D}{f}.mp4', '-frames:v', '1', '/tmp/_fon.png')
    im = Image.open('/tmp/_fon.png').convert('RGB'); im.load(); os.remove('/tmp/_fon.png'); return im


def ff(*a):
    subprocess.run(['ffmpeg', '-v', 'error', '-y', *a], check=True)


if __name__ == '__main__':
    raw = [still(*q) for q in SRC]
    for i, im in enumerate(raw, 1):
        tone(im, 105).save(f'{B}fon_{i}.jpg', quality=90)
    for t, x in (('kamp', 210), ('glc', 210), ('melis', 210)):  # tek sayfa için kare kadraj
        ff('-i', f'{D}tile_{t}.mp4', '-vf', f'crop=540:540:{x}:0', '-an', '-c:v', 'libx264', '-crf', '19', '-pix_fmt', 'yuv420p', '-movflags', '+faststart', f'{B}kare_{t}.mp4')
        ff('-i', f'{B}kare_{t}.mp4', '-frames:v', '1', '-q:v', '2', f'{B}kare_{t}_poster.jpg')
    c = Image.open(B + 'tile_c200.jpg').convert('RGB'); c.crop((360, 30, 886, 556)).save(B + 'kare_c200.jpg', quality=95)
    e = Image.open(B + 'en_yakit.jpg').convert('RGB'); e.crop((8, 0, 341, 333)).save(B + 'kare_en_yakit.jpg', quality=95)
    # hareketli fon: beş projenin görüntüleri yavaşça birbirine karışır, baştaki sahneye döner (kesintisiz döngü)
    N, F, X = 6, 30, 1.6                                       # sahne süresi, kare hızı, geçiş süresi
    raw = [raw[1], raw[2], still('glc_film', 39.0), still('bosphorus', 3.0), still('glc_film', 15.0)]
    arr = [np.asarray(tone(im, 92, .66)) for im in raw]
    p = subprocess.Popen(['ffmpeg', '-v', 'error', '-y', '-f', 'rawvideo', '-pix_fmt', 'rgb24', '-s', '1280x720', '-r', str(F), '-i', '-', 
                          '-c:v', 'libx264', '-crf', '23', '-preset', 'fast', '-pix_fmt', 'yuv420p', '-movflags', '+faststart', B + 'fon.mp4'], stdin=subprocess.PIPE)
    T = N * len(arr)

    def shot(i, t):                                            # t: sahnenin kendi zamanı; yavaş kaydırma ve yaklaşma
        k = 1.10 + .012 * t; w, h = 1280 / k, 720 / k
        dx = (1280 - w) / 2 + (1 if i % 2 else -1) * (t - N / 2) * 6
        dx = min(max(dx, 0), 1280 - w)
        z = 1.5                                                # kaynak 1920x1080
        im = Image.fromarray(arr[i])
        return np.asarray(im.transform((1280, 720), Image.AFFINE, (z / k, 0, dx * z, 0, z / k, (720 - h) / 2 * z), Image.BICUBIC)).astype(np.float32)
    for q in range(T * F):
        t = q / F; i = int(t // N); u = t - i * N
        a = shot(i, u + X)
        if u < X:
            m = u / X; m = m * m * (3 - 2 * m)
            a = shot((i - 1) % len(arr), u + X + N) * (1 - m) + a * m
        p.stdin.write(np.clip(a + .5, 0, 255).astype(np.uint8).tobytes())
    p.stdin.close(); p.wait()
    ff('-i', B + 'fon.mp4', '-frames:v', '1', '-q:v', '2', B + 'fon_poster.jpg')
