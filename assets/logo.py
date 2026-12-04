# Logo üretir: logo.png (1024), logo96.png, logo.ico
import glob, os
from PIL import Image, ImageDraw, ImageFont

here = os.path.dirname(os.path.abspath(__file__))
adaylar = [r"C:\Windows\Fonts\arialbd.ttf", r"C:\Windows\Fonts\segoeuib.ttf"] + \
    glob.glob('/usr/share/fonts/**/DejaVuSans-Bold.ttf', recursive=True)
fp = next(f for f in adaylar if os.path.exists(f))

S = 1024
im = Image.new('RGBA', (S, S), (0, 0, 0, 0))
mask = Image.new('L', (S, S), 0)
ImageDraw.Draw(mask).rounded_rectangle([0, 0, S - 1, S - 1], 220, fill=255)
bg = Image.new('RGBA', (S, S))
bd = ImageDraw.Draw(bg)
bd.rectangle([0, 0, S, S], fill=(20, 24, 31, 255))
bd.polygon([(S, 0), (S, S), (0, S)], fill=(10, 92, 255, 255))
im.paste(bg, (0, 0), mask)
d = ImageDraw.Draw(im)

def c(t, cx, cy, size):
    f = ImageFont.truetype(fp, size)
    b = d.textbbox((0, 0), t, font=f)
    w, h = b[2] - b[0], b[3] - b[1]
    d.text((cx - w / 2 - b[0], cy - h / 2 - b[1]), t, font=f, fill=(255, 255, 255, 255))

c('O', 330, 330, 520)
c('365', 694, 700, 300)
im.save(os.path.join(here, 'logo.png'))

# ICO: küçük boyutlar BMP (Windows pencere/görev çubuğu için şart), 256 PNG
import io, struct
def bmp_girdi(img):
    w, h = img.size
    px = img.convert('RGBA').load()
    xor = bytearray()
    for y in range(h - 1, -1, -1):
        for x in range(w):
            r, g, b, a = px[x, y]
            xor += bytes((b, g, r, a))
    satir = ((w + 31) // 32) * 4
    and_mask = bytes(satir * h)
    bas = struct.pack('<IiiHHIIiiII', 40, w, h * 2, 1, 32, 0, len(xor) + len(and_mask), 0, 0, 0, 0)
    return bas + bytes(xor) + and_mask
girdiler = []
for n in (16, 20, 24, 32, 40, 48, 64, 128, 256):
    k = im.resize((n, n), Image.LANCZOS)
    if n == 256:
        bio = io.BytesIO(); k.save(bio, 'PNG'); veri = bio.getvalue()
    else:
        veri = bmp_girdi(k)
    girdiler.append((n, veri))
ust = struct.pack('<HHH', 0, 1, len(girdiler))
ofs = 6 + 16 * len(girdiler)
dizin = b''; govde = b''
for n, veri in girdiler:
    dizin += struct.pack('<BBBBHHII', n % 256, n % 256, 0, 0, 1, 32, len(veri), ofs + len(govde))
    govde += veri
open(os.path.join(here, 'logo.ico'), 'wb').write(ust + dizin + govde)
im.resize((96, 96), Image.LANCZOS).save(os.path.join(here, 'logo96.png'))
