#!/usr/bin/env python3
"""يجهّز هيدر Google Forms بمقاس 1600x400 ويقترح ألوان الثيم.
قص صورة جاهزة:   python make_header.py --image theme.png --out header.png [--focus 0.5]
شعار فوق ثيم:     python make_header.py --image theme.png --logo logo.png --out header.png
شعار فوق لون:     python make_header.py --color "#F4F1EA" --logo logo.png --out header.png
عرض الصورة كاملة: أضف --fit (خلفية مموّهة من الصورة نفسها بدل القص)
--focus: موضع القص، 0 أعلى/يسار و1 أسفل/يمين."""
import argparse, colorsys
from PIL import Image, ImageFilter, ImageOps
W, H = 1600, 400

def load(p): return ImageOps.exif_transpose(Image.open(p)).convert("RGBA")

def flat(im, bg=(255, 255, 255)):
    base = Image.new("RGBA", im.size, bg + (255,)); base.alpha_composite(im); return base.convert("RGB")

def trim(im):
    box = im.getchannel("A").point(lambda a: 255 if a > 10 else 0).getbbox()
    return im.crop(box) if box else im

def lum(c):
    f = lambda v: v / 12.92 if v <= .03928 else ((v + .055) / 1.055) ** 2.4
    r, g, b = (f(x / 255) for x in c); return .2126 * r + .7152 * g + .0722 * b

def palette(imgs):
    found = []
    for im in imgs:
        q = im.convert("RGB").resize((200, 200)).quantize(12); pal = q.getpalette()
        for n, i in q.getcolors():
            c = tuple(pal[i * 3:i * 3 + 3]); h, l, s = colorsys.rgb_to_hls(*(v / 255 for v in c))
            if s > .2 and .08 < l < .85: found.append((n * (.3 + s), c))
    found.sort(reverse=True); picked = []
    for _, c in found:
        if all(sum(abs(a - b) for a, b in zip(c, p)) > 90 for p in picked): picked.append(c)
    return picked[:4]

def darken(c):
    while 1.05 / (lum(c) + .05) < 4.5: c = tuple(int(v * .93) for v in c)
    return c

a = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
for f in ("--image", "--logo", "--color"): a.add_argument(f)
a.add_argument("--out", default="header.png"); a.add_argument("--focus", type=float, default=.5); a.add_argument("--fit", action="store_true")
o = a.parse_args()
if not (o.image or o.color): a.error("أعطني --image أو --color")
src, imgs = None, []
if o.image:
    src = flat(load(o.image)); imgs.append(src)
    if min(src.width / W, src.height / H) < 1: print("تنبيه: الصورة أصغر من المقاس وقد تظهر ضبابية:", src.size)
    if o.fit:
        s = ImageOps.contain(src, (W, H), Image.LANCZOS)
        canvas = ImageOps.fit(src, (W, H), Image.LANCZOS).filter(ImageFilter.GaussianBlur(45))
        canvas.paste(s, ((W - s.width) // 2, (H - s.height) // 2))
    else: canvas = ImageOps.fit(src, (W, H), Image.LANCZOS, centering=(o.focus, o.focus))
else: canvas = Image.new("RGB", (W, H), o.color)
if o.logo:
    raw = load(o.logo); logo = trim(raw)
    if raw.getchannel("A").getextrema()[0] == 255: print("تنبيه: خلفية الشعار غير شفافة وستظهر كمربع. الأفضل PNG شفاف.")
    logo = ImageOps.contain(logo, (900, 270), Image.LANCZOS)   # هامش آمن من كل جهة
    canvas = canvas.convert("RGBA"); canvas.alpha_composite(logo, ((W - logo.width) // 2, (H - logo.height) // 2)); canvas = canvas.convert("RGB")
    imgs.insert(0, flat(logo))
canvas.save(o.out)
hx = lambda c: "#%02X%02X%02X" % c
p = palette(imgs) or palette([canvas])
print("الملف:", o.out, canvas.size)
if p:
    print("اللون الأساسي للثيم:", hx(darken(p[0]))); print("ألوان أخرى من التصميم:", ", ".join(map(hx, p)))
else: print("التصميم بلا ألوان واضحة. اسأل المستخدم عن لون الثيم.")
