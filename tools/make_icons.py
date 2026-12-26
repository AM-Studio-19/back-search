#!/usr/bin/env python3
"""Generate G-style (cream bg + logo) PNG/ICO icons from icon.svg's embedded logo PNG.
Binary icons are generated in GitHub Actions because they cannot be pushed as text."""
import base64, io, re
from PIL import Image

CREAM = (251, 246, 240)
svg = open("icon.svg", encoding="utf-8").read()
b64 = re.search(r"data:image/png;base64,([A-Za-z0-9+/=]+)", svg).group(1)
logo = Image.open(io.BytesIO(base64.b64decode(b64))).convert("RGBA")
logo = logo.crop(logo.getbbox())

def make(size, frac, path):
    im = Image.new("RGB", (size, size), CREAM)
    w = int(size * frac); h = int(logo.height * w / logo.width)
    if h > size * 0.8:
        h = int(size * 0.8); w = int(logo.width * h / logo.height)
    lg = logo.resize((w, h), Image.LANCZOS)
    im.paste(lg, ((size - w) // 2, (size - h) // 2), lg)
    im.save(path, optimize=True)
    print(path, size)

make(180, 0.84, "apple-touch-icon.png")
make(192, 0.84, "icon-192.png")
make(512, 0.84, "icon-512.png")
make(512, 0.68, "icon-maskable-512.png")
make(32, 0.9, "favicon-32.png")
im = Image.new("RGB", (256, 256), CREAM)
w = int(256 * 0.9); h = int(logo.height * w / logo.width)
lg = logo.resize((w, h), Image.LANCZOS)
im.paste(lg, ((256 - w) // 2, (256 - h) // 2), lg)
im.save("favicon.ico", sizes=[(16, 16), (32, 32), (48, 48)])
print("favicon.ico")
