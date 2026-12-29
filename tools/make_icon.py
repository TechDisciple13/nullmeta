"""Génère assets/nullmeta.ico : symbole « ensemble vide » (∅) vert sur fond sombre.

Usage : python tools/make_icon.py   (nécessite Pillow)
"""
import os

from PIL import Image, ImageDraw

SIZE = 1024
BG = (15, 23, 42, 255)        # ardoise très sombre
FG = (34, 197, 94, 255)       # vert « terminal »

img = Image.new("RGBA", (SIZE, SIZE), (0, 0, 0, 0))
d = ImageDraw.Draw(img)
d.rounded_rectangle((32, 32, SIZE - 32, SIZE - 32), radius=200, fill=BG)

c, r, w = SIZE // 2, 290, 96
d.ellipse((c - r, c - r, c + r, c + r), outline=FG, width=w)
# barre diagonale qui dépasse du cercle
o = 360
d.line((c - o * 0.62, c + o, c + o * 0.62, c - o), fill=FG, width=w)

out = os.path.join(os.path.dirname(__file__), "..", "assets", "nullmeta.ico")
os.makedirs(os.path.dirname(out), exist_ok=True)
img.save(out, sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
img.resize((256, 256), Image.LANCZOS).save(out.replace(".ico", ".png"))
print("Icône écrite :", os.path.abspath(out))
