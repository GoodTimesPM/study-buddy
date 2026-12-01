"""Draws the app icon: a white magnifier on the accent blue."""
from PIL import Image, ImageDraw
S = 1024
img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
d = ImageDraw.Draw(img)
d.rounded_rectangle([40, 40, S - 40, S - 40], radius=220, fill=(31, 95, 191, 255))
cx, cy, r, w = 440, 440, 220, 78
d.ellipse([cx - r, cy - r, cx + r, cy + r], outline="white", width=w)
d.line([cx + 150, cy + 150, 800, 800], fill="white", width=w + 14)
d.ellipse([800 - 46, 800 - 46, 800 + 46, 800 + 46], fill="white")
img.save("assets/icon.ico", sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
img.resize((256, 256), Image.LANCZOS).save("assets/icon.png")
