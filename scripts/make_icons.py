"""Render the add-in icons (src/assets/icon-*.png)."""
from pathlib import Path
from PIL import Image, ImageDraw, ImageFilter

OUT = Path(__file__).resolve().parent.parent / "src" / "assets"
S = 1024


def lerp(a, b, t):
    return tuple(int(a[i] + (b[i] - a[i]) * t) for i in range(len(a)))


base = Image.new("RGBA", (S, S), (0, 0, 0, 0))
# background: rounded square, vertical gradient
grad = Image.new("RGBA", (S, S))
gd = ImageDraw.Draw(grad)
for y in range(S):
    gd.line([(0, y), (S, y)], fill=lerp((40, 52, 120, 255), (82, 120, 255, 255), y / S))
mask = Image.new("L", (S, S), 0)
ImageDraw.Draw(mask).rounded_rectangle((0, 0, S - 1, S - 1), radius=230, fill=255)
base.paste(grad, (0, 0), mask)

# "screen" lines behind the lens
d = ImageDraw.Draw(base)
for i, w in enumerate([560, 420, 620, 380]):
    y = 250 + i * 150
    d.rounded_rectangle((150, y, 150 + w, y + 56), 28, fill=(255, 255, 255, 70))

# lens shadow
sh = Image.new("RGBA", (S, S), (0, 0, 0, 0))
ImageDraw.Draw(sh).ellipse((330, 300, 890, 860), fill=(0, 0, 30, 140))
base.alpha_composite(sh.filter(ImageFilter.GaussianBlur(40)))

# lens body
lens = Image.new("RGBA", (S, S), (0, 0, 0, 0))
ld = ImageDraw.Draw(lens)
cx, cy, r = 600, 560, 270
for k in range(r, 0, -1):
    t = k / r
    a = int(70 + 185 * max(0.0, (t - 0.55) / 0.45) ** 1.6)
    ld.ellipse((cx - k, cy - k, cx + k, cy + k), fill=(255, 255, 255, a))
# magnified line inside
ld.rounded_rectangle((cx - 170, cy - 40, cx + 150, cy + 40), 40, fill=(82, 120, 255, 230))
base.alpha_composite(lens)

# rainbow arc on top
arc = Image.new("RGBA", (S, S), (0, 0, 0, 0))
ad = ImageDraw.Draw(arc)
cols = [(255, 90, 122), (255, 200, 87), (124, 255, 178), (90, 200, 255), (160, 124, 255)]
for i, c in enumerate(cols):
    ad.arc((cx - r + 30, cy - r + 30, cx + r - 30, cy + r - 30), 205 + i * 26, 205 + (i + 1) * 26, fill=c + (220,), width=22)
base.alpha_composite(arc.filter(ImageFilter.GaussianBlur(3)))
# rim
ImageDraw.Draw(base).ellipse((cx - r, cy - r, cx + r, cy + r), outline=(255, 255, 255, 255), width=14)

for size in (16, 32, 64, 80, 128):
    base.resize((size, size), Image.LANCZOS).save(OUT / f"icon-{size}.png")
print("icons written to", OUT)

# Microsoft Marketplace listing logo (Partner Center): 300 x 300 PNG
STORE = OUT.parent.parent / "store"
STORE.mkdir(exist_ok=True)
base.resize((300, 300), Image.LANCZOS).save(STORE / "logo-300.png")
print("store logo written to", STORE / "logo-300.png")
