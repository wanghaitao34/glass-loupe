"""Build test/out/sample.pptx: one 16:9 slide with a synthetic app screenshot."""
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter, ImageFont
from pptx import Presentation
from pptx.util import Emu

OUT = Path(__file__).parent / "out"
OUT.mkdir(exist_ok=True)

W, H = 2400, 1500
img = Image.new("RGB", (W, H), (236, 238, 243))
d = ImageDraw.Draw(img)


def font(size, bold=False):
    for p in [
        "/System/Library/Fonts/Hiragino Sans GB.ttc",
        "/System/Library/Fonts/STHeiti Medium.ttc",
        "/System/Library/Fonts/Helvetica.ttc",
    ]:
        try:
            return ImageFont.truetype(p, size, index=1 if bold and p.endswith("GB.ttc") else 0)
        except Exception:
            continue
    return ImageFont.load_default()


# window
win = (120, 90, W - 120, H - 90)
shadow = Image.new("L", (W, H), 0)
ImageDraw.Draw(shadow).rounded_rectangle(win, 28, fill=120)
img.paste((180, 184, 195), mask=shadow.filter(ImageFilter.GaussianBlur(40)))
d.rounded_rectangle(win, 28, fill=(255, 255, 255))
# title bar
d.rounded_rectangle((win[0], win[1], win[2], win[1] + 70), 28, fill=(246, 246, 248))
d.rectangle((win[0], win[1] + 40, win[2], win[1] + 70), fill=(246, 246, 248))
for i, c in enumerate([(255, 95, 86), (255, 189, 46), (39, 201, 63)]):
    x = win[0] + 36 + i * 34
    d.ellipse((x, win[1] + 24, x + 22, win[1] + 46), fill=c)
d.text((win[0] + 180, win[1] + 20), "Glass Loupe Demo — 产品数据看板", font=font(28, True), fill=(40, 40, 48))
# sidebar
sb = (win[0], win[1] + 70, win[0] + 420, win[3])
d.rectangle(sb, fill=(244, 245, 249))
items = ["概览", "项目", "Artifacts", "插件", "设置", "团队成员", "账单与用量"]
for i, t in enumerate(items):
    y = sb[1] + 40 + i * 64
    if i == 1:
        d.rounded_rectangle((sb[0] + 20, y - 10, sb[2] - 20, y + 46), 12, fill=(226, 232, 255))
    d.rounded_rectangle((sb[0] + 40, y + 4, sb[0] + 68, y + 32), 7, fill=(120, 130, 160))
    d.text((sb[0] + 88, y), t, font=font(30), fill=(50, 54, 70))
# content
cx0 = sb[2] + 60
d.text((cx0, win[1] + 110), "本周关键指标", font=font(52, True), fill=(20, 22, 30))
d.text((cx0, win[1] + 185), "数据更新于 2026-11-28 11:52 · 已同步 12 个数据源", font=font(28), fill=(110, 115, 130))
cards = [
    ("活跃用户", "128,402", "+12.4%", (59, 130, 246)),
    ("转化率", "6.83%", "+0.9%", (16, 185, 129)),
    ("平均会话", "7m 42s", "-3.1%", (245, 158, 11)),
]
for i, (k, v, delta, col) in enumerate(cards):
    x = cx0 + i * 560
    y = win[1] + 260
    d.rounded_rectangle((x, y, x + 520, y + 230), 22, fill=(250, 251, 253), outline=(228, 230, 236), width=2)
    d.rounded_rectangle((x + 30, y + 30, x + 90, y + 90), 16, fill=col)
    d.text((x + 110, y + 40), k, font=font(32), fill=(90, 95, 110))
    d.text((x + 30, y + 115), v, font=font(64, True), fill=(20, 22, 30))
    d.text((x + 330, y + 140), delta, font=font(34, True), fill=col)
# chart
gx, gy, gw, gh = cx0, win[1] + 540, 1100, 560
d.rounded_rectangle((gx, gy, gx + gw, gy + gh), 22, fill=(250, 251, 253), outline=(228, 230, 236), width=2)
d.text((gx + 30, gy + 24), "每日活跃趋势", font=font(34, True), fill=(30, 32, 40))
import math

pts = []
for i in range(60):
    px = gx + 50 + i * (gw - 100) / 59
    py = gy + gh - 80 - (180 + 140 * math.sin(i / 7) + 90 * math.sin(i / 2.3) + i * 3)
    pts.append((px, py))
for j in range(5):
    yy = gy + 110 + j * 90
    d.line((gx + 40, yy, gx + gw - 40, yy), fill=(232, 234, 240), width=2)
d.line(pts, fill=(59, 130, 246), width=6, joint="curve")
for p in pts[::6]:
    d.ellipse((p[0] - 9, p[1] - 9, p[0] + 9, p[1] + 9), fill=(255, 255, 255), outline=(59, 130, 246), width=4)
# list
lx = gx + gw + 40
d.rounded_rectangle((lx, gy, win[2] - 60, gy + gh), 22, fill=(250, 251, 253), outline=(228, 230, 236), width=2)
d.text((lx + 30, gy + 24), "最近活动", font=font(34, True), fill=(30, 32, 40))
acts = ["小黄鸭 上传了 3 张截图", "Claude 生成了周报", "Hector 合并了 PR #128", "导出 PDF 完成", "新成员加入团队"]
for i, t in enumerate(acts):
    yy = gy + 100 + i * 88
    d.ellipse((lx + 30, yy, lx + 82, yy + 52), fill=[(255, 214, 10), (217, 119, 87), (99, 102, 241), (16, 185, 129), (236, 72, 153)][i])
    d.text((lx + 100, yy + 8), t, font=font(28), fill=(50, 54, 70))
img.save(OUT / "screenshot.png")

prs = Presentation()
prs.slide_width = Emu(12192000)
prs.slide_height = Emu(6858000)
slide = prs.slides.add_slide(prs.slide_layouts[6])
pic_w = Emu(int(12192000 * 0.86))
pic_h = Emu(int(pic_w * H / W))
slide.shapes.add_picture(
    str(OUT / "screenshot.png"), Emu((12192000 - pic_w) // 2), Emu((6858000 - pic_h) // 2), pic_w, pic_h
).name = "Screenshot"
prs.save(OUT / "sample.pptx")
print("wrote", OUT / "sample.pptx")
