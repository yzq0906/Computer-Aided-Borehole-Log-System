# -*- coding: utf-8 -*-
"""生成软件图标：分层岩芯柱 + 定位标记。"""
import os
from PIL import Image, ImageDraw, ImageFont

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "assets", "icon.ico")
os.makedirs(os.path.dirname(OUT), exist_ok=True)

S = 256
img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
d = ImageDraw.Draw(img)

# 圆角蓝底
d.rounded_rectangle((12, 12, S - 12, S - 12), radius=44,
                    fill=(18, 52, 86, 255), outline=(96, 176, 224, 255), width=5)

# 岩芯柱：四段
segs = [
    (52, 70, (190, 132, 92, 255)),
    (70, 112, (126, 158, 178, 255)),
    (112, 168, (104, 168, 132, 255)),
    (168, 210, (204, 174, 108, 255)),
]
for y0, y1, color in segs:
    d.rectangle((88, y0, 168, y1), fill=color, outline=(240, 248, 255, 255))
# 纹理
for y in range(76, 110, 8):
    d.line((92, y, 164, y + 5), fill=(255, 255, 255, 110), width=2)
for y in range(118, 166, 9):
    d.ellipse((112 + (y % 3) * 8, y, 122 + (y % 3) * 8, y + 6),
              fill=(255, 255, 255, 130))
for y in range(174, 208, 7):
    d.line((92, y, 164, y), fill=(80, 60, 20, 130), width=2)

# 标尺刻度
for i, y in enumerate(range(72, 208, 17)):
    d.line((72, y, 84, y), fill=(220, 238, 252, 255), width=3)
    if i % 2 == 0:
        d.line((172, y, 184, y), fill=(220, 238, 252, 255), width=3)

# 定位针
d.ellipse((176, 28, 220, 72), fill=(232, 84, 72, 255),
          outline=(255, 255, 255, 255), width=4)
d.ellipse((192, 44, 204, 56), fill=(255, 255, 255, 255))

img.save(OUT, sizes=[(256, 256), (128, 128), (64, 64), (48, 48),
                     (32, 32), (16, 16)])
print(OUT)
