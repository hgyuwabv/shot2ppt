# -*- coding: utf-8 -*-
"""生成 shot2ppt 的图标：深色圆角底 + 两张叠放的截图卡片 + 紫色播放键。"""
from pathlib import Path
from PIL import Image, ImageDraw

HERE = Path(__file__).resolve().parent
S = 256

img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
d = ImageDraw.Draw(img)

# 底板
d.rounded_rectangle([0, 0, S - 1, S - 1], radius=58, fill="#1C1C1E")

# 后面的卡片（错位，代表"连续多张"）
d.rounded_rectangle([62, 74, 202, 170], radius=14, fill="#4B4658")
# 中间那张
d.rounded_rectangle([50, 62, 190, 158], radius=14, fill="#8C86A0")
# 最上面那张（白）
d.rounded_rectangle([38, 50, 178, 146], radius=14, fill="#FFFFFF")

# 卡片里的内容线条
for i, (y, x2) in enumerate([(78, 150), (92, 138), (106, 156)]):
    d.rounded_rectangle([56, y, x2, y + 8], radius=4, fill="#D6D2DE" if i < 2 else "#C2BDCC")

# 紫色播放键
d.ellipse([152, 136, 220, 204], fill="#8000FF")
d.polygon([(174, 155), (174, 185), (196, 170)], fill="#FFFFFF")

img.save(HERE / "shot2ppt.ico",
         sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
img.save(HERE / "shot2ppt.png")
print("icon written:", HERE / "shot2ppt.ico")
