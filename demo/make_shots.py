# -*- coding: utf-8 -*-
"""造几张模拟截图，故意让文件名顺序与修改时间顺序不一致，用来验证排序。"""
import os
import time
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

OUT = Path(__file__).resolve().parent / "shots"
OUT.mkdir(parents=True, exist_ok=True)

BG = ["#F5F2EC", "#E8EFF7", "#F7EEE8", "#EAF3EC", "#F0EAF7", "#F3F3F3"]
ACC = ["#1A1A1A", "#2B5D8C", "#8C4B2B", "#2E6B45", "#5B3E8C", "#444444"]
FONT = "C:/Windows/Fonts/msyh.ttc"

# (文件名序号, 说明, 实际创建顺序) —— 创建顺序即 mtime 顺序
plan = [
    (3, "第三步 导出 PDF", 1),
    (1, "第一步 打开源文件", 2),
    (5, "第五步 检查封面", 3),
    (2, "第二步 调整版心", 4),
    (6, "第六步 归档交付", 5),
    (4, "第四步 插入插图", 6),
]

order = sorted(plan, key=lambda x: x[2])
for idx, label, _ in order:
    img = Image.new("RGB", (1920, 1080), BG[idx % len(BG)])
    d = ImageDraw.Draw(img)
    # 模拟截图里的窗口边框
    d.rectangle([80, 80, 1840, 1000], outline="#D0D0D0", width=3)
    d.rectangle([80, 80, 1840, 170], fill="#FFFFFF", outline="#D0D0D0", width=3)
    for i, c in enumerate(["#E36C6C", "#E3B96C", "#7CC38A"]):
        d.ellipse([120 + i * 46, 112, 148 + i * 46, 140], fill=c)

    f_big = ImageFont.truetype(FONT, 300)
    f_mid = ImageFont.truetype(FONT, 64)
    d.text((180, 300), f"{idx:02d}", font=f_big, fill=ACC[idx % len(ACC)])
    d.text((200, 700), label, font=f_mid, fill="#555555")
    d.text((200, 900), "shot_%02d.png" % idx, font=ImageFont.truetype(FONT, 40), fill="#AAAAAA")

    p = OUT / f"shot_{idx:02d}.png"
    img.save(p)
    time.sleep(0.35)   # 保证 mtime 有明显间隔，模拟"连续截图"
    print("created", p.name, p.stat().st_mtime)

print("\nmtime 顺序:", [p.name for p in sorted(OUT.iterdir(), key=lambda x: x.stat().st_mtime)])
print("文件名顺序:", [p.name for p in sorted(OUT.iterdir(), key=lambda x: x.name)])
