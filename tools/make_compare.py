"""生成「原图 vs 转换结果」左右对比图。"""
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

ROOT = Path(r"D:\dsh\面试区\pagewright")
PAGES = Path(r"D:\dsh\面试区\pages")
QA = ROOT / "work" / "qa"
OUT = ROOT / "docs" / "compare"
OUT.mkdir(parents=True, exist_ok=True)
FONT = r"C:\Windows\Fonts\msyhbd.ttc"

pairs = [
    ("测试2", 1, "封面"),
    ("测试2", 3, "目录页"),
    ("测试1", 8, "参数表"),
    ("测试3", 8, "图表页"),
]

for set_name, page, label in pairs:
    src = Image.open(PAGES / set_name / f"p{page:02d}.jpg").convert("RGB")
    conv = Image.open(QA / set_name / f"s{page:02d}.png").convert("RGB")
    if conv.size != src.size:
        conv = conv.resize(src.size, Image.LANCZOS)
    w, h = src.size
    gap = 24
    top = 64
    canvas = Image.new("RGB", (w * 2 + gap + 40, h + top + 40), (245, 246, 248))
    canvas.paste(src, (20, top))
    canvas.paste(conv, (20 + w + gap, top))
    d = ImageDraw.Draw(canvas)
    font = ImageFont.truetype(FONT, 26)
    small = ImageFont.truetype(FONT, 18)
    d.text((20 + 6, 18), "原图（PDF 页面）", font=font, fill=(31, 35, 41))
    d.text((20 + w + gap + 6, 18), "转换后（PPTX 导出）", font=font, fill=(31, 35, 41))
    d.text((20, h + top + 10), f"{set_name} P{page:02d} · {label}", font=small, fill=(100, 106, 115))
    out = OUT / f"{set_name}_P{page:02d}_{label}.png"
    canvas.save(out, quality=90)
    print("saved", out.name, canvas.size)
