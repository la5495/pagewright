"""粗略预览：按 blocks 在底图上重画文字，用于快速检查布局（非 PowerPoint 真实渲染）。"""
import json
import sys
from pathlib import Path

import cv2
import numpy as np
from PIL import Image, ImageFont, ImageDraw

ROOT = Path(r"D:\dsh\面试区\pagewright")
sys.path.insert(0, str(ROOT))
from pipeline.build import measure_text  # noqa: E402

FONT_PATH = r"C:\Windows\Fonts\msyh.ttc"
FONT_BOLD = r"C:\Windows\Fonts\msyhbd.ttc"
TEXT_KINDS = {"title", "subtitle", "body", "label"}

name = sys.argv[1]
src_img = sys.argv[2]
blocks = json.loads((ROOT / "work" / "elements" / f"{name}.json").read_text(encoding="utf-8"))["blocks"]
bg = Image.open(ROOT / "work" / "bg" / f"{name}.png").convert("RGB")
arr_bgr = cv2.imdecode(np.fromfile(src_img, dtype=np.uint8), cv2.IMREAD_COLOR)
W, H = bg.size
draw = ImageDraw.Draw(bg)
for b in blocks:
    if b.get("kind") not in TEXT_KINDS:
        continue
    x0, y0, x1, y1 = [v / 1000 for v in b["bbox"]]
    box = (int(x0 * W), int(y0 * H), int(x1 * W), int(y1 * H))
    th, color = measure_text(arr_bgr, box)
    if th is None:
        th = max(box[3] - box[1], 8)
    pt = th * 0.72 * 0.95
    font_px = max(int(pt * 100 / 72), 6)
    fp = FONT_BOLD if b.get("bold") else FONT_PATH
    try:
        font = ImageFont.truetype(fp, font_px)
    except Exception:
        font = ImageFont.load_default()
    fill = tuple(color) if color else (34, 34, 34)
    draw.text((box[0], box[1]), b.get("text", ""), font=font, fill=fill)
bg.save(ROOT / "work" / f"preview_{name}.png")
print("saved", ROOT / "work" / f"preview_{name}.png")
