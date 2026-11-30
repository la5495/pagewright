"""诊断：对比原图与导出图里同一文字块的垂直范围，量化字号偏差与位置偏移。"""
import json
from pathlib import Path

import cv2
import numpy as np

ROOT = Path(r"D:\dsh\面试区\pagewright")
PAGES = Path(r"D:\dsh\面试区\pages")
QA = ROOT / "work" / "qa"
CACHE = ROOT / "work" / "elements"


def load(p):
    return cv2.imdecode(np.fromfile(str(p), dtype=np.uint8), cv2.IMREAD_COLOR)


def text_rows(img, box):
    h, w = img.shape[:2]
    x0, y0, x1, y1 = [int(v) for v in box]
    x0, y0 = max(0, x0), max(0, y0)
    x1, y1 = min(w, x1), min(h, y1)
    if x1 - x0 < 4 or y1 - y0 < 4:
        return None
    crop = img[y0:y1, x0:x1].astype(np.int16)
    g = crop.mean(axis=2)
    border = np.concatenate([g[0], g[-1], g[:, 0], g[:, -1]])
    bg = float(np.median(border))
    m = g < bg - 55 if bg > 128 else g > bg + 55
    rows = m.sum(axis=1)
    ys = np.where(rows > max(1, (x1 - x0) * 0.02))[0]
    if len(ys) == 0:
        return None
    return y0 + int(ys[0]), y0 + int(ys[-1]) + 1


def report(set_name, page, min_h=14):
    blocks = json.loads((CACHE / f"{set_name}_p{page:02d}.json").read_text(encoding="utf-8"))["blocks"]
    orig = load(PAGES / set_name / f"p{page:02d}.jpg")
    conv = load(QA / set_name / f"s{page:02d}.png")
    h, w = orig.shape[:2]
    rows = []
    for b in blocks:
        if b.get("kind") not in ("title", "subtitle", "body", "label"):
            continue
        x0, y0, x1, y1 = b["bbox"]
        box = (x0 / 1000 * w, y0 / 1000 * h, x1 / 1000 * w, y1 / 1000 * h)
        a = text_rows(orig, box)
        c = text_rows(conv, box)
        if not a or not c:
            continue
        oh = a[1] - a[0]
        ch = c[1] - c[0]
        if oh < min_h:
            continue
        rows.append((b.get("text", "")[:12], oh, ch, round(ch / oh, 3), a[0], c[0]))
    print(f"\n=== {set_name} P{page:02d} ===")
    print(f"{'文字':14} {'原高':>5} {'转高':>5} {'比例':>6} {'原top':>6} {'转top':>6} {'偏移':>5}")
    ratios = []
    for t, oh, ch, r, ao, co in rows[:20]:
        ratios.append(r)
        print(f"{t:14} {oh:5d} {ch:5d} {r:6.2f} {ao:6d} {co:6d} {co - ao:5d}")
    if ratios:
        print(f"平均高度比 {sum(ratios)/len(ratios):.3f}  中位数 {np.median(ratios):.3f}")


report("测试2", 3)
report("测试1", 8)
report("测试1", 1)
