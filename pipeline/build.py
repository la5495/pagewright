"""把一页 blocks + 原图组装成 PPTX 页面（底图 + 图片对象 + 文字框 + 表格）。"""
from pathlib import Path

import cv2
import numpy as np
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Emu, Pt

from .config import (
    DEFAULT_FONT, EMU_PER_PX, FONT_PT_PER_PX, MAX_PT, MIN_PT,
    PAGE_H, PAGE_W, WORK_DIR,
)

TEXT_KINDS = {"title", "subtitle", "body", "label"}
ALIGN = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
IMG_PAD = 4          # 图片区向外扩，避免边缘漏底图
BG_DILATE = 9        # 底图 mask 膨胀


def _read(path: Path) -> np.ndarray:
    data = np.fromfile(str(path), dtype=np.uint8)
    return cv2.imdecode(data, cv2.IMREAD_COLOR)


def _write(path: Path, img: np.ndarray) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    ok, buf = cv2.imencode(".png", img)
    if not ok:
        raise RuntimeError("encode failed")
    buf.tofile(str(path))


def _to_px(bbox, w: int, h: int):
    x0, y0, x1, y1 = bbox
    return (int(x0 / 1000 * w), int(y0 / 1000 * h), int(x1 / 1000 * w), int(y1 / 1000 * h))


def _rgb(hexstr: str) -> RGBColor:
    s = (hexstr or "").strip().lstrip("#")
    if len(s) != 6:
        return RGBColor(0x22, 0x22, 0x22)
    return RGBColor(int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))


def measure_text(img: np.ndarray, bbox) -> tuple:
    """在 bbox 内测文字的实际像素高度和主色，返回 (h_px, (r,g,b))。"""
    h, w = img.shape[:2]
    x0, y0, x1, y1 = [max(0, v) for v in bbox]
    x1, y1 = min(w, x1), min(h, y1)
    if x1 - x0 < 2 or y1 - y0 < 2:
        return None, None
    crop = img[y0:y1, x0:x1].astype(np.int16)
    gray_u8 = crop.mean(axis=2).astype(np.uint8)
    # Otsu 分前景/背景；按整页底色决定文字是深色还是浅色
    thr, bw = cv2.threshold(gray_u8, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
    dark_text = float(img.mean()) > 100
    mask = (bw == 0) if dark_text else (bw == 255)
    ratio = float(mask.mean())
    if ratio > 0.7 or ratio < 0.02:
        return None, None
    rows = mask.sum(axis=1)
    thr = max(2, int((x1 - x0) * 0.02))
    ys = np.where(rows > thr)[0]
    if len(ys) == 0:
        return None, None
    groups = [g for g in np.split(ys, np.where(np.diff(ys) > 3)[0] + 1) if len(g) >= 3]
    if not groups:
        return None, None
    text_h = int(np.median([len(g) for g in groups]))
    px = crop[mask]
    # 输入是 cv2 的 BGR，转成 RGB 给 PPT 用
    color = tuple(int(c) for c in np.median(px, axis=0)[::-1]) if len(px) else None
    return text_h, color


def make_background(img_path: Path, blocks: list, out_path: Path) -> Path:
    """把文字/图片/表格区域全部抹掉，得到无字底图。"""
    img = _read(img_path)
    h, w = img.shape[:2]
    mask = np.zeros((h, w), np.uint8)
    for b in blocks:
        x0, y0, x1, y1 = _bbox_px(b, w, h)
        pad = IMG_PAD + 2 if b.get("kind") == "image" else 6
        cv2.rectangle(mask, (x0 - pad, y0 - pad), (x1 + pad, y1 + pad), 255, -1)
    mask = cv2.dilate(mask, np.ones((BG_DILATE, BG_DILATE), np.uint8), iterations=1)
    bg = cv2.inpaint(img, mask, 5, cv2.INPAINT_TELEA)
    _write(out_path, bg)
    return out_path


def add_text(slide, b: dict, img: np.ndarray, w: int, h: int) -> None:
    x0, y0, x1, y1 = _to_px(b["bbox"], w, h)
    text_h, color = measure_text(img, (x0, y0, x1, y1))
    if text_h is None:
        text_h = max(y1 - y0, 8)
    pt = text_h * FONT_PT_PER_PX * 0.95
    pt = max(MIN_PT, min(MAX_PT, pt))
    tb = slide.shapes.add_textbox(Emu(x0 * EMU_PER_PX), Emu(y0 * EMU_PER_PX),
                                  Emu(max(x1 - x0, 10) * EMU_PER_PX), Emu(max(y1 - y0, 10) * EMU_PER_PX))
    tf = tb.text_frame
    tf.word_wrap = False
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = ALIGN.get(b.get("align", "left"), PP_ALIGN.LEFT)
    run = p.add_run()
    run.text = b.get("text", "")
    run.font.size = Pt(round(pt, 1))
    run.font.bold = bool(b.get("bold"))
    run.font.name = DEFAULT_FONT
    run.font.color.rgb = RGBColor(*color) if color else _rgb(b.get("color"))


def _bbox_px(b: dict, w: int, h: int):
    return b.get("_px") or _to_px(b["bbox"], w, h)


def expand_image_bbox(img: np.ndarray, bbox, step: int = 4, max_grow: int = 180):
    """图片区域向外扩到内容边界（文字区域随后会被抹掉，所以可以放心扩）。"""
    h, w = img.shape[:2]
    x0, y0, x1, y1 = bbox
    samples = np.concatenate([
        img[0:12, 0:12].reshape(-1, 3), img[0:12, w - 12:w].reshape(-1, 3),
        img[h - 12:h, 0:12].reshape(-1, 3), img[h - 12:h, w - 12:w].reshape(-1, 3),
    ])
    bg = np.median(samples, axis=0).astype(np.int16)

    def ratio(px):
        d = np.abs(px.astype(np.int16) - bg).sum(axis=1)
        return float((d > 40).mean())

    grown = 0
    while grown < max_grow and y0 - step > 0 and ratio(img[y0 - step:y0, x0:x1].reshape(-1, 3)) > 0.35:
        y0 -= step
        grown += step
    grown = 0
    while grown < max_grow and y1 + step < h and ratio(img[y1:y1 + step, x0:x1].reshape(-1, 3)) > 0.35:
        y1 += step
        grown += step
    grown = 0
    while grown < max_grow and x0 - step > 0 and ratio(img[y0:y1, x0 - step:x0].reshape(-1, 3)) > 0.35:
        x0 -= step
        grown += step
    grown = 0
    while grown < max_grow and x1 + step < w and ratio(img[y0:y1, x1:x1 + step].reshape(-1, 3)) > 0.35:
        x1 += step
        grown += step
    return (x0, y0, x1, y1)


def add_image(slide, b: dict, img_path: Path, w: int, h: int, idx: int, text_boxes: list = ()) -> None:
    x0, y0, x1, y1 = _bbox_px(b, w, h)
    x0, y0 = max(0, x0 - IMG_PAD), max(0, y0 - IMG_PAD)
    x1, y1 = min(w, x1 + IMG_PAD), min(h, y1 + IMG_PAD)
    crop = _read(img_path)[y0:y1, x0:x1].copy()
    if crop.size == 0:
        return
    # 图片区域压到文字时，先把文字从裁切图里抹掉（文字随后由文本框叠上去）
    mask = np.zeros(crop.shape[:2], np.uint8)
    for (tx0, ty0, tx1, ty1) in text_boxes:
        ox0, oy0 = max(tx0, x0), max(ty0, y0)
        ox1, oy1 = min(tx1, x1), min(ty1, y1)
        if ox1 > ox0 and oy1 > oy0:
            cv2.rectangle(mask, (ox0 - x0, oy0 - y0), (ox1 - x0, oy1 - y0), 255, -1)
    if mask.any():
        mask = cv2.dilate(mask, np.ones((5, 5), np.uint8), iterations=1)
        crop = cv2.inpaint(crop, mask, 3, cv2.INPAINT_TELEA)
    out = WORK_DIR / "images" / f"{img_path.parent.name}_{img_path.stem}_{idx}.png"
    out.parent.mkdir(parents=True, exist_ok=True)
    _write(out, crop)
    slide.shapes.add_picture(str(out), Emu(x0 * EMU_PER_PX), Emu(y0 * EMU_PER_PX),
                             Emu((x1 - x0) * EMU_PER_PX), Emu((y1 - y0) * EMU_PER_PX))


def add_table(slide, b: dict, w: int, h: int) -> None:
    rows = b.get("rows") or []
    if len(rows) < 2:
        return
    n_rows, n_cols = len(rows), max(len(r) for r in rows)
    x0, y0, x1, y1 = _bbox_px(b, w, h)
    shape = slide.shapes.add_table(n_rows, n_cols, Emu(x0 * EMU_PER_PX), Emu(y0 * EMU_PER_PX),
                                   Emu((x1 - x0) * EMU_PER_PX), Emu((y1 - y0) * EMU_PER_PX))
    table = shape.table
    for ri, row in enumerate(rows):
        for ci in range(n_cols):
            cell = table.cell(ri, ci)
            cell.text = str(row[ci]) if ci < len(row) else ""
            for p in cell.text_frame.paragraphs:
                p.alignment = PP_ALIGN.CENTER
                for run in p.runs:
                    run.font.size = Pt(9)
                    run.font.name = DEFAULT_FONT
                    run.font.bold = ri == 0


def add_page(prs: Presentation, img_path: Path, blocks: list) -> None:
    img = _read(img_path)
    h, w = img.shape[:2]
    blocks = [dict(b) for b in blocks]
    for b in blocks:
        if b.get("kind") == "image":
            b["_px"] = expand_image_bbox(img, _to_px(b["bbox"], w, h))
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    bg = make_background(img_path, blocks, WORK_DIR / "bg" / f"{img_path.parent.name}_{img_path.stem}.png")
    slide.shapes.add_picture(str(bg), 0, 0, width=Emu(PAGE_W * EMU_PER_PX))

    for b in blocks:
        if b.get("kind") == "table":
            add_table(slide, b, w, h)
    text_boxes_px = [
        _to_px(b["bbox"], w, h)
        for b in blocks
        if b.get("kind") in TEXT_KINDS and b.get("text")
    ]
    img_i = 0
    for b in blocks:
        if b.get("kind") == "image":
            add_image(slide, b, img_path, w, h, img_i, text_boxes_px)
            img_i += 1
    for b in blocks:
        if b.get("kind") in TEXT_KINDS and b.get("text"):
            add_text(slide, b, img, w, h)


def new_presentation() -> Presentation:
    prs = Presentation()
    prs.slide_width = Emu(PAGE_W * EMU_PER_PX)
    prs.slide_height = Emu(PAGE_H * EMU_PER_PX)
    return prs

