"""把一页 blocks + 原图组装成 PPTX 页面（底图 + 图片对象 + 文字框 + 表格）。"""
from pathlib import Path

import cv2
import numpy as np
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Emu, Pt

from .config import (
    DEFAULT_FONT, EMU_PER_PX, FONT_HEIGHT_RATIO, FONT_PT_PER_PX,
    MAX_PT, MIN_PT, PAGE_H, PAGE_W, WORK_DIR,
)

TEXT_KINDS = {"title", "subtitle", "body", "label"}
ALIGN = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}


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


def make_background(img_path: Path, blocks: list, out_path: Path) -> Path:
    """把文字/图片/表格区域全部抹掉，得到无字底图。"""
    img = _read(img_path)
    h, w = img.shape[:2]
    mask = np.zeros((h, w), np.uint8)
    for b in blocks:
        x0, y0, x1, y1 = _to_px(b["bbox"], w, h)
        cv2.rectangle(mask, (x0, y0), (x1, y1), 255, -1)
    mask = cv2.dilate(mask, np.ones((7, 7), np.uint8), iterations=1)
    bg = cv2.inpaint(img, mask, 5, cv2.INPAINT_TELEA)
    _write(out_path, bg)
    return out_path


def add_text(slide, b: dict, w: int, h: int) -> None:
    x0, y0, x1, y1 = _to_px(b["bbox"], w, h)
    px_h = max(y1 - y0, 8)
    pt = px_h * FONT_PT_PER_PX * FONT_HEIGHT_RATIO
    pt = max(MIN_PT, min(MAX_PT, pt))
    tb = slide.shapes.add_textbox(Emu(x0 * EMU_PER_PX), Emu(y0 * EMU_PER_PX),
                                  Emu((x1 - x0) * EMU_PER_PX), Emu((y1 - y0) * EMU_PER_PX))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = ALIGN.get(b.get("align", "left"), PP_ALIGN.LEFT)
    run = p.add_run()
    run.text = b.get("text", "")
    run.font.size = Pt(pt)
    run.font.bold = bool(b.get("bold"))
    run.font.name = DEFAULT_FONT
    run.font.color.rgb = _rgb(b.get("color"))


def add_image(slide, b: dict, img_path: Path, w: int, h: int, idx: int) -> None:
    x0, y0, x1, y1 = _to_px(b["bbox"], w, h)
    crop = _read(img_path)[max(y0, 0):y1, max(x0, 0):x1]
    if crop.size == 0:
        return
    out = WORK_DIR / "images" / f"{img_path.stem}_{idx}.png"
    out.parent.mkdir(parents=True, exist_ok=True)
    _write(out, crop)
    slide.shapes.add_picture(str(out), Emu(x0 * EMU_PER_PX), Emu(y0 * EMU_PER_PX),
                             Emu((x1 - x0) * EMU_PER_PX), Emu((y1 - y0) * EMU_PER_PX))


def add_table(slide, b: dict, w: int, h: int) -> None:
    rows = b.get("rows") or []
    if len(rows) < 2:
        return
    n_rows, n_cols = len(rows), max(len(r) for r in rows)
    x0, y0, x1, y1 = _to_px(b["bbox"], w, h)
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
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    bg = make_background(img_path, blocks, WORK_DIR / "bg" / f"{img_path.stem}.png")
    slide.shapes.add_picture(str(bg), 0, 0, width=Emu(PAGE_W * EMU_PER_PX))

    img_i = 0
    for b in blocks:
        if b.get("kind") == "table":
            add_table(slide, b, w, h)
    for b in blocks:
        if b.get("kind") == "image":
            add_image(slide, b, img_path, w, h, img_i)
            img_i += 1
    for b in blocks:
        if b.get("kind") in TEXT_KINDS and b.get("text"):
            add_text(slide, b, w, h)


def new_presentation() -> Presentation:
    prs = Presentation()
    prs.slide_width = Emu(PAGE_W * EMU_PER_PX)
    prs.slide_height = Emu(PAGE_H * EMU_PER_PX)
    return prs
