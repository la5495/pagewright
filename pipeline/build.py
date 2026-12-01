"""把一页 blocks + 原图组装成 PPTX 页面（底图 + 图片对象 + 文字框 + 表格）。"""
from pathlib import Path

import cv2
import numpy as np
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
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
    text_h = int(max(len(g) for g in groups))
    px = crop[mask]
    # 输入是 cv2 的 BGR，转成 RGB 给 PPT 用
    color = tuple(int(c) for c in np.median(px, axis=0)[::-1]) if len(px) else None
    return text_h, color


def _ring_median(img: np.ndarray, box, ring: int = 12):
    """取框外一圈像素的中位色和离散度。"""
    h, w = img.shape[:2]
    x0, y0, x1, y1 = box
    ex0, ey0 = max(0, x0 - ring), max(0, y0 - ring)
    ex1, ey1 = min(w, x1 + ring), min(h, y1 + ring)
    outer = img[ey0:ey1, ex0:ex1]
    m = np.ones(outer.shape[:2], bool)
    m[y0 - ey0:y1 - ey0, x0 - ex0:x1 - ex0] = False
    px = outer[m]
    if len(px) == 0:
        return None, 255.0
    return np.median(px, axis=0), float(px.std(axis=0).mean())


def make_background(img_path: Path, blocks: list, out_path: Path) -> Path:
    """抹掉文字/图片/表格：小字块用邻色填充（不留 inpaint 灰块），其余 inpaint。"""
    img = _read(img_path)
    h, w = img.shape[:2]
    mask = np.zeros((h, w), np.uint8)
    page_area = float(h * w)
    for b in blocks:
        box = b.get("_text_px") if b.get("kind") != "image" else None
        x0, y0, x1, y1 = box or _bbox_px(b, w, h)
        pad = IMG_PAD + 2 if b.get("kind") == "image" else 4
        bx0, by0 = max(0, x0 - pad), max(0, y0 - pad)
        bx1, by1 = min(w, x1 + pad), min(h, y1 + pad)
        area = float((bx1 - bx0) * (by1 - by0))
        if b.get("kind") != "image" and area < page_area * 0.015:
            med, std = _ring_median(img, (bx0, by0, bx1, by1))
            if med is not None and std < 8:
                img[by0:by1, bx0:bx1] = med
                continue
        cv2.rectangle(mask, (bx0, by0), (bx1, by1), 255, -1)
    mask = cv2.dilate(mask, np.ones((5, 5), np.uint8), iterations=1)
    bg = cv2.inpaint(img, mask, 3, cv2.INPAINT_TELEA)
    _write(out_path, bg)
    return out_path


def estimate_text_width(text: str, pt: float) -> float:
    em = pt * 100 / 72
    wid = 0.0
    for ch in text:
        if ch == "\n":
            continue
        if ord(ch) > 0x2E80:
            wid += em
        elif ch == " ":
            wid += em * 0.3
        else:
            wid += em * 0.55
    return wid


def refine_text_bbox(img: np.ndarray, bbox, pad: int = 8, grow: int = 12):
    """先把框内空白边裁掉，再向外扩到文字像素边界（X/Y 双向）。"""
    h, w = img.shape[:2]
    x0, y0, x1, y1 = bbox
    ex0, ey0 = max(0, x0 - pad), max(0, y0 - pad)
    ex1, ey1 = min(w, x1 + pad), min(h, y1 + pad)
    if ex1 - ex0 < 4 or ey1 - ey0 < 4:
        return bbox
    crop = img[ey0:ey1, ex0:ex1].astype(np.int16)
    border = np.concatenate([crop[0], crop[-1], crop[:, 0], crop[:, -1]])
    bg = np.median(border, axis=0)
    fg = np.abs(crop - bg).sum(axis=2) > 60
    row_hit = fg.sum(axis=1) > max(1, (ex1 - ex0) * 0.015)
    col_hit = fg.sum(axis=0) > max(1, (ey1 - ey0) * 0.015)

    def trim(flags, a, b):
        idx = np.where(flags[a:b])[0]
        if len(idx) == 0:
            return a, b, False
        na, nb = a + int(idx[0]), a + int(idx[-1]) + 1
        up = 0
        while na > 1 and flags[na - 1] and up < grow:
            na -= 1
            up += 1
        dn = 0
        while nb < len(flags) - 1 and flags[nb] and dn < grow:
            nb += 1
            dn += 1
        return na, nb, True

    ry0, ry1, ok1 = trim(row_hit, y0 - ey0, y1 - ey0)
    rx0, rx1, ok2 = trim(col_hit, x0 - ex0, x1 - ex0)
    if not (ok1 and ok2):
        return bbox
    nx0, ny0, nx1, ny1 = ex0 + rx0, ey0 + ry0, ex0 + rx1, ey0 + ry1
    if nx1 - nx0 < 4 or ny1 - ny0 < 4:
        return bbox
    return (nx0, ny0, nx1, ny1)


def prepare_text(img: np.ndarray, b: dict, w: int, h: int) -> dict:
    bbox = refine_text_bbox(img, _to_px(b["bbox"], w, h))
    th, color = measure_text(img, bbox)
    if th is None:
        th = max(8, int((bbox[3] - bbox[1]) * 0.55))
    pt = max(MIN_PT, min(MAX_PT, th * FONT_PT_PER_PX * 1.05))
    return {"bbox": bbox, "th": th, "color": color, "pt": pt}


def normalize_font_sizes(items: list, ratio: float = 1.3) -> None:
    """同页按加粗分组，字号相近的聚成一簇，簇内取中位数字号统一。"""
    for bold in (True, False):
        group = [it for it in items if bool(it["b"].get("bold")) == bold]
        if len(group) < 2:
            continue
        group.sort(key=lambda it: it["pt"])
        clusters = [[group[0]]]
        for it in group[1:]:
            if it["pt"] / clusters[-1][-1]["pt"] <= ratio:
                clusters[-1].append(it)
            else:
                clusters.append([it])
        for cl in clusters:
            if len(cl) < 2 or cl[-1]["pt"] / cl[0]["pt"] > ratio:
                continue
            med = float(np.median([it["pt"] for it in cl]))
            for it in cl:
                it["pt"] = round(med, 1)


def set_run_font(run, name: str) -> None:
    """同时写 a:latin / a:ea / a:cs，避免中文回落宋体、字号漂移。"""
    run.font.name = name
    rPr = run._r.get_or_add_rPr()
    latin = rPr.find(qn("a:latin"))
    if latin is None:
        return
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = rPr.makeelement(qn("a:ea"), {})
        latin.addnext(ea)
    ea.set("typeface", name)
    cs = rPr.find(qn("a:cs"))
    if cs is None:
        cs = rPr.makeelement(qn("a:cs"), {})
        ea.addnext(cs)
    cs.set("typeface", name)


def add_text(slide, it: dict, w: int, h: int) -> None:
    b = it["b"]
    x0, y0, x1, y1 = it["bbox"]
    pt = it["pt"]
    color = it["color"]
    text = b.get("text", "")
    box_w = max(x1 - x0, 10)
    box_h = max(y1 - y0, 10)
    has_cjk = any(ord(ch) > 0x2E80 for ch in text)
    lines = [ln for ln in text.split("\n") if ln.strip()]
    # 竖排块：框窄而高、多行且每行短（如圆环内的「明确需求/制定标准/风险评估」）
    is_vertical = (
        box_h > box_w * 1.8
        and 1 < len(lines) <= 5
        and all(len(ln) <= 6 for ln in lines)
    )
    if is_vertical:
        wrap = False
        col_w = box_w / max(len(lines), 1)
        pt = max(MIN_PT, min(pt, col_w * FONT_PT_PER_PX * 0.95))
        box_h = max(box_h, len(lines) * (col_w + 2))
    elif "\n" in text:
        wrap = True
        line_w = max(estimate_text_width(ln, pt) for ln in lines)
        if line_w > box_w * 1.02:
            box_w = min(w - x0 - 10, int(line_w * 1.02))
        box_h = min(h - y0, max(box_h, int(len(lines) * it["th"] * 1.5)))
    elif (has_cjk and len(text) > 20) or len(text) > 60:
        wrap = True
        n_lines = max(1, int(np.ceil(estimate_text_width(text, pt) / box_w)))
        box_h = min(h - y0, max(box_h, int(n_lines * it["th"] * 1.4)))
    else:
        wrap = False
        est = estimate_text_width(text, pt)
        if est > box_w * 1.02:
            pt = max(MIN_PT, pt * box_w * 0.98 / est)
    tb = slide.shapes.add_textbox(Emu(x0 * EMU_PER_PX), Emu(y0 * EMU_PER_PX),
                                  Emu(box_w * EMU_PER_PX), Emu(box_h * EMU_PER_PX))
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.TOP if wrap else MSO_ANCHOR.MIDDLE
    if is_vertical:
        bodyPr = tf._txBody.find(qn("a:bodyPr"))
        if bodyPr is not None:
            bodyPr.set("vert", "eaVert")
    p = tf.paragraphs[0]
    p.alignment = ALIGN.get(b.get("align", "left"), PP_ALIGN.LEFT)
    run = p.add_run()
    run.text = text
    run.font.size = Pt(pt)
    run.font.bold = bool(b.get("bold"))
    set_run_font(run, DEFAULT_FONT)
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


def _cell_bg(img: np.ndarray, cx0: int, cy0: int, cx1: int, cy1: int) -> RGBColor:
    """取单元格上下边带的中位色作为底色（避开中间的文字）。"""
    band = max(2, min(5, (cy1 - cy0) // 4))
    parts = [img[cy0:cy0 + band, cx0:cx1], img[max(cy0, cy1 - band):cy1, cx0:cx1]]
    px = np.concatenate(parts).reshape(-1, 3).astype(np.int16)
    if len(px) == 0:
        return RGBColor(0xFF, 0xFF, 0xFF)
    m = np.median(px, axis=0)
    return RGBColor(int(m[2]), int(m[1]), int(m[0]))


def add_table(slide, b: dict, w: int, h: int, img: np.ndarray | None = None) -> None:
    rows = b.get("rows") or []
    if len(rows) < 2:
        return
    n_rows, n_cols = len(rows), max(len(r) for r in rows)
    x0, y0, x1, y1 = _bbox_px(b, w, h)
    shape = slide.shapes.add_table(n_rows, n_cols, Emu(x0 * EMU_PER_PX), Emu(y0 * EMU_PER_PX),
                                   Emu((x1 - x0) * EMU_PER_PX), Emu((y1 - y0) * EMU_PER_PX))
    table = shape.table
    row_h = (y1 - y0) / n_rows
    col_w = (x1 - x0) / n_cols
    for r in table.rows:
        r.height = Emu(int(row_h * EMU_PER_PX))
    for c in table.columns:
        c.width = Emu(int(col_w * EMU_PER_PX))
    pt = max(7.0, min(12.0, row_h * 0.38 * 0.72))
    for ri, row in enumerate(rows):
        for ci in range(n_cols):
            cell = table.cell(ri, ci)
            cell.text = str(row[ci]) if ci < len(row) else ""
            cell.margin_left = cell.margin_right = Emu(int(0.02 * 914400))
            cell.margin_top = cell.margin_bottom = Emu(0)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            if img is not None:
                cx0 = int(x0 + ci * col_w)
                cx1 = int(x0 + (ci + 1) * col_w)
                cy0 = int(y0 + ri * row_h)
                cy1 = int(y0 + (ri + 1) * row_h)
                cell.fill.solid()
                cell.fill.fore_color.rgb = _cell_bg(img, cx0, cy0, cx1, cy1)
            for p in cell.text_frame.paragraphs:
                p.alignment = PP_ALIGN.CENTER
                for run in p.runs:
                    run.font.size = Pt(round(pt, 1))
                    run.font.name = DEFAULT_FONT
                    run.font.bold = ri == 0
                    if ri == 0:
                        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)


def add_page(prs: Presentation, img_path: Path, blocks: list) -> None:
    img = _read(img_path)
    h, w = img.shape[:2]
    blocks = [dict(b) for b in blocks]
    for b in blocks:
        if b.get("kind") == "image":
            b["_px"] = expand_image_bbox(img, _to_px(b["bbox"], w, h))
        elif b.get("kind") in TEXT_KINDS and b.get("text"):
            b["_text_px"] = refine_text_bbox(img, _to_px(b["bbox"], w, h))
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    bg = make_background(img_path, blocks, WORK_DIR / "bg" / f"{img_path.parent.name}_{img_path.stem}.png")
    slide.shapes.add_picture(str(bg), 0, 0, width=Emu(PAGE_W * EMU_PER_PX))

    for b in blocks:
        if b.get("kind") == "table":
            add_table(slide, b, w, h, img)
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
    texts = []
    for b in blocks:
        if b.get("kind") in TEXT_KINDS and b.get("text"):
            it = prepare_text(img, b, w, h)
            it["b"] = b
            texts.append(it)
    normalize_font_sizes(texts)
    for it in texts:
        add_text(slide, it, w, h)


def new_presentation() -> Presentation:
    prs = Presentation()
    prs.slide_width = Emu(PAGE_W * EMU_PER_PX)
    prs.slide_height = Emu(PAGE_H * EMU_PER_PX)
    return prs

