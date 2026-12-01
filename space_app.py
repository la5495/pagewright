"""ModelScope 创空间入口（Gradio 版）。

本地开发用 app.py（FastAPI）；创空间只认 Gradio/Streamlit 默认 app.py，所以单独提供本文件。
"""
import tempfile
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

import fitz  # PyMuPDF
import gradio as gr

from pipeline.build import add_page, new_presentation
from pipeline.config import PAGE_W
from pipeline.vlm import parse_page

MAX_WORKERS = 3


def convert_pdf(file, progress=gr.Progress()):
    if file is None:
        raise gr.Error("请先上传一个 PDF 文件")
    tmp = Path(tempfile.mkdtemp(prefix="pagewright_"))
    doc = fitz.open(file.name)
    total = doc.page_count
    if total == 0:
        raise gr.Error("PDF 没有页面")

    # 1) 先渲染所有页（快）
    imgs = []
    for i, page in enumerate(doc):
        zoom = PAGE_W / page.rect.width
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom))
        img_path = tmp / f"p{i + 1:02d}.png"
        pix.save(img_path)
        imgs.append(img_path)

    # 2) 并发调用视觉模型（每页一次，3 路）
    progress(0.02, desc=f"已渲染 {total} 页，开始识别")
    blocks_map = {}
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as ex:
        futures = {ex.submit(parse_page, p, False): p for p in imgs}
        done = 0
        for fut in as_completed(futures):
            done += 1
            progress(0.05 + 0.9 * done / total, desc=f"识别完成 {done}/{total} 页")
            blocks_map[futures[fut]] = fut.result()["blocks"]

    # 3) 按原顺序组装
    prs = new_presentation()
    for idx, p in enumerate(imgs):
        add_page(prs, p, blocks_map[p])
        progress(0.95 + 0.05 * (idx + 1) / total, desc=f"组装 {idx + 1}/{total} 页")

    out = tmp / "converted.pptx"
    prs.save(out)
    return str(out)


CSS = """
.gradio-container {max-width: 960px !important;}
footer {display:none !important;}
"""

with gr.Blocks(title="pagewright", theme=gr.themes.Soft(), css=CSS) as demo:
    gr.Markdown(
        """
# pagewright

**把设计稿导出的图片版 PDF 画册，还原成可编辑 PPTX。**

文字变成原生文本框、图片变成独立对象、表格变成原生表格——不是整页截图。
"""
    )
    with gr.Row():
        with gr.Column(scale=3):
            pdf_in = gr.File(label="上传 PDF（每页一张页面图）", file_types=[".pdf"])
        with gr.Column(scale=2):
            gr.Markdown(
                """
- 每页约 30–60 秒，多页并发识别
- 建议先上传 1–3 页的样例
- 输出：文字可改、图片可拖、表格可编辑
"""
            )
    run_btn = gr.Button("开始转换", variant="primary")
    pdf_out = gr.File(label="下载 PPTX")

    run_btn.click(convert_pdf, inputs=pdf_in, outputs=pdf_out)

    gr.Markdown(
        """
---
处理流程：PDF 渲染 → 视觉模型识别版面（并发）→ 底图重建 → python-pptx 组装。
源码与逐页还原报告：<https://github.com/LA5495/pagewright>
"""
    )

if __name__ == "__main__":
    demo.launch()
