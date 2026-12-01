"""ModelScope 创空间入口（Gradio 版）。

本地开发用 app.py（FastAPI）；创空间只认 Gradio/Streamlit 默认 app.py，所以单独提供本文件。
"""
import shutil
import tempfile
from pathlib import Path

import fitz  # PyMuPDF
import gradio as gr

from pipeline.build import add_page, new_presentation
from pipeline.config import PAGE_W
from pipeline.vlm import parse_page


def convert_pdf(file, progress=gr.Progress()):
    if file is None:
        raise gr.Error("请先上传一个 PDF 文件")
    tmp = Path(tempfile.mkdtemp(prefix="pagewright_"))
    try:
        doc = fitz.open(file.name)
        total = doc.page_count
        if total == 0:
            raise gr.Error("PDF 没有页面")
        prs = new_presentation()
        for i, page in enumerate(doc):
            progress(i / total, desc=f"正在处理第 {i + 1}/{total} 页")
            zoom = PAGE_W / page.rect.width
            pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom))
            img_path = tmp / f"p{i + 1:02d}.png"
            pix.save(img_path)
            blocks = parse_page(img_path, use_cache=False)["blocks"]
            add_page(prs, img_path, blocks)
        out = tmp / "converted.pptx"
        prs.save(out)
        return str(out)
    finally:
        pass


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
- 单页约 30–90 秒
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
处理流程：PDF 渲染 → 视觉模型识别版面 → 底图重建 → python-pptx 组装。
源码与逐页还原报告：<https://github.com/LA5495/pagewright>
"""
    )

if __name__ == "__main__":
    demo.launch()
