"""在线 Demo：上传 PDF → 后台转换 → 轮询进度 → 下载可编辑 PPTX。

启动：
    pip install -r requirements.txt
    uvicorn app:app --host 0.0.0.0 --port 8011
"""
import shutil
import tempfile
import threading
import uuid
from pathlib import Path

import fitz  # PyMuPDF
from fastapi import FastAPI, File, HTTPException, Response, UploadFile
from fastapi.responses import HTMLResponse

from pipeline.build import add_page, new_presentation
from pipeline.config import PAGE_W, ROOT
from pipeline.vlm import parse_page

app = FastAPI(title="PDF → 可编辑 PPTX")

JOBS: dict = {}

HTML = """<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>PDF 转可编辑 PPTX</title>
<style>
 body{font-family:system-ui,-apple-system,"Microsoft YaHei",sans-serif;background:#f5f6f8;margin:0;padding:40px 16px;color:#1f2329}
 .card{max-width:640px;margin:0 auto;background:#fff;border-radius:12px;padding:32px;box-shadow:0 6px 24px rgba(0,0,0,.06)}
 h1{font-size:22px;margin:0 0 8px} p{color:#646a73;font-size:14px;line-height:1.7}
 .drop{border:2px dashed #c9cdd4;border-radius:10px;padding:28px;text-align:center;margin:20px 0}
 input[type=file]{margin:8px 0}
 button{background:#1f6feb;color:#fff;border:0;border-radius:8px;padding:10px 22px;font-size:15px;cursor:pointer}
 button:disabled{opacity:.5;cursor:wait}
 #msg{font-size:14px;margin-top:14px;color:#646a73;min-height:22px}
 .bar{height:6px;background:#e5e8ec;border-radius:3px;overflow:hidden;margin:14px 0 6px;display:none}
 .bar i{display:block;height:100%;width:0;background:#1f6feb;transition:width .3s}
</style></head><body>
<div class="card">
 <h1>PDF 画册 → 可编辑 PPTX</h1>
 <p>上传图片版 PDF（每页一张页面图），下载转换后的 PPTX：文字、图片、表格均为独立对象，可单独编辑。</p>
 <form id="f">
  <div class="drop">
   <input type="file" id="file" accept=".pdf" required>
   <div><button id="btn" type="submit">开始转换</button></div>
   <div class="bar" id="bar"><i></i></div>
   <div id="msg">每页约需 30–90 秒，页数越多越久</div>
  </div>
 </form>
</div>
<script>
document.getElementById('f').addEventListener('submit', async e=>{
  e.preventDefault();
  const f = document.getElementById('file').files[0];
  if(!f) return;
  const btn = document.getElementById('btn'), msg = document.getElementById('msg');
  const bar = document.getElementById('bar'), fill = bar.querySelector('i');
  btn.disabled = true; msg.textContent = '正在上传…'; bar.style.display = 'block'; fill.style.width = '2%';
  try{
    const fd = new FormData(); fd.append('file', f);
    const r = await fetch('/convert', {method:'POST', body:fd});
    if(!r.ok) throw new Error(await r.text());
    const {job} = await r.json();
    const timer = setInterval(async ()=>{
      try{
        const p = await (await fetch('/progress/' + job)).json();
        if(p.state === 'running'){
          const pct = p.total ? Math.max(5, Math.round(p.page / p.total * 100)) : 10;
          fill.style.width = pct + '%';
          msg.textContent = p.total ? `正在处理第 ${p.page}/${p.total} 页…` : '正在处理…';
        } else if(p.state === 'done'){
          clearInterval(timer); fill.style.width = '100%';
          msg.textContent = '完成，正在下载…';
          window.location = '/download/' + job;
          btn.disabled = false;
        } else if(p.state === 'error'){
          clearInterval(timer); msg.textContent = '失败：' + p.error;
          btn.disabled = false;
        }
      }catch(err){ /* 轮询失败忽略 */ }
    }, 2000);
  }catch(err){
    msg.textContent = '失败：' + err.message; btn.disabled = false;
  }
});
</script></body></html>"""


def _process(job: str, pdf_path: Path, tmp: Path) -> None:
    try:
        doc = fitz.open(pdf_path)
        total = doc.page_count
        JOBS[job] = {"state": "running", "page": 0, "total": total}
        prs = new_presentation()
        for i, page in enumerate(doc):
            JOBS[job]["page"] = i + 1      # 正在处理第 i+1 页
            zoom = PAGE_W / page.rect.width
            pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom))
            img_path = tmp / f"p{i + 1:02d}.png"
            pix.save(img_path)
            blocks = parse_page(img_path, use_cache=False)["blocks"]
            add_page(prs, img_path, blocks)
            JOBS[job]["page"] = i + 1
        out_dir = ROOT / "outputs"
        out_dir.mkdir(parents=True, exist_ok=True)
        out = out_dir / f"{job}.pptx"
        prs.save(out)
        JOBS[job] = {"state": "done", "page": total, "total": total, "file": str(out)}
    except Exception as e:  # noqa: BLE001
        JOBS[job] = {"state": "error", "error": f"{type(e).__name__}: {e}"}
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


@app.get("/", response_class=HTMLResponse)
def index():
    return HTML


@app.post("/convert")
def convert(file: UploadFile = File(...)):
    tmp = Path(tempfile.mkdtemp(prefix="pdf2pptx_"))
    pdf_path = tmp / "input.pdf"
    with open(pdf_path, "wb") as fh:
        shutil.copyfileobj(file.file, fh)
    if pdf_path.stat().st_size == 0:
        shutil.rmtree(tmp, ignore_errors=True)
        raise HTTPException(400, "空文件")
    job = uuid.uuid4().hex[:8]
    JOBS[job] = {"state": "queued", "page": 0, "total": 0}
    threading.Thread(target=_process, args=(job, pdf_path, tmp), daemon=True).start()
    return {"job": job}


@app.get("/progress/{job}")
def progress(job: str):
    return JOBS.get(job, {"state": "missing"})


@app.get("/download/{job}")
def download(job: str):
    info = JOBS.get(job)
    if not info or info.get("state") != "done":
        raise HTTPException(404, "任务未完成")
    data = Path(info["file"]).read_bytes()
    return Response(content=data,
                    media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                    headers={"Content-Disposition": 'attachment; filename="converted.pptx"'})
