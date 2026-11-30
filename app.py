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
from fastapi.staticfiles import StaticFiles

from pipeline.build import add_page, new_presentation
from pipeline.config import PAGE_W, ROOT
from pipeline.vlm import parse_page

app = FastAPI(title="PDF → 可编辑 PPTX")
app.mount("/static", StaticFiles(directory=ROOT / "docs"), name="static")

JOBS: dict = {}

HTML = """<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>PDF 画册 → 可编辑 PPTX</title>
<style>
  :root{
    --ink:#0f172a; --muted:#64748b; --line:#e2e8f0;
    --blue:#2563eb; --blue2:#1d4ed8; --bg:#f8fafc;
  }
  *{box-sizing:border-box}
  body{
    margin:0; min-height:100vh; color:var(--ink);
    font-family:system-ui,-apple-system,"Segoe UI","Microsoft YaHei",sans-serif;
    background:
      radial-gradient(900px 480px at 8% -8%, #dbeafe 0%, transparent 60%),
      radial-gradient(760px 420px at 100% 0%, #e0f2fe 0%, transparent 55%),
      linear-gradient(180deg,#f8fafc 0%, #eef2f9 100%);
  }
  .wrap{max-width:880px;margin:0 auto;padding:32px 20px 72px}
  header{display:flex;align-items:center;justify-content:space-between;margin-bottom:44px}
  .brand{display:flex;align-items:center;gap:10px;font-weight:700;font-size:15px;letter-spacing:.2px}
  .mark{
    width:30px;height:30px;border-radius:9px;
    background:linear-gradient(135deg,#2563eb,#38bdf8);
    box-shadow:0 6px 16px rgba(37,99,235,.35);
    display:grid;place-items:center;color:#fff;font-size:15px;font-weight:800;
  }
  .ghost{font-size:13px;color:var(--muted);text-decoration:none;border:1px solid var(--line);
    padding:7px 12px;border-radius:999px;background:rgba(255,255,255,.7)}
  .ghost:hover{color:var(--blue);border-color:#bfdbfe}

  h1{font-size:clamp(28px,4.2vw,42px);line-height:1.15;margin:0 0 14px;letter-spacing:-.5px}
  h1 span{background:linear-gradient(120deg,#2563eb,#0ea5e9 60%,#38bdf8);-webkit-background-clip:text;background-clip:text;color:transparent}
  .sub{font-size:15px;line-height:1.8;color:var(--muted);margin:0 0 26px;max-width:620px}

  .chips{display:flex;flex-wrap:wrap;gap:8px;margin-bottom:26px}
  .chip{font-size:12.5px;color:#1e40af;background:#eff6ff;border:1px solid #dbeafe;
    padding:6px 11px;border-radius:999px}

  .panel{
    background:rgba(255,255,255,.86);backdrop-filter:blur(8px);
    border:1px solid rgba(226,232,240,.9);border-radius:22px;
    padding:26px;box-shadow:0 24px 60px -24px rgba(15,23,42,.22);
  }
  .drop{
    position:relative;border:2px dashed #cbd5e1;border-radius:16px;
    padding:38px 20px;text-align:center;cursor:pointer;transition:.2s;
    background:linear-gradient(180deg,#ffffff, #f8fafc);
  }
  .drop:hover,.drop.over{border-color:#60a5fa;background:#f0f7ff;transform:translateY(-1px)}
  .drop svg{width:42px;height:42px;color:#94a3b8;margin-bottom:10px}
  .drop.over svg{color:var(--blue)}
  .drop b{display:block;font-size:15px;margin-bottom:4px}
  .drop small{color:var(--muted);font-size:12.5px}
  #file{display:none}

  .filerow{display:none;align-items:center;justify-content:space-between;
    margin-top:14px;padding:11px 14px;border:1px solid var(--line);border-radius:12px;background:#fff;font-size:13.5px}
  .filerow.show{display:flex}
  .filerow .name{overflow:hidden;text-overflow:ellipsis;white-space:nowrap;max-width:70%}
  .filerow button{border:0;background:none;color:#ef4444;cursor:pointer;font-size:13px}

  .actions{display:flex;align-items:center;gap:12px;margin-top:18px}
  .primary{
    flex:1;border:0;border-radius:12px;padding:13px 18px;font-size:15px;font-weight:600;color:#fff;cursor:pointer;
    background:linear-gradient(135deg,var(--blue),#0ea5e9);
    box-shadow:0 10px 24px -8px rgba(37,99,235,.6);transition:.2s;
  }
  .primary:hover{filter:brightness(1.05);transform:translateY(-1px)}
  .primary:disabled{opacity:.55;cursor:not-allowed;transform:none;box-shadow:none}

  .progress{display:none;margin-top:18px}
  .track{height:8px;border-radius:99px;background:#e8eef7;overflow:hidden}
  .track i{display:block;height:100%;width:0;border-radius:99px;
    background:linear-gradient(90deg,#2563eb,#38bdf8);transition:width .45s ease}
  .status{display:flex;justify-content:space-between;font-size:13px;color:var(--muted);margin-top:9px}

  .result{display:none;margin-top:18px;padding:18px;border-radius:14px;
    background:linear-gradient(180deg,#f0fdf4,#ecfdf5);border:1px solid #bbf7d0}
  .result.show{display:block}
  .result .t{font-size:14px;color:#166534;font-weight:600;margin-bottom:10px}
  .dl{display:inline-flex;align-items:center;gap:8px;text-decoration:none;color:#fff;font-weight:600;
    background:linear-gradient(135deg,#16a34a,#22c55e);padding:11px 18px;border-radius:10px;font-size:14px}
  .dl:hover{filter:brightness(1.05)}

  .err{display:none;margin-top:16px;padding:13px 15px;border-radius:12px;
    background:#fef2f2;border:1px solid #fecaca;color:#b91c1c;font-size:13.5px}
  .err.show{display:block}

  footer{margin-top:34px;font-size:12.5px;color:#94a3b8;line-height:1.9}
  footer code{background:#eef2f7;padding:1px 6px;border-radius:5px;font-size:12px;color:#475569}

  @media (max-width:560px){ .panel{padding:18px} header{margin-bottom:30px} }
</style>
</head>
<body>
<div class="wrap">
  <header>
    <div class="brand"><div class="mark">P</div> pagewright</div>
    <a class="ghost" href="https://github.com/LA5495/pagewright" target="_blank" rel="noopener">GitHub 仓库</a>
  </header>

  <h1>把图片版 PDF 画册<br>还原成<span>可编辑 PPTX</span></h1>
  <p class="sub">上传设计稿导出的 PDF（每页一张页面图），输出文字可改、图片可拖、表格可编辑的 PowerPoint，而不是整页截图。</p>
  <div class="chips">
    <span class="chip">文字 · 原生文本框</span>
    <span class="chip">图片 · 独立对象</span>
    <span class="chip">表格 · 原生单元格</span>
    <span class="chip">图表 · 保留为图片</span>
  </div>

  <div class="panel">
    <div class="drop" id="drop">
      <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round">
        <path d="M12 16V4m0 0L8 8m4-4 4 4"/><path d="M4 16v2a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-2"/>
      </svg>
      <b>拖拽 PDF 到这里，或点击选择</b>
      <small>每页约需 30–90 秒，页数越多越久</small>
      <input type="file" id="file" accept=".pdf">
    </div>

    <div class="filerow" id="filerow">
      <span class="name" id="fname"></span>
      <button id="clear" type="button">移除</button>
    </div>

    <div class="actions">
      <button class="primary" id="btn" disabled>开始转换</button>
    </div>

    <div class="progress" id="progress">
      <div class="track"><i id="fill"></i></div>
      <div class="status"><span id="msg">准备中…</span><span id="pct">0%</span></div>
    </div>

    <div class="result" id="result">
      <div class="t">转换完成，点击下载</div>
      <a class="dl" id="dl" href="#" download>下载 PPTX</a>
    </div>

    <div class="err" id="err"></div>
  </div>

  <footer>
    处理流程：PDF 渲染 → 视觉模型识别版面（文字/图片/表格）→ 底图重建 → python-pptx 组装 → 导出。<br>
    API Key 只存在服务端环境变量，不入库；详细说明见仓库 <code>README.md</code> 与 <code>docs/还原说明.md</code>。
  </footer>
</div>

<script>
const $ = id => document.getElementById(id);
const drop = $('drop'), fileInput = $('file'), filerow = $('filerow'), fname = $('fname');
const btn = $('btn'), progress = $('progress'), fill = $('fill'), msg = $('msg'), pct = $('pct');
const result = $('result'), dl = $('dl'), errBox = $('err');
let picked = null, timer = null;

function showErr(text){ errBox.textContent = text; errBox.classList.add('show'); }
function clearErr(){ errBox.classList.remove('show'); errBox.textContent = ''; }

function setFile(f){
  picked = f;
  if(!f){ filerow.classList.remove('show'); btn.disabled = true; return; }
  fname.textContent = f.name + '  ·  ' + (f.size/1024/1024).toFixed(2) + ' MB';
  filerow.classList.add('show');
  btn.disabled = false;
  result.classList.remove('show');
  clearErr();
}

drop.addEventListener('click', () => fileInput.click());
fileInput.addEventListener('change', () => setFile(fileInput.files[0] || null));
['dragenter','dragover'].forEach(ev => drop.addEventListener(ev, e => {
  e.preventDefault(); drop.classList.add('over');
}));
['dragleave','drop'].forEach(ev => drop.addEventListener(ev, e => {
  e.preventDefault(); drop.classList.remove('over');
}));
drop.addEventListener('drop', e => {
  const f = e.dataTransfer.files[0];
  if(f && f.name.toLowerCase().endsWith('.pdf')) setFile(f);
  else showErr('只支持 PDF 文件');
});
$('clear').addEventListener('click', () => { fileInput.value=''; setFile(null); });

btn.addEventListener('click', async () => {
  if(!picked) return;
  btn.disabled = true; clearErr(); result.classList.remove('show');
  progress.style.display = 'block'; fill.style.width = '4%'; pct.textContent = '0%';
  msg.textContent = '正在上传…';
  try{
    const fd = new FormData(); fd.append('file', picked);
    const r = await fetch('/convert', { method:'POST', body:fd });
    if(!r.ok) throw new Error(await r.text());
    const { job } = await r.json();
    timer = setInterval(async () => {
      try{
        const p = await (await fetch('/progress/' + job)).json();
        if(p.state === 'running'){
          const v = p.total ? Math.max(6, Math.round(p.page / p.total * 100)) : 8;
          fill.style.width = v + '%'; pct.textContent = v + '%';
          msg.textContent = p.total ? `正在处理第 ${p.page}/${p.total} 页…` : '正在处理…';
        } else if(p.state === 'done'){
          clearInterval(timer); fill.style.width = '100%'; pct.textContent = '100%';
          msg.textContent = '转换完成';
          dl.href = '/download/' + job;
          result.classList.add('show');
          btn.disabled = false;
        } else if(p.state === 'error'){
          clearInterval(timer); progress.style.display = 'none';
          showErr('转换失败：' + p.error); btn.disabled = false;
        }
      }catch(_){ /* 轮询失败忽略 */ }
    }, 2000);
  }catch(err){
    progress.style.display = 'none';
    showErr('上传失败：' + err.message);
    btn.disabled = false;
  }
});
</script>
</body>
</html>"""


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
    tmp = Path(tempfile.mkdtemp(prefix="pagewright_"))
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
