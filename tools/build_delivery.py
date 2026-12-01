import shutil
import zipfile
from pathlib import Path

ROOT = Path(r"D:\dsh\面试区\pdf2pptx")
OUT = Path(r"C:\Users\Administrator\Desktop\pdf转pptx项目")

if OUT.exists():
    shutil.rmtree(OUT, ignore_errors=True)

dirs = {
    "01-交付说明": OUT / "01-交付说明",
    "02-三套转换结果": OUT / "02-三套转换结果",
    "03-效果对比图": OUT / "03-效果对比图",
    "04-可编辑性验证": OUT / "04-可编辑性验证",
    "05-文档": OUT / "05-文档",
    "06-源码": OUT / "06-源码",
}
for d in dirs.values():
    d.mkdir(parents=True, exist_ok=True)

# 01 交付说明
(dirs["01-交付说明"] / "交付说明.md").write_text("""# pagewright · 交付说明

## 一句话

把设计稿导出的图片版 PDF 画册，还原成文字、图片、表格都能独立编辑的 PPTX（不是整页截图）。

## 交付清单

| 内容 | 位置 |
|---|---|
| 3 套转换结果（30 页） | `02-三套转换结果/` |
| 效果对比图（原图 vs 转换后） | `03-效果对比图/` |
| 可编辑性验证（改字/拖图/改表） | `04-可编辑性验证/` |
| 项目文档（README / 还原说明 / 逐页表） | `05-文档/` |
| 完整源码 | `06-源码/pagewright-src.zip` |
| 在线 Demo | 见下方 |

## 在线 Demo

- 地址：https://trustee-priced-economics-locks.trycloudflare.com
- 说明：临时公网隧道，面试期间有效；失效可本地启动（见 README「快速开始」）
- 功能：上传 PDF → 后台转换（显示进度）→ 下载 PPTX

## 结果数据

- 30 页全部完成，平均还原度 SSIM 0.907，最差 0.815
- 独立文本框 480+，独立图片对象 140+，原生表格 2 个
- 逐页分数见 `05-文档/逐页还原情况表.md`

## 如何验收

1. 打开 `02-三套转换结果/测试2_柯幻熊猫.pptx`，双击任意标题修改文字
2. 拖动页面中的插画，确认底图不跟随
3. 打开 `测试1_宏远+莱奥特.pptx` 第 8 页，修改表格单元格
4. 对照 `03-效果对比图/` 查看与原图的差异

## 已知限制

- 字体：设计字体用微软雅黑替代
- 图表：折线/柱状图保留为图片
- 表格样式：表头/边框为近似值
- 艺术字：字形有差异

详见 `05-文档/还原说明.md`。
""", encoding="utf-8")

# 02 pptx
for f in (ROOT / "samples").glob("*.pptx"):
    shutil.copy2(f, dirs["02-三套转换结果"] / f.name)

# 03 对比图
for f in (ROOT / "docs" / "compare").glob("*.png"):
    shutil.copy2(f, dirs["03-效果对比图"] / f.name)

# 04 验证图
for f in (ROOT / "docs" / "verify").glob("*.png"):
    shutil.copy2(f, dirs["04-可编辑性验证"] / f.name)
shutil.copy2(ROOT / "docs" / "verify.md", dirs["04-可编辑性验证"] / "验证说明.md")

# 05 文档
for name in ("README.md",):
    shutil.copy2(ROOT / name, dirs["05-文档"] / "README.md")
for name in ("还原说明.md", "逐页还原情况表.md", "工作汇报.md", "deploy-modelscope.md"):
    src = ROOT / "docs" / name
    if src.exists():
        shutil.copy2(src, dirs["05-文档"] / name)
for name in ("example-cover.png", "example-toc.png", "example-table.png", "example-chart.png"):
    src = ROOT / "docs" / name
    if src.exists():
        shutil.copy2(src, dirs["05-文档"] / name)

# 06 源码 zip
zip_path = dirs["06-源码"] / "pagewright-src.zip"
with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as z:
    for p in ROOT.rglob("*"):
        if not p.is_file():
            continue
        rel = p.relative_to(ROOT)
        parts = set(rel.parts)
        if parts & {".git", ".venv", "work", "outputs", "__pycache__", "tools"} and "bin" in parts:
            continue
        if any(x in rel.parts for x in (".git", ".venv", "work", "outputs", "__pycache__")):
            continue
        if p.suffix in (".pyc",):
            continue
        z.write(p, rel)
print("delivered:", OUT)
for d in dirs.values():
    print(" ", d.name, "->", len(list(d.glob("*"))), "files")
