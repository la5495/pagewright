# pdf2pptx

把设计稿导出的**图片版 PDF 画册**，还原成文字、图片、表格都能独立编辑的 PPTX——不是把整页截图贴进幻灯片。

- **输入**：PDF，每页是一张页面图（无文字层、无字体、无矢量图形）
- **输出**：PPTX，原生文本框 / 图片对象 / 表格
- **在线 Demo**：本地启动 `http://127.0.0.1:8011`（见「快速开始」）

## 效果

同一页：原图（PDF 页面）→ 转换后的 PPTX（PowerPoint 直接导出）

| 原图 | 转换结果 |
|---|---|
| ![source](docs/example-source.jpg) | ![result](docs/example-toc.png) |

更多页面：

| 封面（图片 + 文字分离） | 参数表（原生表格） | 图表页（图表保留为图片） |
|---|---|---|
| ![cover](docs/example-cover.png) | ![table](docs/example-table.png) | ![chart](docs/example-chart.png) |

## 解决什么问题

设计公司交付的画册经常只有 PDF 或图片稿，客户要改一个字、换一张图，设计师就得从头重做。
这个工具用视觉模型把页面拆成「文字 / 图片 / 表格 / 复杂图形」，再用 python-pptx 重新组装成可编辑对象。

> 不允许的做法：整页图片贴成背景。本工具输出的底图只作为背景层，文字和图片都是独立对象，可拖动、可改字。

## 处理流程

```
PDF ──► 每页 PNG ──► 视觉模型解析 ──► blocks.json（类型/坐标/文字/字号/颜色/表格行列）
                                        │
                                        ├─► 底图重建（文字/图片区域 inpaint 抹除）
                                        └─► python-pptx 组装
                                              底图 + 文字框 + 图片裁切 + 原生表格
```

1. **版面解析**：调用 OpenAI 兼容的视觉模型（默认 `gpt-6.1-sol`），要求返回 0–1000 归一化坐标的 blocks JSON。
2. **字号/颜色校准**：不直接用 bbox 高度，而是在原图上用 Otsu 二值化测「文字像素行高」，按 100dpi 换算磅值；颜色取文字像素中位色。
3. **底图重建**：把文字、图片、表格区域从原图抹掉（inpaint），得到干净底图，保证初始画面与原图一致。
4. **组装**：文字→文本框，图片→裁切 PNG（自动扩到内容边界、抹掉压在图上的文字），表格→原生 `add_table`，图表等无法结构化还原的内容保留为图片。

## 快速开始

```bash
# 1. 环境（Python 3.11）
python -m venv .venv
.venv\Scripts\activate          # Windows
pip install -r requirements.txt

# 2. 配置（复制模板，填入模型 API）
copy .env.example .env

# 3. 单页 / 整本转换
python convert.py --images pages/测试2 --only p03 --out out/demo.pptx
python convert.py --images pages/测试2 --workers 3 --out out/测试2.pptx

# 4. 在线 Demo（上传 PDF → 下载 PPTX）
uvicorn app:app --host 0.0.0.0 --port 8011
```

> `pages/测试2` 是事先从 PDF 拆好的页图（p01.jpg …）。`convert.py` 直接处理页图目录；`app.py` 负责 PDF → 页图 → PPTX。

## 目录结构

```
├─ convert.py               # 命令行：页图目录 → pptx
├─ app.py                   # Demo：上传 PDF → 下载 pptx
├─ pipeline/
│  ├─ vlm.py                # 视觉模型调用 + JSON 校验 + 结果缓存
│  ├─ build.py              # 底图重建 + 文字/图片/表格组装
│  └─ config.py             # 页面尺寸、坐标换算、环境变量
├─ render_preview.py        # 快速预览（叠字检查，非 PPT 渲染）
├─ samples/                 # 3 套转换结果（30 页）
├─ docs/
│  ├─ 还原说明.md           # 不同类型元素的还原情况与限制
│  ├─ 逐页还原情况表.md     # 30 页逐页核对
│  ├─ verify.md             # 可编辑性验证说明
│  └─ verify/               # 可编辑性验证截图
└─ work/                    # 运行产物（缓存、底图、裁图，已 gitignore）
```

## 还原情况

完整的逐页核对见 [docs/逐页还原情况表.md](docs/逐页还原情况表.md)，限制说明见 [docs/还原说明.md](docs/还原说明.md)。

| 元素 | 还原方式 | 可编辑 |
|---|---|---|
| 标题 / 正文 / 编号 | 原生文本框 | ✅ |
| 照片 / 插画 / 图标 | 裁切 PNG 图片对象 | ✅（可移动缩放） |
| 数据表格 | 原生表格 | ✅（可改单元格） |
| 数据图表 | 整块图片 | ⚠️ 保留为图片 |
| 渐变 / 发光 / 阴影 | 底图保留 | ⚠️ 不是 PPT 原生效果 |
| 艺术字 | 替代字体文本框 | ⚠️ 字形有差异 |

统计：30 页，共 480+ 个独立文本框、140+ 个独立图片对象、2 个原生表格。

## 可编辑性验证

见 [docs/verify.md](docs/verify.md)：改标题文字、拖动图片（底图不留洞）、修改表格单元格，三组前后对比截图都在 `docs/verify/`。

## 已知限制

- **字体**：原稿使用设计字体，输出统一用「微软雅黑」替代，字重/字距会略有差异。
- **图表**：折线图、柱状图未做矢量还原，保留为图片（可用 PPT 重画）。
- **复杂视觉**：发光、3D、描边等效果由底图承载，不是 PPT 原生格式。
- **坐标误差**：视觉模型给出的 bbox 有 1–2% 偏差，文字框位置可能有轻微偏移。
- **页眉装饰**：少数页面右上角装饰色块与文字相邻，底图 inpaint 后可能有轻微色块痕迹。

## 依赖与致谢

- [python-pptx](https://github.com/scanny/python-pptx)：PPTX 生成
- [OpenCV](https://opencv.org/)：底图 inpaint
- [PyMuPDF](https://pymupdf.readthedocs.io/)：PDF 渲染
- [FastAPI](https://fastapi.tiangolo.com/)：Demo 服务
- 视觉模型 API：OpenAI 兼容接口（通过环境变量配置，Key 不入库）
- 测试素材由面试方提供，仅用于演示
