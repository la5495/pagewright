# pagewright

> 把设计稿导出的**图片版 PDF 画册**，还原成文字、图片、表格都能独立编辑的 PPTX。

[![Python](https://img.shields.io/badge/Python-3.11-3776AB)](#环境要求)
[![FastAPI](https://img.shields.io/badge/FastAPI-0.11x-009688)](#在线-demo)
[![License](https://img.shields.io/badge/License-MIT-green)](LICENSE)
[![SSIM](https://img.shields.io/badge/还原度-SSIM%200.907-brightgreen)](docs/逐页还原情况表.md)

**页面作坊**：设计稿只有 PDF/图片、客户却要改字换图时，用视觉模型理解版面，再由确定性代码重建为可编辑的 PowerPoint 对象。

- **输入**：PDF，每页是一张页面图（无文字层、无字体、无矢量图形）
- **输出**：PPTX，原生文本框 / 图片对象 / 表格
- **在线 Demo**：https://trustee-priced-economics-locks.trycloudflare.com （临时隧道；长期部署见 [docs/deploy-modelscope.md](docs/deploy-modelscope.md)）

---

## 1. 功能特性

| 能力 | 实现 | 可编辑性 |
|---|---|---|
| 文字还原 | 视觉模型给出文字块 + 坐标 + 字号/颜色/对齐，本地 Otsu 测字高、字号聚类归一化 | 原生文本框，可改字、改字号、改颜色 |
| 图片还原 | 按 bbox 裁切，自动扩到内容边界，压字区域先抹除再叠文本 | 独立图片对象，可移动、缩放、替换 |
| 表格还原 | 模型输出行列数据，逐格采样原图底色，设置行高/列宽/字号 | 原生 `add_table`，可改单元格 |
| 复杂视觉 | 图表、插画、渐变背景保留为图片/底图 | 可替换，但不可矢量化编辑 |
| 批量处理 | 并发识别 + 结果缓存，支持整套 PDF 批量转换 | — |
| 质量评测 | PowerPoint 导出 PNG 与原图算 SSIM，输出逐页报告 | — |
| 在线服务 | FastAPI：上传 → 后台任务 → 进度轮询 → 下载 | — |

## 2. 效果

同一页：左原图（PDF 页面）· 右转换结果（PowerPoint 直接导出）

![目录页对比](docs/compare/测试2_P03_目录页.png)

![参数表对比](docs/compare/测试1_P08_参数表.png)

实际数据：30 页平均 SSIM **0.907**，文本框 480+，图片对象 140+，原生表格 2 个。逐页分数见 [docs/逐页还原情况表.md](docs/逐页还原情况表.md)。

## 3. 系统架构

```
┌──────────────────────────────────────────────────────────────────┐
│                          调用层                                    │
│  CLI: convert.py                     Web: app.py (FastAPI)        │
│  ─ 页图目录 → PPTX                    ─ POST /convert              │
│  ─ 并发识别 / 缓存                     ─ GET  /progress/{job}      │
│                                      ─ GET  /download/{job}       │
└────────────────────────────┬─────────────────────────────────────┘
                             │  blocks.json（结构化版面）
┌────────────────────────────▼─────────────────────────────────────┐
│                          管线层 pipeline/                          │
│                                                                   │
│  vlm.py             视觉模型调用：每页一次，返回 blocks JSON        │
│                     · 提示词约束（只输出 JSON）                     │
│                     · 失败重试 + 结果缓存（work/elements/）         │
│                                                                   │
│  build.py           确定性重建：                                    │
│    ├ prepare_text    bbox 精修（先裁后扩）→ 测字高/颜色 → 字号      │
│    ├ normalize       同页字号聚类归一化（按加粗分组，中位数）        │
│    ├ add_text        文本槽：短标题缩字号 / 长段落换行扩框            │
│    ├ add_image       裁切 + 压字抹除 + 内容边界扩展                  │
│    ├ add_table       逐格采样底色 + 行高/列宽 + 居中                │
│    └ make_background 小字邻色填充 + 其余 inpaint                    │
│                                                                   │
│  config.py          页面尺寸/坐标换算/环境变量                       │
└────────────────────────────┬─────────────────────────────────────┘
                             │  python-pptx
┌────────────────────────────▼─────────────────────────────────────┐
│                          评测层 tools/                            │
│  render_diff.py     PowerPoint COM 导出 PNG → SSIM/MAE → CSV      │
│  calibrate.py       文字高度比 / 位置偏移诊断                       │
│  make_compare.py    原图 vs 结果 并排对比图                        │
│  regen_verify.py    可编辑性验证截图（改字/拖图/改表）               │
└──────────────────────────────────────────────────────────────────┘
```

### 模块职责

| 模块 | 职责 | 关键设计 |
|---|---|---|
| `pipeline/vlm.py` | 调视觉模型、校验 JSON、缓存 | 一次调用出整页结构；失败重试 2 次；按「目录名_页名」缓存，避免多套素材串页 |
| `pipeline/build.py` | 版面 → PPTX 对象 | 字号按**实测字高**而不是 bbox 高度；同页字号聚类；CJK 三字体属性 |
| `pipeline/config.py` | 常量与环境变量 | 页面 852×1212px ≈ 8.52×12.12in，1px = 9144 EMU |
| `tools/render_diff.py` | 量化还原度 | PowerPoint 导出与原图 SSIM，30 页全量打分 |
| `app.py` | Web 服务 | 后台线程处理 + 内存任务表 + 轮询进度 + 下载 |

## 4. 技术栈

| 层 | 选型 | 说明 |
|---|---|---|
| PDF 渲染 | PyMuPDF | 按页面宽度等比渲染，保持 100dpi |
| 版面理解 | 视觉模型（OpenAI 兼容 API） | 输出 0–1000 归一化坐标的结构化 JSON |
| 图像处理 | OpenCV + NumPy | Otsu 测字高、inpaint、邻色填充 |
| PPTX 生成 | python-pptx | 文本框 / 图片 / 原生表格，直接写 OOXML 字体属性 |
| Web 服务 | FastAPI + Uvicorn | 后台任务 + 进度轮询 |
| 质量评测 | PowerPoint COM + SSIM | 逐页打分，改一步跑一次 |

## 5. 目录结构

```
pagewright/
├─ convert.py                 # CLI：页图目录 → PPTX（并发 + 缓存）
├─ app.py                     # Web：上传 / 进度 / 下载
├─ pipeline/
│  ├─ vlm.py                  # 视觉模型调用与缓存
│  ├─ build.py                # 版面重建（文字/图片/表格/底图）
│  └─ config.py               # 常量与环境变量
├─ tools/
│  ├─ render_diff.py          # SSIM 评测
│  ├─ calibrate.py            # 字高/偏移诊断
│  ├─ make_compare.py         # 对比图
│  └─ regen_verify.py         # 可编辑性验证截图
├─ samples/                   # 3 套转换结果（30 页）
├─ docs/
│  ├─ 还原说明.md             # 元素还原方式与限制
│  ├─ 逐页还原情况表.md       # 30 页逐页 + SSIM
│  ├─ verify.md               # 可编辑性验证说明
│  ├─ 改造计划.md             # 从 v1 到 v2 的问题分析与分步方案
│  ├─ 工作汇报.md             # 交付总结
│  ├─ deploy-modelscope.md    # 长期部署（ModelScope 创空间）
│  └─ verify/                 # 改字/拖图/改表截图
├─ start_demo.bat             # 一键启动：本地服务 + 公网隧道
├─ requirements.txt
├─ .env.example               # 配置模板（不含真实 Key）
└─ LICENSE
```

## 6. 快速开始

### 环境要求

- Windows / macOS / Linux，Python 3.11
- 能访问视觉模型 API（OpenAI 兼容）
- 质检脚本需要本机安装 PowerPoint（仅 `tools/render_diff.py` 用到）

### 安装

```bash
python -m venv .venv
.venv\Scripts\activate          # Windows
pip install -r requirements.txt
```

### 配置

```bash
copy .env.example .env
# 编辑 .env：
#   CNX_BASE_URL=https://www.cnxmai.com
#   CNX_API_KEY=sk-xxxx
```

> `.env` 已在 `.gitignore` 中；也可以直接用环境变量，优先级高于文件。

### 运行

```bash
# 单页
python convert.py --images pages/测试2 --only p03 --out out/p03.pptx

# 整本（3 并发，结果缓存可复用）
python convert.py --images pages/测试2 --workers 3 --out out/测试2.pptx

# 在线 Demo
uvicorn app:app --host 0.0.0.0 --port 8011

# 一键起服务 + 公网隧道（面试演示用）
start_demo.bat
```

### 质量评测

```bash
python tools/render_diff.py          # 30 页 SSIM 打分 → work/qa/report.csv
python tools/calibrate.py            # 字高/位置偏移诊断
python tools/make_compare.py         # 生成对比图
python tools/regen_verify.py         # 生成可编辑性验证截图
```

## 7. HTTP 接口

| 方法 | 路径 | 入参 | 返回 |
|---|---|---|---|
| `GET` | `/` | — | Demo 页面 |
| `POST` | `/convert` | `multipart/form-data`，字段 `file`（PDF） | `{"job": "8位id"}` |
| `GET` | `/progress/{job}` | — | `{"state": "queued\|running\|done\|error", "page": n, "total": m, "error": "..."}` |
| `GET` | `/download/{job}` | — | PPTX 文件流 |

错误处理：空文件返回 400；任务不存在返回 404；转换异常写入任务状态，前端展示具体错误。

## 8. 处理流程（详细）

1. **PDF 渲染**：PyMuPDF 按页面宽度等比渲染为 PNG（852×1212），保持与原图同尺寸。
2. **版面解析**：视觉模型读取整页，输出 blocks：文字块（kind/text/bbox/字号档/颜色/对齐）、图片块（bbox）、表格块（bbox + 行列数据），坐标为 0–1000 归一化值。
3. **文字重建**：
   - bbox 精修：外扩 8px 估背景色，统计行/列文字像素，先裁空白边再扩到文字边界
   - 字号：Otsu 二值化测真实字高，`pt = 字高 × 0.72 × 1.05`
   - 归一化：同页按加粗分组，字号相近（≤1.3 倍）聚类，取中位数字号
   - 文本槽：短标题按框宽缩字号；长段落自动换行并按行数扩框高
   - 字体：同时写 `a:latin` / `a:ea` / `a:cs`，避免中文回落宋体
4. **图片重建**：按 bbox 裁切，向四周扩到内容边界；若区域压到文字，先把文字从裁切图抹除，再由文本框叠加。
5. **底图重建**：小字块（面积 <1.5% 页面）用周围中位色填充，其余区域 inpaint，得到无字底图。
6. **组装**：底图铺满 → 图片对象 → 原生表格 → 文字框。
7. **评测**：PowerPoint 导出每页 PNG，与原图算 SSIM，输出逐页报告。

## 9. 质量与测试

| 指标 | 结果 |
|---|---|
| 30 页平均 SSIM | 0.907 |
| 最差页 | 0.815（参数表，表格样式与原稿有差异） |
| 独立文本框 | 480+ |
| 独立图片对象 | 140+ |
| 原生表格 | 2 |
| 可编辑验证 | 改字 / 拖图 / 改表 三组前后对比截图 |

评测口径：SSIM 对字体和字形不敏感，主要反映布局、色块、位置的一致性；可编辑性以实际操作为准（见 `docs/verify.md`）。

## 10. 设计决策

| 决策 | 选择 | 理由 |
|---|---|---|
| 背景处理 | 底图承载复杂视觉，纯色/小字区用邻色填充 | 渐变、发光、阴影无法用原生形状低风险还原；底图保证初始视觉一致 |
| 图片资产 | 忠实裁切原图，不用生成模型重绘 | 品牌 Logo 和产品照片重绘必然失真，且不可复现 |
| 字号 | 实测字高 + 聚类归一化 | 模型给的 bbox 含留白，直接用会偏大 20%；同页必须统一 |
| 流程 | 一次模型调用 + 确定性代码 | 可复现、可批量、成本低；换个人跑结果一致 |
| 质检 | 自动 SSIM 打分 | 避免“看着差不多”，每一步改动有量化依据 |

## 11. 已知限制

1. **字体**：原稿是设计字体，输出统一「微软雅黑」，字重/字距有差异。
2. **图表**：折线/柱状图保留为图片，未做矢量还原。
3. **表格样式**：表头颜色/边框为近似值，非逐格还原。
4. **艺术字**：封面设计字用替代字体，描边/阴影效果未还原。
5. **图片位置**：自动扩边可能带来 1–3px 偏移。
6. **Demo**：临时隧道地址，长期部署见 [docs/deploy-modelscope.md](docs/deploy-modelscope.md)。

## 12. Roadmap

- [ ] 字体识别与映射（黑体/宋体/圆体 + 字重）
- [ ] 表格样式逐格还原（边框、渐变表头）
- [ ] 艺术字描边/阴影（OOXML `a:ln` / `a:effectLst`）
- [ ] 纯色背景改原生矩形，减少底图依赖
- [ ] ModelScope 创空间长期部署

## 13. 致谢 & 许可

调研并借鉴了以下开源项目的思路：版面三步决策（image-to-editable-ppt-skill）、字号归一化与 bbox 精修（MinerU2PPT）、三层分解（slide-image-to-editable-pptx）、文本槽与 CJK 字体属性（knight-imagetopptx-skill）。

测试素材由面试方提供，仅用于演示。代码 [MIT](LICENSE)。
