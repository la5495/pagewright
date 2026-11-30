# 长期部署：ModelScope 创空间

> 临时隧道（trycloudflare）关进程就失效；创空间给的是长期地址，面试期间随点随用。

## 一、准备

- ModelScope 账号（modelscope.cn，手机号注册，免费额度够用）
- 本机已能跑通 `uvicorn app:app --port 8011`
- 仓库里有 `Dockerfile`（已提供）

## 二、操作步骤

### 1. 新建创空间

1. 登录 modelscope.cn → 右上角头像 → **创空间**
2. 点「创建创空间」
3. 填写：
   - 空间名称：`pagewright`
   - 空间类型：**Docker**
   - 可见性：**公开**
4. 创建后会得到一个 git 地址，形如：
   `https://www.modelscope.cn/你的用户名/pagewright.git`

### 2. 把代码推上去

```bash
# 在空目录 clone 创空间仓库
git clone https://www.modelscope.cn/你的用户名/pagewright.git modelscope-space
cd modelscope-space

# 拷入项目文件（不要拷 .venv / work / outputs / .env）
xcopy /E /I D:\dsh\面试区\pdf2pptx\pipeline pipeline
copy D:\dsh\面试区\pdf2pptx\app.py .
copy D:\dsh\面试区\pdf2pptx\Dockerfile .
copy D:\dsh\面试区\pdf2pptx\requirements.txt .
copy D:\dsh\面试区\pdf2pptx\README.md .

git add .
git commit -m "deploy: pagewright demo"
git push
```

> 创空间仓库需要登录凭据（用户名 + 令牌），首次 push 会提示输入。

### 3. 配置环境变量（关键）

创空间后台 → 你的空间 → **设置 / 环境变量**：

| 变量名 | 值 |
|---|---|
| `CNX_BASE_URL` | `https://www.cnxmai.com` |
| `CNX_API_KEY` | 你的 Key |

> **不要写进 Dockerfile 或代码**，这是公开空间。

### 4. 等待构建

- 平台自动构建镜像，约 5–15 分钟
- 构建日志里看到 `Uvicorn running on http://0.0.0.0:7860` 即成功
- 访问地址：`https://你的用户名-pagewright.modelscope.cn`

### 5. 验证

- 打开首页 → 拖入一个 1–3 页的 PDF → 等待转换 → 下载 PPTX
- 免费 CPU 处理 1 页约 30–90 秒，建议演示用 1–3 页的样例

## 三、常见问题

| 问题 | 原因 | 处理 |
|---|---|---|
| 构建失败，日志报依赖 | 缺系统库 | Dockerfile 已装 `libgl1 libglib2.0-0`；如仍报错看具体包 |
| 页面 502 | 应用没监听 7860 | 检查 `CMD` 端口是否与平台要求一致 |
| 转换报 Key 错误 | 环境变量没配 | 后台补 `CNX_API_KEY` 后重启空间 |
| 转换很慢 | 免费 CPU | 正常；演示用 1–3 页，或说明“完整版本地跑” |
| 空间休眠 | 免费额度 | 首次访问会自动唤醒，等 30 秒 |

## 四、成本与限制

- 免费额度：CPU 基础实例，够演示
- 公开空间 = 代码公开：**Key 必须走环境变量**
- 输出文件写在容器内 `outputs/`，容器重启会丢（下载是即时的，不影响演示）

## 五、备选方案

| 方案 | 稳定性 | 成本 | 说明 |
|---|---|---|---|
| ModelScope 创空间 | 高（可能休眠） | 免费 | 推荐 |
| 阿里云 ECS 按量 | 最高 | ~2 元/天 | 有服务器时最省心 |
| Cloudflare 临时隧道 | 低 | 免费 | 面试当天临时用 |
| HuggingFace Spaces | 高 | 免费 | 国内访问慢 |
