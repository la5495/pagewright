"""全局配置：页面尺寸、坐标换算、API 读取。"""
import os
from pathlib import Path

# 素材页图是 852x1212（100dpi 导出的 A4 竖版），1px = 0.01in
PAGE_W = 852
PAGE_H = 1212
PX_PER_INCH = 100
EMU_PER_PX = 914400 // PX_PER_INCH   # 9144

# 文字相关经验系数（单页跑完要对着 PPT 截图微调）
FONT_PT_PER_PX = 72 / PX_PER_INCH     # 0.72
FONT_HEIGHT_RATIO = 0.88             # bbox 高度里去掉上下留白
DEFAULT_FONT = "微软雅黑"
MIN_PT = 5
MAX_PT = 200

ROOT = Path(__file__).resolve().parent.parent
CACHE_DIR = ROOT / "work" / "elements"
WORK_DIR = ROOT / "work"


def load_env(path: Path | None = None) -> dict:
    env_path = path or (ROOT / ".env")
    data = {}
    if env_path.exists():
        for line in env_path.read_text(encoding="utf-8").splitlines():
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, v = line.split("=", 1)
            data[k.strip()] = v.strip()
    # 允许环境变量覆盖
    for k in ("CNX_BASE_URL", "CNX_API_KEY"):
        if os.environ.get(k):
            data[k] = os.environ[k]
    if not data.get("CNX_API_KEY"):
        raise RuntimeError("缺少 CNX_API_KEY：请在 .env 中配置，或设置环境变量")
    return data
