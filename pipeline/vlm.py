"""调用视觉模型，把一页画册解析成结构化 blocks。"""
import base64
import io
import json
import re
import time
from pathlib import Path

import requests
from PIL import Image

from .config import CACHE_DIR, load_env

PROMPT = """你是版面解析引擎。把这页画册的每个元素拆成 JSON，坐标用 0-1000 的归一化整数（x 向右、y 向下）。
要求：
1. 文字块：每块一个对象，kind 用 title/subtitle/body/label，给出 text（照抄原文，中文标点保留）、size（L=大字标题 M=小标题/编号 S=正文）、bold（bool）、color（#RRGGBB 主色）、align（left/center/right）。
2. 纯装饰（横线、色块、背景圆、点、细分割线）不要输出。
3. 图片/图标单独标 kind=image，给 bbox。
4. 如果页面有数据表格，输出 kind=table 的对象，并给出 bbox 和 rows（二维数组，第一行表头，合并单元格每行重复内容）。
5. 只输出 JSON：{"blocks":[...]}，不要 markdown 代码块，不要解释。"""


def _encode(path: Path, max_w: int = 720) -> str:
    im = Image.open(path).convert("RGB")
    im.thumbnail((max_w, 1600))
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=85)
    return base64.b64encode(buf.getvalue()).decode()


def _extract_json(text: str) -> dict:
    m = re.search(r"\{.*\}", text, re.S)
    if not m:
        raise ValueError(f"响应中没有 JSON: {text[:200]}")
    return json.loads(m.group(0))


def parse_page(image_path: Path, use_cache: bool = True, retries: int = 2) -> dict:
    """返回 {"blocks": [...]}，成功结果缓存到 work/elements/<目录名>_<页名>.json。"""
    image_path = Path(image_path)
    cache = CACHE_DIR / f"{image_path.parent.name}_{image_path.stem}.json"
    if use_cache and cache.exists():
        return json.loads(cache.read_text(encoding="utf-8"))

    env = load_env()
    url = env["CNX_BASE_URL"].rstrip("/") + "/v1/chat/completions"
    payload = {
        "model": env.get("CNX_MODEL", "gpt-6.1-sol"),
        "messages": [{
            "role": "user",
            "content": [
                {"type": "text", "text": PROMPT},
                {"type": "image_url", "image_url": {"url": "data:image/jpeg;base64," + _encode(image_path)}},
            ],
        }],
        "max_tokens": 4000,
        "temperature": 0.1,
    }
    headers = {"Authorization": "Bearer " + env["CNX_API_KEY"], "Content-Type": "application/json"}

    last_err = None
    for attempt in range(retries + 1):
        try:
            r = requests.post(url, json=payload, headers=headers, timeout=180)
            r.raise_for_status()
            text = r.json()["choices"][0]["message"]["content"]
            data = _extract_json(text)
            if not data.get("blocks"):
                raise ValueError("blocks 为空")
            CACHE_DIR.mkdir(parents=True, exist_ok=True)
            cache.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
            return data
        except Exception as e:  # noqa: BLE001
            last_err = e
            if attempt < retries:
                time.sleep(2 * (attempt + 1))
    raise RuntimeError(f"解析失败 {image_path.name}: {last_err}")
