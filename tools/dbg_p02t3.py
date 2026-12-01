import json
from pathlib import Path

p = Path(r"D:\dsh\面试区\pdf2pptx\work\elements\测试3_p02.json")
blocks = json.loads(p.read_text(encoding="utf-8"))["blocks"]
for b in blocks:
    t = b.get("text", "")
    if "人工智能" in t or t.strip() in ("来。", "未来。"):
        print(b.get("kind"), "|", repr(t), "|", b.get("bbox"), "| align=", b.get("align"))
