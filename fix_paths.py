from pathlib import Path

ROOT = Path(r"D:\dsh\面试区\pdf2pptx")
fixed = []
for p in ROOT.rglob("*.py"):
    if any(x in p.parts for x in (".venv", "work", "outputs", "__pycache__")):
        continue
    s = p.read_text(encoding="utf-8")
    if r"D:\dsh\面试区\pdf2pptx" not in s:
        continue
    s = s.replace(r"D:\dsh\面试区\pdf2pptx", r"D:\dsh\面试区\pdf2pptx")
    p.write_text(s, encoding="utf-8")
    fixed.append(p.name)
print("fixed:", fixed)
