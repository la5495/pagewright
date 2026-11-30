import json
from pathlib import Path

root = Path(r"D:\dsh\面试区\pdf2pptx")
cache = root / "work" / "elements"
sets = ["测试1", "测试2", "测试3"]
names = {"测试1": "测试1_宏远+莱奥特", "测试2": "测试2_柯幻熊猫", "测试3": "测试3_柯幻熊猫_水墨版"}

rows = []
for s in sets:
    for i in range(1, 11):
        p = cache / f"{s}_p{i:02d}.json"
        if not p.exists():
            continue
        blocks = json.loads(p.read_text(encoding="utf-8"))["blocks"]
        texts = [b for b in blocks if b.get("kind") in ("title", "subtitle", "body", "label") and b.get("text")]
        imgs = [b for b in blocks if b.get("kind") == "image"]
        tables = [b for b in blocks if b.get("kind") == "table"]

        # 页面标题：取最靠上的 title，没有就取最大的 subtitle/label
        title = ""
        for kind in ("title", "subtitle", "label"):
            cands = [b for b in texts if b.get("kind") == kind]
            if cands:
                cands.sort(key=lambda b: b["bbox"][1])
                title = cands[0]["text"].replace("\n", " ")[:18]
                break
        rows.append({
            "set": s, "page": i, "title": title,
            "text": len(texts), "img": len(imgs), "tbl": len(tables),
        })

lines = [
    "# 逐页还原情况表",
    "",
    "> 自动统计：文本块 = 独立文本框数；图片 = 独立图片对象数；表格 = 原生表格数。",
    "> 图表/复杂插画按题目允许的方式保留为图片（见备注）。",
    "",
    "| 文件 | 页 | 页面内容 | 文字 | 图片 | 表格 | 备注 |",
    "|---|---|---|---|---|---|---|",
]
for r in rows:
    note = ""
    if r["set"] == "测试1" and r["page"] == 8:
        note = "参数表为原生表格"
    if r["set"] == "测试3" and r["page"] == 8:
        note = "折线/柱状图保留为图片"
    if r["set"] == "测试1" and r["page"] == 1:
        note = "封面艺术字用替代字体"
    if r["set"] == "测试2" and r["page"] == 10:
        note = "深色封底"
    if r["set"] == "测试3" and r["page"] == 1:
        note = "深色页，白字"
    lines.append(
        f"| {names[r['set']]} | P{r['page']:02d} | {r['title']} | {r['text']} | {r['img']} | {r['tbl']} | {note} |"
    )

lines += [
    "",
    "## 统计",
    "",
    f"- 总页数：{len(rows)}",
    f"- 独立文本框合计：{sum(r['text'] for r in rows)}",
    f"- 独立图片对象合计：{sum(r['img'] for r in rows)}",
    f"- 原生表格：{sum(r['tbl'] for r in rows)} 个",
]

out = root / "docs" / "逐页还原情况表.md"
out.parent.mkdir(parents=True, exist_ok=True)
out.write_text("\n".join(lines), encoding="utf-8")
print("wrote", out)
print("\n".join(lines[:8]))
