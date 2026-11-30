"""PDF 画册 → 可编辑 PPTX 的命令行入口。

用法：
    python convert.py --images pages/测试2 --only p03 --out out/demo.pptx
    python convert.py --images pages/测试2 --workers 3 --out out/测试2.pptx
"""
import argparse
import sys
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

from pipeline.build import add_page, new_presentation
from pipeline.vlm import parse_page


def _fetch(f: Path, use_cache: bool):
    try:
        return f, parse_page(f, use_cache=use_cache)["blocks"], None
    except Exception as e:  # noqa: BLE001
        return f, None, e


def main() -> int:
    ap = argparse.ArgumentParser(description="把图片版画册页面转换成可编辑 PPTX")
    ap.add_argument("--images", required=True, help="页图目录（p01.jpg ...）")
    ap.add_argument("--only", default=None, help="只处理某一页，如 p03")
    ap.add_argument("--out", required=True, help="输出 pptx 路径")
    ap.add_argument("--workers", type=int, default=3, help="并发识别页数（默认 3）")
    ap.add_argument("--no-cache", action="store_true", help="忽略已缓存的识别结果")
    args = ap.parse_args()

    src = Path(args.images)
    files = sorted(src.glob("p*.jpg"))
    if args.only:
        files = [f for f in files if f.stem == args.only]
    if not files:
        print(f"[error] 目录里没有匹配的页图: {src}")
        return 1

    print(f"[batch] {len(files)} pages, workers={args.workers}")
    with ThreadPoolExecutor(max_workers=max(1, args.workers)) as ex:
        results = list(ex.map(lambda f: _fetch(f, not args.no_cache), files))

    prs = new_presentation()
    ok = 0
    for f, blocks, err in results:
        if err is not None:
            print(f"[skip] {f.name}: {err}")
            continue
        add_page(prs, f, blocks)
        ok += 1
        print(f"[page] {f.name} blocks={len(blocks)}")

    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(out)
    print(f"[done] {out}  pages={ok}/{len(files)}")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
