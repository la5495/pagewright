"""QA 工具：把 PPTX 每页导出 PNG，与原图算 SSIM / 像素差，输出 CSV。

用法：
    python tools/render_diff.py            # 跑 samples/ 里全部 3 套
    python tools/render_diff.py 测试2       # 只跑一套
"""
import csv
import sys
from pathlib import Path

import cv2
import numpy as np
import win32com.client

ROOT = Path(__file__).resolve().parent.parent
PAGE_DIR = Path(r"D:\dsh\面试区\pages")
OUT = ROOT / "work" / "qa"

SETS = {
    "测试1": (PAGE_DIR / "测试1", ROOT / "samples" / "测试1_宏远+莱奥特.pptx"),
    "测试2": (PAGE_DIR / "测试2", ROOT / "samples" / "测试2_柯幻熊猫.pptx"),
    "测试3": (PAGE_DIR / "测试3", ROOT / "samples" / "测试3_柯幻熊猫_水墨版.pptx"),
}


def export_slides(pptx: Path, outdir: Path) -> int:
    outdir.mkdir(parents=True, exist_ok=True)
    app = win32com.client.Dispatch("PowerPoint.Application")
    pres = app.Presentations.Open(str(pptx), True, False, False)
    n = pres.Slides.Count
    for i in range(1, n + 1):
        pres.Slides(i).Export(str(outdir / f"s{i:02d}.png"), "PNG", 852, 1212)
    pres.Close()
    app.Quit()
    return n


def ssim(a: np.ndarray, b: np.ndarray) -> float:
    ga = cv2.cvtColor(a, cv2.COLOR_BGR2GRAY).astype(np.float64)
    gb = cv2.cvtColor(b, cv2.COLOR_BGR2GRAY).astype(np.float64)
    c1 = (0.01 * 255) ** 2
    c2 = (0.03 * 255) ** 2
    k = (11, 11)
    mu_a = cv2.GaussianBlur(ga, k, 1.5)
    mu_b = cv2.GaussianBlur(gb, k, 1.5)
    mu_a2, mu_b2, mu_ab = mu_a ** 2, mu_b ** 2, mu_a * mu_b
    sa = cv2.GaussianBlur(ga ** 2, k, 1.5) - mu_a2
    sb = cv2.GaussianBlur(gb ** 2, k, 1.5) - mu_b2
    sab = cv2.GaussianBlur(ga * gb, k, 1.5) - mu_ab
    num = (2 * mu_ab + c1) * (2 * sab + c2)
    den = (mu_a2 + mu_b2 + c1) * (sa + sb + c2)
    return float(np.mean(num / den))


def mae(a: np.ndarray, b: np.ndarray) -> float:
    return float(np.mean(np.abs(a.astype(np.int16) - b.astype(np.int16))))


def main() -> int:
    targets = [sys.argv[1]] if len(sys.argv) > 1 else list(SETS)
    rows = []
    for name in targets:
        page_dir, pptx = SETS[name]
        if not pptx.exists():
            print(f"[skip] {name}: {pptx} 不存在")
            continue
        outdir = OUT / name
        n = export_slides(pptx, outdir)
        pages = sorted(page_dir.glob("p*.jpg"))
        for i in range(1, n + 1):
            src = page_dir / f"p{i:02d}.jpg"
            ren = outdir / f"s{i:02d}.png"
            if not src.exists() or not ren.exists():
                continue
            a = cv2.imdecode(np.fromfile(str(src), dtype=np.uint8), cv2.IMREAD_COLOR)
            b = cv2.imdecode(np.fromfile(str(ren), dtype=np.uint8), cv2.IMREAD_COLOR)
            if a.shape != b.shape:
                b = cv2.resize(b, (a.shape[1], a.shape[0]))
            s = ssim(a, b)
            rows.append({"set": name, "page": i, "ssim": round(s, 4), "mae": round(mae(a, b), 2)})
            print(f"{name} P{i:02d}  SSIM={s:.3f}  MAE={mae(a,b):.1f}")

    OUT.mkdir(parents=True, exist_ok=True)
    csv_path = OUT / "report.csv"
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.DictWriter(fh, fieldnames=["set", "page", "ssim", "mae"])
        w.writeheader()
        w.writerows(rows)
    if rows:
        avg = sum(r["ssim"] for r in rows) / len(rows)
        worst = sorted(rows, key=lambda r: r["ssim"])[:5]
        print(f"\n平均 SSIM={avg:.3f}  共 {len(rows)} 页")
        print("最差 5 页:", [(r["set"], r["page"], r["ssim"]) for r in worst])
    print("saved", csv_path)
    return 0


if __name__ == "__main__":
    sys.exit(main())
