import win32com.client
from pathlib import Path

ROOT = Path(r"D:\dsh\面试区\pagewright")
DOCS = ROOT / "docs"
VER = DOCS / "verify"
VER.mkdir(parents=True, exist_ok=True)
SAMPLES = ROOT / "samples"

app = win32com.client.Dispatch("PowerPoint.Application")


def open_ro(p):
    return app.Presentations.Open(str(p), True, False, False)


# 1) 改标题
pres = open_ro(SAMPLES / "测试2_柯幻熊猫.pptx")
s = pres.Slides(3)
s.Export(str(VER / "01-改字前.png"), "PNG", 852, 1212)
for sh in s.Shapes:
    if sh.HasTextFrame and sh.TextFrame.HasText and "目录" in sh.TextFrame.TextRange.Text:
        sh.TextFrame.TextRange.Text = "目录 / CONTENTS（可编辑验证）"
        break
s.Export(str(VER / "02-改字后.png"), "PNG", 852, 1212)

# 2) 拖动图片
for sh in s.Shapes:
    if sh.Type == 13 and 400 < sh.Width < 700:
        sh.Left = sh.Left - 900000
        sh.Top = sh.Top + 400000
        break
s.Export(str(VER / "03-拖动图片.png"), "PNG", 852, 1212)
pres.Close()

# 3) 改表格
pres = open_ro(SAMPLES / "测试1_宏远+莱奥特.pptx")
s8 = pres.Slides(8)
for sh in s8.Shapes:
    if sh.HasTable:
        sh.Table.Cell(5, 2).Shape.TextFrame.TextRange.Text = "4 kg"
        break
s8.Export(str(VER / "04-改表格.png"), "PNG", 852, 1212)
pres.Close()

# 4) README 效果图
pres = open_ro(SAMPLES / "测试2_柯幻熊猫.pptx")
pres.Slides(1).Export(str(DOCS / "example-cover.png"), "PNG", 852, 1212)
pres.Slides(3).Export(str(DOCS / "example-toc.png"), "PNG", 852, 1212)
pres.Close()

pres = open_ro(SAMPLES / "测试1_宏远+莱奥特.pptx")
pres.Slides(8).Export(str(DOCS / "example-table.png"), "PNG", 852, 1212)
pres.Close()

pres = open_ro(SAMPLES / "测试3_柯幻熊猫_水墨版.pptx")
pres.Slides(8).Export(str(DOCS / "example-chart.png"), "PNG", 852, 1212)
pres.Close()

app.Quit()
print("verify + examples regenerated")
