from pptx import Presentation
from pptx.util import Emu
p = Presentation(r"D:\dsh\面试区\pdf2pptx\work\demo_p03.pptx")
print("slide size:", p.slide_width, p.slide_height, "=", p.slide_width/914400, "x", p.slide_height/914400, "in")
for si, s in enumerate(p.slides):
    tb = pic = tbl = other = 0
    for sh in s.shapes:
        if sh.has_text_frame and sh.text_frame.text.strip():
            tb += 1
        elif sh.shape_type == 13:
            pic += 1
        elif sh.has_table:
            tbl += 1
        else:
            other += 1
    print(f"slide{si+1}: text={tb} picture={pic} table={tbl} other={other}")
    # 打印前几个文本
    texts = [sh.text_frame.text[:24] for sh in s.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
    print("  sample:", texts[:6])
