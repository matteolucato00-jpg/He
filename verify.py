from pptx import Presentation
from pptx.util import Emu

p = Presentation("/projects/sandbox/Hedgepoint_Arabica_Hedging_Business_Case.pptx")
SW = p.slide_width
SH = p.slide_height
print(f"Slides: {len(p.slides._sldIdLst)}  |  size {Emu(SW).inches:.2f}x{Emu(SH).inches:.2f} in\n")

for i, slide in enumerate(p.slides, 1):
    n_txt = 0
    n_pic = 0
    n_tbl = 0
    off = []
    titles = []
    for sh in slide.shapes:
        if sh.shape_type == 13:
            n_pic += 1
        if sh.has_table:
            n_tbl += 1
        if sh.has_text_frame and sh.text_frame.text.strip():
            n_txt += 1
            # check overflow beyond slide bounds
            try:
                if sh.left is not None and sh.top is not None:
                    if sh.left + sh.width > SW + Emu(0).inches*0 + 9144*5:  # small tolerance
                        pass
                    right = sh.left + (sh.width or 0)
                    bottom = sh.top + (sh.height or 0)
                    if right > SW + 91440 or bottom > SH + 91440:  # >0.1in beyond
                        off.append((sh.text_frame.text[:25], Emu(right).inches, Emu(bottom).inches))
            except Exception:
                pass
            t = sh.text_frame.text.strip().split("\n")[0]
            if len(t) > 3:
                titles.append(t[:40])
    flag = "  <-- OVERFLOW" if off else ""
    print(f"Slide {i:2d}: texts={n_txt:2d} pics={n_pic} tables={n_tbl}{flag}")
    for o in off:
        print(f"        overflow: '{o[0]}' right={o[1]:.2f} bottom={o[2]:.2f}")
