# -*- coding: utf-8 -*-
"""v1.6 genis format testi: python test_v16.py"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import core  # noqa: E402

tmp = os.path.join(os.environ.get("TEMP", "."), "vs_test16")
os.makedirs(tmp, exist_ok=True)
ok_all = True


def check(name, path):
    global ok_all
    if os.path.isfile(path) and os.path.getsize(path) > 10:
        print(f"OK   {name}: {os.path.basename(path)} "
              f"({os.path.getsize(path)} bayt)")
    else:
        print(f"FAIL {name}: {path}")
        ok_all = False


# ---- test dosyalari
from PIL import Image  # noqa: E402
png = os.path.join(tmp, "resim.png")
Image.new("RGB", (300, 200), (60, 130, 220)).save(png)

from pptx import Presentation  # noqa: E402
pptx = os.path.join(tmp, "sunum.pptx")
p = Presentation()
s = p.slides.add_slide(p.slide_layouts[0])
s.shapes.title.text = "v1.6 Test"
p.save(pptx)

txt = os.path.join(tmp, "belge.txt")
with open(txt, "w", encoding="utf-8") as f:
    f.write("VS Donusturucu v1.6 genis format testi")

csv = os.path.join(tmp, "tablo.csv")
with open(csv, "w", encoding="utf-8") as f:
    f.write("ad,miktar\nelma,3\narmut,5\n")

# ---- sunum -> yeni hedefler (LibreOffice)
for t in ("jpg", "svg", "gif", "bmp", "tif", "ppt", "fodp"):
    try:
        check(f"pptx->{t}", core._libreoffice_run(pptx, t))
    except Exception as e:
        print(f"FAIL pptx->{t}: {e}")
        ok_all = False

# ---- writer/calc -> yeni hedefler
try:
    check("txt->doc", core._libreoffice_run(txt, "doc"))
    check("txt->fodt", core._libreoffice_run(txt, "fodt"))
except Exception as e:
    print("FAIL writer:", e)
    ok_all = False
xlsx = core._libreoffice_run(csv, "xlsx")
os.remove(csv)
try:
    check("xlsx->xls", core._libreoffice_run(xlsx, "xls"))
    check("xlsx->fods", core._libreoffice_run(xlsx, "fods"))
except Exception as e:
    print("FAIL calc:", e)
    ok_all = False

# ---- gorsel -> yeni hedefler (Pillow)
for t in ("avif", "tga", "ppm", "icns"):
    try:
        check(f"png->{t}", core.image_convert(png, t))
    except Exception as e:
        print(f"FAIL png->{t}: {e}")
        ok_all = False

# ---- pdf -> svg
docx = core._libreoffice_run(txt, "docx")
pdf = core.office_to_pdf(docx)
try:
    outs = core.pdf_to_svg(pdf)
    check("pdf->svg", outs[0])
    print(f"     pdf->svg sayfa sayisi: {len(outs)}")
except Exception as e:
    print(f"FAIL pdf->svg: {e}")
    ok_all = False

print("\nSONUC:", "TUM TESTLER GECTI" if ok_all else "BAZI TESTLER BASARISIZ")
sys.exit(0 if ok_all else 1)
