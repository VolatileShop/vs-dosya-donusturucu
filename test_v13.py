# -*- coding: utf-8 -*-
"""v1.3 genis format testi: python test_v13.py"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import core  # noqa: E402

tmp = os.path.join(os.environ.get("TEMP", "."), "vs_test13")
os.makedirs(tmp, exist_ok=True)
ok_all = True


def check(name, path):
    global ok_all
    if os.path.isfile(path) and os.path.getsize(path) > 10:
        print(f"OK  {name}: {os.path.basename(path)} "
              f"({os.path.getsize(path)} bayt)")
    else:
        print(f"FAIL {name}: {path}")
        ok_all = False


# ---- hedef listeleri (v1.6 genis listeler)
assert core.targets_for(".pptx") == ["pdf", "ppt", "odp", "fodp", "html",
                                     "svg", "png", "jpg", "gif", "bmp", "tif"]
assert core.targets_for(".docx") == ["pdf", "doc", "odt", "fodt", "txt",
                                     "html", "epub", "rtf"]
assert core.targets_for(".xlsx") == ["pdf", "xls", "ods", "fods", "csv",
                                     "html"]
assert core.targets_for(".jpg") == ["pdf", "png", "webp", "avif", "bmp",
                                    "tif", "gif", "tga", "ppm", "ico",
                                    "icns"]
assert core.targets_for(".pdf") == ["png", "jpg", "svg", "txt"]
assert core.targets_for(".md") == ["pdf"]
print("OK  hedef listeleri")

# ---- test dosyalari
txt = os.path.join(tmp, "belge.txt")
with open(txt, "w", encoding="utf-8") as f:
    f.write("VS Donusturucu v1.3 testi\nIkinci satir: sguc")

csv = os.path.join(tmp, "tablo.csv")
with open(csv, "w", encoding="utf-8") as f:
    f.write("ad,miktar\nelma,3\narmut,5\n")

from PIL import Image  # noqa: E402
png = os.path.join(tmp, "resim.png")
Image.new("RGB", (300, 200), (60, 130, 220)).save(png)

from pptx import Presentation  # noqa: E402
pptx = os.path.join(tmp, "sunum.pptx")
p = Presentation()
s = p.slides.add_slide(p.slide_layouts[0])
s.shapes.title.text = "v1.3 Test"
p.save(pptx)

# ---- ofis/LibreOffice donusumleri
check("txt->docx", core._libreoffice_run(txt, "docx"))
check("docx->pdf", core.office_to_pdf(txt.replace(".txt", ".docx")))
check("txt->odt", core._libreoffice_run(txt, "odt"))
check("txt->html", core._libreoffice_run(txt, "html"))
check("txt->epub", core._libreoffice_run(txt, "epub"))
check("csv->xlsx", core._libreoffice_run(csv, "xlsx"))
check("xlsx->ods", core._libreoffice_run(csv.replace(".csv", ".xlsx"), "ods"))
os.remove(csv)  # kaynak adıyla cakisma olmadan temiz xlsx->csv testi
check("xlsx->csv", core._libreoffice_run(csv.replace(".csv", ".xlsx"), "csv"))
check("pptx->odp", core._libreoffice_run(pptx, "odp"))
check("pptx->png", core._libreoffice_run(pptx, "png"))
check("pptx->html", core._libreoffice_run(pptx, "html"))

# ---- gorsel donusumleri
check("png->ico", core.image_convert(png, "ico"))
check("png->bmp", core.image_convert(png, "bmp"))
check("png->gif", core.image_convert(png, "gif"))
check("png->tif", core.image_convert(png, "tif"))
check("png->webp", core.image_convert(png, "webp"))

# ---- pdf->txt
pdf = core.office_to_pdf(txt.replace(".txt", ".docx"))
check("docx->pdf", pdf)
os.remove(txt)  # kaynak adıyla cakisma olmadan temiz pdf->txt testi
check("pdf->txt", core.pdf_to_text(pdf))

print("\nSONUC:", "TUM TESTLER GECTI" if ok_all else "BAZI TESTLER BASARISIZ")
sys.exit(0 if ok_all else 1)
