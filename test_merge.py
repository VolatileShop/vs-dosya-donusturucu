# -*- coding: utf-8 -*-
"""v1.4 birlestirme testi: python test_merge.py"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import core  # noqa: E402

tmp = os.path.join(os.environ.get("TEMP", "."), "vs_merge")
os.makedirs(tmp, exist_ok=True)
for f in os.listdir(tmp):  # onceki calismalarin ciktilarini temizle
    os.remove(os.path.join(tmp, f))

from PIL import Image  # noqa: E402
paths = []
for i, color in enumerate([(220, 60, 60), (60, 180, 90), (70, 90, 220)]):
    p = os.path.join(tmp, f"sayfa{i+1}.png")
    Image.new("RGB", (400, 300), color).save(p)
    paths.append(p)

# Seffaf png de test edelim
p = os.path.join(tmp, "seffaf.png")
Image.new("RGBA", (200, 200), (255, 0, 0, 128)).save(p)
paths.append(p)

out = core.images_to_single_pdf(paths)
print("cikti:", out, "|", os.path.getsize(out), "bayt")

import pymupdf  # noqa: E402
doc = pymupdf.open(out)
print("sayfa sayisi (beklenen 4):", doc.page_count)
assert doc.page_count == 4, "sayfa sayisi yanlis!"
doc.close()

# Ikinci cagrilda cakisma ismi kontrolu
out2 = core.images_to_single_pdf(paths)
print("ikinci cagri cakisma ismi:", os.path.basename(out2))
assert os.path.basename(out2).startswith("sayfa1 birlesik (1)")

print("BIRLESTIRME TESTLERI TAMAM")
