# -*- coding: utf-8 -*-
"""Hızlı motor testi: python test_engines.py"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import core  # noqa: E402

tmp = os.path.join(os.environ.get("TEMP", "."), "vs_test")
os.makedirs(tmp, exist_ok=True)

txt = os.path.join(tmp, "deneme.txt")
with open(txt, "w", encoding="utf-8") as f:
    f.write("Merhaba dunya!\nIkinci satir")
print("TXT->PDF OK:", core.text_to_pdf(txt))
print("PDF->PNG OK:", core.pdf_to_images(os.path.join(tmp, "deneme.pdf"), "png"))

from PIL import Image  # noqa: E402
png = os.path.join(tmp, "resim.png")
Image.new("RGB", (200, 100), (90, 110, 200)).save(png)
print("IMG->JPG OK:", core.image_convert(png, "jpg"))
print("IMG->PDF OK:", core.image_convert(png, "pdf"))
print("TUM MOTORLAR TAMAM")
