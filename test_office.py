# -*- coding: utf-8 -*-
"""PPTX->PDF testi: once ornek sunum uretir, sonra LibreOffice ile cevirir."""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pptx import Presentation  # noqa: E402

tmp = os.path.join(os.environ.get("TEMP", "."), "vs_test")
os.makedirs(tmp, exist_ok=True)
pptx = os.path.join(tmp, "test.pptx")

p = Presentation()
s = p.slides.add_slide(p.slide_layouts[0])
s.shapes.title.text = "VS Test Sunumu"
s.placeholders[1].text = "Donusturucu testi"
p.save(pptx)
print("ornek sunum:", pptx)

import core  # noqa: E402
out = core.office_to_pdf(pptx)
print("PPTX->PDF OK:", out, "| boyut:", os.path.getsize(out), "bayt")
