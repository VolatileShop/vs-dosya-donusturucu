# -*- coding: utf-8 -*-
"""VS Dosya Dönüştürücü - dönüşüm çekirdeği.

Motorlar:
- Ofis formatları: MS Office COM (varsa) -> LibreOffice headless (varsa)
- Görseller: Pillow
- PDF -> görsel: PyMuPDF
- TXT -> PDF: PyMuPDF
"""
from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
import traceback

try:
    import pymupdf as fitz
except ImportError:  # eski PyMuPDF
    import fitz

OFFICE_TARGETS = {"pdf"}
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff",
              ".gif"}
IMAGE_TARGETS = ["pdf", "jpg", "png", "webp", "avif", "bmp", "tif", "gif",
                 "tga", "ppm", "ico", "icns"]

# Ofis aileleri ve LibreOffice'in ücretsiz dönüştürebildiği hedefler
WRITER_EXTS = {".doc", ".docx", ".odt", ".rtf"}
CALC_EXTS = {".xls", ".xlsx", ".ods", ".csv"}
PRES_EXTS = {".ppt", ".pptx", ".odp"}
OFFICE_EXTS = WRITER_EXTS | CALC_EXTS | PRES_EXTS

WRITER_TARGETS = ["pdf", "docx", "doc", "odt", "fodt", "txt", "html",
                  "epub", "rtf"]
CALC_TARGETS = ["pdf", "xlsx", "xls", "ods", "fods", "csv", "html"]
PRES_TARGETS = ["pdf", "pptx", "ppt", "odp", "fodp", "html", "svg",
                "png", "jpg", "gif", "bmp", "tif"]
ALL_OFFICE_TARGETS = set(WRITER_TARGETS + CALC_TARGETS + PRES_TARGETS)

# LibreOffice'e giden görsel tipli sunum çıktıları
PRES_IMAGE_TARGETS = {"png", "jpg", "gif", "bmp", "tif", "svg"}

PDF_TARGETS = {"png", "jpg"}
TEXT_EXTS = {".txt", ".log", ".md"}
TEXT_TARGETS = {"pdf"}

SUPPORTED = (OFFICE_EXTS, IMAGE_EXTS, TEXT_EXTS)


def targets_for(ext: str) -> list[str]:
    """Bir uzantı için uygun hedef format listesi (kaynağın kendisi hariç)."""
    ext = ext.lower()
    if ext in WRITER_EXTS:
        targets = WRITER_TARGETS
    elif ext in CALC_EXTS:
        targets = CALC_TARGETS
    elif ext in PRES_EXTS:
        targets = PRES_TARGETS
    elif ext in IMAGE_EXTS:
        targets = IMAGE_TARGETS
    elif ext == ".pdf":
        targets = ["png", "jpg", "svg", "txt"]
    elif ext in TEXT_EXTS:
        # LibreOffice .md okuyamaz; metin dosyaları Writer hedeflerine gider
        targets = ["pdf"] if ext == ".md" else WRITER_TARGETS
    else:
        return []
    own = ext.lstrip(".")
    if own == "jpeg":
        own = "jpg"
    elif own == "tiff":
        own = "tif"
    return [t for t in targets if t != own]


class ConversionError(Exception):
    pass


# ---------------------------------------------------------------- ofis motoru

def _find_soffice() -> str | None:
    """LibreOffice soffice.exe yolunu bulur."""
    candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        os.path.expandvars(r"%LOCALAPPDATA%\Programs\LibreOffice\program\soffice.exe"),
    ]
    for c in candidates:
        if os.path.isfile(c):
            return c
    from shutil import which
    w = which("soffice")
    return w


def _office_com_convert(src: str, dst: str) -> None:
    """MS Office COM ile PDF'e çevirir (Word / Excel / PowerPoint)."""
    import win32com.client  # pywin32

    ext = os.path.splitext(src)[1].lower()
    dst_abs = os.path.abspath(dst)
    app = None
    try:
        if ext in (".pptx", ".ppt", ".odp"):
            app = win32com.client.DispatchEx("PowerPoint.Application")
            pres = app.Presentations.Open(os.path.abspath(src),
                                          ReadOnly=True, WithWindow=False)
            try:
                pres.SaveAs(dst_abs, 32)  # ppSaveAsPDF
            finally:
                pres.Close()
        elif ext in (".docx", ".doc", ".odt", ".rtf"):
            app = win32com.client.DispatchEx("Word.Application")
            app.Visible = False
            doc = app.Documents.Open(os.path.abspath(src), ReadOnly=True)
            try:
                doc.ExportAsFixedFormat(dst_abs, 17)  # wdExportFormatPDF
            finally:
                doc.Close(False)
        elif ext in (".xlsx", ".xls", ".ods"):
            app = win32com.client.DispatchEx("Excel.Application")
            app.Visible = False
            app.DisplayAlerts = False
            wb = app.Workbooks.Open(os.path.abspath(src), ReadOnly=True)
            try:
                wb.ExportAsFixedFormat(0, dst_abs)  # xlTypePDF
            finally:
                wb.Close(False)
        else:
            raise ConversionError(f"COM motoru bu uzantıyı bilmiyor: {ext}")
    finally:
        if app is not None:
            app.Quit()


def _dedupe(path: str, src: str) -> str:
    """Hedef kaynak dosyanın kendisiyse 'ad (1).ext' gibi yeni ad üret."""
    if os.path.abspath(path) != os.path.abspath(src):
        return path
    base, ext = os.path.splitext(path)
    i = 1
    while os.path.exists(f"{base} ({i}){ext}"):
        i += 1
    return f"{base} ({i}){ext}"


def _libreoffice_run(src: str, target: str) -> str:
    """LibreOffice headless ile herhangi bir hedefe çevirir."""
    soffice = _find_soffice()
    if not soffice:
        raise ConversionError(
            "Ofis motoru bulunamadı. MS Office ya da LibreOffice kurulu değil.\n"
            "LibreOffice kurmak için: winget install TheDocumentFoundation.LibreOffice"
        )
    filters = {
        "txt": "txt:Text (encoded):UTF8",
        "csv": "csv:Text - txt - csv (StarCalc):44,34,76",
    }
    # Önce geçici klasöre çevir; kaynakla ad çakışırsa ezmeyelim
    tmpdir = tempfile.mkdtemp(prefix="vs_lo_")
    try:
        cmd = [soffice, "--headless", "--norestore",
               "--convert-to", filters.get(target, target),
               "--outdir", tmpdir, os.path.abspath(src)]
        r = subprocess.run(cmd, capture_output=True, timeout=180,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        name = os.path.splitext(os.path.basename(src))[0] + "." + target
        out_tmp = os.path.join(tmpdir, name)
        if r.returncode != 0 or not os.path.isfile(out_tmp):
            err = r.stderr.decode("utf-8", "replace").strip()
            raise ConversionError(
                f"LibreOffice '{target}' dönüşümü başarısız: {err or r.returncode}")
        out = _dedupe(os.path.splitext(src)[0] + "." + target, src)
        shutil.move(out_tmp, out)
        return out
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


def office_to_pdf(src: str) -> str:
    dst = os.path.splitext(src)[0] + ".pdf"
    # Önce MS Office COM dene, olmazsa LibreOffice
    try:
        import win32com.client  # noqa: F401  sadece kurulum kontrolü
        _office_com_convert(src, dst)
        return dst
    except ImportError:
        pass
    except ConversionError:
        raise
    except Exception:
        # COM başarısız oldu (Office kurulu ama hata verdi) -> LibreOffice
        pass
    return _libreoffice_run(src, "pdf")


# ------------------------------------------------------------ görsel motoru

def image_convert(src: str, target: str) -> str:
    from PIL import Image
    target = target.lower()
    base = os.path.splitext(src)[0]
    img = Image.open(src)
    # JPEG/PDF/BMP alfa kanalını sevmez
    if img.mode in ("RGBA", "LA", "P") and target in ("jpg", "pdf", "bmp"):
        img = img.convert("RGBA")
        bg = Image.new("RGB", img.size, (255, 255, 255))
        bg.paste(img, mask=img.split()[-1])
        img = bg
    elif img.mode == "P":
        img = img.convert("RGB")
    if target == "pdf":
        dst = _dedupe(base + ".pdf", src)
        img.save(dst, "PDF", resolution=100.0)
    else:
        dst = _dedupe(f"{base}.{target}", src)
        if target == "jpg":
            img.save(dst, "JPEG", quality=92)
        elif target == "ico":
            img.save(dst, "ICO", sizes=[(256, 256), (64, 64), (32, 32),
                                        (16, 16)])
        elif target == "gif" and img.mode in ("RGBA", "RGB"):
            img.convert("P", palette=Image.ADAPTIVE, colors=256).save(dst)
        elif target == "ppm":
            img.convert("RGB").save(dst, "PPM")
        elif target == "avif":
            img.save(dst, "AVIF")
        elif target == "icns":
            w, h = img.size
            size = min(w, h)
            left, top = (w - size) // 2, (h - size) // 2
            sq = img.crop((left, top, left + size, top + size)).convert("RGBA")
            if size > 512:
                sq = sq.resize((512, 512))
            sq.save(dst, "ICNS")
        else:
            img.save(dst)
    return dst


# -------------------------------------------------------------- pdf motoru

def pdf_to_images(src: str, target: str) -> list[str]:
    target = "jpg" if target == "jpeg" else target
    outs = []
    doc = fitz.open(src)
    try:
        base = os.path.splitext(src)[0]
        for i, page in enumerate(doc, start=1):
            pix = page.get_pixmap(dpi=200)
            suffix = "" if doc.page_count == 1 else f"_sayfa{i}"
            dst = f"{base}{suffix}.{target}"
            pix.save(dst)
            outs.append(dst)
    finally:
        doc.close()
    return outs


def pdf_to_svg(src: str) -> list[str]:
    """Her sayfayı vektörel SVG olarak çıkarır."""
    outs = []
    doc = fitz.open(src)
    try:
        base = os.path.splitext(src)[0]
        for i, page in enumerate(doc, start=1):
            suffix = "" if doc.page_count == 1 else f"_sayfa{i}"
            dst = _dedupe(f"{base}{suffix}.svg", src)
            with open(dst, "w", encoding="utf-8") as f:
                f.write(page.get_svg_image(text_as_path=True))
            outs.append(dst)
    finally:
        doc.close()
    return outs


def images_to_single_pdf(paths: list[str]) -> str:
    """Birden fazla görseli tek çok sayfalı PDF'te birleştirir."""
    from PIL import Image
    pages = []
    for p in paths:
        img = Image.open(p)
        if img.mode in ("RGBA", "LA", "P"):
            img = img.convert("RGBA")
            bg = Image.new("RGB", img.size, (255, 255, 255))
            bg.paste(img, mask=img.split()[-1])
            img = bg
        elif img.mode != "RGB":
            img = img.convert("RGB")
        pages.append(img)
    first = os.path.splitext(paths[0])[0]
    cand = first + " birlesik.pdf"
    i = 1
    while os.path.exists(cand):
        cand = f"{first} birlesik ({i}).pdf"
        i += 1
    pages[0].save(cand, "PDF", resolution=100.0, save_all=True,
                  append_images=pages[1:])
    return cand


def pdf_to_text(src: str) -> str:
    doc = fitz.open(src)
    try:
        text = "\n\n".join(page.get_text() for page in doc)
    finally:
        doc.close()
    dst = _dedupe(os.path.splitext(src)[0] + ".txt", src)
    with open(dst, "w", encoding="utf-8") as fh:
        fh.write(text)
    return dst


_FONT_CANDIDATES = [r"C:\Windows\Fonts\arial.ttf", r"C:\Windows\Fonts\times.ttf"]


def _pick_font() -> str | None:
    for f in _FONT_CANDIDATES:
        if os.path.isfile(f):
            return f
    return None


def text_to_pdf(src: str) -> str:
    dst = _dedupe(os.path.splitext(src)[0] + ".pdf", src)
    with open(src, "r", encoding="utf-8", errors="replace") as fh:
        lines = fh.read().splitlines()

    doc = fitz.open()
    font_path = _pick_font()
    font_name = "F0" if font_path else "helv"

    page_w, page_h = fitz.paper_size("a4")
    margin, line_h, size = 48, 15, 10.5
    per_page = int((page_h - 2 * margin) / line_h)

    def _new_page():
        page = doc.new_page(width=page_w, height=page_h)
        if font_path:
            page.insert_font(fontname=font_name, fontfile=font_path)
        return page

    page = _new_page()
    y = margin
    for i, line in enumerate(lines):
        if i and i % per_page == 0:
            page = _new_page()
            y = margin
        try:
            page.insert_text((margin, y), line[:110], fontsize=size,
                             fontname=font_name)
        except Exception:
            page.insert_text((margin, y), line.encode("ascii", "replace")
                             .decode()[:110], fontsize=size)
        y += line_h
    doc.save(dst)
    doc.close()
    return dst


# ---------------------------------------------------------------- yönlendirici

def convert(src: str, target: str) -> list[str]:
    """Tek dosyayı dönüştürür; üretilen çıktı yollarının listesini döner."""
    if not os.path.isfile(src):
        raise ConversionError(f"Dosya bulunamadı: {src}")
    ext = os.path.splitext(src)[1].lower()
    target = target.lower()
    if ext == ".pdf" and target in PDF_TARGETS:
        return pdf_to_images(src, target)
    if ext == ".pdf" and target == "svg":
        return pdf_to_svg(src)
    if ext == ".pdf" and target == "txt":
        return [pdf_to_text(src)]
    if ext in OFFICE_EXTS:
        if target == "pdf":
            return [office_to_pdf(src)]
        if target in ALL_OFFICE_TARGETS or target in PRES_IMAGE_TARGETS:
            return [_libreoffice_run(src, target)]
    if ext in IMAGE_EXTS and target in IMAGE_TARGETS:
        return [image_convert(src, target)]
    if ext in TEXT_EXTS and target == "pdf":
        return [text_to_pdf(src)]
    if ext in TEXT_EXTS:
        # txt/md -> docx, odt, html, epub... LibreOffice ile
        return [_libreoffice_run(src, target)]
    raise ConversionError(f"'{ext}' → '{target}' dönüşümü desteklenmiyor.")


def convert_safe(src: str, target: str, log) -> tuple[bool, list[str]]:
    """Hata yutan dönüşüm: (başarılı_mı, çıktılar)."""
    try:
        return True, convert(src, target)
    except ConversionError as e:
        log(f"✗ {os.path.basename(src)}: {e}")
        return False, []
    except Exception as e:
        log(f"✗ {os.path.basename(src)}: beklenmeyen hata: {e}")
        if "--debug" in sys.argv:
            traceback.print_exc()
        return False, []
