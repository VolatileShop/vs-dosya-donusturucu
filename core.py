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
import subprocess
import sys
import traceback

try:
    import pymupdf as fitz
except ImportError:  # eski PyMuPDF
    import fitz

OFFICE_TARGETS = {"pdf"}
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff"}
IMAGE_TARGETS = {"jpg", "png", "webp", "pdf"}
OFFICE_EXTS = {".pptx", ".ppt", ".docx", ".doc", ".xlsx", ".xls",
               ".odt", ".ods", ".odp", ".rtf"}
PDF_TARGETS = {"png", "jpg"}
TEXT_EXTS = {".txt", ".log", ".csv", ".md"}
TEXT_TARGETS = {"pdf"}

SUPPORTED = (OFFICE_EXTS, IMAGE_EXTS, TEXT_EXTS)


def targets_for(ext: str) -> list[str]:
    """Bir uzantı için uygun hedef format listesi."""
    ext = ext.lower()
    if ext in OFFICE_EXTS:
        return ["pdf"]
    if ext in IMAGE_EXTS:
        return ["pdf", "jpg", "png", "webp"]
    if ext == ".pdf":
        return ["png", "jpg"]
    if ext in TEXT_EXTS:
        return ["pdf"]
    return []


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


def _libreoffice_convert(src: str, dst_dir: str) -> str:
    """LibreOffice headless ile PDF'e çevirir, çıktı yolunu döner."""
    soffice = _find_soffice()
    if not soffice:
        raise ConversionError(
            "Ofis motoru bulunamadı. MS Office ya da LibreOffice kurulu değil.\n"
            "LibreOffice kurmak için: winget install TheDocumentFoundation.LibreOffice"
        )
    cmd = [soffice, "--headless", "--norestore", "--convert-to", "pdf",
           "--outdir", dst_dir, os.path.abspath(src)]
    r = subprocess.run(cmd, capture_output=True, timeout=180,
                       creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    out = os.path.splitext(src)[0] + ".pdf"
    if r.returncode != 0 or not os.path.isfile(out):
        err = r.stderr.decode("utf-8", "replace").strip()
        raise ConversionError(f"LibreOffice dönüşümü başarısız: {err or r.returncode}")
    return out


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
    return _libreoffice_convert(src, os.path.dirname(os.path.abspath(src)))


# ------------------------------------------------------------ görsel motoru

def image_convert(src: str, target: str) -> str:
    from PIL import Image
    target = target.lower()
    base = os.path.splitext(src)[0]
    img = Image.open(src)
    # JPEG/PDF alfa kanalını sevmez
    if img.mode in ("RGBA", "LA", "P") and target in ("jpg", "pdf"):
        img = img.convert("RGBA")
        bg = Image.new("RGB", img.size, (255, 255, 255))
        bg.paste(img, mask=img.split()[-1])
        img = bg
    elif img.mode == "P":
        img = img.convert("RGB")
    if target == "pdf":
        dst = base + ".pdf"
        img.save(dst, "PDF", resolution=100.0)
    else:
        dst = f"{base}.{target}"
        if target == "jpg":
            img.save(dst, "JPEG", quality=92)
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


_FONT_CANDIDATES = [r"C:\Windows\Fonts\arial.ttf", r"C:\Windows\Fonts\times.ttf"]


def _pick_font() -> str | None:
    for f in _FONT_CANDIDATES:
        if os.path.isfile(f):
            return f
    return None


def text_to_pdf(src: str) -> str:
    dst = os.path.splitext(src)[0] + ".pdf"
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
    if ext in OFFICE_EXTS and target == "pdf":
        return [office_to_pdf(src)]
    if ext in IMAGE_EXTS and target in IMAGE_TARGETS:
        return [image_convert(src, target)]
    if ext in TEXT_EXTS and target == "pdf":
        return [text_to_pdf(src)]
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
