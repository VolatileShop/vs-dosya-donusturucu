# -*- coding: utf-8 -*-
"""VS Dosya Dönüştürücü - modern masaüstü arayüzü (CustomTkinter)."""
from __future__ import annotations

import json
import os
import socket
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox

import customtkinter as ctk

import appicon
import core

# Sürükle-bırak varsa kullan, yoksa normal akışla devam et
try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    DND_IMPORT_OK = True
except Exception:
    DND_IMPORT_OK = False

APP_NAME = "VS Dönüştürücü"
APP_TITLE = "VS Dosya Dönüştürücü"
APP_VERSION = "1.5.3"

# Tek-örnek: bu port üzerinden ikinci başlatmalar dosyaları aktarır
INSTANCE_PORT = 47631
# Yerel dosya aktarımında kabul edilebilen en büyük mesaj
TRANSFER_LIMIT = 1 * 1024 * 1024

REPO = "VolatileShop/vs-dosya-donusturucu"
ASSET = "VS.Dosya.Donusturucu.exe"

# ---------------------------------------------------------------- palet
COL_BG = "#0d0f14"
COL_CARD = "#161a22"
COL_CARD2 = "#1c2230"
COL_INPUT = "#12151c"
COL_ACCENT = "#7c5cff"
COL_ACCENT_HOVER = "#9478ff"
COL_SUCCESS = "#41d08a"
COL_DANGER = "#ff5c6c"
COL_WARN = "#ffb454"
COL_TEXT = "#eef0f6"
COL_MUTED = "#8b93a7"
COL_BORDER = "#262d3d"
COL_GO_ON = "#7c5cff"
COL_GO_ON_HOVER = "#9478ff"
COL_GO_OFF = "#232a3c"

IMG_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff", ".gif"}

FILE_ICONS = {
    ".pptx": "📊", ".ppt": "📊", ".odp": "📊",
    ".docx": "📄", ".doc": "📄", ".odt": "📄", ".rtf": "📄",
    ".xlsx": "📈", ".xls": "📈", ".ods": "📈", ".csv": "📈",
    ".pdf": "📕", ".txt": "📝", ".md": "📝", ".log": "📝",
    ".png": "🖼️", ".jpg": "🖼️", ".jpeg": "🖼️", ".webp": "🖼️",
    ".bmp": "🖼️", ".tif": "🖼️", ".tiff": "🖼️", ".gif": "🖼️",
}


def _icon_for(path: str) -> str:
    return FILE_ICONS.get(os.path.splitext(path)[1].lower(), "📎")


def _human_size(path: str) -> str:
    try:
        n = os.path.getsize(path)
    except OSError:
        return ""
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024:
            return f"{n:.0f} {unit}" if unit == "B" else f"{n:.1f} {unit}"
        n /= 1024
    return f"{n:.1f} TB"


# ------------------------------------------------------------ tek örnek

def _try_bind():
    """İlk örnek dinleme soketini açar, açamazsa None döner."""
    srv = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    if sys.platform == "win32":
        # Windows'ta SO_REUSEADDR ikinci bir bind'e izin verir
        srv.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
    try:
        srv.bind(("127.0.0.1", INSTANCE_PORT))
        srv.listen(4)
        return srv
    except OSError:
        srv.close()
        return None


def _forward(paths):
    """Çalışan örneğe dosya yollarını iletir."""
    try:
        with socket.create_connection(("127.0.0.1", INSTANCE_PORT),
                                      timeout=2) as s:
            s.sendall(json.dumps(paths).encode("utf-8"))
        return True
    except OSError:
        return False


def _listen(app, srv):
    """Gelen dosya aktarımlarını dinler (arka plan thread'i)."""
    while True:
        try:
            conn, _ = srv.accept()
            data = b""
            while len(data) < TRANSFER_LIMIT:
                chunk = conn.recv(65536)
                if not chunk:
                    break
                data += chunk
            conn.close()
            if not data:
                continue
            paths = json.loads(data.decode("utf-8"))

            def _add():
                app._add_files(paths)
                app.deiconify()
                app.lift()
                app.focus_force()

            app.after(0, _add)
        except Exception:
            continue


# ------------------------------------------------------------ güncelleme

def _exe_path():
    """Kurulu exe'nin yolu (derlenmemiş modda None)."""
    if getattr(sys, "frozen", False):
        return os.path.abspath(sys.executable)
    return None


def _cleanup_old_update():
    """Kendini güncellerken kalan .eski dosyasını siler."""
    exe = _exe_path()
    if exe:
        try:
            os.remove(exe + ".eski")
        except OSError:
            pass


def _newer(a, b):
    """'1.2.0' > '1.2' gibi kıyas (uzunluk farklıysa sıfırlarla tamamlar)."""
    def nums(v):
        return [int(p) for p in v.split(".") if p.isdigit()]
    try:
        na, nb = nums(a), nums(b)
    except ValueError:
        return False
    n = max(len(na), len(nb))
    na += [0] * (n - len(na))
    nb += [0] * (n - len(nb))
    return na > nb


def _latest_tag_html():
    """API limiti dolunca yedek: releases/latest yönlendirmesinden sürüm."""
    import urllib.request
    url = f"https://github.com/{REPO}/releases/latest"
    req = urllib.request.Request(
        url, headers={"User-Agent": "VS-Dosya-Donusturucu"})
    with _urlopen(req, timeout=10) as r:
        final = r.geturl()
    if "/tag/" in final:
        return final.rsplit("/tag/", 1)[1].lstrip("v")
    return None


def _urlopen(req, timeout=10):
    """Sistem proxy ayarlari bozuksa dogrudan baglantiyla dener."""
    import urllib.error
    import urllib.request
    try:
        return urllib.request.urlopen(req, timeout=timeout)
    except urllib.error.URLError as e:
        if "unknown url type" in str(e) or "proxy" in str(e).lower() or \
                "timed out" in str(e).lower():
            opener = urllib.request.build_opener(
                urllib.request.ProxyHandler({}))
            return opener.open(req, timeout=timeout)
        raise


def _check_update():
    """Yeni sürüm varsa (sürüm, url, beklenen boyut) döner, yoksa None."""
    import urllib.request
    url = f"https://api.github.com/repos/{REPO}/releases/latest"
    req = urllib.request.Request(
        url, headers={"User-Agent": "VS-Dosya-Donusturucu"})
    try:
        with _urlopen(req, timeout=10) as r:
            data = json.loads(r.read().decode("utf-8"))
    except Exception:
        # API hiz limiti (403) vb. -> HTML yonlendirmesiyle dene
        tag = _latest_tag_html()
        if not tag:
            raise
        if _newer(tag, APP_VERSION):
            dl = f"https://github.com/{REPO}/releases/latest/download/{ASSET}"
            return tag, dl, None
        return None
    tag = data.get("tag_name", "").lstrip("v")
    if not (tag and _newer(tag, APP_VERSION)):
        return None
    size = None
    for a in data.get("assets", []):
        if a.get("name") == ASSET:
            size = a.get("size")
            break
    dl = f"https://github.com/{REPO}/releases/latest/download/{ASSET}"
    return tag, dl, size


# ---------------------------------------------------------------- arayüz

class App(ctk.CTk):
    def __init__(self, files=None):
        self._dnd = False
        super().__init__()
        if DND_IMPORT_OK:
            try:
                # CustomTkiter köküne tkdnd paketini yükle; olmazsa
                # sürükle-bıraksız devam (antivirüs ilk tarama kilidi vb.)
                TkinterDnD.require(self)
                self._dnd = True
            except Exception:
                self._dnd = False

        ctk.set_appearance_mode("dark")
        self.title(f"{APP_TITLE} v{APP_VERSION}")
        self.configure(fg_color=COL_BG)
        self.resizable(False, False)
        self._set_window_icon()

        self.files: list[str] = []
        self._busy = False
        self._checking = False
        self._downloading = False
        self.last_dir = None

        self._f_title = ctk.CTkFont(family="Segoe UI", size=19, weight="bold")
        self._f_sub = ctk.CTkFont(family="Segoe UI", size=12)
        self._f_chip = ctk.CTkFont(family="Segoe UI", size=12)
        self._f_btn = ctk.CTkFont(family="Segoe UI", size=13, weight="bold")
        self._f_small = ctk.CTkFont(family="Segoe UI", size=12)

        self._build_ui()
        if files:
            self._add_files(files)
        self._center()

    # ------------------------------------------------------------- yerleşim

    def _set_window_icon(self):
        """Pencere + görev çubuğu ikonu.

        iconphoto (başlık çubuğu) + iconbitmap (görev çubuğu — Windows
        burada gerçek .ico bekler). .ico, _MEI'den kalicil konuma
        kopyalanir; boylece dosya kulpu _MEI'ye baglanmaz.
        """
        try:
            self._icon_ref = tk.PhotoImage(data=appicon.ICON_PNG_B64)
            self.iconphoto(True, self._icon_ref)
        except Exception:
            pass
        self.after(250, self._apply_taskbar_icon)

    def _taskbar_ico_path(self):
        src_dir = getattr(sys, "_MEIPASS",
                          os.path.dirname(os.path.abspath(__file__)))
        src = os.path.join(src_dir, "assets", "logo.ico")
        if not os.path.isfile(src):
            return None
        dst_dir = os.path.join(
            os.environ.get("LOCALAPPDATA", os.environ.get("TEMP", ".")),
            "VS Dosya Donusturucu")
        dst = os.path.join(dst_dir, "logo.ico")
        try:
            os.makedirs(dst_dir, exist_ok=True)
            with open(src, "rb") as a, open(dst, "wb") as b:
                b.write(a.read())
            return dst
        except OSError:
            return src if os.path.isfile(src) else None

    def _apply_taskbar_icon(self):
        ico = self._taskbar_ico_path()
        if ico:
            try:
                self.iconbitmap(ico)
            except Exception:
                pass

    def _build_ui(self):
        pad_x = 20

        # Üst başlık
        head = ctk.CTkFrame(self, fg_color="transparent")
        head.pack(fill="x", padx=pad_x, pady=(18, 4))
        logo = ctk.CTkLabel(head, text="⚡", font=(None, 24))
        logo.pack(side="left")
        ctk.CTkLabel(head, text=APP_NAME, font=self._f_title,
                     text_color=COL_TEXT).pack(side="left", padx=(8, 0))
        ver = ctk.CTkLabel(head, text=f"v{APP_VERSION}", font=(None, 11),
                           text_color=COL_ACCENT, fg_color=COL_CARD2,
                           corner_radius=8)
        ver.pack(side="left", padx=(10, 0), pady=(4, 0))

        ctk.CTkLabel(head, text="her formata, tek tıkla", font=self._f_sub,
                     text_color=COL_MUTED).pack(side="right", pady=(6, 0))

        # Sürükle-bırak alanı
        self.drop = ctk.CTkFrame(
            self, height=132, corner_radius=16, fg_color=COL_CARD,
            border_width=2, border_color=COL_BORDER, cursor="hand2")
        self.drop.pack(fill="x", padx=pad_x, pady=(12, 6))
        self.drop.pack_propagate(False)
        d_in = ctk.CTkFrame(self.drop, fg_color="transparent")
        d_in.place(relx=0.5, rely=0.5, anchor="center")
        ctk.CTkLabel(d_in, text="⬇", font=(None, 26),
                     text_color=COL_ACCENT).pack()
        self.drop_title = ctk.CTkLabel(
            d_in, text="Dosyaları buraya bırak", font=self._f_btn,
            text_color=COL_TEXT)
        self.drop_title.pack()
        self.drop_sub = ctk.CTkLabel(
            d_in, text="ya da tıklayarak seç" if self._dnd
            else "sürükle-bırak bu oturumda kapalı",
            font=self._f_small, text_color=COL_MUTED)
        self.drop_sub.pack()
        for w in (self.drop, d_in, self.drop_title, self.drop_sub):
            w.bind("<Button-1>", lambda e: self._pick_files())
            if w is not self.drop:
                pass
        self.drop.bind("<Enter>",
                       lambda e: self.drop.configure(border_color=COL_ACCENT))
        self.drop.bind("<Leave>",
                       lambda e: self.drop.configure(border_color=COL_BORDER))
        if self._dnd:
            self.drop.drop_target_register(DND_FILES)
            self.drop.dnd_bind("<<Drop>>", self._on_drop)

        # Dosya listesi (boşken gizli)
        self.file_area = ctk.CTkScrollableFrame(
            self, height=118, corner_radius=12, fg_color=COL_INPUT,
            scrollbar_button_color=COL_CARD2)
        # Hedef satırı
        row = ctk.CTkFrame(self, fg_color="transparent")
        row.pack(fill="x", padx=pad_x, pady=(10, 2))
        ctk.CTkLabel(row, text="HEDEF FORMAT", font=(None, 11),
                     text_color=COL_MUTED).pack(side="left")
        self.combo = ctk.CTkOptionMenu(
            row, values=["-"], state="disabled", width=180, height=32,
            corner_radius=10, fg_color=COL_CARD2, button_color=COL_ACCENT,
            button_hover_color=COL_ACCENT_HOVER, text_color=COL_TEXT,
            dropdown_fg_color=COL_CARD2, font=self._f_chip)
        self.combo.pack(side="right")

        # Dönüştür düğmesi
        self.go = ctk.CTkButton(
            self, text="DÖNÜŞTÜR   ⚡", command=self._start, height=46,
            corner_radius=14, fg_color=COL_GO_OFF, text_color=COL_MUTED,
            hover_color=COL_GO_OFF, font=(None, 15, "bold"),
            state="disabled")
        self.go.pack(fill="x", padx=pad_x, pady=(10, 4))

        # İlerleme çubuğu (gizli)
        self.pbar = ctk.CTkProgressBar(self, height=6, corner_radius=3,
                                       fg_color=COL_CARD2,
                                       progress_color=COL_ACCENT)
        self.pbar.set(0)

        # Alt satır: durum + küçük düğmeler
        bottom = ctk.CTkFrame(self, fg_color="transparent")
        bottom.pack(fill="x", padx=pad_x, pady=(2, 6))
        self.status = ctk.CTkLabel(
            bottom,
            text=("Sürükle-bırak hazır ✔" if self._dnd
                  else "Dosya seçerek kullan"),
            font=self._f_small, text_color=COL_MUTED, anchor="w")
        self.status.pack(side="left", fill="x", expand=True)

        for txt, cmd in (("Temizle", self._clear),
                         ("Klasörü Aç", self._open_folder),
                         ("⟳ Güncelleme", self._manual_check)):
            b = ctk.CTkButton(bottom, text=txt, command=cmd, height=28,
                              corner_radius=9, fg_color="transparent",
                              border_width=1, border_color=COL_BORDER,
                              hover_color=COL_CARD, font=self._f_small,
                              text_color=COL_MUTED)
            b.pack(side="right", padx=(6, 0))

    def _center(self):
        self.update_idletasks()
        w, h = self.winfo_width(), self.winfo_height()
        x = (self.winfo_screenwidth() - w) // 2
        y = (self.winfo_screenheight() - h) // 3
        self.geometry(f"+{x}+{y}")

    # ------------------------------------------------------------- dosyalar

    def _on_drop(self, event):
        paths = self.tk.splitlist(event.data)
        self._add_files(paths)

    def _pick_files(self):
        paths = filedialog.askopenfilenames(title="Dönüştürülecek dosyalar")
        self._add_files(paths)

    def _add_files(self, paths):
        allowed = (core.OFFICE_EXTS | core.IMAGE_EXTS | core.TEXT_EXTS
                   | {".pdf"})
        added = 0
        for p in paths:
            p = p.strip("{}")
            if os.path.isfile(p) and p not in self.files:
                if os.path.splitext(p)[1].lower() in allowed:
                    self.files.append(p)
                    added += 1
                else:
                    self._log(f"✗ desteklenmeyen: {os.path.basename(p)}",
                              COL_DANGER)
        if added:
            self._refresh()
        else:
            self._refresh_status()

    def _remove_file(self, path):
        if path in self.files:
            self.files.remove(path)
        self._refresh()

    def _refresh(self):
        # Dosya kartları
        for w in self.file_area.winfo_children():
            w.destroy()
        for f in self.files:
            row = ctk.CTkFrame(self.file_area, fg_color=COL_CARD2,
                               corner_radius=9)
            row.pack(fill="x", pady=2, padx=2)
            ctk.CTkLabel(row, text=_icon_for(f), font=(None, 14)) \
                .pack(side="left", padx=(10, 4))
            name = os.path.basename(f)
            lbl = f"{name}   ·  {_human_size(f)}"
            ctk.CTkLabel(row, text=lbl, font=self._f_chip,
                         text_color=COL_TEXT, anchor="w").pack(
                side="left", fill="x", expand=True)
            ctk.CTkButton(row, text="✕", width=28, height=24, corner_radius=8,
                          fg_color="transparent", hover_color=COL_DANGER,
                          text_color=COL_MUTED,
                          command=lambda p=f: self._remove_file(p)) \
                .pack(side="right", padx=(0, 6))

        if self.files:
            if not self.file_area.winfo_ismapped():
                self.file_area.pack(fill="x", padx=20, pady=(0, 2),
                                    before=self.go)
            all_targets = set()
            ok = True
            for f in self.files:
                t = core.targets_for(os.path.splitext(f)[1])
                if not t:
                    ok = False
                all_targets.update(t)
            targets = sorted(all_targets, key=lambda t: (t != "pdf", t))
            self.combo.configure(values=targets,
                                 state="readonly" if targets else "disabled")
            if targets:
                self.combo.set(targets[0])
            self._set_go(ok and bool(targets))
        else:
            self.file_area.pack_forget()
            self.combo.configure(values=["-"], state="disabled")
            self.combo.set("-")
            self._set_go(False)
        self._refresh_status()

    def _refresh_status(self):
        if not self.files:
            self._log("Sürükle-bırak hazır ✔" if self._dnd
                      else "Dosya seçerek kullan", COL_MUTED)
            return
        note = ""
        if len(self.files) > 1 and all(
                os.path.splitext(f)[1].lower() in IMG_EXTS
                for f in self.files):
            note = "  •  hedef PDF seçersen tek dosyada birleşir"
        self._log(f"{len(self.files)} dosya hazır{note}", COL_TEXT)

    def _clear(self):
        self.files.clear()
        self._refresh()

    def _log(self, msg, color=COL_MUTED):
        self.status.configure(text=msg, text_color=color)

    def _set_go(self, enabled, text="DÖNÜŞTÜR   ⚡"):
        """Dönüştür düğmesinin okunur açık/kapalı görünümü."""
        if enabled:
            self.go.configure(state="normal", text=text,
                              fg_color=COL_GO_ON, hover_color=COL_GO_ON_HOVER,
                              text_color="#ffffff")
        else:
            self.go.configure(state="disabled", text=text,
                              fg_color=COL_GO_OFF, hover_color=COL_GO_OFF,
                              text_color=COL_MUTED)

    # ------------------------------------------------------------- dönüşüm

    def _start(self):
        if self._busy or not self.files:
            return
        target = self.combo.get().strip().lower()
        if not target or target == "-":
            return
        self._busy = True
        self._set_go(False, "DÖNÜŞTÜRÜLÜYOR…")
        threading.Thread(target=self._worker, args=(target,),
                         daemon=True).start()

    def _worker(self, target):
        done = failed = 0
        last_out_dir = None
        outputs: list[str] = []

        # Tüm seçim görselse ve hedef pdf ise: tek çok sayfalı PDF birleştir
        all_images = bool(self.files) and all(
            os.path.splitext(f)[1].lower() in IMG_EXTS for f in self.files)
        if target == "pdf" and all_images and len(self.files) > 1:
            n = len(self.files)
            self.after(0, self._log,
                       f"⏳ {n} görsel tek PDF'te birleştiriliyor…", COL_TEXT)
            try:
                out = core.images_to_single_pdf(self.files)
                outputs = [out]
                done = n
                last_out_dir = os.path.dirname(out)
                self.after(0, self._log, f"✓ {n} görsel birleşti",
                           COL_SUCCESS)
            except Exception as e:
                failed = n
                self.after(0, self._log, f"✗ Birleştirme hatası: {e}",
                           COL_DANGER)
            summary = ("✓ Görseller tek PDF'te birleştirildi" if not failed
                       else "✗ Birleştirme başarısız")
            self.after(0, self._done_ui, summary, not failed, last_out_dir,
                       outputs)
            return

        for f in self.files:
            name = os.path.basename(f)
            self.after(0, self._log, f"⏳ {name}", COL_TEXT)
            ok, outs = core.convert_safe(
                f, target,
                lambda m: self.after(0, self._log, m, COL_DANGER))
            if ok:
                done += 1
                outputs.extend(outs)
                last_out_dir = os.path.dirname(outs[0])
                self.after(0, self._log, f"✓ {name}", COL_SUCCESS)
            else:
                failed += 1
        summary = f"✓ {done} dosya dönüştürüldü"
        if failed:
            summary += f", {failed} başarısız"
        self.after(0, self._done_ui, summary, failed == 0, last_out_dir,
                   outputs)

    def _done_ui(self, summary, all_ok, out_dir, outputs):
        self._busy = False
        self._set_go(True)
        self._log(summary, COL_SUCCESS if all_ok else COL_WARN)
        self.last_dir = out_dir
        if all_ok and len(outputs) == 1:
            messagebox.showinfo(APP_TITLE, f"Hazır!\n\n{outputs[0]}",
                                parent=self)
        elif out_dir:
            messagebox.showinfo(APP_TITLE,
                                f"{summary}\n\nKlasör: {out_dir}", parent=self)
        self._clear()

    def _open_folder(self):
        d = self.last_dir or os.path.expanduser("~")
        if os.path.isdir(d):
            if sys.platform == "win32":
                os.startfile(d)  # noqa: S606
            else:
                subprocess.Popen(["xdg-open", d])

    # ------------------------------------------------------------ güncelleme

    def _manual_check(self):
        if self._checking or self._downloading:
            return
        self._checking = True
        self._log("Sürüm kontrol ediliyor…", COL_MUTED)

        def work():
            try:
                result = _check_update()
            except Exception as e:
                self.after(0, self._check_done, None, e)
                return
            self.after(0, self._check_done, result, None)

        threading.Thread(target=work, daemon=True).start()

    def _check_done(self, result, err):
        self._checking = False
        if err:
            self._log(f"⚠ Sürüm kontrol edilemedi: {err}", COL_WARN)
            return
        if result:
            tag, dl, size = result
            self._log(f"🆕 Yeni sürüm v{tag} mevcut", COL_ACCENT)
            if messagebox.askyesno(
                    APP_TITLE,
                    f"Yeni sürüm var: v{tag}\n(şu anki: v{APP_VERSION})\n\n"
                    "Şimdi indirip kurmak ister misin?", parent=self):
                self._download_update(dl, size, tag)
        else:
            self._log(f"✓ Güncel sürümdesin (v{APP_VERSION})", COL_SUCCESS)

    def _download_update(self, url, expected_size, tag):
        self._downloading = True
        self.pbar.pack(fill="x", padx=20, pady=(0, 4))
        self.pbar.set(0)
        self._log(f"⬇ v{tag} indiriliyor…", COL_TEXT)

        def work():
            import urllib.request
            try:
                tmp = _exe_path() + ".yeni" if _exe_path() else \
                    os.path.join(os.environ["TEMP"], ASSET + ".yeni")
                req = urllib.request.Request(
                    url, headers={"User-Agent": "VS-Dosya-Donusturucu"})
                got = 0
                total = 0
                with _urlopen(req, timeout=30) as r, open(tmp, "wb") as f:
                    total = int(r.headers.get("Content-Length") or 0)
                    while True:
                        chunk = r.read(65536)
                        if not chunk:
                            break
                        f.write(chunk)
                        got += len(chunk)
                        if total:
                            self.after(0, lambda p=min(1.0, got / total):
                                       self.pbar.set(p))
                # Bütünlük: GitHub API / Content-Length ile karşılaştır
                if expected_size and got != int(expected_size) or \
                        total and got != total:
                    os.remove(tmp)
                    raise OSError(
                        f"indirilen dosya boyutu beklenenden farklı "
                        f"({got} != {expected_size or total})")
                self.after(0, self._install_update, tmp, tag)
            except Exception as e:
                self.after(0, self._download_fail, e)

        threading.Thread(target=work, daemon=True).start()

    def _download_fail(self, e):
        self._downloading = False
        self.pbar.pack_forget()
        self.pbar.set(0)
        self._log(f"✗ İndirme başarısız: {e}", COL_DANGER)

    def _install_update(self, tmp, tag):
        self.pbar.pack_forget()
        self.pbar.set(0)
        self._downloading = False
        exe = _exe_path()
        if not exe:
            import webbrowser
            webbrowser.open(f"https://github.com/{REPO}/releases")
            self._log("🆕 Geliştirme modundasın, sürümler sayfası açıldı",
                      COL_TEXT)
            return
        eski = exe + ".eski"
        try:
            if os.path.exists(eski):
                os.remove(eski)
        except OSError:
            pass
        try:
            # Çalışan exe yeniden adlandırılabilir (Windows izin verir)
            os.rename(exe, eski)
            os.rename(tmp, exe)
        except OSError as e:
            self._log(f"✗ Kurulum başarısız: {e}", COL_DANGER)
            return
        self._log(f"✓ v{tag} kuruldu", COL_SUCCESS)
        if messagebox.askyesno(
                APP_TITLE,
                f"v{tag} kuruldu!\n\nYeni sürümü başlatmak için "
                "uygulamayı yeniden başlatıyorum.", parent=self):
            subprocess.Popen([exe])
            self.destroy()


def main():
    # Antivirüsler self-update sonrası ilk açılışta yeni açılan geçici
    # klasördeki dosyaları bazen kilitliyor (tkdnd dll'i, tema json'u...).
    # Bu durumda uygulamayı sessizce bir kez yeniden başlatıyoruz.
    try:
        _run()
    except FileNotFoundError:
        exe = _exe_path()
        if exe and not os.environ.get("VS_RETRIED"):
            env = dict(os.environ, VS_RETRIED="1")
            subprocess.Popen([exe], env=env)
            return
        raise


def _wait_theme_ready(retries=12, delay=0.4):
    """Antivirüz ilk tarama kilidine karşı tema dosyasının açılmasını bekle.

    Self-update sonrası ilk açılışta _MEI klasöründeki dosyalar bazen
    PermissionError verir; App kurulmadan önce hazır olmasını sağlarız,
    böylece çökme-retry döngüsü ve artık dosya kulpları olmaz.
    """
    import time
    base = getattr(sys, "_MEIPASS", None)
    if not base:
        return
    theme = os.path.join(base, "customtkinter", "assets", "themes",
                         "blue.json")
    for _ in range(retries):
        try:
            with open(theme, "rb"):
                return
        except FileNotFoundError:
            return  # dosya gerçekten yok; main'deki retry mekanizması var
        except OSError:
            time.sleep(delay)


def _run():
    if sys.platform == "win32":
        # Gorev cubugunda dogru ikon ve gruplama icin acik AppUserModelID
        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
                "VolatileShop.VSDosyaDonusturucu")
        except Exception:
            pass
    _cleanup_old_update()
    _wait_theme_ready()
    # Sağ tık menüsü / kısayol ile gelen dosya yolları
    files = [p.strip('"') for p in sys.argv[1:] if os.path.isfile(p)]
    srv = _try_bind()
    if srv is None:
        # Zaten çalışıyor: dosyaları oraya ilet ve çık
        if files:
            _forward(files)
        return
    app = App(files)
    threading.Thread(target=_listen, args=(app, srv), daemon=True).start()
    if os.environ.get("VS_NO_UPDATE_CHECK") != "1":
        app.after(1500, app._manual_check)
    app.mainloop()


if __name__ == "__main__":
    main()
