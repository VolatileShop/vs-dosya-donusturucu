# -*- coding: utf-8 -*-
"""VS Dosya Dönüştürücü - küçük masaüstü arayüzü."""
from __future__ import annotations

import os
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import core

# Sürükle-bırak varsa kullan, yoksa normal tkinter ile devam et
try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    RootBase = TkinterDnD.Tk
    DND_OK = True
except Exception:
    RootBase = tk.Tk
    DND_OK = False

BG = "#1e1f24"
CARD = "#26272e"
FG = "#e8e8ea"
MUTED = "#8b8d95"
ACCENT = "#7c5cff"
GREEN = "#3fb96f"

APP_NAME = "VS Dosya Dönüştürücü"
APP_VERSION = "1.4"

# Tek-örnek: bu port üzerinden ikinci başlatmalar dosyaları aktarır
INSTANCE_PORT = 47631

REPO = "VolatileShop/vs-dosya-donusturucu"
ASSET = "VS.Dosya.Donusturucu.exe"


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


def _check_update():
    """Yeni sürüm varsa (sürüm, indirme url) döner, yoksa None."""
    import json
    import urllib.request
    url = f"https://api.github.com/repos/{REPO}/releases/latest"
    req = urllib.request.Request(
        url, headers={"User-Agent": "VS-Dosya-Donusturucu"})
    with urllib.request.urlopen(req, timeout=10) as r:
        data = json.loads(r.read().decode("utf-8"))
    tag = data.get("tag_name", "").lstrip("v")
    if tag and _newer(tag, APP_VERSION):
        dl = f"https://github.com/{REPO}/releases/latest/download/{ASSET}"
        return tag, dl
    return None


def _try_bind():
    """İlk örnek dinleme soketini açar, açamazsa None döner."""
    import socket
    srv = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    if sys.platform == "win32":
        # Windows'ta SO_REUSEADDR ikinci bir bind'e izin verir; exclusive kullan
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
    import json
    import socket
    try:
        with socket.create_connection(("127.0.0.1", INSTANCE_PORT),
                                      timeout=2) as s:
            s.sendall(json.dumps(paths).encode("utf-8"))
        return True
    except OSError:
        return False


def _listen(app, srv):
    """Gelen dosya aktarımlarını dinler (arka plan thread'i)."""
    import json
    while True:
        try:
            conn, _ = srv.accept()
            data = b""
            while True:
                chunk = conn.recv(65536)
                if not chunk:
                    break
                data += chunk
            conn.close()
            paths = json.loads(data.decode("utf-8"))

            def _add():
                app._add_files(paths)
                app.deiconify()
                app.lift()
                app.focus_force()

            app.after(0, _add)
        except Exception:
            continue


class App(RootBase):
    def __init__(self, files=None):
        try:
            super().__init__()
        except Exception:
            # tkdnd bu oturumda yüklenemedi (genelde antivirüs ilk tarama
            # kilidi) -> sürükle-bıraksız devam et, çökme
            global DND_OK
            DND_OK = False
        self.title(f"{APP_NAME} v{APP_VERSION}")
        self.configure(bg=BG)
        self.resizable(False, False)
        self.files: list[str] = []
        self._busy = False
        self._checking = False
        self._downloading = False
        self._build_ui()
        if files:
            self._add_files(files)
        self._center()

    # ---------------------------------------------------------------- UI

    def _build_ui(self):
        pad = {"padx": 14, "pady": (14, 4)}

        header = tk.Label(self, text=f"⚡ {APP_NAME} v{APP_VERSION}", bg=BG,
                          fg=FG, font=("Segoe UI", 13, "bold"))
        header.pack(anchor="w", **pad)
        tk.Label(self, text="Dosyaları buraya sürükle-bırak ya da seç",
                 bg=BG, fg=MUTED, font=("Segoe UI", 9)).pack(anchor="w",
                 padx=14)

        self.listbox = tk.Listbox(self, bg=CARD, fg=FG, selectmode=tk.EXTENDED,
                                  height=6, relief="flat", highlightthickness=1,
                                  highlightbackground="#3a3b44",
                                  activestyle="none",
                                  font=("Segoe UI", 9))
        self.listbox.pack(fill="x", padx=14, pady=(8, 2), ipady=4)
        if DND_OK:
            self.listbox.drop_target_register(DND_FILES)
            self.listbox.dnd_bind("<<Drop>>", self._on_drop)

        btnrow = tk.Frame(self, bg=BG)
        btnrow.pack(fill="x", padx=14, pady=(2, 0))
        self._btn(btnrow, "＋ Dosya Seç", self._pick_files).pack(side="left")
        self._btn(btnrow, "Temizle", self._clear).pack(side="left", padx=6)
        self._btn(btnrow, "Klasörü Aç", self._open_folder).pack(side="left")
        self._btn(btnrow, "⟳ Güncelleme Kontrol", self._manual_check) \
            .pack(side="right")

        row2 = tk.Frame(self, bg=BG)
        row2.pack(fill="x", padx=14, pady=(8, 0))
        tk.Label(row2, text="Hedef:", bg=BG, fg=MUTED,
                 font=("Segoe UI", 9)).pack(side="left")
        self.combo = ttk.Combobox(row2, state="disabled", width=18,
                                  values=[], font=("Segoe UI", 9))
        self.combo.pack(side="left", padx=8)
        self.combo.bind("<<ComboboxSelected>>", lambda e: None)

        self.go = tk.Button(self, text="DÖNÜŞTÜR", command=self._start,
                            bg=ACCENT, fg="white", activebackground="#6a4de6",
                            activeforeground="white", relief="flat",
                            font=("Segoe UI", 10, "bold"), cursor="hand2",
                            state="disabled", disabledforeground="#cfcfd6")
        self.go.pack(fill="x", padx=14, pady=(10, 4), ipady=5)

        self.status = tk.Label(self, text=("Sürükle-bırak aktif ✔" if DND_OK
                                           else "Sürükle-bırak yok, dosya seç kullan"),
                               bg=BG, fg=MUTED, anchor="w",
                               font=("Segoe UI", 9))
        self.status.pack(fill="x", padx=14, pady=(2, 10))

        self.pbar = ttk.Progressbar(self, mode="determinate")

    def _btn(self, parent, text, cmd):
        return tk.Button(parent, text=text, command=cmd, bg=CARD, fg=FG,
                         activebackground="#33343d", activeforeground=FG,
                         relief="flat", font=("Segoe UI", 9), cursor="hand2",
                         padx=8, pady=3)

    def _center(self):
        self.update_idletasks()
        w, h = self.winfo_width(), self.winfo_height()
        x = (self.winfo_screenwidth() - w) // 2
        y = (self.winfo_screenheight() - h) // 3
        self.geometry(f"+{x}+{y}")

    # ------------------------------------------------------------- dosyalar

    def _on_drop(self, event):
        # Tcl listesi biçimini ({boşluklu yol}) ayrıştır
        paths = self.tk.splitlist(event.data)
        self._add_files(paths)

    def _pick_files(self):
        paths = filedialog.askopenfilenames(title="Dönüştürülecek dosyalar")
        self._add_files(paths)

    def _add_files(self, paths):
        for p in paths:
            p = p.strip("{}")
            ext = os.path.splitext(p)[1].lower()
            allowed = (core.OFFICE_EXTS | core.IMAGE_EXTS | core.TEXT_EXTS
                       | {".pdf"})
            if os.path.isfile(p) and p not in self.files:
                if ext in allowed:
                    self.files.append(p)
                else:
                    self._log(f"✗ desteklenmeyen: {os.path.basename(p)}")
        self._refresh()

    def _refresh(self):
        self.listbox.delete(0, tk.END)
        for f in self.files:
            self.listbox.insert(tk.END, "  " + os.path.basename(f))
        if self.files:
            # Birleşik hedef listesi
            all_targets = set()
            ok = True
            for f in self.files:
                t = core.targets_for(os.path.splitext(f)[1])
                if not t:
                    ok = False
                all_targets.update(t)
            targets = sorted(all_targets, key=lambda t: (t != "pdf", t))
            self.combo.config(values=targets, state="readonly")
            if targets:
                self.combo.set(targets[0])
            self.go.config(state="normal" if ok and targets else "disabled")
            note = ""
            img_exts = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif",
                        ".tiff", ".gif"}
            if (len(self.files) > 1 and all(
                    os.path.splitext(f)[1].lower() in img_exts
                    for f in self.files)):
                note = " • hedef PDF seçersen tek dosyada birleşir"
            self.status.config(text=f"{len(self.files)} dosya hazır{note}",
                               fg=FG)
        else:
            self.combo.config(state="disabled", values=[])
            self.combo.set("")
            self.go.config(state="disabled")
            self.status.config(text=("Sürükle-bırak aktif ✔" if DND_OK
                                     else "Dosya seç kullan"), fg=MUTED)

    def _clear(self):
        self.files.clear()
        self._refresh()

    def _log(self, msg, color=MUTED):
        self.status.config(text=msg, fg=color)

    # ------------------------------------------------------------- dönüşüm

    def _start(self):
        if self._busy or not self.files:
            return
        target = self.combo.get().strip().lower()
        if not target:
            return
        self._busy = True
        self.go.config(state="disabled", text="DÖNÜŞTÜRÜLÜYOR…")
        threading.Thread(target=self._worker, args=(target,),
                         daemon=True).start()

    def _worker(self, target):
        done = failed = 0
        last_out_dir = None
        outputs: list[str] = []

        # Tüm seçim görselse ve hedef pdf ise: tek çok sayfalı PDF birleştir
        img_exts = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif",
                    ".tiff", ".gif"}
        all_images = bool(self.files) and all(
            os.path.splitext(f)[1].lower() in img_exts for f in self.files)
        if target == "pdf" and all_images and len(self.files) > 1:
            n = len(self.files)
            self.after(0, self._log,
                       f"⏳ {n} görsel tek PDF'te birleştiriliyor…", FG)
            try:
                out = core.images_to_single_pdf(self.files)
                outputs = [out]
                done = n
                last_out_dir = os.path.dirname(out)
                self.after(0, self._log, f"✓ {n} görsel birleşti", GREEN)
            except Exception as e:
                failed = n
                self.after(0, self._log, f"✗ Birleştirme hatası: {e}",
                           "#e5484d")
            summary = (f"✓ {n} görsel tek PDF'te birleştirildi" if not failed
                       else f"✗ Birleştirme başarısız")
            self.after(0, self._done_ui, summary, not failed, last_out_dir,
                       outputs)
            return

        for f in self.files:
            name = os.path.basename(f)
            self.after(0, self._log, f"⏳ {name}", FG)
            ok, outs = core.convert_safe(f, target, lambda m: self.after(
                0, self._log, m, "#e5484d"))
            if ok:
                done += 1
                outputs.extend(outs)
                last_out_dir = os.path.dirname(outs[0])
                self.after(0, self._log, f"✓ {name}", GREEN)
            else:
                failed += 1
        summary = f"✓ {done} dosya dönüştürüldü"
        if failed:
            summary += f", {failed} başarısız"
        self.after(0, self._done_ui, summary, failed == 0, last_out_dir, outputs)

    def _done_ui(self, summary, all_ok, out_dir, outputs):
        self._busy = False
        self.go.config(state="normal", text="DÖNÜŞTÜR")
        self._log(summary, GREEN if all_ok else "#e0a13d")
        self.last_dir = out_dir
        if all_ok and len(outputs) == 1:
            messagebox.showinfo(APP_NAME,
                                f"Hazır!\n\n{outputs[0]}", parent=self)
        elif out_dir:
            messagebox.showinfo(APP_NAME,
                                f"{summary}\n\nKlasör: {out_dir}", parent=self)
        self._clear()

    def _open_folder(self):
        d = getattr(self, "last_dir", None) or os.path.expanduser("~")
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
        self._log("Sürüm kontrol ediliyor…", MUTED)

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
            self._log(f"⚠ Sürüm kontrol edilemedi: {err}", "#e0a13d")
            return
        if result:
            tag, dl = result
            self._log(f"🆕 Yeni sürüm v{tag} mevcut", ACCENT)
            if messagebox.askyesno(
                    APP_NAME,
                    f"Yeni sürüm var: v{tag}\n(şu anki: v{APP_VERSION})\n\n"
                    "Şimdi indirip kurmak ister misin?", parent=self):
                self._download_update(dl, tag)
        else:
            self._log(f"✓ Güncel sürümdesin (v{APP_VERSION})", GREEN)

    def _download_update(self, url, tag):
        self._downloading = True
        self.pbar["value"] = 0
        self.pbar.pack(fill="x", padx=14, pady=(0, 2), before=self.status)
        self._log(f"⬇ v{tag} indiriliyor…", FG)

        def hook(count, bs, total):
            if total > 0:
                pct = min(100.0, count * bs * 100.0 / total)
                self.after(0, lambda p=pct: self._set_progress(p))

        def work():
            import urllib.request
            try:
                tmp = _exe_path() + ".yeni" if _exe_path() else \
                    os.path.join(os.environ["TEMP"], f"{ASSET}.yeni")
                urllib.request.urlretrieve(url, tmp, reporthook=hook)
                self.after(0, self._install_update, tmp, tag)
            except Exception as e:
                self.after(0, self._download_fail, e)

        threading.Thread(target=work, daemon=True).start()

    def _set_progress(self, pct):
        self.pbar["value"] = pct

    def _download_fail(self, e):
        self._downloading = False
        self.pbar.pack_forget()
        self._log(f"✗ İndirme başarısız: {e}", "#e5484d")

    def _install_update(self, tmp, tag):
        self.pbar.pack_forget()
        self._downloading = False
        exe = _exe_path()
        if not exe:
            # Derlenmemiş geliştirme modu: tarayıcıda sayfayı aç
            import webbrowser
            webbrowser.open(f"https://github.com/{REPO}/releases")
            self._log("🆕 Geliştirme modundasın, sürümler sayfası açıldı", FG)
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
            self._log(f"✗ Kurulum başarısız: {e}", "#e5484d")
            return
        self._log(f"✓ v{tag} kuruldu", GREEN)
        if messagebox.askyesno(
                APP_NAME,
                f"v{tag} kuruldu!\n\nYeni sürümü başlatmak için "
                "uygulamayı yeniden başlatıyorum.", parent=self):
            subprocess.Popen([exe])
            self.destroy()


def main():
    _cleanup_old_update()
    # Sağ tık menüsü / "Gönder" ile gelen dosya yolları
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
