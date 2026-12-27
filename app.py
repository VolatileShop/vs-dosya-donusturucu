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
APP_VERSION = "1.1"

# Tek-örnek: bu port üzerinden ikinci başlatmalar dosyaları aktarır
INSTANCE_PORT = 47631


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
        super().__init__()
        self.title(f"{APP_NAME} v{APP_VERSION}")
        self.configure(bg=BG)
        self.resizable(False, False)
        self.files: list[str] = []
        self._busy = False
        self._build_ui()
        if files:
            self._add_files(files)
        self._center()

    # ---------------------------------------------------------------- UI

    def _build_ui(self):
        pad = {"padx": 14, "pady": (14, 4)}

        header = tk.Label(self, text="⚡ " + APP_NAME, bg=BG, fg=FG,
                          font=("Segoe UI", 13, "bold"))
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
            self.status.config(text=f"{len(self.files)} dosya hazır", fg=FG)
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


def main():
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
    app.mainloop()


if __name__ == "__main__":
    main()
