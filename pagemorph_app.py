"""
PageMorph - any file to any file.

Drop files in, pick what you want them to become, press Convert. The app works out the route
(for example Markdown -> Word -> PDF) and uses Pandoc, LibreOffice, FFmpeg, Calibre, Microsoft Office,
Tesseract and its own PDF tools as needed. The big helper programs are downloaded only when first needed
(Components...). The old PDF toolbox (merge, split, rotate, compress ...) is still available: "PDF tools...".
"""
import json
import os
import queue
import re
import subprocess
import sys
import threading
import time
import traceback
import webbrowser
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

# A --windowed build has no console: give libraries something harmless to print to.
for _name in ("stdout", "stderr"):
    if getattr(sys, _name) is None:
        setattr(sys, _name, open(os.devnull, "w"))

import customtkinter as ctk

import components as C
import converters as V

try:  # optional: drag and drop
    from tkinterdnd2 import DND_FILES, TkinterDnD

    HAS_DND = True
except ImportError:
    HAS_DND = False

APP_TITLE = "PageMorph"


def settings_file() -> Path:
    base = os.environ.get("APPDATA") or os.path.join(os.path.expanduser("~"), ".config")
    return Path(base) / "PageMorph" / "settings2.json"


def load_settings() -> dict:
    try:
        d = json.loads(settings_file().read_text(encoding="utf-8"))
        return d if isinstance(d, dict) else {}
    except (OSError, ValueError):
        return {}


def save_settings(d: dict):
    try:
        p = settings_file()
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(json.dumps(d, indent=2), encoding="utf-8")
    except OSError:
        pass


# ----------------------------------------------------------------------------- components window
class ComponentsDialog(ctk.CTkToplevel):
    """Shows which helper programs are installed and fetches the missing ones."""

    INSTALLABLE = ("pandoc", "ffmpeg", "libreoffice", "calibre", "tesseract")

    def __init__(self, parent, on_change):
        super().__init__(parent)
        self.on_change = on_change
        self.title("Components")
        self.geometry("720x560")
        self.transient(parent)
        self.q: queue.Queue = queue.Queue()
        self.cancel = threading.Event()
        self.busy = None
        self.rows = {}
        self.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(self, text="Helper programs", font=ctk.CTkFont(size=18, weight="bold")).grid(
            row=0, column=0, padx=20, pady=(16, 2), sticky="w")
        ctk.CTkLabel(self, text="Each one is only needed for the kinds of file it handles. "
                                "Install just what you use.", text_color="gray50", anchor="w",
                     wraplength=660, justify="left").grid(row=1, column=0, padx=20, pady=(0, 8), sticky="w")
        body = ctk.CTkScrollableFrame(self)
        body.grid(row=2, column=0, padx=14, pady=4, sticky="nsew")
        body.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        for i, key in enumerate(self.INSTALLABLE):
            comp = C.COMPONENTS[key]
            f = ctk.CTkFrame(body)
            f.grid(row=i, column=0, padx=4, pady=5, sticky="ew")
            f.grid_columnconfigure(0, weight=1)
            ctk.CTkLabel(f, text=comp.title, font=ctk.CTkFont(size=14, weight="bold"), anchor="w").grid(
                row=0, column=0, padx=12, pady=(8, 0), sticky="w")
            ctk.CTkLabel(f, text=comp.what, text_color="gray50", anchor="w", wraplength=470, justify="left").grid(
                row=1, column=0, padx=12, sticky="w")
            status = ctk.CTkLabel(f, text="", anchor="w", wraplength=470, justify="left")
            status.grid(row=2, column=0, padx=12, pady=(0, 8), sticky="w")
            btn = ctk.CTkButton(f, text="", width=170, command=lambda k=key: self._act(k))
            btn.grid(row=0, column=1, rowspan=3, padx=12, pady=8)
            self.rows[key] = (status, btn)

        office = ", ".join(C.COMPONENTS[k].title for k in ("msword", "msexcel", "mspowerpoint") if C.available(k))
        ctk.CTkLabel(self, text="Microsoft Office found: " + (office or "none (LibreOffice can be used instead)"),
                     text_color="gray50", anchor="w", wraplength=660, justify="left").grid(
            row=3, column=0, padx=20, pady=(6, 2), sticky="w")
        self.msg = ctk.CTkLabel(self, text="", anchor="w", wraplength=660, justify="left")
        self.msg.grid(row=4, column=0, padx=20, pady=(2, 2), sticky="w")
        self.bar = ctk.CTkProgressBar(self)
        self.bar.set(0)
        self.bar.grid(row=5, column=0, padx=20, pady=(0, 6), sticky="ew")
        ctk.CTkButton(self, text="Close", width=90, command=self.destroy).grid(row=6, column=0, padx=20, pady=(0, 14), sticky="e")

        self._refresh()
        self.after(100, self._poll)
        self.after(200, lambda: self.focus())

    def _refresh(self):
        C.refresh()
        for key, (status, btn) in self.rows.items():
            comp = C.COMPONENTS[key]
            p = C.path(key)
            if p:
                status.configure(text=f"✓ Installed  ({p})", text_color=("#1a7f37", "#3fb950"))
                btn.configure(text="Installed", state="disabled")
            else:
                status.configure(text="✗ Not installed" + (f"  ·  {comp.size}" if comp.size else ""),
                                 text_color=("#b42318", "#f97066"))
                text = {"download": "Download", "winget": "Install (winget)"}.get(comp.how, "Open download page")
                btn.configure(text=text, state="disabled" if self.busy else "normal")
        self.on_change()

    def _act(self, key):
        comp = C.COMPONENTS[key]
        if comp.how not in ("download", "winget"):
            webbrowser.open(comp.page)
            return
        if self.busy:
            return
        self.busy = key
        for _s, b in self.rows.values():
            b.configure(state="disabled")
        self.msg.configure(text=f"Getting {comp.title}…" + (" (a winget window will open)" if comp.how == "winget" else ""))
        self.bar.set(0)
        self.cancel.clear()

        def work():
            try:
                def prog(done, total):
                    if total:
                        self.q.put(("p", done / total, f"Downloading {comp.title}: {done / 1048576:.0f} of {total / 1048576:.0f} MB"))
                C.install(key, prog, self.cancel)
                self.q.put(("done", None, f"{comp.title} is ready."))
            except BaseException as e:  # noqa: BLE001
                self.q.put(("err", None, f"Could not get {comp.title}: {e}"))
        threading.Thread(target=work, daemon=True).start()

    def _poll(self):
        try:
            while True:
                kind, val, text = self.q.get_nowait()
                self.msg.configure(text=text)
                if kind == "p":
                    self.bar.set(val)
                else:
                    self.busy = None
                    self.bar.set(1 if kind == "done" else 0)
                    self._refresh()
        except queue.Empty:
            pass
        try:
            self.after(100, self._poll)
        except Exception:
            pass


# ----------------------------------------------------------------------------- main window
_BASES = (ctk.CTk, TkinterDnD.DnDWrapper) if HAS_DND else (ctk.CTk,)


class App(*_BASES):
    def __init__(self):
        super().__init__()
        if HAS_DND:
            self.TkdndVersion = TkinterDnD._require(self)
        self.title(APP_TITLE)
        w, h = 920, 780
        self.geometry(f"{w}x{h}+{(self.winfo_screenwidth() - w) // 2}+{max((self.winfo_screenheight() - h) // 2 - 20, 0)}")
        self.minsize(820, 660)
        ctk.set_appearance_mode("system")
        ctk.set_default_color_theme("blue")

        self.cfg = load_settings()
        self.files: list[Path] = []
        self.status: dict[Path, str] = {}
        self.retry_files: list[Path] = []
        self.by_cat: dict[str, list[tuple[str, str]]] = {}
        self.label_key: dict[str, str] = {}
        self.msgs: queue.Queue = queue.Queue()
        self.pw_reply: queue.Queue = queue.Queue()
        self.cancel_event = threading.Event()
        self.busy = False
        self.closing = False
        self.comp_dialog = None

        self._build()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(100, self._poll)
        self.after(600, self._load_ocr_languages)

    # ---- UI
    def _build(self):
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=3)
        self.grid_rowconfigure(7, weight=2)
        flat = dict(fg_color="transparent", border_width=1, text_color=("gray10", "gray90"))

        top = ctk.CTkFrame(self, fg_color="transparent")
        top.grid(row=0, column=0, padx=20, pady=(16, 4), sticky="ew")
        top.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(top, text=APP_TITLE, font=ctk.CTkFont(size=22, weight="bold")).grid(row=0, column=0, sticky="w")
        ctk.CTkButton(top, text="Components…", width=120, command=self.open_components, **flat).grid(row=0, column=1, padx=(0, 8))
        ctk.CTkButton(top, text="PDF tools…", width=110, command=self.open_pdf_tools, **flat).grid(row=0, column=2)

        btns = ctk.CTkFrame(self, fg_color="transparent")
        btns.grid(row=1, column=0, padx=20, pady=4, sticky="ew")
        ctk.CTkButton(btns, text="Add files…", width=100, command=self.add_files).pack(side="left")
        ctk.CTkButton(btns, text="Add folder…", width=100, command=self.add_folder).pack(side="left", padx=6)
        self.recursive_var = ctk.BooleanVar(value=bool(self.cfg.get("recursive", False)))
        ctk.CTkCheckBox(btns, text="Subfolders", variable=self.recursive_var, width=90).pack(side="left", padx=(2, 8))
        ctk.CTkButton(btns, text="Remove", width=70, command=self.remove_selected, **flat).pack(side="left")
        ctk.CTkButton(btns, text="Clear", width=60, command=self.clear_files, **flat).pack(side="left", padx=6)
        self.count_label = ctk.CTkLabel(btns, text="0 files")
        self.count_label.pack(side="right")

        self._build_list()

        # what to convert to
        conv = ctk.CTkFrame(self)
        conv.grid(row=3, column=0, padx=20, pady=6, sticky="ew")
        conv.grid_columnconfigure(3, weight=1)
        ctk.CTkLabel(conv, text="Convert to:", font=ctk.CTkFont(weight="bold")).grid(row=0, column=0, padx=(12, 8), pady=(10, 4))
        self.cat_var = ctk.StringVar(value="")
        self.fmt_var = ctk.StringVar(value="")
        self.cat_menu = ctk.CTkOptionMenu(conv, values=["—"], variable=self.cat_var, width=130, command=self._on_category)
        self.cat_menu.grid(row=0, column=1, padx=4, pady=(10, 4))
        self.fmt_menu = ctk.CTkOptionMenu(conv, values=["—"], variable=self.fmt_var, width=400, command=self._on_format)
        self.fmt_menu.grid(row=0, column=2, padx=4, pady=(10, 4), sticky="w")
        self.route_lbl = ctk.CTkLabel(conv, text="Add files to see what they can become.", anchor="w", justify="left",
                                      text_color="gray50", wraplength=780)
        self.route_lbl.grid(row=1, column=0, columnspan=4, padx=12, pady=(0, 10), sticky="w")

        # options
        opts = ctk.CTkFrame(self, fg_color="transparent")
        opts.grid(row=4, column=0, padx=20, pady=2, sticky="ew")
        self.lang_var = ctk.StringVar(value=self.cfg.get("lang", "eng"))
        self.exists_var = ctk.StringVar(value=self.cfg.get("overwrite", "Auto-rename"))
        self.open_var = ctk.BooleanVar(value=bool(self.cfg.get("open_folder", True)))
        ctk.CTkLabel(opts, text="OCR language:").pack(side="left")
        self.lang_box = ctk.CTkComboBox(opts, values=["eng", "eng+hin", "eng+mal", "hin", "mal"], variable=self.lang_var, width=120)
        self.lang_box.pack(side="left", padx=(6, 18))
        ctk.CTkLabel(opts, text="If a file exists:").pack(side="left")
        ctk.CTkOptionMenu(opts, values=["Auto-rename", "Overwrite"], variable=self.exists_var, width=120).pack(side="left", padx=6)
        ctk.CTkCheckBox(opts, text="Open folder when finished", variable=self.open_var).pack(side="left", padx=18)

        out = ctk.CTkFrame(self, fg_color="transparent")
        out.grid(row=5, column=0, padx=20, pady=4, sticky="ew")
        out.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(out, text="Save to:").grid(row=0, column=0, padx=(0, 8))
        self.out_entry = ctk.CTkEntry(out, placeholder_text="Same folder as each source file")
        self.out_entry.grid(row=0, column=1, sticky="ew")
        saved = self.cfg.get("out_dir", "")
        if saved and Path(saved).is_dir():
            self.out_entry.insert(0, saved)
        ctk.CTkButton(out, text="Browse…", width=90, command=self.choose_output).grid(row=0, column=2, padx=(8, 0))

        self.log_box = ctk.CTkTextbox(self, height=90, state="disabled")
        self.log_box.grid(row=7, column=0, padx=20, pady=6, sticky="nsew")

        bottom = ctk.CTkFrame(self, fg_color="transparent")
        bottom.grid(row=8, column=0, padx=20, pady=(2, 16), sticky="ew")
        bottom.grid_columnconfigure(4, weight=1)
        self.convert_btn = ctk.CTkButton(bottom, text="Convert", width=120, height=36,
                                         font=ctk.CTkFont(size=15, weight="bold"), command=self.start)
        self.convert_btn.grid(row=0, column=0)
        self.cancel_btn = ctk.CTkButton(bottom, text="Cancel", width=80, height=36, state="disabled",
                                        fg_color=("#b42318", "#912018"), hover_color=("#912018", "#7a1b13"),
                                        command=self.cancel)
        self.cancel_btn.grid(row=0, column=1, padx=(8, 0))
        self.retry_btn = ctk.CTkButton(bottom, text="Retry failed", width=100, height=36, state="disabled",
                                       command=self.retry, **flat)
        self.retry_btn.grid(row=0, column=2, padx=8)
        ctk.CTkButton(bottom, text="Save log…", width=90, height=36, command=self.save_log, **flat).grid(row=0, column=3)
        self.progress = ctk.CTkProgressBar(bottom)
        self.progress.set(0)
        self.progress.grid(row=0, column=4, padx=(16, 0), sticky="ew")

        if HAS_DND:
            self.drop_target_register(DND_FILES)
            self.dnd_bind("<<Drop>>", self._on_drop)
        self._refresh_list()
        self._refresh_targets()

    def _build_list(self):
        box = ctk.CTkFrame(self)
        box.grid(row=2, column=0, padx=20, pady=4, sticky="nsew")
        box.grid_columnconfigure(0, weight=1)
        box.grid_rowconfigure(0, weight=1)
        dark = ctk.get_appearance_mode() == "Dark"
        bg, fg, sel, head = (("#2b2b2b", "#dce4ee", "#1f538d", "#383838") if dark
                             else ("#ffffff", "#1a1a1a", "#3b8ed0", "#e8e8e8"))
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("Files.Treeview", background=bg, fieldbackground=bg, foreground=fg, borderwidth=0, rowheight=24)
        style.configure("Files.Treeview.Heading", background=head, foreground=fg, relief="flat")
        style.map("Files.Treeview", background=[("selected", sel)], foreground=[("selected", "#ffffff")])
        self.tree = ttk.Treeview(box, style="Files.Treeview", columns=("name", "type", "folder"), show="headings",
                                 selectmode="extended")
        for col, text, wid in (("name", "File", 300), ("type", "Type", 150), ("folder", "Folder", 330)):
            self.tree.heading(col, text=text, anchor="w")
            self.tree.column(col, width=wid, anchor="w")
        self.tree.tag_configure("ok", foreground="#3fb950" if dark else "#1a7f37")
        self.tree.tag_configure("fail", foreground="#f97066" if dark else "#b42318")
        sb = ctk.CTkScrollbar(box, command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.grid(row=0, column=0, sticky="nsew", padx=(6, 0), pady=6)
        sb.grid(row=0, column=1, sticky="ns", padx=(0, 4), pady=6)
        self.tree.bind("<Delete>", lambda _e: self.remove_selected())
        hint = ("Drag & drop files or folders here, or use the buttons above" if HAS_DND
                else "Use the buttons above to add files\n(optional: pip install tkinterdnd2 for drag & drop)")
        self.empty_lbl = ctk.CTkLabel(box, text=hint, text_color="gray50")

    # ---- files
    def add_files(self):
        known = " ".join(f"*.{k}" for k in V.FORMATS) + " *.jpeg *.tif *.htm"
        paths = filedialog.askopenfilenames(title="Select files", filetypes=[("Supported files", known), ("All files", "*.*")])
        self._add(Path(p) for p in paths)

    def add_folder(self):
        folder = filedialog.askdirectory(title="Select a folder")
        if not folder:
            return
        found = []
        if self.recursive_var.get():
            for root, _d, names in os.walk(folder):
                found += [Path(root) / n for n in names]
        else:
            found = [p for p in Path(folder).iterdir() if p.is_file()]
        found.sort(key=lambda p: [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", p.name.lower())])
        if not found:
            self.log("That folder is empty.")
        self._add(found)

    def _on_drop(self, event):
        if self.busy:
            return
        found = []
        for raw in self.tk.splitlist(event.data):
            p = Path(raw)
            if p.is_dir():
                if self.recursive_var.get():
                    for root, _d, names in os.walk(p):
                        found += [Path(root) / n for n in sorted(names)]
                else:
                    found += sorted(x for x in p.iterdir() if x.is_file())
            else:
                found.append(p)
        self._add(found)

    def _add(self, paths):
        ignored = []
        for p in paths:
            if p.name.startswith("~$"):
                continue
            if V.fmt_of(p) is None:
                ignored.append(p.name)
            elif p not in self.files:
                self.files.append(p)
        if ignored:
            shown = ", ".join(ignored[:8]) + (f" … (+{len(ignored) - 8} more)" if len(ignored) > 8 else "")
            self.log(f"Skipped (unknown file type): {shown}")
        self._refresh_list()
        self._refresh_targets()

    def remove_selected(self):
        if self.busy:
            return
        gone = {int(i) for i in self.tree.selection()}
        self.files = [f for i, f in enumerate(self.files) if i not in gone]
        self._refresh_list()
        self._refresh_targets()

    def clear_files(self):
        if self.busy:
            return
        self.files.clear()
        self.status.clear()
        self._refresh_list()
        self._refresh_targets()

    def _refresh_list(self):
        self.tree.delete(*self.tree.get_children())
        marks = {"ok": "✓  ", "fail": "✗  "}
        for k, p in enumerate(self.files):
            st = self.status.get(p, "")
            fmt = V.fmt_of(p)
            self.tree.insert("", "end", iid=str(k), values=(f"{marks.get(st, '')}{p.name}", V.FORMATS[fmt][0], str(p.parent)),
                             tags=(st,) if st else ())
        if self.files:
            self.empty_lbl.place_forget()
        else:
            self.empty_lbl.place(relx=0.5, rely=0.5, anchor="center")
        n = len(self.files)
        self.count_label.configure(text=f"{n} file{'s' if n != 1 else ''}")

    def choose_output(self):
        folder = filedialog.askdirectory(title="Choose output folder")
        if folder:
            self.out_entry.delete(0, "end")
            self.out_entry.insert(0, folder)

    # ---- targets and routes
    def _formats(self) -> set[str]:
        return {V.fmt_of(f) for f in self.files}

    def _refresh_targets(self):
        fmts = self._formats()
        avail = C.available_set()
        self.by_cat, self.label_key = {}, {}
        for t in V.targets_for(fmts):
            miss = set()
            for sf in fmts:
                if sf != t:
                    miss |= V.missing_for(sf, t, avail)
            label = f"{t}  —  {V.FORMATS[t][0]}"
            if miss:
                label += "   (needs " + ", ".join(C.COMPONENTS[k].title for k in sorted(miss)) + ")"
            self.by_cat.setdefault(V.FORMATS[t][1], []).append((label, t))
            self.label_key[label] = t
        cats = [c for c in V.CATEGORY_ORDER if c in self.by_cat]
        prev_cat, prev_fmt = self.cat_var.get(), self._target()
        if not cats:
            self.cat_menu.configure(values=["—"])
            self.fmt_menu.configure(values=["—"])
            self.cat_var.set("—")
            self.fmt_var.set("—")
            self.route_lbl.configure(
                text="Add files to see what they can become." if not self.files else
                "These files have no format in common. Add one kind of file at a time (or convert them to PDF).")
            return
        self.cat_menu.configure(values=cats)
        cat = prev_cat if prev_cat in cats else ("Documents" if "Documents" in cats else cats[0])
        self.cat_var.set(cat)
        self._fill_formats(cat, prev_fmt)

    def _fill_formats(self, cat, prefer=None):
        items = self.by_cat[cat]
        self.fmt_menu.configure(values=[l for l, _ in items])
        pick = next((l for l, t in items if t == prefer), items[0][0])
        self.fmt_var.set(pick)
        self._update_route()

    def _on_category(self, cat):
        self._fill_formats(cat)

    def _on_format(self, _label):
        self._update_route()

    def _target(self):
        return self.label_key.get(self.fmt_var.get())

    def _update_route(self):
        target = self._target()
        if not target:
            return
        avail = C.available_set()
        lines, missing = [], set()
        for sf in sorted(self._formats()):
            if sf == target:
                lines.append(f"{sf}: already in this format (skipped)")
                continue
            path = V.route(sf, target, avail)
            if path is not None:
                lines.append(V.describe(path))
            else:
                miss = V.missing_for(sf, target, avail)
                missing |= miss
                full = V.route(sf, target, V.INSTALLABLE | avail)
                lines.append(V.describe(full) if full else f"{sf} → {target}: no route")
        text = "\n".join(lines[:5]) + (f"\n… and {len(lines) - 5} more" if len(lines) > 5 else "")
        if missing:
            text += "\nNeeds: " + ", ".join(C.COMPONENTS[k].title for k in sorted(missing)) + "  (click Components… to get it)"
        self.route_lbl.configure(text=text, text_color=("#b42318", "#f97066") if missing else "gray50")

    # ---- components / pdf tools
    def open_components(self):
        if self.comp_dialog is not None and self.comp_dialog.winfo_exists():
            self.comp_dialog.focus()
            return
        self.comp_dialog = ComponentsDialog(self, self._components_changed)

    def _components_changed(self):
        self._refresh_targets()

    def open_pdf_tools(self):
        cmd = [sys.executable, "--pdf-tools"] if getattr(sys, "frozen", False) else \
              [sys.executable, os.path.abspath(sys.argv[0]), "--pdf-tools"]
        try:
            subprocess.Popen(cmd)
        except OSError as e:
            messagebox.showerror("PDF tools", f"Could not open the PDF tools:\n{e}")

    def _load_ocr_languages(self):
        exe = C.path("tesseract")
        if not exe:
            return
        try:
            r = subprocess.run([exe, "--list-langs"], capture_output=True, text=True, timeout=20,
                               creationflags=C.NOWIN, encoding="utf-8", errors="replace")
            langs = sorted({l.strip() for l in (r.stdout + "\n" + r.stderr).splitlines()
                            if l.strip().isidentifier() and l.strip() != "osd"})
            if langs:
                combos = [f"eng+{l}" for l in langs if l != "eng"] if "eng" in langs and len(langs) <= 12 else []
                self.lang_box.configure(values=langs + combos)
        except Exception:
            pass

    # ---- log / queue
    def log(self, text):
        self.log_box.configure(state="normal")
        self.log_box.insert("end", text + "\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def save_log(self):
        content = self.log_box.get("1.0", "end").strip()
        if not content:
            messagebox.showinfo("Save log", "The log is empty.")
            return
        path = filedialog.asksaveasfilename(title="Save log", defaultextension=".txt", filetypes=[("Text file", "*.txt")],
                                            initialfile=f"pagemorph-log-{time.strftime('%Y%m%d-%H%M%S')}.txt")
        if path:
            Path(path).write_text(content + "\n", encoding="utf-8")

    def _poll(self):
        try:
            while True:
                kind, value = self.msgs.get_nowait()
                if kind == "log":
                    self.log(value)
                elif kind == "progress":
                    self.progress.set(value)
                elif kind == "ask_password":
                    self._password_dialog(*value)
                elif kind == "done":
                    self._finish(value)
        except queue.Empty:
            pass
        self.after(100, self._poll)

    def _password_dialog(self, name, attempt):
        if self.cancel_event.is_set():
            self.pw_reply.put(None)
            return
        import doc_pdf_converter as legacy

        dlg = legacy.PasswordDialog(self, name, attempt)
        self.wait_window(dlg)
        self.pw_reply.put(dlg.result)

    def _ask_password(self, name, attempt):
        self.msgs.put(("ask_password", (name, attempt)))
        while True:
            try:
                return self.pw_reply.get(timeout=0.2)
            except queue.Empty:
                if self.cancel_event.is_set():
                    return None

    # ---- running
    def _save(self):
        save_settings(dict(lang=self.lang_var.get(), overwrite=self.exists_var.get(), open_folder=bool(self.open_var.get()),
                           out_dir=self.out_entry.get().strip(), recursive=bool(self.recursive_var.get())))

    def start(self, files=None):
        if self.busy:
            return
        files = list(files if files is not None else self.files)
        if not files:
            messagebox.showinfo("Nothing to do", "Add at least one file first.")
            return
        target = self._target()
        if not target:
            messagebox.showinfo("Nothing to do", "Choose what to convert the files to.")
            return
        out = self.out_entry.get().strip()
        if out and not Path(out).is_dir():
            messagebox.showerror("Check your settings", "That output folder does not exist.")
            return
        avail = C.available_set()
        missing = set()
        for f in files:
            sf = V.fmt_of(f)
            if sf != target:
                missing |= V.missing_for(sf, target, avail)
        if missing:
            names = ", ".join(C.COMPONENTS[k].title for k in sorted(missing))
            if messagebox.askyesno("Component needed", f"Converting these files needs: {names}.\n\nOpen the Components window to get it?"):
                self.open_components()
            return

        self._save()
        self.busy = True
        self.cancel_event.clear()
        while True:
            try:
                self.pw_reply.get_nowait()
            except queue.Empty:
                break
        self.status = {k: v for k, v in self.status.items() if k not in files}
        self._refresh_list()
        self.convert_btn.configure(state="disabled", text="Working…")
        self.cancel_btn.configure(state="normal", text="Cancel")
        self.retry_btn.configure(state="disabled")
        self.progress.set(0)
        opts = dict(out_dir=out or None, overwrite=self.exists_var.get() == "Overwrite", lang=self.lang_var.get().strip() or "eng")
        threading.Thread(target=self._worker, args=(files, target, opts), daemon=True).start()

    def _worker(self, files, target, opts):
        post = self.msgs.put
        rc = V.RunCtx(lambda t: post(("log", t)), lambda f: post(("progress", f)), self.cancel_event,
                      opts["out_dir"], opts["overwrite"], opts["lang"], self._ask_password, files)
        rc.f_total = len(files)
        ok, failed, outs, missing, cancelled = [], [], [], set(), False
        try:
            for i, f in enumerate(files):
                if self.cancel_event.is_set():
                    cancelled = True
                    break
                rc.f_idx, rc.span = i, (0.0, 1.0)
                post(("log", f"[{i + 1}/{len(files)}] {f.name}"))
                if V.fmt_of(f) == target:
                    post(("log", "  already in this format; skipped"))
                    ok.append(f)
                    continue
                try:
                    out = V.convert_file(rc, f, target)
                    post(("log", f"  ✓ saved: {out}"))
                    ok.append(f)
                    outs.append(out)
                except V.MissingComponents as e:
                    missing |= set(e.keys)
                    failed.append(f)
                    post(("log", f"  ✗ {e}"))
                except BaseException as e:  # noqa: BLE001 (library "Cancelled" classes are BaseExceptions)
                    if isinstance(e, (KeyboardInterrupt, SystemExit)):
                        raise
                    if self.cancel_event.is_set():
                        post(("log", "  cancelled"))
                        cancelled = True
                        break
                    failed.append(f)
                    post(("log", f"  ✗ failed: {e}"))
                    post(("log", traceback.format_exc(limit=1).strip()))
                post(("progress", (i + 1) / len(files)))
        finally:
            rc.close()
        done = set(ok) | set(failed)
        remaining = [f for f in files if f not in done] if cancelled else []
        post(("log", f"\nDone. {len(ok)} succeeded, {len(failed)} failed" + (", cancelled." if cancelled else ".")))
        post(("done", dict(ok=ok, failed=failed, remaining=remaining, outputs=outs, cancelled=cancelled, missing=missing)))

    def cancel(self):
        if self.busy:
            self.cancel_event.set()
            self.cancel_btn.configure(state="disabled", text="Cancelling…")
            self.log("Cancelling after the current step…")

    def retry(self):
        if self.retry_files and not self.busy:
            self.start(files=list(self.retry_files))

    def _finish(self, r):
        self.busy = False
        self.convert_btn.configure(state="normal", text="Convert")
        self.cancel_btn.configure(state="disabled", text="Cancel")
        for f in r["ok"]:
            self.status[f] = "ok"
        for f in r["failed"]:
            self.status[f] = "fail"
        self._refresh_list()
        self.retry_files = list(r["failed"]) + list(r["remaining"])
        n = len(self.retry_files)
        self.retry_btn.configure(state="normal" if n else "disabled", text=f"Retry ({n})" if n else "Retry failed")
        self._save()
        if self.closing:
            self.destroy()
            return
        if self.open_var.get() and r["outputs"] and not r["cancelled"]:
            first = r["outputs"][0]
            target = self.out_entry.get().strip() or (first if first.is_dir() else first.parent)
            try:
                os.startfile(str(target))  # noqa
            except Exception:
                pass
        ok, failed = len(r["ok"]), len(r["failed"])
        if r["cancelled"]:
            messagebox.showinfo("Cancelled", f"Stopped. {ok} finished, {failed} failed, {len(r['remaining'])} not started.")
        elif r["missing"]:
            names = ", ".join(C.COMPONENTS[k].title for k in sorted(r["missing"]))
            if messagebox.askyesno("Component needed", f"{ok} succeeded, {failed} failed. Some files need: {names}.\n\nOpen Components?"):
                self.open_components()
        elif failed:
            messagebox.showwarning("Finished with errors", f"{ok} succeeded, {failed} failed. See the log; use Retry to try the failed ones again.")
        else:
            messagebox.showinfo("Finished", f"All {ok} file(s) done.")

    def _on_close(self):
        if self.busy:
            if messagebox.askyesno("Quit", "A conversion is running. Cancel it and quit?"):
                self.closing = True
                self.cancel_event.set()
                self.cancel_btn.configure(state="disabled", text="Cancelling…")
            return
        self._save()
        self.destroy()


def main():
    if "--pdf-tools" in sys.argv:          # the old PDF toolbox, in its own window
        import doc_pdf_converter as legacy

        legacy.App().mainloop()
        return
    App().mainloop()


if __name__ == "__main__":
    main()
