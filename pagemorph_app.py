"""
PageMorph - any file to any file, plus a full set of PDF tools.

Convert   Drop files in, pick what you want them to become, press Convert. The app works out the route
          (for example Markdown -> Word -> PDF) and uses Pandoc, Microsoft Office / LibreOffice, FFmpeg,
          Calibre, Tesseract and its own PDF engine as needed. Big helper programs are downloaded only when
          first needed (Components...).
PDF tools Merge, split, rotate, delete and reorder pages, compress, remove a password, make a scan
          searchable (OCR), combine images into one PDF.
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

PDF_EXT = (".pdf",)
IMAGE_EXT = (".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".gif", ".webp")
# label shown in the menu, internal key, accepted file types, file-dialog label
TOOLS = [
    ("Merge PDFs", "merge", PDF_EXT, "PDF files"),
    ("Split PDF", "split", PDF_EXT, "PDF files"),
    ("Rotate pages", "rotate", PDF_EXT, "PDF files"),
    ("Delete pages", "delete", PDF_EXT, "PDF files"),
    ("Reorder pages", "reorder", PDF_EXT, "PDF files"),
    ("Compress PDF", "compress", PDF_EXT, "PDF files"),
    ("Remove PDF password", "unlock", PDF_EXT, "PDF files"),
    ("Make scanned PDF searchable (OCR)", "searchable", PDF_EXT, "PDF files"),
    ("Images → one PDF", "img2pdf", IMAGE_EXT, "Images"),
]
TOOL_LABELS = [t[0] for t in TOOLS]
TOOL_BY_LABEL = {t[0]: t for t in TOOLS}

MODES = ("Convert", "PDF tools")
PREFERRED_TARGETS = ["pdf", "docx", "png", "jpg", "mp4", "mp3", "epub", "zip"]   # what to pre-select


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


def natural_key(p: Path):
    parts = re.split(r"(\d+)", p.name.lower())
    return p.parent.as_posix().lower(), [int(t) if i % 2 else t for i, t in enumerate(parts)]


# ----------------------------------------------------------------------------- dialogs
class PasswordDialog(ctk.CTkToplevel):
    """Modal password prompt (the text is masked)."""

    def __init__(self, parent, name: str, attempt: int):
        super().__init__(parent)
        self.result = None
        self.title("Password required")
        self.resizable(False, False)
        self.transient(parent)
        self.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(self, text=f"“{name}” is password-protected.", wraplength=340, justify="left").grid(
            row=0, column=0, padx=20, pady=(18, 4), sticky="w")
        if attempt > 0:
            ctk.CTkLabel(self, text="That password was incorrect. Try again.", text_color=("#b42318", "#f97066")).grid(
                row=1, column=0, padx=20, sticky="w")
        self.entry = ctk.CTkEntry(self, show="•", width=340)
        self.entry.grid(row=2, column=0, padx=20, pady=10)
        row = ctk.CTkFrame(self, fg_color="transparent")
        row.grid(row=3, column=0, padx=20, pady=(0, 18), sticky="e")
        ctk.CTkButton(row, text="Skip file", width=90, fg_color="transparent", border_width=1,
                      text_color=("gray10", "gray90"), command=self._skip).pack(side="left", padx=(0, 8))
        ctk.CTkButton(row, text="OK", width=90, command=self._ok).pack(side="left")
        self.bind("<Return>", lambda _e: self._ok())
        self.bind("<Escape>", lambda _e: self._skip())
        self.protocol("WM_DELETE_WINDOW", self._skip)
        self.update_idletasks()
        x = parent.winfo_rootx() + (parent.winfo_width() - 380) // 2
        y = parent.winfo_rooty() + 120
        self.geometry(f"380x{self.winfo_reqheight()}+{max(x, 0)}+{max(y, 0)}")
        self.after(150, self._focus)

    def _focus(self):
        try:
            self.grab_set()
            self.entry.focus_set()
        except Exception:
            pass

    def _ok(self):
        self.result = self.entry.get()
        self.destroy()

    def _skip(self):
        self.result = None
        self.destroy()


class ComponentsDialog(ctk.CTkToplevel):
    """Shows which helper programs are installed and fetches the missing ones."""

    INSTALLABLE = ("pandoc", "ffmpeg", "calibre", "tesseract", "libreoffice")

    def __init__(self, parent, on_change):
        super().__init__(parent)
        self.on_change = on_change
        self.title("Components")
        self.geometry("720x580")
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
        w, h = 940, 820
        self.geometry(f"{w}x{h}+{(self.winfo_screenwidth() - w) // 2}+{max((self.winfo_screenheight() - h) // 2 - 20, 0)}")
        self.minsize(840, 700)
        ctk.set_appearance_mode("system")
        ctk.set_default_color_theme("blue")

        self.cfg = load_settings()
        self.mode = self.cfg.get("mode", "Convert") if self.cfg.get("mode") in MODES else "Convert"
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
        self.lang_boxes = []

        self._build()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(100, self._poll)
        self.after(600, self._load_ocr_languages)

    # ---- helpers
    def _cfgval(self, key, default):
        v = self.cfg.get(key, default)
        return v if isinstance(v, type(default)) else default

    def _menu(self, parent, values, var, width=130, command=None):
        return ctk.CTkOptionMenu(parent, values=values, variable=var, width=width, command=command)

    def _hint(self, parent, text):
        return ctk.CTkLabel(parent, text=text, text_color="gray50", anchor="w", justify="left")

    def _tool_key(self) -> str:
        return TOOL_BY_LABEL[self.tool_var.get()][1]

    def _accepts(self, p: Path) -> bool:
        if p.name.startswith("~$"):
            return False
        if self.mode == "Convert":
            return V.fmt_of(p) is not None
        return p.suffix.lower() in TOOL_BY_LABEL[self.tool_var.get()][2]

    # ---- UI
    def _build(self):
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=3)
        self.grid_rowconfigure(7, weight=2)
        flat = dict(fg_color="transparent", border_width=1, text_color=("gray10", "gray90"))

        top = ctk.CTkFrame(self, fg_color="transparent")
        top.grid(row=0, column=0, padx=20, pady=(16, 4), sticky="ew")
        top.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(top, text=APP_TITLE, font=ctk.CTkFont(size=22, weight="bold")).grid(row=0, column=0, sticky="w")
        self.mode_var = ctk.StringVar(value=self.mode)
        self.mode_btn = ctk.CTkSegmentedButton(top, values=list(MODES), variable=self.mode_var, command=self._on_mode)
        self.mode_btn.grid(row=0, column=1)
        ctk.CTkButton(top, text="Components…", width=120, command=self.open_components, **flat).grid(row=0, column=2, sticky="e")

        btns = ctk.CTkFrame(self, fg_color="transparent")
        btns.grid(row=1, column=0, padx=20, pady=4, sticky="ew")
        ctk.CTkButton(btns, text="Add files…", width=100, command=self.add_files).pack(side="left")
        ctk.CTkButton(btns, text="Add folder…", width=100, command=self.add_folder).pack(side="left", padx=6)
        self.recursive_var = ctk.BooleanVar(value=bool(self.cfg.get("recursive", False)))
        ctk.CTkCheckBox(btns, text="Subfolders", variable=self.recursive_var, width=90).pack(side="left", padx=(2, 8))
        ctk.CTkButton(btns, text="Sort A→Z", width=80, command=self.sort_files, **flat).pack(side="left")
        ctk.CTkButton(btns, text="▲", width=32, command=lambda: self.move_selected(-1), **flat).pack(side="left", padx=(8, 0))
        ctk.CTkButton(btns, text="▼", width=32, command=lambda: self.move_selected(1), **flat).pack(side="left", padx=4)
        ctk.CTkButton(btns, text="Remove", width=70, command=self.remove_selected, **flat).pack(side="left", padx=(4, 0))
        ctk.CTkButton(btns, text="Clear", width=60, command=self.clear_files, **flat).pack(side="left", padx=6)
        self.count_label = ctk.CTkLabel(btns, text="0 files")
        self.count_label.pack(side="right")

        self._build_list()

        # row 3: the part that changes with the mode (both frames share this cell)
        self.mode_holder = ctk.CTkFrame(self, fg_color="transparent")
        self.mode_holder.grid(row=3, column=0, padx=20, pady=4, sticky="ew")
        self.mode_holder.grid_columnconfigure(0, weight=1)
        self._build_convert_frame()
        self._build_tools_frame()

        # row 4: options both modes share
        common = ctk.CTkFrame(self, fg_color="transparent")
        common.grid(row=4, column=0, padx=20, pady=2, sticky="ew")
        self.exists_var = ctk.StringVar(value=self._cfgval("overwrite", "Auto-rename"))
        self.open_var = ctk.BooleanVar(value=bool(self.cfg.get("open_folder", True)))
        ctk.CTkLabel(common, text="If a file exists:").pack(side="left")
        self._menu(common, ["Auto-rename", "Overwrite"], self.exists_var, 120).pack(side="left", padx=6)
        ctk.CTkCheckBox(common, text="Open folder when finished", variable=self.open_var).pack(side="left", padx=18)

        out = ctk.CTkFrame(self, fg_color="transparent")
        out.grid(row=5, column=0, padx=20, pady=4, sticky="ew")
        out.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(out, text="Save to:").grid(row=0, column=0, padx=(0, 8))
        self.out_entry = ctk.CTkEntry(out, placeholder_text="Same folder as each source file")
        self.out_entry.grid(row=0, column=1, sticky="ew")
        saved = self._cfgval("out_dir", "")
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
        self._apply_mode(initial=True)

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
        for col, text, wid in (("name", "File", 300), ("type", "Type", 150), ("folder", "Folder", 350)):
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

    def _build_convert_frame(self):
        f = self.convert_frame = ctk.CTkFrame(self.mode_holder)
        f.grid(row=0, column=0, sticky="ew")
        f.grid_columnconfigure(3, weight=1)
        ctk.CTkLabel(f, text="Convert to:", font=ctk.CTkFont(weight="bold")).grid(row=0, column=0, padx=(12, 8), pady=(10, 4))
        self.cat_var = ctk.StringVar(value="")
        self.fmt_var = ctk.StringVar(value="")
        self.cat_menu = ctk.CTkOptionMenu(f, values=["—"], variable=self.cat_var, width=130, command=self._on_category)
        self.cat_menu.grid(row=0, column=1, padx=4, pady=(10, 4))
        self.fmt_menu = ctk.CTkOptionMenu(f, values=["—"], variable=self.fmt_var, width=400, command=self._on_format)
        self.fmt_menu.grid(row=0, column=2, padx=4, pady=(10, 4), sticky="w")
        self.route_lbl = ctk.CTkLabel(f, text="Add files to see what they can become.", anchor="w", justify="left",
                                      text_color="gray50", wraplength=800)
        self.route_lbl.grid(row=1, column=0, columnspan=4, padx=12, pady=(0, 6), sticky="w")

        row = ctk.CTkFrame(f, fg_color="transparent")          # settings for scanned PDFs and pictures
        row.grid(row=2, column=0, columnspan=4, padx=12, pady=(0, 10), sticky="w")
        self.ocr_var = ctk.StringVar(value=self._cfgval("ocr_mode", "Auto"))
        self.lang_var = ctk.StringVar(value=self._cfgval("lang", "eng"))
        self.threads_var = ctk.StringVar(value=self._cfgval("threads", "Auto"))
        self.keep_var = ctk.BooleanVar(value=bool(self.cfg.get("keep_breaks", False)))
        ctk.CTkLabel(row, text="Scans (OCR):").pack(side="left")
        self._menu(row, ["Auto", "Force OCR", "Off"], self.ocr_var, 110).pack(side="left", padx=(6, 14))
        ctk.CTkLabel(row, text="Language:").pack(side="left")
        self.lang_boxes.append(self._lang_box(row))
        ctk.CTkLabel(row, text="Threads:").pack(side="left", padx=(14, 0))
        self._menu(row, ["Auto", "1", "2", "3", "4", "6", "8"], self.threads_var, 75).pack(side="left", padx=6)
        ctk.CTkSwitch(row, text="Keep line breaks", variable=self.keep_var).pack(side="left", padx=14)

        self.gpu_row = ctk.CTkFrame(f, fg_color="transparent")  # video only: see _update_gpu_row
        self.gpu_row.grid(row=3, column=0, columnspan=4, padx=12, pady=(0, 10), sticky="w")
        self.gpu_var = ctk.BooleanVar(value=bool(self.cfg.get("use_gpu", False)))
        ctk.CTkSwitch(self.gpu_row, text="Use GPU when available", variable=self.gpu_var).pack(side="left")
        self._hint(self.gpu_row, "NVIDIA, Intel or AMD · MP4, MKV, MOV, M4V, FLV · falls back to the CPU").pack(side="left", padx=12)
        self.gpu_row.grid_remove()

    def _lang_box(self, parent):
        box = ctk.CTkComboBox(parent, values=["eng", "eng+hin", "eng+mal", "hin", "mal"], variable=self.lang_var, width=120)
        box.pack(side="left", padx=6)
        return box

    def _build_tools_frame(self):
        f = self.tools_frame = ctk.CTkFrame(self.mode_holder)
        f.grid(row=0, column=0, sticky="ew")
        f.grid_columnconfigure(0, weight=1)
        head = ctk.CTkFrame(f, fg_color="transparent")
        head.grid(row=0, column=0, padx=12, pady=(10, 4), sticky="ew")
        ctk.CTkLabel(head, text="Tool:", font=ctk.CTkFont(weight="bold")).pack(side="left")
        saved = self._cfgval("tool", TOOL_LABELS[0])
        self.tool_var = ctk.StringVar(value=saved if saved in TOOL_BY_LABEL else TOOL_LABELS[0])
        self.tool_menu = ctk.CTkOptionMenu(head, values=TOOL_LABELS, variable=self.tool_var, width=320, command=self._on_tool_change)
        self.tool_menu.pack(side="left", padx=8)

        holder = self.tool_holder = ctk.CTkFrame(f, fg_color="transparent")
        holder.grid(row=1, column=0, padx=12, pady=(0, 10), sticky="ew")
        holder.grid_columnconfigure(0, weight=1)
        self.groups: dict[str, ctk.CTkFrame] = {}

        def group(name):
            g = ctk.CTkFrame(holder, fg_color="transparent")
            g.grid(row=0, column=0, sticky="ew")
            self.groups[name] = g
            return g

        g = group("merge")
        ctk.CTkLabel(g, text="Merged file name:").pack(side="left")
        self.merge_entry = ctk.CTkEntry(g, width=200)
        self.merge_entry.insert(0, self._cfgval("merge_name", "merged"))
        self.merge_entry.pack(side="left", padx=6)
        self._hint(g, ".pdf  ·  files are merged in list order (select files, then ▲ ▼ to reorder)").pack(side="left", padx=6)

        g = group("split")
        self.split_mode_var = ctk.StringVar(value=self._cfgval("split_mode", "Every page"))
        ctk.CTkLabel(g, text="Split:").pack(side="left")
        self._menu(g, ["Every page", "Every N pages", "Custom ranges"], self.split_mode_var, 140,
                   command=lambda _v: self._update_split_hint()).pack(side="left", padx=6)
        self.split_entry = ctk.CTkEntry(g, width=230)
        self.split_entry.pack(side="left", padx=6)
        self._hint(g, "Each part becomes its own PDF.").pack(side="left", padx=6)

        g = group("rotate")
        self.rot_var = ctk.StringVar(value=self._cfgval("rotate_angle", "90° clockwise"))
        ctk.CTkLabel(g, text="Rotate:").pack(side="left")
        self._menu(g, ["90° clockwise", "180°", "90° counter-clockwise"], self.rot_var, 170).pack(side="left", padx=6)
        ctk.CTkLabel(g, text="Pages:").pack(side="left", padx=(12, 0))
        self.rot_entry = ctk.CTkEntry(g, width=230, placeholder_text="blank = all pages, or e.g. 1-3, 7")
        self.rot_entry.pack(side="left", padx=6)

        g = group("pages")                                      # delete and reorder
        self.pages_lbl = ctk.CTkLabel(g, text="Pages:")
        self.pages_lbl.pack(side="left")
        self.pages_entry = ctk.CTkEntry(g, width=300)
        self.pages_entry.pack(side="left", padx=6)
        self.pages_hint = self._hint(g, "")
        self.pages_hint.pack(side="left", padx=6)

        g = group("compress")
        self.comp_var = ctk.StringVar(value=self._cfgval("compress_level", "Balanced"))
        ctk.CTkLabel(g, text="Level:").pack(side="left")
        self._menu(g, ["Light (lossless)", "Balanced", "Strong"], self.comp_var, 150).pack(side="left", padx=6)
        self._hint(g, "Balanced and Strong lower the resolution and quality of images.").pack(side="left", padx=8)

        g = group("unlock")
        self._hint(g, "Asks for the password when a PDF needs one. It can't recover forgotten passwords.").pack(side="left")

        g = group("searchable")
        ctk.CTkLabel(g, text="OCR:").pack(side="left")
        self.tool_ocr_var = ctk.StringVar(value="Auto" if self._cfgval("ocr_mode", "Auto") != "Force OCR" else "Force OCR")
        self._menu(g, ["Auto", "Force OCR"], self.tool_ocr_var, 110).pack(side="left", padx=(6, 12))
        ctk.CTkLabel(g, text="Language:").pack(side="left")
        self.lang_boxes.append(self._lang_box(g))
        ctk.CTkLabel(g, text="Threads:").pack(side="left", padx=(12, 0))
        self._menu(g, ["Auto", "1", "2", "3", "4", "6", "8"], self.threads_var, 75).pack(side="left", padx=6)
        self._hint(g, "Scanned pages keep their picture; invisible text is added.").pack(side="left", padx=8)

        g = group("img2pdf")
        self.img_page_var = ctk.StringVar(value=self._cfgval("img_page", "A4 (fit)"))
        self.img_combine_var = ctk.BooleanVar(value=bool(self.cfg.get("img_combine", True)))
        self.img_search_var = ctk.BooleanVar(value=bool(self.cfg.get("img_searchable", False)))
        ctk.CTkLabel(g, text="Page size:").pack(side="left")
        self._menu(g, ["A4 (fit)", "Original size"], self.img_page_var, 120).pack(side="left", padx=6)
        ctk.CTkSwitch(g, text="Combine into one PDF", variable=self.img_combine_var).pack(side="left", padx=10)
        ctk.CTkSwitch(g, text="Make searchable (OCR)", variable=self.img_search_var).pack(side="left", padx=4)
        ctk.CTkLabel(g, text="Language:").pack(side="left", padx=(10, 0))
        self.lang_boxes.append(self._lang_box(g))

    # ---- modes and tools
    def _on_mode(self, mode):
        if self.busy:
            self.mode_var.set(self.mode)      # not while a conversion is running
            return
        self.mode = mode
        self._apply_mode()

    def _apply_mode(self, initial=False):
        if self.mode == "Convert":
            self.tools_frame.grid_remove()
            self.convert_frame.grid()
            self.convert_btn.configure(text="Convert")
        else:
            self.convert_frame.grid_remove()
            self.tools_frame.grid()
            self.convert_btn.configure(text="Run")
        if not initial:
            self._drop_unusable_files()
            self.status.clear()
            self.retry_files = []
            self.retry_btn.configure(state="disabled", text="Retry failed")
        self._on_tool_change(None, initial=True)
        self._refresh_list()
        self._refresh_targets()
        self._update_gpu_row()

    def _drop_unusable_files(self):
        keep = [f for f in self.files if self._accepts(f)]
        if len(keep) != len(self.files):
            self.log(f"Removed {len(self.files) - len(keep)} file(s) that the current mode can't use.")
        self.files = keep

    def _on_tool_change(self, _label, initial=False):
        key = self._tool_key()
        if not initial:
            self._drop_unusable_files()
            self._refresh_list()
        group_of = {"merge": "merge", "split": "split", "rotate": "rotate", "delete": "pages", "reorder": "pages",
                    "compress": "compress", "unlock": "unlock", "searchable": "searchable", "img2pdf": "img2pdf"}
        name = group_of[key]
        for gname, frame in self.groups.items():
            frame.grid() if gname == name else frame.grid_remove()
        if key == "delete":
            self.pages_lbl.configure(text="Pages to delete:")
            self.pages_entry.configure(placeholder_text="e.g. 2, 5-7, last-1, last")
            self.pages_hint.configure(text="")
        elif key == "reorder":
            self.pages_lbl.configure(text="New order:")
            self.pages_entry.configure(placeholder_text="e.g. 3, 1, 2, 5-9")
            self.pages_hint.configure(text="Pages you don't list follow at the end. 9-5 counts down; a page listed twice is copied.")
        self._update_split_hint()

    def _update_split_hint(self):
        mode = self.split_mode_var.get()
        text = {"Every page": "(not needed)", "Every N pages": "N, e.g. 10", "Custom ranges": "e.g. 1-3, 4-6, 7"}[mode]
        self.split_entry.configure(placeholder_text=text, state="disabled" if mode == "Every page" else "normal")

    # ---- files
    def add_files(self):
        if self.mode == "Convert":
            known = " ".join(f"*.{k}" for k in V.FORMATS) + " *.jpeg *.tif *.htm"
            types = [("Supported files", known), ("All files", "*.*")]
        else:
            _l, _k, ext, label = TOOL_BY_LABEL[self.tool_var.get()]
            types = [(label, " ".join(f"*{e}" for e in ext)), ("All files", "*.*")]
        paths = filedialog.askopenfilenames(title="Select files", filetypes=types)
        self._add(Path(p) for p in paths)

    def add_folder(self):
        folder = filedialog.askdirectory(title="Select a folder")
        if not folder:
            return
        found = self._walk(Path(folder))
        if not found:
            self.log("No matching files in that folder.")
        self._add(found)

    def _walk(self, folder: Path) -> list[Path]:
        found = []
        if self.recursive_var.get():
            for root, _d, names in os.walk(folder):
                found += [Path(root) / n for n in names]
        else:
            try:
                found = [p for p in folder.iterdir() if p.is_file()]
            except OSError:
                pass
        found.sort(key=natural_key)
        return found

    def _on_drop(self, event):
        if self.busy:
            return
        found = []
        for raw in self.tk.splitlist(event.data):  # handles paths with spaces
            p = Path(raw)
            found += self._walk(p) if p.is_dir() else [p]
        self._add(found)

    def _add(self, paths):
        ignored = []
        for p in paths:
            if p.name.startswith("~$"):
                continue
            if not self._accepts(p):
                ignored.append(p.name)
            elif p not in self.files:
                self.files.append(p)
        if ignored:
            shown = ", ".join(ignored[:8]) + (f" … (+{len(ignored) - 8} more)" if len(ignored) > 8 else "")
            self.log(f"Skipped (not supported here): {shown}")
        self._refresh_list()
        self._refresh_targets()

    def _selected(self) -> list[int]:
        return sorted(int(i) for i in self.tree.selection())

    def remove_selected(self):
        if self.busy:
            return
        gone = set(self._selected())
        if not gone:
            return
        for i in gone:
            self.status.pop(self.files[i], None)
        self.files = [f for i, f in enumerate(self.files) if i not in gone]
        self._refresh_list()
        self._refresh_targets()

    def move_selected(self, delta: int):
        """Move the selected files one step up (-1) or down (+1); this sets the merge order."""
        idx = self._selected()
        if self.busy or not idx:
            return
        if delta < 0:
            if idx[0] == 0:
                return
            for i in idx:
                self.files[i - 1], self.files[i] = self.files[i], self.files[i - 1]
        else:
            if idx[-1] == len(self.files) - 1:
                return
            for i in reversed(idx):
                self.files[i + 1], self.files[i] = self.files[i], self.files[i + 1]
        self._refresh_list(select=[i + delta for i in idx])

    def sort_files(self):
        if not self.busy:
            self.files.sort(key=natural_key)
            self._refresh_list()

    def clear_files(self):
        if self.busy:
            return
        self.files.clear()
        self.status.clear()
        self._refresh_list()
        self._refresh_targets()

    def _type_name(self, p: Path) -> str:
        fmt = V.fmt_of(p)
        return V.FORMATS[fmt][0] if fmt else p.suffix.upper().lstrip(".") or "file"

    def _refresh_list(self, select=None):
        self.tree.delete(*self.tree.get_children())
        marks = {"ok": "✓  ", "fail": "✗  "}
        for k, p in enumerate(self.files):
            st = self.status.get(p, "")
            self.tree.insert("", "end", iid=str(k), values=(f"{marks.get(st, '')}{p.name}", self._type_name(p), str(p.parent)),
                             tags=(st,) if st else ())
        if select:
            keep = [str(i) for i in select if 0 <= i < len(self.files)]
            if keep:
                self.tree.selection_set(keep)
                self.tree.see(keep[0])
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

    # ---- targets and routes (Convert mode)
    def _formats(self) -> set[str]:
        return {V.fmt_of(f) for f in self.files if V.fmt_of(f)}

    def _refresh_targets(self):
        if self.mode != "Convert":
            return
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
        prev_fmt = self._target()
        if not cats:
            self.cat_menu.configure(values=["—"])
            self.fmt_menu.configure(values=["—"])
            self.cat_var.set("—")
            self.fmt_var.set("—")
            self.route_lbl.configure(
                text="Add files to see what they can become." if not self.files else
                "These files have no format in common. Add one kind of file at a time (or convert them to PDF).",
                text_color="gray50")
            self._update_gpu_row()
            return
        available = set(self.label_key.values())
        if prev_fmt not in available:       # nothing sensible selected yet: start from the most common choice
            prev_fmt = next((t for t in PREFERRED_TARGETS if t in available), None)
        cat = V.FORMATS[prev_fmt][1] if prev_fmt else cats[0]
        self.cat_menu.configure(values=cats)
        self.cat_var.set(cat)
        self._fill_formats(cat, prev_fmt)

    def _fill_formats(self, cat, prefer=None):
        items = self.by_cat[cat]
        self.fmt_menu.configure(values=[l for l, _ in items])
        pick = next((l for l, t in items if t == prefer), items[0][0])
        self.fmt_var.set(pick)
        self._update_route()

    def _update_gpu_row(self):
        """The GPU switch only matters for video files that are being converted to an H.264 format."""
        show = (self.mode == "Convert" and self._target() in V.GPU_TARGETS
                and any(f in V.VIDEO for f in self._formats()))
        if show:
            self.gpu_row.grid()
        else:
            self.gpu_row.grid_remove()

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
                missing |= V.missing_for(sf, target, avail)
                full = V.route(sf, target, V.INSTALLABLE | avail)
                lines.append(V.describe(full) if full else f"{sf} → {target}: no route")
        text = "\n".join(lines[:5]) + (f"\n… and {len(lines) - 5} more" if len(lines) > 5 else "")
        if missing:
            text += "\nNeeds: " + ", ".join(C.COMPONENTS[k].title for k in sorted(missing)) + "  (click Components… to get it)"
        self.route_lbl.configure(text=text, text_color=("#b42318", "#f97066") if missing else "gray50")
        self._update_gpu_row()

    # ---- components
    def open_components(self):
        if self.comp_dialog is not None and self.comp_dialog.winfo_exists():
            self.comp_dialog.focus()
            return
        self.comp_dialog = ComponentsDialog(self, self._refresh_targets)

    def _load_ocr_languages(self):
        exe = C.path("tesseract")
        if not exe:
            return
        try:
            r = subprocess.run([exe, "--list-langs"], capture_output=True, text=True, timeout=20,
                               creationflags=C.NOWIN, encoding="utf-8", errors="replace")
            langs = sorted({l.strip() for l in (r.stdout + "\n" + r.stderr).splitlines()
                            if re.fullmatch(r"[A-Za-z0-9_]+", l.strip()) and l.strip() != "osd"})
            if langs:
                combos = [f"eng+{l}" for l in langs if l != "eng"] if "eng" in langs and len(langs) <= 12 else []
                for box in self.lang_boxes:
                    box.configure(values=langs + combos)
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
            try:
                Path(path).write_text(content + "\n", encoding="utf-8")
            except OSError as e:
                messagebox.showerror("Save log", f"Could not save the log:\n{e}")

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
        if self.cancel_event.is_set():  # cancelled/closing: don't open a dialog nobody is waiting for
            self.pw_reply.put(None)
            return
        dlg = PasswordDialog(self, name, attempt)
        self.wait_window(dlg)
        self.pw_reply.put(dlg.result)

    def _ask_password(self, name, attempt):
        """Called on the worker thread: asks the UI thread and waits for the answer."""
        self.msgs.put(("ask_password", (name, attempt)))
        while True:
            try:
                return self.pw_reply.get(timeout=0.2)
            except queue.Empty:
                if self.cancel_event.is_set():
                    return None

    # ---- running
    def _save(self):
        save_settings(dict(
            mode=self.mode, tool=self.tool_var.get(), lang=self.lang_var.get(), ocr_mode=self.ocr_var.get(),
            threads=self.threads_var.get(), keep_breaks=bool(self.keep_var.get()), overwrite=self.exists_var.get(),
            open_folder=bool(self.open_var.get()), out_dir=self.out_entry.get().strip(),
            recursive=bool(self.recursive_var.get()), merge_name=self.merge_entry.get().strip() or "merged",
            split_mode=self.split_mode_var.get(), rotate_angle=self.rot_var.get(), compress_level=self.comp_var.get(),
            img_page=self.img_page_var.get(), img_combine=bool(self.img_combine_var.get()),
            img_searchable=bool(self.img_search_var.get()), use_gpu=bool(self.gpu_var.get())))

    def _tools_settings(self, files) -> dict:
        out = self.out_entry.get().strip()
        key = self._tool_key()
        return dict(
            task=key, files=list(files), out_dir=Path(out) if out else None,
            overwrite=self.exists_var.get() == "Overwrite",
            ocr_mode=self.tool_ocr_var.get() if key == "searchable" else "Auto",
            lang=self.lang_var.get().strip() or "eng", threads=self.threads_var.get(), keep_breaks=False,
            auto_pdf="Word (.docx)", img_page=self.img_page_var.get(), img_combine=bool(self.img_combine_var.get()),
            img_searchable=bool(self.img_search_var.get()), img_format="PNG", img_dpi="200",
            split_mode=self.split_mode_var.get(), split_spec=self.split_entry.get(),
            rotate_angle=self.rot_var.get(), rotate_pages=self.rot_entry.get(), pages_spec=self.pages_entry.get(),
            compress_level=self.comp_var.get(), merge_name=self.merge_entry.get().strip() or "merged")

    @staticmethod
    def _validate_tools(s: dict):
        import pdftools as P

        task = s["task"]
        if s["out_dir"] and not s["out_dir"].is_dir():
            return "That output folder does not exist."
        if task == "merge" and len(s["files"]) < 2:
            return "Add at least two PDFs to merge."
        try:
            if task in ("delete", "reorder"):
                P.check_spec_syntax(s["pages_spec"])
            elif task == "rotate" and s["rotate_pages"].strip():
                P.check_spec_syntax(s["rotate_pages"])
            elif task == "split":
                if s["split_mode"] == "Every N pages":
                    if not s["split_spec"].strip().isdigit() or int(s["split_spec"]) < 1:
                        return "For 'Every N pages', enter a whole number such as 10."
                elif s["split_mode"] == "Custom ranges":
                    P.check_spec_syntax(s["split_spec"])
        except ValueError as e:
            return f"Page list problem: {e}"
        return None

    def start(self, files=None):
        if self.busy:
            return
        files = list(files if files is not None else self.files)
        if not files:
            messagebox.showinfo("Nothing to do", "Add at least one file first.")
            return
        out = self.out_entry.get().strip()
        if out and not Path(out).is_dir():
            messagebox.showerror("Check your settings", "That output folder does not exist.")
            return

        if self.mode == "Convert":
            target = self._target()
            if not target:
                messagebox.showinfo("Nothing to do", "Choose what to convert the files to.")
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
            job = ("convert", files, target)
        else:
            s = self._tools_settings(files)
            problem = self._validate_tools(s)
            if problem:
                messagebox.showerror("Check your settings", problem)
                return
            job = ("tools", s)

        self._save()
        self.busy = True
        self.cancel_event.clear()
        while True:  # forget any password answer left over from an earlier run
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
        if job[0] == "convert":
            opts = dict(out_dir=out or None, overwrite=self.exists_var.get() == "Overwrite",
                        lang=self.lang_var.get().strip() or "eng", ocr_mode=self.ocr_var.get(),
                        keep_breaks=bool(self.keep_var.get()), threads=self.threads_var.get(),
                        use_gpu=bool(self.gpu_var.get()))
            threading.Thread(target=self._worker_convert, args=(job[1], job[2], opts), daemon=True).start()
        else:
            threading.Thread(target=self._worker_tools, args=(job[1],), daemon=True).start()

    def _worker_convert(self, files, target, opts):
        post = self.msgs.put
        rc = V.RunCtx(lambda t: post(("log", t)), lambda f: post(("progress", f)), self.cancel_event,
                      opts["out_dir"], opts["overwrite"], opts["lang"], self._ask_password, files,
                      ocr_mode=opts["ocr_mode"], keep_breaks=opts["keep_breaks"], threads=opts["threads"],
                      use_gpu=opts["use_gpu"])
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
        post(("done", dict(ok=len(ok), failed=len(failed), ok_files=ok, failed_files=failed, remaining=remaining,
                           outputs=outs, cancelled=cancelled, missing=missing)))

    def _worker_tools(self, s):
        post = self.msgs.put
        try:
            import pdftools as P

            summary = P.run_batch(s, lambda t: post(("log", t)), lambda f: post(("progress", f)),
                                  self.cancel_event, self._ask_password)
        except Exception as e:  # something unexpected outside a single file
            post(("log", f"✗ {e}"))
            post(("log", traceback.format_exc(limit=2).strip()))
            summary = dict(ok=0, failed=len(s["files"]), ok_files=[], failed_files=list(s["files"]),
                           remaining=[], outputs=[], cancelled=False)
        summary["missing"] = set()
        post(("log", f"\nDone. {summary['ok']} succeeded, {summary['failed']} failed"
                     + (", cancelled." if summary["cancelled"] else ".")))
        post(("done", summary))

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
        self.convert_btn.configure(state="normal", text="Convert" if self.mode == "Convert" else "Run")
        self.cancel_btn.configure(state="disabled", text="Cancel")
        for f in r["ok_files"]:
            self.status[f] = "ok"
        for f in r["failed_files"]:
            self.status[f] = "fail"
        self._refresh_list()
        self.retry_files = list(r["failed_files"]) + list(r["remaining"])
        n = len(self.retry_files)
        self.retry_btn.configure(state="normal" if n else "disabled", text=f"Retry ({n})" if n else "Retry failed")
        self._save()
        if self.closing:
            self.destroy()
            return
        if self.open_var.get() and r["outputs"] and not r["cancelled"]:
            first = Path(r["outputs"][0])
            target = self.out_entry.get().strip() or (first if first.is_dir() else first.parent)
            try:
                if sys.platform == "win32":
                    os.startfile(str(target))  # noqa
            except Exception:
                pass
        ok, failed = r["ok"], r["failed"]
        if r["cancelled"]:
            messagebox.showinfo("Cancelled", f"Stopped. {ok} finished, {failed} failed, {len(r['remaining'])} not started.")
        elif r.get("missing"):
            names = ", ".join(C.COMPONENTS[k].title for k in sorted(r["missing"]))
            if messagebox.askyesno("Component needed", f"{ok} succeeded, {failed} failed. Some files need: {names}.\n\nOpen Components?"):
                self.open_components()
        elif failed:
            messagebox.showwarning("Finished with errors", f"{ok} succeeded, {failed} failed. See the log; use Retry to try the failed ones again.")
        else:
            messagebox.showinfo("Finished", f"All {ok} item(s) done.")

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
    App().mainloop()


if __name__ == "__main__":
    main()
