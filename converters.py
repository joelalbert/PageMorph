"""
converters.py - the any-to-any conversion graph.

Every converter is an "edge": it turns format A into format B using one engine. To go from A to Z the
app finds the cheapest chain of edges (e.g. Markdown -> Word -> PDF). Engines that are not installed are
simply left out of the search; the app can tell the user which ones would unlock more routes.
"""
from __future__ import annotations

import heapq
import importlib.util
import shutil
import tarfile
import tempfile
import threading
import zipfile
from dataclasses import dataclass, replace
from pathlib import Path
from typing import Callable

import components as C

# ----------------------------------------------------------------------------- formats
# key -> (description, category)
FORMATS: dict[str, tuple[str, str]] = {
    # documents
    "pdf": ("PDF document", "Documents"), "docx": ("Word document", "Documents"),
    "doc": ("Word 97-2003 document", "Documents"), "odt": ("OpenDocument text", "Documents"),
    "rtf": ("Rich Text Format", "Documents"), "txt": ("Plain text", "Documents"),
    "html": ("Web page", "Documents"), "md": ("Markdown", "Documents"), "tex": ("LaTeX", "Documents"),
    "rst": ("reStructuredText", "Documents"),
    # presentations and spreadsheets (as documents)
    "pptx": ("PowerPoint presentation", "Office"), "ppt": ("PowerPoint 97-2003", "Office"),
    "odp": ("OpenDocument presentation", "Office"), "xlsx": ("Excel workbook", "Office"),
    "xls": ("Excel 97-2003", "Office"), "ods": ("OpenDocument spreadsheet", "Office"),
    # e-books
    "epub": ("EPUB e-book", "E-books"), "mobi": ("Kindle MOBI", "E-books"), "azw3": ("Kindle AZW3", "E-books"),
    "fb2": ("FictionBook", "E-books"),
    # images
    "png": ("PNG image", "Images"), "jpg": ("JPEG image", "Images"), "webp": ("WebP image", "Images"),
    "bmp": ("Bitmap image", "Images"), "gif": ("GIF image", "Images"), "tiff": ("TIFF image", "Images"),
    "ico": ("Windows icon", "Images"), "heic": ("HEIC photo", "Images"),
    # video
    "mp4": ("MP4 video", "Video"), "mkv": ("MKV video", "Video"), "avi": ("AVI video", "Video"),
    "mov": ("QuickTime video", "Video"), "webm": ("WebM video", "Video"), "wmv": ("Windows Media video", "Video"),
    "flv": ("Flash video", "Video"), "m4v": ("M4V video", "Video"),
    # audio
    "mp3": ("MP3 audio", "Audio"), "wav": ("WAV audio", "Audio"), "flac": ("FLAC audio", "Audio"),
    "ogg": ("Ogg Vorbis audio", "Audio"), "m4a": ("M4A audio", "Audio"), "aac": ("AAC audio", "Audio"),
    "opus": ("Opus audio", "Audio"), "wma": ("Windows Media audio", "Audio"),
    # archives
    "zip": ("ZIP archive", "Archives"), "7z": ("7-Zip archive", "Archives"), "tar": ("TAR archive", "Archives"),
    "tar.gz": ("TAR.GZ archive", "Archives"), "tar.xz": ("TAR.XZ archive", "Archives"),
    "tar.bz2": ("TAR.BZ2 archive", "Archives"),
}
CATEGORY_ORDER = ["Documents", "Office", "E-books", "Images", "Video", "Audio", "Archives"]
ALIASES = {"jpeg": "jpg", "jpe": "jpg", "tif": "tiff", "htm": "html", "markdown": "md", "text": "txt",
           "latex": "tex", "tgz": "tar.gz", "txz": "tar.xz", "tbz2": "tar.bz2", "heif": "heic"}


def fmt_of(path) -> str | None:
    name = Path(path).name.lower()
    for suffix in (".tar.gz", ".tar.xz", ".tar.bz2"):
        if name.endswith(suffix):
            return suffix[1:]
    ext = Path(name).suffix[1:]
    ext = ALIASES.get(ext, ext)
    return ext if ext in FORMATS else None


def ext_of(fmt: str) -> str:
    return "." + fmt


def has_module(name: str) -> bool:
    return importlib.util.find_spec(name) is not None


# ----------------------------------------------------------------------------- run context
_engine_mod = None


def engine():
    """The PDF / Office / OCR engine (pdftools.py). Imported on first use so the window opens quickly."""
    global _engine_mod
    if _engine_mod is None:
        import pdftools as m  # noqa: PLC0415 (a plain import, so PyInstaller bundles it)

        _engine_mod = m
    return _engine_mod


class MissingComponents(Exception):
    def __init__(self, keys):
        self.keys = sorted(keys)
        super().__init__("needs " + ", ".join(C.COMPONENTS[k].title for k in self.keys))


class RunCtx:
    """Settings and helpers shared by every converter during one batch."""

    def __init__(self, log, progress, cancel: threading.Event, out_dir, overwrite, lang, ask_password, files,
                 ocr_mode="Auto", keep_breaks=False, threads="Auto", use_gpu=False):
        self.log, self._progress, self.cancel = log, progress, cancel
        self.out_dir = Path(out_dir) if out_dir else None
        self.overwrite, self.lang, self.ask_password = overwrite, lang or "eng", ask_password
        self.ocr_mode, self.keep_breaks, self.threads = ocr_mode, keep_breaks, threads
        self.use_gpu, self._gpu_noted = use_gpu, False
        self.inputs = {str(Path(f).resolve()).lower() for f in files}
        self.claimed: set[str] = set()
        self.f_idx, self.f_total, self.span = 0, 1, (0.0, 1.0)
        self.out_path = Path(".")
        self._lctx = None
        self._avail = None
        self.register_heif()

    # --- misc
    @staticmethod
    def register_heif():
        try:
            import pillow_heif

            pillow_heif.register_heif_opener()
        except Exception:
            pass

    def avail(self) -> set[str]:
        if self._avail is None:
            self._avail = C.available_set()
        return self._avail

    def reset_avail(self):
        self._avail = None
        C.refresh()

    def progress(self, f: float):
        lo, hi = self.span
        self._progress((self.f_idx + lo + (hi - lo) * max(0.0, min(1.0, f))) / self.f_total)

    def run(self, cmd, timeout=3600, on_line=None):
        code, out = C.run(cmd, self.cancel, timeout, on_line)
        if code != 0:
            tail = out.strip()[-600:] or f"exit code {code}"
            raise RuntimeError(f"{Path(str(cmd[0])).stem} failed: {tail}")
        return out

    # --- output names
    def claim(self, src: Path, fmt: str, folder_suffix: str = "") -> Path:
        base = (self.out_dir or src.parent)
        stem = src.name
        for suf in (".tar.gz", ".tar.xz", ".tar.bz2"):
            if stem.lower().endswith(suf):
                stem = stem[: -len(suf)]
                break
        else:
            stem = src.stem
        name = stem + folder_suffix + ("" if folder_suffix else ext_of(fmt))
        p, i = base / name, 1
        while str(p.resolve()).lower() in self.claimed or str(p.resolve()).lower() in self.inputs or \
                (p.exists() and not self.overwrite):
            p = base / (f"{stem}{folder_suffix} ({i})" + ("" if folder_suffix else ext_of(fmt)))
            i += 1
        self.claimed.add(str(p.resolve()).lower())
        return p

    # --- the PDF engine (Word COM, pdf2docx, Tesseract OCR, PDF rendering)
    def lctx(self):
        if self._lctx is None:
            L = engine()
            settings = dict(files=[], out_dir=None, overwrite=True, threads=self.threads, ocr_mode=self.ocr_mode,
                            lang=self.lang, keep_breaks=self.keep_breaks, img_page="A4 (fit)", img_combine=False, img_searchable=False,
                            img_format="PNG", img_dpi="200", task="auto", auto_pdf="Word (.docx)")
            self._lctx = L.Ctx(settings, self.log, lambda f: self.progress(f), self.cancel, self.ask_password)
        return self._lctx

    def engine_run(self, func_name: str, src: Path, dst: Path, **overrides):
        """Run one of the old converter functions into a temp folder and move its result to dst."""
        ctx = self.lctx()
        L = engine()
        tmp = Path(tempfile.mkdtemp(prefix="pm_"))
        old = dict(ctx.s)
        try:
            ctx.out_dir = tmp
            ctx.s.update(overrides)
            outs = getattr(L, func_name)(ctx, [src] if func_name == "images_to_pdf" else src)
            if not outs:
                raise RuntimeError("nothing was produced")
            shutil.move(str(outs[0]), str(dst))
        finally:
            ctx.s.clear()
            ctx.s.update(old)
            shutil.rmtree(tmp, ignore_errors=True)

    def close(self):
        if self._lctx is not None:
            try:
                self._lctx.close()
            except Exception:
                pass


# ----------------------------------------------------------------------------- edges
@dataclass(frozen=True)
class Edge:
    src: str
    dst: str
    engine: str                 # shown to the user
    fn: Callable                # fn(rc, src_path, dst_path, final)
    needs: tuple = ()           # component keys that must be installed
    cost: float = 1.0
    lossy: bool = False
    terminal: bool = False      # produces a folder of files; nothing can follow it
    folder_suffix: str = ""
    final_only: bool = False    # a single file, but a route may not continue from it (keeps routes sensible)


EDGES: list[Edge] = []
LOSSY_PENALTY = 0.7
OFFICE_COST = 1.5      # Microsoft Office: the preferred engine for everything Office


def add(*args, **kw):
    e = Edge(*args, **kw)
    if e.dst == "txt" and not e.final_only:      # plain text throws formatting away, so it is only ever an end point
        e = replace(e, final_only=True)
    EDGES.append(e)


# --- Pandoc --------------------------------------------------------------------------------------
PANDOC_IN = {"md": "markdown", "html": "html", "docx": "docx", "odt": "odt", "rtf": "rtf", "epub": "epub",
             "tex": "latex", "rst": "rst", "txt": "markdown"}
PANDOC_OUT = {"md": "gfm", "html": "html5", "docx": "docx", "odt": "odt", "rtf": "rtf", "epub": "epub3",
              "tex": "latex", "rst": "rst", "txt": "plain"}


def _pandoc(frm, to, a, b):
    def fn(rc, src, dst, final):
        args = [C.path("pandoc"), "-f", frm, "-t", to, f"--resource-path={src.parent}", "-o", str(dst), str(src)]
        if to == "html5":
            args[1:1] = ["--standalone", "--embed-resources"]
        if final and a in ("docx", "odt", "epub", "html") and b in ("md", "rst", "tex"):
            args.insert(1, f"--extract-media={rc.out_path.parent / (rc.out_path.stem + '_media')}")
        rc.run(args)
    return fn


for _a, _frm in PANDOC_IN.items():
    for _b, _to in PANDOC_OUT.items():
        if _a != _b:
            add(_a, _b, "Pandoc", _pandoc(_frm, _to, _a, _b), ("pandoc",), 2.5,
                lossy=_b in ("txt", "md", "rst", "tex") or _a == "txt")


# --- LibreOffice (only the fallback: Microsoft Office is used whenever it is installed) --------------
LO_COST = 3.2          # dearer than Pandoc (2.5) and far dearer than Microsoft Office (1.5)


def _soffice(to_ext):
    def fn(rc, src, dst, final):
        profile = (C.components_dir() / "lo_profile").as_uri()
        with tempfile.TemporaryDirectory() as td:
            rc.run([C.path("libreoffice"), "--headless", "--norestore", "--nolockcheck",
                    f"-env:UserInstallation={profile}", "--convert-to", to_ext, "--outdir", td, str(src)], timeout=900)
            made = Path(td) / (src.stem + "." + to_ext)
            if not made.exists():
                found = [p for p in Path(td).iterdir() if p.is_file()]
                if not found:
                    raise RuntimeError("LibreOffice did not produce a file")
                made = found[0]
            shutil.move(str(made), str(dst))
    return fn


_LO_FAMILIES = [
    (["doc", "docx", "odt", "rtf", "txt", "html"], ["doc", "docx", "odt", "rtf", "txt"]),
    (["xls", "xlsx", "ods"], ["xls", "xlsx", "ods"]),
    (["ppt", "pptx", "odp"], ["ppt", "pptx", "odp"]),
]
for _ins, _outs in _LO_FAMILIES:
    for _a in _ins:
        add(_a, "pdf", "LibreOffice", _soffice("pdf"), ("libreoffice",), LO_COST)
        for _b in _outs:
            if _a != _b:
                add(_a, _b, "LibreOffice", _soffice(_b), ("libreoffice",), LO_COST, lossy=_b == "txt")


# --- Microsoft Office (the default for everything Office) ---------------------------------------------
def _office_com(rc, src, dst, final):
    rc.engine_run("office_to_pdf", src, dst)


for _a, _need in [("doc", "msword"), ("docx", "msword"), ("rtf", "msword"), ("odt", "msword"),
                  ("xls", "msexcel"), ("xlsx", "msexcel"), ("ppt", "mspowerpoint"), ("pptx", "mspowerpoint")]:
    add(_a, "pdf", "Microsoft Office", _office_com, (_need,), OFFICE_COST)

# Word, Excel and PowerPoint "Save As" codes
_WORD_CODE = {"docx": 12, "doc": 0, "odt": 23, "rtf": 6, "txt": 2}
_EXCEL_CODE = {"xlsx": 51, "xls": 56, "ods": 60}
_PPT_CODE = {"pptx": 24, "ppt": 1, "odp": 35}


def _com_save(kind, to, code):
    """Open the file in Word / Excel / PowerPoint (hidden) and save it in another format (or as PDF)."""
    def fn(rc, src, dst, final):
        L = engine()
        app = rc.lctx().office._app(kind)          # one hidden instance, reused for the whole batch
        path, out = str(src.resolve()), str(dst.resolve())
        no_pw = L.OfficeApps._NO_PASSWORD
        try:
            if kind == "word":
                doc = app.Documents.Open(path, ConfirmConversions=False, ReadOnly=True, AddToRecentFiles=False,
                                         PasswordDocument=no_pw, NoEncodingDialog=True)
                try:
                    if to == "pdf":
                        doc.ExportAsFixedFormat(OutputFileName=out, ExportFormat=17)
                    else:
                        doc.SaveAs2(out, FileFormat=code)
                finally:
                    doc.Close(False)
            elif kind == "excel":
                wb = app.Workbooks.Open(path, UpdateLinks=0, ReadOnly=True, Password=no_pw)
                try:
                    if to == "pdf":
                        wb.ExportAsFixedFormat(0, out)
                    else:
                        wb.SaveAs(out, FileFormat=code)
                finally:
                    wb.Close(False)
            else:
                pres = app.Presentations.Open(path, ReadOnly=True, Untitled=False, WithWindow=False)
                try:
                    pres.SaveAs(out, 32 if to == "pdf" else code)
                finally:
                    pres.Close()
        except Exception as e:  # noqa: BLE001
            if "password" in str(e).lower():
                raise RuntimeError("this Office file is password-protected; remove the password first") from e
            raise
    return fn


# formats the old PDF code could not tell apart, and all conversions between Office formats
for _kind, _need, _ins, _codes in [
    ("word", "msword", ["doc", "docx", "odt", "rtf", "txt", "html"], _WORD_CODE),
    ("excel", "msexcel", ["xls", "xlsx", "ods"], _EXCEL_CODE),
    ("powerpoint", "mspowerpoint", ["ppt", "pptx", "odp"], _PPT_CODE),
]:
    for _a in _ins:
        if _a in ("txt", "html", "ods", "odp"):
            add(_a, "pdf", "Microsoft Office", _com_save(_kind, "pdf", None), (_need,), OFFICE_COST)
        for _b, _code in _codes.items():
            if _a != _b:
                add(_a, _b, "Microsoft Office", _com_save(_kind, _b, _code), (_need,), OFFICE_COST, lossy=_b == "txt")


# --- PDF (your existing converters: pdf2docx, OCR, page rendering) ----------------------------------
def _pdf_to_docx(rc, src, dst, final):
    rc.engine_run("pdf_to_word", src, dst)


add("pdf", "docx", "pdf2docx / OCR", _pdf_to_docx, (), 3.0, lossy=True)


def _pdf_images(fmt):
    def fn(rc, src, dst, final):
        rc.engine_run("pdf_to_images", src, dst, img_format=fmt.upper() if fmt == "png" else "JPG", img_dpi="200")
    return fn


add("pdf", "png", "PDF renderer", _pdf_images("png"), (), 2.0, terminal=True, folder_suffix="_images")
add("pdf", "jpg", "PDF renderer", _pdf_images("jpg"), (), 2.0, terminal=True, folder_suffix="_images")


def _pdf_to_txt(rc, src, dst, final):
    L = engine()
    ctx = rc.lctx()
    doc = L.open_pdf(ctx, src)
    try:
        text = "\n\n".join(page.get_text() for page in doc)
    finally:
        doc.close()
    if len(text.strip()) < 20:  # no text layer: it is a scan, so read it with OCR through the Word converter
        rc.log("  no text layer: using OCR")
        tmp = Path(tempfile.mkdtemp(prefix="pm_")) / "scan.docx"
        try:
            rc.engine_run("pdf_to_word", src, tmp, ocr_mode="Force OCR")
            from docx import Document

            text = "\n".join(p.text for p in Document(str(tmp)).paragraphs)
        finally:
            shutil.rmtree(tmp.parent, ignore_errors=True)
    dst.write_text(text, encoding="utf-8")


add("pdf", "txt", "PDF text", _pdf_to_txt, (), 1.5, lossy=True)

# --- Images ----------------------------------------------------------------------------------------
IMG = ["png", "jpg", "webp", "bmp", "gif", "tiff", "ico"] + (["heic"] if has_module("pillow_heif") else [])
_PIL_NAME = {"png": "PNG", "jpg": "JPEG", "webp": "WEBP", "bmp": "BMP", "gif": "GIF", "tiff": "TIFF",
             "ico": "ICO", "heic": "HEIF"}


def _image(to):
    def fn(rc, src, dst, final):
        from PIL import Image, ImageOps

        with Image.open(src) as im:
            animated = getattr(im, "is_animated", False) and to in ("gif", "webp")
            if animated:
                im.save(dst, _PIL_NAME[to], save_all=True, loop=0)
                return
            im = ImageOps.exif_transpose(im)
            has_alpha = im.mode in ("RGBA", "LA", "PA") or "transparency" in im.info
            if to in ("jpg", "bmp") and (has_alpha or im.mode not in ("RGB", "L")):
                im = im.convert("RGBA")
                bg = Image.new("RGB", im.size, "white")
                bg.paste(im, mask=im.split()[-1])
                im = bg
            opts = {}
            if to == "jpg":
                opts = dict(quality=92, optimize=True)
            elif to == "webp":
                opts = dict(quality=90)
            elif to == "png":
                opts = dict(optimize=True)
            elif to == "tiff":
                opts = dict(compression="tiff_lzw")
            elif to == "heic":
                opts = dict(quality=90)
            elif to == "ico":
                im = im.convert("RGBA")
                im.thumbnail((256, 256))
            elif to == "gif":
                im = im.convert("RGBA") if has_alpha else im.convert("RGB")
            im.save(dst, _PIL_NAME[to], **opts)
    return fn


for _a in IMG:
    for _b in IMG:
        if _a != _b:
            add(_a, _b, "Pillow", _image(_b), (), 1.0, lossy=_b in ("jpg", "gif", "ico", "webp", "heic"))


def _img_to_pdf(rc, src, dst, final):
    rc.engine_run("images_to_pdf", src, dst)


for _a in IMG:
    if _a != "ico":
        add(_a, "pdf", "Image to PDF", _img_to_pdf, (), 2.0)


def _ocr_txt(rc, src, dst, final):
    base = dst.with_suffix("")
    rc.run([C.path("tesseract"), str(src), str(base), "-l", rc.lang])
    if not dst.exists():
        raise RuntimeError("Tesseract did not produce a text file")


for _a in ("png", "jpg", "tiff", "bmp"):
    add(_a, "txt", "Tesseract OCR", _ocr_txt, ("tesseract",), 2.0, lossy=True)

# --- Audio and video (FFmpeg) ------------------------------------------------------------------------
VIDEO = ["mp4", "mkv", "avi", "mov", "webm", "wmv", "flv", "m4v"]
AUDIO = ["mp3", "wav", "flac", "ogg", "m4a", "aac", "opus", "wma"]
_H264 = ["-c:v", "libx264", "-preset", "medium", "-crf", "23", "-pix_fmt", "yuv420p",
         "-vf", "scale=trunc(iw/2)*2:trunc(ih/2)*2", "-c:a", "aac", "-b:a", "192k"]
V_ARGS = {
    "mp4": _H264 + ["-movflags", "+faststart"], "m4v": _H264 + ["-movflags", "+faststart"],
    "mov": _H264, "mkv": _H264, "flv": _H264,
    "webm": ["-c:v", "libvpx-vp9", "-crf", "32", "-b:v", "0", "-c:a", "libopus", "-b:a", "128k"],
    "avi": ["-c:v", "mpeg4", "-q:v", "4", "-c:a", "libmp3lame", "-q:a", "3"],
    "wmv": ["-c:v", "wmv2", "-q:v", "4", "-c:a", "wmav2", "-b:a", "192k"],
}
A_ARGS = {
    "mp3": ["-c:a", "libmp3lame", "-q:a", "2"], "wav": ["-c:a", "pcm_s16le"], "flac": ["-c:a", "flac"],
    "ogg": ["-c:a", "libvorbis", "-q:a", "5"], "m4a": ["-c:a", "aac", "-b:a", "192k"],
    "aac": ["-c:a", "aac", "-b:a", "192k"], "opus": ["-c:a", "libopus", "-b:a", "128k"],
    "wma": ["-c:a", "wmav2", "-b:a", "192k"],
}
GIF_ARGS = ["-vf", "fps=12,scale='min(480,iw)':-2:flags=lanczos,split[s0][s1];[s0]palettegen[p];[s1][p]paletteuse",
            "-loop", "0"]


def _duration(rc, src):
    probe = C.find_ffprobe()
    if not probe:
        return None
    try:
        code, out = C.run([probe, "-v", "error", "-show_entries", "format=duration", "-of",
                           "default=nw=1:nk=1", str(src)], rc.cancel, 60)
        return float(out.strip().splitlines()[-1]) if code == 0 else None
    except (ValueError, IndexError):
        return None


# --- GPU video encoding (optional: "Use GPU when available") -------------------------------------------
GPU_TARGETS = {"mp4", "m4v", "mov", "mkv", "flv"}          # the H.264 targets; WebM, AVI and WMV stay on the CPU
_GPU_ENCODERS = [("NVIDIA", "h264_nvenc"), ("Intel", "h264_qsv"), ("AMD", "h264_amf")]
_GPU_VIDEO = {
    "h264_nvenc": ["-c:v", "h264_nvenc", "-preset", "p5", "-rc", "vbr", "-cq", "23", "-b:v", "0"],
    "h264_qsv": ["-c:v", "h264_qsv", "-preset", "medium", "-global_quality", "23"],
    "h264_amf": ["-c:v", "h264_amf", "-quality", "balanced", "-rc", "cqp", "-qp_i", "23", "-qp_p", "23"],
}
_gpu_cache: dict = {}


def detect_gpu(cancel: threading.Event | None = None):
    """
    The first hardware H.264 encoder that really works on this PC, as (vendor, encoder), or None.
    Listing an encoder in FFmpeg proves nothing (a build lists all of them), so a tiny test clip is encoded.
    The answer is remembered for the rest of the session.
    """
    ff = C.path("ffmpeg")
    if not ff:
        return None
    if ff not in _gpu_cache:
        found = None
        for vendor, enc in _GPU_ENCODERS:
            try:
                code, _ = C.run([ff, "-hide_banner", "-nostdin", "-f", "lavfi", "-i", "color=black:s=256x256:d=0.2:r=10",
                                 "-c:v", enc, "-f", "null", "-"], cancel or threading.Event(), 30)
            except RuntimeError:
                code = 1
            if code == 0:
                found = (vendor, enc)
                break
        _gpu_cache[ff] = found
    return _gpu_cache[ff]


def gpu_video_args(encoder: str, to: str) -> list[str]:
    """Video and audio settings for a hardware H.264 encode (same quality target as the CPU settings)."""
    return ["-vf", "scale=trunc(iw/2)*2:trunc(ih/2)*2,format=nv12", *_GPU_VIDEO[encoder],
            "-c:a", "aac", "-b:a", "192k", *(["-movflags", "+faststart"] if to in ("mp4", "m4v") else [])]


def _ffmpeg(to, kind):
    maps = {"video": ["-map", "0:v:0", "-map", "0:a:0?"], "audio": ["-vn", "-map", "0:a:0"],
            "gif": ["-map", "0:v:0", "-an"]}[kind]
    codec = {"video": V_ARGS.get(to), "audio": A_ARGS.get(to), "gif": GIF_ARGS}[kind]

    def fn(rc, src, dst, final):
        dur = _duration(rc, src)

        def on_line(line):
            if dur and line.startswith("out_time_us="):
                try:
                    rc.progress(min(0.99, int(line.split("=")[1]) / 1e6 / dur))
                except ValueError:
                    pass

        def encode(settings, before=()):
            rc.run([C.path("ffmpeg"), "-y", "-hide_banner", "-nostdin", *before, "-i", str(src), *maps, *settings,
                    "-progress", "pipe:1", "-nostats", str(dst)], timeout=6 * 3600, on_line=on_line)

        gpu = None
        if rc.use_gpu and kind == "video" and to in GPU_TARGETS:
            gpu = detect_gpu(rc.cancel)
            if gpu is None and not rc._gpu_noted:
                rc._gpu_noted = True
                rc.log("  no usable GPU encoder found; using the CPU")
        if gpu:
            rc.log(f"  encoding on the {gpu[0]} GPU ({gpu[1]})")
            try:
                encode(gpu_video_args(gpu[1], to), ["-hwaccel", "auto"])
                return
            except RuntimeError as e:      # (a cancel is not a RuntimeError, so it still stops everything)
                reason = str(e).strip().splitlines()[-1][:140] if str(e).strip() else "unknown error"
                rc.log(f"  the GPU encode failed ({reason}); retrying on the CPU")
                Path(dst).unlink(missing_ok=True)
        encode(codec)
    return fn


for _a in VIDEO:
    for _b in VIDEO:
        if _a != _b:
            add(_a, _b, "FFmpeg", _ffmpeg(_b, "video"), ("ffmpeg",), 3.0, lossy=True)
    for _b in AUDIO:
        add(_a, _b, "FFmpeg", _ffmpeg(_b, "audio"), ("ffmpeg",), 2.0, lossy=_b not in ("wav", "flac"))
    add(_a, "gif", "FFmpeg", _ffmpeg("gif", "gif"), ("ffmpeg",), 3.5, lossy=True, final_only=True)
for _a in AUDIO:
    for _b in AUDIO:
        if _a != _b:
            add(_a, _b, "FFmpeg", _ffmpeg(_b, "audio"), ("ffmpeg",), 2.0, lossy=_b not in ("wav", "flac"))
add("gif", "mp4", "FFmpeg", _ffmpeg("mp4", "video"), ("ffmpeg",), 3.0)
add("gif", "webm", "FFmpeg", _ffmpeg("webm", "video"), ("ffmpeg",), 3.0)

# --- E-books (Calibre) -------------------------------------------------------------------------------
EB_IN = ["epub", "mobi", "azw3", "fb2", "docx", "txt", "rtf", "odt", "html", "pdf"]
EB_OUT = ["epub", "mobi", "azw3", "fb2", "docx", "txt", "rtf", "pdf"]


def _calibre(rc, src, dst, final):
    rc.run([C.path("calibre"), str(src), str(dst)], timeout=1800)


for _a in EB_IN:
    for _b in EB_OUT:
        if _a != _b:
            add(_a, _b, "Calibre", _calibre, ("calibre",), 4.0, lossy=_a == "pdf" or _b in ("txt", "pdf"))

# ebook-convert is "calibre"; the component key is "calibre" but the program is ebook-convert
# --- Archives -----------------------------------------------------------------------------------------
ARCH = ["zip", "tar", "tar.gz", "tar.xz", "tar.bz2"] + (["7z"] if has_module("py7zr") else [])


def _extract(src: Path, fmt: str, into: Path):
    if fmt == "zip":
        with zipfile.ZipFile(src) as z:
            z.extractall(into)
    elif fmt == "7z":
        import py7zr

        with py7zr.SevenZipFile(src) as z:
            z.extractall(into)
    else:
        with tarfile.open(src) as t:
            try:
                t.extractall(into, filter="data")
            except TypeError:  # Python older than 3.12
                t.extractall(into)


def _pack(folder: Path, dst: Path, fmt: str):
    files = sorted(p for p in folder.rglob("*") if p.is_file())
    if fmt == "zip":
        with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as z:
            for p in files:
                z.write(p, p.relative_to(folder).as_posix())
    elif fmt == "7z":
        import py7zr

        with py7zr.SevenZipFile(dst, "w") as z:
            for p in files:
                z.write(p, p.relative_to(folder).as_posix())
    else:
        mode = {"tar": "w", "tar.gz": "w:gz", "tar.xz": "w:xz", "tar.bz2": "w:bz2"}[fmt]
        with tarfile.open(dst, mode) as t:
            for p in files:
                t.add(p, p.relative_to(folder).as_posix(), recursive=False)


def _archive(a, b):
    def fn(rc, src, dst, final):
        with tempfile.TemporaryDirectory() as td:
            _extract(src, a, Path(td))
            _pack(Path(td), dst, b)
    return fn


for _a in ARCH:
    for _b in ARCH:
        if _a != _b:
            add(_a, _b, "Archive tools", _archive(_a, _b), (), 1.0)

EDGES_FROM: dict[str, list[Edge]] = {}
for _e in EDGES:
    EDGES_FROM.setdefault(_e.src, []).append(_e)


# ----------------------------------------------------------------------------- route finding
INSTALLABLE = {k for k, c in C.COMPONENTS.items() if c.how}   # things the app can help the user get


def _search(src: str, avail):
    """
    Cheapest cost to every format reachable from src, and the edge used to arrive there.
    avail=None means "everything that could be installed" (Microsoft Office can't be, so it only counts when present).
    """
    if avail is None:
        avail = INSTALLABLE
    best, prev, heap = {src: 0.0}, {}, [(0.0, src)]
    while heap:
        d, f = heapq.heappop(heap)
        if d > best.get(f, 1e18):
            continue
        for e in EDGES_FROM.get(f, ()):
            if not set(e.needs) <= avail:
                continue
            nd = d + e.cost + (LOSSY_PENALTY if e.lossy else 0)
            if nd < best.get(e.dst, 1e18):
                best[e.dst], prev[e.dst] = nd, e
                if not (e.terminal or e.final_only):   # folders of pictures, and video -> GIF, end a route
                    heapq.heappush(heap, (nd, e.dst))
    return best, prev


def route(src: str, dst: str, avail=None):
    """List of edges from src to dst, or None. avail=None pretends every installable component is installed."""
    if src == dst:
        return []
    best, prev = _search(src, avail)
    if dst not in prev:
        return None
    path, f = [], dst
    while f != src:
        e = prev[f]
        path.append(e)
        f = e.src
    return path[::-1]


def reachable(src: str, avail=None) -> set[str]:
    best, _ = _search(src, avail)
    return {f for f in best if f != src}


def targets_for(formats: set[str]) -> list[str]:
    """Formats that every selected file can be turned into (files already in that format are skipped)."""
    if not formats:
        return []
    reach = {f: reachable(f) for f in formats}
    cands = set().union(*reach.values())
    ok = [t for t in cands if all(t in reach[f] or f == t for f in formats)]
    order = {c: i for i, c in enumerate(CATEGORY_ORDER)}
    return sorted(ok, key=lambda t: (order.get(FORMATS[t][1], 99), t))


def describe(path: list[Edge]) -> str:
    if not path:
        return "already in this format"
    hops = " → ".join([path[0].src] + [e.dst for e in path])
    engines = ", ".join(dict.fromkeys(e.engine for e in path))
    warn = "  ⚠ some quality loss" if any(e.lossy for e in path) else ""
    return f"{hops}   via {engines}{warn}"


def missing_for(src: str, dst: str, avail: set[str]) -> set[str]:
    """Components that would be needed to convert src -> dst but are not installed."""
    if route(src, dst, avail) is not None:
        return set()
    full = route(src, dst, INSTALLABLE | avail)
    if not full:
        return set()
    return {k for e in full for k in e.needs} - avail


# ----------------------------------------------------------------------------- doing the work
def convert_file(rc: RunCtx, src: Path, target: str) -> Path:
    sfmt = fmt_of(src)
    if sfmt is None:
        raise RuntimeError("unsupported file type")
    path = route(sfmt, target, rc.avail())
    if path is None:
        miss = missing_for(sfmt, target, rc.avail())
        if miss:
            raise MissingComponents(miss)
        raise RuntimeError(f"no way to convert {sfmt} to {target}")
    if not path:
        raise RuntimeError(f"already in this format ({target})")
    last = path[-1]
    out = rc.claim(src, target, last.folder_suffix)
    rc.out_path = out
    tmp = Path(tempfile.mkdtemp(prefix="pm_"))
    try:
        cur, n = src, len(path)
        for i, e in enumerate(path):
            rc.span = (i / n, (i + 1) / n)
            rc.log(f"  step {i + 1}/{n}: {e.src} → {e.dst}  ({e.engine})")
            nxt = tmp / f"step{i}{'' if e.terminal else ext_of(e.dst)}"
            e.fn(rc, cur, nxt, i == n - 1)
            if not nxt.exists():
                raise RuntimeError(f"{e.engine} did not produce a result")
            cur = nxt
        out.parent.mkdir(parents=True, exist_ok=True)
        if out.exists():
            shutil.rmtree(out) if out.is_dir() else out.unlink()
        shutil.move(str(cur), str(out))
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    rc.span = (0.0, 1.0)
    return out
