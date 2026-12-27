"""
components.py - the helper programs PageMorph can use, and how to find, download or install them.

  Pandoc       documents (Markdown, HTML, Word, EPUB, LaTeX ...)      downloaded here (portable, ~40 MB)
  FFmpeg       audio and video                                       downloaded here (portable, ~150 MB)
  LibreOffice  Office files without Microsoft Office                 installed with winget (~350 MB)
  Calibre      e-books (MOBI, AZW3, FB2 ...)                         installed with winget (~250 MB)
  Tesseract    OCR (scanned PDFs, text from pictures)                installed by hand (download page)
  Microsoft Word / Excel / PowerPoint: detected only (used through COM when present)

Nothing big is bundled in the PageMorph download: each one is fetched the first time it is needed.
"""
from __future__ import annotations

import collections
import glob
import json
import os
import shutil
import subprocess
import sys
import threading
import time
import urllib.request
import zipfile
from pathlib import Path

NOWIN = getattr(subprocess, "CREATE_NO_WINDOW", 0)
NEWCONSOLE = getattr(subprocess, "CREATE_NEW_CONSOLE", 0)
UA = {"User-Agent": "PageMorph"}


class Cancelled(BaseException):
    """Raised to stop work. A BaseException so library code can't swallow it."""


def components_dir() -> Path:
    base = os.environ.get("LOCALAPPDATA") or str(Path.home() / ".local" / "share")
    return Path(base) / "PageMorph" / "components"


# ----------------------------------------------------------------------------- finding programs
def _first(*candidates):
    for c in candidates:
        if c and os.path.exists(c):
            return c
    return None


def _glob_first(pattern: str):
    hits = sorted(glob.glob(pattern, recursive=True))
    return hits[0] if hits else None


def _program_dirs():
    return [d for d in (os.environ.get("ProgramFiles"), os.environ.get("ProgramFiles(x86)"),
                        os.environ.get("LOCALAPPDATA") and os.path.join(os.environ["LOCALAPPDATA"], "Programs")) if d]


def find_pandoc():
    local = os.environ.get("LOCALAPPDATA", "")
    return (shutil.which("pandoc")
            or _glob_first(str(components_dir() / "pandoc" / "**" / "pandoc.exe"))
            or _first(*[os.path.join(d, "Pandoc", "pandoc.exe") for d in _program_dirs()],
                      os.path.join(local, "Pandoc", "pandoc.exe")))


def find_ffmpeg():
    return (shutil.which("ffmpeg")
            or _glob_first(str(components_dir() / "ffmpeg" / "**" / "bin" / "ffmpeg.exe")))


def find_ffprobe():
    ff = find_ffmpeg()
    if not ff:
        return None
    probe = Path(ff).with_name("ffprobe.exe" if sys.platform == "win32" else "ffprobe")
    return str(probe) if probe.exists() else shutil.which("ffprobe")


def find_libreoffice():
    return (shutil.which("soffice")
            or _first(*[os.path.join(d, "LibreOffice", "program", "soffice.exe") for d in _program_dirs()]))


def find_calibre():
    return (shutil.which("ebook-convert")
            or _first(*[os.path.join(d, "Calibre2", "ebook-convert.exe") for d in _program_dirs()]))


def find_tesseract():
    return (shutil.which("tesseract")
            or _first(*[os.path.join(d, "Tesseract-OCR", "tesseract.exe") for d in _program_dirs()],
                      "/opt/homebrew/bin/tesseract", "/usr/local/bin/tesseract", "/usr/bin/tesseract"))


def _com_registered(prog_id: str):
    if sys.platform != "win32":
        return None
    try:
        import winreg

        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, prog_id))
        return prog_id
    except OSError:
        return None


class Component:
    def __init__(self, key, title, what, finder, how="", size="", winget_id="", page=""):
        self.key, self.title, self.what, self.finder = key, title, what, finder
        self.how, self.size, self.winget_id, self.page = how, size, winget_id, page  # how: download | winget | manual | ""

    def find(self):
        return self.finder()


COMPONENTS: dict[str, Component] = {c.key: c for c in [
    Component("pandoc", "Pandoc", "Markdown, HTML, Word, ODT, RTF, EPUB, LaTeX, reStructuredText, plain text",
              find_pandoc, "download", "about 40 MB", page="https://pandoc.org/installing.html"),
    Component("ffmpeg", "FFmpeg", "Audio and video: MP4, MKV, WebM, MP3, WAV, FLAC, GIF ...",
              find_ffmpeg, "download", "about 150 MB", page="https://www.gyan.dev/ffmpeg/builds/"),
    Component("libreoffice", "LibreOffice", "Only a fallback for Word, Excel and PowerPoint files when Microsoft Office is not installed",
              find_libreoffice, "winget", "about 350 MB", "TheDocumentFoundation.LibreOffice",
              "https://www.libreoffice.org/download/"),
    Component("calibre", "Calibre", "E-books: EPUB, MOBI, AZW3, FB2",
              find_calibre, "winget", "about 250 MB", "calibre.calibre", "https://calibre-ebook.com/download_windows"),
    Component("tesseract", "Tesseract OCR", "Reads text from scans and pictures (install the language packs you need)",
              find_tesseract, "manual", "", page="https://github.com/UB-Mannheim/tesseract/wiki"),
    Component("msword", "Microsoft Word", "Used through COM when installed", lambda: _com_registered("Word.Application")),
    Component("msexcel", "Microsoft Excel", "Used through COM when installed", lambda: _com_registered("Excel.Application")),
    Component("mspowerpoint", "Microsoft PowerPoint", "Used through COM when installed",
              lambda: _com_registered("PowerPoint.Application")),
]}

_cache: dict[str, str | None] = {}


def path(key: str):
    if key not in _cache:
        _cache[key] = COMPONENTS[key].find()
    return _cache[key]


def available(key: str) -> bool:
    return bool(path(key))


def refresh():
    _cache.clear()


def available_set() -> set[str]:
    return {k for k in COMPONENTS if available(k)}


# ----------------------------------------------------------------------------- running programs
def run(cmd, cancel: threading.Event, timeout: float = 3600, on_line=None, cwd=None):
    """Run a program; Cancel kills it at once. Returns (exit code, last part of its output)."""
    p = subprocess.Popen([str(c) for c in cmd], stdin=subprocess.DEVNULL, stdout=subprocess.PIPE,
                         stderr=subprocess.STDOUT, text=True, encoding="utf-8", errors="replace",
                         creationflags=NOWIN, cwd=cwd)
    tail = collections.deque(maxlen=200)

    def reader():
        for line in p.stdout:
            tail.append(line)
            if on_line:
                try:
                    on_line(line)
                except Exception:
                    pass

    t = threading.Thread(target=reader, daemon=True)
    t.start()
    start = time.monotonic()
    while True:
        try:
            p.wait(timeout=0.2)
            break
        except subprocess.TimeoutExpired:
            if cancel.is_set():
                p.kill()
                p.wait()
                raise Cancelled()
            if time.monotonic() - start > timeout:
                p.kill()
                p.wait()
                raise RuntimeError(f"{Path(str(cmd[0])).stem} took longer than {int(timeout)} seconds")
    t.join(3)
    return p.returncode, "".join(tail)


# ----------------------------------------------------------------------------- downloading
def download(url: str, dest: Path, progress=None, cancel: threading.Event | None = None):
    dest.parent.mkdir(parents=True, exist_ok=True)
    req = urllib.request.Request(url, headers=UA)
    with urllib.request.urlopen(req, timeout=60) as r, open(dest, "wb") as f:
        total = int(r.headers.get("Content-Length") or 0)
        done = 0
        while True:
            if cancel is not None and cancel.is_set():
                raise Cancelled()
            chunk = r.read(1 << 16)
            if not chunk:
                break
            f.write(chunk)
            done += len(chunk)
            if progress:
                progress(done, total)


def _unzip_into(zip_path: Path, target: Path):
    """Unpack next to the target first, then rename, so a failed download never leaves a half-installed folder."""
    tmp = target.with_name(target.name + ".tmp")
    shutil.rmtree(tmp, ignore_errors=True)
    tmp.mkdir(parents=True)
    with zipfile.ZipFile(zip_path) as z:
        z.extractall(tmp)
    shutil.rmtree(target, ignore_errors=True)
    tmp.rename(target)


def install_pandoc(progress=None, cancel=None):
    req = urllib.request.Request("https://api.github.com/repos/jgm/pandoc/releases/latest", headers=UA)
    with urllib.request.urlopen(req, timeout=60) as r:
        meta = json.load(r)
    asset = next((a for a in meta["assets"] if a["name"].endswith("windows-x86_64.zip")), None)
    if asset is None:
        raise RuntimeError("Could not find the Windows download on Pandoc's release page. Install it from pandoc.org.")
    z = components_dir() / "downloads" / asset["name"]
    download(asset["browser_download_url"], z, progress, cancel)
    _unzip_into(z, components_dir() / "pandoc")
    z.unlink(missing_ok=True)


def install_ffmpeg(progress=None, cancel=None):
    url = "https://github.com/BtbN/FFmpeg-Builds/releases/latest/download/ffmpeg-master-latest-win64-gpl.zip"
    z = components_dir() / "downloads" / "ffmpeg.zip"
    download(url, z, progress, cancel)
    _unzip_into(z, components_dir() / "ffmpeg")
    z.unlink(missing_ok=True)


def install_winget(package_id: str):
    """Runs winget in its own console window (it shows its own progress and may ask for permission)."""
    if not shutil.which("winget"):
        raise RuntimeError("winget is not available on this PC. Use the download page instead.")
    p = subprocess.Popen(["winget", "install", "-e", "--id", package_id,
                          "--accept-package-agreements", "--accept-source-agreements"], creationflags=NEWCONSOLE)
    if p.wait() != 0:
        raise RuntimeError("winget did not finish the installation (see its window for details).")


def install(key: str, progress=None, cancel=None):
    c = COMPONENTS[key]
    if key == "pandoc":
        install_pandoc(progress, cancel)
    elif key == "ffmpeg":
        install_ffmpeg(progress, cancel)
    elif c.how == "winget":
        install_winget(c.winget_id)
    else:
        raise RuntimeError(f"{c.title} has to be installed by hand: {c.page}")
    refresh()
    if not available(key):
        raise RuntimeError(f"{c.title} was installed but could not be found afterwards. Restart PageMorph and try again.")
