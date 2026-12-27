# PageMorph

Any file to any file, plus a full set of PDF tools, in one Windows app.

## What it does

**Convert mode** – drop files in, choose what they should become, press *Convert*. PageMorph works out the
route (for example Markdown → Word → PDF) and shows it before it starts.

| Kind | Formats | Engine |
|---|---|---|
| Documents | PDF, DOCX, DOC, ODT, RTF, TXT, HTML, Markdown, LaTeX, reStructuredText | Pandoc, Microsoft Office (LibreOffice as fallback), pdf2docx |
| Office | PPTX, PPT, ODP, XLSX, XLS, ODS (to PDF and to each other) | Microsoft Office, LibreOffice as fallback |
| E-books | EPUB, MOBI, AZW3, FB2 | Pandoc, Calibre |
| Images | PNG, JPG, WebP, BMP, GIF, TIFF, ICO, HEIC (+ OCR text from pictures) | Pillow, Tesseract |
| Video / audio | MP4, MKV, AVI, MOV, WebM, WMV, FLV, M4V · MP3, WAV, FLAC, OGG, M4A, AAC, Opus, WMA · GIF | FFmpeg |
| Archives | ZIP, 7z, TAR, TAR.GZ, TAR.XZ, TAR.BZ2 | built in |

**PDF tools mode** – merge, split, rotate, delete and reorder pages, compress, remove a password,
make a scan searchable (OCR), combine images into one PDF. Page lists accept `1-3, 7, 9-5, last-1`.

Big helper programs are **not** bundled. Open **Components…** to download Pandoc and FFmpeg, install
LibreOffice or Calibre with winget, or open the Tesseract download page. Microsoft Office is used through
COM whenever it is installed.

## Layout

```
pagemorph_app.py   the window (Convert and PDF tools modes)
converters.py      the conversion graph: formats, routes, every converter
pdftools.py        the PDF / Office / OCR engine (no window code)
components.py      finding, downloading and running the helper programs
tests/             engine, graph and window tests
.github/workflows/build.yml   tests, then builds the installer and portable zip
```

## Run from source

```
pip install -r requirements.txt
python pagemorph_app.py
```

## Tests

```
python -m unittest discover -s tests -v
```
The window tests need a display (on Linux: `xvfb-run -a python -m unittest tests.test_gui`); they skip themselves without one.

## Build

Push to GitHub. The workflow runs the tests, builds a folder-style exe with PyInstaller (starts quickly),
trims files it does not use, and produces `PageMorph-Setup.exe` (installer) and `PageMorph-portable.zip`.
Tag a version (`git tag v1.0 && git push --tags`) to attach both to a GitHub Release.

## Licences

PyMuPDF is AGPL. FFmpeg, Pandoc and Calibre are GPL programs that PageMorph runs but does not bundle.
Check their terms before distributing builds beyond personal use.
