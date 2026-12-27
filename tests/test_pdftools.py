"""Tests for the PDF engine. Run with:  python -m unittest discover -s tests -v"""
import os
import sys
import tempfile
import threading
import unittest
from pathlib import Path

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

import pdftools as P  # noqa: E402

fitz = P.fitz


def make_pdf(path: Path, pages: int, label="Page", bookmarks=False):
    doc = fitz.open()
    for i in range(pages):
        page = doc.new_page()
        page.insert_text((72, 100), f"{label} {i + 1} " + "lorem ipsum " * 30)
    if bookmarks:
        doc.set_toc([[1, f"{label} chapter", 1]])
    doc.save(str(path))
    doc.close()


def settings(files, task, out_dir=None, **kw):
    s = dict(task=task, files=[Path(f) for f in files], out_dir=out_dir, overwrite=False, ocr_mode="Auto",
             lang="eng", threads="Auto", keep_breaks=False, auto_pdf="Word (.docx)", img_page="A4 (fit)",
             img_combine=True, img_searchable=False, img_format="PNG", img_dpi="100", split_mode="Every page",
             split_spec="", rotate_angle="90° clockwise", rotate_pages="", pages_spec="", compress_level="Light (lossless)",
             merge_name="merged")
    s.update(kw)
    return s


def run(s):
    logs = []
    r = P.run_batch(s, logs.append, lambda f: None, threading.Event(), lambda n, a: None)
    return r, logs


def count(path):
    d = fitz.open(str(path))
    try:
        return len(d)
    finally:
        d.close()


class PageSpecTests(unittest.TestCase):
    def test_ranges(self):
        self.assertEqual(P.parse_pages("1-3, 7", 10), [0, 1, 2, 6])
        self.assertEqual(P.parse_pages("last", 10), [9])
        self.assertEqual(P.parse_pages("last-1", 10), [8])
        self.assertEqual(P.parse_pages("5-3", 10, ordered=True), [4, 3, 2])
        self.assertEqual(P.parse_pages("2 2 1", 5, ordered=True), [1, 1, 0])

    def test_errors(self):
        with self.assertRaises(ValueError):
            P.parse_pages("11", 10)
        with self.assertRaises(ValueError):
            P.check_spec_syntax("abc")
        with self.assertRaises(ValueError):
            P.check_spec_syntax("  ")


class ToolTests(unittest.TestCase):
    def setUp(self):
        self.td = Path(tempfile.mkdtemp())
        self.a, self.b = self.td / "a.pdf", self.td / "b.pdf"
        make_pdf(self.a, 5, "A", bookmarks=True)
        make_pdf(self.b, 3, "B", bookmarks=True)

    def test_merge_keeps_order_and_bookmarks(self):
        r, _ = run(settings([self.a, self.b], "merge", merge_name="both"))
        self.assertEqual((r["ok"], r["failed"]), (1, 0))
        out = self.td / "both.pdf"
        self.assertEqual(count(out), 8)
        d = fitz.open(str(out))
        self.assertIn("A 1", d[0].get_text())
        self.assertIn("B 1", d[5].get_text())
        self.assertEqual([t[2] for t in d.get_toc()], [1, 6])   # second file's bookmark moved to page 6
        d.close()

    def test_merge_needs_two_files(self):
        r, _ = run(settings([self.a], "merge"))
        self.assertEqual(r["failed"], 1)

    def test_merge_never_overwrites_inputs_or_existing(self):
        run(settings([self.a, self.b], "merge", merge_name="a"))      # would collide with a.pdf
        self.assertEqual(count(self.a), 5)                              # source untouched
        self.assertTrue((self.td / "a (1).pdf").exists())

    def test_split_every_page_and_ranges_and_n(self):
        r, _ = run(settings([self.a], "split", split_mode="Every page"))
        self.assertEqual(len(list((self.td / "a_split").glob("*.pdf"))), 5)
        r, _ = run(settings([self.a], "split", split_mode="Custom ranges", split_spec="1-2, 5"))
        files = sorted((self.td / "a_split (1)").glob("*.pdf"))
        self.assertEqual([count(f) for f in files], [2, 1])
        r, _ = run(settings([self.a], "split", split_mode="Every N pages", split_spec="2"))
        files = sorted((self.td / "a_split (2)").glob("*.pdf"))
        self.assertEqual([count(f) for f in files], [2, 2, 1])

    def test_rotate(self):
        run(settings([self.a], "rotate", rotate_pages="1-2", rotate_angle="180°"))
        d = fitz.open(str(self.td / "a_rotated.pdf"))
        self.assertEqual([p.rotation for p in d], [180, 180, 0, 0, 0])
        d.close()

    def test_delete_and_reorder(self):
        run(settings([self.a], "delete", pages_spec="2, last"))
        self.assertEqual(count(self.td / "a_edited.pdf"), 3)
        r, _ = run(settings([self.a], "delete", pages_spec="1-5"))
        self.assertEqual(r["failed"], 1)                                # refuses to delete every page
        run(settings([self.a], "reorder", pages_spec="3, 1"))
        d = fitz.open(str(self.td / "a_reordered.pdf"))
        self.assertEqual(len(d), 5)
        self.assertIn("A 3", d[0].get_text())
        self.assertIn("A 1", d[1].get_text())
        d.close()

    def test_compress_lossless(self):
        r, logs = run(settings([self.a], "compress"))
        self.assertEqual(r["failed"], 0)

    def test_password_and_unlock(self):
        locked = self.td / "locked.pdf"
        d = fitz.open(str(self.a))
        d.save(str(locked), encryption=fitz.PDF_ENCRYPT_AES_256, user_pw="secret", owner_pw="secret")
        d.close()
        asked = []

        def ask(name, attempt):
            asked.append(attempt)
            return "wrong" if attempt == 0 else "secret"

        r = P.run_batch(settings([locked], "unlock"), lambda t: None, lambda f: None, threading.Event(), ask)
        self.assertEqual((r["ok"], r["failed"]), (1, 0))
        self.assertEqual(asked, [0, 1])                                  # wrong first, then right
        self.assertEqual(count(self.td / "locked_unlocked.pdf"), 5)
        r = P.run_batch(settings([locked], "split"), lambda t: None, lambda f: None, threading.Event(), lambda n, a: None)
        self.assertEqual(r["failed"], 1)                                 # skipped password -> failure, no crash

    def test_images_to_pdf_and_pdf_to_images(self):
        from PIL import Image

        imgs = []
        for i, size in enumerate([(400, 300), (300, 500)]):
            p = self.td / f"i{i}.png"
            Image.new("RGB", size, (i * 100, 50, 50)).save(p)
            imgs.append(p)
        r, _ = run(settings(imgs, "img2pdf", img_combine=True))
        self.assertEqual(count(self.td / "i0_combined.pdf"), 2)
        r, _ = run(settings(imgs, "img2pdf", img_combine=False))
        self.assertEqual((r["ok"], r["failed"]), (2, 0))
        r, _ = run(settings([self.b], "pdf2img", img_format="PNG", img_dpi="72"))
        self.assertEqual(len(list((self.td / "b_images").glob("*.png"))), 3)
        r, _ = run(settings([self.b], "pdf2img", img_format="JPG", img_dpi="72"))
        self.assertEqual(len(list((self.td / "b_images (1)").glob("*.jpg"))), 3)

    def test_pdf_to_word_digital(self):
        r, logs = run(settings([self.b], "pdf2word"))
        self.assertEqual((r["ok"], r["failed"]), (1, 0), logs)
        from docx import Document

        text = " ".join(p.text for p in Document(str(self.td / "b.docx")).paragraphs)
        self.assertIn("lorem", text)

    def test_cancel_stops_batch(self):
        ev = threading.Event()
        ev.set()
        r = P.run_batch(settings([self.a, self.b], "rotate"), lambda t: None, lambda f: None, ev, lambda n, a: None)
        self.assertTrue(r["cancelled"])
        self.assertEqual(len(r["remaining"]), 2)

    def test_damaged_file_does_not_stop_the_batch(self):
        bad = self.td / "bad.pdf"
        bad.write_bytes(b"not a pdf")
        r, _ = run(settings([bad, self.a], "rotate"))
        self.assertEqual((r["ok"], r["failed"]), (1, 1))


if __name__ == "__main__":
    unittest.main()
