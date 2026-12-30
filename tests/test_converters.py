"""Tests for the any-to-any graph and the converters that need no outside program."""
import os
import sys
import tempfile
import threading
import unittest
import zipfile
from pathlib import Path

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

import components as C  # noqa: E402
import converters as V  # noqa: E402
import pdftools as P  # noqa: E402


def new_rc(td, files=(), logs=None, **kw):
    return V.RunCtx(logs.append if logs is not None else (lambda t: None), lambda f: None, threading.Event(),
                    Path(td) / "out", False, "eng", lambda n, a: None, [str(f) for f in files], **kw)


class RouteTests(unittest.TestCase):
    def test_formats_and_aliases(self):
        self.assertEqual(V.fmt_of("A.JPEG"), "jpg")
        self.assertEqual(V.fmt_of("x.tar.gz"), "tar.gz")
        self.assertEqual(V.fmt_of("x.tgz"), "tar.gz")
        self.assertIsNone(V.fmt_of("x.csv"))            # data formats are intentionally not supported
        self.assertIsNone(V.fmt_of("x.json"))

    def test_office_is_preferred_over_libreoffice(self):
        both = {"msword", "libreoffice", "pandoc"}
        self.assertEqual(V.route("docx", "pdf", both)[0].engine, "Microsoft Office")
        self.assertEqual(V.route("docx", "odt", both)[0].engine, "Microsoft Office")
        self.assertEqual(V.route("docx", "pdf", {"libreoffice"})[0].engine, "LibreOffice")

    def test_chains_and_missing_components(self):
        self.assertEqual([e.dst for e in V.route("md", "pdf", None)], ["docx", "pdf"])
        self.assertEqual(V.missing_for("md", "pdf", set()), {"pandoc", "libreoffice"})
        self.assertEqual(V.missing_for("mp4", "mp3", set()), {"ffmpeg"})
        self.assertIsNone(V.route("mp4", "docx", None))             # no silly chains such as video -> GIF -> PDF -> Word
        self.assertIsNone(V.route("mp3", "pdf", None))
        self.assertEqual([e.dst for e in V.route("mp4", "gif", None)], ["gif"])

    def test_pdf_images_end_the_route(self):
        self.assertIsNotNone(V.route("docx", "png", None))
        self.assertTrue(V.route("pdf", "png", set())[0].terminal)

    def test_plain_text_is_never_a_stepping_stone(self):
        for path in (V.route("pdf", "doc", None), V.route("png", "docx", None), V.route("md", "pdf", None)):
            self.assertNotIn("txt", [e.dst for e in path[:-1]])
        self.assertEqual([e.dst for e in V.route("pdf", "txt", set())], ["txt"])     # but it can still be the goal
        self.assertEqual([e.dst for e in V.route("txt", "pdf", {"libreoffice"})], ["pdf"])

    def test_targets_for_mixed_files(self):
        t = V.targets_for({"docx", "jpg"})
        self.assertIn("pdf", t)
        self.assertEqual(V.targets_for(set()), [])


class ConvertTests(unittest.TestCase):
    def setUp(self):
        self.td = Path(tempfile.mkdtemp())

    def test_images_all_ways(self):
        from PIL import Image

        src = self.td / "a.png"
        Image.new("RGBA", (120, 80), (255, 0, 0, 100)).save(src)
        rc = new_rc(self.td, [src])
        for t in ("jpg", "webp", "bmp", "tiff", "ico", "gif"):
            out = V.convert_file(rc, src, t)
            self.assertTrue(out.exists() and out.stat().st_size > 0, t)
        self.assertEqual(V.convert_file(rc, src, "jpg").name, "a (1).jpg")      # no overwriting

    def test_archives(self):
        z = self.td / "t.zip"
        with zipfile.ZipFile(z, "w") as f:
            f.writestr("dir/x.txt", "hello")
        rc = new_rc(self.td, [z])
        for t in ("tar.gz", "tar.xz", "tar"):
            out = V.convert_file(rc, z, t)
            self.assertTrue(out.exists(), t)
        back = V.convert_file(rc, self.td / "out" / "t.tar.gz", "zip")
        self.assertEqual(zipfile.ZipFile(back).namelist(), ["dir/x.txt"])

    def test_pdf_bridge_to_pdf_engine(self):
        pdf = self.td / "doc.pdf"
        d = P.fitz.open()
        for i in range(2):
            d.new_page().insert_text((72, 100), f"Hello page {i + 1} " + "text " * 40)
        d.save(str(pdf))
        d.close()
        rc = new_rc(self.td, [pdf])
        try:
            out = V.convert_file(rc, pdf, "txt")
            self.assertIn("Hello page 1", out.read_text(encoding="utf-8"))
            out = V.convert_file(rc, pdf, "docx")
            self.assertTrue(out.exists())
            out = V.convert_file(rc, pdf, "png")
            self.assertEqual(len(list(out.glob("*.png"))), 2)
            self.assertEqual(out.name, "doc_images")
            png = next(out.glob("*.png"))
            out = V.convert_file(rc, png, "pdf")                               # image -> PDF
            self.assertEqual(len(P.fitz.open(str(out))), 1)
        finally:
            rc.close()

    def test_missing_component_error(self):
        src = self.td / "a.mp3"
        src.write_bytes(b"not really audio")
        rc = new_rc(self.td, [src])
        rc._avail = set()                                                       # pretend nothing is installed
        with self.assertRaises(V.MissingComponents) as cm:
            V.convert_file(rc, src, "wav")
        self.assertEqual(cm.exception.keys, ["ffmpeg"])


@unittest.skipUnless(C.path("ffmpeg"), "FFmpeg is not installed here")
class VideoTests(unittest.TestCase):
    def setUp(self):
        import subprocess

        self.td = Path(tempfile.mkdtemp())
        self.src = self.td / "clip.mp4"
        subprocess.run([C.path("ffmpeg"), "-y", "-loglevel", "error", "-f", "lavfi", "-i", "testsrc=d=1:s=160x120:r=10",
                        "-f", "lavfi", "-i", "sine=d=1", "-shortest", "-pix_fmt", "yuv420p", str(self.src)], check=True)
        self._detect = V.detect_gpu
        self._run = C.run
        self.addCleanup(self._restore)
        V._gpu_cache.clear()

    def _restore(self):
        V.detect_gpu = self._detect
        C.run = self._run
        V._gpu_cache.clear()

    def test_same_format_gives_a_clear_error(self):
        with self.assertRaises(RuntimeError) as cm:
            V.convert_file(new_rc(self.td, [self.src]), self.src, "mp4")
        self.assertIn("already in this format", str(cm.exception))

    def test_cpu_conversion_by_default(self):
        logs = []
        rc = new_rc(self.td, [self.src], logs)                       # use_gpu is off unless asked for
        out = V.convert_file(rc, self.src, "mkv")
        self.assertTrue(out.exists() and out.stat().st_size > 0)
        self.assertFalse(any("GPU" in l for l in logs))

    def test_gpu_requested_but_none_present_uses_cpu_and_says_so_once(self):
        logs = []
        rc = new_rc(self.td, [self.src], logs, use_gpu=True)
        V.convert_file(rc, self.src, "mkv")
        V.convert_file(rc, self.src, "mov")
        self.assertEqual(sum("no usable GPU encoder" in l for l in logs), 1)
        self.assertTrue((self.td / "out" / "clip.mkv").exists() and (self.td / "out" / "clip.mov").exists())

    def test_failed_gpu_encode_falls_back_to_the_cpu(self):
        V.detect_gpu = lambda cancel=None: ("NVIDIA", "h264_nvenc")      # claim a GPU; the real encode will fail
        logs = []
        rc = new_rc(self.td, [self.src], logs, use_gpu=True)
        out = V.convert_file(rc, self.src, "m4v")
        self.assertTrue(out.exists() and out.stat().st_size > 0)
        self.assertTrue(any("encoding on the NVIDIA GPU" in l for l in logs))
        self.assertTrue(any("retrying on the CPU" in l for l in logs))

    def test_gpu_is_not_used_for_formats_without_a_gpu_encoder(self):
        def boom(cancel=None):
            raise AssertionError("the GPU must not be probed for this format")

        V.detect_gpu = boom
        rc = new_rc(self.td, [self.src], use_gpu=True)
        self.assertTrue(V.convert_file(rc, self.src, "avi").exists())    # AVI always uses the CPU
        self.assertTrue(V.convert_file(rc, self.src, "mp3").exists())    # and so does audio

    def test_gpu_arguments(self):
        args = V.gpu_video_args("h264_nvenc", "mp4")
        self.assertIn("h264_nvenc", args)
        self.assertIn("+faststart", args)
        self.assertIn("format=nv12", " ".join(args))
        self.assertNotIn("+faststart", V.gpu_video_args("h264_qsv", "mkv"))
        self.assertEqual(V.GPU_TARGETS, {"mp4", "m4v", "mov", "mkv", "flv"})

    def test_detect_picks_the_first_encoder_that_works(self):
        tried = []

        def fake_run(cmd, cancel, timeout=3600, on_line=None, cwd=None):
            enc = cmd[cmd.index("-c:v") + 1]
            tried.append(enc)
            return (0 if enc == "h264_qsv" else 1), ""

        C.run = fake_run
        self.assertEqual(V.detect_gpu(), ("Intel", "h264_qsv"))
        self.assertEqual(tried, ["h264_nvenc", "h264_qsv"])
        self.assertEqual(V.detect_gpu(), ("Intel", "h264_qsv"))          # remembered: no second probe
        self.assertEqual(tried, ["h264_nvenc", "h264_qsv"])


if __name__ == "__main__":
    unittest.main()
