"""
Drives the real window like a user would. Needs a display (on Linux: xvfb-run -a python -m unittest ...).
Skipped automatically when no display is available.
"""
import os
import sys
import tempfile
import time
import unittest
from pathlib import Path

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

try:
    import tkinter

    _r = tkinter.Tk()
    _r.destroy()
    HAS_DISPLAY = True
except Exception:  # noqa: BLE001
    HAS_DISPLAY = False

if HAS_DISPLAY:
    import pagemorph_app as A
    import pdftools as P


def make_pdf(path, pages, label):
    d = P.fitz.open()
    for i in range(pages):
        d.new_page().insert_text((72, 100), f"{label} {i + 1} " + "text " * 40)
    d.save(str(path))
    d.close()


def pump(app, cond, timeout=40):
    end = time.time() + timeout
    while time.time() < end:
        app.update()
        if cond():
            return True
        time.sleep(0.02)
    return False


@unittest.skipUnless(HAS_DISPLAY, "no display available")
class GuiTests(unittest.TestCase):
    def setUp(self):
        self.td = Path(tempfile.mkdtemp())
        os.environ["APPDATA"] = str(self.td / "appdata")            # keep the test's settings away from real ones
        self.shown = []
        for name in ("showinfo", "showwarning", "showerror"):
            setattr(A.messagebox, name, lambda *a, _n=name, **k: self.shown.append((_n, a)))
        A.messagebox.askyesno = lambda *a, **k: False
        self.app = A.App()
        self.app.update()

    def tearDown(self):
        try:
            self.app.destroy()
        except Exception:  # noqa: BLE001
            pass

    def run_and_wait(self):
        self.app.start()
        self.assertTrue(self.app.busy or self.shown, "the run did not start")
        self.assertTrue(pump(self.app, lambda: not self.app.busy), "the run did not finish")

    def test_starts_in_convert_mode_and_both_frames_exist(self):
        self.assertEqual(self.app.mode, "Convert")
        self.assertTrue(self.app.convert_frame.winfo_ismapped())
        self.assertFalse(self.app.tools_frame.winfo_ismapped())

    def test_convert_png_to_jpg(self):
        from PIL import Image

        p = self.td / "a.png"
        Image.new("RGB", (60, 40), "red").save(p)
        self.app._add([p, self.td / "notes.xyz"])
        self.assertEqual(self.app.files, [p])
        self.assertIn("jpg", self.app.label_key.values())
        self.app.cat_var.set("Images")
        self.app._fill_formats("Images", "jpg")
        self.assertIn("png → jpg", self.app.route_lbl.cget("text"))
        self.run_and_wait()
        self.assertTrue((self.td / "a.jpg").exists())
        self.assertEqual(self.app.status[p], "ok")
        self.assertEqual(self.shown[-1][0], "showinfo")

    def test_default_target_is_pdf_for_mixed_files(self):
        from PIL import Image

        png, pdf = self.td / "a.png", self.td / "b.pdf"
        Image.new("RGB", (20, 20)).save(png)
        make_pdf(pdf, 1, "B")
        self.app._add([pdf, png])
        self.assertEqual(self.app._target(), "pdf")
        self.assertEqual(self.app.cat_var.get(), "Documents")
        self.app.fmt_var.set(next(l for l, t in self.app.label_key.items() if t == "docx"))
        self.app._add([self.td / "x.png"])                              # adding more files keeps a valid choice
        self.assertEqual(self.app._target(), "docx")

    def _pick(self, cat, fmt):
        self.app.cat_var.set(cat)
        self.app._fill_formats(cat, fmt)

    def test_gpu_switch_shows_only_for_video_to_an_h264_format(self):
        self.assertFalse(self.app.gpu_row.winfo_ismapped())            # nothing selected
        self.app._add([self.td / "clip.avi"])
        self._pick("Video", "mp4")
        self.app.update()
        self.assertTrue(self.app.gpu_row.winfo_ismapped())
        self._pick("Video", "webm")                                    # WebM has no GPU encoder here
        self.app.update()
        self.assertFalse(self.app.gpu_row.winfo_ismapped())
        self._pick("Audio", "mp3")
        self.app.update()
        self.assertFalse(self.app.gpu_row.winfo_ismapped())
        self.app.clear_files()
        self.app._add([self.td / "doc.docx"])                          # not a video at all
        self.app.update()
        self.assertFalse(self.app.gpu_row.winfo_ismapped())

    def test_gpu_setting_defaults_to_off_and_is_remembered(self):
        self.assertFalse(self.app.gpu_var.get())
        self.app.gpu_var.set(True)
        self.app._save()
        self.app.destroy()
        self.app = A.App()
        self.app.update()
        self.assertTrue(self.app.gpu_var.get())

    def test_missing_component_is_explained_not_crashed(self):
        (self.td / "a.mp3").write_bytes(b"x")
        self.app._add([self.td / "a.mp3"])
        self.app.cat_var.set("Audio")
        self.app._fill_formats("Audio", "wav")
        import components as C

        C._cache["ffmpeg"] = None                                   # pretend FFmpeg is not installed
        self.app._update_route()
        self.assertIn("Needs: FFmpeg", self.app.route_lbl.cget("text"))
        self.app.start()
        self.assertFalse(self.app.busy)                               # refused politely (askyesno -> False)

    def test_switching_to_pdf_tools_filters_files(self):
        from PIL import Image

        png, pdf = self.td / "a.png", self.td / "b.pdf"
        Image.new("RGB", (20, 20)).save(png)
        make_pdf(pdf, 2, "B")
        self.app._add([png, pdf])
        self.assertEqual(len(self.app.files), 2)
        self.app.mode_var.set("PDF tools")
        self.app._on_mode("PDF tools")
        self.app.update()
        self.assertTrue(self.app.tools_frame.winfo_ismapped())
        self.assertFalse(self.app.convert_frame.winfo_ismapped())
        self.assertEqual(self.app.files, [pdf])                       # the picture was dropped, the PDF kept
        self.assertEqual(self.app.convert_btn.cget("text"), "Run")
        self.app._on_mode("Convert")
        self.assertEqual(self.app.convert_btn.cget("text"), "Convert")

    def _tools(self, label):
        self.app.mode_var.set("PDF tools")
        self.app._on_mode("PDF tools")
        self.app.tool_var.set(label)
        self.app._on_tool_change(label)
        self.app.update()

    def test_merge_in_list_order_with_reordering(self):
        a, b = self.td / "a.pdf", self.td / "b.pdf"
        make_pdf(a, 2, "AAA")
        make_pdf(b, 1, "BBB")
        self._tools("Merge PDFs")
        self.app._add([a, b])
        self.app.tree.selection_set("1")
        self.app.move_selected(-1)                                    # b first
        self.assertEqual([f.name for f in self.app.files], ["b.pdf", "a.pdf"])
        self.app.merge_entry.delete(0, "end")
        self.app.merge_entry.insert(0, "both")
        self.run_and_wait()
        d = P.fitz.open(str(self.td / "both.pdf"))
        self.assertEqual(len(d), 3)
        self.assertIn("BBB", d[0].get_text())
        d.close()

    def test_merge_with_one_file_is_refused(self):
        a = self.td / "a.pdf"
        make_pdf(a, 2, "A")
        self._tools("Merge PDFs")
        self.app._add([a])
        self.app.start()
        self.assertFalse(self.app.busy)
        self.assertEqual(self.shown[-1][0], "showerror")

    def test_split_delete_rotate_reorder_compress(self):
        a = self.td / "a.pdf"
        make_pdf(a, 4, "A")
        self._tools("Split PDF")
        self.app._add([a])
        self.app.split_mode_var.set("Custom ranges")
        self.app._update_split_hint()
        self.app.split_entry.delete(0, "end")
        self.app.split_entry.insert(0, "1-2, 4")
        self.run_and_wait()
        self.assertEqual(len(list((self.td / "a_split").glob("*.pdf"))), 2)

        self._tools("Delete pages")
        self.app.pages_entry.delete(0, "end")
        self.app.pages_entry.insert(0, "1")
        self.run_and_wait()
        self.assertTrue((self.td / "a_edited.pdf").exists())

        self._tools("Rotate pages")
        self.run_and_wait()
        self.assertTrue((self.td / "a_rotated.pdf").exists())

        self._tools("Reorder pages")
        self.app.pages_entry.delete(0, "end")
        self.app.pages_entry.insert(0, "4, 1")
        self.run_and_wait()
        self.assertTrue((self.td / "a_reordered.pdf").exists())

        self._tools("Compress PDF")
        self.app.comp_var.set("Light (lossless)")
        self.run_and_wait()
        self.assertEqual(self.app.status.get(a), "ok")

    def test_bad_page_list_is_caught_before_running(self):
        a = self.td / "a.pdf"
        make_pdf(a, 3, "A")
        self._tools("Delete pages")
        self.app._add([a])
        self.app.pages_entry.delete(0, "end")
        self.app.pages_entry.insert(0, "abc")
        self.app.start()
        self.assertFalse(self.app.busy)
        self.assertEqual(self.shown[-1][0], "showerror")

    def test_password_prompt_flow(self):
        a = self.td / "a.pdf"
        make_pdf(a, 2, "A")
        locked = self.td / "locked.pdf"
        d = P.fitz.open(str(a))
        d.save(str(locked), encryption=P.fitz.PDF_ENCRYPT_AES_256, user_pw="pw", owner_pw="pw")
        d.close()

        class FakeDialog:
            def __init__(self, parent, name, attempt):
                self.result = "pw"

        A.PasswordDialog = FakeDialog
        self.app.wait_window = lambda w: None
        self._tools("Remove PDF password")
        self.app._add([locked])
        self.run_and_wait()
        self.assertTrue((self.td / "locked_unlocked.pdf").exists())

    def test_cannot_switch_mode_while_running(self):
        self.app.busy = True
        self.app._on_mode("PDF tools")
        self.assertEqual(self.app.mode, "Convert")
        self.assertEqual(self.app.mode_var.get(), "Convert")
        self.app.busy = False

    def test_settings_are_saved_and_restored(self):
        self._tools("Compress PDF")
        self.app._save()
        self.app.destroy()
        self.app = A.App()
        self.app.update()
        self.assertEqual(self.app.mode, "PDF tools")
        self.assertEqual(self.app.tool_var.get(), "Compress PDF")


if __name__ == "__main__":
    unittest.main()
