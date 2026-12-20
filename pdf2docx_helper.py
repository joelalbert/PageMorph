"""
Tiny command-line wrapper around pdf2docx, built into pdf2docx-helper.exe by the GitHub workflow.
PageMorph.exe runs it for PDF -> Word.   Usage: pdf2docx-helper.exe input.pdf output.docx
It prints "PROGRESS 0.37" lines so PageMorph can drive its progress bar.
"""
import logging
import multiprocessing
import re
import sys


def main() -> int:
    if len(sys.argv) < 3:
        print("usage: pdf2docx-helper input.pdf output.docx", file=sys.stderr)
        return 2
    src, dst = sys.argv[1], sys.argv[2]

    from pdf2docx import Converter

    pat = re.compile(r"\((\d+)/(\d+)\)\s+Page")  # pdf2docx logs "(3/20) Page 3" for every page
    seen = [0]

    class Hook(logging.Handler):
        def emit(self, record):
            m = pat.search(record.getMessage())
            if m:
                seen[0] += 1  # every page is logged twice: parsing, then writing
                print(f"PROGRESS {min(0.98, seen[0] / (2 * int(m.group(2)))):.4f}", flush=True)

    root = logging.getLogger()
    root.addHandler(Hook())
    if root.level == logging.NOTSET or root.level > logging.INFO:
        root.setLevel(logging.INFO)

    cv = Converter(src)
    try:
        cv.convert(dst)
    finally:
        cv.close()
    print("PROGRESS 1.0", flush=True)
    return 0


if __name__ == "__main__":
    multiprocessing.freeze_support()
    try:
        sys.exit(main())
    except Exception as e:  # report the problem to PageMorph instead of a traceback window
        print(f"{type(e).__name__}: {e}", file=sys.stderr)
        sys.exit(1)
