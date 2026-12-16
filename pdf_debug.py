"""Show how a statement PDF is laid out, with every digit replaced by 9, so it is safe to share.

Usage:  python pdf_debug.py "your statement.pdf"
It prints each line with the left-to-right position of every word (x) and hides all numbers.
Letters are kept so I can see the column headings. Add --mask-words to hide those too.
"""
import re
import sys

sys.path.insert(0, ".")
from tools import pdfstatement  # noqa: E402


def mask(text, keep_words):
    text = re.sub(r"\d", "9", text)
    if not keep_words:
        text = re.sub(r"[A-Za-z]", lambda m: "X" if m.group().isupper() else "x", text)
    return text


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    keep = "--mask-words" not in sys.argv
    if not args:
        sys.exit(__doc__)
    with pdfstatement._open(args[0]) as pdf:
        for n, page in enumerate(pdf.pages, 1):
            print(f"=== page {n} ===")
            for line in pdfstatement._lines(page.extract_words(x_tolerance=1.5, y_tolerance=2))[:70]:
                hdr = "HEADER " if pdfstatement._find_header(line) else "       "
                cells = " | ".join(f"{int(w['x0'])}:{mask(w['text'], keep)}" for w in line["words"])
                print(hdr + cells)


main()
