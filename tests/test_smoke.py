"""Small, synthetic regression cases; no real thesis or proprietary fonts required."""
import pathlib
import shutil
import subprocess
import sys
import tempfile
import unittest

import fitz
from docx import Document

ROOT = pathlib.Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from convert import braces, expand


class ConverterSmokeTests(unittest.TestCase):
    def test_brace_parser_and_include_expansion(self):
        self.assertEqual(braces("{a{b}c}", 0), ("a{b}c", 7))
        with tempfile.TemporaryDirectory() as tmp:
            p = pathlib.Path(tmp)
            (p / "main.tex").write_text(r"\input{chapter}", encoding="utf-8")
            (p / "chapter.tex").write_text("متن نمونه", encoding="utf-8")
            self.assertIn("متن نمونه", expand(p / "main.tex", p))

    @unittest.skipUnless(shutil.which("pandoc"), "Pandoc is required")
    def test_editable_conversion(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = pathlib.Path(tmp)
            source = p / "main.tex"
            source.write_text(r"""\documentclass{report}
\begin{document}
\chapter{نمونه}
این یک متن فارسی برای آزمایش تبدیل است.
\input{math}
\begin{tabular}{cc}
A & B \\
1 & 2 \\
\end{tabular}
\end{document}
""", encoding="utf-8")
            (p / "math.tex").write_text(r"\[\frac{x^2}{1+x}=y\]", encoding="utf-8")
            # No figures: a geometry-only test PDF suffices for this synthetic case.
            with fitz.open() as pdf:
                pdf.new_page(width=595, height=842)
                pdf.save(p / "main.pdf")
            out = p / "editable.docx"
            subprocess.run([sys.executable, str(ROOT / "convert.py"), str(source),
                            "--pdf", str(p / "main.pdf"), "-o", str(out),
                            "--work", str(p / "work")], check=True)
            doc = Document(out)
            self.assertIn("نمونه", "\n".join(x.text for x in doc.paragraphs))
            self.assertTrue(doc.element.xpath(".//m:oMath"))
            self.assertTrue(doc.tables)
            self.assertTrue(doc.element.xpath(".//w:bidi"))
            self.assertTrue((p / "work" / "pandoc.log").exists())

    def test_visual_copy(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = pathlib.Path(tmp)
            with fitz.open() as pdf:
                for i in range(2):
                    page = pdf.new_page(width=595, height=842)
                    page.insert_text((72, 72), f"Test page {i + 1}")
                pdf.save(p / "two.pdf")
            subprocess.run([sys.executable, str(ROOT / "visual.py"), str(p / "two.pdf"),
                            "-o", str(p / "visual.docx"), "--dpi", "72"], check=True)
            doc = Document(p / "visual.docx")
            self.assertEqual(len(doc.inline_shapes), 2)
            self.assertFalse(any(x.text.strip() for x in doc.paragraphs))


if __name__ == "__main__":
    unittest.main()
