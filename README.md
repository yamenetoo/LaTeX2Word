<div align="center">

# LaTeX2Word

### Editable Word documents from scientific LaTeX projects

**LaTeX · DOCX · OMML mathematics · XePersian · RTL/LTR · Academic theses**

[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![Pandoc](https://img.shields.io/badge/Pandoc-3.x-111111)](https://pandoc.org/)
[![Word](https://img.shields.io/badge/Output-DOCX-185ABD)](https://www.microsoft.com/microsoft-365/word)
[![RTL](https://img.shields.io/badge/RTL-Persian%20%2F%20Arabic-16834B)](#features)

[Quick start](#quick-start) · [How it works](#how-it-works) · [Examples](#examples) · [Validation](#validation) · [Troubleshooting](#troubleshooting) · [فارسی](#راهنمای-فارسی) · [العربية](#الدليل-العربي)

</div>

## Overview

LaTeX2Word is a local Python toolkit for reconstructing editable academic Word documents from LaTeX source projects and their corresponding compiled PDFs. It was designed around a demanding Persian mathematical thesis using the Shahid Bahonar University of Kerman (SBUK) template.

Converting a thesis is more than exporting its text: equations, tables, two-way writing direction, references, headers, footers, front matter and figures need different handling. LaTeX2Word combines source-aware processing, Pandoc-generated Office Open XML, Word-specific layout rules and images extracted from the compiled PDF.

**Two modes serve two distinct needs.**

| Editable reconstruction | Visual facsimile |
|---|---|
| Inputs: main TeX project + matching PDF | Input: compiled PDF |
| Output: DOCX containing editable text, tables and converted math | Output: DOCX with one rendered image per PDF page |
| Intended for editing, academic formatting and text-based similarity checking | Intended for visual review and layout comparison |
| Designed to approximate the university template | Designed to retain page appearance |
| Page count can change | One image for each original page |
| Figures and signatures are embedded images | Page text and formulas are not editable |

> The editable mode is **not** a pixel-perfect reconstruction; the visual mode is **not** a text-based submission. The project is tailored to the SBUK template, rather than a universal TeX interpreter. Always review the resulting document.

## Features

| Capability | Implementation / status |
|---|---|
| Recursive LaTeX project inputs | Expands braced `\input` and `\include` commands |
| Editable Word formulas | Pandoc's LaTeX reader and DOCX writer output native OMML |
| Editable tables | Native Word tables; common scale/resize wrappers are stripped |
| Persian and Arabic-style RTL | Paragraph and run direction using Unicode bidirectional properties and Word XML |
| Mixed RTL/LTR content | Latin text remains LTR; review complex mixed-direction expressions |
| Printed illustrations, TikZ and plots | Extracts original images from corresponding PDF figure locations; caption text remains editable |
| Figure mapping | Checks source figure count against PDF hyperref destinations |
| Mathematical notation | Preserves selected source macro definitions; checks conversion warnings |
| Chapters and numbered formulas | Source-aware numbering and reference repair |
| Citations and references | Converts authored bibliography entries; optional experimental BibTeX/citeproc |
| University thesis front matter | SBUK-specific cover, chapter divisions, margins, signature table and preliminary pages |
| Contents and page numbers | Native Word TOC and PAGE fields for recognized SBUK layout |
| Fonts and A4 layout | Configurable complex-script font, Times New Roman for Latin, A4 with 3 cm margins |
| PDF-to-DOCX appearance-only mode | Separate page-image converter |
| Local conversion | No external online conversion service used by the scripts |

## Quick start

### 1. Prerequisites

- **Python 3.10+**: [python.org/downloads](https://www.python.org/downloads/)
- **Pandoc 3.x**, installed on your PATH: [pandoc.org/installing](https://pandoc.org/installing.html)
- A complete trusted LaTeX source project, with UTF-8 encoded text, all included files and graphics.
- A compiled PDF from the **same version** of the source project. The SBUK template uses hyperref figure destinations required for mapping the illustrations.
- Optional: a local XeLaTeX and latexmk installation (e.g. TeX Live or MiKTeX) if you want to compile the source in the conversion command.
- Install the licensed fonts used by your project. The defaults are HM XZar (Persian), IranNastaliq (some preliminary pages), and Times New Roman (Latin). No proprietary fonts are distributed.

Verify the environment:

```powershell
py --version
pandoc --version
```

### 2. Get the code

```bash
git clone https://github.com/yamenetoo/LaTeX2Word.git
cd LaTeX2Word
```

Alternatively, select **Code → Download ZIP** in this repository, extract it, and open the extracted folder.

### 3. Run in two commands

**Windows PowerShell**:

```powershell
py -m pip install -r requirements.txt
py convert.py "C:\thesis\main_fa.tex" --pdf "C:\thesis\main_fa.pdf" -o "C:\thesis\Thesis_Editable.docx"
```

**Linux / macOS**:

```bash
python3 -m pip install -r requirements.txt
python3 convert.py /path/to/main_fa.tex --pdf /path/to/main_fa.pdf -o Thesis_Editable.docx
```

The project can also be run without cloning via the downloaded ZIP. These are command-line scripts, not a package published to PyPI.

**Windows drag-and-drop:** Drag your main TeX file onto `run_windows.bat`. The corresponding PDF must have the same filename stem and be beside the TeX file.

### 4. Finish in Word

1. Open the generated DOCX using Microsoft Word with the original fonts installed.
2. Select all using **Ctrl+A**, then press **F9** and update the entire table of contents when prompted.
3. Review the formulas, numbered cross-references, captions, table contents, chapter breaks and cover.
4. Save the Word document. If an institution asks for machine-readable text, use the editable output—not the visual facsimile. Acceptance by any particular similarity checking system is not guaranteed by this toolkit.

## How it works

The editable reconstruction uses two complementary sources. The LaTeX files supply document structure, text and mathematics. The compiled PDF supplies rendered graphical elements that Pandoc cannot reproduce with sufficient fidelity.

```mermaid
flowchart TD
    A["Main .tex + included source files"] --> B["Expand source and preserve supported macros"]
    C["Matching compiled PDF"] --> D["Find figure destinations and crop illustrations"]
    B --> E["Normalize LaTeX and repair source numbering"]
    D --> E
    E --> F["Pandoc: LaTeX → DOCX"]
    F --> G["Native Word text, tables, and OMML math"]
    G --> H["Apply fonts, direction, page layout and SBUK rules"]
    H --> I["Insert / repair headings, references, TOC and page fields"]
    I --> J["Editable DOCX"]
    C --> K["Render pages as images"]
    K --> L["Appearance-only DOCX"]
```

### Stage 1 — Resolve source files

Starting with the root document, the converter recursively loads braced include commands. It resolves relative paths against the including document, with a fallback to the project root. Recursive include cycles and missing files generate errors. It extracts the content between the document environment boundaries.

### Stage 2 — Preserve source semantics

The converter retains selected mathematical macro definitions, handles common formatting wrappers, and tracks chapter, section, theorem, equation, figure and table identifiers. It also recovers authored bibliography labels instead of inventing citation metadata. This source normalization is deliberately limited to supported structures.

### Stage 3 — Extract complex visuals from the PDF

For each supported numbered figure environment, PyMuPDF reads the corresponding `figure.caption.*` destination from the compiled PDF. The converter estimates a crop enclosing the rendered artwork and excludes the adjacent caption; a figure-count mismatch causes an explicit error. The artwork becomes an image while the caption and label remain part of the parsed source. Unnumbered chapter-map extraction uses SBUK-specific page geometry.

This avoids drawing complex TikZ plots from scratch, but it does not make their internal components editable.

### Stage 4 — Generate editable Word content

Pandoc parses the normalized LaTeX and writes Office Open XML. For example, the following source:

```latex
\[
\widehat{f}(x)=\frac{1}{nh}\sum_{i=1}^{n}
K\left(\frac{x-X_i}{h}\right)
\]
```

is converted, where supported, into a native Office Math expression rather than a screenshot. In Word, select the formula to edit it using the equation tools. The corresponding LaTeX is also retained in the intermediate prepared source for inspection.

### Stage 5 — Reconstruct document layout

Python-docx post-processing applies A4 layout, 3 cm margins, heading styles, complex-script font attributes, paragraph and run direction, tables and centered illustrations. For recognized SBUK documents, additional rules format the cover, front matter, chapter divider pages, chapter-relative figure captions, footers and TOC fields.

### Stage 6 — Verify the result

The program prints the Pandoc exit status, counts of tables, figures, chapter maps and paragraphs, and reference-repair results. It saves Pandoc diagnostics in the working directory. Successful conversion does not prove that every mathematical symbol or layout detail is semantically identical; inspect your output.

## Examples

### Change output location and Persian font

```bash
python convert.py thesis/main_fa.tex --pdf thesis/main_fa.pdf \
  --font "HM XZar" --work thesis_work -o thesis_editable.docx
```

Use an existing output directory. In Windows PowerShell, put the entire command on one line or use PowerShell's backtick continuation.

### Compile the source first (trusted projects only)

```bash
python convert.py thesis/main_fa.tex --compile -o thesis_editable.docx
```

This invokes latexmk with XeLaTeX, nonstop mode, halt-on-error and shell escape disabled. The compiled PDF must appear beside the main TeX file. If your project requires special compiler options, compile it separately, then pass the resulting PDF explicitly. TeX input can still access local files; never compile an untrusted source on a machine containing confidential data.

### External BibTeX bibliography (experimental)

```bash
python convert.py thesis/main_fa.tex --pdf thesis/main_fa.pdf \
  --bibliography thesis/references.bib --csl thesis/style.csl -o thesis_editable.docx
```

Repeat `--bibliography` for several bibliographies. The validated thesis used an authored `thebibliography`, not external BibTeX. Verify every citation and bibliography output when using this optional path.

### Preserve appearance instead of editability

```bash
python visual.py thesis/main_fa.pdf -o thesis_visual.docx --dpi 144
```

Higher DPI increases detail and file size. The appearance-only mode renders each PDF page into a JPEG and embeds it on a page using the first PDF page's dimensions; mixed-size documents may not retain their physical page sizes. It is not suitable for text extraction or similarity checking.

## Command-line reference

### Editable mode

| Argument | Meaning |
|---|---|
| `source` | Required main LaTeX file. |
| `-o, --output` | Required output DOCX path. |
| `--pdf` | Matching compiled PDF, defaults to the main TeX filename with `.pdf`. |
| `--compile` | Compile the trusted source with latexmk and XeLaTeX. |
| `--bibliography` | Optional, repeatable BibTeX path for Pandoc citeproc. |
| `--csl` | Optional citation style used with external bibliography. |
| `--font` | Complex-script body font name; default HM XZar. |
| `--work` | Intermediate directory; default `conversion_work`. |
| `--help` | Show available arguments. |

### Visual mode

| Argument | Meaning |
|---|---|
| `pdf` | Required PDF input. |
| `-o, --output` | Required output DOCX file. |
| `--dpi` | Raster resolution (default 144). |

## Project structure

```text
LaTeX2Word/
├── convert.py           # Core source, PDF and DOCX pipeline
├── layout.py            # Word styles, fields and SBUK page layout
├── numbering.py         # Source numbering
├── refs.py              # Residual label/reference repair
├── visual.py            # Appearance-only PDF facsimile
├── run_windows.bat      # Windows drag-and-drop launcher
├── requirements.txt     # Python dependencies
└── tests/
    └── test_smoke.py     # Synthetic tests without private user data
```

A typical working directory:

```text
conversion_work/
├── prepared.tex         # Normalized intermediate LaTeX
├── pandoc.log           # Pandoc diagnostics
└── assets/              # Extracted and converted graphical assets
```

The original sources, generated DOCX files and working directory can contain confidential material. Keep them out of public repositories.

## Validation

### Real-document case study

The initial implementation was evaluated on a multi-chapter Persian mathematical thesis. The final reconstructed document was inspected using LibreOffice and OOXML structure checks:

| Measurement | Observed |
|---|---:|
| Original PDF pages | 195 |
| Rendered editable DOCX pages | 203 |
| Native OMML math elements | 4,920 |
| Native Word tables | 32 |
| Numbered figures reconstructed | 53 |
| Embedded visual elements (including logos, maps and signature images) | 62 |
| Authored references | 123 |

The appearance-only DOCX rendered to 195 pages. These are **case-study observations**, not general accuracy or performance guarantees. Some final formatting and TOC cache adjustments were made to that particular deliverable during inspection; this repository contains the reusable converter, not the private thesis or its output. The original fonts and Microsoft Word rendering were not available during the case study. Manual equation-by-equation verification and institutional acceptance testing remain necessary.

### Reproduce the synthetic smoke tests

Install the dependencies and Pandoc, then run:

```bash
python -m unittest discover -s tests -v
```

The tests cover brace/include processing, a minimal Persian document with native math and tables, and two-page visual embedding. The editable smoke test uses a geometry-only test PDF because its input has no figures. These tests are small structural checks, not a full thesis-validation suite.

## Troubleshooting

| Problem | What to check |
|---|---|
| Python or Pandoc not found | Install the missing application, reopen the terminal and run its version command. |
| Missing included file | Extract the whole project; ensure the main TeX contains the actual document, not the template demonstration file. |
| Matching PDF required | Supply `--pdf` or compile the exact same source locally. |
| PDF/source figure mismatch | Regenerate the PDF with hyperref support, confirm it matches the source, and check unsupported figure environments or changed figure order. |
| Caption not identified / bad figure crop | Inspect extracted crops. This template-specific heuristic assumes SBUK geometry and supported captions; adaptation may be required. |
| Persian fonts look different | Install the original licensed fonts or choose an installed font with `--font`. |
| References or equations differ | Examine `conversion_work/pandoc.log`, inspect `prepared.tex`, and review the original LaTeX definitions. |
| Table is too wide | Resize Word table columns and verify numeric values; complex nested tables may need adjustment. |
| TOC missing or page numbers wrong | For the recognized SBUK layout, update the entire TOC with Ctrl+A / F9 after fonts and layout changes. |
| Large visual DOCX | Reduce `--dpi`. Use the editable mode for text-based submission. |

## Limitations and roadmap

Current limitations:

- This is a new, template-oriented toolkit; arbitrary LaTeX classes, custom environments, complex package macros and non-SBUK cover pages are not universally supported.
- The figure-crop heuristic applies to matching numbered PDF destinations, captions and PDF geometry; unusual floats or missing destinations require adaptation.
- Not every TeX command has a corresponding native Word representation. Complex mathematics and tables need manual review.
- Images, signatures, plots and TikZ artwork are embedded as images, not fully editable drawing objects.
- The editable version may paginate differently because TeX and Word use different layout engines, fonts and paragraph metrics.
- External BibTeX handling is experimental. Microsoft Word rendering, typography and acceptance by similarity-checking platforms must be verified by the user.
- Scripts are intended for trusted local input, not a server handling untrusted uploads. TeX execution is opt-in.

Planned directions include configurable template profiles, more robust figure mapping, better generalized bidirectional-text support, automated formula/reference checks and broader document validation. These are proposed improvements, not features already delivered.

## راهنمای فارسی

این ابزار برای تبدیل پروژهٔ لاتک به فایل Word قابل ویرایش، به‌ویژه پایان‌نامه‌های فارسی قالب دانشگاه شهید باهنر کرمان، طراحی شده است. فایل اصلی `main_fa.tex` و PDF تولیدشده از همان منبع را آماده کنید.

```powershell
py -m pip install -r requirements.txt
py convert.py main_fa.tex --pdf main_fa.pdf -o thesis.docx
```

متن، جدول‌ها و معادلات تبدیل‌شده قابل ویرایش هستند؛ شکل‌ها و امضاها به‌صورت تصویر درج می‌شوند. پس از نصب فونت‌های اصلی، فهرست را در Word با Ctrl+A و F9 به‌روز کنید. فایل خروجی ممکن است از نظر صفحه‌بندی کاملاً یکسان با PDF نباشد. برای همانندجویی از نسخهٔ قابل ویرایش استفاده کنید، نه نسخه‌ای که صفحات آن تصویر هستند.

## الدليل العربي

الحزمة مخصصة لتحويل مشاريع LaTeX العلمية إلى Word، مع اهتمام خاص بالرسائل الجامعية الفارسية ودعم اتجاه الكتابة من اليمين إلى اليسار.

```powershell
py -m pip install -r requirements.txt
py convert.py main_fa.tex --pdf main_fa.pdf -o thesis.docx
```

يجب استخدام ملف PDF الناتج من المصدر نفسه. تنتج الحزمة نصوصًا وجداول ومعادلات Word أصلية عندما يدعمها محرك التحويل، بينما تستخرج الرسوم المعقدة من PDF. حدّث الفهرس في Word باستخدام Ctrl+A ثم F9، وراجع المعادلات والتنسيق والمراجع قبل إرسال الرسالة. النسخة المرئية ليست مناسبة لفحص التشابه النصي.

## Contributing

Issues and constructive improvements are welcome. When reporting a problem, include the Python and Pandoc versions, your operating system, a minimal **non-confidential** LaTeX example, the conversion command and relevant diagnostics. Avoid posting unpublished theses, signatures, private images or credentials.

Related repository: [JAMSML manuscript templates](https://github.com/yamenetoo/jamsml-templates).

If this toolkit helps with your academic workflow, consider starring the repository.

