# Contract V1.1 Support Documents Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Generate verified DOCX and PDF editions of the V1.1 contractor summary and performance/preconstruction confirmation checklist.

**Architecture:** A deterministic Python builder reads the two approved Markdown sources, validates contract anchors, converts Markdown blocks into native Word structures through the repository's existing document-layout primitives, and applies a compact A4 engineering-document override. The packaged DOCX renderer produces both page PNGs for visual QA and matching PDFs; a dedicated audit verifies content, package structure, page geometry, searchable text, and absence of superseded terminology.

**Tech Stack:** Bundled Python 3, python-docx, existing `scripts/build_contract_v10_release.py` layout primitives, LibreOffice through the packaged `render_docx.py`, pypdf, pdfplumber, Pillow, unittest.

## Global Constraints

- Preserve both Markdown sources byte-for-byte.
- Produce exactly four final artifacts under `output/contract-v11/support-docs/`.
- Use A4 portrait pages, Song typeface for body text, Hei typeface for headings, native Word tables, repeated header rows, automatic row height, page numbers, and no separate cover page.
- Keep DOCX and PDF content aligned by exporting each PDF from its corresponding final DOCX.
- Reject `V1.0`, `V0.`, `报审图`, `非施工版`, `转施工版`, `−45℃`, `-45℃`, `−42℃`, and `-42℃` in final text.
- Preserve `294,523.16`, `331.67`, `−40℃至+43℃`, `Q355E`, `路径A`, `路径B`, `J-01`, `J-02`, `J-03`, `3%`, `2%`, and `1%` anchors.
- Use only the bundled workspace Python and document dependencies.
- Render and inspect every DOCX and PDF page before delivery.

---

### Task 1: Add source and builder contract tests

**Files:**
- Create: `tests/test_contract_v11_support_docs.py`
- Consume: `围栏工程/围栏施工合同V1.1乙方核心内容摘要.md`
- Consume: `围栏工程/围栏施工合同V1.1履约及施工前甲乙双方确认清单.md`

**Interfaces:**
- Consumes: approved UTF-8 Markdown sources.
- Produces: executable expectations for `scripts.build_contract_v11_support_docs.build_all()`, `OUTPUTS`, and `validate_source()`.

- [ ] **Step 1: Write the failing test**

```python
from __future__ import annotations

import unittest
from pathlib import Path

from scripts import build_contract_v11_support_docs as builder


ROOT = Path(__file__).resolve().parents[1]


class ContractV11SupportDocsTests(unittest.TestCase):
    def test_sources_are_approved_and_outputs_are_stable(self) -> None:
        self.assertEqual(len(builder.DOCUMENTS), 2)
        self.assertEqual(len(builder.OUTPUTS), 4)
        for spec in builder.DOCUMENTS:
            text = spec.source.read_text(encoding="utf-8")
            builder.validate_source(spec, text)
            self.assertIn("V1.1", text.splitlines()[0])

    def test_build_all_creates_native_docx_files(self) -> None:
        outputs = builder.build_all(build_pdf=False)
        for path in outputs:
            if path.suffix == ".docx":
                self.assertTrue(path.exists())
                self.assertGreater(path.stat().st_size, 25_000)


if __name__ == "__main__":
    unittest.main()
```

- [ ] **Step 2: Run the test to verify it fails**

Run:

```powershell
& 'C:\Users\ThinkPad\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -m unittest tests.test_contract_v11_support_docs -v
```

Expected: FAIL with `ImportError: cannot import name 'build_contract_v11_support_docs'`.

- [ ] **Step 3: Commit the failing test**

```powershell
git add tests/test_contract_v11_support_docs.py
git commit -m "test: define v1.1 support document outputs"
```

---

### Task 2: Implement the deterministic DOCX builder

**Files:**
- Create: `scripts/build_contract_v11_support_docs.py`
- Reuse: `scripts/build_contract_v10_release.py`
- Generate: `output/contract-v11/support-docs/*.docx`

**Interfaces:**
- Produces: `DocumentSpec`, `DOCUMENTS`, `OUTPUTS`, `validate_source(spec, text)`, `build_docx(spec)`, and `build_all(build_pdf=False)`.
- Consumes: `layout.build_docx(text, output)` and the layout module's preset dictionary.

- [ ] **Step 1: Implement the builder**

```python
from __future__ import annotations

import argparse
import re
from dataclasses import dataclass
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

from scripts import build_contract_v10_release as layout


ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "output" / "contract-v11" / "support-docs"


@dataclass(frozen=True)
class DocumentSpec:
    source: Path
    stem: str
    running_header: str
    minimum_tables: int
    minimum_headings: int

    @property
    def docx(self) -> Path:
        return OUT / f"{self.stem}.docx"

    @property
    def pdf(self) -> Path:
        return OUT / f"{self.stem}.pdf"


DOCUMENTS = (
    DocumentSpec(
        ROOT / "围栏工程" / "围栏施工合同V1.1乙方核心内容摘要.md",
        "围栏施工合同V1.1乙方核心内容摘要",
        "围栏施工合同1.1｜乙方核心内容摘要",
        1,
        8,
    ),
    DocumentSpec(
        ROOT / "围栏工程" / "围栏施工合同V1.1履约及施工前甲乙双方确认清单.md",
        "围栏施工合同V1.1履约及施工前甲乙双方确认清单",
        "围栏施工合同1.1｜履约确认清单",
        8,
        7,
    ),
)
OUTPUTS = tuple(path for spec in DOCUMENTS for path in (spec.docx, spec.pdf))
REQUIRED = (
    "294,523.16", "331.67", "−40℃至+43℃", "Q355E",
    "路径A", "路径B", "J-01", "J-02", "J-03", "3%", "2%", "1%",
)
FORBIDDEN = (
    "V1.0", "V0.", "报审图", "非施工版", "转施工版",
    "−45℃", "-45℃", "−42℃", "-42℃",
)


def validate_source(spec: DocumentSpec, text: str) -> None:
    if not text.startswith("# 围栏施工合同 V1.1"):
        raise ValueError(f"标题不符合1.1要求：{spec.source}")
    missing = [token for token in REQUIRED if token not in text]
    if missing:
        raise ValueError(f"缺少关键合同口径：{missing}")
    residue = [token for token in FORBIDDEN if token in text]
    if residue:
        raise ValueError(f"发现旧版口径：{residue}")


def _configure_layout() -> None:
    layout.STYLE["preset"] = "compact_reference_guide"
    layout.STYLE["override"] = "cn_engineering_a4_support_docs"
    layout.STYLE["header_template"] = "memo_masthead"
    layout.STYLE["page_mm"] = (210, 297)
    layout.STYLE["margins_mm"] = (18, 18, 18, 18)
    layout.STYLE["header_footer_mm"] = 10
    layout.STYLE["body"].update(
        {"font": "宋体", "size_pt": 10.5, "after_pt": 6, "line": 1.25}
    )
    layout.STYLE["title"].update(
        {"font": "黑体", "size_pt": 21, "after_pt": 10}
    )
    layout.STYLE["h1"].update(
        {"font": "黑体", "size_pt": 15, "before_pt": 14, "after_pt": 8}
    )
    layout.STYLE["h2"].update(
        {"font": "黑体", "size_pt": 12.5, "before_pt": 11, "after_pt": 6}
    )
    layout.STYLE["h3"].update(
        {"font": "黑体", "size_pt": 11, "before_pt": 8, "after_pt": 4}
    )
    layout.STYLE["table"].update(
        {"font": "宋体", "size_pt": 8.5, "header_fill": "E8EEF5", "indent_dxa": 120}
    )


def _clean_markdown_for_word(text: str) -> str:
    return "\n".join(
        line[2:] if line.startswith("> ") else line
        for line in text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    )


def _set_run_font(run, name: str, size: float, color: str = "000000", bold=None) -> None:
    run.font.name = name
    run.font.size = Pt(size)
    run.font.color.rgb = RGBColor.from_string(color)
    if bold is not None:
        run.bold = bold
    fonts = run._element.get_or_add_rPr().get_or_add_rFonts()
    for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
        fonts.set(qn(f"w:{attr}"), name)


def _prevent_row_split(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    if tr_pr.find(qn("w:cantSplit")) is None:
        tr_pr.append(OxmlElement("w:cantSplit"))


def _postprocess(spec: DocumentSpec) -> None:
    doc = Document(spec.docx)
    doc.core_properties.title = spec.stem
    doc.core_properties.subject = "围栏施工合同1.1配套履约资料"
    doc.core_properties.author = ""
    doc.core_properties.last_modified_by = ""
    doc.core_properties.comments = ""
    doc.core_properties.keywords = ""

    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Mm(18)
    section.bottom_margin = Mm(18)
    section.left_margin = Mm(18)
    section.right_margin = Mm(18)
    section.header_distance = Mm(10)
    section.footer_distance = Mm(10)

    header = section.header.paragraphs[0]
    header.clear()
    header.alignment = WD_ALIGN_PARAGRAPH.CENTER
    header.paragraph_format.space_after = Pt(0)
    _set_run_font(header.add_run(spec.running_header), "宋体", 9, "666666")

    for table in doc.tables:
        for row in table.rows:
            _prevent_row_split(row)
        for cell in table.rows[0].cells:
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.keep_with_next = True

    if len(doc.paragraphs) >= 6:
        for paragraph in doc.paragraphs[-6:]:
            if "签" in paragraph.text or "日期" in paragraph.text or "责任方" in paragraph.text:
                paragraph.paragraph_format.keep_together = True
                paragraph.paragraph_format.keep_with_next = True
        doc.paragraphs[-1].paragraph_format.keep_with_next = False
    doc.save(spec.docx)


def _audit_docx(spec: DocumentSpec) -> None:
    doc = Document(spec.docx)
    text = "\n".join(p.text for p in doc.paragraphs)
    text += "\n" + "\n".join(cell.text for table in doc.tables for row in table.rows for cell in row.cells)
    validate_source(spec, text)
    if len(doc.tables) < spec.minimum_tables:
        raise ValueError(f"表格数量不足：{spec.docx}")
    if len([p for p in doc.paragraphs if p.style.name.startswith("Heading")]) < spec.minimum_headings:
        raise ValueError(f"标题数量不足：{spec.docx}")
    with ZipFile(spec.docx) as package:
        names = set(package.namelist())
    if "word/document.xml" not in names or "word/styles.xml" not in names:
        raise ValueError(f"DOCX包不完整：{spec.docx}")


def build_docx(spec: DocumentSpec) -> Path:
    text = spec.source.read_text(encoding="utf-8")
    validate_source(spec, text)
    OUT.mkdir(parents=True, exist_ok=True)
    _configure_layout()
    layout.build_docx(_clean_markdown_for_word(text), spec.docx)
    _postprocess(spec)
    _audit_docx(spec)
    return spec.docx


def build_all(build_pdf: bool = False) -> tuple[Path, ...]:
    if build_pdf:
        raise ValueError("PDF由经过验证的render_docx.py流程生成")
    return tuple(build_docx(spec) for spec in DOCUMENTS)


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.parse_args()
    for path in build_all(build_pdf=False):
        print(path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
```

- [ ] **Step 2: Run the targeted tests**

Run:

```powershell
& 'C:\Users\ThinkPad\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -m unittest tests.test_contract_v11_support_docs -v
```

Expected: two tests PASS and two DOCX files appear under `output/contract-v11/support-docs/`.

- [ ] **Step 3: Inspect source preservation**

Run:

```powershell
git diff --exit-code -- '围栏工程/围栏施工合同V1.1乙方核心内容摘要.md' '围栏工程/围栏施工合同V1.1履约及施工前甲乙双方确认清单.md'
```

Expected: exit code 0 and no output.

- [ ] **Step 4: Commit the builder and DOCX files**

```powershell
git add scripts/build_contract_v11_support_docs.py tests/test_contract_v11_support_docs.py output/contract-v11/support-docs/*.docx
git commit -m "feat: build v1.1 support document docx files"
```

---

### Task 3: Render PDFs and perform structural and visual QA

**Files:**
- Create: `tests/verify_contract_v11_support_docs.py`
- Generate: `output/contract-v11/support-docs/*.pdf`
- Generate temporarily: `tmp/pdfs/contract-v11-support-docs/*`

**Interfaces:**
- Consumes: final DOCX files from Task 2 and packaged `render_docx.py`.
- Produces: PDF files, page PNGs, and a machine-readable PASS/FAIL audit.

- [ ] **Step 1: Render both DOCX files and emit PDFs**

Run:

```powershell
& 'C:\Users\ThinkPad\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' 'C:\Users\ThinkPad\.codex\plugins\cache\openai-primary-runtime\documents\26.715.12143\skills\documents\render_docx.py' 'output\contract-v11\support-docs\围栏施工合同V1.1乙方核心内容摘要.docx' --output_dir 'tmp\pdfs\contract-v11-support-docs\summary-docx' --emit_pdf
& 'C:\Users\ThinkPad\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' 'C:\Users\ThinkPad\.codex\plugins\cache\openai-primary-runtime\documents\26.715.12143\skills\documents\render_docx.py' 'output\contract-v11\support-docs\围栏施工合同V1.1履约及施工前甲乙双方确认清单.docx' --output_dir 'tmp\pdfs\contract-v11-support-docs\checklist-docx' --emit_pdf
```

Expected: one PDF and one PNG per page in each temporary render directory.

- [ ] **Step 2: Copy the emitted PDFs to the stable output names**

```powershell
Copy-Item -LiteralPath 'tmp\pdfs\contract-v11-support-docs\summary-docx\围栏施工合同V1.1乙方核心内容摘要.pdf' -Destination 'output\contract-v11\support-docs\围栏施工合同V1.1乙方核心内容摘要.pdf' -Force
Copy-Item -LiteralPath 'tmp\pdfs\contract-v11-support-docs\checklist-docx\围栏施工合同V1.1履约及施工前甲乙双方确认清单.pdf' -Destination 'output\contract-v11\support-docs\围栏施工合同V1.1履约及施工前甲乙双方确认清单.pdf' -Force
```

Expected: four final artifacts are present in one directory.

- [ ] **Step 3: Add the PDF/DOCX output audit**

```python
from __future__ import annotations

import unittest
from pathlib import Path

from docx import Document
from pypdf import PdfReader

from scripts.build_contract_v11_support_docs import DOCUMENTS, FORBIDDEN, REQUIRED


class ContractV11SupportOutputAudit(unittest.TestCase):
    def test_all_outputs_exist_and_are_nonempty(self) -> None:
        for spec in DOCUMENTS:
            self.assertGreater(spec.docx.stat().st_size, 25_000)
            self.assertGreater(spec.pdf.stat().st_size, 40_000)

    def test_docx_and_pdf_text_preserve_contract_anchors(self) -> None:
        for spec in DOCUMENTS:
            doc = Document(spec.docx)
            docx_text = "\n".join(p.text for p in doc.paragraphs)
            docx_text += "\n" + "\n".join(
                cell.text for table in doc.tables for row in table.rows for cell in row.cells
            )
            reader = PdfReader(spec.pdf)
            pdf_text = "\n".join(page.extract_text() or "" for page in reader.pages)
            for token in REQUIRED:
                self.assertIn(token, docx_text)
                self.assertIn(token, pdf_text)
            for token in FORBIDDEN:
                self.assertNotIn(token, docx_text)
                self.assertNotIn(token, pdf_text)

    def test_pdfs_are_a4_portrait_and_searchable(self) -> None:
        for spec in DOCUMENTS:
            reader = PdfReader(spec.pdf)
            self.assertGreaterEqual(len(reader.pages), 2)
            for page in reader.pages:
                width = float(page.mediabox.width)
                height = float(page.mediabox.height)
                self.assertAlmostEqual(width, 595.28, delta=2)
                self.assertAlmostEqual(height, 841.89, delta=2)
                self.assertGreater(len(page.extract_text() or ""), 30)


if __name__ == "__main__":
    unittest.main()
```

- [ ] **Step 4: Run output audits and all repository tests**

Run:

```powershell
& 'C:\Users\ThinkPad\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -m unittest tests.verify_contract_v11_support_docs -v
& 'C:\Users\ThinkPad\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -m unittest discover -s tests -p 'test_*.py'
```

Expected: support-output audit PASS and all existing tests PASS.

- [ ] **Step 5: Inspect every rendered page**

Open every PNG from the two DOCX render directories and the two final PDF render directories. Confirm no clipped text, overlapping rows, broken characters, header/footer collision, orphaned heading, unusable signature field, or excessive blank area. If a defect is found, update the builder, rebuild both formats, and repeat Steps 1-5.

- [ ] **Step 6: Commit final PDFs and audit**

```powershell
git add tests/verify_contract_v11_support_docs.py output/contract-v11/support-docs/*.pdf
git commit -m "feat: publish verified v1.1 support documents"
```
