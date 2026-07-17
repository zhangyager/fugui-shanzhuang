from __future__ import annotations

import unittest

from docx import Document
from pypdf import PdfReader

from scripts.build_contract_v11_support_docs import DOCUMENTS, FORBIDDEN, REQUIRED


def _docx_text(path) -> str:
    doc = Document(path)
    parts = [paragraph.text for paragraph in doc.paragraphs]
    parts.extend(
        cell.text
        for table in doc.tables
        for row in table.rows
        for cell in row.cells
    )
    return "\n".join(parts)


class ContractV11SupportOutputAudit(unittest.TestCase):
    def test_all_outputs_exist_and_are_nonempty(self) -> None:
        for spec in DOCUMENTS:
            self.assertGreater(spec.docx.stat().st_size, 25_000)
            self.assertGreater(spec.pdf.stat().st_size, 40_000)

    def test_docx_and_pdf_text_preserve_contract_anchors(self) -> None:
        for spec in DOCUMENTS:
            docx_text = _docx_text(spec.docx)
            reader = PdfReader(spec.pdf)
            pdf_text = "\n".join(page.extract_text() or "" for page in reader.pages)
            for token in REQUIRED:
                self.assertIn(token, docx_text)
                self.assertIn(token, pdf_text)
            for token in FORBIDDEN:
                self.assertNotIn(token, docx_text)
                self.assertNotIn(token, pdf_text)
            self.assertNotIn("> 使用对象", pdf_text)
            self.assertNotIn("> 本摘要", pdf_text)
            self.assertNotIn("> 本清单", pdf_text)

    def test_pdfs_are_a4_portrait_and_searchable(self) -> None:
        for spec in DOCUMENTS:
            reader = PdfReader(spec.pdf)
            self.assertGreaterEqual(len(reader.pages), 2)
            for page in reader.pages:
                width = float(page.mediabox.width)
                height = float(page.mediabox.height)
                self.assertAlmostEqual(width, 595.28, delta=2)
                self.assertAlmostEqual(height, 841.89, delta=2)
                self.assertGreater(
                    len(page.extract_text() or ""),
                    100,
                    "不应存在空白页或仅有孤行的稀疏页面",
                )


if __name__ == "__main__":
    unittest.main()
