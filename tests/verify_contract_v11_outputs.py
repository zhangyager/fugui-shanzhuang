from __future__ import annotations

import re
import unittest
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from pypdf import PdfReader
from reportlab.lib.pagesizes import A1, A4, landscape


ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "output" / "contract-v11"
TMP = ROOT / "tmp" / "contract-v11"
DOCX = OUT / "围栏工程施工合同1.1正式版.docx"
PDF = OUT / "围栏工程施工合同1.1正式版.pdf"
DOCX_REVIEW_PDF = TMP / "围栏工程施工合同1.1_DOCX审阅版.pdf"
BODY_PDF = TMP / "围栏工程施工合同1.1正文.pdf"
DRAWINGS_PDF = OUT / "围栏工程合同施工图1.1.pdf"


def extract_pdf(path: Path) -> str:
    return "\n".join(page.extract_text() or "" for page in PdfReader(path).pages)


class ContractV11OutputVerification(unittest.TestCase):
    def test_formal_docx_package_and_sections(self) -> None:
        self.assertTrue(DOCX.exists(), DOCX)
        self.assertGreater(DOCX.stat().st_size, 1_000_000)
        doc = Document(DOCX)
        self.assertEqual(len(doc.sections), 4)
        self.assertEqual(
            [(round(s.page_width.mm), round(s.page_height.mm)) for s in doc.sections],
            [(210, 297), (420, 297), (420, 297), (420, 297)],
        )
        with ZipFile(DOCX) as package:
            names = package.namelist()
            media = [name for name in names if name.startswith("word/media/")]
            xml = "\n".join(
                package.read(name).decode("utf-8", errors="ignore")
                for name in names
                if name.endswith(".xml")
            )
        self.assertEqual(len(media), 3)
        self.assertNotIn("word/comments.xml", names)
        self.assertIsNone(re.search(r"<w:(?:ins|del)(?:\s|>)", xml))

    def test_word_render_has_a4_body_and_one_a3_page_per_drawing(self) -> None:
        body = PdfReader(BODY_PDF)
        review = PdfReader(DOCX_REVIEW_PDF)
        self.assertGreaterEqual(len(body.pages), 20)
        self.assertEqual(len(review.pages), len(body.pages) + 3)
        a4w, a4h = A4
        a3w, a3h = 1190.55, 841.89
        for page in review.pages[: len(body.pages)]:
            self.assertLess(abs(float(page.mediabox.width) - a4w), 2)
            self.assertLess(abs(float(page.mediabox.height) - a4h), 2)
        for page in review.pages[-3:]:
            self.assertLess(abs(float(page.mediabox.width) - a3w), 2)
            self.assertLess(abs(float(page.mediabox.height) - a3h), 2)

    def test_formal_pdf_has_a4_body_and_three_true_a1_drawings(self) -> None:
        self.assertTrue(PDF.exists(), PDF)
        self.assertGreater(PDF.stat().st_size, 500_000)
        body = PdfReader(BODY_PDF)
        formal = PdfReader(PDF)
        self.assertEqual(len(formal.pages), len(body.pages) + 3)
        a4w, a4h = A4
        a1w, a1h = landscape(A1)
        for page in formal.pages[: len(body.pages)]:
            self.assertLess(abs(float(page.mediabox.width) - a4w), 2)
            self.assertLess(abs(float(page.mediabox.height) - a4h), 2)
        for page in formal.pages[-3:]:
            self.assertLess(abs(float(page.mediabox.width) - a1w), 2)
            self.assertLess(abs(float(page.mediabox.height) - a1h), 2)

    def test_final_pdf_facts_and_drawing_identifiers(self) -> None:
        text = extract_pdf(PDF)
        compact = "".join(text.split())
        for token in [
            "围栏工程施工合同",
            "1.1正式版",
            "甲方为自然人",
            "294,523.16元",
            "888.00米",
            "331.67元/米",
            "质量保证金3%",
            "Q355E",
            "−40℃至+43℃",
            "J-01",
            "J-02",
            "J-03",
            "合同施工图",
            "供施工使用",
        ]:
            self.assertIn("".join(token.split()), compact)
        for forbidden in [
            "V0.",
            "V1.0",
            "报审版",
            "非施工版",
            "原始版本",
            "历史版本",
            "修订版",
            "与其他版本比较",
            "-45℃",
            "−45℃",
            "-42℃",
            "−42℃",
            "�",
        ]:
            self.assertNotIn(forbidden, text)

    def test_each_contract_article_restarts_numbering_at_one(self) -> None:
        text = extract_pdf(PDF)
        headings = [
            "第一条 工程概况、承包范围和合同文件",
            "第二条 合同价款、含税口径与结算",
            "第三条 付款方式、履约担保和质量保证金",
            "第四条 工期、开工条件和停工处理",
            "第五条 材料、低温性能、结构安全和耐久性",
            "第六条 施工组织、安全文明施工和现场保护",
            "第七条 材料进场、封样、检验和隐蔽验收",
            "第八条 竣工验收、结算和资料移交",
            "第九条 质量责任、保修和维护",
            "第十条 甲乙双方权利义务",
            "第十一条 变更、签证和现场条件变化",
            "第十二条 暂停、解除和退场结算",
            "第十三条 违约责任",
            "第十四条 不可抗力",
            "第十五条 通知和争议解决",
            "第十六条 合同生效、份数和签署",
        ]
        for heading in headings:
            with self.subTest(heading=heading):
                match = re.search(
                    re.escape(heading) + r"\s+1\.",
                    text,
                )
                self.assertIsNotNone(match, heading)

    def test_rendered_page_sets_are_complete(self) -> None:
        expected = len(PdfReader(PDF).pages)
        for folder in [TMP / "render" / "docx", TMP / "render" / "formal-pdf"]:
            pages = sorted(folder.glob("page-*.png"))
            self.assertEqual(len(pages), expected)
            for page in pages:
                self.assertGreater(page.stat().st_size, 10_000)


if __name__ == "__main__":
    unittest.main()
