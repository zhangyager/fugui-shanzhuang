from __future__ import annotations

import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from docx import Document

from scripts import build_contract_v11_release as release


ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "围栏工程" / "围栏工程施工合同1.1.md"
DRAWING_DIR = ROOT / "tmp" / "contract-v11" / "drawings"


def package_text(path: Path) -> str:
    with ZipFile(path) as package:
        xml_parts = [
            package.read(name).decode("utf-8", errors="ignore")
            for name in package.namelist()
            if name.endswith(".xml")
        ]
    return "\n".join(xml_parts)


class BuildContractV11ReleaseTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.text = SOURCE.read_text(encoding="utf-8")

    def test_source_gate_and_approved_facts(self) -> None:
        facts = release.validate_contract_text(self.text)
        self.assertEqual(facts["base_price"], "294,523.16元")
        self.assertEqual(facts["length"], "888.00米")
        self.assertEqual(facts["temperature"], "−40℃至+43℃")
        self.assertEqual(facts["steel"], "Q355E")
        with self.assertRaises(ValueError):
            release.validate_contract_text(self.text + "\n擅自增加内容")

    def test_full_docx_has_a4_body_and_three_a3_drawing_sections(self) -> None:
        with TemporaryDirectory() as temp_dir:
            output = Path(temp_dir) / "围栏工程施工合同1.1正式版.docx"
            release.build_docx(self.text, output, include_drawings=True)
            doc = Document(output)

            self.assertEqual(len(doc.sections), 4)
            self.assertEqual(
                [(round(s.page_width.mm), round(s.page_height.mm)) for s in doc.sections],
                [(210, 297), (420, 297), (420, 297), (420, 297)],
            )
            for section in doc.sections[1:]:
                self.assertEqual(round(section.left_margin.mm), 10)
                self.assertEqual(round(section.right_margin.mm), 10)

            text = "\n".join(p.text for p in doc.paragraphs)
            for token in [
                "围栏工程施工合同",
                "1.1正式版",
                "甲方为自然人",
                "294,523.16元",
                "888.00米",
                "Q355E",
                "−40℃至+43℃",
                "质量保证金3%",
                "原图A1，本页按比例缩印；施工尺寸以标注数值为准。",
            ]:
                self.assertIn(token, text)
            self.assertGreaterEqual(len(doc.tables), 8)

            with ZipFile(output) as package:
                media = [name for name in package.namelist() if name.startswith("word/media/")]
                numbering_xml = package.read("word/numbering.xml").decode("utf-8")
            self.assertEqual(len(media), 3)
            self.assertGreaterEqual(numbering_xml.count("w:startOverride"), 48)

    def test_body_only_docx_has_no_drawing_media(self) -> None:
        with TemporaryDirectory() as temp_dir:
            output = Path(temp_dir) / "body-only.docx"
            release.build_docx(self.text, output, include_drawings=False)
            doc = Document(output)
            self.assertEqual(len(doc.sections), 1)
            with ZipFile(output) as package:
                media = [name for name in package.namelist() if name.startswith("word/media/")]
            self.assertEqual(media, [])

    def test_docx_package_has_no_prior_version_or_review_residue(self) -> None:
        with TemporaryDirectory() as temp_dir:
            output = Path(temp_dir) / "contract.docx"
            release.build_docx(self.text, output, include_drawings=True)
            xml = package_text(output)
            for forbidden in [
                "V0.",
                "V1.0",
                "报审",
                "非施工",
                "原始版本",
                "历史版本",
                "修订版",
                "-45℃",
                "−45℃",
                "-42℃",
                "−42℃",
                "<w:ins ",
                "<w:del ",
                "comments.xml",
            ]:
                self.assertNotIn(forbidden, xml)

    def test_required_drawing_previews_are_available(self) -> None:
        for page_no in range(1, 4):
            path = DRAWING_DIR / f"J-{page_no:02d}.png"
            self.assertTrue(path.exists(), path)
            self.assertGreater(path.stat().st_size, 50_000)


if __name__ == "__main__":
    unittest.main()
