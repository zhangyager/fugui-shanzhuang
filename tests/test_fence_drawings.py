from __future__ import annotations

import unittest
from pathlib import Path

from pypdf import PdfReader
from reportlab.lib.pagesizes import A1, landscape


ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "output" / "pdf"
COMBINED = OUT / "西戈壁镇围栏三张深化图_报审版.pdf"


def extract(path: Path) -> str:
    return "\n".join(page.extract_text() or "" for page in PdfReader(path).pages)


class FenceDrawingTests(unittest.TestCase):
    def test_combined_pdf_has_three_a1_landscape_pages(self) -> None:
        self.assertTrue(COMBINED.exists(), COMBINED)
        reader = PdfReader(COMBINED)
        self.assertEqual(len(reader.pages), 3)
        for page in reader.pages:
            width = float(page.mediabox.width)
            height = float(page.mediabox.height)
            self.assertGreater(width, height)
            self.assertLess(abs(width - landscape(A1)[0]), 2)
            self.assertLess(abs(height - landscape(A1)[1]), 2)

    def test_required_identifiers_and_status_are_extractable(self) -> None:
        text = extract(COMBINED)
        for token in [
            "J-01",
            "J-02",
            "J-03",
            "FD-01",
            "FD-02",
            "3000",
            "1800",
            "报审深化图",
        ]:
            self.assertIn(token, text)

    def test_j01_contains_standard_geometry_and_materials(self) -> None:
        text = extract(OUT / "J-01_围栏标准立面及材料构造图.pdf")
        for token in [
            "3000",
            "2600",
            "400",
            "2000",
            "2880",
            "P1",
            "B1",
            "M1",
            "M2",
            "4.0",
            "50×50",
        ]:
            self.assertIn(token, text)

    def test_j02_separates_anchor_post_and_foundation_parameters(self) -> None:
        text = extract(OUT / "J-02_普通基础及连接节点图.pdf")
        for token in [
            "FD-01",
            "D=300",
            "ha=1200",
            "Lp=4200",
            "Hf=1900",
            "Zb=-1.800",
            "碎石垫层200",
            "CN-01",
            "CN-07",
        ]:
            self.assertIn(token, text)

    def test_j03_contains_special_foundations_and_environment_inputs(self) -> None:
        text = extract(OUT / "J-03_特殊节点环境输入及验收控制图.pdf")
        for token in [
            "FD-02",
            "D=500",
            "6Φ12",
            "Φ8@200",
            "FD-03",
            "FD-04",
            "FD-05",
            "0.60",
            "0.70",
            "1.80",
            "150kPa",
            "75%",
        ]:
            self.assertIn(token, text)

    def test_all_individual_pdf_svg_and_preview_files_exist(self) -> None:
        names = [
            "J-01_围栏标准立面及材料构造图",
            "J-02_普通基础及连接节点图",
            "J-03_特殊节点环境输入及验收控制图",
        ]
        for name in names:
            for suffix in [".pdf", ".svg"]:
                path = OUT / f"{name}{suffix}"
                self.assertTrue(path.exists(), path)
                self.assertGreater(path.stat().st_size, 1000)

        preview_dir = ROOT / "tmp" / "pdfs"
        for page_no in range(1, 4):
            path = preview_dir / f"fence-drawings-page-{page_no}.png"
            self.assertTrue(path.exists(), path)
            self.assertGreater(path.stat().st_size, 10000)


if __name__ == "__main__":
    unittest.main()
