from __future__ import annotations

import unittest
from pathlib import Path

from pypdf import PdfReader
from reportlab.lib.pagesizes import A1, landscape


ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "output" / "contract-v11"
PREVIEW = ROOT / "tmp" / "contract-v11" / "drawings"
COMBINED = OUT / "围栏工程合同施工图1.1.pdf"

SHEETS = [
    "J-01_围栏标准立面及材料构造图",
    "J-02_普通基础及连接节点图",
    "J-03_特殊节点适用条件及验收控制图",
]


def extract(path: Path) -> str:
    return "\n".join(page.extract_text() or "" for page in PdfReader(path).pages)


class FenceDrawingV11Tests(unittest.TestCase):
    def test_combined_pdf_has_three_true_a1_landscape_pages(self) -> None:
        self.assertTrue(COMBINED.exists(), COMBINED)
        reader = PdfReader(COMBINED)
        self.assertEqual(len(reader.pages), 3)
        expected_w, expected_h = landscape(A1)
        for page in reader.pages:
            width = float(page.mediabox.width)
            height = float(page.mediabox.height)
            self.assertGreater(width, height)
            self.assertLess(abs(width - expected_w), 2)
            self.assertLess(abs(height - expected_h), 2)

    def test_title_blocks_are_contract_construction_issue_only(self) -> None:
        text = extract(COMBINED)
        for token in [
            "合同施工图",
            "供施工使用",
            "1.1",
            "甲方确认",
            "乙方盖章",
            "结构复核",
            "J-01",
            "J-02",
            "J-03",
        ]:
            self.assertIn(token, text)
        for forbidden in [
            "V0.",
            "V1.0",
            "报审",
            "深化",
            "非施工",
            "旧版",
            "原始版本",
            "-45℃",
            "−45℃",
            "-42℃",
            "−42℃",
        ]:
            self.assertNotIn(forbidden, text)

    def test_j01_contains_approved_geometry_and_materials(self) -> None:
        text = extract(OUT / f"{SHEETS[0]}.pdf")
        for token in [
            "3000",
            "2600",
            "400",
            "2000",
            "2880",
            "P1",
            "P2",
            "P3",
            "F1",
            "B1",
            "B2",
            "C1",
            "M1",
            "M2",
            "BL1",
            "CP1",
            "Q355E",
            "-40℃",
        ]:
            self.assertIn(token, text)

    def test_j02_contains_foundation_and_connection_controls(self) -> None:
        text = extract(OUT / f"{SHEETS[1]}.pdf")
        for token in [
            "FD-01",
            "D=300",
            "Hf=1900",
            "ha=1200",
            "Lp=4200",
            "Zb=-1.800",
            "C30",
            "F200",
            "碎石垫层200",
            "CN-01",
            "CN-07",
        ]:
            self.assertIn(token, text)

    def test_j03_contains_environment_inputs_and_special_conditions(self) -> None:
        text = extract(OUT / f"{SHEETS[2]}.pdf")
        for token in [
            "FD-02",
            "FD-03",
            "FD-04",
            "FD-05",
            "0.60kN/m2",
            "0.70kN/m2",
            "0.80kN/m2",
            "-40℃～+43℃",
            "1.80m",
            "fak≥150kPa",
            "无地下水",
            "≥75%",
        ]:
            self.assertIn(token, text)

    def test_individual_pdf_svg_and_high_resolution_previews_exist(self) -> None:
        for stem in SHEETS:
            for suffix in [".pdf", ".svg"]:
                path = OUT / f"{stem}{suffix}"
                self.assertTrue(path.exists(), path)
                self.assertGreater(path.stat().st_size, 1_000)
        for page_no in range(1, 4):
            path = PREVIEW / f"J-{page_no:02d}.png"
            self.assertTrue(path.exists(), path)
            self.assertGreater(path.stat().st_size, 50_000)


if __name__ == "__main__":
    unittest.main()
