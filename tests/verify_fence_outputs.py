from __future__ import annotations

import json
import xml.etree.ElementTree as ET
from pathlib import Path

import pdfplumber
from PIL import Image
from pypdf import PdfReader
from reportlab.lib.pagesizes import A1, landscape


ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "output" / "pdf"
PREVIEW = ROOT / "tmp" / "pdfs"
COMBINED = OUT / "西戈壁镇围栏三张深化图_报审版.pdf"
EXPECTED = [
    "J-01_围栏标准立面及材料构造图",
    "J-02_普通基础及连接节点图",
    "J-03_特殊节点环境输入及验收控制图",
]


def main() -> None:
    width_expected, height_expected = landscape(A1)
    reader = PdfReader(COMBINED)
    assert len(reader.pages) == 3
    extracted = []
    for page in reader.pages:
        width = float(page.mediabox.width)
        height = float(page.mediabox.height)
        assert abs(width - width_expected) < 2
        assert abs(height - height_expected) < 2
        extracted.append(page.extract_text() or "")

    text = "\n".join(extracted)
    tokens = [
        "J-01",
        "J-02",
        "J-03",
        "FD-01",
        "FD-02",
        "CN-07",
        "0.60",
        "0.70",
        "1800",
        "150kPa",
        "75%",
        "非施工版",
    ]
    for token in tokens:
        assert token in text, token

    with pdfplumber.open(COMBINED) as pdf:
        assert len(pdf.pages) == 3
        text_lengths = [len(page.extract_text() or "") for page in pdf.pages]
        assert min(text_lengths) > 500

    svg_sizes = {}
    for stem in EXPECTED:
        pdf_path = OUT / f"{stem}.pdf"
        svg_path = OUT / f"{stem}.svg"
        assert len(PdfReader(pdf_path).pages) == 1
        root = ET.parse(svg_path).getroot()
        assert root.tag.endswith("svg")
        svg_sizes[svg_path.name] = svg_path.stat().st_size

    previews = {}
    for page_no in range(1, 4):
        path = PREVIEW / f"fence-drawings-page-{page_no}.png"
        with Image.open(path) as image:
            rgb = image.convert("RGB")
            assert rgb.size == (3576, 2526)
            assert rgb.getpixel((0, 0)) == (255, 255, 255)
            previews[path.name] = {"size": rgb.size, "bytes": path.stat().st_size}

    result = {
        "combined_pages": len(reader.pages),
        "page_size_points": [round(width_expected, 2), round(height_expected, 2)],
        "text_lengths": text_lengths,
        "svg_sizes": svg_sizes,
        "previews": previews,
        "required_tokens": len(tokens),
    }
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
