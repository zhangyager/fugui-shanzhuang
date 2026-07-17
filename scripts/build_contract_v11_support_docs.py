from __future__ import annotations

import argparse
from dataclasses import dataclass
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

try:
    from scripts import build_contract_v10_release as layout
except ImportError:  # Direct execution from the scripts directory.
    import build_contract_v10_release as layout


ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "output" / "contract-v11" / "support-docs"


@dataclass(frozen=True)
class DocumentSpec:
    source: Path
    stem: str
    running_header: str
    minimum_tables: int
    minimum_headings: int
    table_size_pt: float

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
        8.5,
    ),
    DocumentSpec(
        ROOT / "围栏工程" / "围栏施工合同V1.1履约及施工前甲乙双方确认清单.md",
        "围栏施工合同V1.1履约及施工前甲乙双方确认清单",
        "围栏施工合同1.1｜履约及施工前确认清单",
        8,
        7,
        8.0,
    ),
)
OUTPUTS = tuple(path for spec in DOCUMENTS for path in (spec.docx, spec.pdf))

REQUIRED = (
    "294,523.16",
    "331.67",
    "−40℃至+43℃",
    "Q355E",
    "路径A",
    "路径B",
    "J-01",
    "J-02",
    "J-03",
    "3%",
    "2%",
    "1%",
)
FORBIDDEN = (
    "V1.0",
    "V0.",
    "报审图",
    "非施工版",
    "转施工版",
    "−45℃",
    "-45℃",
    "−42℃",
    "-42℃",
)


def _validate_tokens(spec: DocumentSpec, text: str) -> None:
    missing = [token for token in REQUIRED if token not in text]
    if missing:
        raise ValueError(f"{spec.stem}缺少关键合同口径：{missing}")
    residue = [token for token in FORBIDDEN if token in text]
    if residue:
        raise ValueError(f"{spec.stem}发现旧版口径：{residue}")


def validate_source(spec: DocumentSpec, text: str) -> None:
    if not text.startswith("# 围栏施工合同 V1.1"):
        raise ValueError(f"标题不符合1.1要求：{spec.source}")
    _validate_tokens(spec, text)


def _configure_layout(spec: DocumentSpec) -> None:
    layout.STYLE["preset"] = "compact_reference_guide"
    layout.STYLE["override"] = "cn_engineering_a4_support_docs"
    layout.STYLE["header_template"] = "memo_masthead"
    layout.STYLE["page_mm"] = (210, 297)
    layout.STYLE["margins_mm"] = (18, 16, 18, 16)
    layout.STYLE["header_footer_mm"] = 10
    layout.STYLE["body"].update(
        {"font": "宋体", "size_pt": 10.5, "after_pt": 6, "line": 1.25}
    )
    layout.STYLE["title"].update(
        {"font": "黑体", "size_pt": 20, "after_pt": 10}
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
        {
            "font": "宋体",
            "size_pt": spec.table_size_pt,
            "header_fill": "E8EEF5",
            "indent_dxa": 120,
            "cell_margin_dxa": (80, 105, 80, 105),
        }
    )
    layout.STYLE["lists"].update(
        {"marker_dxa": 260, "text_dxa": 540, "hanging_dxa": 280}
    )


def _clean_markdown_for_word(text: str) -> str:
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    return "\n".join(line[2:] if line.startswith("> ") else line for line in lines)


def _set_run_font(
    run,
    name: str,
    size: float,
    color: str = "000000",
    *,
    bold: bool | None = None,
    italic: bool | None = None,
) -> None:
    run.font.name = name
    run.font.size = Pt(size)
    run.font.color.rgb = RGBColor.from_string(color)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    fonts = run._element.get_or_add_rPr().get_or_add_rFonts()
    for attribute in ("ascii", "hAnsi", "eastAsia", "cs"):
        fonts.set(qn(f"w:{attribute}"), name)


def _prevent_row_split(row) -> None:
    row_properties = row._tr.get_or_add_trPr()
    if row_properties.find(qn("w:cantSplit")) is None:
        row_properties.append(OxmlElement("w:cantSplit"))


def _format_intro_note(paragraph) -> None:
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(3)
    paragraph.paragraph_format.line_spacing = 1.15
    for run in paragraph.runs:
        _set_run_font(run, "宋体", 9, "666666", italic=True)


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
    section.left_margin = Mm(16)
    section.right_margin = Mm(16)
    section.header_distance = Mm(10)
    section.footer_distance = Mm(10)
    section.different_first_page_header_footer = False

    header = section.header.paragraphs[0]
    header.clear()
    header.alignment = WD_ALIGN_PARAGRAPH.CENTER
    header.paragraph_format.space_before = Pt(0)
    header.paragraph_format.space_after = Pt(0)
    _set_run_font(header.add_run(spec.running_header), "宋体", 9, "666666")

    for paragraph in doc.paragraphs:
        text = paragraph.text.strip()
        if text.startswith("使用对象：") or text.startswith("本摘要用于"):
            _format_intro_note(paragraph)
        elif text.startswith("本清单供甲乙双方"):
            _format_intro_note(paragraph)
        if text == "最终确认":
            paragraph.paragraph_format.page_break_before = True
            paragraph.paragraph_format.keep_with_next = True
        if text.startswith("阶段") and ("结论" in text or "付款审核" in text):
            paragraph.paragraph_format.keep_with_next = True
            paragraph.paragraph_format.keep_together = True

    for table in doc.tables:
        for row in table.rows:
            _prevent_row_split(row)
        for cell in table.rows[0].cells:
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.keep_with_next = True

    signature_markers = ("甲方本人签字", "乙方（盖章）", "签署日期", "责任方：")
    for paragraph in doc.paragraphs:
        if paragraph.text.strip().startswith(signature_markers):
            paragraph.paragraph_format.keep_together = True
            paragraph.paragraph_format.keep_with_next = True
    if doc.paragraphs:
        doc.paragraphs[-1].paragraph_format.keep_with_next = False

    doc.save(spec.docx)


def _document_text(doc) -> str:
    parts = [paragraph.text for paragraph in doc.paragraphs]
    parts.extend(
        cell.text
        for table in doc.tables
        for row in table.rows
        for cell in row.cells
    )
    return "\n".join(parts)


def _audit_docx(spec: DocumentSpec) -> None:
    doc = Document(spec.docx)
    text = _document_text(doc)
    _validate_tokens(spec, text)
    if not text.startswith("围栏施工合同 V1.1"):
        raise ValueError(f"DOCX主标题不正确：{spec.docx}")
    if len(doc.tables) < spec.minimum_tables:
        raise ValueError(f"表格数量不足：{spec.docx}")
    headings = [
        paragraph
        for paragraph in doc.paragraphs
        if paragraph.style.name.startswith("Heading")
    ]
    if len(headings) < spec.minimum_headings:
        raise ValueError(f"标题数量不足：{spec.docx}")
    for table in doc.tables:
        if not table.rows:
            raise ValueError(f"发现空表格：{spec.docx}")
        for row in table.rows:
            if row._tr.get_or_add_trPr().find(qn("w:cantSplit")) is None:
                raise ValueError(f"表格行允许跨页拆分：{spec.docx}")
    with ZipFile(spec.docx) as package:
        names = set(package.namelist())
    if "word/document.xml" not in names or "word/styles.xml" not in names:
        raise ValueError(f"DOCX包不完整：{spec.docx}")


def build_docx(spec: DocumentSpec) -> Path:
    text = spec.source.read_text(encoding="utf-8")
    validate_source(spec, text)
    OUT.mkdir(parents=True, exist_ok=True)
    _configure_layout(spec)
    layout.build_docx(_clean_markdown_for_word(text), spec.docx)
    _postprocess(spec)
    _audit_docx(spec)
    return spec.docx


def build_all(build_pdf: bool = False) -> tuple[Path, ...]:
    if build_pdf:
        raise ValueError("PDF由经过验证的render_docx.py流程生成")
    return tuple(build_docx(spec) for spec in DOCUMENTS)


def main() -> int:
    parser = argparse.ArgumentParser(
        description="生成围栏施工合同1.1摘要及确认清单DOCX"
    )
    parser.parse_args()
    for path in build_all(build_pdf=False):
        print(path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
