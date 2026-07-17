from __future__ import annotations

import argparse
import html
import os
import re
from pathlib import Path
from tempfile import NamedTemporaryFile

from pypdf import PdfReader
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    CondPageBreak,
    KeepTogether,
    LongTable,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    TableStyle,
)

try:
    from scripts import build_contract_v10_release as layout
    from scripts.build_contract_v11_support_docs import (
        DOCUMENTS,
        FORBIDDEN,
        REQUIRED,
        DocumentSpec,
        validate_source,
    )
except ImportError:  # Direct execution from the scripts directory.
    import build_contract_v10_release as layout
    from build_contract_v11_support_docs import (
        DOCUMENTS,
        FORBIDDEN,
        REQUIRED,
        DocumentSpec,
        validate_source,
    )


FONT_DIR = Path(r"C:\Windows\Fonts")
BODY_FONT_PATH = FONT_DIR / "simsun.ttc"
HEADING_FONT_PATH = FONT_DIR / "simhei.ttf"
SYMBOL_FONT_PATH = FONT_DIR / "arial.ttf"
BODY_FONT = "ContractSimSun"
HEADING_FONT = "ContractSimHei"
SYMBOL_FONT = "ContractArial"

_BOLD_RE = re.compile(r"\*\*(.+?)\*\*")
_CODE_RE = re.compile(r"`([^`]+)`")
_LINK_RE = re.compile(r"\[([^\]]+)\]\([^\)]+\)")


def _register_fonts() -> None:
    if BODY_FONT not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(
            TTFont(BODY_FONT, str(BODY_FONT_PATH), subfontIndex=0)
        )
    if HEADING_FONT not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont(HEADING_FONT, str(HEADING_FONT_PATH)))
    if SYMBOL_FONT not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont(SYMBOL_FONT, str(SYMBOL_FONT_PATH)))
    pdfmetrics.registerFontFamily(
        BODY_FONT,
        normal=BODY_FONT,
        bold=HEADING_FONT,
        italic=BODY_FONT,
        boldItalic=HEADING_FONT,
    )


def _inline_markup(text: str) -> str:
    links: list[str] = []

    def save_link(match: re.Match[str]) -> str:
        links.append(match.group(1))
        return f"@@LINK{len(links) - 1}@@"

    text = _LINK_RE.sub(save_link, text)
    text = html.escape(text)
    text = _BOLD_RE.sub(r"<b>\1</b>", text)
    text = _CODE_RE.sub(r'<font name="ContractSimSun">\1</font>', text)
    text = text.replace("−", '<font name="ContractArial">−</font>')
    for index, visible in enumerate(links):
        text = text.replace(f"@@LINK{index}@@", html.escape(visible))
    return text


def _plain_text(text: str) -> str:
    text = _LINK_RE.sub(r"\1", text)
    text = _BOLD_RE.sub(r"\1", text)
    text = _CODE_RE.sub(r"\1", text)
    return text


def _styles(table_size_pt: float) -> dict[str, ParagraphStyle]:
    base = getSampleStyleSheet()
    return {
        "title": ParagraphStyle(
            "SupportTitle",
            parent=base["Title"],
            fontName=HEADING_FONT,
            fontSize=20,
            leading=27,
            alignment=TA_CENTER,
            textColor=colors.black,
            spaceBefore=0,
            spaceAfter=10,
            keepWithNext=True,
        ),
        "h1": ParagraphStyle(
            "SupportHeading1",
            parent=base["Heading1"],
            fontName=HEADING_FONT,
            fontSize=15,
            leading=20,
            alignment=TA_LEFT,
            textColor=colors.HexColor("#2E5D84"),
            spaceBefore=14,
            spaceAfter=8,
            keepWithNext=True,
        ),
        "h2": ParagraphStyle(
            "SupportHeading2",
            parent=base["Heading2"],
            fontName=HEADING_FONT,
            fontSize=12.5,
            leading=17,
            alignment=TA_LEFT,
            textColor=colors.HexColor("#2E5D84"),
            spaceBefore=11,
            spaceAfter=6,
            keepWithNext=True,
        ),
        "h3": ParagraphStyle(
            "SupportHeading3",
            parent=base["Heading3"],
            fontName=HEADING_FONT,
            fontSize=11,
            leading=15,
            alignment=TA_LEFT,
            textColor=colors.HexColor("#1F4D78"),
            spaceBefore=8,
            spaceAfter=4,
            keepWithNext=True,
        ),
        "body": ParagraphStyle(
            "SupportBody",
            parent=base["BodyText"],
            fontName=BODY_FONT,
            fontSize=10.5,
            leading=14.2,
            alignment=TA_JUSTIFY,
            textColor=colors.black,
            spaceBefore=0,
            spaceAfter=6,
            wordWrap="CJK",
        ),
        "intro": ParagraphStyle(
            "SupportIntro",
            parent=base["BodyText"],
            fontName=BODY_FONT,
            fontSize=9,
            leading=12.5,
            alignment=TA_LEFT,
            textColor=colors.HexColor("#666666"),
            spaceBefore=0,
            spaceAfter=3,
            wordWrap="CJK",
        ),
        "list": ParagraphStyle(
            "SupportList",
            parent=base["BodyText"],
            fontName=BODY_FONT,
            fontSize=10.2,
            leading=14,
            alignment=TA_JUSTIFY,
            leftIndent=13 * mm,
            firstLineIndent=-6 * mm,
            bulletIndent=5 * mm,
            spaceBefore=0,
            spaceAfter=4,
            wordWrap="CJK",
        ),
        "table_header": ParagraphStyle(
            "SupportTableHeader",
            parent=base["BodyText"],
            fontName=HEADING_FONT,
            fontSize=max(7.5, table_size_pt - 0.1),
            leading=max(10.5, table_size_pt + 3),
            alignment=TA_CENTER,
            textColor=colors.HexColor("#173B5E"),
            spaceBefore=0,
            spaceAfter=0,
            wordWrap="CJK",
        ),
        "table_body": ParagraphStyle(
            "SupportTableBody",
            parent=base["BodyText"],
            fontName=BODY_FONT,
            fontSize=table_size_pt,
            leading=max(10.5, table_size_pt + 3),
            alignment=TA_LEFT,
            textColor=colors.black,
            spaceBefore=0,
            spaceAfter=0,
            wordWrap="CJK",
        ),
    }


def _column_widths(column_count: int, available_width: float) -> list[float]:
    patterns = {
        2: (0.24, 0.76),
        3: (0.18, 0.48, 0.34),
        4: (0.16, 0.18, 0.18, 0.48),
        5: (0.15, 0.37, 0.25, 0.115, 0.115),
        6: (0.15, 0.14, 0.28, 0.21, 0.11, 0.11),
    }
    weights = patterns.get(column_count)
    if weights is None:
        weights = tuple(1 / column_count for _ in range(column_count))
    return [available_width * weight for weight in weights]


def _table_flowable(
    rows: list[list[str]],
    styles: dict[str, ParagraphStyle],
    available_width: float,
) -> LongTable:
    column_count = max(len(row) for row in rows)
    normalized = [row + [""] * (column_count - len(row)) for row in rows]
    data = []
    for row_index, row in enumerate(normalized):
        style = styles["table_header"] if row_index == 0 else styles["table_body"]
        data.append([Paragraph(_inline_markup(cell), style) for cell in row])
    table = LongTable(
        data,
        colWidths=_column_widths(column_count, available_width),
        repeatRows=1,
        splitByRow=1,
        hAlign="LEFT",
    )
    table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#E8EEF5")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.HexColor("#173B5E")),
                ("GRID", (0, 0), (-1, -1), 0.45, colors.HexColor("#AAB6C2")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 3.2),
                ("RIGHTPADDING", (0, 0), (-1, -1), 3.2),
                ("TOPPADDING", (0, 0), (-1, -1), 3.2),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3.2),
                ("ALIGN", (-2, 1), (-1, -1), "CENTER"),
            ]
        )
    )
    return table


def _page_decorator(spec: DocumentSpec):
    def decorate(canvas, doc) -> None:
        canvas.saveState()
        canvas.setTitle(spec.stem)
        canvas.setSubject("围栏施工合同1.1配套履约资料")
        canvas.setAuthor("")
        canvas.setFont(BODY_FONT, 9)
        canvas.setFillColor(colors.HexColor("#666666"))
        canvas.drawCentredString(A4[0] / 2, A4[1] - 11.5 * mm, spec.running_header)
        canvas.drawCentredString(A4[0] / 2, 9.5 * mm, f"第 {doc.page} 页")
        canvas.restoreState()

    return decorate


def _story(spec: DocumentSpec, text: str, available_width: float):
    styles = _styles(spec.table_size_pt)
    cleaned_text = "\n".join(
        line[2:] if line.startswith("> ") else line
        for line in text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    )
    blocks = layout.parse_markdown_blocks(cleaned_text)
    story = []
    numbered_index = 0
    for block in blocks:
        payload = str(block.payload)
        if block.kind == "heading":
            numbered_index = 0
            plain = _plain_text(payload)
            if block.level == 1:
                story.append(Paragraph(_inline_markup(payload), styles["title"]))
            else:
                heading_level = min(3, max(1, block.level - 1))
                if plain == "最终确认":
                    story.append(CondPageBreak(120 * mm))
                story.append(Paragraph(_inline_markup(payload), styles[f"h{heading_level}"]))
        elif block.kind == "table":
            story.append(_table_flowable(block.payload, styles, available_width))
            story.append(Spacer(1, 6))
        elif block.kind == "numbered_list":
            numbered_index += 1
            paragraph = Paragraph(
                _inline_markup(payload),
                styles["list"],
                bulletText=f"{numbered_index}.",
            )
            story.append(paragraph)
        elif block.kind == "bullet_list":
            story.append(
                Paragraph(_inline_markup(payload), styles["list"], bulletText="•")
            )
        elif block.kind == "horizontal_rule":
            story.append(Spacer(1, 3))
        else:
            plain = _plain_text(payload)
            paragraph_style = (
                styles["intro"]
                if plain.startswith(("使用对象：", "本摘要用于", "本清单供甲乙双方"))
                else styles["body"]
            )
            paragraph = Paragraph(_inline_markup(payload), paragraph_style)
            if plain.startswith("阶段") and ("结论" in plain or "付款审核" in plain):
                story.append(CondPageBreak(30 * mm))
                story.append(KeepTogether([paragraph]))
            else:
                story.append(paragraph)
    return story


def _atomic_build(spec: DocumentSpec, text: str) -> Path:
    spec.pdf.parent.mkdir(parents=True, exist_ok=True)
    temp_path: Path | None = None
    try:
        with NamedTemporaryFile(
            dir=spec.pdf.parent,
            prefix=f".{spec.pdf.stem}.",
            suffix=".pdf",
            delete=False,
        ) as temp_file:
            temp_path = Path(temp_file.name)
        doc = SimpleDocTemplate(
            str(temp_path),
            pagesize=A4,
            leftMargin=16 * mm,
            rightMargin=16 * mm,
            topMargin=18 * mm,
            bottomMargin=18 * mm,
            title=spec.stem,
            author="",
            subject="围栏施工合同1.1配套履约资料",
            pageCompression=1,
        )
        doc.build(
            _story(spec, text, A4[0] - 32 * mm),
            onFirstPage=_page_decorator(spec),
            onLaterPages=_page_decorator(spec),
        )
        os.replace(temp_path, spec.pdf)
        temp_path = None
    finally:
        if temp_path is not None:
            temp_path.unlink(missing_ok=True)
    return spec.pdf


def _audit_pdf(spec: DocumentSpec) -> None:
    reader = PdfReader(spec.pdf)
    if len(reader.pages) < 2:
        raise ValueError(f"PDF页数异常：{spec.pdf}")
    text = "\n".join(page.extract_text() or "" for page in reader.pages)
    missing = [token for token in REQUIRED if token not in text]
    if missing:
        raise ValueError(f"{spec.stem} PDF缺少关键合同口径：{missing}")
    residue = [token for token in FORBIDDEN if token in text]
    if residue:
        raise ValueError(f"{spec.stem} PDF发现旧版口径：{residue}")
    for index, page in enumerate(reader.pages, 1):
        width = float(page.mediabox.width)
        height = float(page.mediabox.height)
        if abs(width - A4[0]) > 2 or abs(height - A4[1]) > 2:
            raise ValueError(f"第{index}页不是A4竖版：{width}×{height}")


def build_pdf(spec: DocumentSpec) -> Path:
    _register_fonts()
    text = spec.source.read_text(encoding="utf-8")
    validate_source(spec, text)
    result = _atomic_build(spec, text)
    _audit_pdf(spec)
    return result


def build_all() -> tuple[Path, ...]:
    return tuple(build_pdf(spec) for spec in DOCUMENTS)


def main() -> int:
    parser = argparse.ArgumentParser(
        description="生成围栏施工合同1.1摘要及确认清单PDF"
    )
    parser.parse_args()
    for path in build_all():
        print(path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
