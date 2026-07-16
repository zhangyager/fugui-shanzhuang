from __future__ import annotations

import argparse
import os
import re
import sys
import unicodedata
from dataclasses import dataclass
from hashlib import sha256
from pathlib import Path
from tempfile import NamedTemporaryFile
from typing import TypeAlias
from zipfile import ZipFile

from docx import Document
from docx.document import Document as DocumentObject
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor, Twips


ROOT = Path(__file__).resolve().parents[1]
DEFAULT_SOURCE = ROOT / "围栏工程" / "围栏施工合同V1.0.md"
DEFAULT_DOCX = ROOT / "围栏工程" / "围栏施工合同V1.0正式版.docx"
V10_SOURCE_SHA256 = "90354BD45F60AA0758B3EA00F52C99EECD3F44B1F74B9778770FE70F93312CC7"
V10_SOURCE_TEXT_SHA256 = "2DD1BAD25E60342E121AB69F1C23414FC865C4E432C6BB4AB642B6F02CF6FEA2"
ALLOWED_OUTPUT_ROOT = (ROOT / "tmp" / "contract-v10").resolve()
PROTECTED_INPUTS = frozenset(
    path.resolve()
    for path in (
        DEFAULT_SOURCE,
        ROOT / "围栏工程" / "转施工版前甲乙双方确认清单.md",
        ROOT / "围栏工程" / "耐久性设计补充要求.md",
        ROOT / "围栏工程" / "_orig_20260714.txt",
    )
)
PROTECTED_DRAWING_ROOTS = (
    (ROOT / "output" / "pdf").resolve(),
    (ROOT / "tmp" / "pdfs").resolve(),
)
PROTECTED_DRAWING_SUFFIXES = frozenset({".jpg", ".jpeg", ".png", ".pdf", ".svg"})

REVISION_TITLE = (
    "**V1.0修订版（在V0.9基础上新增造价预期提示与净差签证控制、低温材料分级性能化要求、"
    "开工前置期时限、预付款保函兼作履约担保及20%路径履约保证金、质量保证金分段覆盖至3年"
    "保修期、统一低温设计温度基准）**"
)
TITLE_PATTERN = re.compile(rf"^{re.escape(REVISION_TITLE)}$", re.MULTILINE)
RELEASE_REPLACEMENTS = (
    ("本合同V0.9正文", "本合同V1.0正文", 1),
    ("V0.9附件2技术要求", "V1.0附件2技术要求", 1),
    ("其与V0.9正文", "其与V1.0正文", 2),
    ("不得因V0.9写入耐久性要求", "不得因V1.0写入或延续耐久性要求", 1),
)
FORBIDDEN_RELEASE_RESIDUE = (
    "本合同V0.9正文",
    "V0.9附件2技术要求",
    "其与V0.9正文",
)
FORBIDDEN_TEMPERATURE_PATTERN = re.compile(
    r"(?:-|−|‐|‑|‒|–|—)\s*43\s*(?:℃|°C)"
)
APPROVED_NORMALIZED_SHA256 = "F69709C37D65C6FAEA4CCB1D0947D0F74831E093A79A589B32D432417F55F207"

FACT_SPECS = (
    (
        "base_price",
        "294,523.16元",
        ("原报价基准含税总价为人民币 **294,523.16元**",),
    ),
    (
        "length",
        "888.00米",
        ("以暂定围栏长度888.00米为基准",),
    ),
    (
        "unit_price",
        "331.67元/米",
        ("按含税调整单价331.67元/米计算",),
    ),
    (
        "advance",
        "30%保函路径/20%无保函路径",
        (
            "**预付款保函及无保函替代路径**：30%预付款路径下",
            "20%预付款、27%竣工款的无保函替代路径",
        ),
    ),
    (
        "retention",
        "3%（2%满2年返还、1%满3年返还）",
        (
            "**质量保证金3%，分两笔返还，覆盖至防腐浸塑保修期末**",
            "第一笔为结算总价的2%",
            "第二笔为结算总价的1%",
        ),
    ),
    (
        "preconstruction",
        "90日历天",
        ("乙方应在90日历天内",),
    ),
    (
        "construction",
        "35日历天",
        ("总工期暂定为 **35日历天**",),
    ),
    (
        "temperature",
        "−45℃至+43℃",
        ("温差范围为−45℃至+43℃",),
    ),
    (
        "design_life",
        "25年",
        ("围栏主结构设计使用年限目标为25年",),
    ),
    (
        "warranty",
        "整体2年；防腐、浸塑层3年",
        (
            "整体工程质量缺陷责任期和保修期为2年，防腐、浸塑层非人为脱落及非人为锈蚀保修期为3年",
        ),
    ),
)

STYLE = {
    "preset": "contract_negotiation_brief",
    "override": "formal_contract_v10",
    "header_template": "proposal_centerpiece",
    "page_mm": (210, 297),
    "margins_mm": (25, 26, 25, 26),
    "header_footer_mm": 15,
    "body": {
        "font": "宋体",
        "size_pt": 10.5,
        "after_pt": 3,
        "line": 1.5,
    },
    "title": {"font": "黑体", "size_pt": 22, "after_pt": 12},
    "h1": {
        "font": "黑体",
        "size_pt": 14,
        "before_pt": 12,
        "after_pt": 6,
    },
    "h2": {
        "font": "黑体",
        "size_pt": 12,
        "before_pt": 10,
        "after_pt": 5,
    },
    "h3": {
        "font": "黑体",
        "size_pt": 10.5,
        "before_pt": 8,
        "after_pt": 4,
    },
    "table": {
        "font": "宋体",
        "size_pt": 8.5,
        "cell_margin_dxa": (80, 120, 80, 120),
        "header_fill": "F2F4F7",
        "indent_dxa": 120,
    },
    "lists": {
        "marker_dxa": 260,
        "text_dxa": 540,
        "hanging_dxa": 280,
    },
}


BlockPayload: TypeAlias = str | list[list[str]]


@dataclass(frozen=True)
class Block:
    kind: str
    level: int
    payload: BlockPayload


_HEADING_RE = re.compile(r"^(#{1,6})\s+(.+?)\s*$")
_NUMBERED_LIST_RE = re.compile(r"^(\s*)\d+[.)]\s+(.+?)\s*$")
_BULLET_LIST_RE = re.compile(r"^(\s*)[-+*]\s+(.+?)\s*$")
_HORIZONTAL_RULE_RE = re.compile(r"^\s*(?:-{3,}|_{3,}|\*{3,})\s*$")
_TABLE_SEPARATOR_RE = re.compile(r"^:?-{3,}:?$")


def _parse_table_row(line: str) -> list[str]:
    return [cell.strip() for cell in line.strip().strip("|").split("|")]


def _is_table_separator(row: list[str]) -> bool:
    return bool(row) and all(_TABLE_SEPARATOR_RE.fullmatch(cell) for cell in row)


def parse_markdown_blocks(text: str) -> list[Block]:
    """Parse the release Markdown into stable block objects."""
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    blocks: list[Block] = []
    index = 0
    while index < len(lines):
        line = lines[index]
        if not line.strip():
            index += 1
            continue

        heading_match = _HEADING_RE.match(line)
        if heading_match:
            blocks.append(
                Block("heading", len(heading_match.group(1)), heading_match.group(2))
            )
            index += 1
            continue

        if line.lstrip().startswith("|"):
            rows: list[list[str]] = []
            while index < len(lines) and lines[index].lstrip().startswith("|"):
                row = _parse_table_row(lines[index])
                if not _is_table_separator(row):
                    rows.append(row)
                index += 1
            blocks.append(Block("table", 0, rows))
            continue

        numbered_match = _NUMBERED_LIST_RE.match(line)
        if numbered_match:
            blocks.append(
                Block(
                    "numbered_list",
                    len(numbered_match.group(1)) // 2,
                    numbered_match.group(2),
                )
            )
            index += 1
            continue

        bullet_match = _BULLET_LIST_RE.match(line)
        if bullet_match:
            blocks.append(
                Block(
                    "bullet_list",
                    len(bullet_match.group(1)) // 2,
                    bullet_match.group(2),
                )
            )
            index += 1
            continue

        if _HORIZONTAL_RULE_RE.match(line):
            blocks.append(Block("horizontal_rule", 0, ""))
            index += 1
            continue

        blocks.append(Block("paragraph", 0, line.strip()))
        index += 1
    return blocks


_INLINE_TOKEN_RE = re.compile(
    r"(\*\*.+?\*\*|`[^`]+`|\[[^\]]+\]\([^\)]+\))"
)
_LINK_TOKEN_RE = re.compile(r"^\[([^\]]+)\]\(([^\)]+)\)$")
_ATTACHMENT_RE = re.compile(r"^附件[123][　\s]")
_SIGNATURE_MARKER = "（以下为签署页，无正文）"
_PARTY_HEADINGS = {"甲方（发包方）", "乙方（承包方）"}


def _set_rfonts(element: OxmlElement, font_name: str) -> None:
    r_pr = element.get_or_add_rPr()
    r_fonts = r_pr.get_or_add_rFonts()
    for attribute in ("ascii", "hAnsi", "eastAsia", "cs"):
        r_fonts.set(qn(f"w:{attribute}"), font_name)


def _set_style_font(style, font_name: str, size_pt: float) -> None:
    style.font.name = font_name
    style.font.size = Pt(size_pt)
    style.font.color.rgb = RGBColor(0, 0, 0)
    _set_rfonts(style.element, font_name)


def _set_run_font(run, font_name: str, size_pt: float) -> None:
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.color.rgb = RGBColor(0, 0, 0)
    _set_rfonts(run._element, font_name)


def _configure_styles(doc: DocumentObject) -> None:
    normal = doc.styles["Normal"]
    _set_style_font(normal, STYLE["body"]["font"], STYLE["body"]["size_pt"])
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(STYLE["body"]["after_pt"])
    normal.paragraph_format.line_spacing = STYLE["body"]["line"]
    normal.paragraph_format.widow_control = True

    title = doc.styles["Title"]
    _set_style_font(title, STYLE["title"]["font"], STYLE["title"]["size_pt"])
    title.font.bold = True
    title.paragraph_format.space_before = Pt(0)
    title.paragraph_format.space_after = Pt(STYLE["title"]["after_pt"])
    title.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.keep_with_next = True

    heading_tokens = (STYLE["h1"], STYLE["h2"], STYLE["h3"])
    for level, token in enumerate(heading_tokens, start=1):
        heading = doc.styles[f"Heading {level}"]
        _set_style_font(heading, token["font"], token["size_pt"])
        heading.font.bold = True
        heading.paragraph_format.space_before = Pt(token["before_pt"])
        heading.paragraph_format.space_after = Pt(token["after_pt"])
        heading.paragraph_format.line_spacing = 1.0
        heading.paragraph_format.keep_with_next = True
        heading.paragraph_format.keep_together = True
        heading.paragraph_format.page_break_before = False
        heading.paragraph_format.outline_level = level - 1

    subtitle = doc.styles.add_style("Contract Subtitle", WD_STYLE_TYPE.PARAGRAPH)
    _set_style_font(subtitle, "黑体", 12)
    subtitle.font.bold = True
    subtitle.paragraph_format.space_before = Pt(0)
    subtitle.paragraph_format.space_after = Pt(12)
    subtitle.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle.paragraph_format.keep_with_next = True

    for style_name in ("Contract Numbered List", "Contract Bullet List"):
        list_style = doc.styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)
        _set_style_font(
            list_style, STYLE["body"]["font"], STYLE["body"]["size_pt"]
        )
        list_style.paragraph_format.space_before = Pt(0)
        list_style.paragraph_format.space_after = Pt(STYLE["body"]["after_pt"])
        list_style.paragraph_format.line_spacing = STYLE["body"]["line"]
        list_style.paragraph_format.widow_control = True


def _configure_section(doc: DocumentObject) -> int:
    section = doc.sections[0]
    page_width, page_height = STYLE["page_mm"]
    top, right, bottom, left = STYLE["margins_mm"]
    section.page_width = Mm(page_width)
    section.page_height = Mm(page_height)
    section.top_margin = Mm(top)
    section.right_margin = Mm(right)
    section.bottom_margin = Mm(bottom)
    section.left_margin = Mm(left)
    section.header_distance = Mm(STYLE["header_footer_mm"])
    section.footer_distance = Mm(STYLE["header_footer_mm"])
    section.different_first_page_header_footer = False
    return round(
        (
            section.page_width
            - section.left_margin
            - section.right_margin
        )
        / 635
    )


def _add_text_run(paragraph, text: str, *, bold: bool = False, code: bool = False):
    run = paragraph.add_run(text)
    font = "宋体"
    _set_run_font(run, font, STYLE["body"]["size_pt"])
    run.bold = bold
    if code:
        run.font.name = "Consolas"
        run._element.rPr.rFonts.set(qn("w:ascii"), "Consolas")
        run._element.rPr.rFonts.set(qn("w:hAnsi"), "Consolas")
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    return run


def _add_inline_runs(
    paragraph,
    markdown: str,
    *,
    font_name: str | None = None,
    size_pt: float | None = None,
    force_bold: bool = False,
) -> None:
    cursor = 0
    for match in _INLINE_TOKEN_RE.finditer(markdown):
        if match.start() > cursor:
            _add_text_run(paragraph, markdown[cursor : match.start()], bold=force_bold)
        token = match.group(0)
        if token.startswith("**"):
            run = _add_text_run(paragraph, token[2:-2], bold=True)
        elif token.startswith("`"):
            run = _add_text_run(paragraph, token[1:-1], bold=force_bold, code=True)
        else:
            link_match = _LINK_TOKEN_RE.match(token)
            visible = link_match.group(1) if link_match else token
            run = _add_text_run(paragraph, visible, bold=force_bold)
        if font_name is not None or size_pt is not None:
            _set_run_font(
                run,
                font_name or STYLE["body"]["font"],
                size_pt or STYLE["body"]["size_pt"],
            )
        cursor = match.end()
    if cursor < len(markdown):
        run = _add_text_run(paragraph, markdown[cursor:], bold=force_bold)
        if font_name is not None or size_pt is not None:
            _set_run_font(
                run,
                font_name or STYLE["body"]["font"],
                size_pt or STYLE["body"]["size_pt"],
            )


def _next_numbering_id(numbering) -> int:
    ids = [
        int(element.get(qn("w:numId")))
        for element in numbering.findall(qn("w:num"))
    ]
    return max(ids, default=0) + 1


def _add_abstract_numbering(numbering, *, bullet: bool) -> int:
    ids = [
        int(element.get(qn("w:abstractNumId")))
        for element in numbering.findall(qn("w:abstractNum"))
    ]
    abstract_id = max(ids, default=-1) + 1
    abstract = OxmlElement("w:abstractNum")
    abstract.set(qn("w:abstractNumId"), str(abstract_id))
    multi = OxmlElement("w:multiLevelType")
    multi.set(qn("w:val"), "multilevel")
    abstract.append(multi)

    for level in range(3):
        lvl = OxmlElement("w:lvl")
        lvl.set(qn("w:ilvl"), str(level))
        start = OxmlElement("w:start")
        start.set(qn("w:val"), "1")
        lvl.append(start)
        num_fmt = OxmlElement("w:numFmt")
        num_fmt.set(qn("w:val"), "bullet" if bullet else "decimal")
        lvl.append(num_fmt)
        lvl_text = OxmlElement("w:lvlText")
        lvl_text.set(qn("w:val"), "•" if bullet else f"%{level + 1}.")
        lvl.append(lvl_text)
        suffix = OxmlElement("w:suff")
        suffix.set(qn("w:val"), "tab")
        lvl.append(suffix)
        p_pr = OxmlElement("w:pPr")
        tabs = OxmlElement("w:tabs")
        tab = OxmlElement("w:tab")
        tab.set(qn("w:val"), "num")
        tab.set(
            qn("w:pos"),
            str(STYLE["lists"]["text_dxa"] + level * 360),
        )
        tabs.append(tab)
        p_pr.append(tabs)
        ind = OxmlElement("w:ind")
        ind.set(
            qn("w:left"),
            str(STYLE["lists"]["text_dxa"] + level * 360),
        )
        ind.set(qn("w:hanging"), str(STYLE["lists"]["hanging_dxa"]))
        p_pr.append(ind)
        lvl.append(p_pr)
        r_pr = OxmlElement("w:rPr")
        fonts = OxmlElement("w:rFonts")
        for attribute in ("ascii", "hAnsi", "eastAsia", "cs"):
            fonts.set(qn(f"w:{attribute}"), STYLE["body"]["font"])
        r_pr.append(fonts)
        lvl.append(r_pr)
        abstract.append(lvl)
    numbering.append(abstract)
    return abstract_id


def _add_number_instance(numbering, abstract_id: int) -> int:
    num_id = _next_numbering_id(numbering)
    num = OxmlElement("w:num")
    num.set(qn("w:numId"), str(num_id))
    abstract_ref = OxmlElement("w:abstractNumId")
    abstract_ref.set(qn("w:val"), str(abstract_id))
    num.append(abstract_ref)
    numbering.append(num)
    return num_id


def _apply_numbering(paragraph, num_id: int, level: int) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    num_pr = p_pr.find(qn("w:numPr"))
    if num_pr is None:
        num_pr = OxmlElement("w:numPr")
        p_pr.append(num_pr)
    ilvl = OxmlElement("w:ilvl")
    ilvl.set(qn("w:val"), str(min(level, 2)))
    num_id_element = OxmlElement("w:numId")
    num_id_element.set(qn("w:val"), str(num_id))
    num_pr.append(ilvl)
    num_pr.append(num_id_element)


def _display_width(text: str) -> int:
    return sum(
        2 if unicodedata.east_asian_width(character) in "WFA" else 1
        for character in text
    )


def _column_widths(rows: list[list[str]], total_width: int) -> list[int]:
    columns = max(len(row) for row in rows)
    minimum = 560 if columns <= 8 else max(360, total_width // (columns * 2))
    weights: list[int] = []
    for index in range(columns):
        content_width = max(
            (_display_width(row[index]) if index < len(row) else 0 for row in rows),
            default=1,
        )
        weights.append(max(8, min(content_width, 54)))
    remaining = total_width - minimum * columns
    if remaining < 0:
        widths = [total_width // columns] * columns
    else:
        total_weight = sum(weights)
        widths = [minimum + remaining * weight // total_weight for weight in weights]
    widths[-1] += total_width - sum(widths)
    return widths


def _get_or_add(parent, tag: str) -> OxmlElement:
    element = parent.find(qn(tag))
    if element is None:
        element = OxmlElement(tag)
        parent.append(element)
    return element


def _set_cell_margins(table) -> None:
    top, start, bottom, end = STYLE["table"]["cell_margin_dxa"]
    tbl_cell_mar = _get_or_add(table._tbl.tblPr, "w:tblCellMar")
    for name, value in (
        ("top", top),
        ("start", start),
        ("bottom", bottom),
        ("end", end),
    ):
        margin = _get_or_add(tbl_cell_mar, f"w:{name}")
        margin.set(qn("w:w"), str(value))
        margin.set(qn("w:type"), "dxa")


def _set_table_geometry(table, widths: list[int]) -> None:
    total_width = sum(widths)
    table.autofit = False
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    tbl_pr = table._tbl.tblPr
    tbl_width = _get_or_add(tbl_pr, "w:tblW")
    tbl_width.set(qn("w:w"), str(total_width))
    tbl_width.set(qn("w:type"), "dxa")
    tbl_indent = _get_or_add(tbl_pr, "w:tblInd")
    tbl_indent.set(qn("w:w"), str(STYLE["table"]["indent_dxa"]))
    tbl_indent.set(qn("w:type"), "dxa")
    layout = _get_or_add(tbl_pr, "w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    _set_cell_margins(table)

    for grid_column, width in zip(table._tbl.tblGrid.gridCol_lst, widths):
        grid_column.set(qn("w:w"), str(width))
    for row in table.rows:
        for cell, width in zip(row.cells, widths):
            cell.width = Twips(width)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            tc_width = _get_or_add(cell._tc.get_or_add_tcPr(), "w:tcW")
            tc_width.set(qn("w:w"), str(width))
            tc_width.set(qn("w:type"), "dxa")


def _shade_cell(cell, fill: str) -> None:
    shading = _get_or_add(cell._tc.get_or_add_tcPr(), "w:shd")
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:color"), "auto")
    shading.set(qn("w:fill"), fill)


def _add_table(doc: DocumentObject, rows: list[list[str]], content_width: int):
    columns = max(len(row) for row in rows)
    normalized_rows = [row + [""] * (columns - len(row)) for row in rows]
    table = doc.add_table(rows=len(normalized_rows), cols=columns)
    table.style = "Table Grid"
    widths = _column_widths(normalized_rows, content_width)
    _set_table_geometry(table, widths)

    header_property = OxmlElement("w:tblHeader")
    header_property.set(qn("w:val"), "true")
    table.rows[0]._tr.get_or_add_trPr().append(header_property)
    for row_index, (word_row, data_row) in enumerate(
        zip(table.rows, normalized_rows)
    ):
        for column_index, (cell, value) in enumerate(zip(word_row.cells, data_row)):
            paragraph = cell.paragraphs[0]
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.line_spacing = 1.15
            paragraph.paragraph_format.widow_control = True
            paragraph.alignment = (
                WD_ALIGN_PARAGRAPH.CENTER
                if row_index == 0 or _display_width(value) <= 12
                else WD_ALIGN_PARAGRAPH.LEFT
            )
            _add_inline_runs(
                paragraph,
                value,
                font_name=STYLE["table"]["font"],
                size_pt=STYLE["table"]["size_pt"],
                force_bold=row_index == 0,
            )
            if row_index == 0:
                _shade_cell(cell, STYLE["table"]["header_fill"])
    return table


def _add_page_field(paragraph) -> None:
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    prefix = paragraph.add_run("第 ")
    _set_run_font(prefix, "宋体", 9)
    field_run = paragraph.add_run()
    _set_run_font(field_run, "宋体", 9)
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    field_run._r.append(begin)
    instruction = OxmlElement("w:instrText")
    instruction.set(qn("xml:space"), "preserve")
    instruction.text = " PAGE "
    field_run._r.append(instruction)
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    field_run._r.append(separate)
    cached = OxmlElement("w:t")
    cached.text = "1"
    field_run._r.append(cached)
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    field_run._r.append(end)
    suffix = paragraph.add_run(" 页")
    _set_run_font(suffix, "宋体", 9)


def _configure_header_footer(doc: DocumentObject) -> None:
    for section in doc.sections:
        header = section.header
        paragraph = header.paragraphs[0]
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.space_after = Pt(0)
        run = paragraph.add_run("围栏施工合同")
        _set_run_font(run, "宋体", 9)
        footer = section.footer
        footer_paragraph = footer.paragraphs[0]
        footer_paragraph.paragraph_format.space_before = Pt(0)
        footer_paragraph.paragraph_format.space_after = Pt(0)
        _add_page_field(footer_paragraph)


def _add_heading(
    doc: DocumentObject,
    block: Block,
    *,
    first: bool,
    document_level: int = 1,
):
    if first:
        paragraph = doc.add_paragraph(style="Title")
        _add_inline_runs(
            paragraph,
            str(block.payload),
            font_name=STYLE["title"]["font"],
            size_pt=STYLE["title"]["size_pt"],
            force_bold=True,
        )
        return paragraph
    style_level = min(3, max(1, document_level))
    paragraph = doc.add_paragraph(style=f"Heading {style_level}")
    token = STYLE[f"h{style_level}"]
    _add_inline_runs(
        paragraph,
        str(block.payload),
        font_name=token["font"],
        size_pt=token["size_pt"],
        force_bold=True,
    )
    if _ATTACHMENT_RE.match(str(block.payload)):
        paragraph.paragraph_format.page_break_before = True
    return paragraph


def _group_party_form_tables(blocks: list[Block]) -> list[Block]:
    """Represent the two party-information forms as genuine form tables."""
    grouped: list[Block] = []
    index = 0
    while index < len(blocks):
        block = blocks[index]
        grouped.append(block)
        index += 1
        if block.kind != "heading" or str(block.payload) not in _PARTY_HEADINGS:
            continue
        rows: list[list[str]] = []
        while index < len(blocks):
            candidate = blocks[index]
            if candidate.kind != "paragraph" or "：" not in str(candidate.payload):
                break
            label, value = str(candidate.payload).split("：", 1)
            rows.append([f"{label}：", value])
            index += 1
        if rows:
            grouped.append(Block("table", 0, rows))
    return grouped


def _atomic_save_docx(doc: DocumentObject, output: Path) -> None:
    output.parent.mkdir(parents=True, exist_ok=True)
    temp_path: Path | None = None
    try:
        with NamedTemporaryFile(
            dir=output.parent,
            prefix=f".{output.name}.",
            suffix=".docx",
            delete=False,
        ) as temp_file:
            temp_path = Path(temp_file.name)
        doc.save(temp_path)
        os.replace(temp_path, output)
        temp_path = None
    finally:
        if temp_path is not None:
            temp_path.unlink(missing_ok=True)


def build_docx(text: str, output: Path) -> Path:
    """Build the publication DOCX from normalized Markdown text."""
    output = Path(output)
    blocks = _group_party_form_tables(parse_markdown_blocks(text))
    doc = Document()
    doc.core_properties.title = "围栏施工合同V1.0正式版"
    doc.core_properties.author = ""
    doc.core_properties.last_modified_by = ""
    content_width = _configure_section(doc)
    _configure_styles(doc)
    _configure_header_footer(doc)

    numbering = doc.part.numbering_part.element
    numbered_abstract = _add_abstract_numbering(numbering, bullet=False)
    bullet_abstract = _add_abstract_numbering(numbering, bullet=True)
    numbered_num_id: int | None = None
    bullet_num_id = _add_number_instance(numbering, bullet_abstract)
    signature_paragraphs = []
    signature_mode = False
    first_heading = True
    in_attachment = False

    for block in blocks:
        if block.kind == "horizontal_rule":
            if signature_mode and signature_paragraphs:
                signature_paragraphs[-1].paragraph_format.keep_with_next = False
            signature_mode = False
            continue
        if block.kind == "heading":
            if signature_mode and signature_paragraphs:
                signature_paragraphs[-1].paragraph_format.keep_with_next = False
            signature_mode = False
            if _ATTACHMENT_RE.match(str(block.payload)):
                in_attachment = True
            document_level = (
                block.level if in_attachment else max(1, block.level - 1)
            )
            paragraph = _add_heading(
                doc,
                block,
                first=first_heading,
                document_level=document_level,
            )
            first_heading = False
            numbered_num_id = None
        elif block.kind == "table":
            _add_table(doc, block.payload, content_width)  # type: ignore[arg-type]
            continue
        elif block.kind in ("numbered_list", "bullet_list"):
            if block.kind == "numbered_list":
                if numbered_num_id is None:
                    numbered_num_id = _add_number_instance(
                        numbering, numbered_abstract
                    )
                num_id = numbered_num_id
                style_name = "Contract Numbered List"
            else:
                num_id = bullet_num_id
                style_name = "Contract Bullet List"
            paragraph = doc.add_paragraph(style=style_name)
            _apply_numbering(paragraph, num_id, block.level)
            _add_inline_runs(paragraph, str(block.payload))
            paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        else:
            paragraph_style = (
                "Contract Subtitle"
                if str(block.payload) == "**V1.0正式版**"
                else "Normal"
            )
            paragraph = doc.add_paragraph(style=paragraph_style)
            _add_inline_runs(paragraph, str(block.payload))
            if paragraph_style == "Normal":
                paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

        if paragraph.text == _SIGNATURE_MARKER:
            paragraph.paragraph_format.page_break_before = True
            signature_mode = True
        if paragraph.text == "补充要求：":
            paragraph.paragraph_format.keep_with_next = True
        if signature_mode:
            paragraph.paragraph_format.keep_with_next = True
            paragraph.paragraph_format.keep_together = True
            signature_paragraphs.append(paragraph)

    if signature_mode and signature_paragraphs:
        signature_paragraphs[-1].paragraph_format.keep_with_next = False
    _atomic_save_docx(doc, output)
    return output


def audit_docx(path: Path) -> dict[str, int]:
    """Return deterministic publication-layout and package integrity counts."""
    doc = Document(path)
    geometry_errors = 0
    repeating_headers = 0
    fixed_row_heights = 0
    for table in doc.tables:
        tbl_pr = table._tbl.tblPr
        tbl_width = tbl_pr.find(qn("w:tblW"))
        layout = tbl_pr.find(qn("w:tblLayout"))
        indent = tbl_pr.find(qn("w:tblInd"))
        grid_widths = [
            int(column.get(qn("w:w")))
            for column in table._tbl.tblGrid.gridCol_lst
        ]
        width_value = (
            int(tbl_width.get(qn("w:w")))
            if tbl_width is not None and tbl_width.get(qn("w:w"))
            else -1
        )
        if (
            tbl_width is None
            or tbl_width.get(qn("w:type")) != "dxa"
            or layout is None
            or layout.get(qn("w:type")) != "fixed"
            or indent is None
            or indent.get(qn("w:w")) != str(STYLE["table"]["indent_dxa"])
            or sum(grid_widths) != width_value
        ):
            geometry_errors += 1
        for row in table.rows:
            cell_widths = []
            for cell in row.cells:
                tc_width = cell._tc.get_or_add_tcPr().find(qn("w:tcW"))
                if tc_width is None or tc_width.get(qn("w:type")) != "dxa":
                    cell_widths.append(-1)
                else:
                    cell_widths.append(int(tc_width.get(qn("w:w"))))
            if cell_widths != grid_widths:
                geometry_errors += 1
        if table.rows[0]._tr.get_or_add_trPr().find(qn("w:tblHeader")) is not None:
            repeating_headers += 1
        fixed_row_heights += len(table._tbl.findall(".//" + qn("w:trHeight")))

    missing_east_asia = 0
    for run in doc._element.findall(".//" + qn("w:r")):
        if not run.findall(".//" + qn("w:t")):
            continue
        r_pr = run.find(qn("w:rPr"))
        r_fonts = r_pr.find(qn("w:rFonts")) if r_pr is not None else None
        if r_fonts is None or not r_fonts.get(qn("w:eastAsia")):
            missing_east_asia += 1

    document_xml = doc._element.xml
    comments = 0
    tracked_changes = document_xml.count("<w:ins") + document_xml.count("<w:del")
    with ZipFile(path) as package:
        names = set(package.namelist())
        if "word/comments.xml" in names:
            comments_xml = package.read("word/comments.xml").decode("utf-8")
            comments = comments_xml.count("<w:comment ")
    page_breaks = document_xml.count('w:pageBreakBefore') + document_xml.count(
        'w:type="page"'
    )
    heading_count = sum(
        1
        for paragraph in doc.paragraphs
        if paragraph.style.name in {"Title", "Heading 1", "Heading 2", "Heading 3"}
    )
    return {
        "sections": len(doc.sections),
        "paragraphs": len(doc.paragraphs),
        "headings": heading_count,
        "tables": len(doc.tables),
        "repeating_table_headers": repeating_headers,
        "page_breaks": page_breaks,
        "page_fields": sum(
            section.footer._element.xml.count(" PAGE ") for section in doc.sections
        ),
        "geometry_errors": geometry_errors,
        "fixed_row_heights": fixed_row_heights,
        "missing_east_asia": missing_east_asia,
        "comments": comments,
        "tracked_changes": tracked_changes,
    }


def normalize_contract_text(source: str) -> str:
    canonical_source = source.replace("\r\n", "\n").replace("\r", "\n")
    title_matches = TITLE_PATTERN.findall(source)
    if len(title_matches) != 1:
        raise ValueError(
            f"V1.0 revision title expected exactly once, found {len(title_matches)}"
        )
    for old, _new, expected_count in RELEASE_REPLACEMENTS:
        actual_count = source.count(old)
        if actual_count != expected_count:
            raise ValueError(
                f"approved replacement {old!r} expected {expected_count}, "
                f"found {actual_count}"
            )

    text = source.replace(title_matches[0], "**V1.0正式版**", 1)
    for old, new, _expected_count in RELEASE_REPLACEMENTS:
        text = text.replace(old, new)
    residue = [item for item in FORBIDDEN_RELEASE_RESIDUE if item in text]
    temperature_residue = FORBIDDEN_TEMPERATURE_PATTERN.search(
        unicodedata.normalize("NFKC", text)
    )
    if temperature_residue:
        residue.append(temperature_residue.group(0))
    if residue:
        raise ValueError(f"release residue: {residue}")
    source_text_sha256 = sha256(canonical_source.encode("utf-8")).hexdigest().upper()
    if source_text_sha256 != V10_SOURCE_TEXT_SHA256:
        raise ValueError(
            "source text SHA256 mismatch: "
            f"expected {V10_SOURCE_TEXT_SHA256}, found {source_text_sha256}"
        )
    return text


def extract_contract_facts(text: str) -> dict[str, str]:
    facts: dict[str, str] = {}
    for key, value, anchors in FACT_SPECS:
        for anchor in anchors:
            count = text.count(anchor)
            if count != 1:
                raise ValueError(
                    f"{key} anchor expected exactly once, found {count}: {anchor}"
                )
        facts[key] = value
    actual_sha256 = sha256(text.encode("utf-8")).hexdigest().upper()
    if actual_sha256 != APPROVED_NORMALIZED_SHA256:
        raise ValueError(
            "normalized text SHA256 mismatch: "
            f"expected {APPROVED_NORMALIZED_SHA256}, got {actual_sha256}"
        )
    return facts


def _is_within(path: Path, parent: Path) -> bool:
    return path == parent or parent in path.parents


def validate_output_path(output_path: Path) -> Path:
    resolved = output_path.resolve()
    protected = (
        resolved in PROTECTED_INPUTS
        or resolved.suffix.lower() in PROTECTED_DRAWING_SUFFIXES
        or any(
            _is_within(resolved, drawing_root)
            for drawing_root in PROTECTED_DRAWING_ROOTS
        )
    )
    allowed = resolved != ALLOWED_OUTPUT_ROOT and _is_within(
        resolved, ALLOWED_OUTPUT_ROOT
    )
    if protected or not allowed:
        raise ValueError(
            "output must resolve inside workspace tmp/contract-v10/ "
            "and must not target protected inputs or drawings"
        )
    return resolved


def validate_docx_output_path(output_path: Path) -> Path:
    resolved = output_path.resolve()
    allowed = resolved == DEFAULT_DOCX.resolve() or (
        resolved.suffix.lower() == ".docx"
        and resolved != ALLOWED_OUTPUT_ROOT
        and _is_within(resolved, ALLOWED_OUTPUT_ROOT)
    )
    protected = (
        resolved in PROTECTED_INPUTS
        or any(
            _is_within(resolved, drawing_root)
            for drawing_root in PROTECTED_DRAWING_ROOTS
        )
    )
    if not allowed or protected:
        raise ValueError(
            "DOCX output must be the V1.0 formal release path or resolve inside "
            "workspace tmp/contract-v10/ with a .docx suffix"
        )
    return resolved


def _read_verified_source(source_path: Path) -> str:
    source_bytes = source_path.read_bytes()
    actual_sha256 = sha256(source_bytes).hexdigest().upper()
    if actual_sha256 != V10_SOURCE_SHA256:
        raise ValueError(
            "V1.0 source SHA256 mismatch: "
            f"expected {V10_SOURCE_SHA256}, got {actual_sha256}"
        )
    source = source_bytes.decode("utf-8")
    return source.replace("\r\n", "\n").replace("\r", "\n")


def _atomic_write_lf(output_path: Path, text: str) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    temp_path: Path | None = None
    try:
        with NamedTemporaryFile(
            mode="w",
            encoding="utf-8",
            newline="\n",
            dir=output_path.parent,
            prefix=f".{output_path.name}.",
            suffix=".tmp",
            delete=False,
        ) as temp_file:
            temp_path = Path(temp_file.name)
            temp_file.write(text)
        os.replace(temp_path, output_path)
        temp_path = None
    finally:
        if temp_path is not None:
            temp_path.unlink(missing_ok=True)


def build_normalized_release(source_path: Path, output_path: Path) -> dict[str, str]:
    resolved_output = validate_output_path(output_path)
    source = _read_verified_source(source_path)
    normalized = normalize_contract_text(source)
    facts = extract_contract_facts(normalized)
    _atomic_write_lf(resolved_output, normalized)
    return facts


def _single_line_error(error: BaseException) -> str:
    message = " ".join(str(error).splitlines()).strip()
    return message or type(error).__name__


def main(
    argv: list[str] | None = None,
    *,
    source_path: Path | None = None,
) -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--normalize-only", action="store_true")
    parser.add_argument("--output", type=Path)
    parser.add_argument("--docx", type=Path)
    args = parser.parse_args(argv)
    try:
        if args.docx is not None:
            if args.normalize_only or args.output is not None:
                raise ValueError("--docx cannot be combined with normalization options")
            source = _read_verified_source(source_path or DEFAULT_SOURCE)
            normalized = normalize_contract_text(source)
            extract_contract_facts(normalized)
            docx_output = validate_docx_output_path(args.docx)
            build_docx(normalized, docx_output)
            audit = audit_docx(docx_output)
            failed_checks = {
                key: audit[key]
                for key in (
                    "geometry_errors",
                    "fixed_row_heights",
                    "missing_east_asia",
                    "comments",
                    "tracked_changes",
                )
                if audit[key]
            }
            if failed_checks:
                raise ValueError(f"DOCX audit failed: {failed_checks}")
        else:
            if not args.normalize_only or args.output is None:
                raise ValueError("--normalize-only requires --output")
            build_normalized_release(source_path or DEFAULT_SOURCE, args.output)
    except (OSError, UnicodeError, ValueError) as error:
        print(f"error: {_single_line_error(error)}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
