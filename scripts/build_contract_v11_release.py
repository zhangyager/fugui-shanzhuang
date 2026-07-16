from __future__ import annotations

import argparse
import os
import re
from hashlib import sha256
from pathlib import Path
from tempfile import NamedTemporaryFile, TemporaryDirectory
from zipfile import ZipFile

from docx import Document
from docx.document import Document as DocumentObject
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

try:
    from scripts import build_contract_v10_release as layout
except ImportError:  # Direct execution from the scripts directory.
    import build_contract_v10_release as layout


ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "围栏工程" / "围栏工程施工合同1.1.md"
OUTPUT = ROOT / "output" / "contract-v11" / "围栏工程施工合同1.1正式版.docx"
DRAWING_DIR = ROOT / "tmp" / "contract-v11" / "drawings"
SOURCE_TEXT_SHA256 = "158EF026327E66ACECE9A00B3D501F7654EF680D6B53EC87CE0041AE81BD7A95"

DRAWINGS = [
    ("J-01", "围栏标准立面及材料构造图", DRAWING_DIR / "J-01.png"),
    ("J-02", "普通基础及连接节点图", DRAWING_DIR / "J-02.png"),
    ("J-03", "特殊节点适用条件及验收控制图", DRAWING_DIR / "J-03.png"),
]

FORBIDDEN_RESIDUE = (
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
)

FACTS = {
    "base_price": ("294,523.16元", 7),
    "length": ("888.00米", 2),
    "unit_price": ("331.67元/米", 2),
    "temperature": ("−40℃至+43℃", 3),
    "steel": ("Q355E", 10),
    "retention": ("质量保证金3%", 1),
    "natural_person": ("甲方为自然人", 2),
    "drawings": ("合同施工图", 5),
}


def _normalized(text: str) -> str:
    return text.replace("\r\n", "\n").replace("\r", "\n")


def validate_contract_text(text: str) -> dict[str, str]:
    canonical = _normalized(text)
    digest = sha256(canonical.encode("utf-8")).hexdigest().upper()
    if digest != SOURCE_TEXT_SHA256:
        raise ValueError(
            "1.1合同正文校验值不一致："
            f"预期{SOURCE_TEXT_SHA256}，实际{digest}"
        )
    residue = [item for item in FORBIDDEN_RESIDUE if item in canonical]
    if residue:
        raise ValueError(f"发现不应出现在正式版中的文字：{residue}")
    extracted: dict[str, str] = {}
    for key, (anchor, minimum_count) in FACTS.items():
        actual = canonical.count(anchor)
        if actual < minimum_count:
            raise ValueError(
                f"合同事实锚点不足：{key}，"
                f"要求至少{minimum_count}处，实际{actual}处"
            )
        extracted[key] = anchor
    if canonical.count("# 围栏工程施工合同") != 1:
        raise ValueError("合同主标题必须且只能出现一次")
    if canonical.count("**1.1正式版**") != 1:
        raise ValueError("1.1正式版标识必须且只能出现一次")
    return extracted


def _set_run_font(run, name: str, size: float, *, bold: bool = False) -> None:
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor(0, 0, 0)
    r_pr = run._element.get_or_add_rPr()
    fonts = r_pr.get_or_add_rFonts()
    for attribute in ("ascii", "hAnsi", "eastAsia", "cs"):
        fonts.set(qn(f"w:{attribute}"), name)


def _set_page_field(paragraph) -> None:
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


def _add_number_instance_with_restart(numbering, abstract_id: int) -> int:
    """Create a list instance that Word must restart at 1 for each article."""
    num_id = layout._next_numbering_id(numbering)
    num = OxmlElement("w:num")
    num.set(qn("w:numId"), str(num_id))
    abstract_ref = OxmlElement("w:abstractNumId")
    abstract_ref.set(qn("w:val"), str(abstract_id))
    num.append(abstract_ref)
    for level in range(3):
        override = OxmlElement("w:lvlOverride")
        override.set(qn("w:ilvl"), str(level))
        start = OxmlElement("w:startOverride")
        start.set(qn("w:val"), "1")
        override.append(start)
        num.append(override)
    numbering.append(num)
    return num_id


def _configure_contract_identity(doc: DocumentObject) -> None:
    doc.core_properties.title = "围栏工程施工合同1.1正式版"
    doc.core_properties.subject = "围栏工程施工合同及合同施工图"
    doc.core_properties.author = ""
    doc.core_properties.last_modified_by = ""
    doc.core_properties.comments = ""
    doc.core_properties.keywords = ""

    for section in doc.sections:
        header = section.header
        header.is_linked_to_previous = False
        paragraph = header.paragraphs[0]
        paragraph.clear()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.space_after = Pt(0)
        run = paragraph.add_run("围栏工程施工合同")
        _set_run_font(run, "宋体", 9)

        footer = section.footer
        footer.is_linked_to_previous = False
        footer_paragraph = footer.paragraphs[0]
        footer_paragraph.clear()
        footer_paragraph.paragraph_format.space_before = Pt(0)
        footer_paragraph.paragraph_format.space_after = Pt(0)
        _set_page_field(footer_paragraph)


def _postprocess_body(doc: DocumentObject) -> None:
    for paragraph in doc.paragraphs:
        text = paragraph.text.strip()
        if text == "1.1正式版":
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            paragraph.paragraph_format.space_after = Pt(12)
            for run in paragraph.runs:
                _set_run_font(run, "黑体", 12, bold=True)
        if text == "付款路径选择（仅勾选一项）：":
            paragraph.paragraph_format.page_break_before = True
            paragraph.paragraph_format.keep_with_next = True
        if text.startswith("附件") and paragraph.style.name.startswith("Heading"):
            paragraph.paragraph_format.page_break_before = True
            paragraph.paragraph_format.keep_with_next = True


def _configure_drawing_section(section) -> None:
    section.start_type = WD_SECTION.NEW_PAGE
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width = Mm(420)
    section.page_height = Mm(297)
    section.left_margin = Mm(10)
    section.right_margin = Mm(10)
    section.top_margin = Mm(5)
    section.bottom_margin = Mm(5)
    section.header_distance = Mm(2.5)
    section.footer_distance = Mm(2.5)


def _add_drawing_section(
    doc: DocumentObject,
    code: str,
    title: str,
    image_path: Path,
) -> None:
    if not image_path.exists() or image_path.stat().st_size < 50_000:
        raise FileNotFoundError(f"施工图预览不存在或不完整：{image_path}")
    section = doc.add_section(WD_SECTION.NEW_PAGE)
    _configure_drawing_section(section)

    title_paragraph = doc.add_paragraph()
    title_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_paragraph.paragraph_format.space_before = Pt(0)
    title_paragraph.paragraph_format.space_after = Pt(1)
    title_run = title_paragraph.add_run(f"{code}　{title}")
    _set_run_font(title_run, "黑体", 10, bold=True)

    note = doc.add_paragraph()
    note.alignment = WD_ALIGN_PARAGRAPH.CENTER
    note.paragraph_format.space_before = Pt(0)
    note.paragraph_format.space_after = Pt(1)
    note_run = note.add_run("原图A1，本页按比例缩印；施工尺寸以标注数值为准。")
    _set_run_font(note_run, "宋体", 8)

    image_paragraph = doc.add_paragraph()
    image_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    image_paragraph.paragraph_format.space_before = Pt(0)
    image_paragraph.paragraph_format.space_after = Pt(0)
    image_paragraph.paragraph_format.line_spacing = 1
    # Word reserves additional line-box height around inline drawings; 360 mm
    # keeps the A1 image, title and note together on one A3 landscape page.
    image_paragraph.add_run().add_picture(str(image_path), width=Mm(360))


def _atomic_save(doc: DocumentObject, output: Path) -> None:
    output.parent.mkdir(parents=True, exist_ok=True)
    temp_path: Path | None = None
    try:
        with NamedTemporaryFile(
            dir=output.parent,
            prefix=f".{output.stem}.",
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


def _assert_clean_package(path: Path) -> None:
    with ZipFile(path) as package:
        xml = "\n".join(
            package.read(name).decode("utf-8", errors="ignore")
            for name in package.namelist()
            if name.endswith(".xml")
        )
        media = [
            name for name in package.namelist() if name.startswith("word/media/")
        ]
    residue = [item for item in FORBIDDEN_RESIDUE if item in xml]
    if residue:
        raise ValueError(f"DOCX包中发现旧文字残留：{residue}")
    if (
        re.search(r"<w:(?:ins|del)(?:\s|>)", xml)
        or "word/comments.xml" in xml
    ):
        raise ValueError("DOCX包中存在批注或修订痕迹")
    expected_media = 3 if len(Document(path).sections) == 4 else 0
    if len(media) != expected_media:
        raise ValueError(
            f"DOCX图片数量不正确：预期{expected_media}，实际{len(media)}"
        )


def build_docx(
    text: str,
    output: Path,
    *,
    include_drawings: bool = True,
) -> Path:
    validate_contract_text(text)
    canonical = _normalized(text)
    output = Path(output)

    # Reuse the proven Markdown/table/numbering publication engine, with the
    # 1.1 attachment range widened to include the drawing directory.
    original_attachment_pattern = layout._ATTACHMENT_RE
    original_party_headings = layout._PARTY_HEADINGS
    original_add_number_instance = layout._add_number_instance
    try:
        layout._ATTACHMENT_RE = re.compile(r"^附件[1-4][　\s]")
        layout._PARTY_HEADINGS = {"甲方（发包人）", "乙方（承包人）"}
        layout._add_number_instance = _add_number_instance_with_restart
        with TemporaryDirectory() as temp_dir:
            base_path = Path(temp_dir) / "body.docx"
            layout.build_docx(canonical, base_path)
            doc = Document(base_path)
    finally:
        layout._ATTACHMENT_RE = original_attachment_pattern
        layout._PARTY_HEADINGS = original_party_headings
        layout._add_number_instance = original_add_number_instance

    _postprocess_body(doc)
    _configure_contract_identity(doc)
    if include_drawings:
        for code, title, image_path in DRAWINGS:
            _add_drawing_section(doc, code, title, image_path)
        _configure_contract_identity(doc)

    _atomic_save(doc, output)
    _assert_clean_package(output)
    return output


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--source", type=Path, default=SOURCE)
    parser.add_argument("--output", type=Path, default=OUTPUT)
    parser.add_argument("--body-only", action="store_true")
    args = parser.parse_args(argv)
    try:
        text = args.source.read_text(encoding="utf-8")
        build_docx(text, args.output, include_drawings=not args.body_only)
    except (OSError, UnicodeError, ValueError) as error:
        print(f"error: {' '.join(str(error).splitlines())}")
        return 1
    print(args.output)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
