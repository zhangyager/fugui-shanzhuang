from __future__ import annotations

import argparse
import os
from pathlib import Path
from tempfile import NamedTemporaryFile

import pypdfium2 as pdfium
from PIL import Image, ImageChops, ImageDraw, ImageFont
from pypdf import PdfReader, PdfWriter
from reportlab.lib.pagesizes import A1, A4, landscape


ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "output" / "contract-v11"
TMP = ROOT / "tmp" / "contract-v11"
BODY_PDF = TMP / "围栏工程施工合同1.1正文.pdf"
DOCX_REVIEW_PDF = TMP / "围栏工程施工合同1.1_DOCX审阅版.pdf"
DRAWINGS_PDF = OUT / "围栏工程合同施工图1.1.pdf"
FORMAL_PDF = OUT / "围栏工程施工合同1.1正式版.pdf"
RENDER_ROOT = TMP / "render"
FONT_PATH = Path(r"C:\Windows\Fonts\simhei.ttf")


def _near(actual: float, expected: float, tolerance: float = 2) -> bool:
    return abs(actual - expected) < tolerance


def _validate_inputs() -> tuple[PdfReader, PdfReader, PdfReader]:
    for path in (BODY_PDF, DOCX_REVIEW_PDF, DRAWINGS_PDF):
        if not path.exists() or path.stat().st_size < 50_000:
            raise FileNotFoundError(f"缺少PDF输入或文件不完整：{path}")
    body = PdfReader(BODY_PDF)
    review = PdfReader(DOCX_REVIEW_PDF)
    drawings = PdfReader(DRAWINGS_PDF)
    if len(review.pages) != len(body.pages) + 3:
        raise ValueError(
            "DOCX实际分页不正确："
            f"正文{len(body.pages)}页，完整DOCX导出{len(review.pages)}页"
        )
    if len(drawings.pages) != 3:
        raise ValueError(f"合同施工图应为3页，实际{len(drawings.pages)}页")

    a4w, a4h = A4
    for index, page in enumerate(body.pages, 1):
        width = float(page.mediabox.width)
        height = float(page.mediabox.height)
        if not (_near(width, a4w) and _near(height, a4h)):
            raise ValueError(f"正文第{index}页不是A4竖向页面：{width}×{height}")
    a1w, a1h = landscape(A1)
    for index, page in enumerate(drawings.pages, 1):
        width = float(page.mediabox.width)
        height = float(page.mediabox.height)
        if not (_near(width, a1w) and _near(height, a1h)):
            raise ValueError(f"图纸第{index}页不是A1横向页面：{width}×{height}")
    return body, review, drawings


def build_formal_pdf(output: Path = FORMAL_PDF) -> Path:
    body, _review, drawings = _validate_inputs()
    writer = PdfWriter()
    for page in body.pages:
        writer.add_page(page)
    for page in drawings.pages:
        writer.add_page(page)
    writer.add_metadata(
        {
            "/Title": "围栏工程施工合同1.1正式版",
            "/Subject": "合同正文及J-01、J-02、J-03合同施工图",
            "/Author": "合同双方",
            "/Keywords": "围栏工程;施工合同;合同施工图;Q355E;-40℃",
        }
    )
    output.parent.mkdir(parents=True, exist_ok=True)
    temp_path: Path | None = None
    try:
        with NamedTemporaryFile(
            dir=output.parent,
            prefix=f".{output.stem}.",
            suffix=".pdf",
            delete=False,
        ) as temp_file:
            temp_path = Path(temp_file.name)
        with temp_path.open("wb") as handle:
            writer.write(handle)
        os.replace(temp_path, output)
        temp_path = None
    finally:
        if temp_path is not None:
            temp_path.unlink(missing_ok=True)
    return output


def render_pdf(path: Path, output_dir: Path, *, scale: float = 1.5) -> list[Path]:
    output_dir.mkdir(parents=True, exist_ok=True)
    document = pdfium.PdfDocument(str(path))
    rendered: list[Path] = []
    for index in range(len(document)):
        page = document[index]
        bitmap = page.render(scale=scale)
        image = bitmap.to_pil().convert("RGB")
        target = output_dir / f"page-{index + 1:03d}.png"
        image.save(target, "PNG", optimize=True)
        rendered.append(target)
        bitmap.close()
        page.close()
    document.close()
    return rendered


def _contact_sheet(
    pages: list[Path],
    target: Path,
    *,
    label: str,
    start_page: int,
) -> None:
    font = ImageFont.truetype(str(FONT_PATH), 22) if FONT_PATH.exists() else ImageFont.load_default()
    card_w, card_h = 900, 720
    canvas = Image.new("RGB", (card_w * 2, card_h * 2), "white")
    draw = ImageDraw.Draw(canvas)
    for slot, page_path in enumerate(pages):
        image = Image.open(page_path).convert("RGB")
        image.thumbnail((card_w - 30, card_h - 55), Image.Resampling.LANCZOS)
        x0 = (slot % 2) * card_w
        y0 = (slot // 2) * card_h
        x = x0 + (card_w - image.width) // 2
        y = y0 + 38 + (card_h - 48 - image.height) // 2
        canvas.paste(image, (x, y))
        draw.text(
            (x0 + 14, y0 + 8),
            f"{label}  第{start_page + slot}页",
            fill="#1D4E89",
            font=font,
        )
        draw.rectangle(
            (x0 + 4, y0 + 4, x0 + card_w - 5, y0 + card_h - 5),
            outline="#AAB4BF",
            width=2,
        )
    target.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(target, "PNG", optimize=True)


def build_contact_sheets(
    pages: list[Path],
    output_dir: Path,
    *,
    label: str,
) -> list[Path]:
    sheets: list[Path] = []
    for offset in range(0, len(pages), 4):
        target = output_dir / f"sheet-{offset // 4 + 1:02d}.png"
        _contact_sheet(
            pages[offset : offset + 4],
            target,
            label=label,
            start_page=offset + 1,
        )
        sheets.append(target)
    return sheets


def compare_body_renders(
    docx_pages: list[Path],
    formal_pages: list[Path],
    body_count: int,
) -> dict[str, int]:
    different_pages = 0
    max_bbox_area = 0
    for index in range(body_count):
        left = Image.open(docx_pages[index]).convert("RGB")
        right = Image.open(formal_pages[index]).convert("RGB")
        if left.size != right.size:
            different_pages += 1
            continue
        bbox = ImageChops.difference(left, right).getbbox()
        if bbox is not None:
            different_pages += 1
            max_bbox_area = max(
                max_bbox_area,
                (bbox[2] - bbox[0]) * (bbox[3] - bbox[1]),
            )
    return {
        "body_pages": body_count,
        "different_pages": different_pages,
        "max_difference_bbox_area": max_bbox_area,
    }


def render_and_audit(formal_pdf: Path = FORMAL_PDF) -> dict[str, int]:
    body_count = len(PdfReader(BODY_PDF).pages)
    docx_pages = render_pdf(DOCX_REVIEW_PDF, RENDER_ROOT / "docx")
    formal_pages = render_pdf(formal_pdf, RENDER_ROOT / "formal-pdf")
    if len(docx_pages) != len(formal_pages):
        raise ValueError(
            f"两个成品的总页数不一致：DOCX={len(docx_pages)}，PDF={len(formal_pages)}"
        )
    build_contact_sheets(
        docx_pages,
        RENDER_ROOT / "contact-docx",
        label="DOCX审阅",
    )
    build_contact_sheets(
        formal_pages,
        RENDER_ROOT / "contact-formal-pdf",
        label="正式PDF",
    )
    comparison = compare_body_renders(docx_pages, formal_pages, body_count)
    if comparison["different_pages"]:
        raise ValueError(
            "DOCX和正式PDF的正文页面渲染不一致："
            f"{comparison['different_pages']}页"
        )
    return {
        "pages": len(formal_pages),
        **comparison,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--output", type=Path, default=FORMAL_PDF)
    parser.add_argument("--skip-render", action="store_true")
    args = parser.parse_args(argv)
    try:
        result = build_formal_pdf(args.output)
        audit = {} if args.skip_render else render_and_audit(result)
    except (OSError, ValueError) as error:
        print(f"error: {' '.join(str(error).splitlines())}")
        return 1
    print(result)
    if audit:
        print(audit)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
