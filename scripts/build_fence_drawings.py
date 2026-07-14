from __future__ import annotations

import hashlib
from pathlib import Path
from typing import Iterable, Sequence

import pypdfium2 as pdfium
from pypdf import PdfReader, PdfWriter
from reportlab.graphics import renderPDF, renderSVG
from reportlab.graphics.shapes import (
    Circle,
    Drawing,
    Line,
    Path as ShapePath,
    Polygon,
    PolyLine,
    Rect,
    String,
)
from reportlab.lib import colors
from reportlab.lib.colors import Color, HexColor
from reportlab.lib.pagesizes import A1, landscape
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont


ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "output" / "pdf"
PREVIEW = ROOT / "tmp" / "pdfs"
FONT_PATH = Path(r"C:\Windows\Fonts\simhei.ttf")
FONT = "FenceCN"

PAGE_W, PAGE_H = landscape(A1)
PAGE_W_MM = PAGE_W / mm
PAGE_H_MM = PAGE_H / mm

INK = HexColor("#17212B")
DIM = HexColor("#1557A6")
GREEN = HexColor("#1E6F50")
GREEN_LIGHT = HexColor("#DDEFE6")
BLUE_LIGHT = HexColor("#E9F2FB")
GRAY = HexColor("#6C7782")
GRAY_LIGHT = HexColor("#F0F2F4")
CONCRETE = HexColor("#D8DCE0")
SOIL = HexColor("#E8DCC8")
STONE = HexColor("#C9B89C")
WARNING = HexColor("#B3261E")
WARNING_LIGHT = HexColor("#FCE8E6")


PARAMS: dict[str, object] = {
    "total_h": 3000,
    "body_h": 2600,
    "anti_h": 400,
    "mid_rail_h": 2000,
    "post_spacing": 3000,
    "panel_width": 2880,
    "bottom_gap": 50,
    "fd01_d": 300,
    "fd01_top": 100,
    "fd01_bottom": -1800,
    "fd01_hf": 1900,
    "fd01_ha": 1200,
    "fd01_lp": 4200,
    "fd02_d": 500,
    "fd02_bottom": -1900,
    "fd02_hf": 2000,
    "fd02_ha": 1300,
    "fd02_lp": 4300,
    "wind_main": 0.60,
    "wind_sensitivity": 0.70,
    "snow": 0.80,
    "frost_depth": 1.80,
    "fak": 150,
    "porosity": 75,
}


def register_fonts() -> None:
    if FONT not in pdfmetrics.getRegisteredFontNames():
        if not FONT_PATH.exists():
            raise FileNotFoundError(f"Chinese font not found: {FONT_PATH}")
        pdfmetrics.registerFont(TTFont(FONT, str(FONT_PATH)))


def pt(value_mm: float) -> float:
    return value_mm * mm


def new_drawing() -> Drawing:
    drawing = Drawing(PAGE_W, PAGE_H)
    drawing.add(
        Rect(
            0,
            0,
            PAGE_W,
            PAGE_H,
            strokeColor=colors.white,
            fillColor=colors.white,
            strokeWidth=0,
        )
    )
    return drawing


def add_line(
    d: Drawing,
    x1: float,
    y1: float,
    x2: float,
    y2: float,
    *,
    color: Color = INK,
    width: float = 0.35,
    dash: Sequence[float] | None = None,
) -> None:
    item = Line(pt(x1), pt(y1), pt(x2), pt(y2), strokeColor=color, strokeWidth=width)
    if dash:
        item.strokeDashArray = list(dash)
    d.add(item)


def add_rect(
    d: Drawing,
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    stroke: Color = INK,
    fill: Color | None = None,
    width: float = 0.4,
    radius: float = 0,
) -> None:
    d.add(
        Rect(
            pt(x),
            pt(y),
            pt(w),
            pt(h),
            rx=pt(radius),
            ry=pt(radius),
            strokeColor=stroke,
            fillColor=fill,
            strokeWidth=width,
        )
    )


def add_circle(
    d: Drawing,
    x: float,
    y: float,
    r: float,
    *,
    stroke: Color = INK,
    fill: Color | None = None,
    width: float = 0.4,
) -> None:
    d.add(
        Circle(
            pt(x),
            pt(y),
            pt(r),
            strokeColor=stroke,
            fillColor=fill,
            strokeWidth=width,
        )
    )


def wrap_text(text: str, max_width_mm: float, size: float) -> list[str]:
    if not text:
        return [""]
    lines: list[str] = []
    for paragraph in text.split("\n"):
        if not paragraph:
            lines.append("")
            continue
        current = ""
        for char in paragraph:
            candidate = current + char
            if current and pdfmetrics.stringWidth(candidate, FONT, size) > pt(max_width_mm):
                lines.append(current)
                current = char
            else:
                current = candidate
        if current:
            lines.append(current)
    return lines


def add_text(
    d: Drawing,
    x: float,
    y: float,
    text: str,
    *,
    size: float = 7.5,
    color: Color = INK,
    anchor: str = "start",
    angle: float = 0,
    max_width: float | None = None,
    leading: float | None = None,
    bold: bool = False,
) -> float:
    actual_size = size + (0.6 if bold else 0)
    line_leading = leading if leading is not None else actual_size * 0.46
    lines = wrap_text(text, max_width, actual_size) if max_width else text.split("\n")
    yy = y
    for line_text in lines:
        d.add(
            String(
                pt(x),
                pt(yy),
                line_text,
                fontName=FONT,
                fontSize=actual_size,
                fillColor=color,
                textAnchor=anchor,
                angle=angle,
            )
        )
        yy -= line_leading
    return yy


def add_polyline(
    d: Drawing,
    points_mm: Sequence[tuple[float, float]],
    *,
    color: Color = INK,
    width: float = 0.5,
    fill: Color | None = None,
) -> None:
    coords: list[float] = []
    for x, y in points_mm:
        coords.extend([pt(x), pt(y)])
    if fill is None:
        d.add(PolyLine(coords, strokeColor=color, strokeWidth=width, fillColor=None))
    else:
        d.add(Polygon(coords, strokeColor=color, strokeWidth=width, fillColor=fill))


def add_arrow_head(
    d: Drawing,
    x: float,
    y: float,
    angle: str,
    *,
    color: Color = DIM,
    size: float = 2.2,
) -> None:
    if angle == "right":
        pts = [(x, y), (x - size, y + size * 0.65), (x - size, y - size * 0.65)]
    elif angle == "left":
        pts = [(x, y), (x + size, y + size * 0.65), (x + size, y - size * 0.65)]
    elif angle == "up":
        pts = [(x, y), (x - size * 0.65, y - size), (x + size * 0.65, y - size)]
    else:
        pts = [(x, y), (x - size * 0.65, y + size), (x + size * 0.65, y + size)]
    add_polyline(d, pts, color=color, width=0.25, fill=color)


def dim_h(
    d: Drawing,
    x1: float,
    x2: float,
    y_obj: float,
    y_dim: float,
    label: str,
    *,
    color: Color = DIM,
) -> None:
    add_line(d, x1, y_obj, x1, y_dim, color=color, width=0.3)
    add_line(d, x2, y_obj, x2, y_dim, color=color, width=0.3)
    add_line(d, x1, y_dim, x2, y_dim, color=color, width=0.35)
    add_arrow_head(d, x1, y_dim, "right", color=color)
    add_arrow_head(d, x2, y_dim, "left", color=color)
    add_text(d, (x1 + x2) / 2, y_dim + 2.2, label, size=7.2, color=color, anchor="middle")


def dim_v(
    d: Drawing,
    y1: float,
    y2: float,
    x_obj: float,
    x_dim: float,
    label: str,
    *,
    color: Color = DIM,
) -> None:
    add_line(d, x_obj, y1, x_dim, y1, color=color, width=0.3)
    add_line(d, x_obj, y2, x_dim, y2, color=color, width=0.3)
    add_line(d, x_dim, y1, x_dim, y2, color=color, width=0.35)
    add_arrow_head(d, x_dim, y1, "up", color=color)
    add_arrow_head(d, x_dim, y2, "down", color=color)
    add_text(d, x_dim - 2.0, (y1 + y2) / 2, label, size=7.2, color=color, anchor="middle", angle=90)


def clip_line_to_rect(
    x1: float,
    y1: float,
    x2: float,
    y2: float,
    xmin: float,
    ymin: float,
    xmax: float,
    ymax: float,
) -> tuple[float, float, float, float] | None:
    dx, dy = x2 - x1, y2 - y1
    p = [-dx, dx, -dy, dy]
    q = [x1 - xmin, xmax - x1, y1 - ymin, ymax - y1]
    u1, u2 = 0.0, 1.0
    for pi, qi in zip(p, q):
        if pi == 0:
            if qi < 0:
                return None
            continue
        t = qi / pi
        if pi < 0:
            u1 = max(u1, t)
        else:
            u2 = min(u2, t)
        if u1 > u2:
            return None
    return x1 + u1 * dx, y1 + u1 * dy, x1 + u2 * dx, y1 + u2 * dy


def draw_mesh_rect(
    d: Drawing,
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    spacing: float = 10,
    color: Color = GREEN,
    width: float = 0.25,
) -> None:
    add_rect(d, x, y, w, h, stroke=GREEN, fill=GREEN_LIGHT, width=0.4)
    run = h + 20
    start = x - h - spacing
    while start <= x + w + spacing:
        clipped = clip_line_to_rect(start, y - 10, start + run, y - 10 + run, x, y, x + w, y + h)
        if clipped:
            add_line(d, *clipped, color=color, width=width)
        start += spacing
    start = x - spacing
    while start <= x + w + h + spacing:
        clipped = clip_line_to_rect(start, y - 10, start - run, y - 10 + run, x, y, x + w, y + h)
        if clipped:
            add_line(d, *clipped, color=color, width=width)
        start += spacing


def draw_hatch_rect(
    d: Drawing,
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    fill: Color,
    spacing: float = 5,
    stroke: Color = GRAY,
) -> None:
    add_rect(d, x, y, w, h, stroke=INK, fill=fill, width=0.5)
    for offset in [i * spacing for i in range(-int(h / spacing) - 2, int(w / spacing) + 3)]:
        clipped = clip_line_to_rect(
            x + offset,
            y,
            x + offset + h,
            y + h,
            x,
            y,
            x + w,
            y + h,
        )
        if clipped:
            add_line(d, *clipped, color=stroke, width=0.2)


def section_title(d: Drawing, x: float, y: float, w: float, title: str) -> None:
    add_rect(d, x, y - 7, w, 7, stroke=INK, fill=BLUE_LIGHT, width=0.45)
    add_text(d, x + 3, y - 5.3, title, size=9, bold=True)


def draw_table(
    d: Drawing,
    x: float,
    y: float,
    w: float,
    h: float,
    col_widths: Sequence[float],
    rows: Sequence[Sequence[str]],
    *,
    header_rows: int = 1,
    row_heights: Sequence[float] | None = None,
    font_size: float = 6.8,
) -> None:
    if not rows:
        return
    total = sum(col_widths)
    widths = [w * cw / total for cw in col_widths]
    if row_heights is None:
        heights = [h / len(rows)] * len(rows)
    else:
        total_h = sum(row_heights)
        heights = [h * rh / total_h for rh in row_heights]

    top = y + h
    current_y = top
    for row_index, (row, rh) in enumerate(zip(rows, heights)):
        current_y -= rh
        fill = BLUE_LIGHT if row_index < header_rows else (colors.white if row_index % 2 else GRAY_LIGHT)
        add_rect(d, x, current_y, w, rh, stroke=colors.transparent, fill=fill, width=0)
        current_x = x
        for col_index, cell in enumerate(row):
            cw = widths[col_index]
            cell_lines = wrap_text(str(cell), max(cw - 3, 5), font_size)
            leading_mm = font_size * 0.43
            text_height = max(1, len(cell_lines)) * leading_mm
            start_y = current_y + rh / 2 + text_height / 2 - leading_mm * 0.88
            for line_index, text_line in enumerate(cell_lines[: max(1, int(rh / leading_mm))]):
                add_text(
                    d,
                    current_x + 1.5,
                    start_y - line_index * leading_mm,
                    text_line,
                    size=font_size + (0.3 if row_index < header_rows else 0),
                    bold=row_index < header_rows,
                )
            current_x += cw

    add_rect(d, x, y, w, h, stroke=INK, fill=None, width=0.5)
    current_x = x
    for cw in widths[:-1]:
        current_x += cw
        add_line(d, current_x, y, current_x, y + h, color=INK, width=0.25)
    current_y = y + h
    for rh in heights[:-1]:
        current_y -= rh
        add_line(d, x, current_y, x + w, current_y, color=INK, width=0.25)


def draw_sheet_frame(d: Drawing, drawing_no: str, drawing_name: str) -> None:
    # Watermark is intentionally pale and behind all technical content.
    add_text(
        d,
        235,
        245,
        "报审深化图 - 非施工版",
        size=38,
        color=HexColor("#F4C7C3"),
        angle=28,
    )

    add_rect(d, 10, 10, PAGE_W_MM - 20, PAGE_H_MM - 20, stroke=INK, width=1.0)
    add_rect(d, 13, 13, PAGE_W_MM - 26, PAGE_H_MM - 26, stroke=INK, width=0.35)
    add_line(d, 13, 55, PAGE_W_MM - 13, 55, color=INK, width=0.8)

    add_text(d, 25, PAGE_H_MM - 25, "西戈壁镇围栏施工深化图", size=16, bold=True)
    add_text(d, 25, PAGE_H_MM - 35, drawing_name, size=11, color=GREEN, bold=True)
    add_text(
        d,
        PAGE_W_MM - 25,
        PAGE_H_MM - 25,
        "依据：围栏施工合同V0.7",
        size=7.5,
        anchor="end",
    )
    add_text(
        d,
        PAGE_W_MM - 25,
        PAGE_H_MM - 35,
        "场址：沙湾市西戈壁镇向北约10km",
        size=7.5,
        anchor="end",
    )

    # Title block.
    x0, y0, tw, th = 585, 13, PAGE_W_MM - 598, 42
    add_rect(d, x0, y0, tw, th, stroke=INK, fill=colors.white, width=0.55)
    add_line(d, x0, y0 + 14, x0 + tw, y0 + 14, color=INK, width=0.35)
    add_line(d, x0, y0 + 28, x0 + tw, y0 + 28, color=INK, width=0.35)
    add_line(d, x0 + 62, y0, x0 + 62, y0 + 42, color=INK, width=0.35)
    add_line(d, x0 + 126, y0, x0 + 126, y0 + 42, color=INK, width=0.35)
    add_line(d, x0 + 173, y0, x0 + 173, y0 + 42, color=INK, width=0.35)
    add_text(d, x0 + 3, y0 + 32.5, "项目", size=6.5, color=GRAY)
    add_text(d, x0 + 19, y0 + 32.5, "西戈壁镇围栏工程", size=7.0)
    add_text(d, x0 + 65, y0 + 32.5, "图名", size=6.5, color=GRAY)
    add_text(d, x0 + 81, y0 + 32.5, drawing_name, size=6.6, max_width=42)
    add_text(d, x0 + 129, y0 + 32.5, "图号", size=6.5, color=GRAY)
    add_text(d, x0 + 148, y0 + 32.5, drawing_no, size=9, color=DIM, bold=True)
    add_text(d, x0 + 176, y0 + 32.5, "版本", size=6.5, color=GRAY)
    add_text(d, x0 + 194, y0 + 32.5, "V0.7-D1", size=7.0)

    add_text(d, x0 + 3, y0 + 18.5, "阶段", size=6.5, color=GRAY)
    add_text(d, x0 + 19, y0 + 18.5, "报审深化", size=7.0)
    add_text(d, x0 + 65, y0 + 18.5, "日期", size=6.5, color=GRAY)
    add_text(d, x0 + 81, y0 + 18.5, "2026-07-15", size=7.0)
    add_text(d, x0 + 129, y0 + 18.5, "比例", size=6.5, color=GRAY)
    add_text(d, x0 + 148, y0 + 18.5, "见图", size=7.0)
    add_text(d, x0 + 176, y0 + 18.5, "单位", size=6.5, color=GRAY)
    add_text(d, x0 + 194, y0 + 18.5, "mm", size=7.0)

    add_text(d, x0 + 3, y0 + 4.5, "状态", size=6.5, color=GRAY)
    add_text(d, x0 + 19, y0 + 4.5, "报审深化图 - 非施工版", size=7.2, color=WARNING, bold=True)
    add_text(d, x0 + 129, y0 + 4.5, "复核", size=6.5, color=GRAY)
    add_text(d, x0 + 148, y0 + 4.5, "须由具备资格人员完成", size=6.4, color=WARNING)

    add_text(
        d,
        20,
        31,
        "重要：本套图采用暂定风压、冻深、土和地下水条件；未完成现场试坑、材料样品确认及结构安全复核前不得施工。",
        size=8,
        color=WARNING,
        max_width=545,
        bold=True,
    )
    add_text(d, 20, 17, "尺寸以标注数值为准，不得按图量取。", size=7.5, color=INK)


def draw_ground(d: Drawing, x1: float, x2: float, y: float) -> None:
    add_line(d, x1, y, x2, y, color=INK, width=0.8)
    for x in range(int(x1), int(x2), 8):
        add_line(d, x, y, x + 5, y - 3, color=GRAY, width=0.25)


def draw_j01(d: Drawing) -> None:
    draw_sheet_frame(d, "J-01", "围栏标准立面及材料构造图")
    section_title(d, 22, 548, 500, "1  标准立面  S=1:10")

    s = 0.095
    base_x, base_y = 82, 205
    bay_w = 3000 * s
    body_h = 2600 * s
    total_h = 3000 * s
    post_w = 80 * s
    frame_inset = 16
    bottom_gap = 50 * s
    rail_h = 80 * s
    mid_y = base_y + 2000 * s
    body_top = base_y + body_h
    top = base_y + total_h

    draw_ground(d, 58, 405, base_y)
    # Posts.
    add_rect(d, base_x - post_w / 2, base_y, post_w, total_h, stroke=INK, fill=GRAY_LIGHT, width=0.75)
    add_rect(
        d,
        base_x + bay_w - post_w / 2,
        base_y,
        post_w,
        total_h,
        stroke=INK,
        fill=GRAY_LIGHT,
        width=0.75,
    )

    panel_x = base_x + post_w / 2 + 2
    panel_w = bay_w - post_w - 4
    panel_y = base_y + bottom_gap
    panel_h = body_h - bottom_gap
    add_rect(d, panel_x, panel_y, panel_w, panel_h, stroke=GREEN, fill=None, width=0.8)
    draw_mesh_rect(d, panel_x + 4, panel_y + rail_h, panel_w - 8, mid_y - panel_y - rail_h - 2, spacing=11)
    draw_mesh_rect(d, panel_x + 4, mid_y + 4, panel_w - 8, body_top - mid_y - 8, spacing=11)
    add_rect(d, panel_x, panel_y, panel_w, rail_h, stroke=INK, fill=GREEN_LIGHT, width=0.7)
    add_rect(d, panel_x, mid_y - 2, panel_w, 4, stroke=INK, fill=GREEN_LIGHT, width=0.7)
    add_rect(d, panel_x, body_top - 4, panel_w, 4, stroke=INK, fill=GREEN_LIGHT, width=0.7)
    # Center mullion shown as fabrication stiffener.
    add_rect(d, base_x + bay_w / 2 - 2, panel_y + rail_h, 4, body_h - bottom_gap - rail_h, stroke=INK, fill=GREEN_LIGHT, width=0.5)

    # Anti-climb mesh in elevation.
    draw_mesh_rect(d, panel_x + 2, body_top, panel_w - 4, top - body_top, spacing=8, color=WARNING, width=0.23)
    add_text(d, base_x + bay_w / 2, top + 7, "M2 外倾弧形防爬网  t=1.2", size=7.4, color=WARNING, anchor="middle")

    # Connection ears.
    for frac in (0.20, 0.95, 1.75, 2.45):
        yy = base_y + frac * 1000 * s
        add_rect(d, base_x + post_w / 2, yy - 2, 5, 4, stroke=INK, fill=BLUE_LIGHT, width=0.4)
        add_circle(d, base_x + post_w / 2 + 2.5, yy, 0.8, stroke=DIM, fill=colors.white, width=0.3)
        add_rect(d, base_x + bay_w - post_w / 2 - 5, yy - 2, 5, 4, stroke=INK, fill=BLUE_LIGHT, width=0.4)
        add_circle(d, base_x + bay_w - post_w / 2 - 2.5, yy, 0.8, stroke=DIM, fill=colors.white, width=0.3)

    dim_h(d, base_x, base_x + bay_w, base_y, base_y - 22, "3000  柱中心距（不得超过）")
    dim_h(d, panel_x, panel_x + panel_w, body_top, body_top + 18, "面板加工宽 2880")
    dim_v(d, base_y, top, base_x, base_x - 28, "3000")
    dim_v(d, base_y, body_top, base_x + bay_w, base_x + bay_w + 25, "2600")
    dim_v(d, body_top, top, base_x + bay_w, base_x + bay_w + 42, "400")
    dim_v(d, base_y, mid_y, base_x + bay_w, base_x + bay_w + 59, "2000")
    dim_v(d, base_y, panel_y, base_x, base_x - 12, "50±20")

    add_text(d, base_x + 10, body_top - 20, "上部补网约0.600m", size=7, color=DIM)
    add_text(d, base_x + 10, mid_y - 20, "下部标准网段约2.000m", size=7, color=DIM)
    add_text(d, base_x + bay_w / 2, base_y - 8, "完成地面 ±0.000", size=7.2, anchor="middle")
    add_text(d, base_x - 2, top - 12, "P1", size=8, color=DIM, anchor="end", bold=True)
    add_text(d, panel_x + 8, panel_y + 5, "B1 40×80×2.5", size=6.6, color=GREEN)
    add_text(d, panel_x + 8, mid_y + 5, "B2 40×40×2.5", size=6.6, color=GREEN)

    # Side view.
    section_title(d, 423, 548, 98, "2  顶部侧视  S=1:10")
    sx, sy = 465, 205
    add_rect(d, sx - 4, sy, 8, 247, stroke=INK, fill=GRAY_LIGHT, width=0.7)
    path = ShapePath(strokeColor=WARNING, strokeWidth=2.0, fillColor=None)
    path.moveTo(pt(sx), pt(sy + 247))
    path.curveTo(pt(sx + 1), pt(sy + 262), pt(sx + 17), pt(sy + 277), pt(sx + 30), pt(sy + 285))
    d.add(path)
    add_line(d, sx + 30, sy + 285, sx + 30, sy + 247, color=WARNING, width=1.2)
    for yy in range(int(sy + 252), int(sy + 283), 7):
        add_line(d, sx + 2, yy, sx + 29, min(yy + 10, sy + 285), color=WARNING, width=0.25)
        add_line(d, sx + 2, min(yy + 10, sy + 285), sx + 29, yy, color=WARNING, width=0.25)
    dim_h(d, sx, sx + 30, sy + 247, sy + 305, "300")
    dim_v(d, sy + 247, sy + 285, sx + 30, sx + 45, "400")
    add_text(d, sx + 15, sy + 292, "R450", size=7, color=DIM, anchor="middle")
    add_text(d, sx + 15, sy + 235, "场界外侧 →", size=7.3, color=WARNING, anchor="middle")
    add_text(d, sx, sy + 190, "外挑不得侵入道路、邻地或通行净空。", size=6.6, max_width=55, color=WARNING)

    # Notes.
    section_title(d, 22, 175, 500, "3  构造与安装说明")
    notes = [
        "1. 围栏完成面以上总高3000；主体顶标高+2.600；顶部防爬段垂直高度400。",
        "2. 标准柱中心距3000，任何单跨不得超过3000；面板宽2880，两侧各留20安装间隙。",
        "3. M1采用φ4.0镀锌低碳钢丝、净网孔50×50，设计有效透风率不得低于75%。",
        "4. 禁止附加广告布、遮阳网、实体板等降低透风率的面层；如需附加，须重新复核风荷载。",
        "5. 底部空隙50±20，局部最大100；超出时采用整平、补网或台阶处理，严禁强扭面板。",
        "6. 全部耳板、横销及工厂焊缝须在热浸镀锌前完成；现场损伤按CN-07修补。",
        "7. 浸塑报审样色RAL 6005墨绿色，最终颜色以甲方封样为准。",
    ]
    add_text(d, 27, 158, "\n".join(notes), size=7.2, max_width=485, leading=4.6)

    # Material table.
    section_title(d, 530, 548, 288, "4  材料规格表")
    rows = [
        ["编号", "名称", "规格", "材料/表面处理"],
        ["P1", "普通主立柱", "80×80×2.5", "Q235B；热浸镀锌+耐候浸塑"],
        ["P2", "加强柱", "100×100×3.0", "转角、端部；同P1"],
        ["P3", "门洞收口柱", "100×100×3.0", "不承担门扇、铰链及启闭荷载"],
        ["F1", "网片边框", "40×40×2.5", "Q235B；热浸镀锌+浸塑"],
        ["B1", "底部横梁", "40×80×2.5", "80方向竖向布置"],
        ["B2", "中部横梁", "40×40×2.5", "中心标高+2.000"],
        ["M1", "主体菱形网", "φ4.0；50×50", "GB/T 26941.5；有效透风率≥75%"],
        ["M2", "顶部防爬网", "板厚1.2；30×60", "Q235B钢板网；外倾弧形"],
        ["C1", "连接耳板", "50×80×6", "Q235B；工厂焊后整体防腐"],
        ["BL1", "连接螺栓", "M12；8.8级", "热浸镀锌；防松螺母+平垫"],
        ["CP1", "方管封口帽", "镀锌钢板t=2.0", "连续密封；同色浸塑"],
    ]
    draw_table(d, 530, 235, 288, 306, [30, 58, 74, 126], rows, font_size=6.5)

    section_title(d, 530, 225, 288, "5  节点索引")
    index_rows = [
        ["部位", "详图"],
        ["普通柱基础", "J-02 / FD-01"],
        ["面板、横梁、顶部及防腐", "J-02 / CN-01～CN-07"],
        ["转角、端部、门洞、冲沟、坡地", "J-03 / FD-02～FD-05"],
    ]
    draw_table(d, 530, 110, 288, 108, [95, 193], index_rows, font_size=7.0)

    add_rect(d, 530, 66, 288, 36, stroke=WARNING, fill=WARNING_LIGHT, width=0.6)
    add_text(
        d,
        535,
        91,
        "设计使用边界",
        size=8.2,
        color=WARNING,
        bold=True,
    )
    add_text(
        d,
        535,
        83,
        "本页几何和材料规格仅与J-02、J-03及有资质结构复核资料共同使用。任何材料替换或透风率降低均须重新复核。",
        size=6.8,
        color=WARNING,
        max_width=275,
        leading=4.2,
    )


def draw_foundation_section(d: Drawing, x: float, y_ground: float) -> None:
    scale = 0.10
    dia = 300 * scale
    top = y_ground + 100 * scale
    bottom = y_ground - 1800 * scale
    stone_bottom = y_ground - 2000 * scale
    post_w = 80 * scale
    post_bottom = y_ground - 1200 * scale

    # Soil field.
    add_rect(d, x - 65, stone_bottom - 20, 130, y_ground - stone_bottom + 20, stroke=colors.transparent, fill=SOIL, width=0)
    draw_ground(d, x - 65, x + 65, y_ground)
    draw_hatch_rect(d, x - dia / 2, bottom, dia, top - bottom, fill=CONCRETE, spacing=5)
    draw_hatch_rect(d, x - dia / 2 - 5, stone_bottom, dia + 10, bottom - stone_bottom, fill=STONE, spacing=4)
    add_rect(d, x - post_w / 2, post_bottom, post_w, 220, stroke=INK, fill=GRAY_LIGHT, width=0.8)

    # Slip layer.
    add_line(d, x - dia / 2 - 2, y_ground - 120, x - dia / 2 - 2, top, color=DIM, width=0.7, dash=[3, 2])
    add_line(d, x + dia / 2 + 2, y_ground - 120, x + dia / 2 + 2, top, color=DIM, width=0.7, dash=[3, 2])
    # Anti-rotation pins.
    for depth in (45, 95):
        yy = y_ground - depth
        add_line(d, x - 12, yy, x + 12, yy, color=WARNING, width=1.3)
        add_text(d, x + 17, yy - 1, "φ12×240抗转横销", size=6.5, color=WARNING)
    # Break symbol in exposed post.
    add_polyline(d, [(x - 4, y_ground + 135), (x + 4, y_ground + 130), (x - 4, y_ground + 125), (x + 4, y_ground + 120)], color=INK, width=0.7)

    dim_h(d, x - dia / 2, x + dia / 2, bottom, bottom - 15, "D=300")
    dim_v(d, bottom, top, x + dia / 2, x + 48, "Hf=1900")
    dim_v(d, post_bottom, y_ground, x - post_w / 2, x - 48, "ha=1200")
    dim_v(d, bottom, y_ground, x + dia / 2, x + 67, "Zb=-1.800")
    dim_v(d, stone_bottom, bottom, x + dia / 2, x + 86, "碎石垫层200")
    add_text(d, x + 20, top + 4, "基础顶+0.100；2%外排水坡", size=6.7, color=DIM)
    add_text(d, x - 60, y_ground + 8, "完成地面±0.000", size=6.8)
    add_text(d, x - 60, y_ground - 105, "上部1.20m光滑隔离套膜", size=6.5, color=DIM)
    add_text(d, x, stone_bottom - 10, "压实系数≥0.95；垫层底-2.000", size=6.5, anchor="middle")
    add_text(d, x, y_ground + 155, "P1地上总高3000；Lp=4200", size=7.2, anchor="middle", color=GREEN, bold=True)


def detail_box(d: Drawing, x: float, y: float, w: float, h: float, title: str, code: str) -> None:
    add_rect(d, x, y, w, h, stroke=INK, fill=colors.white, width=0.5)
    add_rect(d, x, y + h - 10, w, 10, stroke=INK, fill=BLUE_LIGHT, width=0.4)
    add_text(d, x + 3, y + h - 7.2, f"{code}  {title}", size=7.4, color=DIM, bold=True)


def draw_j02(d: Drawing) -> None:
    draw_sheet_frame(d, "J-02", "普通基础及连接节点图")
    section_title(d, 22, 548, 330, "1  FD-01普通直线段深孔基础  S=1:10")
    draw_foundation_section(d, 130, 335)

    # Foundation plan.
    detail_box(d, 245, 370, 102, 160, "基础平面", "FD-01-P")
    add_circle(d, 296, 446, 30, stroke=INK, fill=CONCRETE, width=0.7)
    add_rect(d, 292, 442, 8, 8, stroke=INK, fill=GRAY_LIGHT, width=0.6)
    add_line(d, 276, 446, 316, 446, color=WARNING, width=1.2)
    add_line(d, 296, 426, 296, 466, color=WARNING, width=1.2)
    dim_h(d, 266, 326, 416, 406, "D=300")
    add_text(d, 296, 482, "P1居中定位", size=7, anchor="middle")
    add_text(d, 252, 398, "钻孔垂直；孔底清理；浇筑前尺量并拍照。", size=6.5, max_width=88, color=WARNING)

    # Parameter table.
    section_title(d, 22, 155, 330, "2  基础参数与隐蔽验收")
    rows = [
        ["参数", "报审取值", "不得混用的含义"],
        ["ha", "1200", "立柱有效埋入混凝土长度"],
        ["Lp", "4200", "P1单根实际下料总长"],
        ["Hf", "1900", "混凝土基础顶至底总高"],
        ["Zb", "-1.800", "混凝土基础底标高"],
        ["垫层底", "-2.000", "200厚级配碎石；压实系数≥0.95"],
        ["混凝土", "C30", "40m³仅为合同计划量，不替代安全尺寸"],
    ]
    draw_table(d, 22, 65, 330, 83, [45, 58, 227], rows, font_size=6.5)

    # Connection details: 3 columns × 3 rows.
    x_positions = [365, 518, 671]
    y_positions = [380, 225, 70]
    box_w, box_h = 142, 145
    details = [
        ("面板与主立柱", "CN-01"),
        ("底梁与边框", "CN-02"),
        ("中横梁及拼接", "CN-03/04"),
        ("顶部防爬连接", "CN-05"),
        ("方管封口防水", "CN-06"),
        ("防腐浸塑修补", "CN-07"),
        ("隐蔽验收拍照", "HC-01"),
        ("浇筑定位控制", "HC-02"),
        ("通用施工说明", "GN-01"),
    ]
    for (title, code), yy, xx in zip(details, [y for y in y_positions for _ in x_positions], x_positions * 3):
        detail_box(d, xx, yy, box_w, box_h, title, code)

    # CN-01.
    x, y = 365, 380
    add_rect(d, x + 24, y + 32, 14, 88, stroke=INK, fill=GRAY_LIGHT, width=0.8)
    add_rect(d, x + 72, y + 40, 8, 72, stroke=GREEN, fill=GREEN_LIGHT, width=0.7)
    for yy in [y + 52, y + 78, y + 104]:
        add_rect(d, x + 38, yy - 4, 34, 8, stroke=INK, fill=BLUE_LIGHT, width=0.5)
        add_circle(d, x + 55, yy, 2.2, stroke=DIM, fill=colors.white, width=0.4)
    add_text(d, x + 18, y + 22, "C1 50×80×6；M12 8.8级", size=6.4)
    add_text(d, x + 18, y + 14, "每侧4组；双面角焊缝hf=6，L=50", size=6.2)

    # CN-02.
    x, y = 518, 380
    add_rect(d, x + 24, y + 38, 15, 80, stroke=INK, fill=GRAY_LIGHT, width=0.8)
    add_rect(d, x + 39, y + 50, 75, 18, stroke=GREEN, fill=GREEN_LIGHT, width=0.8)
    add_polyline(d, [(x + 39, y + 50), (x + 47, y + 58), (x + 39, y + 68)], color=WARNING, width=1.0)
    add_text(d, x + 18, y + 25, "B1 40×80×2.5；80方向竖向", size=6.4)
    add_text(d, x + 18, y + 16, "工厂连续角焊缝hf=4；焊后整体防腐", size=6.2)

    # CN-03/04.
    x, y = 671, 380
    add_rect(d, x + 28, y + 70, 84, 10, stroke=GREEN, fill=GREEN_LIGHT, width=0.8)
    draw_mesh_rect(d, x + 34, y + 82, 72, 32, spacing=8)
    draw_mesh_rect(d, x + 34, y + 34, 72, 34, spacing=8)
    add_text(d, x + 18, y + 24, "B2中心标高+2.000；兼作上下网拼接边界", size=6.1, max_width=108)
    add_text(d, x + 18, y + 11, "固定点间距≤200；四角加强防松脱", size=6.2)

    # CN-05.
    x, y = 365, 225
    add_rect(d, x + 26, y + 38, 12, 82, stroke=INK, fill=GRAY_LIGHT, width=0.8)
    path = ShapePath(strokeColor=WARNING, strokeWidth=2.0, fillColor=None)
    path.moveTo(pt(x + 32), pt(y + 98))
    path.curveTo(pt(x + 37), pt(y + 116), pt(x + 60), pt(y + 126), pt(x + 92), pt(y + 130))
    d.add(path)
    add_line(d, x + 38, y + 98, x + 104, y + 98, color=INK, width=1.2)
    for xx in [x + 48, x + 68, x + 88]:
        add_circle(d, xx, y + 102, 1.5, stroke=DIM, fill=colors.white, width=0.4)
    add_text(d, x + 18, y + 28, "3厚连续压板；M12@300；端部封边", size=6.4)
    add_text(d, x + 18, y + 18, "外倾方向见J-01；不得形成锐利外露边", size=6.2)

    # CN-06.
    x, y = 518, 225
    add_rect(d, x + 50, y + 35, 28, 85, stroke=INK, fill=GRAY_LIGHT, width=0.8)
    add_polyline(d, [(x + 48, y + 120), (x + 64, y + 132), (x + 80, y + 120)], color=INK, width=0.9, fill=GREEN_LIGHT)
    add_circle(d, x + 64, y + 40, 2, stroke=WARNING, fill=colors.white, width=0.4)
    add_text(d, x + 18, y + 24, "CP1镀锌钢板t=2.0连续密封", size=6.4)
    add_text(d, x + 18, y + 14, "无法避免的最低点设隐蔽排水孔并封边", size=6.2)

    # CN-07.
    x, y = 671, 225
    steps = ["表面清理", "富锌修补", "相容面层", "颜色恢复"]
    for idx, label in enumerate(steps):
        xx = x + 13 + idx * 31
        add_rect(d, xx, y + 74, 26, 28, stroke=INK, fill=[GRAY_LIGHT, CONCRETE, GREEN_LIGHT, BLUE_LIGHT][idx], width=0.5)
        add_text(d, xx + 13, y + 84, label, size=5.8, anchor="middle", max_width=23)
        if idx < 3:
            add_line(d, xx + 26, y + 88, xx + 31, y + 88, color=WARNING, width=0.7)
            add_arrow_head(d, xx + 31, y + 88, "right", color=WARNING, size=1.6)
    add_text(d, x + 16, y + 43, "现场切割、焊接导致镀锌/浸塑破损时必须执行", size=6.2, max_width=108)
    add_text(d, x + 16, y + 25, "禁止仅涂普通面漆；修补记录纳入验收资料", size=6.2, color=WARNING)

    # HC-01.
    x, y = 365, 70
    add_rect(d, x + 18, y + 40, 48, 70, stroke=INK, fill=CONCRETE, width=0.5)
    add_line(d, x + 25, y + 58, x + 58, y + 58, color=DIM, width=1.0)
    add_text(d, x + 74, y + 95, "照片同框显示：", size=6.5, color=DIM, bold=True)
    add_text(d, x + 74, y + 85, "孔径/长宽、总深", size=6.1)
    add_text(d, x + 74, y + 75, "底标高、ha、垫层", size=6.1)
    add_text(d, x + 74, y + 65, "柱距、配筋/横销", size=6.1)
    add_text(d, x + 18, y + 22, "浇筑前停止检查点；至少提前24h通知甲方。", size=6.2, color=WARNING, max_width=112)

    # HC-02.
    x, y = 518, 70
    add_line(d, x + 70, y + 35, x + 70, y + 115, color=INK, width=1.2)
    add_line(d, x + 35, y + 75, x + 105, y + 75, color=DIM, width=0.4, dash=[4, 2])
    add_polyline(d, [(x + 30, y + 70), (x + 36, y + 75), (x + 30, y + 80)], color=DIM, width=0.8)
    add_polyline(d, [(x + 110, y + 70), (x + 104, y + 75), (x + 110, y + 80)], color=DIM, width=0.8)
    add_text(d, x + 70, y + 122, "双向临时定位架", size=6.4, anchor="middle")
    add_text(d, x + 18, y + 24, "浇筑、振捣、初凝期间保持柱位及垂直；柱垂直度≤3‰。", size=6.2, max_width=110)

    # GN-01.
    x, y = 671, 70
    general = [
        "1. 混凝土C30；达到经确认安装承载条件前不得安装网片。",
        "2. 孔底不得有浮土、冰雪或积水；低温施工执行专项措施。",
        "3. FD-01适用前提：砂砾土、fak≥150kPa、无地下水、透风率≥75%。",
        "4. 任一前提不满足时停用FD-01并转J-03特殊基础。",
    ]
    add_text(d, x + 12, y + 116, "\n".join(general), size=6.3, max_width=118, leading=4.2)


def draw_fd02_section(d: Drawing, x: float, y_ground: float) -> None:
    scale = 0.050
    dia = 500 * scale
    top = y_ground + 100 * scale
    bottom = y_ground - 1900 * scale
    stone_bottom = y_ground - 2100 * scale
    post_w = 100 * scale
    post_bottom = y_ground - 1300 * scale
    add_rect(d, x - 48, stone_bottom - 8, 96, y_ground - stone_bottom + 8, stroke=colors.transparent, fill=SOIL, width=0)
    draw_ground(d, x - 48, x + 48, y_ground)
    draw_hatch_rect(d, x - dia / 2, bottom, dia, top - bottom, fill=CONCRETE, spacing=4)
    draw_hatch_rect(d, x - dia / 2 - 5, stone_bottom, dia + 10, bottom - stone_bottom, fill=STONE, spacing=3.5)
    add_rect(d, x - post_w / 2, post_bottom, post_w, 100, stroke=INK, fill=GRAY_LIGHT, width=0.7)
    add_polyline(
        d,
        [
            (x - post_w / 2, y_ground + 67),
            (x + post_w / 2, y_ground + 63),
            (x - post_w / 2, y_ground + 59),
            (x + post_w / 2, y_ground + 55),
        ],
        color=INK,
        width=0.55,
    )
    # Six bars shown schematically.
    for dx in (-dia / 2 + 5, 0, dia / 2 - 5):
        add_line(d, x + dx, bottom + 5, x + dx, top - 5, color=WARNING, width=1.0)
    for yy in [bottom + 15 + i * 15 for i in range(8)]:
        add_line(d, x - dia / 2 + 3, yy, x + dia / 2 - 3, yy, color=DIM, width=0.35)
    dim_h(d, x - dia / 2, x + dia / 2, bottom, bottom - 12, "D=500")
    dim_v(d, bottom, top, x + dia / 2, x + 44, "Hf=2000")
    add_text(d, x, stone_bottom - 8, "垫层200", size=6.2, anchor="middle")
    add_text(d, x + 22, y_ground - 70, "6Φ12；Φ8@200", size=6.3, color=WARNING)
    add_text(d, x + 22, y_ground - 88, "保护层50", size=6.1)
    add_text(d, x, y_ground + 64, "P2/P3 100×100×3.0", size=6.4, anchor="middle", color=GREEN)
    add_text(d, x, y_ground + 52, "ha=1300；Lp=4300", size=6.2, anchor="middle")


def draw_j03(d: Drawing) -> None:
    draw_sheet_frame(d, "J-03", "特殊节点环境输入及验收控制图")

    # Four special-node boxes.
    section_title(d, 22, 548, 796, "1  特殊节点与基础选型")
    boxes = [(22, 368, 192, 165), (220, 368, 192, 165), (418, 368, 192, 165), (616, 368, 202, 165)]
    titles = [
        ("90°转角平面", "FD-02/CN-C"),
        ("转角、端部加强基础", "FD-02"),
        ("坡地与高差处理", "FD-05"),
        ("冲沟、低洼及防冲刷", "FD-04"),
    ]
    for (x, y, w, h), (title, code) in zip(boxes, titles):
        detail_box(d, x, y, w, h, title, code)

    # Corner plan.
    x, y = 22, 368
    cx, cy = x + 88, y + 82
    add_rect(d, cx - 7, cy - 7, 14, 14, stroke=INK, fill=GRAY_LIGHT, width=0.8)
    add_rect(d, cx + 7, cy - 4, 72, 8, stroke=GREEN, fill=GREEN_LIGHT, width=0.7)
    add_rect(d, cx - 4, cy + 7, 8, 58, stroke=GREEN, fill=GREEN_LIGHT, width=0.7)
    add_circle(d, cx, cy, 30, stroke=DIM, fill=None, width=0.5)
    add_arrow_head(d, cx + 70, cy + 14, "right", color=WARNING)
    add_arrow_head(d, cx - 14, cy + 55, "up", color=WARNING)
    add_text(d, x + 15, y + 38, "两向面板分别连接；不得强扭标准面板形成转角。", size=6.4, max_width=160)
    add_text(d, x + 15, y + 19, "P2+FD-02；转角两向风作用及连接须复核。", size=6.4, color=WARNING, max_width=160)

    # FD-02.
    draw_fd02_section(d, 306, 474)

    # Slope.
    x, y = 418, 368
    ground_points = [(x + 12, y + 50), (x + 68, y + 50), (x + 68, y + 76), (x + 124, y + 76), (x + 124, y + 102), (x + 180, y + 102)]
    add_polyline(d, ground_points, color=INK, width=0.9)
    for px, gy in [(x + 25, y + 50), (x + 78, y + 76), (x + 134, y + 102), (x + 177, y + 102)]:
        add_rect(d, px - 3, gy, 6, 66, stroke=INK, fill=GRAY_LIGHT, width=0.6)
    add_line(d, x + 25, y + 115, x + 78, y + 141, color=GREEN, width=1.0)
    add_line(d, x + 78, y + 141, x + 134, y + 167, color=GREEN, width=1.0)
    add_line(d, x + 134, y + 167, x + 177, y + 167, color=GREEN, width=1.0)
    add_text(d, x + 13, y + 32, "单跨高差≤150：可顺坡加工平行四边形网框。", size=6.2, max_width=172)
    add_text(d, x + 13, y + 15, "单跨高差>150：采用台阶式；底部空隙≤100。", size=6.2, color=WARNING, max_width=172)

    # Gully.
    x, y = 616, 368
    add_polyline(d, [(x + 10, y + 102), (x + 55, y + 100), (x + 85, y + 53), (x + 115, y + 38), (x + 145, y + 53), (x + 175, y + 100), (x + 192, y + 102)], color=INK, width=0.9)
    for px, gy in [(x + 55, y + 100), (x + 175, y + 100)]:
        add_rect(d, px - 4, gy, 8, 58, stroke=INK, fill=GRAY_LIGHT, width=0.7)
        add_circle(d, px, gy - 12, 12, stroke=DIM, fill=CONCRETE, width=0.6)
    add_polyline(d, [(x + 75, y + 55), (x + 92, y + 43), (x + 105, y + 48), (x + 120, y + 40), (x + 142, y + 54)], color=GRAY, width=1.0)
    add_line(d, x + 85, y + 63, x + 150, y + 63, color=DIM, width=0.8)
    add_arrow_head(d, x + 150, y + 63, "right", color=DIM)
    add_text(d, x + 94, y + 68, "保留排洪断面", size=6.2, color=DIM)
    add_text(d, x + 12, y + 24, "沟缘首柱采用P2+FD-02；块石150～300护脚+300厚碎石反滤。", size=6.1, max_width=178)
    add_text(d, x + 12, y + 10, "严禁在活动沟心设柱或阻断天然、灌溉排水路径。", size=6.1, color=WARNING, max_width=178)

    # Door closure mini callout inside top row.
    add_rect(d, 222, 345, 590, 16, stroke=WARNING, fill=WARNING_LIGHT, width=0.5)
    add_text(
        d,
        228,
        350,
        "FD-03门洞收口：P3采用100×100×3.0及FD-02基础；本次不设计门扇、铰链、轨道、电机和启闭荷载，任何门扇不得直接悬挂于P3。",
        size=6.7,
        color=WARNING,
        max_width=575,
        bold=True,
    )

    # Bottom tables.
    section_title(d, 22, 335, 250, "2  结构设计环境输入")
    env_rows = [
        ["项目", "报审输入", "适用说明"],
        ["场地", "西戈壁镇北约10km", "山前冲洪积倾斜平原"],
        ["地面粗糙度", "B类", "开阔乡村/戈壁；风口加严"],
        ["基本风压", "0.60kN/m²", "主工况"],
        ["敏感性风压", "0.70kN/m²", "不利工况校核"],
        ["基本雪压", "0.80kN/m²", "顶部积雪、结冰复核"],
        ["环境温度", "-42℃～+43℃", "材料、防腐及施工控制"],
        ["设计冻深", "1.80m（1800mm）", "基础与抗冻胀构造边界"],
        ["地基承载力", "fak≥150kPa", "试坑/检测低于时重设计"],
        ["地下水", "开挖范围未见水", "须由现场试坑关闭"],
        ["网体透风率", "≥75%", "附加实体面层须重算"],
    ]
    draw_table(d, 22, 178, 250, 150, [60, 66, 124], env_rows, font_size=6.1)

    section_title(d, 280, 335, 260, "3  基础选型表")
    select_rows = [
        ["柱位", "柱/基础", "关键尺寸", "适用条件"],
        ["普通直线", "P1/FD-01", "D300×H1900；ha1200", "砂砾土；fak≥150；无水"],
        ["转角/端部", "P2/FD-02", "D500×H2000；6Φ12", "双向或单侧受力"],
        ["门洞收口", "P3/FD-03", "同FD-02", "仅围栏收口；不承门扇"],
        ["冲沟/低洼", "P2/FD-04", "FD-02+护脚/反滤", "不占排水断面"],
        ["坡地/高差", "P1/P2/FD-05", "≤150顺坡；>150台阶", "保持总高和底隙"],
        ["软弱/回填/有水", "停用FD-01", "换填后FD-02或专项", "结构人员重新复核"],
    ]
    draw_table(d, 280, 215, 260, 113, [48, 54, 76, 82], select_rows, font_size=6.0)
    add_rect(d, 280, 178, 260, 30, stroke=WARNING, fill=WARNING_LIGHT, width=0.5)
    add_text(d, 285, 198, "混凝土量提示", size=7.2, color=WARNING, bold=True)
    add_text(d, 285, 190, "888m、3m柱距仅普通FD-01理论量约39.9m³；特殊基础替换后预计超过合同计划40m³，浇筑前办理差量签证。", size=6.2, color=WARNING, max_width=248)

    section_title(d, 548, 335, 270, "4  验收控制表")
    check_rows = [
        ["验收项目", "控制要求", "资料"],
        ["定位/柱距", "放线一致；单跨≤3000", "放线记录、尺量照片"],
        ["地上总高", "3000", "尺量照片"],
        ["基础尺寸", "对应FD编号；底标高清楚", "隐蔽验收、照片"],
        ["ha/Lp/Hf/Zb", "分别量测，不得混用", "隐蔽记录"],
        ["混凝土", "C30；数量可追溯", "供货单、合格证明"],
        ["立柱垂直度", "≤3‰", "测量记录"],
        ["材料/厚度", "与材料表一致", "合格证、抽检"],
        ["连接", "无松动、虚焊、漏焊", "检查记录、照片"],
        ["镀锌/浸塑", "连续；破损按CN-07修补", "样品、修补记录"],
        ["排水/防冲", "不积水、不堵沟", "完工影像"],
    ]
    draw_table(d, 548, 178, 270, 150, [68, 114, 88], check_rows, font_size=6.0)

    section_title(d, 22, 168, 796, "5  转施工版前必须关闭的事项")
    close_rows = [
        ["序号", "关闭事项", "施工版要求"],
        ["1", "P1、P2强度、稳定及顶部位移复核", "由具备相应资格人员完成并签章"],
        ["2", "M1、M2、C1、BL1、焊缝及压板承载复核", "计算书与节点编号逐项对应"],
        ["3", "FD-01～FD-05抗倾覆、抗滑、抗拔、承载力及冻胀复核", "结论明确为满足并对应图号"],
        ["4", "试坑核实砂砾土、fak≥150kPa、无地下水假定", "每200～250m一处，特殊位置加点"],
        ["5", "厂家样品、φ4.0、50×50、材质和有效透风率确认", "检测/材质证明与封样齐全"],
        ["6", "基础混凝土实际量与合同40m³计划量差异", "采购、浇筑前完成书面签证"],
    ]
    draw_table(d, 22, 65, 796, 96, [42, 448, 306], close_rows, font_size=6.4)


def create_svg_manifest(path: Path, title: str) -> None:
    # renderSVG writes the full vector drawing. This function only normalizes
    # the generated file header if needed in future versions.
    if not path.exists() or path.stat().st_size < 1000:
        raise RuntimeError(f"SVG generation failed for {title}: {path}")


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def render_previews(combined_pdf: Path, preview_dir: Path) -> list[Path]:
    preview_dir.mkdir(parents=True, exist_ok=True)
    pdf = pdfium.PdfDocument(str(combined_pdf))
    paths: list[Path] = []
    for page_index in range(len(pdf)):
        page = pdf[page_index]
        bitmap = page.render(scale=1.5)
        image = bitmap.to_pil()
        path = preview_dir / f"fence-drawings-page-{page_index + 1}.png"
        image.save(path, "PNG", optimize=True)
        paths.append(path)
        bitmap.close()
        page.close()
    pdf.close()
    return paths


def build_all(output_dir: Path = OUT, preview_dir: Path = PREVIEW) -> list[Path]:
    register_fonts()
    output_dir.mkdir(parents=True, exist_ok=True)
    preview_dir.mkdir(parents=True, exist_ok=True)

    sheets = [
        ("J-01_围栏标准立面及材料构造图", draw_j01),
        ("J-02_普通基础及连接节点图", draw_j02),
        ("J-03_特殊节点环境输入及验收控制图", draw_j03),
    ]
    output_paths: list[Path] = []
    individual_pdfs: list[Path] = []

    for file_stem, draw_fn in sheets:
        drawing = new_drawing()
        draw_fn(drawing)
        pdf_path = output_dir / f"{file_stem}.pdf"
        svg_path = output_dir / f"{file_stem}.svg"
        renderPDF.drawToFile(drawing, str(pdf_path))
        renderSVG.drawToFile(drawing, str(svg_path))
        create_svg_manifest(svg_path, file_stem)
        individual_pdfs.append(pdf_path)
        output_paths.extend([pdf_path, svg_path])

    combined = output_dir / "西戈壁镇围栏三张深化图_报审版.pdf"
    writer = PdfWriter()
    for path in individual_pdfs:
        reader = PdfReader(path)
        writer.add_page(reader.pages[0])
    writer.add_metadata(
        {
            "/Title": "西戈壁镇围栏三张深化图（报审版）",
            "/Subject": "J-01/J-02/J-03；非施工版",
            "/Author": "围栏深化设计报审资料",
        }
    )
    with combined.open("wb") as handle:
        writer.write(handle)
    output_paths.append(combined)
    output_paths.extend(render_previews(combined, preview_dir))

    manifest = output_dir / "西戈壁镇围栏三张深化图_文件校验.txt"
    manifest_lines = ["西戈壁镇围栏三张深化图 - 文件校验", "状态：报审深化图 - 非施工版", ""]
    for path in output_paths:
        manifest_lines.append(f"{path.name}\t{path.stat().st_size}\t{sha256(path)}")
    manifest.write_text("\n".join(manifest_lines), encoding="utf-8")
    output_paths.append(manifest)
    return output_paths


if __name__ == "__main__":
    files = build_all()
    print("Generated files:")
    for item in files:
        print(item)
