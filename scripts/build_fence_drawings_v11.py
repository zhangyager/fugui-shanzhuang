from __future__ import annotations

from pathlib import Path

import pypdfium2 as pdfium
from pypdf import PdfReader, PdfWriter
from reportlab.graphics import renderPDF, renderSVG
from reportlab.graphics.shapes import Drawing
from reportlab.lib import colors
from reportlab.lib.colors import HexColor
from reportlab.lib.pagesizes import A1, landscape
from reportlab.lib.units import mm

from build_fence_drawings import (
    BLUE_LIGHT,
    CONCRETE,
    DIM,
    GRAY,
    GRAY_LIGHT,
    GREEN,
    GREEN_LIGHT,
    INK,
    SOIL,
    STONE,
    WARNING,
    WARNING_LIGHT,
    add_circle,
    add_line,
    add_polyline,
    add_rect,
    add_text,
    dim_h,
    dim_v,
    draw_ground,
    draw_hatch_rect,
    draw_mesh_rect,
    draw_table,
    new_drawing,
    register_fonts,
    section_title,
)


ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "output" / "contract-v11"
PREVIEW = ROOT / "tmp" / "contract-v11" / "drawings"
PAGE_W, PAGE_H = landscape(A1)
PAGE_W_MM = PAGE_W / mm
PAGE_H_MM = PAGE_H / mm

ACCENT = HexColor("#1D4E89")
ACCENT_LIGHT = HexColor("#EAF1F8")
EARTH = HexColor("#E9DFCF")

SHEETS = [
    ("J-01_围栏标准立面及材料构造图", "J-01", "围栏标准立面及材料构造图"),
    ("J-02_普通基础及连接节点图", "J-02", "普通基础及连接节点图"),
    ("J-03_特殊节点适用条件及验收控制图", "J-03", "特殊节点适用条件及验收控制图"),
]


def sheet_frame(d: Drawing, number: str, name: str) -> None:
    add_rect(d, 10, 10, PAGE_W_MM - 20, PAGE_H_MM - 20, stroke=INK, width=1.0)
    add_rect(d, 13, 13, PAGE_W_MM - 26, PAGE_H_MM - 26, stroke=INK, width=0.35)
    add_line(d, 13, 56, PAGE_W_MM - 13, 56, color=INK, width=0.8)

    add_text(d, 24, PAGE_H_MM - 25, "西戈壁镇围栏工程", size=16, bold=True)
    add_text(d, 24, PAGE_H_MM - 36, name, size=11, color=ACCENT, bold=True)
    add_text(
        d,
        PAGE_W_MM - 24,
        PAGE_H_MM - 25,
        "设计使用环境：-40℃～+43℃",
        size=8,
        anchor="end",
        color=WARNING,
        bold=True,
    )
    add_text(
        d,
        PAGE_W_MM - 24,
        PAGE_H_MM - 36,
        "尺寸单位：mm；标高单位：m；尺寸以标注数值为准",
        size=7.3,
        anchor="end",
    )

    add_rect(d, 18, 18, 540, 30, stroke=INK, fill=colors.white, width=0.45)
    add_text(
        d,
        24,
        38,
        "施工总说明",
        size=8,
        color=ACCENT,
        bold=True,
    )
    add_text(
        d,
        24,
        29,
        "1. 本图与《围栏工程施工合同》正文共同构成合同文件；图文不一致时按合同约定的解释顺序执行。",
        size=6.5,
        max_width=520,
    )
    add_text(
        d,
        24,
        21,
        "2. 施工前复核放线、土质、地下水及材料证明；隐蔽部位未经甲方验收不得覆盖。",
        size=6.5,
        max_width=520,
    )

    x, y, w, h = 570, 13, PAGE_W_MM - 583, 43
    add_rect(d, x, y, w, h, stroke=INK, fill=colors.white, width=0.6)
    for yy in (y + 14, y + 28):
        add_line(d, x, yy, x + w, yy, color=INK, width=0.35)
    for xx in (x + 48, x + 123, x + 174):
        add_line(d, xx, y, xx, y + h, color=INK, width=0.35)

    add_text(d, x + 3, y + 33, "文件性质", size=6.2, color=GRAY)
    add_text(d, x + 51, y + 33, "合同施工图", size=7.2, color=ACCENT, bold=True)
    add_text(d, x + 126, y + 33, "图号", size=6.2, color=GRAY)
    add_text(d, x + 144, y + 33, number, size=8.5, color=ACCENT, bold=True)
    add_text(d, x + 177, y + 33, "状态", size=6.2, color=GRAY)
    add_text(d, x + 194, y + 33, "供施工使用", size=7.0, color=WARNING, bold=True)

    add_text(d, x + 3, y + 19, "当前标识", size=6.2, color=GRAY)
    add_text(d, x + 51, y + 19, "1.1", size=8.0, bold=True)
    add_text(d, x + 126, y + 19, "比例", size=6.2, color=GRAY)
    add_text(d, x + 144, y + 19, "见图", size=7.0)
    add_text(d, x + 177, y + 19, "日期", size=6.2, color=GRAY)
    add_text(d, x + 194, y + 19, "签署日", size=7.0)

    add_text(d, x + 3, y + 5, "甲方确认", size=6.2, color=GRAY)
    add_text(d, x + 51, y + 5, "____________", size=7.0)
    add_text(d, x + 126, y + 5, "乙方盖章", size=6.2, color=GRAY)
    add_text(d, x + 144, y + 5, "____________", size=7.0)
    add_text(d, x + 177, y + 5, "结构复核", size=6.2, color=GRAY)
    add_text(d, x + 194, y + 5, "____________", size=7.0)


def detail_tag(d: Drawing, x: float, y: float, code: str, title: str) -> None:
    add_circle(d, x, y, 7, stroke=ACCENT, fill=colors.white, width=0.7)
    add_text(d, x, y - 2.2, code, size=6.4, color=ACCENT, anchor="middle", bold=True)
    add_text(d, x + 11, y - 2, title, size=7.0, bold=True)


def draw_j01(d: Drawing) -> None:
    sheet_frame(d, "J-01", "围栏标准立面及材料构造图")
    section_title(d, 22, 548, 500, "1  标准立面  S=1:10")

    scale = 0.095
    x0, ground = 84, 205
    bay = 3000 * scale
    body = 2600 * scale
    anti = 400 * scale
    top = ground + body + anti
    post = 80 * scale
    panel_x = x0 + post / 2 + 2
    panel_w = bay - post - 4
    panel_y = ground + 50 * scale
    mid = ground + 2000 * scale
    body_top = ground + body

    draw_ground(d, 58, 410, ground)
    for px in (x0, x0 + bay):
        add_rect(d, px - post / 2, ground, post, body + anti, stroke=INK, fill=GRAY_LIGHT, width=0.8)
        add_text(d, px, top + 8, "P1", size=7.0, anchor="middle", color=ACCENT, bold=True)

    add_rect(d, panel_x, panel_y, panel_w, body_top - panel_y, stroke=GREEN, fill=None, width=0.8)
    draw_mesh_rect(d, panel_x + 4, panel_y + 8, panel_w - 8, mid - panel_y - 10, spacing=11)
    draw_mesh_rect(d, panel_x + 4, mid + 3, panel_w - 8, body_top - mid - 7, spacing=11)
    add_rect(d, panel_x, panel_y, panel_w, 8, stroke=INK, fill=GREEN_LIGHT, width=0.7)
    add_rect(d, panel_x, mid - 2, panel_w, 4, stroke=INK, fill=GREEN_LIGHT, width=0.7)
    add_rect(d, panel_x, body_top - 4, panel_w, 4, stroke=INK, fill=GREEN_LIGHT, width=0.7)
    add_rect(d, x0 + bay / 2 - 2, panel_y + 8, 4, body_top - panel_y - 8, stroke=INK, fill=GREEN_LIGHT, width=0.5)
    draw_mesh_rect(d, panel_x + 2, body_top, panel_w - 4, anti, spacing=8, color=WARNING, width=0.25)

    dim_h(d, x0, x0 + bay, ground, ground - 22, "3000 柱中心距（最大值）")
    dim_h(d, panel_x, panel_x + panel_w, body_top, body_top + 18, "2880 面板加工宽度")
    dim_v(d, ground, top, x0, x0 - 29, "3000")
    dim_v(d, ground, body_top, x0 + bay, x0 + bay + 25, "2600")
    dim_v(d, body_top, top, x0 + bay, x0 + bay + 43, "400")
    dim_v(d, ground, mid, x0 + bay, x0 + bay + 61, "2000")
    dim_v(d, ground, panel_y, x0, x0 - 13, "50±20")

    add_text(d, x0 + bay / 2, top + 7, "M2 外倾弧形防攀网 t=1.2", size=7.3, color=WARNING, anchor="middle")
    add_text(d, panel_x + 8, panel_y + 3, "B1 40×80×2.5", size=6.5, color=GREEN)
    add_text(d, panel_x + 8, mid + 4, "B2 40×40×2.5", size=6.5, color=GREEN)
    add_text(d, panel_x + panel_w / 2 + 5, body_top - 20, "C1 中竖撑", size=6.5, color=ACCENT)
    add_text(d, x0 + bay / 2, ground - 9, "完成地面 ±0.000", size=7.0, anchor="middle")

    section_title(d, 423, 548, 100, "2  顶部侧视")
    sx, sy = 473, 250
    add_rect(d, sx - 4, sy - 47, 8, 230, stroke=INK, fill=GRAY_LIGHT, width=0.8)
    add_polyline(
        d,
        [(sx, sy + 160), (sx + 20, sy + 150), (sx + 31, sy + 125), (sx + 31, sy + 88)],
        color=WARNING,
        width=1.1,
    )
    for i in range(5):
        yy = sy + 96 + i * 12
        add_line(d, sx + 12, yy, sx + 30, yy - 7, color=WARNING, width=0.35)
    add_text(d, sx, sy + 193, "外倾方向须一致", size=6.7, color=WARNING, anchor="middle")
    add_text(d, sx, sy + 181, "现场不得反装", size=6.7, color=WARNING, anchor="middle")
    dim_v(d, sy + 88, sy + 160, sx + 31, sx + 48, "400")
    add_text(d, sx - 12, sy + 68, "P1 80×80×3.0", size=6.3, anchor="middle", angle=90)

    section_title(d, 532, 548, 286, "3  材料及构件控制表")
    rows = [
        ["编号", "构件或材料", "规格/主要要求", "材质及低温要求"],
        ["P1", "普通立柱", "80×80×3.0，Lp=4200", "Q355E"],
        ["P2", "转角/端部柱", "100×100×3.0，Lp=4300", "Q355E"],
        ["P3", "门洞收口柱", "100×100×3.0，不承挂门扇", "Q355E"],
        ["F1", "围栏边框", "40×40×2.5", "Q355E"],
        ["B1", "底横梁", "40×80×2.5", "Q355E"],
        ["B2", "中横梁", "40×40×2.5", "Q355E"],
        ["C1", "中竖撑", "40×40×2.5", "Q355E"],
        ["M1", "菱形钢板网", "板厚4.0，网孔50×50", "成品满足-40℃使用"],
        ["M2", "弧形防攀网", "板厚1.2，高400", "成品满足-40℃使用"],
        ["BL1", "连接螺栓", "M12，防松、防拆", "成品满足-40℃使用"],
        ["CP1", "柱帽/封板", "满焊封闭、排水可靠", "成品满足-40℃使用"],
    ]
    draw_table(d, 532, 268, 286, 270, [34, 70, 105, 77], rows, font_size=6.0)

    section_title(d, 532, 257, 286, "4  制作、焊接与防腐要求")
    notes = [
        ["序号", "控制要求"],
        ["1", "Q355E构件须有炉批号、质量证明文件及材料标识；薄壁型材母材牌号可追溯。"],
        ["2", "型材壁厚、网片板厚按合同抽检；负偏差不得超出产品标准允许值。"],
        ["3", "焊口连续、饱满，无裂纹、烧穿、夹渣；封闭构件端部满焊封口。"],
        ["4", "焊后清渣、打磨并修补防腐层；现场切割处按同体系补涂，不得仅涂面漆。"],
        ["5", "热浸镀锌或合同确认的等效防腐体系须提供批次证明；外观应连续完整。"],
        ["6", "面板与立柱连接采用BL1螺栓，外侧不得形成便于拆卸的紧固端。"],
    ]
    draw_table(d, 532, 72, 286, 178, [34, 252], notes, font_size=6.2)

    add_rect(d, 22, 72, 500, 83, stroke=WARNING, fill=WARNING_LIGHT, width=0.6)
    add_text(d, 29, 142, "施工与验收关键点", size=8.0, color=WARNING, bold=True)
    add_text(
        d,
        29,
        130,
        "① 888m为暂定工程量，实际长度按双方现场复测并签认的围栏中心线长度结算。",
        size=6.7,
        max_width=480,
    )
    add_text(
        d,
        29,
        117,
        "② 标准柱中心距不大于3000；遇转角、端部、门洞、沟谷、坡地时按J-03采用加强节点。",
        size=6.7,
        max_width=480,
    )
    add_text(
        d,
        29,
        104,
        "③ 网片安装应顺直、无明显翘曲；同一立面柱顶高差及线形偏差按合同验收条款控制。",
        size=6.7,
        max_width=480,
    )
    add_text(
        d,
        29,
        91,
        "④ 未经书面确认，不得以Q355C、Q355D、Q235C或Q235D替代本图明确的Q355E构件。",
        size=6.7,
        color=WARNING,
        max_width=480,
        bold=True,
    )


def foundation_section(
    d: Drawing,
    x: float,
    ground: float,
    *,
    diameter: int,
    hf: int,
    ha: int,
    lp: int,
    code: str,
    post_label: str,
    reinforced: bool = False,
) -> None:
    scale = 0.052
    dia = diameter * scale
    top = ground + 100 * scale
    bottom = ground - hf * scale
    stone_bottom = bottom - 200 * scale
    post_w = (100 if reinforced else 80) * scale
    post_bottom = ground - ha * scale

    add_rect(d, x - 55, stone_bottom - 8, 110, ground - stone_bottom + 8, stroke=colors.transparent, fill=EARTH, width=0)
    draw_ground(d, x - 55, x + 55, ground)
    draw_hatch_rect(d, x - dia / 2, bottom, dia, top - bottom, fill=CONCRETE, spacing=4)
    draw_hatch_rect(d, x - dia / 2 - 5, stone_bottom, dia + 10, bottom - stone_bottom, fill=STONE, spacing=3.5)
    add_rect(d, x - post_w / 2, post_bottom, post_w, 170, stroke=INK, fill=GRAY_LIGHT, width=0.75)

    if reinforced:
        for dx in (-dia / 2 + 5, 0, dia / 2 - 5):
            add_line(d, x + dx, bottom + 5, x + dx, top - 5, color=WARNING, width=1.0)
        for yy in [bottom + 12 + i * 15 for i in range(8)]:
            add_line(d, x - dia / 2 + 3, yy, x + dia / 2 - 3, yy, color=DIM, width=0.35)

    dim_h(d, x - dia / 2, x + dia / 2, bottom, bottom - 14, f"D={diameter}")
    dim_v(d, bottom, top, x + dia / 2, x + 43, f"Hf={hf}")
    dim_v(d, post_bottom, ground, x - post_w / 2, x - 40, f"ha={ha}")
    add_text(d, x, stone_bottom - 8, "碎石垫层200", size=6.3, anchor="middle")
    add_text(d, x + 22, ground - 70, "C30，抗冻等级F200", size=6.3, color=ACCENT)
    add_text(d, x, ground + 151, f"{post_label}  Lp={lp}", size=6.7, anchor="middle", color=GREEN, bold=True)
    add_text(d, x, ground + 139, code, size=7.5, anchor="middle", color=ACCENT, bold=True)


def draw_j02(d: Drawing) -> None:
    sheet_frame(d, "J-02", "普通基础及连接节点图")
    section_title(d, 22, 548, 320, "1  FD-01普通直线柱基础  S=1:10")
    foundation_section(d, 185, 397, diameter=300, hf=1900, ha=1200, lp=4200, code="FD-01", post_label="P1 80×80×3.0")
    add_text(d, 38, 222, "基础底标高 Zb=-1.800", size=7.2, color=ACCENT, bold=True)
    add_text(d, 38, 210, "柱顶标高 +3.000", size=7.0)
    add_text(d, 38, 198, "基础顶高出地面100", size=7.0)
    add_text(d, 38, 186, "基底不得有浮土、冰雪或积水", size=7.0, color=WARNING)

    section_title(d, 350, 548, 230, "2  CN-01面板与立柱连接")
    x, y = 380, 315
    add_rect(d, x + 30, y, 12, 190, stroke=INK, fill=GRAY_LIGHT, width=0.9)
    add_rect(d, x + 42, y + 35, 115, 8, stroke=GREEN, fill=GREEN_LIGHT, width=0.7)
    add_rect(d, x + 42, y + 95, 115, 8, stroke=GREEN, fill=GREEN_LIGHT, width=0.7)
    add_rect(d, x + 42, y + 155, 115, 8, stroke=GREEN, fill=GREEN_LIGHT, width=0.7)
    for yy in (y + 39, y + 99, y + 159):
        add_rect(d, x + 38, yy - 7, 18, 14, stroke=INK, fill=BLUE_LIGHT, width=0.5)
        add_circle(d, x + 47, yy, 2.5, stroke=ACCENT, fill=colors.white, width=0.5)
    add_text(d, x + 70, y + 178, "F1围框", size=6.6, color=GREEN)
    add_text(d, x + 55, y + 119, "连接耳板 t=4", size=6.6, color=ACCENT)
    add_text(d, x + 55, y + 60, "BL1：M12防松、防拆螺栓", size=6.6, color=WARNING)
    add_text(d, x + 30, y - 15, "CN-01", size=7.5, color=ACCENT, bold=True)
    add_text(d, x + 30, y - 28, "竖向连接点间距不大于800", size=6.5)
    add_text(d, x + 30, y - 40, "螺栓外露丝扣2～3扣", size=6.5)

    section_title(d, 588, 548, 230, "3  CN-07现场防腐修补")
    repair_rows = [
        ["工序", "控制要求"],
        ["表面处理", "除去焊渣、锈蚀、油污，边缘打磨成缓坡"],
        ["锌层修补", "采用富锌材料，干膜厚度不低于原体系要求"],
        ["中间/面层", "与原防腐体系配套，覆盖修补边缘不少于50"],
        ["检查", "外观连续无漏涂；干膜厚度抽检并形成记录"],
        ["限制", "雨雪、结露或母材温度不满足产品要求时不得涂装"],
    ]
    draw_table(d, 588, 330, 230, 208, [55, 175], repair_rows, font_size=6.5)

    section_title(d, 350, 318, 468, "4  浇筑前隐蔽验收与施工顺序")
    steps = [
        ("01", "定位放线", "复核中心线、转角、端点及柱距"),
        ("02", "试坑确认", "核实砂砾土、fak及地下水条件"),
        ("03", "成孔清底", "孔径、孔深、垫层厚度实测"),
        ("04", "立柱定位", "核对ha、Lp、方向及临时支撑"),
        ("05", "甲方验收", "隐蔽验收签字后方可浇筑"),
        ("06", "浇筑养护", "C30 F200；留存供货及养护记录"),
    ]
    start_x = 365
    for index, (no, title, body) in enumerate(steps):
        bx = start_x + (index % 3) * 145
        by = 223 if index < 3 else 120
        add_rect(d, bx, by, 132, 78, stroke=ACCENT, fill=ACCENT_LIGHT, width=0.55, radius=2)
        add_circle(d, bx + 18, by + 55, 10, stroke=ACCENT, fill=colors.white, width=0.6)
        add_text(d, bx + 18, by + 52.5, no, size=6.7, anchor="middle", color=ACCENT, bold=True)
        add_text(d, bx + 35, by + 56, title, size=7.3, color=ACCENT, bold=True)
        add_text(d, bx + 10, by + 34, body, size=6.4, max_width=112)
        if index % 3 < 2:
            add_line(d, bx + 132, by + 39, bx + 142, by + 39, color=ACCENT, width=0.6)

    add_rect(d, 22, 72, 320, 108, stroke=WARNING, fill=WARNING_LIGHT, width=0.6)
    add_text(d, 30, 164, "FD-01适用条件（须同时满足）", size=8.0, color=WARNING, bold=True)
    conditions = [
        "1. 地基土经现场确认属于密实砂砾土，地基承载力特征值fak≥150kPa；",
        "2. 基础开挖范围内无地下水，孔壁能够保持稳定；",
        "3. 网体有效透风率≥75%，且未擅自增加广告布、挡风板等封闭面层；",
        "4. 不位于转角、端部、门洞、沟谷、低洼、冲刷、回填土或明显软弱地段。",
    ]
    add_text(d, 30, 148, "\n".join(conditions), size=6.6, max_width=298, leading=9.5)
    add_text(
        d,
        30,
        80,
        "任一条件不满足时，停止采用FD-01，按J-03选用加强基础并办理书面确认。",
        size=6.8,
        color=WARNING,
        max_width=298,
        bold=True,
    )


def node_box(d: Drawing, x: float, y: float, w: float, h: float, title: str, code: str) -> None:
    add_rect(d, x, y, w, h, stroke=INK, fill=colors.white, width=0.55)
    add_rect(d, x, y + h - 22, w, 22, stroke=INK, fill=BLUE_LIGHT, width=0.4)
    add_text(d, x + 8, y + h - 15, title, size=7.4, bold=True)
    add_text(d, x + w - 8, y + h - 15, code, size=7.4, anchor="end", color=ACCENT, bold=True)


def draw_j03(d: Drawing) -> None:
    sheet_frame(d, "J-03", "特殊节点适用条件及验收控制图")
    section_title(d, 22, 548, 796, "1  特殊节点与基础选型")

    boxes = [
        (22, 368, 190, 165, "转角、端部加强", "FD-02"),
        (218, 368, 190, 165, "门洞围栏收口", "FD-03"),
        (414, 368, 190, 165, "冲沟、低洼防冲刷", "FD-04"),
        (610, 368, 208, 165, "坡地及高差处理", "FD-05"),
    ]
    for box in boxes:
        node_box(d, *box)

    # FD-02: corner plan and reinforced base callout.
    x, y = 22, 368
    cx, cy = x + 82, y + 78
    add_rect(d, cx - 7, cy - 7, 14, 14, stroke=INK, fill=GRAY_LIGHT, width=0.8)
    add_rect(d, cx + 7, cy - 4, 78, 8, stroke=GREEN, fill=GREEN_LIGHT, width=0.7)
    add_rect(d, cx - 4, cy + 7, 8, 60, stroke=GREEN, fill=GREEN_LIGHT, width=0.7)
    add_circle(d, cx, cy, 28, stroke=ACCENT, fill=None, width=0.6)
    add_text(d, x + 12, y + 38, "P2：100×100×3.0，Q355E", size=6.4, color=ACCENT)
    add_text(d, x + 12, y + 25, "D=500，Hf=2000，ha=1300", size=6.4)
    add_text(d, x + 12, y + 12, "6Φ12纵筋，Φ8@200箍筋", size=6.4, color=WARNING)

    # FD-03: door closure without door load.
    x, y = 218, 368
    add_rect(d, x + 35, y + 45, 9, 82, stroke=INK, fill=GRAY_LIGHT, width=0.7)
    add_rect(d, x + 147, y + 45, 9, 82, stroke=INK, fill=GRAY_LIGHT, width=0.7)
    add_line(d, x + 44, y + 88, x + 147, y + 88, color=ACCENT, width=0.5, dash=[4, 2])
    dim_h(d, x + 44, x + 147, y + 88, y + 71, "门洞净宽按现场确认")
    add_text(d, x + 20, y + 32, "P3+FD-02，仅作围栏收口", size=6.4, color=ACCENT)
    add_text(d, x + 20, y + 18, "门扇、轨道、电机荷载不得传给P3", size=6.3, color=WARNING, bold=True)

    # FD-04: drainage.
    x, y = 414, 368
    add_polyline(
        d,
        [(x + 8, y + 100), (x + 52, y + 98), (x + 82, y + 51), (x + 112, y + 38), (x + 142, y + 52), (x + 180, y + 99)],
        color=INK,
        width=0.9,
    )
    for px in (x + 52, x + 180):
        add_rect(d, px - 4, y + 98, 8, 52, stroke=INK, fill=GRAY_LIGHT, width=0.7)
        add_circle(d, px, y + 84, 12, stroke=ACCENT, fill=CONCRETE, width=0.6)
    add_polyline(d, [(x + 75, y + 53), (x + 92, y + 41), (x + 107, y + 47), (x + 123, y + 39), (x + 145, y + 52)], color=GRAY, width=1.0)
    add_line(d, x + 82, y + 62, x + 150, y + 62, color=ACCENT, width=0.8)
    add_text(d, x + 91, y + 68, "保留排洪断面", size=6.2, color=ACCENT)
    add_text(d, x + 12, y + 18, "P2+FD-02；块石护脚+300厚碎石反滤", size=6.2, color=WARNING)

    # FD-05: stepped layout.
    x, y = 610, 368
    ground_pts = [(x + 10, y + 48), (x + 62, y + 48), (x + 62, y + 75), (x + 118, y + 75), (x + 118, y + 103), (x + 195, y + 103)]
    add_polyline(d, ground_pts, color=INK, width=0.9)
    for px, gy in ((x + 28, y + 48), (x + 78, y + 75), (x + 134, y + 103), (x + 186, y + 103)):
        add_rect(d, px - 3, gy, 6, 58, stroke=INK, fill=GRAY_LIGHT, width=0.6)
    add_line(d, x + 28, y + 106, x + 78, y + 133, color=GREEN, width=1.0)
    add_line(d, x + 78, y + 133, x + 134, y + 161, color=GREEN, width=1.0)
    add_line(d, x + 134, y + 161, x + 186, y + 161, color=GREEN, width=1.0)
    add_text(d, x + 12, y + 28, "单跨高差≤150：可顺坡加工", size=6.2)
    add_text(d, x + 12, y + 14, "单跨高差>150：采用台阶式布置", size=6.2, color=WARNING)

    section_title(d, 22, 355, 250, "2  结构设计环境输入")
    env_rows = [
        ["项目", "合同输入", "施工控制含义"],
        ["基本风压", "0.60kN/m2", "主体设计工况"],
        ["敏感性风压", "0.70kN/m2", "风口、不利工况复核"],
        ["基本雪压", "0.80kN/m2", "顶部积雪、结冰复核"],
        ["环境温度", "-40℃～+43℃", "材料、焊接及防腐控制"],
        ["设计冻深", "1.80m", "基础与抗冻胀边界"],
        ["地基承载力", "fak≥150kPa", "低于时停止采用FD-01"],
        ["地下水", "无地下水", "须由现场试坑关闭"],
        ["网体透风率", "≥75%", "增设实体面层须重新复核"],
    ]
    draw_table(d, 22, 178, 250, 170, [64, 72, 114], env_rows, font_size=6.2)

    section_title(d, 280, 355, 260, "3  基础选型及停止条件")
    select_rows = [
        ["位置", "柱/基础", "选用条件"],
        ["普通直线段", "P1/FD-01", "同时满足J-02四项适用条件"],
        ["转角、端部", "P2/FD-02", "双向受力或单侧受力位置"],
        ["门洞收口", "P3/FD-03", "仅收口，不承受门扇荷载"],
        ["冲沟、低洼", "P2/FD-04", "保留排水断面并防冲刷"],
        ["坡地、高差", "FD-05", "顺坡或台阶式，控制底部空隙"],
        ["回填/软弱土", "停止施工", "换填、检测并由结构人员确认"],
        ["发现地下水", "停止施工", "排水及基础方案书面变更"],
        ["网体被封闭", "停止施工", "按实际风荷载重新设计"],
    ]
    draw_table(d, 280, 178, 260, 170, [66, 66, 128], select_rows, font_size=6.2)

    section_title(d, 548, 355, 270, "4  验收控制与资料")
    check_rows = [
        ["验收项目", "控制要求", "资料"],
        ["材料", "牌号、规格、批次可追溯", "质保书/抽检"],
        ["孔径孔深", "对应FD编号逐孔核验", "隐蔽记录/照片"],
        ["立柱参数", "ha、Lp、方向分别实测", "测量记录"],
        ["混凝土", "C30，抗冻等级F200", "合格证/供货单"],
        ["垂直及线形", "符合合同允许偏差", "实测记录"],
        ["连接", "无松动、虚焊、漏焊", "检查记录"],
        ["防腐", "连续完整，修补合格", "抽检/修补记录"],
        ["排水防冲", "不积水、不堵沟、不淘空", "完工影像"],
    ]
    draw_table(d, 548, 178, 270, 170, [67, 118, 85], check_rows, font_size=6.1)

    section_title(d, 22, 168, 796, "5  停止检查点（未经书面确认不得继续）")
    hold_rows = [
        ["编号", "停止检查点", "责任及关闭条件"],
        ["H1", "测量放线、转角及特殊节点定位完成", "双方现场复核并形成放线记录"],
        ["H2", "试坑完成，土质、fak、地下水条件明确", "检测或现场记录满足基础选型条件"],
        ["H3", "首件材料和焊接样件完成", "材质、壁厚、焊缝、防腐封样确认"],
        ["H4", "基础成孔、垫层、立柱定位完成", "甲方隐蔽验收签字后方可浇筑"],
        ["H5", "基础达到安装条件", "强度、养护、柱位及垂直度记录齐全"],
        ["H6", "分段安装完成", "实测实量、影像及缺陷整改闭合"],
    ]
    draw_table(d, 22, 72, 796, 89, [48, 445, 303], hold_rows, font_size=6.4)


def render_preview(combined: Path) -> list[Path]:
    PREVIEW.mkdir(parents=True, exist_ok=True)
    document = pdfium.PdfDocument(str(combined))
    paths: list[Path] = []
    # A1 at 200 dpi: 23.39 inches × 200 ≈ 4678 pixels wide.
    scale = 200 / 72
    for index in range(len(document)):
        page = document[index]
        bitmap = page.render(scale=scale)
        image = bitmap.to_pil()
        path = PREVIEW / f"J-{index + 1:02d}.png"
        image.save(path, "PNG", optimize=True)
        paths.append(path)
        bitmap.close()
        page.close()
    document.close()
    return paths


def build_all() -> list[Path]:
    register_fonts()
    OUT.mkdir(parents=True, exist_ok=True)
    PREVIEW.mkdir(parents=True, exist_ok=True)
    draw_functions = [draw_j01, draw_j02, draw_j03]
    generated: list[Path] = []
    individual_pdfs: list[Path] = []

    for (stem, _number, _name), draw_function in zip(SHEETS, draw_functions):
        drawing = new_drawing()
        draw_function(drawing)
        pdf_path = OUT / f"{stem}.pdf"
        svg_path = OUT / f"{stem}.svg"
        renderPDF.drawToFile(drawing, str(pdf_path))
        renderSVG.drawToFile(drawing, str(svg_path))
        if pdf_path.stat().st_size < 1_000 or svg_path.stat().st_size < 1_000:
            raise RuntimeError(f"施工图生成失败：{stem}")
        individual_pdfs.append(pdf_path)
        generated.extend([pdf_path, svg_path])

    combined = OUT / "围栏工程合同施工图1.1.pdf"
    writer = PdfWriter()
    for path in individual_pdfs:
        reader = PdfReader(path)
        writer.add_page(reader.pages[0])
    writer.add_metadata(
        {
            "/Title": "围栏工程合同施工图1.1",
            "/Subject": "J-01、J-02、J-03；合同施工图；供施工使用",
            "/Author": "围栏工程合同双方",
        }
    )
    with combined.open("wb") as handle:
        writer.write(handle)
    generated.append(combined)
    generated.extend(render_preview(combined))
    return generated


if __name__ == "__main__":
    for generated_path in build_all():
        print(generated_path)
