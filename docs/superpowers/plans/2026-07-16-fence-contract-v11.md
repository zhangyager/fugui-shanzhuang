# Fence Contract 1.1 Formal Release Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build a standalone 1.1 fence construction contract in DOCX and PDF, with three clean construction drawings physically included, a −40℃/Q355E material basis, no earlier-version residue, and fully verified mixed-size output.

**Architecture:** Keep the approved contract source, 1.1 drawing generator, and 1.1 publication builder independent from the earlier release files so old wording cannot leak into the formal package. Reuse only generic Markdown/DOCX layout primitives and generic drawing primitives. Build the formal DOCX with A4 body pages plus three A3 drawing reproductions; build the formal PDF from an A4 body-only Word export plus three original A1 vector drawing PDFs.

**Tech Stack:** Python 3, `python-docx`, ReportLab, `pypdf`, `pypdfium2`, `Pillow`, Microsoft Word export through `scripts/export_docx_pdf.ps1`, `unittest`, PowerShell, Git.

## Global Constraints

- The formal contract may identify itself only as `1.1正式版`; it must not contain `V0.*`, `V1.0`, `V0.7-D1`, “报审深化”, “报审版”, “非施工版”, “原始版本”, “历史版本”, “修订版”, or comparison text.
- The formal contract, drawings, DOCX package properties, and PDF text layer must not contain `−45℃`, `-45℃`, `−42℃`, or `-42℃`.
- The minimum design control temperature is exactly `−40℃`; the maximum temperature remains `+43℃`.
- P1, P2, P3, F1, B1, B2, C1, and other load-bearing or welded steel members require Q355E or an approved equivalent with traceable −40℃ impact-toughness evidence.
- M1, M2, BL1, and CP1 are not uniformly forced to Q355E, but require product-specific −40℃ suitability evidence.
- The current commercial facts remain: 888.00m, CNY 294,523.16 tax-inclusive base price, 30% secured or 20% unsecured advance path, and 3% retention returned as 2% after two years plus 1% after three years.
- The owner is a natural person. The contractor issues the legally applicable invoice; the owner does not require a special VAT invoice or input-credit eligibility.
- DOCX body pages are A4 portrait; the three embedded drawing pages are A3 landscape reproductions labeled `原图A1，本页按比例缩印`.
- PDF body pages are A4; the three appended construction drawing pages are original A1 landscape vector pages.
- J-01, J-02, and J-03 must be physical parts of both formal files, not external file links.
- Existing V1.0 files and existing `output/pdf` drawings are read-only historical inputs and must not be overwritten.
- No fabricated structural calculation, geotechnical report, test report, design seal, or professional signature may be introduced.
- Site-dependent wind, snow, frost depth, soil, bearing-capacity, and groundwater values are drawing applicability conditions and pre-construction hold points, not unconditional statements of verified site fact.
- All file edits use `apply_patch`; generated document, drawing, render, and formatting outputs may be produced by the approved build tools.

## File Structure

### Create

- `围栏工程/围栏工程施工合同1.1.md` — standalone approved contract source with no transformation from an earlier release at build time.
- `scripts/build_fence_drawings_v11.py` — generates clean J-01/J-02/J-03 A1 SVG/PDF drawings and high-resolution PNG reproductions.
- `scripts/build_contract_v11_release.py` — validates the source, builds the formal DOCX/body-only DOCX, assembles the final PDF, renders previews, and audits packages.
- `tests/test_fence_drawings_v11.py` — drawing geometry, text, material, temperature, and residue tests.
- `tests/test_contract_v11_release.py` — source, DOCX, PDF, commercial-fact, embedded-media, and residue tests.
- `tests/verify_contract_v11_outputs.py` — deterministic final-output audit and render manifest.
- `output/contract-v11/J-01_围栏标准立面及材料构造图.pdf`
- `output/contract-v11/J-01_围栏标准立面及材料构造图.svg`
- `output/contract-v11/J-02_普通基础及连接节点图.pdf`
- `output/contract-v11/J-02_普通基础及连接节点图.svg`
- `output/contract-v11/J-03_特殊节点适用条件及验收控制图.pdf`
- `output/contract-v11/J-03_特殊节点适用条件及验收控制图.svg`
- `output/contract-v11/围栏工程合同施工图1.1.pdf`
- `围栏工程/围栏工程施工合同1.1正式版.docx`
- `围栏工程/围栏工程施工合同1.1正式版.pdf`

### Reuse without semantic modification

- `scripts/build_contract_v10_release.py:181-916` — generic Markdown block parsing, Word styles, table layout, numbering, headings, header/footer, atomic DOCX saving, and baseline package audit helpers.
- `scripts/build_fence_drawings.py:80-447` — fonts, A1 drawing canvas, line/shape/text/dimension/table primitives.
- `scripts/build_fence_drawings.py:527-532` — ground-line primitive.
- `scripts/build_fence_drawings.py:684-728` — FD-01 section and detail-box geometry helpers.
- `scripts/build_fence_drawings.py:865-902` — FD-02 section geometry helper.
- `scripts/export_docx_pdf.ps1` — Word-based DOCX-to-PDF export.

### Temporary outputs

- `tmp/contract-v11/body-only.docx`
- `tmp/contract-v11/body-only.pdf`
- `tmp/contract-v11/formal-docx-export.pdf`
- `tmp/contract-v11/drawings/*.png`
- `tmp/contract-v11/docx-render/page-*.png`
- `tmp/contract-v11/pdf-render/page-*.png`
- `tmp/contract-v11/verification-manifest.json`

---

### Task 1: Standalone 1.1 Contract Source

**Files:**

- Create: `围栏工程/围栏工程施工合同1.1.md`
- Create: `tests/test_contract_v11_release.py`
- Reference: `docs/superpowers/specs/2026-07-16-fence-contract-v11-design.md`
- Reference: `围栏工程/围栏施工合同V1.0.md`

**Interfaces:**

- Produces: `SOURCE = ROOT / "围栏工程" / "围栏工程施工合同1.1.md"`
- Produces: stable headings and exact fact anchors consumed by `build_contract_v11_release.validate_contract_text(text: str) -> dict[str, str]`
- Produces: attachment headings consumed by the Markdown-to-DOCX builder.

- [ ] **Step 1: Write failing source-cleanliness and fact tests**

Add the following test skeleton and constants to `tests/test_contract_v11_release.py`:

```python
from __future__ import annotations

import re
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "围栏工程" / "围栏工程施工合同1.1.md"

FORBIDDEN = (
    r"V0\.\d+",
    r"V1\.0",
    r"V0\.7-D1",
    r"报审深化",
    r"报审版",
    r"非施工版",
    r"原始版本",
    r"历史版本",
    r"修订版",
    r"与其他版本比较",
    r"[−-]45\s*℃",
    r"[−-]42\s*℃",
)

REQUIRED = (
    "围栏工程施工合同",
    "**1.1正式版**",
    "甲方为自然人",
    "暂定围栏长度888.00米",
    "294,523.16元",
    "按含税调整单价331.67元/米计算",
    "30%预付款",
    "20%预付款",
    "质量保证金3%",
    "第一笔为结算总价的2%",
    "第二笔为结算总价的1%",
    "−40℃至+43℃",
    "Q355E",
    "合同施工图",
    "J-01",
    "J-02",
    "J-03",
)


class ContractV11SourceTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.text = SOURCE.read_text(encoding="utf-8")

    def test_source_exists_and_is_standalone(self) -> None:
        self.assertGreater(len(self.text), 20_000)
        for pattern in FORBIDDEN:
            self.assertIsNone(re.search(pattern, self.text), pattern)

    def test_source_contains_approved_facts(self) -> None:
        for anchor in REQUIRED:
            self.assertIn(anchor, self.text)
        self.assertGreaterEqual(self.text.count("294,523.16元"), 4)
        self.assertEqual(self.text.count("质量保证金3%"), 1)

    def test_source_has_complete_contract_and_attachments(self) -> None:
        headings = (
            "## 第一条　工程概况、承包范围和合同文件",
            "## 第二条　合同价款、含税口径与结算",
            "## 第三条　付款方式、履约担保和质量保证金",
            "## 第四条　工期、开工条件和停工处理",
            "## 第五条　材料、低温性能、结构安全和耐久性",
            "## 第六条　施工组织、安全文明施工和现场保护",
            "## 第七条　材料进场、封样、检验和隐蔽验收",
            "## 第八条　竣工验收、结算和资料移交",
            "## 第九条　质量责任、保修和维护",
            "## 第十条　甲乙双方权利义务",
            "## 第十一条　变更、签证和现场条件变化",
            "## 第十二条　暂停、解除和退场结算",
            "## 第十三条　违约责任",
            "## 第十四条　不可抗力",
            "## 第十五条　通知和争议解决",
            "## 第十六条　合同生效、份数和签署",
            "## 附件1　工程量及报价清单",
            "## 附件2　施工前及履约过程确认表",
            "## 附件3　资料移交和验收清单",
            "## 附件4　合同施工图目录",
        )
        for heading in headings:
            self.assertEqual(self.text.count(heading), 1, heading)
```

- [ ] **Step 2: Run the source tests and confirm the intended failure**

Run:

```powershell
python -m unittest tests/test_contract_v11_release.py -v
```

Expected: FAIL because `围栏工程/围栏工程施工合同1.1.md` does not exist.

- [ ] **Step 3: Write the complete standalone contract source**

Create `围栏工程/围栏工程施工合同1.1.md` as a complete contract, not as a runtime transformation. Use the section inventory asserted above and the following exact substantive rules:

```markdown
# 围栏工程施工合同

**1.1正式版**

甲方（发包人）：________________
身份证号码：________________
联系地址：________________
联系电话：________________

乙方（承包人）：________________
统一社会信用代码：________________
住所：________________
法定代表人或负责人：________________
联系电话：________________

甲方为自然人。双方依据《中华人民共和国民法典》及其他适用法律法规，在平等、自愿和诚实信用的基础上，就围栏工程施工事项订立本合同。
```

The body must directly state all of the following without mentioning how the terms evolved:

1. Project location is the confirmed West Gobi Town site; scope includes 888.00m provisional length, 3000mm above-ground height, supply, fabrication, foundation, installation, corrosion protection, testing, acceptance, and handover.
2. File priority is: later supplemental agreement/effective signed variation; current contract body; signed J-01/J-02/J-03 and corresponding structural/durability review; Attachment 1; approved samples and inspection records. Mandatory standards override the hierarchy.
3. Base price is CNY 294,523.16 tax inclusive; length adjustment is CNY 331.67/m; final price uses the existing `294,523.16 + (L - 888.00) × 331.67 + V + T - D` formula and defines every variable once.
4. Attachment 1 is the current price baseline. Q355E, durability concrete, enhanced galvanizing/coating, soil-corrosion work, temperature-movement details, and related tests are mandatory. Amounts absent from Attachment 1 use pre-work net-difference variation: replacement deduction, required-work addition, fixed tax-inclusive unit rate, net amount, schedule effect, evidence, owner signature, contractor seal.
5. Invoice language states that the owner is a natural person, the contractor uses its legally applicable rate, no special VAT invoice or input credit is required, and a rate change alone does not change the tax-inclusive price.
6. Payment paths are exactly `30% + 30% + 20% + 17% + 3%` with an advance guarantee, or `20% + 30% + 20% + 27% + 3%` without it and with the agreed alternative performance security.
7. Retention is exactly 3%; 2% returns after the two-year overall defect period, 1% returns after the three-year corrosion/coating period; an acceptable quality guarantee may replace cash and duplicate security is prohibited.
8. Pre-construction work must close within 90 calendar days after advance payment, and construction duration remains 35 calendar days after the notice to proceed, subject to documented extensions.
9. Temperature input is exactly −40℃ to +43℃. P1/P2/P3/F1/B1/B2/C1 and all other load-bearing or welded steel are Q355E or an approved equivalent. Q355C/D and Q235C/D are not direct substitutes without equivalent evidence and structural review.
10. For 2.5mm/3.0mm cold-formed tubes, accept parent-coil/plate heat evidence, finished-product traceability, manufacturing documentation, manufacturer low-temperature suitability, and structural review instead of an unrepresentative finished-tube Charpy specimen.
11. Weld consumables, weld metal, heat-affected zone, WPS/PQR or applicable process evidence, factory welding sequence, galvanizing/coating repair, and no ordinary-paint-only repair are explicit.
12. M1/M2/BL1/CP1 use product-specific −40℃ suitability and are not automatically Q355E.
13. The drawing applicability inputs are 0.60kN/m² basic wind pressure, 0.70kN/m² sensitivity wind pressure, 0.80kN/m² snow pressure, 1.80m frost depth, fak≥150kPa, no groundwater in the FD-01 excavation range, and effective porosity≥75%.
14. These site inputs are preconditions. Representative test pits occur every 200–250m and at every corner, opening, gully, fill, weak soil, and abnormal point. Any mismatch triggers an immediate stop, supplemental calculation/drawing, price/time submission, owner signature, and contractor seal.
15. The contract does not assert nonexistent calculations, reports, seals, or signatures. The contractor retains statutory construction, safety, review, testing, and documentation responsibility.
16. The J-01/J-02/J-03 drawing directory identifies all three as physical contract attachments. Each drawing has owner confirmation, contractor seal, and structural-review signature fields.
17. Signature pages provide two original counterparts, one per party, and blank fields only for actual party, date, account, selected payment path, actual site evidence, variation identifiers, and signatures.

Attachment 1 must reproduce the current quotation arithmetic while changing historical notes into direct present-tense price boundaries. Attachment 2 must group fields by `签署/申请预付款前`, `采购、加工或开工前`, `施工及隐蔽验收阶段`, and `竣工验收及结算前`. Attachment 3 must list evidence by the same stages. Attachment 4 must list J-01/J-02/J-03, sheet size A1, status `合同施工图/供施工使用`, and the DOCX reproduction note.

- [ ] **Step 4: Run the source tests**

Run:

```powershell
python -m unittest tests/test_contract_v11_release.py -v
```

Expected: all `ContractV11SourceTests` PASS.

- [ ] **Step 5: Review the source for direct wording**

Run:

```powershell
rg -n "V0\\.|V1\\.0|报审|非施工|原始版本|历史版本|修订版|比较|[−-](45|42)\\s*℃" "围栏工程/围栏工程施工合同1.1.md"
```

Expected: no output.

- [ ] **Step 6: Commit the standalone contract source**

```powershell
git add -- "围栏工程/围栏工程施工合同1.1.md" "tests/test_contract_v11_release.py"
git commit -m "feat: add standalone fence contract 1.1 source"
```

### Task 2: Clean 1.1 Construction Drawings

**Files:**

- Create: `scripts/build_fence_drawings_v11.py`
- Create: `tests/test_fence_drawings_v11.py`
- Generate: `output/contract-v11/*`
- Generate: `tmp/contract-v11/drawings/*.png`
- Reference: `scripts/build_fence_drawings.py:80-447`
- Reference: `scripts/build_fence_drawings.py:527-1030`

**Interfaces:**

- Produces: `build_all(output_dir: Path = OUT, preview_dir: Path = PREVIEW) -> list[Path]`
- Produces: `render_sheet_png(pdf_path: Path, png_path: Path, dpi: int = 200) -> Path`
- Produces: `DRAWING_PDFS: tuple[Path, Path, Path]` in J-01/J-02/J-03 order.
- Consumed by: `build_contract_v11_release.build_docx()` and `assemble_pdf()`.

- [ ] **Step 1: Write failing drawing tests**

Create `tests/test_fence_drawings_v11.py`:

```python
from __future__ import annotations

import re
import unittest
from pathlib import Path

from pypdf import PdfReader

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "output" / "contract-v11"
COMBINED = OUT / "围栏工程合同施工图1.1.pdf"
SHEETS = (
    ("J-01_围栏标准立面及材料构造图", "J-01"),
    ("J-02_普通基础及连接节点图", "J-02"),
    ("J-03_特殊节点适用条件及验收控制图", "J-03"),
)
FORBIDDEN = re.compile(
    r"V0\.\d+|V1\.0|V0\.7-D1|报审深化|报审版|非施工版|"
    r"原始版本|历史版本|修订版|[−-](?:45|42)\s*℃"
)


def extract(path: Path) -> str:
    return "\n".join(page.extract_text() or "" for page in PdfReader(path).pages)


class FenceDrawingV11Tests(unittest.TestCase):
    def test_combined_pdf_has_three_a1_landscape_pages(self) -> None:
        reader = PdfReader(COMBINED)
        self.assertEqual(len(reader.pages), 3)
        for page in reader.pages:
            width = float(page.mediabox.width) / 72 * 25.4
            height = float(page.mediabox.height) / 72 * 25.4
            self.assertAlmostEqual(width, 841, delta=1)
            self.assertAlmostEqual(height, 594, delta=1)

    def test_each_sheet_is_clean_and_current(self) -> None:
        for stem, drawing_no in SHEETS:
            pdf_path = OUT / f"{stem}.pdf"
            svg_path = OUT / f"{stem}.svg"
            self.assertTrue(pdf_path.is_file())
            self.assertTrue(svg_path.is_file())
            text = extract(pdf_path)
            self.assertIn(drawing_no, text)
            self.assertIn("合同施工图", text)
            self.assertIn("供施工使用", text)
            self.assertIn("1.1", text)
            self.assertIn("甲方确认", text)
            self.assertIn("乙方盖章", text)
            self.assertIn("结构复核", text)
            self.assertIsNone(FORBIDDEN.search(text), text)

    def test_j01_material_and_temperature_rules(self) -> None:
        text = extract(OUT / f"{SHEETS[0][0]}.pdf")
        for code in ("P1", "P2", "P3", "F1", "B1", "B2", "C1"):
            self.assertIn(code, text)
        self.assertIn("Q355E", text)
        self.assertIn("−40℃", text)
        self.assertIn("母材炉批", text)

    def test_j03_conditions_and_hold_points(self) -> None:
        text = extract(OUT / f"{SHEETS[2][0]}.pdf")
        for anchor in (
            "0.60kN/m²",
            "0.70kN/m²",
            "0.80kN/m²",
            "−40℃～+43℃",
            "1.80m",
            "fak≥150kPa",
            "施工前停止检查点",
            "不满足时停止受影响部位施工",
        ):
            self.assertIn(anchor, text)
```

- [ ] **Step 2: Run drawing tests and confirm failure**

Run:

```powershell
python -m unittest tests/test_fence_drawings_v11.py -v
```

Expected: FAIL because `output/contract-v11` does not exist.

- [ ] **Step 3: Implement a separate 1.1 drawing generator**

Create `scripts/build_fence_drawings_v11.py`. Import only the reusable primitives:

```python
from __future__ import annotations

from pathlib import Path

import pypdfium2 as pdfium
from pypdf import PdfReader, PdfWriter
from reportlab.graphics import renderPDF, renderSVG

from scripts import build_fence_drawings as base

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "output" / "contract-v11"
PREVIEW = ROOT / "tmp" / "contract-v11" / "drawings"
COMBINED = OUT / "围栏工程合同施工图1.1.pdf"
SHEETS = (
    ("J-01_围栏标准立面及材料构造图", "J-01"),
    ("J-02_普通基础及连接节点图", "J-02"),
    ("J-03_特殊节点适用条件及验收控制图", "J-03"),
)
DRAWING_PDFS = tuple(OUT / f"{stem}.pdf" for stem, _drawing_no in SHEETS)
```

Implement a new `draw_sheet_frame(d, drawing_no, drawing_name)` that has no watermark and writes:

```python
base.add_text(d, 25, base.PAGE_H_MM - 25, "西戈壁镇围栏工程合同施工图", size=16, bold=True)
base.add_text(d, 25, base.PAGE_H_MM - 35, drawing_name, size=11, color=base.GREEN, bold=True)
# Title block values:
# 当前标识 = 1.1
# 阶段 = 合同施工图
# 状态 = 供施工使用
# 签署栏 = 甲方确认 / 乙方盖章 / 结构复核
base.add_text(d, 20, 17, "尺寸以标注数值为准，不得按图量取。现场条件不符合适用条件时，停止受影响部位施工并办理书面复核。", size=7.5)
```

Implement independent `draw_j01`, `draw_j02`, and `draw_j03` functions. Reproduce the already approved geometry using the exact dimensions in the existing generator, but do not call the old `draw_sheet_frame`, `draw_j01`, `draw_j02`, or `draw_j03`. Replace the data tables with these exact rows:

```python
J01_MATERIAL_ROWS = [
    ["编号", "名称", "规格", "材料/表面处理"],
    ["P1", "普通主立柱", "80×80×2.5", "Q355E或等效；母材炉批可追溯；热浸镀锌+耐候浸塑"],
    ["P2", "转角、端部加强柱", "100×100×3.0", "Q355E或等效；防腐同P1"],
    ["P3", "门洞收口柱", "100×100×3.0", "Q355E或等效；不承担门扇及启闭荷载"],
    ["F1", "网片边框", "40×40×2.5", "Q355E或等效；热浸镀锌+耐候浸塑"],
    ["B1", "底部横梁", "40×80×2.5", "Q355E或等效；80方向竖向"],
    ["B2", "中部横梁", "40×40×2.5", "Q355E或等效；中心标高+2.000"],
    ["M1", "主体菱形网", "φ4.0；50×50", "产品级−40℃适用；有效透风率≥75%"],
    ["M2", "顶部防爬网", "板厚1.2；30×60", "产品级−40℃适用；外倾弧形"],
    ["C1", "连接耳板", "50×80×6", "Q355E或等效；工厂焊后整体防腐"],
    ["BL1", "连接螺栓", "M12；8.8级", "产品级−40℃适用；热浸镀锌；防松"],
    ["CP1", "方管封口帽", "t=2.0", "产品级−40℃适用；连续密封"],
]

J03_ENV_ROWS = [
    ["项目", "控制输入", "适用及关闭方式"],
    ["基本风压", "0.60kN/m²", "结构复核主工况"],
    ["敏感性风压", "0.70kN/m²", "结构复核不利工况"],
    ["基本雪压", "0.80kN/m²", "顶部积雪、结冰复核"],
    ["环境温度", "−40℃～+43℃", "材料、焊接、防腐、施工和温差节点"],
    ["设计冻深", "1.80m", "核对资料并复核抗冻胀构造"],
    ["地基承载力", "fak≥150kPa", "试坑/检测低于时停用FD-01"],
    ["地下水", "FD-01开挖范围无水", "代表性及异常位置试坑关闭"],
    ["网体透风率", "≥75%", "附加实体面层须重新复核"],
]

J03_HOLD_ROWS = [
    ["序号", "施工前停止检查点", "关闭要求"],
    ["1", "P1/P2/P3/F1/B1/B2强度、稳定、变形和顶部位移", "结构复核结论对应构件编号"],
    ["2", "M1/M2/C1/BL1、焊缝、压板和连接承载", "计算或适用证明对应节点编号"],
    ["3", "FD-01～FD-05抗倾覆、抗滑、抗拔、承载力和冻胀", "结论对应基础编号"],
    ["4", "每200～250m及异常位置试坑", "记录土质、fak、冻深和地下水"],
    ["5", "Q355E、焊材、网材、紧固件和防腐体系", "批次追溯、−40℃适用资料和封样齐全"],
    ["6", "特殊柱位、基础量和净差签证", "采购、下料或浇筑前双方书面确认"],
]
```

Add this direct instruction on J-03:

```python
base.add_text(
    d,
    22,
    56,
    "任一适用条件不满足时停止受影响部位施工；提交现场记录、补充计算、补充图纸及价款工期影响，经书面确认后实施。",
    size=7.0,
    color=base.WARNING,
    bold=True,
    max_width=790,
)
```

Implement rendering and combined-PDF assembly:

```python
def render_sheet_png(pdf_path: Path, png_path: Path, dpi: int = 200) -> Path:
    png_path.parent.mkdir(parents=True, exist_ok=True)
    pdf = pdfium.PdfDocument(str(pdf_path))
    page = pdf[0]
    bitmap = page.render(scale=dpi / 72)
    bitmap.to_pil().save(png_path, "PNG", optimize=True)
    bitmap.close()
    page.close()
    pdf.close()
    return png_path


def build_all(output_dir: Path = OUT, preview_dir: Path = PREVIEW) -> list[Path]:
    base.register_fonts()
    output_dir.mkdir(parents=True, exist_ok=True)
    preview_dir.mkdir(parents=True, exist_ok=True)
    draw_functions = (draw_j01, draw_j02, draw_j03)
    pdfs: list[Path] = []
    outputs: list[Path] = []
    for (stem, _drawing_no), draw_fn in zip(SHEETS, draw_functions):
        drawing = base.new_drawing()
        draw_fn(drawing)
        pdf_path = output_dir / f"{stem}.pdf"
        svg_path = output_dir / f"{stem}.svg"
        renderPDF.drawToFile(drawing, str(pdf_path))
        renderSVG.drawToFile(drawing, str(svg_path))
        png_path = preview_dir / f"{stem}.png"
        render_sheet_png(pdf_path, png_path)
        pdfs.append(pdf_path)
        outputs.extend((pdf_path, svg_path, png_path))
    writer = PdfWriter()
    for pdf_path in pdfs:
        for page in PdfReader(pdf_path).pages:
            writer.add_page(page)
    writer.add_metadata({
        "/Title": "围栏工程合同施工图1.1",
        "/Subject": "J-01/J-02/J-03 合同施工图",
    })
    with COMBINED.open("wb") as stream:
        writer.write(stream)
    outputs.append(COMBINED)
    return outputs
```

- [ ] **Step 4: Build drawings and run the focused tests**

Run:

```powershell
python scripts/build_fence_drawings_v11.py
python -m unittest tests/test_fence_drawings_v11.py -v
```

Expected: three A1 PDFs, three SVGs, three high-resolution PNGs, one combined PDF; all drawing tests PASS.

- [ ] **Step 5: Inspect all three drawing renders**

Open each at original resolution:

- `tmp/contract-v11/drawings/J-01_围栏标准立面及材料构造图.png`
- `tmp/contract-v11/drawings/J-02_普通基础及连接节点图.png`
- `tmp/contract-v11/drawings/J-03_特殊节点适用条件及验收控制图.png`

Check title block, signatures, linework, table fit, Chinese glyphs, −40℃, Q355E, and no clipped frame. If any defect appears, patch the generator, rebuild, rerun tests, and re-inspect all three sheets.

- [ ] **Step 6: Commit the clean construction drawings**

```powershell
git add -- "scripts/build_fence_drawings_v11.py" "tests/test_fence_drawings_v11.py" "output/contract-v11"
git commit -m "feat: generate fence contract 1.1 construction drawings"
```

### Task 3: Formal DOCX with Embedded A3 Drawing Reproductions

**Files:**

- Create: `scripts/build_contract_v11_release.py`
- Modify: `tests/test_contract_v11_release.py`
- Generate: `围栏工程/围栏工程施工合同1.1正式版.docx`
- Generate: `tmp/contract-v11/body-only.docx`

**Interfaces:**

- Consumes: validated source text from Task 1.
- Consumes: three 200dpi PNGs from Task 2.
- Produces: `validate_contract_text(text: str) -> dict[str, str]`
- Produces: `build_docx(text: str, output: Path, *, include_drawings: bool) -> Path`
- Produces: `audit_docx(path: Path) -> dict[str, int]`
- Produces: formal DOCX and body-only DOCX.

- [ ] **Step 1: Add failing builder and DOCX-package tests**

Extend `tests/test_contract_v11_release.py`:

```python
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn

from scripts import build_contract_v11_release as release

DOCX_OUT = ROOT / "围栏工程" / "围栏工程施工合同1.1正式版.docx"


class ContractV11DocxTests(unittest.TestCase):
    def test_validate_contract_text_returns_approved_facts(self) -> None:
        facts = release.validate_contract_text(SOURCE.read_text(encoding="utf-8"))
        self.assertEqual(facts["length"], "888.00米")
        self.assertEqual(facts["base_price"], "294,523.16元")
        self.assertEqual(facts["temperature"], "−40℃至+43℃")
        self.assertEqual(facts["retention"], "3%（2%满2年、1%满3年）")

    def test_formal_docx_has_a4_body_and_three_a3_drawing_sections(self) -> None:
        document = Document(DOCX_OUT)
        self.assertEqual(len(document.sections), 4)
        sizes = []
        for section in document.sections:
            sizes.append((
                round(section.page_width.mm),
                round(section.page_height.mm),
            ))
        self.assertEqual(sizes[0], (210, 297))
        self.assertEqual(sizes[1:], [(420, 297), (420, 297), (420, 297)])

    def test_formal_docx_embeds_three_drawings_and_has_no_review_markup(self) -> None:
        with ZipFile(DOCX_OUT) as package:
            names = set(package.namelist())
            media = [name for name in names if name.startswith("word/media/")]
            self.assertEqual(len(media), 3)
            self.assertNotIn("word/comments.xml", names)
            document_xml = package.read("word/document.xml").decode("utf-8")
            self.assertNotIn("<w:ins", document_xml)
            self.assertNotIn("<w:del", document_xml)
            self.assertIn("原图A1，本页按比例缩印", document_xml)

    def test_docx_visible_text_and_properties_are_clean(self) -> None:
        document = Document(DOCX_OUT)
        self.assertEqual(document.core_properties.title, "围栏工程施工合同1.1正式版")
        visible = "\n".join(p.text for p in document.paragraphs)
        for pattern in FORBIDDEN:
            self.assertIsNone(re.search(pattern, visible), pattern)
        self.assertIn("−40℃", visible)
        self.assertIn("Q355E", visible)
```

- [ ] **Step 2: Run DOCX tests and confirm failure**

Run:

```powershell
python -m unittest tests/test_contract_v11_release.py -v
```

Expected: FAIL because `scripts/build_contract_v11_release.py` and the DOCX do not exist.

- [ ] **Step 3: Implement source validation and fact extraction**

Create `scripts/build_contract_v11_release.py`. Import the generic V1.0 formatting helpers, but define all 1.1 semantics locally:

```python
from __future__ import annotations

import argparse
import re
from hashlib import sha256
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Mm
import pypdfium2 as pdfium
from pypdf import PdfReader, PdfWriter

from scripts import build_contract_v10_release as layout
from scripts import build_fence_drawings_v11 as drawings

ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "围栏工程" / "围栏工程施工合同1.1.md"
FORMAL_DOCX = ROOT / "围栏工程" / "围栏工程施工合同1.1正式版.docx"
FORMAL_PDF = ROOT / "围栏工程" / "围栏工程施工合同1.1正式版.pdf"
TEMP_ROOT = ROOT / "tmp" / "contract-v11"
BODY_DOCX = TEMP_ROOT / "body-only.docx"

FORBIDDEN_PATTERNS = (
    r"V0\.\d+",
    r"V1\.0",
    r"V0\.7-D1",
    r"报审深化",
    r"报审版",
    r"非施工版",
    r"原始版本",
    r"历史版本",
    r"修订版",
    r"与其他版本比较",
    r"[−-](?:45|42)\s*℃",
)
FACT_ANCHORS = {
    "length": ("888.00米", "暂定围栏长度888.00米"),
    "base_price": ("294,523.16元", "含税基准总价为人民币 **294,523.16元**"),
    "temperature": ("−40℃至+43℃", "温度范围为−40℃至+43℃"),
    "retention": ("3%（2%满2年、1%满3年）", "质量保证金3%"),
}


def validate_contract_text(text: str) -> dict[str, str]:
    normalized = text.replace("\r\n", "\n").replace("\r", "\n")
    for pattern in FORBIDDEN_PATTERNS:
        match = re.search(pattern, normalized)
        if match:
            raise ValueError(f"formal-release residue: {match.group(0)}")
    for required in ("**1.1正式版**", "−40℃", "Q355E", "合同施工图"):
        if required not in normalized:
            raise ValueError(f"missing required content: {required}")
    facts: dict[str, str] = {}
    for key, (value, anchor) in FACT_ANCHORS.items():
        if normalized.count(anchor) != 1:
            raise ValueError(f"{key} anchor count is not one: {anchor}")
        facts[key] = value
    return facts
```

After the source is final, compute `sha256(SOURCE.read_bytes()).hexdigest().upper()` and store it as `APPROVED_SOURCE_SHA256`; `_read_source()` must reject any mismatch so formal output cannot silently diverge from the reviewed source.

- [ ] **Step 4: Implement the A4 contract-body builder**

Use `layout.parse_markdown_blocks`, `layout._group_party_form_tables`, `layout._configure_section`, `layout._configure_styles`, `layout._configure_header_footer`, `layout._add_heading`, `layout._add_table`, `layout._apply_numbering`, `layout._add_inline_runs`, and `layout._atomic_save_docx`. Preserve the V1.0 builder’s table, list, signature, and attachment pagination logic, but:

- set core title to `围栏工程施工合同1.1正式版`;
- recognize `**1.1正式版**` as the subtitle;
- do not call any normalization or replacement function;
- call `validate_contract_text()` before adding content.

The public signature must be
`build_docx(text: str, output: Path, *, include_drawings: bool) -> Path`.

- [ ] **Step 5: Add three A3 landscape drawing sections**

Implement:

```python
def _add_drawing_section(document, png_path: Path, drawing_no: str) -> None:
    section = document.add_section(WD_SECTION.NEW_PAGE)
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width = Mm(420)
    section.page_height = Mm(297)
    section.top_margin = Mm(6)
    section.bottom_margin = Mm(6)
    section.left_margin = Mm(6)
    section.right_margin = Mm(6)
    section.header.is_linked_to_previous = False
    section.footer.is_linked_to_previous = False
    section.header.paragraphs[0]._element.clear_content()
    section.footer.paragraphs[0]._element.clear_content()

    note = document.add_paragraph()
    note.alignment = WD_ALIGN_PARAGRAPH.CENTER
    note.paragraph_format.space_after = Mm(1)
    note.add_run(f"{drawing_no}　原图A1，本页按比例缩印；施工尺寸以标注数值为准。")

    picture = document.add_paragraph()
    picture.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = picture.add_run()
    run.add_picture(str(png_path), width=Mm(392))
```

When `include_drawings` is true, append all three sections in J-01/J-02/J-03 order. When false, produce the A4 body-only temporary DOCX.

- [ ] **Step 6: Implement DOCX audit and CLI**

Return at least these fields from `audit_docx()`:

```python
{
    "sections": 4,
    "a4_sections": 1,
    "a3_landscape_sections": 3,
    "embedded_media": 3,
    "comments": 0,
    "tracked_changes": 0,
    "external_relationships": 0,
    "missing_east_asia": 0,
    "geometry_errors": 0,
}
```

CLI behavior:

```powershell
python scripts/build_contract_v11_release.py --build-docx
```

This command builds both `围栏工程/围栏工程施工合同1.1正式版.docx` and `tmp/contract-v11/body-only.docx`, then exits nonzero if either validation or audit fails.

- [ ] **Step 7: Build DOCX and run focused tests**

Run:

```powershell
python scripts/build_contract_v11_release.py --build-docx
python -m unittest tests/test_contract_v11_release.py -v
```

Expected: source and DOCX tests PASS; formal DOCX contains four sections and exactly three drawing media items.

- [ ] **Step 8: Commit the DOCX publication builder**

```powershell
git add -- "scripts/build_contract_v11_release.py" "tests/test_contract_v11_release.py" "围栏工程/围栏工程施工合同1.1正式版.docx"
git commit -m "feat: build fence contract 1.1 DOCX"
```

### Task 4: Mixed-Size Formal PDF and Deterministic Audit

**Files:**

- Modify: `scripts/build_contract_v11_release.py`
- Modify: `tests/test_contract_v11_release.py`
- Create: `tests/verify_contract_v11_outputs.py`
- Generate: `tmp/contract-v11/body-only.pdf`
- Generate: `tmp/contract-v11/formal-docx-export.pdf`
- Generate: `围栏工程/围栏工程施工合同1.1正式版.pdf`

**Interfaces:**

- Consumes: A4 body-only PDF exported by Word.
- Consumes: three A1 vector drawing PDFs.
- Produces: `assemble_pdf(body_pdf: Path, drawing_pdfs: tuple[Path, ...], output: Path) -> Path`
- Produces: `render_pdf(pdf_path: Path, output_dir: Path, *, dpi: int = 150) -> list[Path]`
- Produces: final mixed-size PDF and verification manifest.

- [ ] **Step 1: Add failing final-PDF tests**

Extend `tests/test_contract_v11_release.py`:

```python
from pypdf import PdfReader

PDF_OUT = ROOT / "围栏工程" / "围栏工程施工合同1.1正式版.pdf"


class ContractV11PdfTests(unittest.TestCase):
    def test_pdf_ends_with_three_a1_landscape_drawings(self) -> None:
        reader = PdfReader(PDF_OUT)
        self.assertGreater(len(reader.pages), 10)
        for page in reader.pages[:-3]:
            width = float(page.mediabox.width) / 72 * 25.4
            height = float(page.mediabox.height) / 72 * 25.4
            self.assertAlmostEqual(width, 210, delta=1)
            self.assertAlmostEqual(height, 297, delta=1)
        for page in reader.pages[-3:]:
            width = float(page.mediabox.width) / 72 * 25.4
            height = float(page.mediabox.height) / 72 * 25.4
            self.assertAlmostEqual(width, 841, delta=1)
            self.assertAlmostEqual(height, 594, delta=1)

    def test_pdf_text_is_complete_and_clean(self) -> None:
        reader = PdfReader(PDF_OUT)
        text = "\n".join(page.extract_text() or "" for page in reader.pages)
        for anchor in REQUIRED:
            self.assertIn(anchor, text)
        for drawing_no in ("J-01", "J-02", "J-03"):
            self.assertIn(drawing_no, text)
        for pattern in FORBIDDEN:
            self.assertIsNone(re.search(pattern, text), pattern)

    def test_pdf_has_current_metadata(self) -> None:
        metadata = PdfReader(PDF_OUT).metadata
        self.assertEqual(metadata.title, "围栏工程施工合同1.1正式版")
        self.assertNotIn("V1.0", str(metadata))
```

- [ ] **Step 2: Run PDF tests and confirm failure**

Run:

```powershell
python -m unittest tests/test_contract_v11_release.py -v
```

Expected: PDF tests FAIL because the final PDF does not exist.

- [ ] **Step 3: Export body-only and formal DOCX through Word**

Run:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File "scripts/export_docx_pdf.ps1" -InputDocx "tmp/contract-v11/body-only.docx" -OutputPdf "tmp/contract-v11/body-only.pdf"
```

Run:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File "scripts/export_docx_pdf.ps1" -InputDocx "围栏工程/围栏工程施工合同1.1正式版.docx" -OutputPdf "tmp/contract-v11/formal-docx-export.pdf"
```

Expected: both PDFs exist and exceed 100KB. The first contains only A4 body pages; the second represents the actual DOCX with its A3 drawing reproductions and is used for visual verification.

- [ ] **Step 4: Implement final PDF assembly**

Add:

```python
def assemble_pdf(
    body_pdf: Path,
    drawing_pdfs: tuple[Path, ...],
    output: Path,
) -> Path:
    writer = PdfWriter()
    for page in PdfReader(body_pdf).pages:
        writer.add_page(page)
    for drawing_pdf in drawing_pdfs:
        pages = PdfReader(drawing_pdf).pages
        if len(pages) != 1:
            raise ValueError(f"drawing must contain one page: {drawing_pdf}")
        writer.add_page(pages[0])
    writer.add_metadata({
        "/Title": "围栏工程施工合同1.1正式版",
        "/Subject": "围栏工程施工合同及J-01/J-02/J-03合同施工图",
        "/Author": "",
    })
    output.parent.mkdir(parents=True, exist_ok=True)
    temp = output.with_name(f".{output.name}.tmp")
    with temp.open("wb") as stream:
        writer.write(stream)
    temp.replace(output)
    return output
```

Add CLI:

```powershell
python scripts/build_contract_v11_release.py --assemble-pdf
```

It must require the body-only PDF and all three drawing PDFs, assemble the formal PDF, validate page sizes and text, and fail without writing the formal output if validation fails.

- [ ] **Step 5: Implement deterministic rendering and final audit**

Implement:

```python
def render_pdf(pdf_path: Path, output_dir: Path, *, dpi: int = 150) -> list[Path]:
    output_dir.mkdir(parents=True, exist_ok=True)
    pdf = pdfium.PdfDocument(str(pdf_path))
    paths: list[Path] = []
    for index in range(len(pdf)):
        page = pdf[index]
        bitmap = page.render(scale=dpi / 72)
        path = output_dir / f"page-{index + 1:03d}.png"
        bitmap.to_pil().save(path, "PNG", optimize=True)
        paths.append(path)
        bitmap.close()
        page.close()
    pdf.close()
    return paths
```

Create `tests/verify_contract_v11_outputs.py` to:

- open the formal DOCX and final PDF;
- assert expected page-size sequences;
- scan visible text, DOCX XML, package properties, PDF metadata, and drawing text against all forbidden patterns;
- assert the three drawing media files are embedded and no external relationships exist;
- render `formal-docx-export.pdf` to `tmp/contract-v11/docx-render`;
- render the formal PDF to `tmp/contract-v11/pdf-render`;
- write page counts, sizes, SHA256 values, render paths, and audit counts to `tmp/contract-v11/verification-manifest.json`;
- exit nonzero on any mismatch.

- [ ] **Step 6: Assemble, audit, and test the final PDF**

Run:

```powershell
python scripts/build_contract_v11_release.py --assemble-pdf
python tests/verify_contract_v11_outputs.py
python -m unittest tests/test_contract_v11_release.py -v
```

Expected: final PDF is created, verification manifest is created, and all focused tests PASS.

- [ ] **Step 7: Commit the final PDF pipeline**

```powershell
git add -- "scripts/build_contract_v11_release.py" "tests/test_contract_v11_release.py" "tests/verify_contract_v11_outputs.py" "围栏工程/围栏工程施工合同1.1正式版.pdf"
git commit -m "feat: publish fence contract 1.1 PDF"
```

### Task 5: Full Regression, Visual Acceptance, and Release Hygiene

**Files:**

- Verify: all files created in Tasks 1–4
- Verify: existing V1.0 source, DOCX, PDF, scripts, tests, and existing drawings remain unchanged
- Modify only if a verified defect requires a targeted patch.

**Interfaces:**

- Consumes: formal DOCX, formal PDF, all three drawing outputs, test suites, and render manifests.
- Produces: a clean Git worktree and evidence-backed completion report.

- [ ] **Step 1: Run the complete test suite**

Run:

```powershell
python -m unittest discover -s tests -p "test_*.py" -v
```

Expected: all existing tests and all new 1.1 tests PASS.

- [ ] **Step 2: Run formatting and residue scans**

Run:

```powershell
git diff --check
```

Expected: no output.

Run:

```powershell
rg -n "V0\\.|V1\\.0|V0\\.7-D1|报审深化|报审版|非施工版|原始版本|历史版本|修订版|与其他版本比较|[−-](45|42)\\s*℃" "围栏工程/围栏工程施工合同1.1.md" "output/contract-v11"
```

Expected: no output from the formal source or 1.1 drawing artifacts. The builders and tests are intentionally excluded because their validation rules contain the forbidden strings as test data.

- [ ] **Step 3: Inspect every DOCX-render page at original resolution**

Use the render manifest to open each `tmp/contract-v11/docx-render/page-*.png` in order. Inspect at 100%:

- page edges and A4/A3 orientation;
- headings, tables, page breaks, signature form, and page numbers;
- no overlap, clipping, empty continuation page, orphan heading, hidden revision mark, or missing glyph;
- each A3 drawing reproduction has a complete frame, readable title block, and the A1 reproduction note.

If any page fails, patch only the source or responsible builder, rebuild DOCX, re-export both Word PDFs, reassemble the formal PDF, rerun all tests, and restart visual inspection from page 1.

- [ ] **Step 4: Inspect every final-PDF page at original resolution**

Open each `tmp/contract-v11/pdf-render/page-*.png` in order. Inspect at 100%:

- all A4 body pages match the DOCX body;
- the final three pages are A1 landscape;
- J-01/J-02/J-03 are ordered correctly;
- no frame, dimension, signature field, Chinese text, Q355E note, or −40℃ note is clipped;
- no blank page separates body and drawings.

If any page fails, patch and rerun the complete pipeline and all visual checks.

- [ ] **Step 5: Compare formal facts across source, DOCX, and PDF**

Run `tests/verify_contract_v11_outputs.py` and confirm the manifest reports identical values for:

```text
888.00m
294,523.16元
331.67元/米
−40℃至+43℃
0.60/0.70kN/m²
0.80kN/m²
1.80m
fak≥150kPa
≥75%
3% = 2% + 1%
30% + 30% + 20% + 17% + 3% = 100%
20% + 30% + 20% + 27% + 3% = 100%
```

Expected: every equality and cross-format comparison passes.

- [ ] **Step 6: Verify the Git scope**

Run:

```powershell
git status --short --branch
git diff --stat HEAD~3..HEAD
```

Expected: only the approved 1.1 source, design/drawing/build/test files, and formal artifacts are changed; no V1.0 or existing drawing file is modified.

- [ ] **Step 7: Commit any final targeted corrections**

If visual acceptance required a correction:

```powershell
git add -- "围栏工程/围栏工程施工合同1.1.md" "scripts/build_fence_drawings_v11.py" "scripts/build_contract_v11_release.py" "tests/test_fence_drawings_v11.py" "tests/test_contract_v11_release.py" "tests/verify_contract_v11_outputs.py" "output/contract-v11" "围栏工程/围栏工程施工合同1.1正式版.docx" "围栏工程/围栏工程施工合同1.1正式版.pdf"
git commit -m "fix: complete fence contract 1.1 release review"
```

If no correction was needed, do not create an empty commit.

- [ ] **Step 8: Record final verification evidence**

Run:

```powershell
git log -5 --oneline
git status --short --branch
```

Expected: the implementation commits are present, the worktree is clean, and the branch remains local unless the user separately requests a push.
