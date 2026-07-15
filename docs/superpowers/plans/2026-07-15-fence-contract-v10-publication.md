# 围栏施工合同V1.0正式发布包 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 以用户提供的V1.0合同为条款来源，生成经过有限校正、内容一致且可打印签署的DOCX/PDF，并同步交付V1.0确认清单和乙方核心摘要。

**Architecture:** 在隔离工作树中先建立输入哈希与合同关键事实门禁，再由一个聚焦的Python构建器完成V1.0有限校正、Markdown解析和DOCX排版；确认清单与乙方摘要使用独立Markdown文件维护并接受同一组事实测试。最终由Microsoft Word将DOCX导出为PDF，再用Poppler、`pypdf`和逐页PNG检查验证两种格式的一致性与版面质量。

**Tech Stack:** Markdown、Python 3、`python-docx`、Word COM/PowerShell、`pypdf`、`pdfplumber`、Poppler `pdfinfo`/`pdftoppm`、Git。

## Global Constraints

- 输入`围栏工程/围栏施工合同V1.0.md`的SHA256必须保持`90354BD45F60AA0758B3EA00F52C99EECD3F44B1F74B9778770FE70F93312CC7`。
- 输入`围栏工程/转施工版前甲乙双方确认清单.md`的SHA256必须保持`13FF7AFB27C673BBD294352DA666A81CE5574611A61208673B93726D429711CA`。
- 输入`围栏工程/_orig_20260714.txt`的SHA256必须保持`3DFE0C8CB04C77ECBCF5A66BCBCE0DDF119BC08F47CDE967540E8195528D6DB6`。
- 不修改J-01、J-02、J-03及合并阅览PDF/SVG。
- “原始版本”固定指`_orig_20260714.txt`所载2026年7月14日初始合同。
- 有限校正只处理自指性旧版本号、交叉引用、标题、标点和版式，不改变V1.0实质权利义务。
- 正式合同DOCX和PDF必须具有相同文字、表格、页序、页眉页脚和签署页。
- 页面采用A4纵向；上、下边距25mm，左、右边距26mm，页眉、页脚距边界15mm。
- 采用`standard_business_brief`为基础预设，并使用命名覆盖`a4_chinese_engineering_contract`：正文宋体10.5pt、黑色、两端对齐、1.5倍行距、段后3pt；一级条款黑体14pt、段前12pt/段后6pt；二级标题黑体12pt、段前10pt/段后5pt；三级标题黑体10.5pt、段前8pt/段后4pt；主标题黑体22pt居中。
- 表格使用固定DXA几何、重复表头、非固定行高和一致单元格边距；短字段居中，叙述字段左对齐。
- DOCX发布前必须完成结构审计和逐页PNG视觉审查；PDF必须逐页渲染并检查全部页面。
- 不将QA PNG、临时PDF、Word锁定文件或内部校核报告作为用户交付物。

## File Structure

**Create:**

- `scripts/build_contract_v10_release.py`：有限校正、Markdown解析、DOCX构建及结构审计。
- `scripts/export_docx_pdf.ps1`：使用Microsoft Word导出PDF。
- `tests/test_contract_v10_release.py`：输入保护、条款事实、清单、摘要、DOCX及PDF门禁。
- `围栏工程/转施工版前甲乙双方确认清单V1.0.md`
- `围栏工程/围栏施工合同V1.0乙方核心内容摘要.md`
- `围栏工程/围栏施工合同V1.0正式版.docx`
- `围栏工程/围栏施工合同V1.0正式版.pdf`

**Read-only:** `围栏施工合同V1.0.md`、原确认清单、`_orig_20260714.txt`、V0.9合同和四份报审PDF。

**Temporary:** `tmp/contract-v10/normalized.md`、`tmp/contract-v10/render-docx/`、`tmp/pdfs/contract-v10/`。

---

### Task 1: 建立隔离工作树和输入保护门禁

**Files:**
- Create: `tests/test_contract_v10_release.py`
- Read: `围栏工程/围栏施工合同V1.0.md`
- Read: `围栏工程/转施工版前甲乙双方确认清单.md`
- Read: `围栏工程/_orig_20260714.txt`

**Interfaces:**
- Consumes: 三份用户输入。
- Produces: `sha256(path: Path) -> str`和`read_utf8(path: Path) -> str`。

- [ ] **Step 1: 创建`contract-v10-publication`工作树**

使用`superpowers:using-git-worktrees`从`main`创建`D:\projectAAA\富贵山庄\.worktrees\contract-v10-publication`。复制三份未跟踪只读输入到相同相对路径，核对SHA256，不加入Git。

- [ ] **Step 2: 编写输入保护测试**

```python
from hashlib import sha256 as _sha256
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
V10 = ROOT / "围栏工程" / "围栏施工合同V1.0.md"
OLD_CHECKLIST = ROOT / "围栏工程" / "转施工版前甲乙双方确认清单.md"
ORIGINAL = ROOT / "围栏工程" / "_orig_20260714.txt"

def sha256(path: Path) -> str:
    return _sha256(path.read_bytes()).hexdigest().upper()

def read_utf8(path: Path) -> str:
    return path.read_text(encoding="utf-8")

def test_protected_inputs_are_exact():
    assert sha256(V10) == "90354BD45F60AA0758B3EA00F52C99EECD3F44B1F74B9778770FE70F93312CC7"
    assert sha256(OLD_CHECKLIST) == "13FF7AFB27C673BBD294352DA666A81CE5574611A61208673B93726D429711CA"
    assert sha256(ORIGINAL) == "3DFE0C8CB04C77ECBCF5A66BCBCE0DDF119BC08F47CDE967540E8195528D6DB6"
```

- [ ] **Step 3: 运行测试**

Run:

```powershell
& 'C:\Users\ThinkPad\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -m unittest tests.test_contract_v10_release -v
```

Expected: `test_protected_inputs_are_exact ... ok`。

- [ ] **Step 4: 提交输入门禁**

```powershell
git add -- tests/test_contract_v10_release.py
git commit -m "test: protect contract v1.0 publication inputs"
```

---

### Task 2: 实现V1.0有限校正和关键事实提取

**Files:**
- Create: `scripts/build_contract_v10_release.py`
- Modify: `tests/test_contract_v10_release.py`
- Create during execution: `tmp/contract-v10/normalized.md`

**Interfaces:**
- Produces: `normalize_contract_text(source: str) -> str`、`extract_contract_facts(text: str) -> dict[str, str]`。

- [ ] **Step 1: 编写失败测试**

```python
from scripts.build_contract_v10_release import extract_contract_facts, normalize_contract_text

def test_normalize_contract_text_only_applies_approved_edits():
    actual = normalize_contract_text(read_utf8(V10))
    assert "**V1.0正式版**" in actual
    for residue in ("本合同V0.9正文", "V0.9附件2技术要求", "其与V0.9正文", "−43℃"):
        assert residue not in actual
    for required in ("本合同V1.0正文", "V1.0附件2技术要求", "其与V1.0正文", "−45℃至+43℃"):
        assert required in actual

def test_release_facts_match_approved_values():
    assert extract_contract_facts(normalize_contract_text(read_utf8(V10))) == {
        "base_price": "294,523.16元", "length": "888.00米",
        "unit_price": "331.67元/米", "advance": "30%保函路径/20%无保函路径",
        "retention": "3%（2%满2年返还、1%满3年返还）",
        "preconstruction": "90日历天", "construction": "35日历天",
        "temperature": "−45℃至+43℃", "design_life": "25年",
        "warranty": "整体2年；防腐、浸塑层3年",
    }
```

- [ ] **Step 2: 运行测试确认模块不存在**

Expected: `ModuleNotFoundError`。

- [ ] **Step 3: 实现有限校正**

```python
from pathlib import Path
import re

TITLE_PATTERN = re.compile(r"^\*\*V1\.0修订版（.*）\*\*$", re.MULTILINE)
RELEASE_REPLACEMENTS = (
    ("本合同V0.9正文", "本合同V1.0正文"),
    ("V0.9附件2技术要求", "V1.0附件2技术要求"),
    ("其与V0.9正文", "其与V1.0正文"),
    ("不得因V0.9写入耐久性要求", "不得因V1.0写入或延续耐久性要求"),
)

def normalize_contract_text(source: str) -> str:
    text, count = TITLE_PATTERN.subn("**V1.0正式版**", source, count=1)
    if count != 1:
        raise ValueError("V1.0 revision title not found exactly once")
    for old, new in RELEASE_REPLACEMENTS:
        text = text.replace(old, new)
    forbidden = ("本合同V0.9正文", "V0.9附件2技术要求", "其与V0.9正文", "−43℃")
    residue = [item for item in forbidden if item in text]
    if residue:
        raise ValueError(f"release residue: {residue}")
    return text
```

实现`extract_contract_facts()`时，每个事实先验证合同中存在唯一或足够明确的原文锚点，再返回测试中的固定展示值；缺失时抛出`ValueError`。

- [ ] **Step 4: 运行测试并写入规范化临时文本**

```powershell
& 'C:\Users\ThinkPad\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -m unittest tests.test_contract_v10_release -v
& 'C:\Users\ThinkPad\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' scripts\build_contract_v10_release.py --normalize-only --output tmp\contract-v10\normalized.md
```

Expected: all tests pass；规范化文件不含四项禁止残留。

- [ ] **Step 5: 提交有限校正逻辑**

```powershell
git add -- scripts/build_contract_v10_release.py tests/test_contract_v10_release.py
git commit -m "feat: normalize contract v1.0 release text"
```

---

### Task 3: 更新确认清单并生成乙方摘要

**Files:**
- Create: `围栏工程/转施工版前甲乙双方确认清单V1.0.md`
- Create: `围栏工程/围栏施工合同V1.0乙方核心内容摘要.md`
- Modify: `tests/test_contract_v10_release.py`

**Interfaces:**
- Consumes: V1.0正文和`extract_contract_facts()`。
- Produces: 两份Markdown交付物；比较表固定为四列。

- [ ] **Step 1: 编写结构失败测试**

```python
CHECKLIST_V10 = ROOT / "围栏工程" / "转施工版前甲乙双方确认清单V1.0.md"
SUMMARY_V10 = ROOT / "围栏工程" / "围栏施工合同V1.0乙方核心内容摘要.md"

def test_v10_checklist_covers_new_controls():
    text = read_utf8(CHECKLIST_V10)
    for term in ("15%", "25%", "至少两家供应商", "关键受力/焊接节点",
                 "次要连接及网材构件", "−45℃至+43℃", "90日历天",
                 "30%保函路径", "20%无保函路径", "3%履约保证金", "2%", "1%"):
        assert term in text

def test_contractor_summary_has_complete_comparison():
    text = read_utf8(SUMMARY_V10)
    assert "本摘要不替代正式合同" in text
    assert "| 比较事项 | 原始版本 | V1.0正式版 | 对乙方的实际影响/应对 |" in text
    rows = ("合同主体", "文件体系", "工程价款", "税票口径", "付款路径及担保",
            "质量保证金", "工期及前置期", "图纸状态", "主立柱管长口径",
            "材料低温性能", "混凝土耐久性", "防腐与检测", "结构复核",
            "隐蔽验收", "工程变更签证", "竣工资料", "保修", "违约责任",
            "安全责任", "争议解决")
    for row in rows:
        assert f"| {row} |" in text
```

- [ ] **Step 2: 运行测试确认两个文件不存在**

Expected: two `FileNotFoundError` failures。

- [ ] **Step 3: 用`apply_patch`创建V1.0确认清单**

按六阶段编排：合同/预付款前；预付款后90日前置期；采购加工前；开工/隐蔽前；施工/付款节点；竣工结算/保修。每项设置“确认事项、V1.0要求、证据/填写栏、甲方本人、乙方盖章、最迟节点”，覆盖15%/25%造价节点、两家价格依据、材料分级、两种担保路径、2%/1%质保金返还及施工版关闭。

- [ ] **Step 4: 用`apply_patch`创建乙方摘要**

按“先看结论、阶段动作、资金节点、价格风险、技术底线、期限/违约、比较表、签署前核对”组织。四列表格完整写入测试列出的20项；初始合同事实采用30%+30%+竣工至97%、3%质保金、20天工期、整体1年质保及简化验收/签证。

- [ ] **Step 5: 运行结构和数字一致性测试**

```powershell
& 'C:\Users\ThinkPad\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -m unittest tests.test_contract_v10_release -v
```

Expected: all tests pass，并核对`294,523.16元`、`331.67元/米`、`90日历天`、`35日历天`、`−45℃至+43℃`、`2%`和`1%`。

- [ ] **Step 6: 提交清单和摘要**

```powershell
git add -- '围栏工程/转施工版前甲乙双方确认清单V1.0.md' '围栏工程/围栏施工合同V1.0乙方核心内容摘要.md' tests/test_contract_v10_release.py
git commit -m "docs: add contract v1.0 checklist and contractor brief"
```

---

### Task 4: 构建A4中文工程合同DOCX

**Files:**
- Modify: `scripts/build_contract_v10_release.py`
- Modify: `tests/test_contract_v10_release.py`
- Create: `围栏工程/围栏施工合同V1.0正式版.docx`

**Interfaces:**
- Produces: `parse_markdown_blocks(text: str) -> list[Block]`、`build_docx(text: str, output: Path) -> Path`、`audit_docx(path: Path) -> dict[str, int]`。

- [ ] **Step 1: 编写DOCX失败测试**

```python
from docx import Document
DOCX_OUT = ROOT / "围栏工程" / "围栏施工合同V1.0正式版.docx"

def test_docx_release_structure_and_facts():
    doc = Document(DOCX_OUT)
    text = "\n".join(p.text for p in doc.paragraphs)
    section = doc.sections[0]
    assert round(section.page_width.mm) == 210 and round(section.page_height.mm) == 297
    assert round(section.top_margin.mm) == 25 and round(section.left_margin.mm) == 26
    for term in ("围栏施工合同", "V1.0正式版", "294,523.16元", "90日历天", "−45℃至+43℃"):
        assert term in text
    assert "本合同V0.9正文" not in text
    assert len(doc.tables) >= 10
```

- [ ] **Step 2: 运行测试确认DOCX不存在**

Expected: package open failure。

- [ ] **Step 3: 实现Markdown块解析**

定义`Block(kind, level, payload)`并识别标题、连续表格、编号/项目列表、正文和水平线；附件1/2/3及签署页前插入分页。行内只处理加粗、反引号和链接显示文本，不改变可见合同文字。

- [ ] **Step 4: 实现精确版式token和DOCX构建**

```python
STYLE = {
    "page_mm": (210, 297), "margins_mm": (25, 26, 25, 26),
    "header_footer_mm": 15,
    "body": {"font": "宋体", "size_pt": 10.5, "after_pt": 3, "line": 1.5},
    "title": {"font": "黑体", "size_pt": 22, "after_pt": 12},
    "h1": {"font": "黑体", "size_pt": 14, "before_pt": 12, "after_pt": 6},
    "h2": {"font": "黑体", "size_pt": 12, "before_pt": 10, "after_pt": 5},
    "h3": {"font": "黑体", "size_pt": 10.5, "before_pt": 8, "after_pt": 4},
    "table": {"font": "宋体", "size_pt": 8.5, "cell_margin_dxa": (80, 120, 80, 120)},
}
```

显式设置`w:eastAsia`、固定表格DXA几何、`w:tblHeader`、非固定行高；页眉为合同名，页脚为`第 PAGE 页`字段；签署页独立且签字栏不跨页。

- [ ] **Step 5: 生成DOCX并运行结构审计**

```powershell
& 'C:\Users\ThinkPad\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' scripts\build_contract_v10_release.py --docx '围栏工程\围栏施工合同V1.0正式版.docx'
& 'C:\Users\ThinkPad\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' 'C:\Users\ThinkPad\.codex\plugins\cache\openai-primary-runtime\documents\26.709.11516\skills\documents\scripts\heading_audit.py' '围栏工程\围栏施工合同V1.0正式版.docx'
& 'C:\Users\ThinkPad\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' 'C:\Users\ThinkPad\.codex\plugins\cache\openai-primary-runtime\documents\26.709.11516\skills\documents\scripts\section_audit.py' '围栏工程\围栏施工合同V1.0正式版.docx'
& 'C:\Users\ThinkPad\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' 'C:\Users\ThinkPad\.codex\plugins\cache\openai-primary-runtime\documents\26.709.11516\skills\documents\scripts\a11y_audit.py' '围栏工程\围栏施工合同V1.0正式版.docx' --fix_table_headers first_row --out 'tmp\contract-v10\a11y.docx'
& 'C:\Users\ThinkPad\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' 'C:\Users\ThinkPad\.codex\plugins\cache\openai-primary-runtime\documents\26.709.11516\skills\documents\scripts\privacy_scrub.py' 'tmp\contract-v10\a11y.docx' --out '围栏工程\围栏施工合同V1.0正式版.docx'
& 'C:\Users\ThinkPad\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -m unittest tests.test_contract_v10_release -v
```

Expected: A4、边距、样式、重复表头、页眉页脚、金额期限事实和无评论/修订全部通过。

- [ ] **Step 6: 提交DOCX**

```powershell
git add -- scripts/build_contract_v10_release.py tests/test_contract_v10_release.py '围栏工程/围栏施工合同V1.0正式版.docx'
git commit -m "feat: build formal contract v1.0 docx"
```

---

### Task 5: 导出PDF并完成两种格式校核

**Files:**
- Create: `scripts/export_docx_pdf.ps1`
- Modify: `tests/test_contract_v10_release.py`
- Create: `围栏工程/围栏施工合同V1.0正式版.pdf`

**Interfaces:**
- Produces: `export_docx_pdf.ps1 -InputDocx <path> -OutputPdf <path>`。

- [ ] **Step 1: 编写PDF失败测试**

```python
from pypdf import PdfReader
PDF_OUT = ROOT / "围栏工程" / "围栏施工合同V1.0正式版.pdf"

def test_pdf_release_text_and_page_count():
    reader = PdfReader(str(PDF_OUT))
    text = "\n".join(page.extract_text() or "" for page in reader.pages)
    assert len(reader.pages) >= 10
    for term in ("围栏施工合同", "V1.0正式版", "294,523.16", "90日历天", "−45℃", "附件3"):
        assert term in text
    assert "本合同V0.9正文" not in text
```

- [ ] **Step 2: 运行测试确认PDF不存在**

Expected: `FileNotFoundError`。

- [ ] **Step 3: 实现Word导出脚本**

脚本解析绝对路径，以不可见方式启动Word、关闭提示、只读打开DOCX、更新字段、调用`ExportAsFixedFormat(..., 17)`，并在`finally`中关闭文档、退出Word、释放COM对象；验证PDF大于100KB。沙箱如出现`80070520`，按权限流程在非沙箱环境执行同一脚本，不更换排版引擎。

- [ ] **Step 4: 导出PDF并运行机器校核**

先尝试文档技能的标准渲染器：

```powershell
& 'C:\Users\ThinkPad\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' 'C:\Users\ThinkPad\.codex\plugins\cache\openai-primary-runtime\documents\26.709.11516\skills\documents\render_docx.py' '围栏工程\围栏施工合同V1.0正式版.docx' --output_dir 'tmp\contract-v10\render-docx' --emit_pdf
```

若标准渲染器明确报告LibreOffice/`soffice`缺失，记录该受支持的回退原因，然后使用同一DOCX通过Word导出并用Poppler逐页检查；其他渲染错误必须先修复。

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\export_docx_pdf.ps1 -InputDocx '围栏工程\围栏施工合同V1.0正式版.docx' -OutputPdf '围栏工程\围栏施工合同V1.0正式版.pdf'
pdfinfo '围栏工程\围栏施工合同V1.0正式版.pdf'
& 'C:\Users\ThinkPad\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -m unittest tests.test_contract_v10_release -v
```

Expected: A4 PDF、页数不低于10、全部测试通过。

- [ ] **Step 5: 逐页渲染并检查全部页面**

```powershell
pdftoppm -png -r 150 '围栏工程\围栏施工合同V1.0正式版.pdf' 'tmp\pdfs\contract-v10\page'
```

按页检查全部PNG：无截断、重叠、乱码、黑块、表格越界、孤立表头、异常空白页；页眉页脚、页码、首页、付款条款、材料分级、附件宽表及签署页清晰。任何修正均回到DOCX构建器并重新完成全部检查。

- [ ] **Step 6: 提交PDF**

```powershell
git add -- scripts/export_docx_pdf.ps1 tests/test_contract_v10_release.py '围栏工程/围栏施工合同V1.0正式版.pdf'
git commit -m "feat: publish formal contract v1.0 pdf"
```

---

### Task 6: 最终跨文件审查和发布验收

**Files:**
- Verify: 四项用户交付物
- Modify if required: corresponding source/build/test files

**Interfaces:**
- Produces: 干净发布分支、四项SHA256和验收结论。

- [ ] **Step 1: 执行条款一致性矩阵**

核对合同、清单和摘要中的总价、长度、单价、担保路径、3%履约保证金、3%质保金及2%/1%返还、90日前置期、35日工期、−45℃至+43℃、C30/F200/水胶比≤0.50、镀锌85/70μm、浸塑250μm、25年目标和2年/3年保修。

- [ ] **Step 2: 执行文本风险扫描**

交付物提取文本不得出现错误自指、`−43℃`、临时目录、脚本路径或工具引用标记；V0.9仅可在乙方摘要中作为版本演进背景出现。

- [ ] **Step 3: 复核比较表**

确认20项均以初始合同为基准，不把V0.9写成原始版本；准确比较初始合同的付款、3%质保金、20天工期、整体1年质保和简化验收/签证。

- [ ] **Step 4: 运行完整门禁和Git范围检查**

```powershell
& 'C:\Users\ThinkPad\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' -m unittest discover -s tests -v
git diff --check
git status --short --branch
git diff --name-only main...HEAD
```

Expected: 全部测试通过；差异仅含规格/计划、构建/测试文件和四项交付物；三份用户输入仍为未跟踪且哈希不变。

- [ ] **Step 5: 记录哈希并完成审查**

记录四项交付物SHA256；确认DOCX/PDF可打开、逐页检查完成、比较表完整、严重问题0项、重要问题0项。

- [ ] **Step 6: 完成交付分支**

使用`superpowers:verification-before-completion`重新运行门禁，再使用`superpowers:finishing-a-development-branch`提供合并、PR、保留或放弃选项；最终仅链接DOCX、PDF、确认清单和乙方摘要，不链接QA中间文件。
