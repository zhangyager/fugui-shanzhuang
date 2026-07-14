# Fence Detailed Drawings Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Generate three A1-landscape vector PDF fence detail sheets (J-01, J-02, J-03), individual SVG source sheets, a combined three-page PDF, and verified PNG previews from the approved design specification.

**Architecture:** One focused Python generator owns shared CAD-style primitives, sheet borders, dimensions, tables, Chinese text, and all three sheet layouts. The same approved parameter dictionary drives every sheet to prevent cross-sheet inconsistencies. A unittest suite checks page count, A1 page size, required drawing numbers, required dimensions, non-construction watermark text, and existence of all final files; `pypdfium2` renders every PDF page for visual inspection.

**Tech Stack:** Bundled Python, ReportLab, pypdf, pdfplumber, pypdfium2, standard-library XML/text utilities.

## Global Constraints

- Contract basis is `围栏工程/围栏施工合同V0.7.md`; design basis is `docs/superpowers/specs/2026-07-15-fence-detailed-drawings-design.md`.
- All sheets use A1 landscape, millimetre dimensions, consistent identifiers, and the date `2026-07-15`.
- Status text is exactly `报审深化图－非施工版`; no sheet may be presented as a signed construction drawing.
- Standard geometry: total height 3000mm, body top 2600mm, anti-climb height 400mm, middle rail +2000mm, post spacing no more than 3000mm, panel width 2880mm, bottom gap 50±20mm and maximum 100mm.
- Standard foundation FD-01: D300mm, top +0.100m, bottom -1.800m, Hf 1.900m, 200mm crushed-stone layer to -2.000m, ha 1.200m, Lp 4.200m, C30.
- Special foundation FD-02: D500mm, top +0.100m, bottom -1.900m, Hf 2.000m, 200mm crushed-stone layer, 6Φ12 plus Φ8@200, ha 1.300m, Lp 4.300m.
- Environment inputs: terrain B, wind 0.60kN/m² plus 0.70kN/m² sensitivity case, snow 0.80kN/m², frost depth 1.80m, fak at least 150kPa, mesh effective porosity at least 75%.
- Final artifacts go under `output/pdf/`; intermediate renders go under `tmp/pdfs/`.
- This workspace is not a Git repository, so verification records replace commit steps.

---

### Task 1: Shared drawing generator and automated checks

**Files:**
- Create: `scripts/build_fence_drawings.py`
- Create: `tests/test_fence_drawings.py`
- Create at runtime: `output/pdf/` and `tmp/pdfs/`

**Interfaces:**
- Produces: `PARAMS: dict[str, object]`, `draw_sheet_frame(canvas, drawing_no, drawing_name)`, `draw_dimension(...)`, `draw_table(...)`, `build_all(output_dir, preview_dir) -> list[pathlib.Path]`.
- Consumes: approved constants from the design specification.

- [ ] **Step 1: Write tests that require three A1 sheets and mandatory text**

```python
def test_combined_pdf_has_three_a1_landscape_pages():
    reader = PdfReader(OUT / "西戈壁镇围栏三张深化图_报审版.pdf")
    assert len(reader.pages) == 3
    for page in reader.pages:
        assert float(page.mediabox.width) > float(page.mediabox.height)
        assert abs(float(page.mediabox.width) - landscape(A1)[0]) < 2

def test_required_identifiers_and_status_are_extractable():
    text = "\n".join(page.extract_text() or "" for page in PdfReader(COMBINED).pages)
    for token in ["J-01", "J-02", "J-03", "FD-01", "FD-02", "3000", "1800", "报审深化图"]:
        assert token in text
```

- [ ] **Step 2: Run tests and confirm they fail before artifacts exist**

Run: `bundled-python -m unittest tests.test_fence_drawings -v`  
Expected: FAIL because `scripts/build_fence_drawings.py` and final PDFs do not yet exist.

- [ ] **Step 3: Implement shared vector primitives and sheet frame**

```python
PARAMS = {
    "total_h": 3000, "body_h": 2600, "anti_h": 400,
    "mid_rail_h": 2000, "post_spacing": 3000,
    "fd01_d": 300, "fd01_top": 100, "fd01_bottom": -1800,
    "fd01_ha": 1200, "fd01_lp": 4200,
    "fd02_d": 500, "fd02_bottom": -1900,
    "wind_main": 0.60, "wind_sensitivity": 0.70,
    "frost_depth": 1.80, "fak": 150, "porosity": 75,
}
```

Implement millimetre-to-point conversion, Chinese CID font registration, line-weight styles, dimension arrows, hatched/diamond mesh clipping, table cells, notes, red non-construction watermark, border, and title block. `build_all()` must create three individual PDFs, three SVG sheets, a combined PDF, and preview PNGs.

- [ ] **Step 4: Run the generator smoke test**

Run: `bundled-python scripts/build_fence_drawings.py`  
Expected: the output and preview directories exist without traceback; all filenames listed in Task 5 are created.

### Task 2: J-01 standard elevation and materials

**Files:**
- Modify: `scripts/build_fence_drawings.py`
- Test: `tests/test_fence_drawings.py`

**Interfaces:**
- Consumes: `PARAMS`, shared frame/dimension/table functions.
- Produces: `draw_j01(canvas)` and `output/pdf/J-01_围栏标准立面及材料构造图.pdf`.

- [ ] **Step 1: Add assertions for J-01 dimensions and material identifiers**

```python
def test_j01_contains_standard_geometry_and_materials():
    text = extract(OUT / "J-01_围栏标准立面及材料构造图.pdf")
    for token in ["3000", "2600", "400", "2000", "2880", "P1", "B1", "M1", "M2", "φ4.0", "50×50"]:
        assert token in text
```

- [ ] **Step 2: Draw the standard elevation**

Draw two P1 posts, one 3000mm bay, F1 frame, B1 bottom rail, B2 middle rail, lower 2m mesh, upper 0.6m infill, M2 curved anti-climb section, ground line, outside arrow, and complete dimension chains. Add a side view that shows 300mm projection and R450 curve.

- [ ] **Step 3: Draw the material schedule and general notes**

Include P1, P2, P3, F1, B1, B2, M1, M2, C1, BL1, CP1 with all exact specifications from the approved design. Include the prohibition on advertising cloth or privacy mesh and the RAL 6005 sample note.

- [ ] **Step 4: Run the J-01 test**

Run: `bundled-python -m unittest tests.test_fence_drawings.FenceDrawingTests.test_j01_contains_standard_geometry_and_materials -v`  
Expected: PASS.

### Task 3: J-02 standard foundation and connection details

**Files:**
- Modify: `scripts/build_fence_drawings.py`
- Test: `tests/test_fence_drawings.py`

**Interfaces:**
- Consumes: approved FD-01 and CN-01 through CN-07 values.
- Produces: `draw_j02(canvas)` and `output/pdf/J-02_普通基础及连接节点图.pdf`.

- [ ] **Step 1: Add assertions for distinct foundation parameters**

```python
def test_j02_separates_anchor_post_and_foundation_parameters():
    text = extract(OUT / "J-02_普通基础及连接节点图.pdf")
    for token in ["FD-01", "D=300", "ha=1200", "Lp=4200", "Hf=1900", "Zb=-1.800", "碎石垫层200", "CN-01", "CN-07"]:
        assert token in text
```

- [ ] **Step 2: Draw FD-01 plan and section**

Show local ground 0.000, concrete top +0.100, concrete bottom -1.800, graded stone bottom -2.000, post embedment -1.200, two φ12×240 anti-rotation bars, 2% drainage slope, smooth isolation sleeve over the upper 1.20m, C30 hatching, soil hatching, and every hidden-work measurement point.

- [ ] **Step 3: Draw CN-01 through CN-07**

Draw panel-to-post ear plate with four M12 groups per side; B1 and B2 factory welds; lower/upper mesh splice at +2.000m; M2 pressure plate with M12@300; steel cap; drainage opening; and zinc-rich coating repair sequence. Label weld sizes 6mm, 5mm, and 4mm at their approved locations.

- [ ] **Step 4: Run the J-02 test**

Run: `bundled-python -m unittest tests.test_fence_drawings.FenceDrawingTests.test_j02_separates_anchor_post_and_foundation_parameters -v`  
Expected: PASS.

### Task 4: J-03 special nodes, environmental inputs, and acceptance controls

**Files:**
- Modify: `scripts/build_fence_drawings.py`
- Test: `tests/test_fence_drawings.py`

**Interfaces:**
- Consumes: FD-02 through FD-05, environment inputs, and construction-version closing conditions.
- Produces: `draw_j03(canvas)` and `output/pdf/J-03_特殊节点环境输入及验收控制图.pdf`.

- [ ] **Step 1: Add assertions for special nodes and environmental inputs**

```python
def test_j03_contains_special_foundations_and_environment_inputs():
    text = extract(OUT / "J-03_特殊节点环境输入及验收控制图.pdf")
    for token in ["FD-02", "D=500", "6Φ12", "Φ8@200", "FD-03", "FD-04", "FD-05", "0.60", "0.70", "1.80", "150kPa", "75%"]:
        assert token in text
```

- [ ] **Step 2: Draw the four special-node families**

Draw a 90-degree corner plan with independent panels; an end/door closure that explicitly excludes door-leaf load; a stepped slope with 150mm decision threshold; and a drainage-gully section with P2/FD-02 at both shoulders, blockstone protection, and a clear flow path.

- [ ] **Step 3: Draw the environment, foundation-selection, and acceptance tables**

Include B terrain, 0.60/0.70 wind cases, 0.80 snow, -42/+43 temperature, 1.80m frost depth, fak≥150kPa, assumed dry excavation, test-pit spacing, foundation applicability, verticality≤3‰, height/spacing controls, materials certificates, hidden-work photographs, and the six construction-version closing actions.

- [ ] **Step 4: Run the J-03 test**

Run: `bundled-python -m unittest tests.test_fence_drawings.FenceDrawingTests.test_j03_contains_special_foundations_and_environment_inputs -v`  
Expected: PASS.

### Task 5: PDF assembly, rendering, and visual verification

**Files:**
- Modify: `scripts/build_fence_drawings.py`
- Modify: `tests/test_fence_drawings.py`
- Create: `output/pdf/J-01_围栏标准立面及材料构造图.pdf`
- Create: `output/pdf/J-02_普通基础及连接节点图.pdf`
- Create: `output/pdf/J-03_特殊节点环境输入及验收控制图.pdf`
- Create: `output/pdf/J-01_围栏标准立面及材料构造图.svg`
- Create: `output/pdf/J-02_普通基础及连接节点图.svg`
- Create: `output/pdf/J-03_特殊节点环境输入及验收控制图.svg`
- Create: `output/pdf/西戈壁镇围栏三张深化图_报审版.pdf`
- Create: `tmp/pdfs/fence-drawings-page-1.png`
- Create: `tmp/pdfs/fence-drawings-page-2.png`
- Create: `tmp/pdfs/fence-drawings-page-3.png`

**Interfaces:**
- Consumes: all three drawing functions.
- Produces: final reviewed artifacts and visual QA evidence.

- [ ] **Step 1: Assemble the combined PDF and render every page**

Use `pypdf.PdfWriter` to merge J-01 through J-03 in order. Use `pypdfium2.PdfDocument` at 1.5-2.0 scale to render all three combined-PDF pages to PNG.

- [ ] **Step 2: Run the full automated suite**

Run: `bundled-python -m unittest tests.test_fence_drawings -v`  
Expected: all tests PASS, three A1 pages, no missing tokens, and all artifact paths exist.

- [ ] **Step 3: Inspect all three PNGs and repair defects**

Use the local image viewer on every rendered page. Reject and repair clipped tables, overlapping dimensions, unreadable Chinese text, broken diamond mesh, missing watermark, inconsistent title blocks, or content outside the sheet border.

- [ ] **Step 4: Run final structural and file checks**

Use `pdfplumber` to extract all pages and scan for J-01/J-02/J-03, `pypdf` to confirm page size/count, and SHA-256 hashes to record final stability. Expected: zero Python tracebacks, zero missing files, zero visual defects.

- [ ] **Step 5: Deliver the combined PDF plus individual vector files**

Provide clickable absolute links to the combined PDF, three individual PDFs, and three SVG sources. State that the set is a non-construction approval draft and list the field/qualified-review conditions needed before conversion to construction status.

