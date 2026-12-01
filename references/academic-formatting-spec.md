# Academic Word Formatting Spec & OOXML Recipes

Reference manual for [SKILL.md](../SKILL.md). Read only the sections needed for the current document.

---

## 1. Default Chinese Academic Baseline (实验报告 / 学位论文通用基线)

Use this baseline **only** when the user has not supplied a school/journal guideline or reference template:

| Element | Recommended Default | Key OOXML / Word Details |
| :--- | :--- | :--- |
| **Page Setup** | A4 (`210 × 297 mm`), Margins: Top/Bottom `2.54 cm`, Left/Right `2.54–3.0 cm` | Confirm binding gutter (`gutter`) for printed theses |
| **Title (论文/报告题目)** | 黑体 (or 宋体加粗) 二号 (`22 pt`) / 小二 (`18 pt`), 居中, 段前段后 `12 pt` | `keep_with_next = True` |
| **Heading 1 (一级标题)** | 黑体 三号 (`16 pt`) 或 小三 (`15 pt`), 加粗, 段前 `12 pt`, 段后 `6 pt` | `outlineLvl = 0`, `keep_with_next = True` |
| **Heading 2 (二级标题)** | 黑体 四号 (`14 pt`), 加粗, 段前 `6 pt`, 段后 `6 pt` | `outlineLvl = 1`, `keep_with_next = True` |
| **Heading 3 (三级标题)** | 黑体 小四 (`12 pt`), 加粗, 段前 `3 pt`, 段后 `3 pt` | `outlineLvl = 2`, `keep_with_next = True` |
| **Body Text (正文)** | 宋体 + Times New Roman, 小四 (`12 pt`) (实验报告亦常用五号 `10.5 pt`) | 首行缩进 `w:firstLineChars="200"`, 行距 `1.25–1.5 倍` 或 固定值 `20–22 pt`, 两端对齐 (`JUSTIFY`), 段前段后 `0 pt` |
| **Table Title (表题)** | 宋体/黑体 五号 (`10.5 pt`), 居中, **位于表格上方** | `keep_with_next = True`, `firstLineChars = 0` |
| **Figure Caption (图题)** | 宋体 五号 (`10.5 pt`), 居中, **位于图片下方** | 图片所在段落设 `keep_with_next = True`, 居中, `firstLineChars = 0` |
| **Table Content (表内文字)** | 宋体 + Times New Roman 五号 (`10.5 pt`) 或 小五 (`9 pt`), 单倍行距 | 表头加粗居中, 首行/多行表头设 `tblHeader`, 所有行设 `cantSplit` |
| **References (参考文献)** | 宋体 + Times New Roman 五号 (`10.5 pt`), 悬挂缩进 `2 字符` (~`21 pt`) | 取消首行缩进, 设悬挂缩进 `hanging`, 行距 `1.25 倍` 或固定值 `18–20 pt` |
| **Header / Footer (页眉页脚)** | 宋体 小五 (`9 pt`) 居中, 页眉下边框 `0.5–0.75 pt` | 封面无页眉页码; 摘要用罗马数字; 正文用阿拉伯数字从 1 开始 |

### Common Chinese Font Size Mapping (字号对照表)

| 字号 | Points (`pt`) | Half-points (`w:sz`) |
| :--- | :---: | :---: |
| 二号 | `22` | `44` |
| 小二 | `18` | `36` |
| 三号 | `16` | `32` |
| 小三 | `15` | `30` |
| 四号 | `14` | `28` |
| 小四 | `12` | `24` |
| 五号 | `10.5` | `21` |
| 小五 | `9` | `18` |

---

## 2. OOXML Schema-Order & Boolean Toggle Helpers (必用基础工具)

> **Critical OOXML Rule**: WordprocessingML `<xsd:sequence>` strictly enforces child element order inside `w:rPr`, `w:pPr`, `w:tblPr`, `w:tblBorders`, `w:trPr`, `w:tcPr`, and `w:tcBorders`. Blindly calling `.append()` or `.insert(0, ...)` produces schema-invalid OOXML. Also, OOXML toggle elements (`w:tblHeader`, `w:cantSplit`, etc.) can exist with `w:val="0"` / `"false"` / `"off"` — never assume element presence means enabled!

```python
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# Exact ISO/IEC 29500 CT_* child sequence orders
RPR_ORDER = (
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike",
    "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid",
    "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz",
    "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign",
    "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath", "rPrChange",
)
PPR_ORDER = (
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
    "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens",
    "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE",
    "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind",
    "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection",
    "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle",
    "rPr", "sectPr", "pPrChange",
)
TBLPR_ORDER = (
    "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
    "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders",
    "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption", "tblDescription",
    "tblPrChange",
)
BORDER_EDGE_ORDER = ("top", "left", "bottom", "right", "insideH", "insideV")
TR_CHILD_ORDER = ("tblPrEx", "trPr")
TRPR_ORDER = (
    "cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter",
    "cantSplit", "trHeight", "tblHeader", "tblCellSpacing", "jc", "hidden",
    "ins", "del", "trPrChange",
)
TCPR_ORDER = (
    "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd",
    "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark",
    "headers", "cellIns", "cellDel", "cellMerge", "tcPrChange",
)

def _local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag

def insert_in_schema_order(parent, child, tag_order: tuple[str, ...]):
    """Insert child into parent at the exact XSD sequence position."""
    target_name = _local_name(child.tag)
    rank = {name: i for i, name in enumerate(tag_order)}
    target_rank = rank.get(target_name, len(tag_order))
    for idx, existing in enumerate(list(parent)):
        ex_rank = rank.get(_local_name(existing.tag), len(tag_order))
        if ex_rank > target_rank:
            parent.insert(idx, child)
            return
    parent.append(child)

def is_ooxml_on(el) -> bool:
    """Evaluate CT_OnOff toggle element (handles explicit w:val='0'/'false'/'off')."""
    if el is None:
        return False
    val = el.get(qn("w:val"))
    if val is None:
        return True
    return val.strip().lower() not in ("0", "false", "off")

def set_ooxml_toggle(parent, local_tag: str, enabled: bool, tag_order: tuple[str, ...]):
    """Explicitly enable or remove a CT_OnOff element in valid XSD schema order."""
    existing = parent.find(qn(f"w:{local_tag}"))
    if existing is not None:
        parent.remove(existing)
    if enabled:
        el = OxmlElement(f"w:{local_tag}")
        insert_in_schema_order(parent, el, tag_order)
```

---

## 3. Dual-Font Setting (解决中英文字体混乱/回退问题)

Setting `run.font.name = "宋体"` alone fails in Word because Word reads `w:eastAsia` for CJK glyphs, `w:ascii`/`w:hAnsi` for Latin glyphs, and overrides explicit names if `*Theme` attributes remain.

```python
THEME_ATTRS = ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme")

def set_rpr_fonts(rPr, east_asia: str = "宋体", ascii_font: str = "Times New Roman"):
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        insert_in_schema_order(rPr, rFonts, RPR_ORDER)  # Always after w:rStyle!
    for attr in THEME_ATTRS:
        key = qn(f"w:{attr}")
        if key in rFonts.attrib:
            del rFonts.attrib[key]
    rFonts.set(qn("w:ascii"), ascii_font)
    rFonts.set(qn("w:hAnsi"), ascii_font)
    rFonts.set(qn("w:eastAsia"), east_asia)
    rFonts.set(qn("w:cs"), ascii_font)

def set_style_fonts(style, east_asia: str = "宋体", ascii_font: str = "Times New Roman"):
    rPr = style.element.get_or_add_rPr()
    set_rpr_fonts(rPr, east_asia=east_asia, ascii_font=ascii_font)

def set_run_fonts(run, east_asia: str = "宋体", ascii_font: str = "Times New Roman"):
    rPr = run._r.get_or_add_rPr()
    set_rpr_fonts(rPr, east_asia=east_asia, ascii_font=ascii_font)
```

> **Tip**: Prefer updating style definitions first, and only clear/normalize direct run overrides when the document has inconsistent manual fonts. Do **not** blindly clear `b`, `i`, `vertAlign` (superscript/subscript like `H₂O` or `10⁻³`!), or `color` on runs.

---

## 4. Safe Paragraph Indentation & Leading-Space Cleanup

### 4.1 Proper 2-Character First-Line Indent (`firstLineChars`)

Hardcoding `first_line_indent = Pt(24)` breaks whenever font size changes (e.g. 五号 vs 小四). Set `w:firstLineChars="200"` (100 = 1 character) in schema order and remove conflicting `w:firstLine` / `w:hanging` attributes:

```python
def set_first_line_chars(paragraph, chars: int = 200):
    pPr = paragraph._p.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        insert_in_schema_order(pPr, ind, PPR_ORDER)
    for attr in ("firstLine", "hanging", "hangingChars"):
        key = qn(f"w:{attr}")
        if key in ind.attrib:
            del ind.attrib[key]
    if chars > 0:
        ind.set(qn("w:firstLineChars"), str(chars))
    else:
        ind.set(qn("w:firstLineChars"), "0")
        ind.set(qn("w:firstLine"), "0")
```

### 4.2 Removing Manual Leading Spaces Without Destroying Inline Elements or Post-Break Spaces

**Never** do `paragraph.text = paragraph.text.lstrip()`. Walk paragraph children and run children **strictly in document order** using a whitelist (`w:rPr` and `w:t` only), stopping immediately on **any** non-text node (`w:br`, `w:cr`, `w:tab`, `w:drawing`, `w:object`, `w:fldChar`, `w:footnoteReference`, `w:sym`, etc.) or first non-whitespace text:

```python
def strip_leading_indent_spaces_safe(paragraph):
    """Strip ONLY paragraph-initial ASCII/full-width spaces from leading plain w:t nodes.

    Stops immediately at any non-text run child (w:br, w:cr, w:tab, w:drawing,
    w:fldChar, w:footnoteReference, etc.) so spaces after manual line breaks
    and inline academic objects are never touched.
    """
    w_ppr = qn("w:pPr")
    w_r = qn("w:r")
    w_rpr = qn("w:rPr")
    w_t = qn("w:t")
    xml_space = "{http://www.w3.org/XML/1998/namespace}space"

    for child in list(paragraph._p):
        if child.tag == w_ppr:
            continue
        if child.tag != w_r:
            return  # Stop at hyperlink, equation, bookmark, fldSimple, etc.
        saw_t = False
        for sub in list(child):
            if sub.tag == w_rpr:
                continue
            if sub.tag != w_t:
                return  # Stop immediately at w:br, w:cr, w:tab, w:drawing, w:fldChar, etc.
            saw_t = True
            if not sub.text:
                continue
            stripped = sub.text.lstrip(" \u3000\t")
            if stripped != sub.text:
                sub.text = stripped
                if stripped:
                    sub.set(xml_space, "preserve")
            if sub.text:
                return  # Encountered non-whitespace prose; done
        if not saw_t:
            return
```

---

## 5. Academic Three-Line Tables (学术三线表)

### 5.1 Identify Data Tables vs. Layout Tables First

Before styling any table as a three-line table, verify and skip non-data tables:
- **Cover/header info tables** (e.g., 姓名/学号/班级/指导教师 on page 1)
- **Equation-numbering tables** (typically 1–2 rows × 2–3 cols containing `m:oMath` / `w:object` and `(1)` / `(2-1)`)
- **Single-cell callout/code boxes** or **figure-grid layout tables** (cells containing only drawings + captions)

### 5.2 Schema-Valid Three-Line Table Borders, Multi-Row Headers & `vMerge` Safety

Standard Chinese academic three-line table (`GB/T` / common university spec):
- Top border: `1.5 pt` (`w:sz="12"`, unit is `1/8 pt`)
- Bottom border: `1.5 pt` (`w:sz="12"`)
- Last header row bottom border (栏目线): `0.75 pt` (`w:sz="6"`) or `0.5 pt` (`w:sz="4"`)
- `left`, `right`, `insideV`, and body `insideH`: `none` (in exact `CT_TblBorders` order: **`top`, `left`, `bottom`, `right`, `insideH`, `insideV`**!)
- Repeat all header rows across page breaks (`w:tblHeader` explicitly enabled on `0 .. header_rows - 1`, removed on body rows)
- Prevent rows from splitting across pages (`w:cantSplit` explicitly enabled on every row, replacing any `val="0"`/`"off"`)

> **Critical OOXML Pitfalls**:
> 1. Clear **both** row-level exception borders (`w:tr/w:tblPrEx/w:tblBorders`) **and** cell-level `w:tcBorders` on all cells (pasted Excel/WPS or custom-styled tables often carry row-level `tblPrEx` or cell-level border overrides that outrank `w:tblBorders`).
> 2. Insert `w:tblBorders`, `w:cantSplit`, `w:tblHeader`, and `w:tcBorders` in **exact XSD sequence order**.
> 3. For **multi-row headers** (`header_rows >= 2`), check whether any column's `w:vMerge` continues across the boundary from row `header_rows - 1` into row `header_rows` (data body). Normal vertical merges *inside* the header block work cleanly because row `header_rows - 1` carries the closing `w:tc` for every column.

```python
from docx.enum.table import WD_TABLE_ALIGNMENT

def _make_border(edge: str, val: str, sz: str = "0", color: str = "000000"):
    el = OxmlElement(f"w:{edge}")
    el.set(qn("w:val"), val)
    if val != "none":
        el.set(qn("w:sz"), sz)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
    return el

def _row_grid_before(tr) -> int:
    """Return leading omitted grid columns (w:trPr/w:gridBefore) for a table row."""
    trPr = tr.find(qn("w:trPr"))
    if trPr is None:
        return 0
    gb = trPr.find(qn("w:gridBefore"))
    if gb is None or not gb.get(qn("w:val")):
        return 0
    try:
        return max(0, int(gb.get(qn("w:val"))))
    except ValueError:
        return 0

def _row_grid_columns_with_vmerge_continue(tr) -> set[int]:
    """Return 0-based grid column indices where a cell continues a vertical merge from above."""
    cont_cols: set[int] = set()
    col = _row_grid_before(tr)
    for tc in tr.findall(qn("w:tc")):
        tcPr = tc.find(qn("w:tcPr"))
        span = 1
        if tcPr is not None:
            gs = tcPr.find(qn("w:gridSpan"))
            if gs is not None and gs.get(qn("w:val")):
                span = int(gs.get(qn("w:val")))
            vm = tcPr.find(qn("w:vMerge"))
            # <w:vMerge/> without val="restart" (or val="continue") continues the merge from above
            if vm is not None and (vm.get(qn("w:val")) or "continue").lower() != "restart":
                cont_cols.update(range(col, col + span))
        col += span
    return cont_cols

def format_three_line_table(
    table,
    header_rows: int = 1,
    mid_rule_sz: str = "6",
    allow_cross_boundary_vmerge: bool = False,
):
    rows = table._tbl.findall(qn("w:tr"))
    if not rows:
        return
    if header_rows < 1 or header_rows > len(rows):
        raise ValueError(f"Invalid header_rows={header_rows} for table with {len(rows)} rows")

    # Detect vertical merges crossing from the header block into the data body
    crossing_cols: set[int] = set()
    if len(rows) > header_rows:
        crossing_cols = _row_grid_columns_with_vmerge_continue(rows[header_rows])
        if crossing_cols and not allow_cross_boundary_vmerge:
            raise ValueError(
                f"Vertical merge crosses header/body boundary at grid columns {sorted(crossing_cols)}; "
                "adjust header_rows or pass allow_cross_boundary_vmerge=True."
            )

    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    tblPr = table._tbl.tblPr

    # 1. Replace table-level borders in EXACT CT_TblBorders & CT_TblPrBase XSD order
    old_borders = tblPr.find(qn("w:tblBorders"))
    if old_borders is not None:
        tblPr.remove(old_borders)
    tblBorders = OxmlElement("w:tblBorders")
    border_specs = {
        "top": ("single", "12"),     # 1.5 pt
        "left": ("none", "0"),
        "bottom": ("single", "12"),  # 1.5 pt
        "right": ("none", "0"),
        "insideH": ("none", "0"),
        "insideV": ("none", "0"),
    }
    for edge in BORDER_EDGE_ORDER:
        val, sz = border_specs[edge]
        tblBorders.append(_make_border(edge, val, sz))
    insert_in_schema_order(tblPr, tblBorders, TBLPR_ORDER)

    # 2. Enforce cantSplit & tblHeader toggles, clear row-level tblPrEx/tblBorders & per-cell borders, and add header mid-rule
    for row_idx, tr in enumerate(rows):
        tblPrEx = tr.find(qn("w:tblPrEx"))
        if tblPrEx is not None:
            old_ex_b = tblPrEx.find(qn("w:tblBorders"))
            if old_ex_b is not None:
                tblPrEx.remove(old_ex_b)

        trPr = tr.find(qn("w:trPr"))
        if trPr is None:
            trPr = OxmlElement("w:trPr")
            # CT_Row requires w:tblPrEx (if present) BEFORE w:trPr
            insert_in_schema_order(tr, trPr, TR_CHILD_ORDER)
        set_ooxml_toggle(trPr, "cantSplit", True, TRPR_ORDER)
        set_ooxml_toggle(trPr, "tblHeader", row_idx < header_rows, TRPR_ORDER)

        col = _row_grid_before(tr)
        for tc in tr.findall(qn("w:tc")):
            tcPr = tc.find(qn("w:tcPr"))
            if tcPr is None:
                tcPr = OxmlElement("w:tcPr")
                tc.insert(0, tcPr)
            gs = tcPr.find(qn("w:gridSpan"))
            span = int(gs.get(qn("w:val"))) if (gs is not None and gs.get(qn("w:val"))) else 1

            old_tc_b = tcPr.find(qn("w:tcBorders"))
            if old_tc_b is not None:
                tcPr.remove(old_tc_b)

            # Place middle rule under the last header row (skipping any column vertically merged into body)
            if row_idx == header_rows - 1 and len(rows) > header_rows:
                cell_cols = set(range(col, col + span))
                if not (cell_cols & crossing_cols):
                    tcBorders = OxmlElement("w:tcBorders")
                    tcBorders.append(_make_border("bottom", "single", mid_rule_sz))
                    insert_in_schema_order(tcPr, tcBorders, TCPR_ORDER)
            col += span
```

---

## 6. Equations, Superscripts, Citations & Cross-References

- **OMML (`m:oMath` / `m:oMathPara`) & MathType (`w:object`)**: Never touch their XML subtrees. When re-styling an equation paragraph, only adjust paragraph alignment / spacing / tab stops (`pPr`).
- **Standard numbered equation layout (Tab stops)**:
  - Calculate usable width = `section.page_width - section.left_margin - section.right_margin`.
  - Add a **center tab stop** at `usable_width / 2` and a **right tab stop** at `usable_width`.
  - Structure: `<Tab><Equation><Tab>(1)` — preserve existing layout if the author already uses a borderless equation table.
- **Superscripts / Subscripts (`w:vertAlign`)**: Common in chemical formulas (`CO₂`), units (`m/s²`), and citation markers (`[1]`). Never clear `rPr` wholesale when normalizing fonts.
- **Citation Managers (`EN.CITE`, `ZOTERO_ITEM`, `NoteExpress`, `Mendeley`)**: Stored inside `w:fldChar` complex fields. Never touch paragraphs containing these fields with `paragraph.text` assignment; refresh them only inside Microsoft Word.

---

## 7. Sections, Headers/Footers & Page Numbering

- **Never delete empty paragraphs containing `<w:sectPr>` or `<w:pageBreakBefore>`**: Deleting a blank paragraph that holds a section break silently merges two sections and destroys headers, footers, and page numbering.
- **Always unlink before editing**: When a thesis has separate sections (Cover -> Abstract -> TOC -> Body -> References), set `section.header.is_linked_to_previous = False` and `section.footer.is_linked_to_previous = False` **before** writing header/footer content; otherwise edits silently overwrite the preceding section!
- **Page number format & restart (`w:pgNumType`)**:
  - Abstract/Front matter: `w:fmt="upperRoman"` (or `"lowerRoman"`), `w:start="1"`.
  - Main body Section 1: `w:fmt="decimal"`, `w:start="1"`.
- **Updating TOC / Cross-References / Caption Numbers**:
  - `python-docx` cannot recalculate page numbers or evaluate `TOC`/`SEQ`/`REF` fields.
  - Always finish with `word_com_ops.ps1 -Action UpdateFields` (local Microsoft Word COM) when the document has a TOC, list of figures/tables, or cross-references, and check its exit code (`0` = all fields updated cleanly; `3` = broken cross-reference or COM cleanup issue).
