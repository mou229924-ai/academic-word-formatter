---
name: academic-word-formatter
description: >-
  Format, standardize, and post-process Microsoft Word (.docx) academic papers,
  theses, and lab reports on Windows (Git Bash or PowerShell) and macOS with
  Microsoft Word installed. Use when the user asks to adjust Word formatting,
  unify Chinese/English fonts, fix headings, spacing, margins, or indentation,
  convert data tables to academic three-line tables (三线表), protect
  equations/citations/footnotes/headers, update TOC or cross-references, or
  build a reusable formatting script for .docx files.
---

# Academic Word Formatter (实验报告 / 论文排版规范)

Deterministic, low-tool-call, cross-platform workflow for formatting Microsoft Word (`.docx`) lab reports and academic papers on **Windows (Git Bash / PowerShell)** and **macOS** with Microsoft Word installed.

## Hard Guardrails (Anti-Freakout Rules)

Follow every rule strictly:

1. **Never overwrite source files or templates**: Always write changes to a new file (default `<stem>_formatted.docx`, incrementing `_v2`, `_v3` if it exists), and never point output paths at a source template.
2. **One-shot inspection for existing documents**: For tasks with an existing input `.docx` (Paths A/B/C), run [inspect_docx.py](./scripts/inspect_docx.py) (or `word_ops.sh inspect`) **once** before planning or editing. **Never** unzip `.docx` archives into temp folders, **never** grep raw XML files, and **never** run speculative exploratory loops.
   - *Exceptions*: Path D (authoring from scratch with no input `.docx`) skips initial inspection; if `verify_docx.py` or `word_ops.sh word` reports a failure, a targeted follow-up check on the specific failure is permitted.
3. **Minimal tool budget**: Aim for **3–4 commands total** for a standard formatting pass:
   1. Inspect once (`word_ops.sh inspect` / `inspect_docx.py`)
   2. Apply formatting once (one complete script or native Word operation)
   3. Optional native Word field/TOC refresh (`word_ops.sh word` / `word_com_ops.ps1`)
   4. Verify once (`word_ops.sh verify` / `verify_docx.py`)
4. **No unprompted heavy converters**: Never install LibreOffice, Pandoc, Poppler, `pdf2image`, or screenshot pipelines just to preview formatting. The user has Microsoft Word; only export PDF when explicitly requested.
5. **Cross-platform runtime & Git Bash / macOS rules**:
   - **Preferred unified runner (Windows Git Bash & macOS)**: Use [word_ops.sh](./scripts/word_ops.sh) for `inspect`, `verify`, `run-docx`, and `word`. It automatically resolves `uv`/Python (skipping the Windows `WindowsApps` stub), converts `/c/...` paths with `cygpath -w` on Git Bash, passes Chinese/space paths via UTF-8 JSON to PowerShell 5.1 (zero mojibake), and dispatches to AppleScript on macOS.
   - **Windows PowerShell users**: You may invoke `uv run --no-project python ...` and `powershell.exe -NoProfile -ExecutionPolicy Bypass -File "<skill_dir>/scripts/word_com_ops.ps1" ...` directly as single-line commands.
   - **Offline/fallback**: Never loop on failed `pip install`. If `python-docx` is unavailable offline, fall back to a local venv or Path B (native Word / VBA).
6. **Protect non-text academic content**: **Never** assign `paragraph.text = ...` on paragraphs containing inline run formatting, superscripts/subscripts (`w:vertAlign`), OMML equations (`m:oMath` / `m:oMathPara`), MathType/OLE objects (`w:object`), fields/citations (`w:fldChar` / `w:fldSimple`), hyperlinks (`w:hyperlink`), footnotes/endnotes, drawings, or tracked changes. Modify styles (`styles.xml`), paragraph properties (`pPr`), and run properties (`rPr`) in place using XSD schema-ordered helpers from [academic-formatting-spec.md](./references/academic-formatting-spec.md).
7. **Protect structural elements & layout tables**: Never delete empty paragraphs holding `<w:sectPr>` (section breaks) or `<w:pageBreakBefore>`. Treat `inspect_docx.py`'s `role_hint` as advisory and verify before styling cover tables, signature blocks, or equation-numbering tables as three-line tables.

## Engine Routing (Choose Before Editing)

Inspect the document first, then pick **one** primary path:

| Document Profile (from `inspect_docx.py`) | Primary Engine | Why |
| :--- | :--- | :--- |
| **Strict OOXML (`.docx`)** (`ooxml_conformance: strict`) | **Native Word directly**, or convert a copy via `word_ops.sh word --action ConvertToTransitional` before Path A | `python-docx` only supports Transitional OOXML; converting a copy via Word preserves fidelity safely. |
| **Path A**: Standard Transitional `.docx` — fonts, headings, spacing, margins, indents, captions, or three-line tables | **`python-docx`** (single script via `word_ops.sh run-docx`) + optional **native Word `UpdateFields`** | Fast, repeatable, exact OOXML control over Chinese/English dual fonts, `firstLineChars`, and three-line tables on both Windows and macOS. |
| **Path B**: Tracked changes enabled (`w:trackRevisions`) or present, heavy EndNote/Zotero/NoteExpress citations (in body or footnotes), active multi-level Word numbering, or complex section pagination | **Microsoft Word native** (Windows Word COM / VBA; on macOS, Word AppleScript / VBA macro) | Uses Word's native layout, revision, numbering, and field engine without risking OOXML corruption. |
| **Path C**: User supplies an official school/journal `template.docx` / `.dotx` | **Windows**: `word_ops.sh word --action CopyTemplateStyles`; **macOS**: attach template in Word for Mac or map via Path A | Lets Word own style definitions; agent maps paragraphs to template style names. |
| **Path D**: Brand-new report/paper authored from scratch | Write structured content into a clean `.docx` template | Avoids hand-building raw OOXML styling from zero. |

## Standard 4-Step Workflow

### Step 1: Read-Only Structural Inspection (1 Command, Paths A/B/C)

Run the zero-dependency inspector once (Git Bash & macOS):

```bash
bash "<skill_dir>/scripts/word_ops.sh" inspect "<input.docx>"
```

*(Windows PowerShell equivalent: `uv run --no-project python "<skill_dir>/scripts/inspect_docx.py" "<input.docx>"`)*

Review the report for:
- `ooxml_conformance` (`transitional` vs `strict`) and recommended route.
- Protected elements: OMML equations, MathType/OLE objects, footnotes/endnotes, comments, `trackRevisions` / property revisions, citation fields in body AND footnotes/endnotes (`note_fields`), active multi-level numbering, TOC/cross-references, and `section_break_paragraphs`.
- Used styles, heading hierarchy, section setup, font mismatches, pseudo-indents, and table `role_hint` / `header_rows_marked`.

### Step 2: Confirm Spec & Lock the Plan (0 Commands)

- If the user provided a school/journal spec or reference template, follow it strictly.
- If the user gave a vague request (e.g., "帮我规范一下格式") and no template exists, state the concise baseline preset (see [academic-formatting-spec.md](./references/academic-formatting-spec.md)) and confirm before bulk editing when choices materially affect submission requirements.
- Read only the relevant sections of [academic-formatting-spec.md](./references/academic-formatting-spec.md) for the edits required.

### Step 3: Execute One Complete Formatting Pass

- **For Path A**: Write **one** self-contained, idempotent Python script that reads `<input.docx>` and writes `<stem>_formatted.docx`, then run it once via `bash "<skill_dir>/scripts/word_ops.sh" run-docx "<format_script.py>"`.
  - Use XSD schema-ordered XML insertion (`insert_in_schema_order`, including `TR_CHILD_ORDER` for `tblPrEx` before `trPr`), `gridBefore`-aware column calculation, and boolean toggle helpers (`set_ooxml_toggle`) from [academic-formatting-spec.md](./references/academic-formatting-spec.md).
  - Set Chinese/English dual fonts (`eastAsia`, `ascii`, `hAnsi`, `cs`, stripping `*Theme` attributes).
  - Use `w:firstLineChars="200"` for 2-character Chinese body indent; strip manual leading spaces only with the whitelist-based document-order helper (preserving spaces after `<w:br/>`/`<w:cr/>`).
- **For Path B / Path C / Strict Conversion / Post-Processing** (Git Bash & macOS unified commands):

```bash
# Refresh TOC, Table of Figures, cross-references, FILENAME, and header/footer fields
bash "<skill_dir>/scripts/word_ops.sh" word --action UpdateFields --input "<stem>_formatted.docx" --in-place

# Refresh fields and export PDF atomically (only when PDF is requested; rolls back DOCX if PDF is locked)
bash "<skill_dir>/scripts/word_ops.sh" word --action UpdateAndExportPdf --input "<input.docx>" --output "<stem>_formatted.docx" --pdf "<stem>_formatted.pdf"

# Copy styles from an official .docx/.dotx template (Windows Word COM)
bash "<skill_dir>/scripts/word_ops.sh" word --action CopyTemplateStyles --input "<input.docx>" --output "<stem>_formatted.docx" --template "<template.dotx>"

# Convert a Strict OOXML .docx copy into Transitional OOXML before python-docx editing
bash "<skill_dir>/scripts/word_ops.sh" word --action ConvertToTransitional --input "<input.docx>" --output "<stem>_transitional.docx"
```

> **Platform & Error notes**:
> - **Windows (`word_com_ops.ps1`)**: Evaluates `FILENAME`/`FILENAME \p` at the final delivery path, rolls back any pre-existing DOCX if PDF replacement fails (e.g., PDF locked), and exits with code `3` + `field_update_errors` if any `Fields.Update()` hits a broken reference. Never ignore non-zero exit codes. If a sandbox blocks COM, request elevated execution once or provide the exact command rather than looping.
> - **macOS (`word_mac_ops.applescript`)**: Requires Microsoft Word for Mac and macOS Automation permission on first run. Unlike Windows COM, Word for Mac AppleScript cannot report `Fields.Update()` integer error indices — always run `verify_docx.py` and visually check cross-references in Word (or press `Cmd+A` -> `F9` / `Fn+F9` if Automation is unavailable).

### Step 4: Deterministic Integrity Verification (1 Command)

Always verify `<stem>_formatted.docx` against `<input.docx>` before reporting completion:

```bash
bash "<skill_dir>/scripts/word_ops.sh" verify "<input.docx>" "<stem>_formatted.docx"
```

*(Windows PowerShell equivalent: `uv run --no-project python "<skill_dir>/scripts/verify_docx.py" "<input.docx>" "<stem>_formatted.docx"`)*

Confirm exit code `0`:
- All XML parts parse cleanly; zero broken image/chart/OLE/header/footer/hyperlink relationship targets or 0-byte media parts.
- Original image & OLE SHA-256 binaries, OMML equation structures (Word-save normalized), and `REF`/`PAGEREF`/`NOTEREF`/hyperlink targets remain intact **and bound to their exact prose positions** (swapping two figures or two `REF` targets fails).
- Active header/footer prose and per-type field instructions (`PAGE` vs `NUMPAGES`), `{ HYPERLINK }` field URLs, footnote/endnote references & bodies, superscripts/subscripts (`w:vertAlign`), and whitespace-sensitive author prose remain intact.

## Reporting Format

Keep the final reply concise:
1. Output file path(s) (and confirmation the original file/template was untouched).
2. Bullet list of applied formatting rules and any skipped/protected elements.
3. Verification result from `verify_docx.py` (and `word_ops.sh word` if run).
4. One-line manual check reminder if native Word refresh was skipped or run on macOS (Windows: `Ctrl+A` -> `F9`; macOS: `Cmd+A` -> `F9`/`Fn+F9`).
