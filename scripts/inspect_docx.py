#!/usr/bin/env python3
"""Zero-dependency one-shot structural inspector for Microsoft Word (.docx) files.

Supports both Transitional OOXML and ISO/IEC 29500 Strict OOXML documents.
Designed for academic papers, theses, and lab reports. Uses only Python stdlib
so agents never need to unzip archives, grep raw XML, or install extra packages
just to understand a document's structure.
"""

from __future__ import annotations

import argparse
import collections
import json
import posixpath
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any

W_TRANSITIONAL = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W_STRICT = "http://purl.oclc.org/ooxml/wordprocessingml/main"
M_TRANSITIONAL = "http://schemas.openxmlformats.org/officeDocument/2006/math"
M_STRICT = "http://purl.oclc.org/ooxml/officeDocument/math"
R_TRANSITIONAL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
R_STRICT = "http://purl.oclc.org/ooxml/officeDocument/relationships"
A_TRANSITIONAL = "http://schemas.openxmlformats.org/drawingml/2006/main"
A_STRICT = "http://purl.oclc.org/ooxml/drawingml/main"
O_NS = "urn:schemas-microsoft-com:office:office"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
OFFICE_DOC_REL_TYPES = {
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
    "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument",
}

# Strong academic cover/header-form cues (generic words like bare "日期" are excluded)
STRONG_COVER_KEYWORDS = (
    "姓名", "学号", "班级", "学院", "院系", "专业",
    "指导教师", "指导老师", "导师", "实验日期", "实验名称",
    "课程名称", "实验报告", "论文题目", "成绩",
)

PROP_REVISION_TAGS = (
    "rPrChange", "pPrChange", "tblPrChange", "trPrChange",
    "tcPrChange", "sectPrChange", "tblGridChange", "numberingChange",
)


@dataclass(frozen=True)
class OoxmlNs:
    conformance: str
    w_ns: str
    m_ns: str
    r_ns: str
    a_ns: str
    o_ns: str = O_NS

    def w(self, local: str) -> str:
        return f"{{{self.w_ns}}}{local}"

    def m(self, local: str) -> str:
        return f"{{{self.m_ns}}}{local}"

    def r(self, local: str) -> str:
        return f"{{{self.r_ns}}}{local}"

    def a(self, local: str) -> str:
        return f"{{{self.a_ns}}}{local}"

    def o(self, local: str) -> str:
        return f"{{{self.o_ns}}}{local}"


def detect_ooxml_ns(doc_root: ET.Element) -> OoxmlNs:
    tag = doc_root.tag
    if tag.startswith(f"{{{W_STRICT}}}"):
        return OoxmlNs(
            conformance="strict",
            w_ns=W_STRICT,
            m_ns=M_STRICT,
            r_ns=R_STRICT,
            a_ns=A_STRICT,
        )
    if tag.startswith(f"{{{W_TRANSITIONAL}}}"):
        return OoxmlNs(
            conformance="transitional",
            w_ns=W_TRANSITIONAL,
            m_ns=M_TRANSITIONAL,
            r_ns=R_TRANSITIONAL,
            a_ns=A_TRANSITIONAL,
        )
    raise ValueError(f"Unrecognized WordprocessingML root tag/namespace: {tag}")


def w_attr(el: ET.Element | None, name: str, ns: OoxmlNs) -> str | None:
    if el is None:
        return None
    return el.attrib.get(ns.w(name))


def is_ooxml_on(el: ET.Element | None, ns: OoxmlNs) -> bool:
    """Evaluate OOXML CT_OnOff boolean toggle (absent element -> False; val=0/false/off -> False)."""
    if el is None:
        return False
    val = w_attr(el, "val", ns)
    if val is None:
        return True
    return val.strip().lower() not in ("0", "false", "off")


def twips_to_mm(val: str | None) -> float | None:
    if not val:
        return None
    try:
        return round(int(val) * 25.4 / 1440.0, 1)
    except ValueError:
        return None


def parse_xml_part(zf: zipfile.ZipFile, name: str) -> ET.Element | None:
    if name not in zf.namelist():
        return None
    return ET.fromstring(zf.read(name))


def parse_part_rels(zf: zipfile.ZipFile, part_path: str) -> dict[str, dict[str, str]]:
    if not part_path:
        rels_path = "_rels/.rels"
        part_dir = ""
    else:
        part_dir = posixpath.dirname(part_path)
        part_base = posixpath.basename(part_path)
        rels_path = f"{part_dir}/_rels/{part_base}.rels" if part_dir else f"_rels/{part_base}.rels"
    rels_root = parse_xml_part(zf, rels_path)
    if rels_root is None:
        return {}
    out: dict[str, dict[str, str]] = {}
    for rel in rels_root.findall(f"{{{PKG_REL_NS}}}Relationship"):
        rid = rel.attrib.get("Id")
        target = rel.attrib.get("Target", "")
        mode = rel.attrib.get("TargetMode", "Internal")
        rtype = rel.attrib.get("Type", "")
        if not rid:
            continue
        resolved = target
        if mode != "External":
            if target.startswith("/"):
                resolved = target.lstrip("/")
            else:
                resolved = posixpath.normpath(posixpath.join(part_dir, target))
        out[rid] = {"target": resolved, "mode": mode, "type": rtype}
    return out


def resolve_main_doc_path(zf: zipfile.ZipFile) -> str:
    root_rels = parse_part_rels(zf, "")
    for info in root_rels.values():
        if info["mode"] != "External" and info["type"] in OFFICE_DOC_REL_TYPES:
            if info["target"] in zf.namelist():
                return info["target"]
            raise ValueError(f"officeDocument target '{info['target']}' missing inside archive")
    if "_rels/.rels" in zf.namelist():
        raise ValueError("Missing officeDocument relationship in _rels/.rels")
    raise ValueError("Missing _rels/.rels inside .docx archive")


def find_rel_target(rels: dict[str, dict[str, str]], suffix: str, fallback: str, names: set[str]) -> str | None:
    for info in rels.values():
        if info["mode"] != "External" and info["type"].endswith(suffix) and info["target"] in names:
            return info["target"]
    return fallback if fallback in names else None


def extract_paragraph_text(p: ET.Element, ns: OoxmlNs) -> str:
    parts: list[str] = []
    w_del = ns.w("del")
    w_t = ns.w("t")
    w_tab = ns.w("tab")
    w_br = ns.w("br")
    w_cr = ns.w("cr")

    def walk(el: ET.Element) -> None:
        tag = el.tag
        if tag == w_del:
            return
        if tag == w_t and el.text:
            parts.append(el.text)
            return
        if tag == w_tab:
            parts.append("\t")
            return
        if tag in (w_br, w_cr):
            parts.append("\n")
            return
        for ch in el:
            walk(ch)

    walk(p)
    return "".join(parts)


def parse_styles(styles_root: ET.Element | None, ns: OoxmlNs) -> tuple[dict[str, dict[str, Any]], dict[str, str]]:
    """Return (styles_by_id, doc_defaults)."""
    styles: dict[str, dict[str, Any]] = {}
    doc_defaults: dict[str, str] = {}
    if styles_root is None:
        return styles, doc_defaults

    dd = styles_root.find(ns.w("docDefaults"))
    if dd is not None:
        rfonts = dd.find(f".//{ns.w('rFonts')}")
        if rfonts is not None:
            for k in ("eastAsia", "ascii", "hAnsi", "eastAsiaTheme", "asciiTheme"):
                v = w_attr(rfonts, k, ns)
                if v:
                    doc_defaults[k] = v
        sz = dd.find(f".//{ns.w('sz')}")
        if sz is not None and w_attr(sz, "val", ns):
            try:
                doc_defaults["size_pt"] = str(int(w_attr(sz, "val", ns) or "0") / 2.0)
            except ValueError:
                pass

    for st in styles_root.findall(ns.w("style")):
        sid = w_attr(st, "styleId", ns)
        if not sid:
            continue
        name_el = st.find(ns.w("name"))
        based_el = st.find(ns.w("basedOn"))
        outline_el = st.find(f"{ns.w('pPr')}/{ns.w('outlineLvl')}")
        rfonts = st.find(f"{ns.w('rPr')}/{ns.w('rFonts')}")
        sz_el = st.find(f"{ns.w('rPr')}/{ns.w('sz')}")
        ind_el = st.find(f"{ns.w('pPr')}/{ns.w('ind')}")
        num_pr = st.find(f"{ns.w('pPr')}/{ns.w('numPr')}")

        size_pt = None
        if sz_el is not None and w_attr(sz_el, "val", ns):
            try:
                size_pt = int(w_attr(sz_el, "val", ns) or "0") / 2.0
            except ValueError:
                pass

        outline_lvl = None
        if outline_el is not None and w_attr(outline_el, "val", ns):
            try:
                outline_lvl = int(w_attr(outline_el, "val", ns) or "9")
            except ValueError:
                pass

        num_id = None
        ilvl = None
        if num_pr is not None:
            num_id_el = num_pr.find(ns.w("numId"))
            ilvl_el = num_pr.find(ns.w("ilvl"))
            num_id = w_attr(num_id_el, "val", ns)
            ilvl = w_attr(ilvl_el, "val", ns) or "0"

        styles[sid] = {
            "id": sid,
            "name": w_attr(name_el, "val", ns) or sid,
            "type": w_attr(st, "type", ns) or "unknown",
            "basedOn": w_attr(based_el, "val", ns),
            "outlineLvl": outline_lvl,
            "eastAsia": w_attr(rfonts, "eastAsia", ns) or w_attr(rfonts, "eastAsiaTheme", ns),
            "ascii": w_attr(rfonts, "ascii", ns) or w_attr(rfonts, "asciiTheme", ns),
            "size_pt": size_pt,
            "firstLineChars": w_attr(ind_el, "firstLineChars", ns),
            "firstLine": w_attr(ind_el, "firstLine", ns),
            "numId": num_id,
            "ilvl": ilvl,
        }

    return styles, doc_defaults


def parse_numbering(numbering_root: ET.Element | None, ns: OoxmlNs) -> dict[str, dict[str, Any]]:
    """Return map of numId -> {abstractNumId, multiLevelType, level_count}."""
    if numbering_root is None:
        return {}
    abstract_info: dict[str, dict[str, Any]] = {}
    for an in numbering_root.findall(ns.w("abstractNum")):
        aid = w_attr(an, "abstractNumId", ns)
        if not aid:
            continue
        ml_el = an.find(ns.w("multiLevelType"))
        lvls = an.findall(ns.w("lvl"))
        abstract_info[aid] = {
            "multiLevelType": w_attr(ml_el, "val", ns) or "unknown",
            "defined_levels": len(lvls),
        }

    num_map: dict[str, dict[str, Any]] = {}
    for num in numbering_root.findall(ns.w("num")):
        nid = w_attr(num, "numId", ns)
        if not nid:
            continue
        aid_el = num.find(ns.w("abstractNumId"))
        aid = w_attr(aid_el, "val", ns)
        info = abstract_info.get(aid or "", {"multiLevelType": "unknown", "defined_levels": 0})
        num_map[nid] = {
            "abstractNumId": aid,
            "multiLevelType": info["multiLevelType"],
            "defined_levels": info["defined_levels"],
        }
    return num_map


def resolve_style_outline(style_id: str | None, styles: dict[str, dict[str, Any]]) -> int | None:
    seen: set[str] = set()
    cur = style_id
    while cur and cur not in seen:
        seen.add(cur)
        info = styles.get(cur)
        if not info:
            break
        if info["outlineLvl"] is not None:
            return info["outlineLvl"]
        lname = str(info["name"]).lower()
        m = re.match(r"^(?:heading|标题)\s*([1-6])$", lname)
        if m:
            return int(m.group(1)) - 1
        cur = info["basedOn"]
    return None


def resolve_style_numbering(style_id: str | None, styles: dict[str, dict[str, Any]]) -> tuple[str | None, str]:
    seen: set[str] = set()
    cur = style_id
    while cur and cur not in seen:
        seen.add(cur)
        info = styles.get(cur)
        if not info:
            break
        if info.get("numId") is not None:
            return info["numId"], info.get("ilvl") or "0"
        cur = info["basedOn"]
    return None, "0"


def classify_field_instruction(instr: str) -> str:
    s = instr.strip()
    if not s:
        return "UNKNOWN"
    first_tok = s.split()[0].strip('"').lstrip("\\").upper()
    if first_tok == "HYPERLINK":
        return "HYPERLINK"
    if first_tok in ("ADDIN", "EN.CITE", "ZOTERO_ITEM", "ZOTERO_BIBL", "NOTEEXPRESS", "MENDELEY"):
        upper = s.upper()
        if "EN.CITE" in upper:
            return "CITATION_ENDNOTE"
        if "ZOTERO" in upper or "CSL_CITATION" in upper:
            return "CITATION_ZOTERO"
        if "NOTEEXPRESS" in upper:
            return "CITATION_NOTEEXPRESS"
        if "MENDELEY" in upper:
            return "CITATION_MENDELEY"
    return first_tok


def scan_fields(root: ET.Element, ns: OoxmlNs) -> collections.Counter[str]:
    counts: collections.Counter[str] = collections.Counter()
    w_del = ns.w("del")
    w_fld_simple = ns.w("fldSimple")
    w_fld_char = ns.w("fldChar")
    w_instr = ns.w("instrText")

    stack: list[list[Any]] = []

    def walk(el: ET.Element) -> None:
        tag = el.tag
        if tag == w_del:
            return
        if tag == w_fld_simple:
            instr = w_attr(el, "instr", ns) or ""
            counts[classify_field_instruction(instr)] += 1
            for ch in el:
                walk(ch)
            return
        if tag == w_fld_char:
            ftype = w_attr(el, "fldCharType", ns)
            if ftype == "begin":
                stack.append([True, []])
            elif ftype == "separate":
                if stack:
                    stack[-1][0] = False
            elif ftype == "end":
                if stack:
                    _, chunks = stack.pop()
                    counts[classify_field_instruction("".join(chunks))] += 1
            return
        if tag == w_instr and el.text:
            if stack and stack[-1][0]:
                stack[-1][1].append(el.text)
            return
        for ch in el:
            walk(ch)

    walk(root)
    for _, chunks in stack:
        counts[classify_field_instruction("".join(chunks))] += 1
    return counts


def count_real_notes(notes_root: ET.Element | None, tag_local: str, ns: OoxmlNs) -> int:
    if notes_root is None:
        return 0
    count = 0
    for note in notes_root.findall(ns.w(tag_local)):
        ntype = w_attr(note, "type", ns)
        if ntype in ("separator", "continuationSeparator", "continuationNotice"):
            continue
        nid = w_attr(note, "id", ns)
        if nid in ("-1", "0") and ntype is not None:
            continue
        count += 1
    return count


def detect_table_header_row_count(rows: list[ET.Element], ns: OoxmlNs) -> int:
    """Count contiguous leading rows where w:tblHeader is effectively ON."""
    count = 0
    for tr in rows:
        th = tr.find(f"{ns.w('trPr')}/{ns.w('tblHeader')}")
        if is_ooxml_on(th, ns):
            count += 1
        else:
            break
    return count


def inspect_borders(tbl: ET.Element, ns: OoxmlNs, header_rows_marked: int) -> tuple[str, dict[str, str], str | None]:
    tblPr = tbl.find(ns.w("tblPr"))
    tbl_style = None
    borders: dict[str, str] = {}
    if tblPr is not None:
        st_el = tblPr.find(ns.w("tblStyle"))
        tbl_style = w_attr(st_el, "val", ns)
        tb = tblPr.find(ns.w("tblBorders"))
        if tb is not None:
            for edge in ("top", "bottom", "left", "right", "start", "end", "insideH", "insideV"):
                el = tb.find(ns.w(edge))
                if el is not None:
                    val = w_attr(el, "val", ns) or "none"
                    sz = w_attr(el, "sz", ns)
                    borders[edge] = f"{val}({sz})" if (val not in ("none", "nil") and sz) else val

    def is_visible(v: str | None) -> bool:
        return bool(v) and not v.startswith(("none", "nil"))

    rows = tbl.findall(ns.w("tr"))
    eff_header_rows = header_rows_marked if header_rows_marked > 0 else 1
    mid_row_idx = min(eff_header_rows - 1, max(0, len(rows) - 1))

    header_bottom_visible = False
    body_has_vertical = False
    body_has_inside_h = False
    any_cell_visible_border = False
    has_row_ex_visible_border = False

    for r_idx, tr in enumerate(rows):
        # Row-level table property exceptions (w:tblPrEx/w:tblBorders) override table-level w:tblBorders
        ex_tb = tr.find(f"{ns.w('tblPrEx')}/{ns.w('tblBorders')}")
        if ex_tb is not None:
            for edge in ("top", "bottom", "left", "right", "start", "end", "insideH", "insideV"):
                el = ex_tb.find(ns.w(edge))
                val = w_attr(el, "val", ns)
                if val and val not in ("none", "nil"):
                    any_cell_visible_border = True
                    has_row_ex_visible_border = True
                    if edge in ("left", "right", "start", "end", "insideV"):
                        body_has_vertical = True
                    if edge == "insideH" or (r_idx >= eff_header_rows and edge in ("top", "bottom")):
                        body_has_inside_h = True

        for tc in tr.findall(ns.w("tc")):
            tcb = tc.find(f"{ns.w('tcPr')}/{ns.w('tcBorders')}")
            if tcb is None:
                continue
            for edge in ("top", "bottom", "left", "right", "start", "end"):
                el = tcb.find(ns.w(edge))
                val = w_attr(el, "val", ns)
                if val and val not in ("none", "nil"):
                    any_cell_visible_border = True
                    if r_idx == mid_row_idx and edge == "bottom":
                        header_bottom_visible = True
                    if edge in ("left", "right", "start", "end"):
                        body_has_vertical = True
                    # Interior horizontal rule inside body rows (below header block and above bottom edge)
                    if r_idx >= eff_header_rows:
                        if edge == "top" and r_idx > eff_header_rows:
                            body_has_inside_h = True
                        if edge == "bottom" and r_idx < len(rows) - 1:
                            body_has_inside_h = True

    top_v = is_visible(borders.get("top"))
    bot_v = is_visible(borders.get("bottom"))
    left_v = is_visible(borders.get("left")) or is_visible(borders.get("start"))
    right_v = is_visible(borders.get("right")) or is_visible(borders.get("end"))
    inh_v = is_visible(borders.get("insideH"))
    inv_v = is_visible(borders.get("insideV"))

    if top_v and bot_v and not (left_v or right_v or inv_v or body_has_vertical or has_row_ex_visible_border):
        if not inh_v and not body_has_inside_h:
            kind = "three-line" if (header_bottom_visible or len(rows) <= eff_header_rows) else "top-bottom-only"
        else:
            kind = "horizontal-rules"
    elif inv_v or (left_v and right_v) or body_has_vertical:
        kind = "full-grid"
    elif not borders and not any_cell_visible_border:
        if tbl_style and "grid" in tbl_style.lower():
            kind = f"style-inherited({tbl_style})"
        else:
            kind = "borderless"
    else:
        kind = "custom"
    return kind, borders, tbl_style


def compute_table_logical_cols(tbl: ET.Element, rows: list[ET.Element], ns: OoxmlNs) -> int:
    """Compute logical grid column count using w:tblGrid plus per-row gridBefore + sum(gridSpan) + gridAfter."""
    grid_cols = len(tbl.findall(f"{ns.w('tblGrid')}/{ns.w('gridCol')}"))
    max_cols = grid_cols
    w_trpr = ns.w("trPr")
    w_gb = ns.w("gridBefore")
    w_ga = ns.w("gridAfter")
    w_tc = ns.w("tc")
    w_tcpr = ns.w("tcPr")
    w_gs = ns.w("gridSpan")

    def safe_int(val: str | None, default: int) -> int:
        if not val:
            return default
        try:
            return max(0, int(val))
        except ValueError:
            return default

    for tr in rows:
        trpr = tr.find(w_trpr)
        row_cols = 0
        if trpr is not None:
            row_cols += safe_int(w_attr(trpr.find(w_gb), "val", ns), 0)
            row_cols += safe_int(w_attr(trpr.find(w_ga), "val", ns), 0)
        for tc in tr.findall(w_tc):
            tcpr = tc.find(w_tcpr)
            span = max(1, safe_int(w_attr(tcpr.find(w_gs), "val", ns), 1)) if tcpr is not None else 1
            row_cols += span
        if row_cols > max_cols:
            max_cols = row_cols
    return max_cols


def analyze_docx(path: Path, max_headings: int = 60, max_tables: int = 30) -> dict[str, Any]:
    if not path.exists():
        raise FileNotFoundError(f"File not found: {path}")
    if not zipfile.is_zipfile(path):
        raise ValueError(f"Not a valid .docx ZIP archive: {path}")

    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        main_doc_path = resolve_main_doc_path(zf)
        doc_root = parse_xml_part(zf, main_doc_path)
        if doc_root is None:
            raise ValueError(f"Missing {main_doc_path} inside archive")

        ns = detect_ooxml_ns(doc_root)
        doc_rels = parse_part_rels(zf, main_doc_path)
        styles_path = find_rel_target(doc_rels, "/styles", "word/styles.xml", names)
        settings_path = find_rel_target(doc_rels, "/settings", "word/settings.xml", names)
        numbering_path = find_rel_target(doc_rels, "/numbering", "word/numbering.xml", names)
        footnotes_path = find_rel_target(doc_rels, "/footnotes", "word/footnotes.xml", names)
        endnotes_path = find_rel_target(doc_rels, "/endnotes", "word/endnotes.xml", names)
        comments_path = find_rel_target(doc_rels, "/comments", "word/comments.xml", names)

        styles_root = parse_xml_part(zf, styles_path) if styles_path else None
        settings_root = parse_xml_part(zf, settings_path) if settings_path else None
        numbering_root = parse_xml_part(zf, numbering_path) if numbering_path else None
        footnotes_root = parse_xml_part(zf, footnotes_path) if footnotes_path else None
        endnotes_root = parse_xml_part(zf, endnotes_path) if endnotes_path else None
        comments_root = parse_xml_part(zf, comments_path) if comments_path else None

        styles, doc_defaults = parse_styles(styles_root, ns)
        numbering_defs = parse_numbering(numbering_root, ns)

        track_revisions_enabled = (
            is_ooxml_on(settings_root.find(ns.w("trackRevisions")), ns)
            if settings_root is not None
            else False
        )
        doc_protection_el = (
            settings_root.find(ns.w("documentProtection")) if settings_root is not None else None
        )
        document_protected = (
            is_ooxml_on(doc_protection_el, ns)
            if doc_protection_el is not None and w_attr(doc_protection_el, "enforcement", ns) not in ("0", "false", "off")
            else False
        )

        body = doc_root.find(ns.w("body"))
        if body is None:
            raise ValueError(f"Missing w:body inside {main_doc_path}")

        body_paragraphs = body.findall(ns.w("p"))
        all_paragraphs = list(doc_root.iter(ns.w("p")))

        # Resolve sections and ACTIVE header/footer parts first so header/footer revisions & fields are audited accurately
        sect_prs: list[ET.Element] = []
        for p in body_paragraphs:
            sp = p.find(f"{ns.w('pPr')}/{ns.w('sectPr')}")
            if sp is not None:
                sect_prs.append(sp)
        final_sp = body.find(ns.w("sectPr"))
        if final_sp is not None:
            sect_prs.append(final_sp)

        active_hdr_set: set[str] = set()
        active_ftr_set: set[str] = set()
        for sp in sect_prs:
            for href in sp.findall(ns.w("headerReference")):
                rid = href.attrib.get(ns.r("id"))
                if rid and rid in doc_rels and doc_rels[rid]["mode"] != "External":
                    tgt = doc_rels[rid]["target"]
                    if tgt in names:
                        active_hdr_set.add(tgt)
            for fref in sp.findall(ns.w("footerReference")):
                rid = fref.attrib.get(ns.r("id"))
                if rid and rid in doc_rels and doc_rels[rid]["mode"] != "External":
                    tgt = doc_rels[rid]["target"]
                    if tgt in names:
                        active_ftr_set.add(tgt)

        if active_hdr_set or active_ftr_set or doc_rels:
            header_parts = sorted(active_hdr_set)
            footer_parts = sorted(active_ftr_set)
        else:
            header_parts = sorted(n for n in names if re.match(r"^word/header\d+\.xml$", n))
            footer_parts = sorted(n for n in names if re.match(r"^word/footer\d+\.xml$", n))

        # Protected elements & risk indicators
        all_omath = list(doc_root.iter(ns.m("oMath")))
        display_omath_paras = list(doc_root.iter(ns.m("oMathPara")))
        omath_in_para = sum(len(list(mp.iter(ns.m("oMath")))) for mp in display_omath_paras)
        inline_omath = max(0, len(all_omath) - omath_in_para)

        ole_objects = list(doc_root.iter(ns.w("object")))
        ole_prog_ids = collections.Counter(
            el.attrib.get("ProgID", "Unknown") for el in doc_root.iter(ns.o("OLEObject"))
        )
        drawings = len(list(doc_root.iter(ns.w("drawing")))) + len(list(doc_root.iter(ns.w("pict"))))

        tracked_ins = len(list(doc_root.iter(ns.w("ins"))))
        tracked_del = len(list(doc_root.iter(ns.w("del"))))
        tracked_moves = len(list(doc_root.iter(ns.w("moveFrom")))) + len(list(doc_root.iter(ns.w("moveTo"))))
        tracked_prop_changes = sum(
            len(list(doc_root.iter(ns.w(tag_local)))) for tag_local in PROP_REVISION_TAGS
        )

        hyperlinks = len(list(doc_root.iter(ns.w("hyperlink"))))
        bookmarks = sum(
            1 for bm in doc_root.iter(ns.w("bookmarkStart"))
            if not (w_attr(bm, "name", ns) or "").startswith("_GoBack")
        )

        footnotes_count = count_real_notes(footnotes_root, "footnote", ns)
        endnotes_count = count_real_notes(endnotes_root, "endnote", ns)
        comments_count = len(comments_root.findall(ns.w("comment"))) if comments_root is not None else 0

        field_counts = scan_fields(doc_root, ns)
        note_field_counts: collections.Counter[str] = collections.Counter()
        for notes_root in (footnotes_root, endnotes_root):
            if notes_root is not None:
                note_field_counts.update(scan_fields(notes_root, ns))
                tracked_ins += len(list(notes_root.iter(ns.w("ins"))))
                tracked_del += len(list(notes_root.iter(ns.w("del"))))
                tracked_moves += len(list(notes_root.iter(ns.w("moveFrom")))) + len(list(notes_root.iter(ns.w("moveTo"))))
                tracked_prop_changes += sum(
                    len(list(notes_root.iter(ns.w(tag_local)))) for tag_local in PROP_REVISION_TAGS
                )

        hf_field_counts: collections.Counter[str] = collections.Counter()
        for hf_name in header_parts + footer_parts:
            hf_root = parse_xml_part(zf, hf_name)
            if hf_root is not None:
                hf_field_counts.update(scan_fields(hf_root, ns))
                tracked_ins += len(list(hf_root.iter(ns.w("ins"))))
                tracked_del += len(list(hf_root.iter(ns.w("del"))))
                tracked_moves += len(list(hf_root.iter(ns.w("moveFrom")))) + len(list(hf_root.iter(ns.w("moveTo"))))
                tracked_prop_changes += sum(
                    len(list(hf_root.iter(ns.w(tag_local)))) for tag_local in PROP_REVISION_TAGS
                )
        tracked_changes_total = tracked_ins + tracked_del + tracked_moves + tracked_prop_changes

        style_usage: collections.Counter[str] = collections.Counter()
        ea_fonts: collections.Counter[str] = collections.Counter()
        ascii_fonts: collections.Counter[str] = collections.Counter()
        headings: list[dict[str, Any]] = []
        leading_space_paras = 0
        consecutive_empty_runs = 0
        empty_body_paras = 0
        section_break_paras = 0
        prev_empty = False
        direct_font_runs = 0
        total_runs = 0
        has_list_numpr = 0

        # Track actual numbering usage across ALL paragraphs (including inside tables & textboxes!)
        used_num_levels: dict[str, set[str]] = collections.defaultdict(set)
        heading_num_ids: set[str] = set()

        for p in all_paragraphs:
            pPr_all = p.find(ns.w("pPr"))
            pStyle_all = pPr_all.find(ns.w("pStyle")) if pPr_all is not None else None
            sid_all = w_attr(pStyle_all, "val", ns) or "Normal"
            eff_nid_all = None
            eff_ilvl_all = "0"
            if pPr_all is not None and pPr_all.find(ns.w("numPr")) is not None:
                has_list_numpr += 1
                npr_all = pPr_all.find(ns.w("numPr"))
                nid_el_all = npr_all.find(ns.w("numId")) if npr_all is not None else None
                ilvl_el_all = npr_all.find(ns.w("ilvl")) if npr_all is not None else None
                eff_nid_all = w_attr(nid_el_all, "val", ns)
                eff_ilvl_all = w_attr(ilvl_el_all, "val", ns) or "0"
            else:
                eff_nid_all, eff_ilvl_all = resolve_style_numbering(sid_all, styles)
            if eff_nid_all and eff_nid_all != "0":
                used_num_levels[eff_nid_all].add(eff_ilvl_all)

        for idx, p in enumerate(body_paragraphs):
            text = extract_paragraph_text(p, ns)
            stripped = text.strip()
            pPr = p.find(ns.w("pPr"))
            pStyle_el = pPr.find(ns.w("pStyle")) if pPr is not None else None
            sid = w_attr(pStyle_el, "val", ns) or "Normal"
            style_usage[sid] += 1

            has_sect_pr = pPr is not None and pPr.find(ns.w("sectPr")) is not None
            if has_sect_pr:
                section_break_paras += 1

            # Resolve numbering for heading check
            eff_num_id = None
            if pPr is not None and pPr.find(ns.w("numPr")) is not None:
                num_pr = pPr.find(ns.w("numPr"))
                nid_el = num_pr.find(ns.w("numId")) if num_pr is not None else None
                eff_num_id = w_attr(nid_el, "val", ns)
            else:
                eff_num_id, _ = resolve_style_numbering(sid, styles)

            if not stripped:
                has_page_break_before = pPr is not None and is_ooxml_on(pPr.find(ns.w("pageBreakBefore")), ns)
                has_non_text = (
                    has_sect_pr
                    or has_page_break_before
                    or any(
                        p.find(f".//{tag}") is not None
                        for tag in (
                            ns.w("drawing"),
                            ns.w("pict"),
                            ns.w("object"),
                            ns.m("oMath"),
                            ns.w("br"),
                            ns.w("fldChar"),
                            ns.w("fldSimple"),
                        )
                    )
                )
                if not has_non_text:
                    empty_body_paras += 1
                    if prev_empty:
                        consecutive_empty_runs += 1
                    prev_empty = True
                else:
                    prev_empty = False
            else:
                prev_empty = False
                if text.startswith(("  ", "\u3000")):
                    leading_space_paras += 1

                # Direct outlineLvl overrides style outlineLvl (e.g., direct val=9 explicitly removes from outline!)
                direct_out_lvl_set = False
                out_lvl = None
                if pPr is not None:
                    ol_el = pPr.find(ns.w("outlineLvl"))
                    if ol_el is not None and w_attr(ol_el, "val", ns) is not None:
                        try:
                            out_lvl = int(w_attr(ol_el, "val", ns) or "9")
                            direct_out_lvl_set = True
                        except ValueError:
                            pass
                if not direct_out_lvl_set:
                    out_lvl = resolve_style_outline(sid, styles)
                if out_lvl is not None and 0 <= out_lvl <= 5:
                    if eff_num_id and eff_num_id != "0":
                        heading_num_ids.add(eff_num_id)
                    if len(headings) < max_headings:
                        sname = styles.get(sid, {}).get("name", sid)
                        headings.append({
                            "para_index": idx,
                            "level": out_lvl + 1,
                            "style": f"{sid} ({sname})" if sname != sid else sid,
                            "text": stripped[:80],
                        })

        # Evaluate actual multi-level numbering complexity
        multilevel_num_ids_used: list[dict[str, Any]] = []
        for nid, lvls in used_num_levels.items():
            ndef = numbering_defs.get(nid, {})
            ml_type = ndef.get("multiLevelType", "unknown")
            is_complex = (len(lvls) >= 2) or (
                nid in heading_num_ids and ml_type in ("multilevel", "hybridMultilevel")
            )
            if is_complex:
                multilevel_num_ids_used.append({
                    "numId": nid,
                    "multiLevelType": ml_type,
                    "used_levels": sorted(lvls),
                    "attached_to_headings": nid in heading_num_ids,
                })

        # Font audit across all runs
        for r in doc_root.iter(ns.w("r")):
            total_runs += 1
            rfonts = r.find(f"{ns.w('rPr')}/{ns.w('rFonts')}")
            if rfonts is not None:
                direct_font_runs += 1
                ea = w_attr(rfonts, "eastAsia", ns) or w_attr(rfonts, "eastAsiaTheme", ns)
                asc = w_attr(rfonts, "ascii", ns) or w_attr(rfonts, "hAnsi", ns) or w_attr(rfonts, "asciiTheme", ns)
                if ea:
                    ea_fonts[ea] += 1
                if asc:
                    ascii_fonts[asc] += 1

        # Sections summary (sect_prs already resolved above in document order)
        sections_info: list[dict[str, Any]] = []
        for s_idx, sp in enumerate(sect_prs, start=1):
            pgSz = sp.find(ns.w("pgSz"))
            pgMar = sp.find(ns.w("pgMar"))
            pgNum = sp.find(ns.w("pgNumType"))
            titlePg = is_ooxml_on(sp.find(ns.w("titlePg")), ns)
            hdr_refs = [w_attr(h, "type", ns) or "default" for h in sp.findall(ns.w("headerReference"))]
            ftr_refs = [w_attr(f, "type", ns) or "default" for f in sp.findall(ns.w("footerReference"))]
            sections_info.append({
                "section": s_idx,
                "width_mm": twips_to_mm(w_attr(pgSz, "w", ns)),
                "height_mm": twips_to_mm(w_attr(pgSz, "h", ns)),
                "orient": w_attr(pgSz, "orient", ns) or "portrait",
                "margins_mm": {
                    "top": twips_to_mm(w_attr(pgMar, "top", ns)),
                    "bottom": twips_to_mm(w_attr(pgMar, "bottom", ns)),
                    "left": twips_to_mm(w_attr(pgMar, "left", ns)),
                    "right": twips_to_mm(w_attr(pgMar, "right", ns)),
                    "gutter": twips_to_mm(w_attr(pgMar, "gutter", ns)),
                },
                "different_first_page": titlePg,
                "page_num_fmt": w_attr(pgNum, "fmt", ns),
                "page_num_start": w_attr(pgNum, "start", ns),
                "headers": hdr_refs,
                "footers": ftr_refs,
            })

        # Tables summary (single-pass total cell count to avoid nested double-counting)
        top_tables = body.findall(ns.w("tbl"))
        all_tables = list(doc_root.iter(ns.w("tbl")))
        total_table_cells = len(list(doc_root.iter(ns.w("tc"))))
        tables_summary: list[dict[str, Any]] = []

        body_children = list(body)
        body_pos_by_id = {id(el): i for i, el in enumerate(body_children)}
        first_heading_body_pos = (
            body_pos_by_id.get(id(body_paragraphs[headings[0]["para_index"]]), -1)
            if headings
            else -1
        )

        for t_idx, tbl in enumerate(top_tables[:max_tables], start=1):
            rows = tbl.findall(ns.w("tr"))
            max_cols = compute_table_logical_cols(tbl, rows, ns)
            header_rows_marked = detect_table_header_row_count(rows, ns)
            border_kind, _, tbl_style = inspect_borders(tbl, ns, header_rows_marked)
            cant_split_rows = sum(
                1 for tr in rows if is_ooxml_on(tr.find(f"{ns.w('trPr')}/{ns.w('cantSplit')}"), ns)
            )
            tbl_omath = len(list(tbl.iter(ns.m("oMath")))) + len(list(tbl.iter(ns.w("object"))))
            tbl_drawings = len(list(tbl.iter(ns.w("drawing")))) + len(list(tbl.iter(ns.w("pict"))))

            preview_cells: list[str] = []
            if rows:
                for tc in rows[0].findall(ns.w("tc"))[:5]:
                    c_txt = " ".join(
                        extract_paragraph_text(p, ns).strip() for p in tc.findall(ns.w("p"))
                    ).strip()
                    preview_cells.append(c_txt[:24])
            all_cell_texts = [
                extract_paragraph_text(p, ns).strip() for p in tbl.iter(ns.w("p"))
            ]
            full_tbl_text = " ".join(all_cell_texts)
            cover_kw_hits = [kw for kw in STRONG_COVER_KEYWORDS if kw in full_tbl_text]
            tbl_pos = body_pos_by_id.get(id(tbl), 9999)
            near_front = (
                (first_heading_body_pos != -1 and tbl_pos < first_heading_body_pos)
                or (first_heading_body_pos == -1 and tbl_pos < 10)
            )

            # Advisory role hint only — agent should confirm before skipping/styling
            role_hint = "data-table"
            if len(rows) <= 2 and max_cols <= 3 and tbl_omath > 0:
                role_hint = "LIKELY_EQUATION_LAYOUT (advisory: verify before styling)"
            elif len(cover_kw_hits) >= 2 and near_front:
                role_hint = f"LIKELY_COVER_OR_FORM_TABLE (advisory, hits={cover_kw_hits[:4]}: verify before styling)"
            elif tbl_drawings >= max(1, len(rows)) and len(full_tbl_text.strip()) < 120:
                role_hint = "LIKELY_FIGURE_LAYOUT (advisory: verify before styling)"
            elif len(rows) == 1 and max_cols == 1:
                role_hint = "SINGLE_CELL_BOX (advisory: verify before styling)"

            tables_summary.append({
                "index": t_idx,
                "rows": len(rows),
                "cols": max_cols,
                "border_kind": border_kind,
                "tbl_style": tbl_style,
                "header_rows_marked": header_rows_marked,
                "cantSplit_rows": f"{cant_split_rows}/{len(rows)}",
                "equations_or_ole": tbl_omath,
                "drawings": tbl_drawings,
                "role_hint": role_hint,
                "row0_preview": preview_cells,
            })

        # Routing recommendation (include footnotes/endnotes fields, e.g. Zotero/EndNote citations in footnotes)
        combined_doc_note_fields = field_counts + note_field_counts
        citation_fields_total = sum(
            v for k, v in combined_doc_note_fields.items() if k.startswith("CITATION_")
        )
        note_citation_fields = sum(
            v for k, v in note_field_counts.items() if k.startswith("CITATION_")
        )
        toc_or_ref_fields = sum(
            combined_doc_note_fields.get(k, 0) for k in ("TOC", "REF", "PAGEREF", "NOTEREF", "SEQ", "STYLEREF", "FILENAME")
        )
        route_reasons: list[str] = []

        if ns.conformance == "strict":
            route = "Path B (Word COM primary) or ConvertToTransitional copy first"
            route_reasons.append(
                "Strict OOXML (.docx) detected — python-docx cannot open Strict OOXML directly; "
                "use Word COM directly or convert a copy via word_com_ops.ps1 -Action ConvertToTransitional."
            )
        elif track_revisions_enabled or tracked_changes_total > 0 or document_protected:
            route = "Path B (Word COM / VBA primary)"
            if track_revisions_enabled:
                route_reasons.append("Track Changes is ENABLED in word/settings.xml (w:trackRevisions)")
            if tracked_changes_total > 0:
                route_reasons.append(
                    f"Contains tracked revisions (ins={tracked_ins}, del={tracked_del}, "
                    f"moves={tracked_moves}, propChanges={tracked_prop_changes})"
                )
            if document_protected:
                route_reasons.append("Document protection is enforced in word/settings.xml")
        elif citation_fields_total >= 5 or bool(multilevel_num_ids_used):
            route = "Path B (Word COM / VBA primary)"
            if citation_fields_total >= 5:
                where_hint = f" (including {note_citation_fields} in footnotes/endnotes)" if note_citation_fields else ""
                route_reasons.append(
                    f"Heavy citation manager fields ({citation_fields_total} EndNote/Zotero/NoteExpress/Mendeley fields{where_hint})"
                )
            if multilevel_num_ids_used:
                route_reasons.append(
                    f"Active multi-level Word numbering detected ({len(multilevel_num_ids_used)} numbering definitions in use)"
                )
        elif citation_fields_total > 0 or toc_or_ref_fields > 0 or len(sections_info) > 1 or bool(hf_field_counts):
            route = "Path A (python-docx) + Word COM post-process (UpdateFields)"
            if citation_fields_total > 0:
                where_hint = f" (including {note_citation_fields} in footnotes/endnotes)" if note_citation_fields else ""
                route_reasons.append(
                    f"Contains citation manager fields ({citation_fields_total}{where_hint}) — keep fields intact and refresh via Word"
                )
            if toc_or_ref_fields > 0:
                route_reasons.append(f"Contains TOC/REF/SEQ fields ({toc_or_ref_fields}) needing Word COM refresh")
            if len(sections_info) > 1:
                route_reasons.append(f"Multi-section document ({len(sections_info)} sections)")
            if hf_field_counts:
                route_reasons.append(f"Header/footer fields present ({dict(hf_field_counts)})")
        else:
            route = "Path A (python-docx single script)"
            route_reasons.append("Single-section Transitional .docx without track changes, citation fields, multi-level numbering, or TOC fields")

        if all_omath or ole_objects:
            route_reasons.append(
                f"PROTECT equations/OLE: {len(all_omath)} OMML + {len(ole_objects)} OLE objects (never use paragraph.text = ...)"
            )
        if citation_fields_total > 0:
            route_reasons.append(
                f"PROTECT citation fields ({citation_fields_total}): never overwrite paragraph.text"
            )

        used_styles = []
        for sid, cnt in style_usage.most_common():
            info = styles.get(sid, {})
            used_styles.append({
                "style_id": sid,
                "name": info.get("name", sid),
                "count": cnt,
                "eastAsia": info.get("eastAsia"),
                "ascii": info.get("ascii"),
                "size_pt": info.get("size_pt"),
                "firstLineChars": info.get("firstLineChars"),
            })

        return {
            "file": str(path.resolve()),
            "size_kb": round(path.stat().st_size / 1024.0, 1),
            "ooxml_conformance": ns.conformance,
            "recommended_route": route,
            "route_reasons": route_reasons,
            "counts": {
                "body_paragraphs": len(body_paragraphs),
                "all_paragraphs": len(all_paragraphs),
                "empty_body_paragraphs": empty_body_paras,
                "consecutive_empty_spacers": consecutive_empty_runs,
                "section_break_paragraphs": section_break_paras,
                "leading_space_pseudo_indents": leading_space_paras,
                "list_paragraphs_numPr": has_list_numpr,
                "top_level_tables": len(top_tables),
                "total_tables_including_nested": len(all_tables),
                "total_table_cells": total_table_cells,
                "sections": len(sections_info),
                "headers_xml": len(header_parts),
                "footers_xml": len(footer_parts),
            },
            "protected_elements": {
                "omml_display_equations": len(display_omath_paras),
                "omml_inline_equations": inline_omath,
                "omml_total_nodes": len(all_omath),
                "ole_objects": len(ole_objects),
                "ole_prog_ids": dict(ole_prog_ids),
                "drawings_and_images": drawings,
                "footnotes": footnotes_count,
                "endnotes": endnotes_count,
                "comments": comments_count,
                "track_revisions_enabled": track_revisions_enabled,
                "document_protected": document_protected,
                "tracked_insertions": tracked_ins,
                "tracked_deletions": tracked_del,
                "tracked_moves": tracked_moves,
                "tracked_property_changes": tracked_prop_changes,
                "hyperlinks": hyperlinks,
                "bookmarks": bookmarks,
                "body_fields": dict(field_counts),
                "note_fields": dict(note_field_counts),
                "header_footer_fields": dict(hf_field_counts),
                "active_multilevel_numbering": multilevel_num_ids_used,
            },
            "doc_defaults": doc_defaults,
            "used_styles": used_styles,
            "direct_run_fonts": {
                "direct_font_runs": direct_font_runs,
                "total_runs": total_runs,
                "top_eastAsia": dict(ea_fonts.most_common(10)),
                "top_ascii_hAnsi": dict(ascii_fonts.most_common(10)),
            },
            "sections": sections_info,
            "headings_outline": headings,
            "tables": tables_summary,
        }


def render_markdown(data: dict[str, Any]) -> str:
    lines: list[str] = []
    lines.append(
        f"# DOCX Structural Inspection: `{Path(data['file']).name}` "
        f"({data['size_kb']} KB, OOXML={data['ooxml_conformance']})"
    )
    lines.append("")
    lines.append(f"**Recommended Route**: `{data['recommended_route']}`")
    for r in data["route_reasons"]:
        lines.append(f"- {r}")

    c = data["counts"]
    lines.append("")
    lines.append("## 1. Overview & Formatting Anomalies")
    lines.append(
        f"- Paragraphs: body={c['body_paragraphs']} (all={c['all_paragraphs']}), "
        f"empty={c['empty_body_paragraphs']}, consecutive_empty={c['consecutive_empty_spacers']}, "
        f"section_break_paras={c['section_break_paragraphs']} (DO NOT DELETE), "
        f"leading_space_indents={c['leading_space_pseudo_indents']}, list_numPr={c['list_paragraphs_numPr']}"
    )
    lines.append(
        f"- Tables: top_level={c['top_level_tables']} (total_with_nested={c['total_tables_including_nested']}, "
        f"cells={c['total_table_cells']}) | Sections: {c['sections']} | Headers: {c['headers_xml']}, Footers: {c['footers_xml']}"
    )

    p = data["protected_elements"]
    lines.append("")
    lines.append("## 2. Protected Elements (DO NOT DESTROY)")
    lines.append(
        f"- Equations: OMML total={p['omml_total_nodes']} "
        f"(display={p['omml_display_equations']}, inline={p['omml_inline_equations']}), "
        f"OLE/MathType={p['ole_objects']} {p['ole_prog_ids'] or ''}"
    )
    lines.append(
        f"- Media & Notes: drawings/images={p['drawings_and_images']}, "
        f"footnotes={p['footnotes']}, endnotes={p['endnotes']}, comments={p['comments']}"
    )
    lines.append(
        f"- Revisions: trackRevisions={p['track_revisions_enabled']}, protected={p['document_protected']}, "
        f"ins={p['tracked_insertions']}, del={p['tracked_deletions']}, "
        f"moves={p['tracked_moves']}, propChanges={p['tracked_property_changes']}"
    )
    lines.append(f"- Hyperlinks={p['hyperlinks']}, Bookmarks={p['bookmarks']}")
    lines.append(f"- Body fields: {p['body_fields'] or 'none'}")
    lines.append(f"- Footnote/Endnote fields: {p['note_fields'] or 'none'}")
    lines.append(f"- Header/Footer fields: {p['header_footer_fields'] or 'none'}")
    if p["active_multilevel_numbering"]:
        lines.append(f"- Active multi-level numbering: {p['active_multilevel_numbering']}")

    lines.append("")
    lines.append("## 3. Styles & Fonts")
    lines.append(f"- Doc defaults: {data['doc_defaults'] or 'none'}")
    dr = data["direct_run_fonts"]
    lines.append(
        f"- Direct run font overrides: {dr['direct_font_runs']}/{dr['total_runs']} runs | "
        f"eastAsia={dr['top_eastAsia'] or 'none'} | ascii/hAnsi={dr['top_ascii_hAnsi'] or 'none'}"
    )
    lines.append("")
    lines.append("| Style ID | Name | Paras | eastAsia | ascii | Size(pt) | firstLineChars |")
    lines.append("| :--- | :--- | ---: | :--- | :--- | ---: | ---: |")
    for st in data["used_styles"][:20]:
        lines.append(
            f"| `{st['style_id']}` | {st['name']} | {st['count']} | "
            f"{st['eastAsia'] or '-'} | {st['ascii'] or '-'} | "
            f"{st['size_pt'] or '-'} | {st['firstLineChars'] or '-'} |"
        )

    lines.append("")
    lines.append("## 4. Sections & Page Setup")
    for s in data["sections"]:
        m = s["margins_mm"]
        lines.append(
            f"- Section {s['section']}: {s['width_mm']}x{s['height_mm']} mm ({s['orient']}), "
            f"margins(T/B/L/R/G)={m['top']}/{m['bottom']}/{m['left']}/{m['right']}/{m['gutter']} mm, "
            f"diffFirst={s['different_first_page']}, pgNum={s['page_num_fmt'] or 'inherit'}(start={s['page_num_start'] or 'cont'}), "
            f"hdr={s['headers'] or 'none'}, ftr={s['footers'] or 'none'}"
        )

    lines.append("")
    lines.append(f"## 5. Heading Outline ({len(data['headings_outline'])} shown)")
    if not data["headings_outline"]:
        lines.append("- No Heading styles / outlineLvl detected (headings may be manually bolded Normal paragraphs).")
    else:
        for h in data["headings_outline"]:
            indent = "  " * (h["level"] - 1)
            lines.append(f"{indent}- [p{h['para_index']}] H{h['level']} `{h['style']}`: {h['text']}")

    lines.append("")
    lines.append(f"## 6. Top-Level Tables ({len(data['tables'])} shown)")
    if not data["tables"]:
        lines.append("- None")
    else:
        for t in data["tables"]:
            lines.append(
                f"- Table {t['index']}: {t['rows']}x{t['cols']}, borders=`{t['border_kind']}`, "
                f"header_rows_marked={t['header_rows_marked']}, cantSplit={t['cantSplit_rows']}, "
                f"role_hint=`{t['role_hint']}`, row0={t['row0_preview']}"
            )
    return "\n".join(lines)


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    parser = argparse.ArgumentParser(
        description="Zero-dependency structural inspector for .docx academic papers and lab reports."
    )
    parser.add_argument("input_docx", type=Path, help="Path to source .docx file")
    parser.add_argument(
        "--format",
        choices=("markdown", "json"),
        default="markdown",
        help="Output format (default: markdown)",
    )
    parser.add_argument("--max-headings", type=int, default=60, help="Max headings to list")
    parser.add_argument("--max-tables", type=int, default=30, help="Max tables to list")
    args = parser.parse_args()

    try:
        report = analyze_docx(args.input_docx, max_headings=args.max_headings, max_tables=args.max_tables)
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    if args.format == "json":
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        print(render_markdown(report))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
