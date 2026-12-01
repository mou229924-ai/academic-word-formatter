#!/usr/bin/env python3
"""Zero-dependency post-edit integrity verifier for Microsoft Word (.docx) files.

Supports both Transitional OOXML and ISO/IEC 29500 Strict OOXML on Windows and macOS.
Compares <original.docx> against <formatted.docx> across:
- Package validity (_rels/.rels officeDocument relationship + [Content_Types].xml + XML parseability)
- Author prose (preserving internal spaces, post-break spaces, <w:sym> symbols, and detecting newly hidden text)
- Table cell matrix (exact table/row/grid-column content mapping)
- Charts (chart XML series/values/formulas + embedded Excel workbook SHA-256 + prose-anchored position)
- Embedded images & OLE/MathType binaries (target existence + non-empty + SHA-256 + prose-anchored position)
- OMML equations (semantic structure + Word-save normalization + prose-anchored position)
- Active headers & footers per (section, header|footer, default|first|even) slot + per-type field instructions
- Section count, active numbering definitions (start/numFmt/lvlText), tracked revisions, and comments
- Footnote/endnote reference positions & bodies, bookmarks (paired start/end + marked content/location),
  cross-reference targets (REF/PAGEREF/NOTEREF), SEQ counter IDs, Zotero/EndNote citation positions,
  unified hyperlinks (<w:hyperlink> and simple/complex HYPERLINK fields, including UNC paths),
  positioned superscripts/subscripts (w:vertAlign), and used-style + run font policies
"""

from __future__ import annotations

import argparse
import collections
import hashlib
import json
import posixpath
import re
import sys
import urllib.parse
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
C_TRANSITIONAL = "http://schemas.openxmlformats.org/drawingml/2006/chart"
C_STRICT = "http://purl.oclc.org/ooxml/drawingml/chart"
V_NS = "urn:schemas-microsoft-com:vml"
O_NS = "urn:schemas-microsoft-com:office:office"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

OFFICE_DOC_REL_TYPES = {
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
    "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument",
}

AUTO_GENERATED_FIELD_KINDS = {"TOC", "TOA", "INDEX", "BIBLIOGRAPHY"}
XREF_FIELD_KINDS = {"REF", "PAGEREF", "NOTEREF"}
PROP_REVISION_TAGS = (
    "rPrChange", "pPrChange", "tblPrChange", "trPrChange",
    "tcPrChange", "sectPrChange", "tblGridChange", "numberingChange",
)

OMML_PRUNABLE_PR_TAGS = {
    "rPr", "ctrlPr", "argPr", "oMathParaPr",
    "sSupPr", "sSubPr", "sSubSupPr", "sPrePr",
    "fPr", "radPr", "dPr", "naryPr", "eqArrPr", "mPr", "mcs", "mcPr",
    "barPr", "accPr", "limLowPr", "limUppPr", "funcPr", "boxPr",
    "borderBoxPr", "groupChrPr", "phantPr",
}

OMML_DEFAULT_CHILD_VALUES = {
    ("fPr", "type"): "bar",
    ("radPr", "degHide"): "0",
    ("dPr", "begChr"): "(",
    ("dPr", "endChr"): ")",
    ("dPr", "sepChr"): "|",
    ("dPr", "grow"): "1",
    ("naryPr", "subHide"): "0",
    ("naryPr", "supHide"): "0",
    ("naryPr", "grow"): "0",
}


@dataclass(frozen=True)
class OoxmlNs:
    conformance: str
    w_ns: str
    m_ns: str
    r_ns: str
    a_ns: str
    c_ns: str
    v_ns: str = V_NS
    o_ns: str = O_NS

    def w(self, local: str) -> str:
        return f"{{{self.w_ns}}}{local}"

    def m(self, local: str) -> str:
        return f"{{{self.m_ns}}}{local}"

    def r(self, local: str) -> str:
        return f"{{{self.r_ns}}}{local}"

    def a(self, local: str) -> str:
        return f"{{{self.a_ns}}}{local}"

    def c(self, local: str) -> str:
        return f"{{{self.c_ns}}}{local}"

    def v(self, local: str) -> str:
        return f"{{{self.v_ns}}}{local}"

    def o(self, local: str) -> str:
        return f"{{{self.o_ns}}}{local}"


def detect_ooxml_ns(doc_root: ET.Element) -> OoxmlNs:
    tag = doc_root.tag
    if tag.startswith(f"{{{W_STRICT}}}"):
        return OoxmlNs("strict", W_STRICT, M_STRICT, R_STRICT, A_STRICT, C_STRICT)
    if tag.startswith(f"{{{W_TRANSITIONAL}}}"):
        return OoxmlNs("transitional", W_TRANSITIONAL, M_TRANSITIONAL, R_TRANSITIONAL, A_TRANSITIONAL, C_TRANSITIONAL)
    raise ValueError(f"Unrecognized WordprocessingML root tag/namespace: {tag}")


def w_attr(el: ET.Element | None, name: str, ns: OoxmlNs) -> str | None:
    if el is None:
        return None
    return el.attrib.get(ns.w(name))


def m_attr(el: ET.Element | None, name: str, ns: OoxmlNs) -> str | None:
    if el is None:
        return None
    return el.attrib.get(ns.m(name))


def is_ooxml_on(el: ET.Element | None, ns: OoxmlNs) -> bool:
    if el is None:
        return False
    val = w_attr(el, "val", ns)
    if val is None:
        return True
    return val.strip().lower() not in ("0", "false", "off")


def _is_m_on(el: ET.Element | None, ns: OoxmlNs) -> bool:
    if el is None:
        return False
    val = m_attr(el, "val", ns)
    if val is None:
        return True
    return val.strip().lower() not in ("0", "false", "off")


def _local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def _tokenize_field_instr_with_quotes(instr: str) -> list[tuple[str, bool]]:
    """Quote-aware field instruction tokenizer returning (token, was_quoted) pairs."""
    tokens: list[tuple[str, bool]] = []
    i = 0
    n = len(instr)
    while i < n:
        while i < n and instr[i].isspace():
            i += 1
        if i >= n:
            break
        if instr[i] == '"':
            i += 1
            buf: list[str] = []
            while i < n:
                if instr[i] == '\\' and i + 1 < n and instr[i + 1] == '"':
                    buf.append('"')
                    i += 2
                elif instr[i] == '"':
                    i += 1
                    break
                else:
                    buf.append(instr[i])
                    i += 1
            tokens.append(("".join(buf), True))
        else:
            start = i
            while i < n and not instr[i].isspace():
                i += 1
            tokens.append((instr[start:i], False))
    return tokens


def _is_field_switch(tok: str, was_quoted: bool) -> bool:
    """True only for unquoted Word field switches like \\l, \\h, \\t, \\o (NOT UNC paths like \\\\server\\share)."""
    if was_quoted:
        return False
    return bool(re.match(r"^\\[A-Za-z*#@!]$", tok))


def _classify_instr(instr: str) -> str:
    """Classify field instruction by its leading command token (never misclassifying HYPERLINK URLs!)."""
    s = instr.strip()
    if not s:
        return "UNKNOWN"
    tokens = _tokenize_field_instr_with_quotes(s)
    if not tokens:
        return "UNKNOWN"
    cmd = tokens[0][0].lstrip("\\").upper()
    if cmd == "HYPERLINK":
        return "HYPERLINK"
    if cmd in ("ADDIN", "EN.CITE", "ZOTERO_ITEM", "ZOTERO_BIBL", "NOTEEXPRESS", "MENDELEY"):
        u = s.upper()
        if "EN.CITE" in u:
            return "CITATION_ENDNOTE"
        if "ZOTERO" in u or "CSL_CITATION" in u:
            return "CITATION_ZOTERO"
        if "NOTEEXPRESS" in u:
            return "CITATION_NOTEEXPRESS"
        if "MENDELEY" in u:
            return "CITATION_MENDELEY"
    return cmd


def _extract_xref_bookmark(instr: str) -> str | None:
    tokens = _tokenize_field_instr_with_quotes(instr)
    if len(tokens) < 2:
        return None
    cmd = tokens[0][0].lstrip("\\").upper()
    if cmd not in XREF_FIELD_KINDS:
        return None
    for tok, quoted in tokens[1:]:
        if _is_field_switch(tok, quoted):
            continue
        if tok:
            return tok
    return None


def _extract_seq_identifier(instr: str) -> str | None:
    tokens = _tokenize_field_instr_with_quotes(instr)
    if len(tokens) < 2:
        return None
    if tokens[0][0].lstrip("\\").upper() != "SEQ":
        return None
    for tok, quoted in tokens[1:]:
        if _is_field_switch(tok, quoted):
            continue
        if tok:
            return tok.upper()
    return None


def _parse_hyperlink_field_instr(instr: str) -> tuple[str | None, str | None]:
    """Extract (url_or_unc_path, local_anchor) from a Word HYPERLINK field instruction."""
    tokens = _tokenize_field_instr_with_quotes(instr)
    if not tokens or tokens[0][0].lstrip("\\").upper() != "HYPERLINK":
        return None, None
    url: str | None = None
    anchor: str | None = None
    i = 1
    while i < len(tokens):
        tok, quoted = tokens[i]
        if _is_field_switch(tok, quoted):
            sw = tok.lower()
            if sw == "\\l" and i + 1 < len(tokens):
                anchor = tokens[i + 1][0]
                i += 2
                continue
            if sw in ("\\o", "\\t") and i + 1 < len(tokens):
                i += 2
                continue
            i += 1
            continue
        if url is None and tok:
            url = tok
        i += 1
    return url, anchor


def _normalize_hyperlink_url(raw_url: str) -> str:
    """Canonicalize hyperlink URLs/UNC paths identically for <w:hyperlink r:id> and HYPERLINK fields."""
    s = raw_url.strip()
    # Unescape Word double-escaped UNC field paths (e.g., \\\\server\\share\\file -> \\server\share\file)
    if s.startswith("\\\\\\\\"):
        s = s.replace("\\\\", "\\")
    if s.startswith("\\\\"):
        return f"URL:{s}"
    parsed = urllib.parse.urlsplit(s)
    scheme = parsed.scheme.lower()
    if scheme == "file":
        # Normalize file://server/share/path and file:///\\server\share\path to canonical UNC when applicable
        if parsed.netloc and parsed.netloc.lower() != "localhost":
            unc_path = urllib.parse.unquote(parsed.path).replace("/", "\\")
            return f"URL:\\\\{parsed.netloc}{unc_path}"
        unq_path = urllib.parse.unquote(parsed.path)
        if unq_path.startswith("/\\\\"):
            return f"URL:{unq_path[1:].replace('/', '\\')}"
        return f"URL:{s}"
    if scheme in ("http", "https") and parsed.netloc:
        netloc = parsed.netloc.lower()
        path = parsed.path or "/"
        s = urllib.parse.urlunsplit((scheme, netloc, path, parsed.query, parsed.fragment))
    return f"URL:{s}"


def normalize_para_leading_indent(text: str) -> tuple[str, int]:
    """Return (stripped_text, leading_indent_len) stripping ONLY paragraph-initial indent spaces/tabs."""
    m = re.match(r"^[ \u3000\t]+", text)
    if not m:
        return text, 0
    lead = len(m.group(0))
    return text[lead:], lead


def parse_styles_metadata(styles_root: ET.Element | None, ns: OoxmlNs) -> dict[str, Any]:
    """Resolve per-style vertAlign, vanish/webHidden, effective fonts, and numPr (with basedOn + docDefaults)."""
    doc_defaults_ea: str | None = None
    doc_defaults_ascii: str | None = None
    raw: dict[str, dict[str, Any]] = {}

    if styles_root is not None:
        dd = styles_root.find(ns.w("docDefaults"))
        if dd is not None:
            rf = dd.find(f".//{ns.w('rFonts')}")
            if rf is not None:
                doc_defaults_ea = w_attr(rf, "eastAsia", ns) or w_attr(rf, "eastAsiaTheme", ns)
                doc_defaults_ascii = w_attr(rf, "ascii", ns) or w_attr(rf, "hAnsi", ns) or w_attr(rf, "asciiTheme", ns)

        for st in styles_root.findall(ns.w("style")):
            sid = w_attr(st, "styleId", ns)
            if not sid:
                continue
            based_el = st.find(ns.w("basedOn"))
            va_el = st.find(f"{ns.w('rPr')}/{ns.w('vertAlign')}")
            vanish_el = st.find(f"{ns.w('rPr')}/{ns.w('vanish')}")
            webhid_el = st.find(f"{ns.w('rPr')}/{ns.w('webHidden')}")
            rf = st.find(f"{ns.w('rPr')}/{ns.w('rFonts')}")
            num_pr = st.find(f"{ns.w('pPr')}/{ns.w('numPr')}")

            num_id = None
            ilvl = "0"
            if num_pr is not None:
                nid_el = num_pr.find(ns.w("numId"))
                ilvl_el = num_pr.find(ns.w("ilvl"))
                num_id = w_attr(nid_el, "val", ns)
                ilvl = w_attr(ilvl_el, "val", ns) or "0"

            raw[sid] = {
                "basedOn": w_attr(based_el, "val", ns),
                "vertAlign": w_attr(va_el, "val", ns) if va_el is not None else "__INHERIT__",
                "vanish": is_ooxml_on(vanish_el, ns) if vanish_el is not None else None,
                "webHidden": is_ooxml_on(webhid_el, ns) if webhid_el is not None else None,
                "ea": (w_attr(rf, "eastAsia", ns) or w_attr(rf, "eastAsiaTheme", ns)) if rf is not None else None,
                "ascii": (w_attr(rf, "ascii", ns) or w_attr(rf, "hAnsi", ns) or w_attr(rf, "asciiTheme", ns)) if rf is not None else None,
                "numId": num_id,
                "ilvl": ilvl,
            }

    vert_align: dict[str, str | None] = {}
    hidden: dict[str, bool] = {}
    fonts: dict[str, tuple[str | None, str | None]] = {}
    numbering: dict[str, tuple[str | None, str]] = {}

    for sid in raw:
        # Resolve vertAlign
        seen: set[str] = set()
        cur: str | None = sid
        va_val: str | None = None
        while cur and cur not in seen and cur in raw:
            seen.add(cur)
            v = raw[cur]["vertAlign"]
            if v != "__INHERIT__":
                va_val = v if v in ("superscript", "subscript") else None
                break
            cur = raw[cur]["basedOn"]
        vert_align[sid] = va_val

        # Resolve vanish/webHidden
        seen = set()
        cur = sid
        hid_v: bool | None = None
        hid_w: bool | None = None
        while cur and cur not in seen and cur in raw:
            seen.add(cur)
            if hid_v is None and raw[cur]["vanish"] is not None:
                hid_v = raw[cur]["vanish"]
            if hid_w is None and raw[cur]["webHidden"] is not None:
                hid_w = raw[cur]["webHidden"]
            cur = raw[cur]["basedOn"]
        hidden[sid] = bool(hid_v or hid_w)

        # Resolve style-level fonts (without docDefaults, so run -> rStyle -> pStyle -> docDefaults resolves cleanly)
        seen = set()
        cur = sid
        ea_val: str | None = None
        asc_val: str | None = None
        while cur and cur not in seen and cur in raw:
            seen.add(cur)
            if ea_val is None and raw[cur]["ea"]:
                ea_val = raw[cur]["ea"]
            if asc_val is None and raw[cur]["ascii"]:
                asc_val = raw[cur]["ascii"]
            cur = raw[cur]["basedOn"]
        fonts[sid] = (ea_val, asc_val)

        # Resolve numbering
        seen = set()
        cur = sid
        n_id: str | None = None
        n_lvl = "0"
        while cur and cur not in seen and cur in raw:
            seen.add(cur)
            if raw[cur]["numId"] is not None:
                n_id = raw[cur]["numId"]
                n_lvl = raw[cur]["ilvl"]
                break
            cur = raw[cur]["basedOn"]
        numbering[sid] = (n_id, n_lvl)

    return {
        "vert_align": vert_align,
        "hidden": hidden,
        "fonts": fonts,
        "numbering": numbering,
        "doc_defaults": (doc_defaults_ea, doc_defaults_ascii),
    }


def parse_numbering_defs(numbering_root: ET.Element | None, ns: OoxmlNs) -> dict[str, dict[str, tuple[str, str, str]]]:
    """Return numId -> {ilvl: (start, numFmt, lvlText)} resolving abstractNum + lvlOverride."""
    if numbering_root is None:
        return {}

    def extract_lvl(lvl_el: ET.Element) -> tuple[str, str, str]:
        st = w_attr(lvl_el.find(ns.w("start")), "val", ns) or "1"
        nf = w_attr(lvl_el.find(ns.w("numFmt")), "val", ns) or "decimal"
        lt = w_attr(lvl_el.find(ns.w("lvlText")), "val", ns) or ""
        return st, nf, lt

    abstracts: dict[str, dict[str, tuple[str, str, str]]] = {}
    for an in numbering_root.findall(ns.w("abstractNum")):
        aid = w_attr(an, "abstractNumId", ns)
        if not aid:
            continue
        lvls: dict[str, tuple[str, str, str]] = {}
        for lvl in an.findall(ns.w("lvl")):
            ilvl = w_attr(lvl, "ilvl", ns) or "0"
            lvls[ilvl] = extract_lvl(lvl)
        abstracts[aid] = lvls

    num_defs: dict[str, dict[str, tuple[str, str, str]]] = {}
    for num in numbering_root.findall(ns.w("num")):
        nid = w_attr(num, "numId", ns)
        if not nid:
            continue
        aid = w_attr(num.find(ns.w("abstractNumId")), "val", ns) or ""
        eff = dict(abstracts.get(aid, {}))
        for ov in num.findall(ns.w("lvlOverride")):
            ilvl = w_attr(ov, "ilvl", ns) or "0"
            ov_lvl = ov.find(ns.w("lvl"))
            if ov_lvl is not None:
                eff[ilvl] = extract_lvl(ov_lvl)
            st_ov = ov.find(ns.w("startOverride"))
            if st_ov is not None and w_attr(st_ov, "val", ns):
                old_st, old_nf, old_lt = eff.get(ilvl, ("1", "decimal", ""))
                eff[ilvl] = (w_attr(st_ov, "val", ns) or old_st, old_nf, old_lt)
        num_defs[nid] = eff
    return num_defs


def canonicalize_omath(omath_el: ET.Element, ns: OoxmlNs) -> str:
    """Serialize OMML semantic structure + math text resilient to Word save normalization."""
    w_rpr = ns.w("rPr")
    m_ctrl_pr = ns.m("ctrlPr")
    m_r = ns.m("r")
    m_t = ns.m("t")
    m_rpr = ns.m("rPr")
    m_prefix = f"{{{ns.m_ns}}}"

    def run_semantic_key(r_el: ET.Element, run_text: str) -> str:
        rpr = r_el.find(m_rpr)
        if rpr is None:
            return ""
        parts: list[str] = []
        has_alpha = any(ch.isalpha() for ch in run_text)
        for ch in rpr:
            if ch.tag == w_rpr:
                continue
            cname = _local_name(ch.tag)
            if cname in ("nor", "lit", "aln"):
                if _is_m_on(ch, ns):
                    parts.append(f"{cname}=1")
            elif cname == "sty":
                val = (m_attr(ch, "val", ns) or "").strip()
                if val == "p" and not has_alpha:
                    continue
                if val == "i" and has_alpha:
                    continue
                if val:
                    parts.append(f"sty={val}")
            elif cname == "scr":
                val = (m_attr(ch, "val", ns) or "").strip()
                if val and val != "roman":
                    parts.append(f"scr={val}")
            elif ch.tag.startswith(m_prefix):
                val = m_attr(ch, "val", ns)
                parts.append(f"{cname}={val}" if val is not None else cname)
        return ",".join(sorted(parts))

    def serialize(el: ET.Element, parent_local: str = "") -> str:
        if el.tag in (w_rpr, m_ctrl_pr):
            return ""
        lname = _local_name(el.tag)

        default_val = OMML_DEFAULT_CHILD_VALUES.get((parent_local, lname))
        if default_val is not None:
            actual = m_attr(el, "val", ns)
            if actual is None and default_val == "1":
                return ""
            if actual is not None and actual.strip().lower() == default_val.lower():
                return ""

        if parent_local.endswith("Pr") and lname in (
            "nor", "lit", "aln", "hideTop", "hideBot", "hideLeft", "hideRight",
            "strikeH", "strikeV", "strikeBLTR", "strikeTLBR",
        ):
            if not _is_m_on(el, ns):
                return ""

        rendered_children: list[str] = []
        pending_run_key: str | None = None
        pending_run_chunks: list[str] = []

        def flush_pending_run() -> None:
            nonlocal pending_run_key, pending_run_chunks
            if pending_run_key is not None:
                merged = "".join(pending_run_chunks)
                if merged:
                    key_attr = f"[{pending_run_key}]" if pending_run_key else ""
                    rendered_children.append(f"<r{key_attr}>{merged}</r>")
                pending_run_key = None
                pending_run_chunks = []

        for ch in el:
            if ch.tag == m_r:
                r_text = "".join(t.text or "" for t in ch.findall(m_t))
                r_key = run_semantic_key(ch, r_text)
                if not r_text:
                    continue
                if pending_run_key is not None and pending_run_key == r_key:
                    pending_run_chunks.append(r_text)
                else:
                    flush_pending_run()
                    pending_run_key = r_key
                    pending_run_chunks = [r_text]
            else:
                flush_pending_run()
                s = serialize(ch, lname)
                if s:
                    rendered_children.append(s)
        flush_pending_run()

        attrs: list[str] = []
        for k, v in sorted(el.attrib.items()):
            if k.startswith(m_prefix):
                attrs.append(f"{_local_name(k)}={v}")
        attr_str = f"[{','.join(attrs)}]" if attrs else ""
        text_part = el.text if (el.tag == m_t and el.text) else ""
        inner = text_part + "".join(rendered_children)

        if lname in OMML_PRUNABLE_PR_TAGS and not attrs and not inner:
            return ""
        return f"<{lname}{attr_str}>{inner}</{lname}>"

    return serialize(omath_el)


def canonicalize_chart_data(
    zf: zipfile.ZipFile,
    parsed_parts: dict[str, ET.Element],
    chart_part_path: str,
    ns: OoxmlNs,
) -> tuple[str, list[str]]:
    """Build deterministic fingerprint of chart XML series data + embedded Excel workbook hashes."""
    broken: list[str] = []
    chart_root = parsed_parts.get(chart_part_path)
    if chart_root is None:
        return "", [f"{chart_part_path}: chart XML missing or unparseable"]

    # Extract chart title, series formulas, and cached values (independent of visual styling)
    series_sigs: list[str] = []
    title_texts = [t.text for t in chart_root.iter(ns.a("t")) if t.text]
    for ser in chart_root.iter(ns.c("ser")):
        ser_parts: list[str] = []
        for slot in ("tx", "cat", "val", "xVal", "yVal", "bubbleSize"):
            slot_el = ser.find(ns.c(slot))
            if slot_el is None:
                continue
            formulas = [(f.text or "").strip() for f in slot_el.iter(ns.c("f"))]
            pts = []
            for pt in slot_el.iter(ns.c("pt")):
                idx = pt.attrib.get("idx", "")
                v_el = pt.find(ns.c("v"))
                pts.append(f"{idx}={v_el.text if v_el is not None else ''}")
            v_direct = [v.text or "" for v in slot_el.findall(ns.c("v"))]
            ser_parts.append(f"{slot}:f={formulas}:pts={pts}:v={v_direct}")
        series_sigs.append("|".join(ser_parts))

    # Also verify any embedded Excel workbook linked from chart's .rels
    chart_rels = parse_part_rels(parsed_parts, chart_part_path)
    zip_names = set(zf.namelist())
    wb_hashes: list[str] = []
    for rid, info in sorted(chart_rels.items()):
        if info["mode"] == "External":
            continue
        target = info["target"]
        rtype_low = info["type"].lower()
        if target.endswith((".xlsx", ".xls", ".xlsm", ".xlsb")) or "package" in rtype_low or "oleobject" in rtype_low:
            if target not in zip_names:
                broken.append(f"{chart_part_path}: embedded workbook rId='{rid}' target '{target}' missing from archive")
            elif zf.getinfo(target).file_size <= 0:
                broken.append(f"{chart_part_path}: embedded workbook rId='{rid}' target '{target}' is 0 bytes")
            else:
                wb_hashes.append(hashlib.sha256(zf.read(target)).hexdigest())

    payload = json.dumps(
        {"titles": title_texts, "series": series_sigs, "workbooks": sorted(wb_hashes)},
        ensure_ascii=False,
        sort_keys=True,
    )
    return hashlib.sha256(payload.encode("utf-8")).hexdigest(), broken


def parse_part_rels(parsed_parts: dict[str, ET.Element], part_path: str) -> dict[str, dict[str, str]]:
    if not part_path:
        rels_path = "_rels/.rels"
        part_dir = ""
    else:
        part_dir = posixpath.dirname(part_path)
        part_base = posixpath.basename(part_path)
        rels_path = f"{part_dir}/_rels/{part_base}.rels" if part_dir else f"_rels/{part_base}.rels"
    rels_root = parsed_parts.get(rels_path)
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


def resolve_package_main_document(zf: zipfile.ZipFile, parsed_parts: dict[str, ET.Element]) -> tuple[str | None, list[str]]:
    """Resolve main document path strictly via _rels/.rels officeDocument relationship (never hardcoded)."""
    pkg_errors: list[str] = []
    zip_names = set(zf.namelist())
    if "[Content_Types].xml" not in zip_names or "[Content_Types].xml" not in parsed_parts:
        pkg_errors.append("Missing or unparseable [Content_Types].xml")
    if "_rels/.rels" not in zip_names or "_rels/.rels" not in parsed_parts:
        pkg_errors.append("Missing or unparseable package _rels/.rels")
        return None, pkg_errors

    root_rels = parse_part_rels(parsed_parts, "")
    office_targets = [
        info["target"]
        for info in root_rels.values()
        if info["mode"] != "External" and info["type"] in OFFICE_DOC_REL_TYPES
    ]
    if not office_targets:
        pkg_errors.append("Missing officeDocument relationship in _rels/.rels (package cannot be opened by Word/python-docx)")
        return None, pkg_errors

    main_path = office_targets[0]
    if main_path not in zip_names or main_path not in parsed_parts:
        pkg_errors.append(f"officeDocument target '{main_path}' missing or unparseable in archive")
        return None, pkg_errors
    return main_path, pkg_errors


def find_rel_target_by_suffix(rels: dict[str, dict[str, str]], type_suffix: str, fallback: str, parsed_parts: dict[str, ET.Element]) -> str | None:
    for info in rels.values():
        if info["mode"] != "External" and info["type"].endswith(type_suffix):
            if info["target"] in parsed_parts:
                return info["target"]
    return fallback if fallback in parsed_parts else None


def extract_part_integrity(
    zf: zipfile.ZipFile,
    parsed_parts: dict[str, ET.Element],
    part_path: str,
    part_role: str,
    root: ET.Element,
    ns: OoxmlNs,
    *,
    styles_meta: dict[str, Any] | None = None,
    numbering_defs: dict[str, dict[str, tuple[str, str, str]]] | None = None,
) -> dict[str, Any]:
    """Single-pass ordered extraction of prose, hidden text, symbols, positioned media/charts/OMML,
    bookmarks, comments, footnotes/endnotes refs, XREFs, SEQ IDs, citations, hyperlinks, and vertAlign."""
    rels = parse_part_rels(parsed_parts, part_path)
    zip_names = set(zf.namelist())
    smeta = styles_meta or {"vert_align": {}, "hidden": {}, "fonts": {}, "numbering": {}, "doc_defaults": (None, None)}
    sva = smeta["vert_align"]
    shid = smeta["hidden"]
    snum = smeta["numbering"]
    num_defs = numbering_defs or {}
    hash_cache: dict[str, str] = {}

    def get_target_sha256(target: str) -> str:
        if target not in hash_cache:
            hash_cache[target] = hashlib.sha256(zf.read(target)).hexdigest()
        return hash_cache[target]

    broken_media_refs: list[str] = []
    referenced_media_targets: set[str] = set()
    valid_image_refs = 0
    valid_chart_refs = 0
    valid_ole_refs = 0
    drawings_and_picts = 0
    ole_wrappers = 0
    omath_chars = 0

    def resolve_media_target(kind: str, rid: str | None, compute_hash: bool) -> str | None:
        if not rid:
            broken_media_refs.append(f"{part_path}: {kind} missing relationship ID")
            return None
        info = rels.get(rid)
        if info is None:
            broken_media_refs.append(f"{part_path}: {kind} rId='{rid}' not found in .rels")
            return None
        if info["mode"] == "External":
            return f"EXTERNAL:{info['target']}" if compute_hash else "EXTERNAL"
        target = info["target"]
        if target not in zip_names:
            broken_media_refs.append(f"{part_path}: {kind} rId='{rid}' target '{target}' missing from archive")
            return None
        if zf.getinfo(target).file_size <= 0:
            broken_media_refs.append(f"{part_path}: {kind} rId='{rid}' target '{target}' is 0 bytes")
            return None
        referenced_media_targets.add(target)
        return get_target_sha256(target) if compute_hash else target

    para_records: list[dict[str, Any]] = []
    non_field_paragraphs: list[str] = []
    full_chunks: list[str] = []

    author_fields: collections.Counter[str] = collections.Counter()
    auto_generated_fields: collections.Counter[str] = collections.Counter()
    author_citation_payloads: list[str] = []
    author_hyperlinks = 0
    auto_generated_hyperlinks = 0
    author_anchor_targets: list[str] = []
    broken_hyperlink_refs: list[str] = []
    stray_field_chars = 0

    # Revision counts inside this part
    tracked_ins = 0
    tracked_del = 0
    tracked_moves = 0
    tracked_prop_changes = 0
    deleted_texts: list[str] = []
    inserted_texts: list[str] = []

    # Bookmarks & comment ranges (paired validation!)
    all_bm_starts: dict[str, str] = {}
    goback_bm_ids: set[str] = set()
    active_bookmarks: dict[str, dict[str, Any]] = {}
    closed_bookmarks: list[dict[str, Any]] = []
    stray_bookmark_ends: list[str] = []

    active_comments: dict[str, dict[str, Any]] = {}
    closed_comments: list[dict[str, Any]] = []
    comment_ref_ids: list[str] = []
    stray_comment_ends: list[str] = []

    # Complex field stack: [phase, instr_chunks, field_kind, is_auto_container, started_in_auto, p_idx, raw_off]
    stack: list[list[Any]] = []
    simple_field_depth = 0
    para_stack: list[dict[str, Any]] = []

    w_del = ns.w("del")
    w_del_text = ns.w("delText")
    w_ins = ns.w("ins")
    w_move_from = ns.w("moveFrom")
    w_move_to = ns.w("moveTo")
    prop_rev_set = {ns.w(t) for t in PROP_REVISION_TAGS}
    w_p = ns.w("p")
    w_ppr = ns.w("pPr")
    w_pstyle = ns.w("pStyle")
    w_numpr = ns.w("numPr")
    w_numid = ns.w("numId")
    w_ilvl = ns.w("ilvl")
    w_r = ns.w("r")
    w_rpr = ns.w("rPr")
    w_rstyle = ns.w("rStyle")
    w_vert = ns.w("vertAlign")
    w_vanish = ns.w("vanish")
    w_webhid = ns.w("webHidden")
    w_sym = ns.w("sym")
    w_bookmark_start = ns.w("bookmarkStart")
    w_bookmark_end = ns.w("bookmarkEnd")
    w_comment_start = ns.w("commentRangeStart")
    w_comment_end = ns.w("commentRangeEnd")
    w_comment_ref = ns.w("commentReference")
    w_fn_ref = ns.w("footnoteReference")
    w_en_ref = ns.w("endnoteReference")
    w_hyperlink = ns.w("hyperlink")
    w_fld_simple = ns.w("fldSimple")
    w_fld_char = ns.w("fldChar")
    w_instr = ns.w("instrText")
    w_t = ns.w("t")
    w_tab = ns.w("tab")
    w_br = ns.w("br")
    w_cr = ns.w("cr")
    w_drawing = ns.w("drawing")
    w_pict = ns.w("pict")
    w_object = ns.w("object")
    a_blip = ns.a("blip")
    v_imagedata = ns.v("imagedata")
    c_chart = ns.c("chart")
    o_ole = ns.o("OLEObject")
    m_omath = ns.m("oMath")
    m_t = ns.m("t")
    xml_space_attr = "{http://www.w3.org/XML/1998/namespace}space"

    def in_auto_result() -> bool:
        return any(entry[0] == "result" and entry[3] for entry in stack)

    def in_non_hyperlink_field() -> bool:
        if simple_field_depth > 0:
            return True
        return any(not (entry[0] == "result" and entry[2] == "HYPERLINK" and not entry[4]) for entry in stack)

    def append_to_open_ranges(token: str) -> None:
        for bm in active_bookmarks.values():
            bm["chunks"].append(token)
        for cm in active_comments.values():
            cm["chunks"].append(token)

    def current_para_pos() -> tuple[int, int]:
        if para_stack:
            return para_stack[-1]["idx"], para_stack[-1]["raw_len"]
        return -1, 0

    def add_event_to_para(para_idx: int, raw_offset: int, ev_kind: str, payload: Any) -> None:
        if 0 <= para_idx < len(para_records):
            para_records[para_idx]["events"].append((raw_offset, ev_kind, payload))

    def effective_run_props(r_el: ET.Element, p_style_id: str) -> tuple[str | None, bool]:
        rpr = r_el.find(w_rpr)
        va: str | None = None
        is_hidden = shid.get(p_style_id, False)
        if rpr is not None:
            rs_el = rpr.find(w_rstyle)
            rsid = w_attr(rs_el, "val", ns) if rs_el is not None else None
            if rsid:
                va = sva.get(rsid)
                if shid.get(rsid, False):
                    is_hidden = True
            va_el = rpr.find(w_vert)
            if va_el is not None:
                val = w_attr(va_el, "val", ns)
                va = val if val in ("superscript", "subscript") else None
            van_el = rpr.find(w_vanish)
            if van_el is not None:
                is_hidden = is_ooxml_on(van_el, ns)
            wh_el = rpr.find(w_webhid)
            if wh_el is not None and is_ooxml_on(wh_el, ns):
                is_hidden = True
        return va, is_hidden

    def record_author_hyperlink_field(instr_raw: str, p_idx: int, raw_off: int) -> None:
        nonlocal author_hyperlinks
        url, anchor = _parse_hyperlink_field_instr(instr_raw)
        author_hyperlinks += 1
        if url:
            add_event_to_para(p_idx, raw_off, "HYPERLINK", _normalize_hyperlink_url(url))
        if anchor:
            add_event_to_para(p_idx, raw_off, "HYPERLINK", f"ANCHOR:{anchor}")
            if not url:
                author_anchor_targets.append(anchor)
        if not url and not anchor:
            broken_hyperlink_refs.append(f"{part_path}: HYPERLINK field missing URL and \\l anchor: {instr_raw!r}")

    def record_author_field_semantics(kind: str, instr_raw: str, p_idx: int, raw_off: int) -> None:
        add_event_to_para(p_idx, raw_off, "FIELD_KIND", kind)
        append_to_open_ranges(f"[FIELD:{kind}]")
        if kind in XREF_FIELD_KINDS:
            bm = _extract_xref_bookmark(instr_raw)
            if bm:
                add_event_to_para(p_idx, raw_off, "XREF", (kind, bm))
        elif kind == "SEQ":
            seq_id = _extract_seq_identifier(instr_raw)
            if seq_id:
                add_event_to_para(p_idx, raw_off, "SEQ", seq_id)
        elif kind.startswith("CITATION_"):
            norm_cite = re.sub(r"\s+", " ", instr_raw.strip())
            author_citation_payloads.append(norm_cite)
            add_event_to_para(p_idx, raw_off, "CITATION", norm_cite)

    def extract_merged_positioned_spans(raw_items: list[tuple[int, str, str]], target_filter: set[str], lead_len: int, has_curr: bool) -> list[tuple[int, str, str]]:
        """Merge adjacent text chunks sharing the same label and compute normalized paragraph char offsets."""
        merged: list[tuple[int, str, str]] = []
        for off, label, txt in raw_items:
            if merged and merged[-1][1] == label:
                merged[-1] = (merged[-1][0], label, merged[-1][2] + txt)
            else:
                merged.append((off, label, txt))
        out: list[tuple[int, str, str]] = []
        for off, label, txt in merged:
            if label not in target_filter:
                continue
            stripped = txt.strip()
            if not stripped:
                continue
            ltrim = len(txt) - len(txt.lstrip())
            norm_off = max(0, (off + ltrim) - lead_len) if has_curr else 0
            out.append((norm_off, label, stripped))
        return out

    def walk(el: ET.Element, cur_va: str | None = None, cur_hid: bool = False, cur_pstyle: str = "Normal") -> None:
        nonlocal simple_field_depth, author_hyperlinks, auto_generated_hyperlinks, stray_field_chars
        nonlocal valid_image_refs, valid_chart_refs, valid_ole_refs, drawings_and_picts, ole_wrappers, omath_chars
        nonlocal tracked_ins, tracked_del, tracked_moves, tracked_prop_changes
        tag = el.tag

        if tag in prop_rev_set:
            tracked_prop_changes += 1
            return

        if tag == w_del:
            tracked_del += 1
            dtxt = "".join(dt.text or "" for dt in el.iter(w_del_text))
            if dtxt:
                deleted_texts.append(dtxt)
            return

        if tag == w_ins:
            tracked_ins += 1
            itxt = "".join(t.text or "" for t in el.iter(w_t))
            if itxt:
                inserted_texts.append(itxt)
            for ch in el:
                walk(ch, cur_va, cur_hid, cur_pstyle)
            return

        if tag in (w_move_from, w_move_to):
            tracked_moves += 1
            if tag == w_move_from:
                return
            for ch in el:
                walk(ch, cur_va, cur_hid, cur_pstyle)
            return

        if tag == w_bookmark_start:
            bm_id = w_attr(el, "id", ns)
            bm_name = w_attr(el, "name", ns)
            if bm_id is not None and bm_name == "_GoBack":
                goback_bm_ids.add(bm_id)
            elif bm_id is not None and bm_name:
                all_bm_starts[bm_id] = bm_name
                if not bm_name.startswith(("_Toc", "_Hlk")):
                    p_idx, raw_off = current_para_pos()
                    if p_idx == -1:
                        p_idx = len(para_records)
                        raw_off = 0
                    active_bookmarks[bm_id] = {
                        "id": bm_id,
                        "name": bm_name,
                        "start_para_idx": p_idx,
                        "start_raw_off": raw_off,
                        "chunks": [],
                    }
            return

        if tag == w_bookmark_end:
            bm_id = w_attr(el, "id", ns)
            if bm_id is not None:
                if bm_id in goback_bm_ids:
                    goback_bm_ids.discard(bm_id)
                elif bm_id in active_bookmarks:
                    closed_bookmarks.append(active_bookmarks.pop(bm_id))
                    all_bm_starts.pop(bm_id, None)
                elif bm_id in all_bm_starts:
                    all_bm_starts.pop(bm_id, None)
                else:
                    stray_bookmark_ends.append(bm_id)
            return

        if tag == w_comment_start:
            cid = w_attr(el, "id", ns)
            if cid is not None:
                p_idx, raw_off = current_para_pos()
                if p_idx == -1:
                    p_idx = len(para_records)
                    raw_off = 0
                active_comments[cid] = {
                    "id": cid,
                    "start_para_idx": p_idx,
                    "start_raw_off": raw_off,
                    "chunks": [],
                }
            return

        if tag == w_comment_end:
            cid = w_attr(el, "id", ns)
            if cid is not None:
                if cid in active_comments:
                    closed_comments.append(active_comments.pop(cid))
                else:
                    stray_comment_ends.append(cid)
            return

        if tag == w_comment_ref:
            cid = w_attr(el, "id", ns)
            if cid is not None:
                comment_ref_ids.append(cid)
                p_idx, raw_off = current_para_pos()
                add_event_to_para(p_idx, raw_off, "COMMENT_REF", cid)
            return

        if tag == w_fn_ref:
            fid = w_attr(el, "id", ns)
            if fid is not None:
                p_idx, raw_off = current_para_pos()
                add_event_to_para(p_idx, raw_off, "FN_REF", fid)
            return

        if tag == w_en_ref:
            eid = w_attr(el, "id", ns)
            if eid is not None:
                p_idx, raw_off = current_para_pos()
                add_event_to_para(p_idx, raw_off, "EN_REF", eid)
            return

        if tag == w_p:
            p_idx = len(para_records)
            ppr = el.find(w_ppr)
            ps_el = ppr.find(w_pstyle) if ppr is not None else None
            pstyle = w_attr(ps_el, "val", ns) or "Normal"

            # Resolve effective list numbering definition for this paragraph
            eff_nid: str | None = None
            eff_ilvl = "0"
            if ppr is not None and ppr.find(w_numpr) is not None:
                npr = ppr.find(w_numpr)
                nid_el = npr.find(w_numid) if npr is not None else None
                ilvl_el = npr.find(w_ilvl) if npr is not None else None
                eff_nid = w_attr(nid_el, "val", ns)
                eff_ilvl = w_attr(ilvl_el, "val", ns) or "0"
            else:
                eff_nid, eff_ilvl = snum.get(pstyle, (None, "0"))
            num_sig = None
            if eff_nid and eff_nid != "0" and eff_nid in num_defs:
                num_sig = num_defs[eff_nid].get(eff_ilvl)

            rec: dict[str, Any] = {
                "idx": p_idx,
                "text": "",
                "lead_len": 0,
                "events": [],
                "va_spans": [],
                "hidden_spans": [],
                "pstyle": pstyle,
                "num_sig": num_sig,
            }
            para_records.append(rec)
            frame = {"idx": p_idx, "chunks": [], "raw_len": 0, "va_items": [], "hid_items": []}
            para_stack.append(frame)
            for ch in el:
                walk(ch, None, False, pstyle)
            para_stack.pop()
            raw = "".join(frame["chunks"])
            if raw.strip():
                norm_txt, lead_len = normalize_para_leading_indent(raw)
                rec["text"] = norm_txt
                rec["lead_len"] = lead_len
                non_field_paragraphs.append(norm_txt)
            else:
                rec["text"] = ""
                rec["lead_len"] = 0
            has_curr = bool(rec["text"])
            rec["va_spans"] = extract_merged_positioned_spans(
                frame["va_items"], {"superscript", "subscript"}, rec["lead_len"], has_curr
            )
            rec["hidden_spans"] = extract_merged_positioned_spans(
                frame["hid_items"], {"hidden"}, rec["lead_len"], has_curr
            )
            return

        if tag == w_r:
            r_va, r_hid = effective_run_props(el, cur_pstyle)
            for ch in el:
                walk(ch, r_va, r_hid, cur_pstyle)
            return

        if tag == m_omath:
            p_idx, raw_off = current_para_pos()
            fp = canonicalize_omath(el, ns)
            omath_chars += sum(len((mt.text or "").strip()) for mt in el.iter(m_t))
            add_event_to_para(p_idx, raw_off, "OMATH", fp)
            append_to_open_ranges(f"[OMATH:{fp}]")
            return

        if tag in (w_drawing, w_pict):
            drawings_and_picts += 1
        elif tag == w_object:
            ole_wrappers += 1
        elif tag == a_blip:
            rid = el.attrib.get(ns.r("embed")) or el.attrib.get(ns.r("link"))
            digest = resolve_media_target("a:blip", rid, compute_hash=True)
            if digest is not None:
                valid_image_refs += 1
                p_idx, raw_off = current_para_pos()
                add_event_to_para(p_idx, raw_off, "IMAGE", digest)
                append_to_open_ranges(f"[IMG:{digest[:12]}]")
            return
        elif tag == v_imagedata:
            rid = el.attrib.get(ns.r("id")) or el.attrib.get(ns.o("relid"))
            digest = resolve_media_target("v:imagedata", rid, compute_hash=True)
            if digest is not None:
                valid_image_refs += 1
                p_idx, raw_off = current_para_pos()
                add_event_to_para(p_idx, raw_off, "IMAGE", digest)
                append_to_open_ranges(f"[IMG:{digest[:12]}]")
            return
        elif tag == c_chart:
            rid = el.attrib.get(ns.r("id"))
            chart_target = resolve_media_target("c:chart", rid, compute_hash=False)
            if chart_target is not None and chart_target != "EXTERNAL":
                valid_chart_refs += 1
                chart_fp, chart_errs = canonicalize_chart_data(zf, parsed_parts, chart_target, ns)
                broken_media_refs.extend(chart_errs)
                if chart_fp:
                    p_idx, raw_off = current_para_pos()
                    add_event_to_para(p_idx, raw_off, "CHART", chart_fp)
                    append_to_open_ranges(f"[CHART:{chart_fp[:12]}]")
            return
        elif tag == o_ole:
            rid = el.attrib.get(ns.r("id"))
            digest = resolve_media_target("o:OLEObject", rid, compute_hash=True)
            if digest is not None:
                valid_ole_refs += 1
                p_idx, raw_off = current_para_pos()
                add_event_to_para(p_idx, raw_off, "OLE", digest)
                append_to_open_ranges(f"[OLE:{digest[:12]}]")
            return

        if tag == w_hyperlink:
            if in_auto_result():
                auto_generated_hyperlinks += 1
            else:
                author_hyperlinks += 1
                p_idx, raw_off = current_para_pos()
                rid = el.attrib.get(ns.r("id"))
                anchor = w_attr(el, "anchor", ns)
                if rid:
                    info = rels.get(rid)
                    if info is None:
                        broken_hyperlink_refs.append(f"{part_path}: hyperlink rId='{rid}' not found in .rels")
                    else:
                        add_event_to_para(p_idx, raw_off, "HYPERLINK", _normalize_hyperlink_url(info["target"]))
                if anchor:
                    if not rid:
                        author_anchor_targets.append(anchor)
                    add_event_to_para(p_idx, raw_off, "HYPERLINK", f"ANCHOR:{anchor}")
                if not rid and not anchor:
                    broken_hyperlink_refs.append(f"{part_path}: author hyperlink missing both r:id and w:anchor")
            for ch in el:
                walk(ch, cur_va, cur_hid, cur_pstyle)
            return

        if tag == w_fld_simple:
            instr = (w_attr(el, "instr", ns) or "").strip()
            kind = _classify_instr(instr)
            if in_auto_result():
                auto_generated_fields[kind] += 1
                simple_field_depth += 1
                for ch in el:
                    walk(ch, cur_va, cur_hid, cur_pstyle)
                simple_field_depth -= 1
            elif kind == "HYPERLINK":
                p_idx, raw_off = current_para_pos()
                record_author_hyperlink_field(instr, p_idx, raw_off)
                for ch in el:
                    walk(ch, cur_va, cur_hid, cur_pstyle)
            else:
                author_fields[kind] += 1
                p_idx, raw_off = current_para_pos()
                record_author_field_semantics(kind, instr, p_idx, raw_off)
                simple_field_depth += 1
                for ch in el:
                    walk(ch, cur_va, cur_hid, cur_pstyle)
                simple_field_depth -= 1
            return

        if tag == w_fld_char:
            ftype = w_attr(el, "fldCharType", ns)
            if ftype == "begin":
                p_idx, raw_off = current_para_pos()
                stack.append(["instr", [], "UNKNOWN", False, in_auto_result(), p_idx, raw_off])
            elif ftype == "separate":
                if stack:
                    stack[-1][0] = "result"
                    kind = _classify_instr("".join(stack[-1][1]))
                    stack[-1][2] = kind
                    if kind in AUTO_GENERATED_FIELD_KINDS:
                        stack[-1][3] = True
                else:
                    stray_field_chars += 1
            elif ftype == "end":
                if stack:
                    _, chunks, kind, _, started_in_auto, p_idx, raw_off = stack.pop()
                    instr_joined = "".join(chunks)
                    if kind == "UNKNOWN":
                        kind = _classify_instr(instr_joined)
                    if started_in_auto:
                        auto_generated_fields[kind] += 1
                    elif kind == "HYPERLINK":
                        record_author_hyperlink_field(instr_joined, p_idx, raw_off)
                    else:
                        author_fields[kind] += 1
                        record_author_field_semantics(kind, instr_joined, p_idx, raw_off)
                else:
                    stray_field_chars += 1
            return

        if tag == w_instr and el.text:
            if stack and stack[-1][0] == "instr":
                stack[-1][1].append(el.text)
            return

        in_field = in_non_hyperlink_field()
        if tag == w_sym:
            sfont = w_attr(el, "font", ns) or ""
            schar = (w_attr(el, "char", ns) or "").upper()
            sym_tok = f"\uFFFC[SYM:{sfont}:{schar}]"
            full_chunks.append(sym_tok)
            if not in_field and para_stack:
                off = para_stack[-1]["raw_len"]
                para_stack[-1]["chunks"].append(sym_tok)
                para_stack[-1]["raw_len"] += len(sym_tok)
                para_stack[-1]["va_items"].append((off, cur_va or "baseline", sym_tok))
                para_stack[-1]["hid_items"].append((off, "hidden" if cur_hid else "visible", sym_tok))
                append_to_open_ranges(sym_tok)
            return

        if tag == w_t and el.text:
            t_val = (
                el.text
                if el.attrib.get(xml_space_attr) == "preserve"
                else el.text.strip(" \t\r\n")
            )
            if t_val:
                full_chunks.append(t_val)
                if not in_field and para_stack:
                    off = para_stack[-1]["raw_len"]
                    para_stack[-1]["chunks"].append(t_val)
                    para_stack[-1]["raw_len"] += len(t_val)
                    para_stack[-1]["va_items"].append((off, cur_va or "baseline", t_val))
                    para_stack[-1]["hid_items"].append((off, "hidden" if cur_hid else "visible", t_val))
                    append_to_open_ranges(t_val)
            return
        if tag == w_tab:
            full_chunks.append("\t")
            if not in_field and para_stack:
                off = para_stack[-1]["raw_len"]
                para_stack[-1]["chunks"].append("\t")
                para_stack[-1]["raw_len"] += 1
                para_stack[-1]["va_items"].append((off, "baseline", "\t"))
                para_stack[-1]["hid_items"].append((off, "visible", "\t"))
                append_to_open_ranges("\t")
            return
        if tag in (w_br, w_cr):
            full_chunks.append("\n")
            if not in_field and para_stack:
                off = para_stack[-1]["raw_len"]
                para_stack[-1]["chunks"].append("\n")
                para_stack[-1]["raw_len"] += 1
                para_stack[-1]["va_items"].append((off, "baseline", "\n"))
                para_stack[-1]["hid_items"].append((off, "visible", "\n"))
                append_to_open_ranges("\n")
            return

        for ch in el:
            walk(ch, cur_va, cur_hid, cur_pstyle)

    walk(root)

    # Unclosed bookmarks & comments are structural OOXML defects (do NOT silently treat as closed!)
    unclosed_bookmarks = [f"{bm_name}(id={bm_id})" for bm_id, bm_name in all_bm_starts.items()]
    unclosed_comments = [f"commentRangeStart(id={cid})" for cid in active_comments]

    n_rec = len(para_records)
    prev_non_empty = [""] * n_rec
    next_non_empty = [""] * n_rec
    last_txt = ""
    for i in range(n_rec):
        prev_non_empty[i] = last_txt
        if para_records[i]["text"]:
            last_txt = para_records[i]["text"]
    next_txt = ""
    for i in range(n_rec - 1, -1, -1):
        next_non_empty[i] = next_txt
        if para_records[i]["text"]:
            next_txt = para_records[i]["text"]

    bookmark_bindings: dict[str, tuple[str, str, int]] = {}
    for bm in closed_bookmarks:
        raw_marked = "".join(bm["chunks"])
        marked_norm = normalize_para_leading_indent(raw_marked)[0].strip()
        p_idx = bm["start_para_idx"]
        if 0 <= p_idx < n_rec:
            rec = para_records[p_idx]
            anchor_txt = rec["text"] if rec["text"] else next_non_empty[p_idx]
            norm_off = max(0, bm["start_raw_off"] - rec["lead_len"]) if rec["text"] else 0
        else:
            anchor_txt = ""
            norm_off = 0
        bookmark_bindings[bm["name"]] = (marked_norm, anchor_txt, norm_off)

    comment_range_bindings: dict[str, tuple[str, str, int]] = {}
    for cm in closed_comments:
        raw_marked = "".join(cm["chunks"])
        marked_norm = normalize_para_leading_indent(raw_marked)[0].strip()
        p_idx = cm["start_para_idx"]
        if 0 <= p_idx < n_rec:
            rec = para_records[p_idx]
            anchor_txt = rec["text"] if rec["text"] else next_non_empty[p_idx]
            norm_off = max(0, cm["start_raw_off"] - rec["lead_len"]) if rec["text"] else 0
        else:
            anchor_txt = ""
            norm_off = 0
        comment_range_bindings[cm["id"]] = (marked_norm, anchor_txt, norm_off)

    anchored_images: list[tuple[str, str, str, int, str, str]] = []
    anchored_charts: list[tuple[str, str, str, int, str, str]] = []
    anchored_oles: list[tuple[str, str, str, int, str, str]] = []
    anchored_omaths: list[tuple[str, str, str, int, str, str]] = []
    anchored_xrefs: list[tuple[str, str, int, str, str]] = []
    anchored_seqs: list[tuple[str, str, int, str]] = []
    anchored_citations: list[tuple[str, str, int, str]] = []
    anchored_hyperlinks: list[tuple[str, str, int, str]] = []
    anchored_field_kinds: list[tuple[str, str, int, str]] = []
    anchored_fn_refs: list[tuple[str, str, int, str]] = []
    anchored_en_refs: list[tuple[str, str, int, str]] = []
    anchored_vert_aligns: list[tuple[str, str, int, str, str]] = []
    anchored_hidden_spans: list[tuple[str, str, int, str]] = []
    numbered_para_sigs: list[tuple[str, str, tuple[str, str, str]]] = []
    used_pstyles: collections.Counter[str] = collections.Counter()

    image_hashes: list[str] = []
    chart_fingerprints: list[str] = []
    ole_hashes: list[str] = []
    omath_fingerprints: list[str] = []
    xref_targets: list[tuple[str, str]] = []
    hyperlink_targets: list[str] = []
    vert_align_spans: list[tuple[str, str]] = []
    hidden_char_count = 0

    for i, rec in enumerate(para_records):
        curr = rec["text"]
        lead = rec["lead_len"]
        prev_p = prev_non_empty[i]
        next_p = next_non_empty[i]
        if curr:
            used_pstyles[rec["pstyle"]] += 1
            if rec["num_sig"] is not None:
                numbered_para_sigs.append((part_role, curr, rec["num_sig"]))
        for norm_off, va_kind, txt in rec["va_spans"]:
            vert_align_spans.append((va_kind, txt))
            anchored_vert_aligns.append((part_role, curr, norm_off, va_kind, txt))
        for norm_off, _, txt in rec["hidden_spans"]:
            hidden_char_count += len(txt)
            anchored_hidden_spans.append((part_role, curr, norm_off, txt))
        for raw_off, ev_kind, payload in rec["events"]:
            norm_off = max(0, raw_off - lead) if curr else 0
            if ev_kind == "IMAGE":
                image_hashes.append(payload)
                anchored_images.append((part_role, prev_p, curr, norm_off, next_p, payload))
            elif ev_kind == "CHART":
                chart_fingerprints.append(payload)
                anchored_charts.append((part_role, prev_p, curr, norm_off, next_p, payload))
            elif ev_kind == "OLE":
                ole_hashes.append(payload)
                anchored_oles.append((part_role, prev_p, curr, norm_off, next_p, payload))
            elif ev_kind == "OMATH":
                omath_fingerprints.append(payload)
                anchored_omaths.append((part_role, prev_p, curr, norm_off, next_p, payload))
            elif ev_kind == "XREF":
                xref_targets.append(payload)
                anchored_xrefs.append((part_role, curr, norm_off, payload[0], payload[1]))
            elif ev_kind == "SEQ":
                anchored_seqs.append((part_role, curr, norm_off, payload))
            elif ev_kind == "CITATION":
                anchored_citations.append((part_role, curr, norm_off, payload))
            elif ev_kind == "HYPERLINK":
                hyperlink_targets.append(payload)
                anchored_hyperlinks.append((part_role, curr, norm_off, payload))
            elif ev_kind == "FIELD_KIND":
                anchored_field_kinds.append((part_role, curr, norm_off, payload))
            elif ev_kind == "FN_REF":
                anchored_fn_refs.append((part_role, curr, norm_off, payload))
            elif ev_kind == "EN_REF":
                anchored_en_refs.append((part_role, curr, norm_off, payload))

    return {
        "non_field_paragraphs": non_field_paragraphs,
        "non_field_char_count": len("\n".join(non_field_paragraphs)),
        "full_char_count": len("".join(full_chunks)),
        "vert_align_spans": vert_align_spans,
        "anchored_vert_aligns": anchored_vert_aligns,
        "anchored_hidden_spans": anchored_hidden_spans,
        "hidden_char_count": hidden_char_count,
        "numbered_para_sigs": numbered_para_sigs,
        "used_pstyles": used_pstyles,
        "author_fields": author_fields,
        "auto_generated_fields": auto_generated_fields,
        "author_xref_targets": xref_targets,
        "author_citation_payloads": author_citation_payloads,
        "author_hyperlinks": author_hyperlinks,
        "auto_generated_hyperlinks": auto_generated_hyperlinks,
        "author_hyperlink_targets": hyperlink_targets,
        "author_anchor_targets": author_anchor_targets,
        "broken_hyperlink_refs": broken_hyperlink_refs,
        "broken_media_refs": broken_media_refs,
        "referenced_media_targets": referenced_media_targets,
        "valid_image_refs": valid_image_refs,
        "valid_chart_refs": valid_chart_refs,
        "valid_ole_refs": valid_ole_refs,
        "drawings_and_picts": drawings_and_picts,
        "ole_wrappers": ole_wrappers,
        "omath_chars": omath_chars,
        "image_ref_hashes": image_hashes,
        "chart_fingerprints": chart_fingerprints,
        "ole_ref_hashes": ole_hashes,
        "omath_fingerprints": omath_fingerprints,
        "anchored_images": anchored_images,
        "anchored_charts": anchored_charts,
        "anchored_oles": anchored_oles,
        "anchored_omaths": anchored_omaths,
        "anchored_xrefs": anchored_xrefs,
        "anchored_seqs": anchored_seqs,
        "anchored_citations": anchored_citations,
        "anchored_hyperlinks": anchored_hyperlinks,
        "anchored_field_kinds": anchored_field_kinds,
        "anchored_fn_refs": anchored_fn_refs,
        "anchored_en_refs": anchored_en_refs,
        "bookmark_bindings": bookmark_bindings,
        "unclosed_bookmarks": unclosed_bookmarks,
        "stray_bookmark_ends": stray_bookmark_ends,
        "comment_range_bindings": comment_range_bindings,
        "comment_ref_ids": comment_ref_ids,
        "unclosed_comments": unclosed_comments,
        "stray_comment_ends": stray_comment_ends,
        "tracked_ins": tracked_ins,
        "tracked_del": tracked_del,
        "tracked_moves": tracked_moves,
        "tracked_prop_changes": tracked_prop_changes,
        "deleted_texts": deleted_texts,
        "inserted_texts": inserted_texts,
        "unclosed_fields": len(stack),
        "stray_field_chars": stray_field_chars,
    }


def extract_table_cell_matrix(doc_root: ET.Element, ns: OoxmlNs) -> list[list[list[tuple[int, int, str]]]]:
    """Extract exact (table -> row -> [(grid_col, grid_span, normalized_non_field_cell_text)]) for every table."""
    w_tbl = ns.w("tbl")
    w_tr = ns.w("tr")
    w_trpr = ns.w("trPr")
    w_gb = ns.w("gridBefore")
    w_tc = ns.w("tc")
    w_tcpr = ns.w("tcPr")
    w_gs = ns.w("gridSpan")
    w_p = ns.w("p")
    w_t = ns.w("t")
    w_tab = ns.w("tab")
    w_br = ns.w("br")
    w_cr = ns.w("cr")
    w_sym = ns.w("sym")
    w_del = ns.w("del")
    w_move_from = ns.w("moveFrom")
    w_fld_simple = ns.w("fldSimple")
    w_fld_char = ns.w("fldChar")
    w_instr = ns.w("instrText")
    xml_space_attr = "{http://www.w3.org/XML/1998/namespace}space"

    def cell_text(tc: ET.Element) -> str:
        # Only direct paragraphs of this cell (avoid duplicating nested table paragraphs)
        para_txts: list[str] = []
        for p in tc.findall(w_p):
            chunks: list[str] = []
            fld_stack: list[list[Any]] = []
            simple_depth = 0

            def in_non_hl_field() -> bool:
                if simple_depth > 0:
                    return True
                return any(not (entry[0] == "result" and entry[2] == "HYPERLINK") for entry in fld_stack)

            def walk_p(el: ET.Element) -> None:
                nonlocal simple_depth
                tag = el.tag
                if tag in (w_del, w_move_from):
                    return
                if tag == w_fld_simple:
                    kind = _classify_instr((w_attr(el, "instr", ns) or "").strip())
                    if kind == "HYPERLINK":
                        for c in el:
                            walk_p(c)
                    else:
                        simple_depth += 1
                        for c in el:
                            walk_p(c)
                        simple_depth -= 1
                    return
                if tag == w_fld_char:
                    ftype = w_attr(el, "fldCharType", ns)
                    if ftype == "begin":
                        fld_stack.append(["instr", [], "UNKNOWN"])
                    elif ftype == "separate" and fld_stack:
                        fld_stack[-1][0] = "result"
                        fld_stack[-1][2] = _classify_instr("".join(fld_stack[-1][1]))
                    elif ftype == "end" and fld_stack:
                        fld_stack.pop()
                    return
                if tag == w_instr and el.text:
                    if fld_stack and fld_stack[-1][0] == "instr":
                        fld_stack[-1][1].append(el.text)
                    return
                if not in_non_hl_field():
                    if tag == w_t and el.text:
                        tv = el.text if el.attrib.get(xml_space_attr) == "preserve" else el.text.strip(" \t\r\n")
                        if tv:
                            chunks.append(tv)
                        return
                    if tag == w_sym:
                        chunks.append(f"[SYM:{w_attr(el, 'font', ns) or ''}:{(w_attr(el, 'char', ns) or '').upper()}]")
                        return
                    if tag == w_tab:
                        chunks.append("\t")
                        return
                    if tag in (w_br, w_cr):
                        chunks.append("\n")
                        return
                for c in el:
                    walk_p(c)

            walk_p(p)
            raw = "".join(chunks)
            if raw.strip():
                para_txts.append(normalize_para_leading_indent(raw)[0])
        return "\n".join(para_txts)

    matrix: list[list[list[tuple[int, int, str]]]] = []
    for tbl in doc_root.iter(w_tbl):
        tbl_rows: list[list[tuple[int, int, str]]] = []
        for tr in tbl.findall(w_tr):
            trpr = tr.find(w_trpr)
            col = 0
            if trpr is not None:
                gb = trpr.find(w_gb)
                if gb is not None and w_attr(gb, "val", ns):
                    try:
                        col = max(0, int(w_attr(gb, "val", ns) or "0"))
                    except ValueError:
                        col = 0
            row_cells: list[tuple[int, int, str]] = []
            for tc in tr.findall(w_tc):
                span = 1
                tcpr = tc.find(w_tcpr)
                if tcpr is not None:
                    gs = tcpr.find(w_gs)
                    if gs is not None and w_attr(gs, "val", ns):
                        try:
                            span = max(1, int(w_attr(gs, "val", ns) or "1"))
                        except ValueError:
                            span = 1
                row_cells.append((col, span, cell_text(tc)))
                col += span
            tbl_rows.append(row_cells)
        matrix.append(tbl_rows)
    return matrix


def extract_notes_map(
    zf: zipfile.ZipFile,
    parsed_parts: dict[str, ET.Element],
    notes_root: ET.Element | None,
    tag_local: str,
    part_path: str,
    styles_meta: dict[str, Any],
    numbering_defs: dict[str, dict[str, tuple[str, str, str]]],
    ns: OoxmlNs,
) -> dict[str, dict[str, Any]]:
    if notes_root is None:
        return {}
    notes: dict[str, dict[str, Any]] = {}
    for note in notes_root.findall(ns.w(tag_local)):
        ntype = w_attr(note, "type", ns)
        if ntype in ("separator", "continuationSeparator", "continuationNotice"):
            continue
        nid = w_attr(note, "id", ns)
        if nid is None or (nid in ("-1", "0") and ntype is not None):
            continue
        notes[nid] = extract_part_integrity(
            zf, parsed_parts, part_path, tag_local, note, ns,
            styles_meta=styles_meta, numbering_defs=numbering_defs,
        )
    return notes


def snapshot_docx(path: Path) -> dict[str, Any]:
    if not path.exists():
        raise FileNotFoundError(f"File not found: {path}")
    if not zipfile.is_zipfile(path):
        raise ValueError(f"Not a valid ZIP/.docx file: {path}")

    xml_errors: list[str] = []
    with zipfile.ZipFile(path, "r") as zf:
        parsed_parts: dict[str, ET.Element] = {}
        for name in zf.namelist():
            if name.endswith(".xml") or name.endswith(".rels"):
                try:
                    parsed_parts[name] = ET.fromstring(zf.read(name))
                except ET.ParseError as exc:
                    xml_errors.append(f"{name}: {exc}")

        main_doc_path, package_errors = resolve_package_main_document(zf, parsed_parts)
        if main_doc_path is None:
            # Return structured failure snapshot so compare() emits a clear FAIL instead of crashing
            return {
                "file": str(path.resolve()),
                "ooxml_conformance": "invalid",
                "package_errors": package_errors,
                "xml_errors": xml_errors,
                "invalid_package": True,
                "invariants": {},
                "metrics": {},
            }

        doc_root = parsed_parts[main_doc_path]
        ns = detect_ooxml_ns(doc_root)
        body = doc_root.find(ns.w("body"))
        if body is None:
            raise ValueError(f"Missing w:body in {main_doc_path}")

        doc_rels = parse_part_rels(parsed_parts, main_doc_path)
        styles_path = find_rel_target_by_suffix(doc_rels, "/styles", "word/styles.xml", parsed_parts)
        settings_path = find_rel_target_by_suffix(doc_rels, "/settings", "word/settings.xml", parsed_parts)
        numbering_path = find_rel_target_by_suffix(doc_rels, "/numbering", "word/numbering.xml", parsed_parts)
        footnotes_path = find_rel_target_by_suffix(doc_rels, "/footnotes", "word/footnotes.xml", parsed_parts)
        endnotes_path = find_rel_target_by_suffix(doc_rels, "/endnotes", "word/endnotes.xml", parsed_parts)
        comments_path = find_rel_target_by_suffix(doc_rels, "/comments", "word/comments.xml", parsed_parts)

        styles_meta = parse_styles_metadata(parsed_parts.get(styles_path) if styles_path else None, ns)
        numbering_defs = parse_numbering_defs(parsed_parts.get(numbering_path) if numbering_path else None, ns)
        settings_root = parsed_parts.get(settings_path) if settings_path else None
        track_revisions_enabled = (
            is_ooxml_on(settings_root.find(ns.w("trackRevisions")), ns) if settings_root is not None else False
        )

        body_audit = extract_part_integrity(
            zf, parsed_parts, main_doc_path, "body", doc_root, ns,
            styles_meta=styles_meta, numbering_defs=numbering_defs,
        )

        author_fields: collections.Counter[str] = collections.Counter(body_audit["author_fields"])
        all_vert_align_spans = list(body_audit["vert_align_spans"])
        anchored_vert_aligns = list(body_audit["anchored_vert_aligns"])
        anchored_hidden_spans = list(body_audit["anchored_hidden_spans"])
        hidden_char_count = body_audit["hidden_char_count"]
        numbered_para_sigs = list(body_audit["numbered_para_sigs"])
        used_pstyles = collections.Counter(body_audit["used_pstyles"])

        all_hyperlink_targets = list(body_audit["author_hyperlink_targets"])
        all_anchor_targets = list(body_audit["author_anchor_targets"])
        all_xref_targets = list(body_audit["author_xref_targets"])
        all_citation_payloads = list(body_audit["author_citation_payloads"])
        broken_hyperlink_refs = list(body_audit["broken_hyperlink_refs"])
        broken_media_refs = list(body_audit["broken_media_refs"])
        referenced_media_targets = set(body_audit["referenced_media_targets"])

        valid_image_refs = body_audit["valid_image_refs"]
        valid_chart_refs = body_audit["valid_chart_refs"]
        valid_ole_refs = body_audit["valid_ole_refs"]
        drawings_and_picts = body_audit["drawings_and_picts"]
        ole_wrappers = body_audit["ole_wrappers"]
        omath_chars = body_audit["omath_chars"]
        image_ref_hashes = list(body_audit["image_ref_hashes"])
        chart_fingerprints = list(body_audit["chart_fingerprints"])
        ole_ref_hashes = list(body_audit["ole_ref_hashes"])
        omath_fingerprints = list(body_audit["omath_fingerprints"])

        anchored_images = list(body_audit["anchored_images"])
        anchored_charts = list(body_audit["anchored_charts"])
        anchored_oles = list(body_audit["anchored_oles"])
        anchored_omaths = list(body_audit["anchored_omaths"])
        anchored_xrefs = list(body_audit["anchored_xrefs"])
        anchored_seqs = list(body_audit["anchored_seqs"])
        anchored_citations = list(body_audit["anchored_citations"])
        anchored_hyperlinks = list(body_audit["anchored_hyperlinks"])

        total_unclosed_fields = body_audit["unclosed_fields"]
        total_stray_field_chars = body_audit["stray_field_chars"]
        total_author_hyperlinks = body_audit["author_hyperlinks"]
        unclosed_bookmarks = list(body_audit["unclosed_bookmarks"])
        stray_bookmark_ends = list(body_audit["stray_bookmark_ends"])
        unclosed_comments = list(body_audit["unclosed_comments"])
        stray_comment_ends = list(body_audit["stray_comment_ends"])

        tracked_ins = body_audit["tracked_ins"]
        tracked_del = body_audit["tracked_del"]
        tracked_moves = body_audit["tracked_moves"]
        tracked_prop_changes = body_audit["tracked_prop_changes"]
        deleted_texts = list(body_audit["deleted_texts"])
        inserted_texts = list(body_audit["inserted_texts"])

        def merge_part_audit(aud: dict[str, Any], include_author_fields: bool = True) -> None:
            nonlocal valid_image_refs, valid_chart_refs, valid_ole_refs, drawings_and_picts
            nonlocal ole_wrappers, omath_chars, total_unclosed_fields, total_stray_field_chars, total_author_hyperlinks
            nonlocal hidden_char_count, tracked_ins, tracked_del, tracked_moves, tracked_prop_changes
            if include_author_fields:
                author_fields.update(aud["author_fields"])
            all_vert_align_spans.extend(aud["vert_align_spans"])
            anchored_vert_aligns.extend(aud["anchored_vert_aligns"])
            anchored_hidden_spans.extend(aud["anchored_hidden_spans"])
            hidden_char_count += aud["hidden_char_count"]
            numbered_para_sigs.extend(aud["numbered_para_sigs"])
            used_pstyles.update(aud["used_pstyles"])
            all_hyperlink_targets.extend(aud["author_hyperlink_targets"])
            all_anchor_targets.extend(aud["author_anchor_targets"])
            all_xref_targets.extend(aud["author_xref_targets"])
            all_citation_payloads.extend(aud["author_citation_payloads"])
            broken_hyperlink_refs.extend(aud["broken_hyperlink_refs"])
            broken_media_refs.extend(aud["broken_media_refs"])
            referenced_media_targets.update(aud["referenced_media_targets"])
            valid_image_refs += aud["valid_image_refs"]
            valid_chart_refs += aud["valid_chart_refs"]
            valid_ole_refs += aud["valid_ole_refs"]
            drawings_and_picts += aud["drawings_and_picts"]
            ole_wrappers += aud["ole_wrappers"]
            omath_chars += aud["omath_chars"]
            image_ref_hashes.extend(aud["image_ref_hashes"])
            chart_fingerprints.extend(aud["chart_fingerprints"])
            ole_ref_hashes.extend(aud["ole_ref_hashes"])
            omath_fingerprints.extend(aud["omath_fingerprints"])
            anchored_images.extend(aud["anchored_images"])
            anchored_charts.extend(aud["anchored_charts"])
            anchored_oles.extend(aud["anchored_oles"])
            anchored_omaths.extend(aud["anchored_omaths"])
            anchored_xrefs.extend(aud["anchored_xrefs"])
            anchored_seqs.extend(aud["anchored_seqs"])
            anchored_citations.extend(aud["anchored_citations"])
            anchored_hyperlinks.extend(aud["anchored_hyperlinks"])
            total_unclosed_fields += aud["unclosed_fields"]
            total_stray_field_chars += aud["stray_field_chars"]
            total_author_hyperlinks += aud["author_hyperlinks"]
            unclosed_bookmarks.extend(aud["unclosed_bookmarks"])
            stray_bookmark_ends.extend(aud["stray_bookmark_ends"])
            unclosed_comments.extend(aud["unclosed_comments"])
            stray_comment_ends.extend(aud["stray_comment_ends"])
            tracked_ins += aud["tracked_ins"]
            tracked_del += aud["tracked_del"]
            tracked_moves += aud["tracked_moves"]
            tracked_prop_changes += aud["tracked_prop_changes"]
            deleted_texts.extend(aud["deleted_texts"])
            inserted_texts.extend(aud["inserted_texts"])

        # Resolve ACTIVE headers & footers PER SECTION AND PER SLOT (default/first/even)
        body_paras = body.findall(ns.w("p"))
        sect_prs: list[ET.Element] = []
        for p in body_paras:
            sp = p.find(f"{ns.w('pPr')}/{ns.w('sectPr')}")
            if sp is not None:
                sect_prs.append(sp)
        final_sp = body.find(ns.w("sectPr"))
        if final_sp is not None:
            sect_prs.append(final_sp)

        active_header_parts: list[tuple[int, str, str]] = []
        active_footer_parts: list[tuple[int, str, str]] = []
        broken_hf_refs: list[str] = []
        hf_slot_prose: dict[tuple[int, str, str], list[str]] = {}
        hf_slot_fields: dict[tuple[int, str, str], list[tuple[str, str, int, str]]] = {}
        hf_fields_counter: collections.Counter[str] = collections.Counter()
        hf_prose_count = 0
        visited_hf_parts: set[str] = set()

        for s_idx, sp in enumerate(sect_prs, start=1):
            for tag_local, role_prefix, bucket in (
                ("headerReference", "header", active_header_parts),
                ("footerReference", "footer", active_footer_parts),
            ):
                for ref_el in sp.findall(ns.w(tag_local)):
                    rid = ref_el.attrib.get(ns.r("id"))
                    hf_type = w_attr(ref_el, "type", ns) or "default"
                    if not rid or rid not in doc_rels:
                        broken_hf_refs.append(f"Section {s_idx} {tag_local}({hf_type}) rId='{rid}' missing from .rels")
                        continue
                    target = doc_rels[rid]["target"]
                    if target not in parsed_parts:
                        broken_hf_refs.append(f"Section {s_idx} {tag_local}({hf_type}) target '{target}' missing or unparseable")
                        continue
                    bucket.append((s_idx, hf_type, target))
                    slot_key = (s_idx, role_prefix, hf_type)
                    hf_aud = extract_part_integrity(
                        zf, parsed_parts, target, f"s{s_idx}:{role_prefix}:{hf_type}", parsed_parts[target], ns,
                        styles_meta=styles_meta, numbering_defs=numbering_defs,
                    )
                    # Record non-empty slot content (so Word adding empty first/even parts causes 0 false positives,
                    # while swapping first vs default footer content immediately triggers FAIL!)
                    if hf_aud["non_field_paragraphs"]:
                        hf_slot_prose[slot_key] = hf_aud["non_field_paragraphs"]
                        hf_prose_count += len(hf_aud["non_field_paragraphs"])
                    if hf_aud["anchored_field_kinds"]:
                        hf_slot_fields[slot_key] = hf_aud["anchored_field_kinds"]
                    if target not in visited_hf_parts:
                        visited_hf_parts.add(target)
                        hf_fields_counter.update(hf_aud["author_fields"])
                        merge_part_audit(hf_aud, include_author_fields=False)

        # Footnote & endnote reference positions + bodies + media/field integrity
        footnotes_map = extract_notes_map(
            zf, parsed_parts, parsed_parts.get(footnotes_path) if footnotes_path else None,
            "footnote", footnotes_path or "word/footnotes.xml", styles_meta, numbering_defs, ns,
        )
        endnotes_map = extract_notes_map(
            zf, parsed_parts, parsed_parts.get(endnotes_path) if endnotes_path else None,
            "endnote", endnotes_path or "word/endnotes.xml", styles_meta, numbering_defs, ns,
        )

        fn_ref_ids = [item[3] for item in body_audit["anchored_fn_refs"]]
        en_ref_ids = [item[3] for item in body_audit["anchored_en_refs"]]
        dangling_note_refs: list[str] = []
        anchored_fn_bindings: list[tuple[str, str, int, str]] = []
        anchored_en_bindings: list[tuple[str, str, int, str]] = []

        seen_fn: set[str] = set()
        for role, ptxt, noff, fid in body_audit["anchored_fn_refs"]:
            if fid not in footnotes_map:
                dangling_note_refs.append(f"footnoteReference id='{fid}' missing from footnotes part")
            else:
                anchored_fn_bindings.append((role, ptxt, noff, "\n".join(footnotes_map[fid]["non_field_paragraphs"])))
                if fid not in seen_fn:
                    seen_fn.add(fid)
                    merge_part_audit(footnotes_map[fid], include_author_fields=True)

        seen_en: set[str] = set()
        for role, ptxt, noff, eid in body_audit["anchored_en_refs"]:
            if eid not in endnotes_map:
                dangling_note_refs.append(f"endnoteReference id='{eid}' missing from endnotes part")
            else:
                anchored_en_bindings.append((role, ptxt, noff, "\n".join(endnotes_map[eid]["non_field_paragraphs"])))
                if eid not in seen_en:
                    seen_en.add(eid)
                    merge_part_audit(endnotes_map[eid], include_author_fields=True)

        # Comments integrity (body references + comment ranges + comments.xml text)
        comments_root = parsed_parts.get(comments_path) if comments_path else None
        comments_text_map: dict[str, str] = {}
        if comments_root is not None:
            for cm in comments_root.findall(ns.w("comment")):
                cid = w_attr(cm, "id", ns)
                if cid is not None:
                    caud = extract_part_integrity(
                        zf, parsed_parts, comments_path or "word/comments.xml", "comment", cm, ns,
                        styles_meta=styles_meta, numbering_defs=numbering_defs,
                    )
                    comments_text_map[cid] = "\n".join(caud["non_field_paragraphs"])

        dangling_comment_refs: list[str] = []
        for cid in body_audit["comment_ref_ids"]:
            if cid not in comments_text_map:
                dangling_comment_refs.append(f"commentReference id='{cid}' missing from comments part")
        for cid in body_audit["comment_range_bindings"]:
            if cid not in comments_text_map:
                dangling_comment_refs.append(f"commentRange id='{cid}' missing from comments part")
        # Build comment anchor sequence (by comment body text + anchored marked text so ID renumbering is safe)
        comment_anchors: list[tuple[str, tuple[str, str, int] | None]] = []
        for cid in body_audit["comment_ref_ids"]:
            if cid in comments_text_map:
                comment_anchors.append((comments_text_map[cid], body_audit["comment_range_bindings"].get(cid)))

        # Bookmarks & cross-reference target validation
        all_bookmarks: set[str] = {
            name
            for bm in doc_root.iter(ns.w("bookmarkStart"))
            if (name := w_attr(bm, "name", ns)) and name != "_GoBack"
        }
        protected_bookmarks: set[str] = {
            name for name in all_bookmarks
            if not name.startswith(("_Toc", "_Hlk", "_GoBack"))
        }
        dangling_xref_targets: list[str] = []
        for kind, bm in all_xref_targets:
            if bm not in all_bookmarks:
                dangling_xref_targets.append(f"{kind} target bookmark '{bm}' not found in document")
        for anchor in all_anchor_targets:
            if anchor not in all_bookmarks:
                dangling_xref_targets.append(f"hyperlink anchor bookmark '{anchor}' not found in document")

        # Body paragraph & font metrics (INCLUDE used styles' effective fonts + direct run fonts!)
        non_empty_body_paras = 0
        leading_space_paras = 0
        for p in body_paras:
            txt = "".join(t.text or "" for t in p.iter(ns.w("t")))
            if txt.strip():
                non_empty_body_paras += 1
                if txt.startswith(("  ", "\u3000")):
                    leading_space_paras += 1

        ea_fonts: collections.Counter[str] = collections.Counter()
        ascii_fonts: collections.Counter[str] = collections.Counter()
        dd_ea, dd_asc = styles_meta["doc_defaults"]
        style_font_map = styles_meta["fonts"]
        w_ppr_tag = ns.w("pPr")
        w_pstyle_tag = ns.w("pStyle")
        w_r_tag = ns.w("r")
        w_rpr_tag = ns.w("rPr")
        w_rstyle_tag = ns.w("rStyle")
        w_rfonts_tag = ns.w("rFonts")
        w_t_tag = ns.w("t")
        w_sym_tag = ns.w("sym")

        # Resolve effective (eastAsia, ascii) font per visible text-bearing run (direct -> rStyle -> pStyle -> docDefaults)
        for p in doc_root.iter(ns.w("p")):
            ppr = p.find(w_ppr_tag)
            ps_el = ppr.find(w_pstyle_tag) if ppr is not None else None
            pstyle = w_attr(ps_el, "val", ns) or "Normal"
            ps_ea, ps_asc = style_font_map.get(pstyle, (None, None))
            for r in p.iter(w_r_tag):
                has_visible_text = any((t.text or "").strip() for t in r.findall(w_t_tag)) or (r.find(w_sym_tag) is not None)
                if not has_visible_text:
                    continue
                rpr = r.find(w_rpr_tag)
                r_ea = r_asc = None
                rs_ea = rs_asc = None
                if rpr is not None:
                    rf = rpr.find(w_rfonts_tag)
                    if rf is not None:
                        r_ea = w_attr(rf, "eastAsia", ns) or w_attr(rf, "eastAsiaTheme", ns)
                        r_asc = w_attr(rf, "ascii", ns) or w_attr(rf, "hAnsi", ns) or w_attr(rf, "asciiTheme", ns)
                    rs_el = rpr.find(w_rstyle_tag)
                    rsid = w_attr(rs_el, "val", ns) if rs_el is not None else None
                    if rsid:
                        rs_ea, rs_asc = style_font_map.get(rsid, (None, None))
                eff_ea = r_ea or rs_ea or ps_ea or dd_ea
                eff_asc = r_asc or rs_asc or ps_asc or dd_asc
                if eff_ea:
                    ea_fonts[eff_ea] += 1
                if eff_asc:
                    ascii_fonts[eff_asc] += 1

        # Single-pass table / row / cell counts + exact cell matrix
        tables = list(doc_root.iter(ns.w("tbl")))
        all_rows = list(doc_root.iter(ns.w("tr")))
        all_cells = list(doc_root.iter(ns.w("tc")))
        table_cell_matrix = extract_table_cell_matrix(doc_root, ns)

        tables_with_header = 0
        for t in tables:
            t_rows = t.findall(ns.w("tr"))
            if t_rows and is_ooxml_on(t_rows[0].find(f"{ns.w('trPr')}/{ns.w('tblHeader')}"), ns):
                tables_with_header += 1

        rows_cant_split = sum(
            1 for tr in all_rows if is_ooxml_on(tr.find(f"{ns.w('trPr')}/{ns.w('cantSplit')}"), ns)
        )

        citation_count = sum(v for k, v in author_fields.items() if k.startswith("CITATION_"))

        return {
            "file": str(path.resolve()),
            "ooxml_conformance": ns.conformance,
            "invalid_package": False,
            "package_errors": package_errors,
            "xml_errors": xml_errors,
            "broken_media_refs": broken_media_refs,
            "broken_hf_refs": broken_hf_refs,
            "broken_hyperlink_refs": broken_hyperlink_refs,
            "dangling_note_refs": dangling_note_refs,
            "dangling_comment_refs": dangling_comment_refs,
            "dangling_xref_targets": dangling_xref_targets,
            "unclosed_fields": total_unclosed_fields,
            "stray_field_chars": total_stray_field_chars,
            "unclosed_bookmarks": unclosed_bookmarks,
            "stray_bookmark_ends": stray_bookmark_ends,
            "unclosed_comments": unclosed_comments,
            "stray_comment_ends": stray_comment_ends,
            "track_revisions_enabled": track_revisions_enabled,
            "invariants": {
                "sections": len(sect_prs),
                "omath_nodes": len(omath_fingerprints),
                "omath_chars": omath_chars,
                "ole_wrappers": ole_wrappers,
                "valid_ole_refs": valid_ole_refs,
                "drawings_and_picts": drawings_and_picts,
                "valid_image_refs": valid_image_refs,
                "valid_chart_refs": valid_chart_refs,
                "referenced_media_files": len(referenced_media_targets),
                "tables": len(tables),
                "table_cells": len(all_cells),
                "footnotes": len(footnotes_map),
                "footnote_references": len(fn_ref_ids),
                "endnotes": len(endnotes_map),
                "endnote_references": len(en_ref_ids),
                "active_header_refs": len(active_header_parts),
                "active_footer_refs": len(active_footer_parts),
                "header_footer_fields": sum(hf_fields_counter.values()),
                "protected_bookmarks": len(protected_bookmarks),
                "vert_align_spans": len(all_vert_align_spans),
                "comments": len(comments_text_map),
                "comment_references": len(body_audit["comment_ref_ids"]),
                "comment_ranges": len(body_audit["comment_range_bindings"]),
                "tracked_insertions": tracked_ins,
                "tracked_deletions": tracked_del,
                "tracked_moves": tracked_moves,
                "tracked_property_changes": tracked_prop_changes,
                "author_hyperlinks": total_author_hyperlinks,
                "author_fields": sum(author_fields.values()),
                "citation_fields": citation_count,
            },
            "metrics": {
                "body_paragraphs": len(body_paras),
                "non_empty_body_paragraphs": non_empty_body_paras,
                "leading_space_pseudo_indents": leading_space_paras,
                "tables_with_tblHeader": tables_with_header,
                "rows_cantSplit": f"{rows_cant_split}/{len(all_rows)}",
                "auto_generated_hyperlinks": body_audit["auto_generated_hyperlinks"],
                "auto_generated_fields": sum(body_audit["auto_generated_fields"].values()),
                "non_field_paragraphs": len(body_audit["non_field_paragraphs"]),
                "non_field_char_count": body_audit["non_field_char_count"],
                "hidden_char_count": hidden_char_count,
                "header_footer_paragraphs": hf_prose_count,
                "header_footer_field_types": dict(hf_fields_counter),
                "full_char_count": body_audit["full_char_count"],
                "top_eastAsia_fonts": dict(ea_fonts.most_common(8)),
                "top_ascii_fonts": dict(ascii_fonts.most_common(8)),
            },
            "_non_field_paragraphs": body_audit["non_field_paragraphs"],
            "_table_cell_matrix": table_cell_matrix,
            "_hf_slot_prose": hf_slot_prose,
            "_hf_slot_fields": hf_slot_fields,
            "_hf_fields_counter": hf_fields_counter,
            "_author_fields_counter": author_fields,
            "_omath_fingerprints": omath_fingerprints,
            "_image_ref_hashes": image_ref_hashes,
            "_chart_fingerprints": chart_fingerprints,
            "_ole_ref_hashes": ole_ref_hashes,
            "_anchored_images": anchored_images,
            "_anchored_charts": anchored_charts,
            "_anchored_oles": anchored_oles,
            "_anchored_omaths": anchored_omaths,
            "_anchored_xrefs": anchored_xrefs,
            "_anchored_seqs": anchored_seqs,
            "_anchored_citations": anchored_citations,
            "_anchored_hyperlinks": anchored_hyperlinks,
            "_anchored_fn_bindings": anchored_fn_bindings,
            "_anchored_en_bindings": anchored_en_bindings,
            "_anchored_vert_aligns": anchored_vert_aligns,
            "_anchored_hidden_spans": anchored_hidden_spans,
            "_hidden_char_count": hidden_char_count,
            "_numbered_para_sigs": numbered_para_sigs,
            "_vert_align_spans": all_vert_align_spans,
            "_all_bookmarks": all_bookmarks,
            "_protected_bookmarks": protected_bookmarks,
            "_bookmark_bindings": body_audit["bookmark_bindings"],
            "_comment_anchors": comment_anchors,
            "_deleted_texts": deleted_texts,
            "_inserted_texts": inserted_texts,
            "_hyperlink_targets": all_hyperlink_targets,
            "_xref_targets": all_xref_targets,
            "_citation_payloads": all_citation_payloads,
            "_ea_fonts": ea_fonts,
            "_ascii_fonts": ascii_fonts,
        }


def _describe_first_list_diff(before: list[Any], after: list[Any]) -> str:
    limit = min(len(before), len(after))
    for idx in range(limit):
        if before[idx] != after[idx]:
            return f"first diff at item #{idx + 1}: before={str(before[idx])[:80]!r} vs after={str(after[idx])[:80]!r}"
    if len(before) != len(after):
        return f"count changed: before={len(before)} vs after={len(after)}"
    return ""


def compare(
    orig: dict[str, Any],
    fmt: dict[str, Any],
    allow_text_changes: bool = False,
    expect_eastasia: set[str] | None = None,
    expect_ascii: set[str] | None = None,
) -> tuple[str, list[str], list[str]]:
    errors: list[str] = []
    warnings: list[str] = []

    if fmt.get("invalid_package") or fmt.get("package_errors"):
        errors.append(f"Invalid OOXML package structure in formatted file: {fmt.get('package_errors')}")
    if fmt.get("xml_errors"):
        errors.append(f"Malformed XML parts in formatted file: {fmt['xml_errors']}")
    if orig.get("invalid_package") or fmt.get("invalid_package"):
        return "FAIL", errors or ["Invalid source or formatted OOXML package"], warnings

    if fmt["broken_media_refs"]:
        errors.append(f"Broken image/chart/OLE references in formatted file: {fmt['broken_media_refs']}")
    if fmt["broken_hf_refs"]:
        errors.append(f"Broken header/footer references in formatted file: {fmt['broken_hf_refs']}")
    if fmt["broken_hyperlink_refs"]:
        errors.append(f"Broken author hyperlink references in formatted file: {fmt['broken_hyperlink_refs']}")
    if fmt["dangling_note_refs"]:
        errors.append(f"Dangling footnote/endnote references in formatted file: {fmt['dangling_note_refs']}")
    if fmt["dangling_comment_refs"]:
        errors.append(f"Dangling comment references/ranges in formatted file: {fmt['dangling_comment_refs']}")
    if fmt["dangling_xref_targets"]:
        errors.append(f"Dangling cross-reference/anchor targets in formatted file: {fmt['dangling_xref_targets']}")
    if fmt["unclosed_fields"] > 0 or fmt["stray_field_chars"] > 0:
        errors.append(
            f"Malformed complex fields in formatted file: "
            f"unclosed={fmt['unclosed_fields']}, stray_chars={fmt['stray_field_chars']}"
        )
    if fmt["unclosed_bookmarks"] or fmt["stray_bookmark_ends"]:
        errors.append(
            f"Unpaired bookmarkStart/bookmarkEnd in formatted file: "
            f"unclosed={fmt['unclosed_bookmarks']}, stray_ends={fmt['stray_bookmark_ends']}"
        )
    if fmt["unclosed_comments"] or fmt["stray_comment_ends"]:
        errors.append(
            f"Unpaired commentRangeStart/commentRangeEnd in formatted file: "
            f"unclosed={fmt['unclosed_comments']}, stray_ends={fmt['stray_comment_ends']}"
        )

    strict_no_drop = (
        "sections",
        "omath_nodes",
        "omath_chars",
        "ole_wrappers",
        "valid_ole_refs",
        "drawings_and_picts",
        "valid_image_refs",
        "valid_chart_refs",
        "referenced_media_files",
        "tables",
        "table_cells",
        "footnotes",
        "footnote_references",
        "endnotes",
        "endnote_references",
        "active_header_refs",
        "active_footer_refs",
        "header_footer_fields",
        "comments",
        "comment_references",
        "comment_ranges",
        "tracked_insertions",
        "tracked_deletions",
        "tracked_moves",
        "tracked_property_changes",
        "author_hyperlinks",
        "author_fields",
        "citation_fields",
    )
    for key in strict_no_drop:
        before = orig["invariants"][key]
        after = fmt["invariants"][key]
        if after < before:
            errors.append(f"LOST {key}: original={before} -> formatted={after}")

    # Tracked revisions mode & content preservation
    if orig["track_revisions_enabled"] and not fmt["track_revisions_enabled"]:
        errors.append("Track Changes (w:trackRevisions) was disabled in formatted file")
    if orig["_deleted_texts"] != fmt["_deleted_texts"]:
        errors.append("Tracked deletion content (w:del) changed or accepted")
    if orig["_inserted_texts"] != fmt["_inserted_texts"]:
        errors.append("Tracked insertion content (w:ins) changed or accepted")

    # Newly hidden text detection (w:vanish / w:webHidden)
    added_hidden = collections.Counter(fmt["_anchored_hidden_spans"]) - collections.Counter(orig["_anchored_hidden_spans"])
    if added_hidden or fmt["_hidden_char_count"] > orig["_hidden_char_count"]:
        samples = list(added_hidden.keys())[:3]
        errors.append(
            f"Visible prose newly marked hidden (w:vanish/w:webHidden): "
            f"hidden_chars {orig['_hidden_char_count']} -> {fmt['_hidden_char_count']} (e.g. {samples})"
        )

    # Per-slot header/footer prose & field instruction checks (catches first<->default swaps & PAGE->NUMPAGES!)
    lost_hf_types = orig["_hf_fields_counter"] - fmt["_hf_fields_counter"]
    if lost_hf_types:
        added_hf_types = fmt["_hf_fields_counter"] - orig["_hf_fields_counter"]
        errors.append(
            f"Header/footer field type(s) altered or lost: lost={dict(lost_hf_types)}, added={dict(added_hf_types)}"
        )
    if orig["_hf_slot_fields"] != fmt["_hf_slot_fields"] and not allow_text_changes:
        errors.append(
            f"Header/footer field slot/order changed: before={orig['_hf_slot_fields']!r} vs after={fmt['_hf_slot_fields']!r}"
        )
    if orig["_hf_slot_prose"] != fmt["_hf_slot_prose"]:
        msg = f"Header/footer prose or slot assignment changed: before={orig['_hf_slot_prose']!r} vs after={fmt['_hf_slot_prose']!r}"
        if allow_text_changes:
            warnings.append(msg)
        else:
            errors.append(msg + " (re-run with --allow-text-changes if header/footer edits were intentional)")

    # Per-type author field checks & SEQ counter ID checks
    lost_author_field_types = orig["_author_fields_counter"] - fmt["_author_fields_counter"]
    if lost_author_field_types:
        errors.append(f"Author field type(s) altered or lost: {dict(lost_author_field_types)}")

    if orig["_anchored_seqs"] != fmt["_anchored_seqs"]:
        diff_msg = _describe_first_list_diff(orig["_anchored_seqs"], fmt["_anchored_seqs"])
        errors.append(f"SEQ counter identifier or position changed ({diff_msg})")

    # Chart data + embedded Excel workbook verification
    missing_charts = collections.Counter(orig["_chart_fingerprints"]) - collections.Counter(fmt["_chart_fingerprints"])
    if missing_charts:
        errors.append(f"Editable chart data or embedded Excel workbook altered ({sum(missing_charts.values())} mismatch(es))")
    elif orig["_anchored_charts"] != fmt["_anchored_charts"]:
        if not allow_text_changes or orig["_chart_fingerprints"] != fmt["_chart_fingerprints"]:
            diff_msg = _describe_first_list_diff(orig["_anchored_charts"], fmt["_anchored_charts"])
            errors.append(f"Chart position/association changed ({diff_msg})")

    # Original image & OLE binary SHA-256 content + prose-anchored positional verification
    missing_img_hashes = collections.Counter(orig["_image_ref_hashes"]) - collections.Counter(fmt["_image_ref_hashes"])
    if missing_img_hashes:
        errors.append(
            f"Original embedded image binary content altered or replaced ({sum(missing_img_hashes.values())} image mismatch(es))"
        )
    elif orig["_anchored_images"] != fmt["_anchored_images"]:
        if not allow_text_changes or orig["_image_ref_hashes"] != fmt["_image_ref_hashes"]:
            diff_msg = _describe_first_list_diff(orig["_anchored_images"], fmt["_anchored_images"])
            errors.append(f"Embedded image position/caption association changed ({diff_msg})")

    missing_ole_hashes = collections.Counter(orig["_ole_ref_hashes"]) - collections.Counter(fmt["_ole_ref_hashes"])
    if missing_ole_hashes:
        errors.append(
            f"Original OLE/MathType binary content altered or replaced ({sum(missing_ole_hashes.values())} object mismatch(es))"
        )
    elif orig["_anchored_oles"] != fmt["_anchored_oles"]:
        if not allow_text_changes or orig["_ole_ref_hashes"] != fmt["_ole_ref_hashes"]:
            diff_msg = _describe_first_list_diff(orig["_anchored_oles"], fmt["_anchored_oles"])
            errors.append(f"OLE/MathType object position/association changed ({diff_msg})")

    # OMML semantic structure + prose-anchored positional verification
    missing_eqs = collections.Counter(orig["_omath_fingerprints"]) - collections.Counter(fmt["_omath_fingerprints"])
    if missing_eqs:
        sample = next(iter(missing_eqs.keys()))[:100]
        errors.append(
            f"OMML equation structure/content altered or corrupted ({sum(missing_eqs.values())} mismatch(es), e.g. {sample!r})"
        )
    elif orig["_anchored_omaths"] != fmt["_anchored_omaths"]:
        if not allow_text_changes or orig["_omath_fingerprints"] != fmt["_omath_fingerprints"]:
            diff_msg = _describe_first_list_diff(orig["_anchored_omaths"], fmt["_anchored_omaths"])
            errors.append(f"OMML equation position/association changed ({diff_msg})")

    # Positional superscript / subscript (w:vertAlign) verification (catches m²/specimen 2 -> m2/specimen ²!)
    orig_va = collections.Counter(orig["_anchored_vert_aligns"])
    fmt_va = collections.Counter(fmt["_anchored_vert_aligns"])
    lost_va = orig_va - fmt_va
    if lost_va:
        samples = list(lost_va.keys())[:4]
        errors.append(f"LOST or misaligned superscript/subscript formatting ({sum(lost_va.values())} span(s), e.g. {samples})")
    added_va = fmt_va - orig_va
    if added_va:
        samples = list(added_va.keys())[:4]
        warnings.append(f"New superscript/subscript formatting added ({sum(added_va.values())} span(s), e.g. {samples})")

    # Active list numbering start/numFmt/lvlText verification
    if orig["_numbered_para_sigs"] != fmt["_numbered_para_sigs"]:
        diff_msg = _describe_first_list_diff(orig["_numbered_para_sigs"], fmt["_numbered_para_sigs"])
        if allow_text_changes:
            warnings.append(f"Active list numbering definition changed ({diff_msg})")
        else:
            errors.append(f"Active list numbering definition changed ({diff_msg})")

    # Exact table cell matrix verification (catches moving a value to an adjacent empty cell!)
    if orig["_table_cell_matrix"] != fmt["_table_cell_matrix"]:
        diff_msg = _describe_first_list_diff(orig["_table_cell_matrix"], fmt["_table_cell_matrix"])
        msg = f"Table cell content or column placement changed ({diff_msg})"
        if allow_text_changes:
            warnings.append(msg)
        else:
            errors.append(msg)

    # Bookmarks & marked content verification
    lost_bookmarks = sorted(orig["_protected_bookmarks"] - fmt["_all_bookmarks"])
    if lost_bookmarks:
        errors.append(f"LOST bookmark target(s): {lost_bookmarks[:10]}")
    orig_bm_map = orig["_bookmark_bindings"]
    fmt_bm_map = fmt["_bookmark_bindings"]
    for bm_name in sorted(orig_bm_map):
        if bm_name not in fmt_bm_map:
            continue
        if orig_bm_map[bm_name] != fmt_bm_map[bm_name]:
            msg = f"Bookmark '{bm_name}' marked content/location changed: before={orig_bm_map[bm_name]!r} vs after={fmt_bm_map[bm_name]!r}"
            if allow_text_changes:
                warnings.append(msg)
            else:
                errors.append(msg)

    # Comment anchors & bodies verification
    if orig["_comment_anchors"] != fmt["_comment_anchors"]:
        diff_msg = _describe_first_list_diff(orig["_comment_anchors"], fmt["_comment_anchors"])
        if allow_text_changes:
            warnings.append(f"Comment range or body changed ({diff_msg})")
        else:
            errors.append(f"Comment range or body changed ({diff_msg})")

    # Hyperlinks, XREFs, and Citations (content AND exact prose positions!)
    lost_links = collections.Counter(orig["_hyperlink_targets"]) - collections.Counter(fmt["_hyperlink_targets"])
    if lost_links:
        errors.append(f"Author hyperlink target(s) altered or lost: {list(lost_links.keys())[:5]}")
    elif orig["_anchored_hyperlinks"] != fmt["_anchored_hyperlinks"]:
        if not allow_text_changes or orig["_hyperlink_targets"] != fmt["_hyperlink_targets"]:
            diff_msg = _describe_first_list_diff(orig["_anchored_hyperlinks"], fmt["_anchored_hyperlinks"])
            errors.append(f"Author hyperlink position/association changed ({diff_msg})")

    lost_xrefs = collections.Counter(orig["_xref_targets"]) - collections.Counter(fmt["_xref_targets"])
    if lost_xrefs:
        errors.append(f"Cross-reference field target(s) altered or lost: {list(lost_xrefs.keys())[:5]}")
    elif orig["_anchored_xrefs"] != fmt["_anchored_xrefs"]:
        if not allow_text_changes or orig["_xref_targets"] != fmt["_xref_targets"]:
            diff_msg = _describe_first_list_diff(orig["_anchored_xrefs"], fmt["_anchored_xrefs"])
            errors.append(f"Cross-reference target position/association changed ({diff_msg})")

    lost_cites = collections.Counter(orig["_citation_payloads"]) - collections.Counter(fmt["_citation_payloads"])
    if lost_cites:
        errors.append(f"Citation manager field payload(s) altered or lost ({sum(lost_cites.values())} mismatch(es))")
    elif orig["_anchored_citations"] != fmt["_anchored_citations"]:
        if not allow_text_changes or orig["_citation_payloads"] != fmt["_citation_payloads"]:
            diff_msg = _describe_first_list_diff(orig["_anchored_citations"], fmt["_anchored_citations"])
            errors.append(f"Citation manager field position/association changed ({diff_msg})")

    # Positioned footnote & endnote references + bodies (catches moving a footnote from Source A to Source B!)
    for kind, key in (("footnote", "_anchored_fn_bindings"), ("endnote", "_anchored_en_bindings")):
        if orig[key] != fmt[key]:
            diff_msg = _describe_first_list_diff(orig[key], fmt[key])
            msg = f"{kind} reference position or body text changed ({diff_msg})"
            if allow_text_changes:
                warnings.append(msg)
            else:
                errors.append(msg)

    # Whitespace-sensitive non-field prose check (only paragraph-initial indent spaces are ignored)
    orig_paras = orig["_non_field_paragraphs"]
    fmt_paras = fmt["_non_field_paragraphs"]
    if orig_paras != fmt_paras:
        diff_hint = _describe_first_list_diff(orig_paras, fmt_paras)
        msg = (
            f"Non-field prose changed: paragraphs {len(orig_paras)} -> {len(fmt_paras)}, "
            f"chars {orig['metrics']['non_field_char_count']} -> {fmt['metrics']['non_field_char_count']} ({diff_hint})"
        )
        if allow_text_changes:
            warnings.append(msg)
        else:
            errors.append(msg + " (re-run with --allow-text-changes if text edits were intentional)")

    if expect_eastasia:
        unexpected_ea = {k: v for k, v in fmt["_ea_fonts"].items() if k not in expect_eastasia}
        if unexpected_ea:
            warnings.append(f"Unexpected eastAsia fonts still present: {unexpected_ea}")
    if expect_ascii:
        unexpected_asc = {k: v for k, v in fmt["_ascii_fonts"].items() if k not in expect_ascii}
        if unexpected_asc:
            warnings.append(f"Unexpected ascii/hAnsi fonts still present: {unexpected_asc}")

    if errors:
        status = "FAIL"
    elif warnings:
        status = "PASS_WITH_WARNINGS"
    else:
        status = "PASS"
    return status, errors, warnings


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    parser = argparse.ArgumentParser(
        description="Compare original and formatted .docx files to verify zero accidental content loss or misalignment."
    )
    parser.add_argument("original_docx", type=Path, help="Original untouched .docx file")
    parser.add_argument("formatted_docx", type=Path, help="Newly formatted .docx file")
    parser.add_argument(
        "--allow-text-changes",
        action="store_true",
        help="Downgrade non-field prose/header/footer/note text differences from FAIL to WARNING.",
    )
    parser.add_argument(
        "--expect-eastasia",
        default="",
        help="Comma-separated allowed eastAsia font names (optional warning check).",
    )
    parser.add_argument(
        "--expect-ascii",
        default="",
        help="Comma-separated allowed ascii/hAnsi font names (optional warning check).",
    )
    parser.add_argument("--format", choices=("markdown", "json"), default="markdown")
    args = parser.parse_args()

    try:
        orig = snapshot_docx(args.original_docx)
        fmt = snapshot_docx(args.formatted_docx)
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    ea_set = {s.strip() for s in args.expect_eastasia.split(",") if s.strip()} or None
    asc_set = {s.strip() for s in args.expect_ascii.split(",") if s.strip()} or None
    status, errors, warnings = compare(
        orig,
        fmt,
        allow_text_changes=args.allow_text_changes,
        expect_eastasia=ea_set,
        expect_ascii=asc_set,
    )

    payload = {
        "status": status,
        "original": orig["file"],
        "formatted": fmt["file"],
        "ooxml_conformance": {"original": orig["ooxml_conformance"], "formatted": fmt["ooxml_conformance"]},
        "errors": errors,
        "warnings": warnings,
        "invariants_before": orig["invariants"],
        "invariants_after": fmt["invariants"],
        "metrics_before": orig["metrics"],
        "metrics_after": fmt["metrics"],
    }

    if args.format == "json":
        print(json.dumps(payload, ensure_ascii=False, indent=2))
    else:
        print(f"# DOCX Verification: **{status}**")
        print(f"- Original : `{orig['file']}` ({orig['ooxml_conformance']})")
        print(f"- Formatted: `{fmt['file']}` ({fmt['ooxml_conformance']})")
        if errors:
            print("\n## Errors (Must Fix)")
            for e in errors:
                print(f"- [FAIL] {e}")
        if warnings:
            print("\n## Warnings")
            for w in warnings:
                print(f"- [WARN] {w}")

        print("\n## Invariants (Before -> After)")
        for k in orig["invariants"]:
            print(f"- {k}: {orig['invariants'][k]} -> {fmt['invariants'].get(k)}")

        print("\n## Formatting Metrics (Before -> After)")
        for k in (
            "body_paragraphs",
            "non_empty_body_paragraphs",
            "leading_space_pseudo_indents",
            "tables_with_tblHeader",
            "rows_cantSplit",
            "auto_generated_hyperlinks",
            "auto_generated_fields",
            "non_field_paragraphs",
            "non_field_char_count",
            "hidden_char_count",
            "header_footer_paragraphs",
            "header_footer_field_types",
            "full_char_count",
        ):
            if k in orig["metrics"]:
                print(f"- {k}: {orig['metrics'][k]} -> {fmt['metrics'].get(k)}")
        if "top_eastAsia_fonts" in orig["metrics"]:
            print(f"- eastAsia fonts: {orig['metrics']['top_eastAsia_fonts']} -> {fmt['metrics'].get('top_eastAsia_fonts')}")
            print(f"- ascii fonts: {orig['metrics']['top_ascii_fonts']} -> {fmt['metrics'].get('top_ascii_fonts')}")

    return 2 if status == "FAIL" else 0


if __name__ == "__main__":
    raise SystemExit(main())
