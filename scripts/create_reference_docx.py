#!/usr/bin/env python3
"""
Generate a clean, publishing-grade Pandoc Word reference template:
  scripts/reference.docx

Customisations applied on top of Pandoc's official default reference.docx:
  - A4 page layout with balanced 19 mm margins
  - Deep Academic Navy (#1E3A8A / #1D4ED8) headings and clean Microsoft JhengHei / Calibri fonts
  - Crisp visible grid borders and comfortable cell padding on all Word tables (ideal for D1 Simplex & Dijkstra)
  - Running header: Pearson Edexcel International Advanced Level Mathematics
  - Running footer: Built by Louis Chu — Your Professional Maths & Science Coach | admin@louischu.com  |  Page X of Y
"""

from __future__ import annotations

import shutil
import subprocess
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
REF_DOCX = Path(__file__).resolve().parent / "reference.docx"

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

HEADER_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"
FOOTER_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer"


def w(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


def find_pandoc() -> str:
    p = shutil.which("pandoc")
    if p:
        return p
    import pypandoc  # type: ignore

    return pypandoc.get_pandoc_path()


def ensure_child(parent: ET.Element, tag: str) -> ET.Element:
    child = parent.find(tag)
    if child is None:
        child = ET.SubElement(parent, tag)
    return child


def style_styles_xml(xml_bytes: bytes) -> bytes:
    ET.register_namespace("w", W_NS)
    root = ET.fromstring(xml_bytes)

    # 1. Update default document fonts to Calibri + Microsoft JhengHei for crisp CJK/English rendering
    doc_defaults = root.find(w("docDefaults"))
    if doc_defaults is not None:
        rpr = doc_defaults.find(f"{w('rPrDefault')}/{w('rPr')}")
        if rpr is not None:
            rfonts = ensure_child(rpr, w("rFonts"))
            rfonts.set(w("ascii"), "Calibri")
            rfonts.set(w("hAnsi"), "Calibri")
            rfonts.set(w("eastAsia"), "Microsoft JhengHei")
            rfonts.set(w("cs"), "Calibri")

    heading_styles = {
        "Title": ("1E3A8A", "36", True),
        "Subtitle": ("334155", "22", False),
        "Author": ("1D4ED8", "20", True),
        "Heading1": ("1E3A8A", "30", True),
        "Heading2": ("1D4ED8", "25", True),
        "Heading3": ("0F172A", "22", True),
        "Heading4": ("1E40AF", "20", True),
    }

    for style in root.findall(w("style")):
        sid = style.get(w("styleId"))
        if sid in heading_styles:
            color_hex, half_pts, is_bold = heading_styles[sid]
            rpr = ensure_child(style, w("rPr"))
            rfonts = ensure_child(rpr, w("rFonts"))
            rfonts.set(w("ascii"), "Calibri")
            rfonts.set(w("hAnsi"), "Calibri")
            rfonts.set(w("eastAsia"), "Microsoft JhengHei")
            color = ensure_child(rpr, w("color"))
            color.set(w("val"), color_hex)
            if w("themeColor") in color.attrib:
                del color.attrib[w("themeColor")]
            sz = ensure_child(rpr, w("sz"))
            sz.set(w("val"), half_pts)
            szcs = ensure_child(rpr, w("szCs"))
            szcs.set(w("val"), half_pts)
            if is_bold:
                ensure_child(rpr, w("b"))

            if sid == "Heading1":
                ppr = ensure_child(style, w("pPr"))
                pbdr = ensure_child(ppr, w("pBdr"))
                bottom = ensure_child(pbdr, w("bottom"))
                bottom.set(w("val"), "single")
                bottom.set(w("sz"), "8")
                bottom.set(w("space"), "4")
                bottom.set(w("color"), "1E3A8A")

        # 2. Add crisp grid borders & comfortable cell padding to Table style
        if sid == "Table" or style.get(w("type")) == "table":
            tbl_pr = ensure_child(style, w("tblPr"))
            borders = tbl_pr.find(w("tblBorders"))
            if borders is not None:
                tbl_pr.remove(borders)
            borders = ET.SubElement(tbl_pr, w("tblBorders"))
            for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
                b = ET.SubElement(borders, w(edge))
                b.set(w("val"), "single")
                b.set(w("sz"), "6" if edge in ("top", "bottom") else "4")
                b.set(w("space"), "0")
                b.set(w("color"), "475569" if edge in ("top", "bottom") else "94A3B8")

            cell_mar = tbl_pr.find(w("tblCellMar"))
            if cell_mar is not None:
                tbl_pr.remove(cell_mar)
            cell_mar = ET.SubElement(tbl_pr, w("tblCellMar"))
            for edge, val in (("top", "75"), ("bottom", "75"), ("left", "110"), ("right", "110")):
                m = ET.SubElement(cell_mar, w(edge))
                m.set(w("w"), val)
                m.set(w("type"), "dxa")

    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def build_header_xml() -> bytes:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:hdr xmlns:w="{W_NS}">'
        '<w:p>'
        '<w:pPr>'
        '<w:pBdr><w:bottom w:val="single" w:sz="4" w:space="4" w:color="CBD5E1"/></w:pBdr>'
        '<w:jc w:val="right"/>'
        '</w:pPr>'
        '<w:r>'
        '<w:rPr>'
        '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Microsoft JhengHei"/>'
        '<w:color w:val="64748B"/><w:sz w:val="17"/><w:szCs w:val="17"/>'
        '</w:rPr>'
        '<w:t>Pearson Edexcel International Advanced Level Mathematics — Interactive Notes &amp; Question Bank</w:t>'
        '</w:r>'
        '</w:p>'
        '</w:hdr>'
    ).encode("utf-8")


def build_footer_xml() -> bytes:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:ftr xmlns:w="{W_NS}">'
        '<w:p>'
        '<w:pPr>'
        '<w:pBdr><w:top w:val="single" w:sz="4" w:space="4" w:color="CBD5E1"/></w:pBdr>'
        '<w:tabs><w:tab w:val="right" w:pos="9746"/></w:tabs>'
        '</w:pPr>'
        '<w:r>'
        '<w:rPr>'
        '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Microsoft JhengHei"/>'
        '<w:b/><w:color w:val="1E3A8A"/><w:sz w:val="17"/><w:szCs w:val="17"/>'
        '</w:rPr>'
        '<w:t xml:space="preserve">Built by Louis Chu — Your Professional Maths &amp; Science Coach | admin@louischu.com</w:t>'
        '</w:r>'
        '<w:r>'
        '<w:rPr><w:color w:val="64748B"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr>'
        '<w:tab/><w:t xml:space="preserve">Page </w:t>'
        '</w:r>'
        '<w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
        '<w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr><w:fldChar w:fldCharType="separate"/></w:r>'
        '<w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr><w:t>1</w:t></w:r>'
        '<w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr><w:fldChar w:fldCharType="end"/></w:r>'
        '<w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr><w:t xml:space="preserve"> of </w:t></w:r>'
        '<w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r>'
        '<w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr><w:fldChar w:fldCharType="separate"/></w:r>'
        '<w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr><w:t>1</w:t></w:r>'
        '<w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr><w:fldChar w:fldCharType="end"/></w:r>'
        '</w:p>'
        '</w:ftr>'
    ).encode("utf-8")


def main() -> int:
    pandoc_bin = find_pandoc()
    raw_ref = REF_DOCX.with_suffix(".default.docx")
    res = subprocess.run([pandoc_bin, "--print-default-data-file", "reference.docx"], capture_output=True)
    if res.returncode != 0:
        raise RuntimeError(f"Failed to export default reference.docx: {res.stderr.decode('utf-8', errors='replace')}")
    raw_ref.write_bytes(res.stdout)

    with zipfile.ZipFile(raw_ref, "r") as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}

    # 1. Style word/styles.xml
    entries["word/styles.xml"] = style_styles_xml(entries["word/styles.xml"])

    # 2. Add word/header1.xml & word/footer1.xml
    entries["word/header1.xml"] = build_header_xml()
    entries["word/footer1.xml"] = build_footer_xml()

    # 3. Register header1.xml & footer1.xml in [Content_Types].xml
    ET.register_namespace("", CT_NS)
    ct_root = ET.fromstring(entries["[Content_Types].xml"])
    existing_parts = {el.get("PartName") for el in ct_root.findall(f"{{{CT_NS}}}Override")}
    for part_name, ctype in [
        ("/word/header1.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"),
        ("/word/footer1.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"),
    ]:
        if part_name not in existing_parts:
            ov = ET.SubElement(ct_root, f"{{{CT_NS}}}Override")
            ov.set("PartName", part_name)
            ov.set("ContentType", ctype)
    entries["[Content_Types].xml"] = ET.tostring(ct_root, encoding="utf-8", xml_declaration=True)

    # 4. Register relationships in word/_rels/document.xml.rels
    ET.register_namespace("", REL_NS)
    rels_root = ET.fromstring(entries["word/_rels/document.xml.rels"])
    used_ids = {el.get("Id") for el in rels_root.findall(f"{{{REL_NS}}}Relationship")}

    def next_rid(prefix: str = "rIdCustom") -> str:
        n = 100
        while f"{prefix}{n}" in used_ids:
            n += 1
        rid = f"{prefix}{n}"
        used_ids.add(rid)
        return rid

    hdr_rid = next_rid("rIdHdr")
    ftr_rid = next_rid("rIdFtr")
    for rid, rtype, target in [
        (hdr_rid, HEADER_REL_TYPE, "header1.xml"),
        (ftr_rid, FOOTER_REL_TYPE, "footer1.xml"),
    ]:
        rel = ET.SubElement(rels_root, f"{{{REL_NS}}}Relationship")
        rel.set("Id", rid)
        rel.set("Type", rtype)
        rel.set("Target", target)
    entries["word/_rels/document.xml.rels"] = ET.tostring(rels_root, encoding="utf-8", xml_declaration=True)

    # 5. Update word/document.xml <w:sectPr> with A4 size, 19 mm margins, and header/footer references
    ET.register_namespace("w", W_NS)
    ET.register_namespace("r", R_NS)
    doc_root = ET.fromstring(entries["word/document.xml"])
    body = doc_root.find(w("body"))
    assert body is not None
    sect_pr = body.find(w("sectPr"))
    if sect_pr is None:
        sect_pr = ET.SubElement(body, w("sectPr"))

    # Remove any old headerReference / footerReference / pgSz / pgMar
    for tag_name in ("headerReference", "footerReference", "pgSz", "pgMar"):
        for old in list(sect_pr.findall(w(tag_name))):
            sect_pr.remove(old)

    h_ref = ET.Element(w("headerReference"))
    h_ref.set(w("type"), "default")
    h_ref.set(f"{{{R_NS}}}id", hdr_rid)
    f_ref = ET.Element(w("footerReference"))
    f_ref.set(w("type"), "default")
    f_ref.set(f"{{{R_NS}}}id", ftr_rid)
    sect_pr.insert(0, f_ref)
    sect_pr.insert(0, h_ref)

    pg_sz = ET.SubElement(sect_pr, w("pgSz"))
    pg_sz.set(w("w"), "11906")   # A4 width (210 mm)
    pg_sz.set(w("h"), "16838")   # A4 height (297 mm)

    pg_mar = ET.SubElement(sect_pr, w("pgMar"))
    pg_mar.set(w("top"), "1080")
    pg_mar.set(w("right"), "1080")
    pg_mar.set(w("bottom"), "1080")
    pg_mar.set(w("left"), "1080")
    pg_mar.set(w("header"), "560")
    pg_mar.set(w("footer"), "560")
    pg_mar.set(w("gutter"), "0")

    entries["word/document.xml"] = ET.tostring(doc_root, encoding="utf-8", xml_declaration=True)

    # Write final reference.docx
    with zipfile.ZipFile(REF_DOCX, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)

    raw_ref.unlink(missing_ok=True)
    print(f"[OK] Created publishing-grade Word template: {REF_DOCX} ({REF_DOCX.stat().st_size / 1024:.1f} KB)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
