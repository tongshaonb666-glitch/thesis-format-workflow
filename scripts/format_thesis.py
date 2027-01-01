"""Audit and apply configurable Chinese thesis formatting rules to a .docx draft.

Adjust PORTRAIT_PAGE and DOC_DEFAULTS_FONTS below to match the target reference template.
"""

from __future__ import annotations

import argparse
import re
import shutil
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


PORTRAIT_PAGE = {
    "width_cm": 21.0,
    "height_cm": 29.7,
    "top_cm": 2.5,
    "bottom_cm": 2.5,
    "left_cm": 3.0,
    "right_cm": 3.0,
    "header_cm": 1.5,
    "footer_cm": 1.75,
}

DOC_DEFAULTS_FONTS = {
    "ascii": "Times New Roman",
    "eastAsia": "宋体",
    "hAnsi": "Times New Roman",
    "cs": "Times New Roman",
}

FORMULA_OMATH_TAG = "{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath"
FORMULA_OMATH_PARA_TAG = "{http://schemas.openxmlformats.org/officeDocument/2006/math}oMathPara"
NON_EMPTY_XML_TAGS = (
    FORMULA_OMATH_TAG,
    FORMULA_OMATH_PARA_TAG,
    qn("w:drawing"),
    qn("w:pict"),
    qn("w:object"),
    qn("w:sectPr"),
    qn("w:br"),
    qn("w:fldChar"),
    qn("w:hyperlink"),
    qn("w:bookmarkStart"),
)


def is_truly_empty_paragraph(p) -> bool:
    """Safely check if a paragraph has neither visible text nor embedded XML objects.

    Use this helper before removing blank paragraphs so display formulas, images,
    section breaks, manual page breaks, field codes, and bookmarks are never lost.
    """
    if p.text.strip():
        return False
    el = p._p
    return not any(el.find(f".//{tag}") is not None for tag in NON_EMPTY_XML_TAGS)


def _has_image(p) -> bool:
    """Return True if paragraph contains an inline or anchored image/shape."""
    el = p._p
    return el.find(f".//{qn('w:drawing')}") is not None or el.find(f".//{qn('w:pict')}") is not None


def _has_positive_first_line_indent(p) -> bool:
    """Return True if paragraph explicitly sets a positive first-line indent."""
    pPr = p._p.pPr
    if pPr is None:
        return False
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        return False
    fl = ind.get(qn("w:firstLine"))
    flc = ind.get(qn("w:firstLineChars"))
    try:
        if fl is not None and int(fl) > 0:
            return True
    except ValueError:
        pass
    try:
        if flc is not None and int(flc) > 0:
            return True
    except ValueError:
        pass
    return False


def _is_display_formula(p) -> bool:
    """Return True if paragraph is a standalone display formula (not inline math in prose)."""
    if p._p.findall(f".//{FORMULA_OMATH_PARA_TAG}"):
        return True
    if p._p.findall(f".//{FORMULA_OMATH_TAG}"):
        stripped = p.text.strip()
        # Display formulas typically have only the formula + optional number like （2-1）
        return len(stripped) <= 15
    return False


def _get_or_add(parent, tag: str):
    el = parent.find(qn(tag))
    if el is None:
        el = OxmlElement(tag)
        parent.append(el)
    return el


def _set_rfonts(rPr, fonts: dict[str, str]):
    rFonts = _get_or_add(rPr, "w:rFonts")
    for key, val in fonts.items():
        rFonts.set(qn(f"w:{key}"), val)


def _set_tabs(pPr, tabs: list[tuple[str, int]]):
    existing = pPr.find(qn("w:tabs"))
    if existing is not None:
        pPr.remove(existing)
    tabs_el = OxmlElement("w:tabs")
    for val, pos in tabs:
        t = OxmlElement("w:tab")
        t.set(qn("w:val"), val)
        t.set(qn("w:pos"), str(pos))
        tabs_el.append(t)
    pPr.append(tabs_el)


def audit_docx(path: Path) -> int:
    """Audit a .docx file against the reference thesis format. Returns issue count."""
    doc = docx.Document(str(path))
    issues: list[str] = []

    print(f"=== Thesis Format Audit: {path.name} ===")
    formula_count = sum(1 for p in doc.paragraphs if _is_display_formula(p))
    image_count = sum(1 for p in doc.paragraphs if _has_image(p))
    print(
        f"Paragraphs: {len(doc.paragraphs)} | Tables: {len(doc.tables)} | "
        f"Sections: {len(doc.sections)} | Display formulas: {formula_count} | Images: {image_count}"
    )

    # 1. docDefaults fonts
    doc_defaults = doc.styles.element.find(qn("w:docDefaults"))
    rPr_def = doc_defaults.find(qn("w:rPrDefault")) if doc_defaults is not None else None
    rPr = rPr_def.find(qn("w:rPr")) if rPr_def is not None else None
    rFonts = rPr.find(qn("w:rFonts")) if rPr is not None else None
    if rFonts is None:
        issues.append("docDefaults missing w:rFonts (expected Times New Roman / 宋体)")
    else:
        for attr, expected in DOC_DEFAULTS_FONTS.items():
            actual = rFonts.get(qn(f"w:{attr}"))
            if actual != expected:
                issues.append(f"docDefaults {attr}={actual!r}, expected {expected!r}")

    # 2. Portrait sections
    for idx, sec in enumerate(doc.sections):
        w, h = sec.page_width.cm, sec.page_height.cm
        if h > w:  # portrait
            checks = [
                ("width_cm", w, PORTRAIT_PAGE["width_cm"]),
                ("height_cm", h, PORTRAIT_PAGE["height_cm"]),
                ("top_cm", sec.top_margin.cm, PORTRAIT_PAGE["top_cm"]),
                ("bottom_cm", sec.bottom_margin.cm, PORTRAIT_PAGE["bottom_cm"]),
                ("left_cm", sec.left_margin.cm, PORTRAIT_PAGE["left_cm"]),
                ("right_cm", sec.right_margin.cm, PORTRAIT_PAGE["right_cm"]),
                ("header_cm", sec.header_distance.cm, PORTRAIT_PAGE["header_cm"]),
                ("footer_cm", sec.footer_distance.cm, PORTRAIT_PAGE["footer_cm"]),
            ]
            for label, actual, expected in checks:
                if abs(actual - expected) > 0.05:
                    issues.append(f"Section {idx} {label}={actual:.2f}, expected {expected:.2f}")

    # 3. Core styles
    if "Normal" in doc.styles:
        st = doc.styles["Normal"]
        sz = st.font.size.pt if st.font.size else None
        if sz != 12.0:
            issues.append(f"Style 'Normal' font size={sz}pt, expected 12.0pt (小四)")
        pf = st.paragraph_format
        if pf.line_spacing != 1.5:
            issues.append(f"Style 'Normal' line_spacing={pf.line_spacing}, expected 1.5")
        if pf.alignment != WD_ALIGN_PARAGRAPH.JUSTIFY:
            issues.append(f"Style 'Normal' alignment={pf.alignment}, expected JUSTIFY")
        fi = pf.first_line_indent.pt if pf.first_line_indent else None
        if fi != 24.0:
            issues.append(f"Style 'Normal' first_line_indent={fi}pt, expected 24.0pt (2 chars)")
    else:
        issues.append("Missing style 'Normal'")

    for hname, expected_align in [
        ("Heading 1", WD_ALIGN_PARAGRAPH.CENTER),
        ("Heading 2", None),
        ("Heading 3", WD_ALIGN_PARAGRAPH.LEFT),
    ]:
        if hname in doc.styles:
            st = doc.styles[hname]
            if not st.font.bold:
                issues.append(f"Style '{hname}' is not bold")
            if expected_align is not None and st.paragraph_format.alignment != expected_align:
                issues.append(f"Style '{hname}' alignment={st.paragraph_format.alignment}, expected {expected_align}")

    if "Caption" in doc.styles:
        st = doc.styles["Caption"]
        if not st.font.bold:
            issues.append("Style 'Caption' is not bold")
        if st.paragraph_format.alignment != WD_ALIGN_PARAGRAPH.CENTER:
            issues.append(f"Style 'Caption' alignment={st.paragraph_format.alignment}, expected CENTER")

    # 4. Display formula paragraphs
    formula_bad_tabs = 0
    for p in doc.paragraphs:
        if _is_display_formula(p):
            pPr = p._p.pPr
            tabs_el = pPr.find(qn("w:tabs")) if pPr is not None else None
            tabs = [(t.get(qn("w:val")), t.get(qn("w:pos"))) for t in tabs_el] if tabs_el is not None else []
            if ("center", "4200") not in tabs or ("right", "8400") not in tabs:
                formula_bad_tabs += 1
    if formula_bad_tabs:
        issues.append(f"{formula_bad_tabs} formula paragraph(s) do not use center=4200 / right=8400 tabs")

    # 5. Superscript citations without hyperlink/cross-reference
    cite_pat = re.compile(r"\[\d+(?:[,\-–—]\s*\d+)*\]")
    unlinked_cites: list[str] = []
    for idx, p in enumerate(doc.paragraphs):
        has_sup_cite = False
        for r in p.runs:
            rPr = r._r.rPr
            va = rPr.find(qn("w:vertAlign")) if rPr is not None else None
            if va is not None and va.get(qn("w:val")) == "superscript" and cite_pat.search(r.text):
                has_sup_cite = True
                break
        if has_sup_cite:
            p_xml = p._p.xml
            if ("w:hyperlink" not in p_xml) and ("REF " not in p_xml) and ("NOTEREF " not in p_xml):
                m = cite_pat.search(p.text)
                unlinked_cites.append(f"para {idx}: {m.group(0) if m else ''}")
    if unlinked_cites:
        issues.append(
            f"{len(unlinked_cites)} superscript citation(s) missing hyperlink: "
            + ", ".join(unlinked_cites[:8])
        )

    # 6. Image paragraphs: residual first-line indent or non-center alignment
    bad_img_paras: list[str] = []
    for idx, p in enumerate(doc.paragraphs):
        if _has_image(p):
            problems = []
            if _has_positive_first_line_indent(p):
                problems.append("first-line indent")
            pPr = p._p.pPr
            jc = pPr.find(qn("w:jc")) if pPr is not None else None
            align_val = jc.get(qn("w:val")) if jc is not None else None
            if align_val != "center" and p.alignment != WD_ALIGN_PARAGRAPH.CENTER:
                problems.append(f"align={align_val or p.alignment}")
            if problems:
                bad_img_paras.append(f"para {idx} ({', '.join(problems)})")
    if bad_img_paras:
        issues.append(
            f"{len(bad_img_paras)} image paragraph(s) need centering / indent cleanup: "
            + ", ".join(bad_img_paras[:8])
        )

    # 7. Table cell paragraphs with explicit positive first-line indent
    bad_tbl_cells: list[str] = []
    for t_idx, table in enumerate(doc.tables):
        seen_tcs: set[int] = set()
        for r_idx, row in enumerate(table.rows):
            for c_idx, cell in enumerate(row.cells):
                tc_id = id(cell._tc)
                if tc_id in seen_tcs:
                    continue
                seen_tcs.add(tc_id)
                for p in cell.paragraphs:
                    if _has_positive_first_line_indent(p):
                        bad_tbl_cells.append(f"T{t_idx}R{r_idx}C{c_idx}")
                        break
    if bad_tbl_cells:
        issues.append(
            f"{len(bad_tbl_cells)} table cell(s) have explicit first-line indent: "
            + ", ".join(bad_tbl_cells[:8])
        )

    if not issues:
        print("PASS: All checked items match the reference thesis formatting standard.")
    else:
        print(f"Found {len(issues)} mismatch(es):")
        for item in issues:
            print(f"  - {item}")
    return len(issues)


def apply_format(src: Path, dst: Path | None = None) -> Path:
    """Apply the reference thesis formatting standard to src and write to dst."""
    if dst is None:
        backup = src.with_name(f"{src.stem}_bak{src.suffix}")
        shutil.copy2(src, backup)
        print(f"Backup created: {backup}")
        dst = src

    doc = docx.Document(str(src))

    # 1. Set docDefaults fonts
    doc_defaults = _get_or_add(doc.styles.element, "w:docDefaults")
    rPr_def = _get_or_add(doc_defaults, "w:rPrDefault")
    rPr = _get_or_add(rPr_def, "w:rPr")
    _set_rfonts(rPr, DOC_DEFAULTS_FONTS)

    # 2. Apply portrait A4 margins
    for sec in doc.sections:
        if sec.page_height > sec.page_width:
            sec.page_width = Cm(PORTRAIT_PAGE["width_cm"])
            sec.page_height = Cm(PORTRAIT_PAGE["height_cm"])
            sec.top_margin = Cm(PORTRAIT_PAGE["top_cm"])
            sec.bottom_margin = Cm(PORTRAIT_PAGE["bottom_cm"])
            sec.left_margin = Cm(PORTRAIT_PAGE["left_cm"])
            sec.right_margin = Cm(PORTRAIT_PAGE["right_cm"])
            sec.header_distance = Cm(PORTRAIT_PAGE["header_cm"])
            sec.footer_distance = Cm(PORTRAIT_PAGE["footer_cm"])

    # 3. Core style definitions
    if "Normal" in doc.styles:
        st = doc.styles["Normal"]
        st.font.size = Pt(12)
        pf = st.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
        pf.line_spacing = 1.5
        pf.first_line_indent = Pt(24)

    if "Heading 1" in doc.styles:
        st = doc.styles["Heading 1"]
        st.font.bold = True
        st.font.size = Pt(12)
        pf = st.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf.first_line_indent = Pt(0)
        pf.space_before = Pt(8)
        pf.space_after = Pt(8)
        pf.keep_with_next = True

    if "Heading 2" in doc.styles:
        st = doc.styles["Heading 2"]
        st.font.bold = True
        st.font.size = Pt(12)
        pf = st.paragraph_format
        pf.first_line_indent = Pt(0)
        pf.space_before = Pt(7)
        pf.space_after = Pt(3)

    if "Heading 3" in doc.styles:
        st = doc.styles["Heading 3"]
        st.font.bold = True
        st.font.size = Pt(12)
        pf = st.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf.first_line_indent = Pt(0)
        pf.space_before = Pt(5)
        pf.space_after = Pt(2)
        pf.keep_with_next = True

    if "Caption" in doc.styles:
        st = doc.styles["Caption"]
        st.font.bold = True
        pf = st.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf.first_line_indent = Pt(0)
        pf.space_before = Pt(2)
        pf.space_after = Pt(4)

    # 4. Display formula tab stops
    formula_updated = 0
    for p in doc.paragraphs:
        if _is_display_formula(p):
            pPr = _get_or_add(p._p, "w:pPr")
            _set_tabs(pPr, [("clear", 4830), ("clear", 9450), ("center", 4200), ("right", 8400)])
            formula_updated += 1

    doc.save(str(dst))
    print(f"Saved formatted document: {dst} (formula paragraphs updated: {formula_updated})")
    return dst


def main():
    parser = argparse.ArgumentParser(description="Audit or apply configurable thesis formatting rules.")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_audit = sub.add_parser("audit", help="Audit a .docx file against the standard")
    p_audit.add_argument("docx", type=Path)

    p_apply = sub.add_parser("apply", help="Apply standard formatting to a .docx file")
    p_apply.add_argument("docx", type=Path)
    p_apply.add_argument("-o", "--output", type=Path, default=None)

    args = parser.parse_args()
    if args.cmd == "audit":
        audit_docx(args.docx)
    elif args.cmd == "apply":
        apply_format(args.docx, args.output)


if __name__ == "__main__":
    main()
