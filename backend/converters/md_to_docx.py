"""Compile structured Markdown + LaTeX + high-DPI PDF figure crops into a polished .docx."""

from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Optional

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

from backend.converters.math_omml import XML_NS, latex_to_omath, latex_to_omath_para


# Inline token pattern: inline math $...$, bold **...**, italic *...*, code `...`, sub/sup HTML tags
INLINE_PATTERN = re.compile(
    r"(\$(?!\$)(?:\\.|[^$\\])+\$)"          # 1: $inline math$
    r"|(\*\*(?:[^*]|\*(?!\*))+\*\*)"        # 2: **bold**
    r"|(\*(?:[^*])+\*)"                     # 3: *italic*
    r"|(`[^`]+`)"                           # 4: `code`
    r"|(<sub>.*?</sub>)"                    # 5: <sub>...</sub>
    r"|(<sup>.*?</sup>)",                   # 6: <sup>...</sup>
    re.DOTALL,
)

CROP_IMAGE_RE = re.compile(
    r"^!\[([^\]]*)\]\(\s*crop:\s*(\d+(?:\.\d+)?)\s*,\s*(\d+(?:\.\d+)?)\s*,\s*(\d+(?:\.\d+)?)\s*,\s*(\d+(?:\.\d+)?)\s*\)$"
)
HEADING_RE = re.compile(r"^(#{1,4})\s+(.*)$")
BULLET_RE = re.compile(r"^(\s*)[-*•]\s+(.*)$")
NUMBERED_RE = re.compile(r"^(\s*)(\d+[.)])\s+(.*)$")
HR_RE = re.compile(r"^\s*(?:---+|___+|\*\*\*+)\s*$")
TABLE_SEP_RE = re.compile(r"^\s*\|?(?:\s*:?-+:?\s*\|)+\s*:?-+:?\s*\|?\s*$")


@dataclass
class BuildStats:
    equations_count: int = 0
    figures_cropped: int = 0


def _set_run_font(
    run,
    font_name: str = "Times New Roman",
    size_pt: float = 12.0,
    bold: bool = False,
    italic: bool = False,
    sub: bool = False,
    sup: bool = False,
) -> None:
    run.font.name = font_name
    rpr = run._r.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        rfonts.set(qn(f"w:{attr}"), font_name)
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    if sub:
        run.font.subscript = True
    if sup:
        run.font.superscript = True


def _configure_document(doc: Document, font_name: str) -> None:
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.4)
    sec.bottom_margin = Cm(2.4)
    sec.left_margin = Cm(2.5)
    sec.right_margin = Cm(2.5)
    sec.header_distance = Cm(1.2)
    sec.footer_distance = Cm(1.2)

    normal = doc.styles["Normal"]
    normal.font.name = font_name
    normal.font.size = Pt(12)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    rpr = normal.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        rfonts.set(qn(f"w:{attr}"), font_name)

    heading_specs = {
        "Heading 1": (16, 12, 6),
        "Heading 2": (14, 10, 5),
        "Heading 3": (12.5, 8, 4),
        "Heading 4": (12, 6, 3),
    }
    for sname, (sz, sb, sa) in heading_specs.items():
        st = doc.styles[sname]
        st.font.name = font_name
        st.font.size = Pt(sz)
        st.font.bold = True
        st.font.color.rgb = RGBColor(0, 0, 0)
        st.paragraph_format.space_before = Pt(sb)
        st.paragraph_format.space_after = Pt(sa)
        st.paragraph_format.keep_with_next = True
        srpr = st.element.get_or_add_rPr()
        srf = srpr.find(qn("w:rFonts"))
        if srf is None:
            srf = OxmlElement("w:rFonts")
            srpr.insert(0, srf)
        for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
            srf.set(qn(f"w:{attr}"), font_name)
        for theme_attr in ("asciiTheme", "hAnsiTheme", "cstheme", "eastAsiaTheme"):
            if qn(f"w:{theme_attr}") in srf.attrib:
                del srf.attrib[qn(f"w:{theme_attr}")]

    # Subtle page number footer
    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    fp.paragraph_format.space_before = Pt(0)
    fp.paragraph_format.space_after = Pt(0)
    r_pre = fp.add_run("Page ")
    _set_run_font(r_pre, font_name, size_pt=10)
    _add_field(fp, "PAGE", "1", font_name, 10)
    r_sl = fp.add_run(" / ")
    _set_run_font(r_sl, font_name, size_pt=10)
    _add_field(fp, "NUMPAGES", "1", font_name, 10)


def _add_field(p, instr_text: str, placeholder: str, font_name: str, size_pt: float) -> None:
    for ftype in ("begin", "instr", "separate", "placeholder", "end"):
        r = p.add_run()
        _set_run_font(r, font_name, size_pt=size_pt)
        if ftype == "instr":
            el = OxmlElement("w:instrText")
            el.set(f"{{{XML_NS}}}space", "preserve")
            el.text = f" {instr_text} "
            r._r.append(el)
        elif ftype == "placeholder":
            r.text = placeholder
        else:
            fc = OxmlElement("w:fldChar")
            fc.set(qn("w:fldCharType"), ftype)
            r._r.append(fc)


def _add_inline_content(
    p,
    text: str,
    stats: BuildStats,
    *,
    font_name: str = "Times New Roman",
    size_pt: float = 12.0,
    base_bold: bool = False,
    base_italic: bool = False,
) -> None:
    pos = 0
    for match in INLINE_PATTERN.finditer(text):
        if match.start() > pos:
            r = p.add_run(text[pos : match.start()])
            _set_run_font(r, font_name, size_pt=size_pt, bold=base_bold, italic=base_italic)

        if match.group(1):  # $inline math$
            latex = match.group(1)[1:-1]
            p._p.append(latex_to_omath(latex, size_pt=size_pt, bold=base_bold))
            stats.equations_count += 1
        elif match.group(2):  # **bold**
            inner = match.group(2)[2:-2]
            _add_inline_content(
                p, inner, stats, font_name=font_name, size_pt=size_pt, base_bold=True, base_italic=base_italic
            )
        elif match.group(3):  # *italic*
            inner = match.group(3)[1:-1]
            _add_inline_content(
                p, inner, stats, font_name=font_name, size_pt=size_pt, base_bold=base_bold, base_italic=True
            )
        elif match.group(4):  # `code`
            r = p.add_run(match.group(4)[1:-1])
            _set_run_font(r, "Consolas", size_pt=max(size_pt - 1, 9), bold=base_bold, italic=base_italic)
        elif match.group(5):  # <sub>
            r = p.add_run(match.group(5)[5:-6])
            _set_run_font(r, font_name, size_pt=size_pt, bold=base_bold, italic=base_italic, sub=True)
        elif match.group(6):  # <sup>
            r = p.add_run(match.group(6)[5:-6])
            _set_run_font(r, font_name, size_pt=size_pt, bold=base_bold, italic=base_italic, sup=True)

        pos = match.end()

    if pos < len(text):
        r = p.add_run(text[pos:])
        _set_run_font(r, font_name, size_pt=size_pt, bold=base_bold, italic=base_italic)


def _split_table_row(line: str) -> list[str]:
    stripped = line.strip()
    if stripped.startswith("|"):
        stripped = stripped[1:]
    if stripped.endswith("|"):
        stripped = stripped[:-1]
    return [cell.strip() for cell in stripped.split("|")]


def _add_markdown_table(
    doc: Document,
    table_lines: list[str],
    stats: BuildStats,
    font_name: str,
) -> None:
    parsed_rows = []
    for idx, line in enumerate(table_lines):
        if idx == 1 and TABLE_SEP_RE.match(line):
            continue
        parsed_rows.append(_split_table_row(line))

    if not parsed_rows:
        return

    num_cols = max(len(r) for r in parsed_rows)
    if num_cols == 0:
        return

    table = doc.add_table(rows=len(parsed_rows), cols=num_cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True

    tbl_pr = table._tbl.tblPr
    tbl_pr.append(
        parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            f'  <w:top w:val="single" w:sz="4" w:space="0" w:color="333333"/>'
            f'  <w:left w:val="single" w:sz="4" w:space="0" w:color="333333"/>'
            f'  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="333333"/>'
            f'  <w:right w:val="single" w:sz="4" w:space="0" w:color="333333"/>'
            f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="333333"/>'
            f'  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="333333"/>'
            f'</w:tblBorders>'
        )
    )

    for r_idx, row_vals in enumerate(parsed_rows):
        row = table.rows[r_idx]
        tr_pr = row._tr.get_or_add_trPr()
        tr_pr.append(OxmlElement("w:cantSplit"))
        is_header = r_idx == 0 and len(table_lines) >= 2 and bool(TABLE_SEP_RE.match(table_lines[1]))
        if is_header:
            tr_pr.append(OxmlElement("w:tblHeader"))

        for c_idx in range(num_cols):
            cell = row.cells[c_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_pr.append(
                parse_xml(
                    f'<w:tcMar {nsdecls("w")}>'
                    f'  <w:top w:w="70" w:type="dxa"/>'
                    f'  <w:bottom w:w="70" w:type="dxa"/>'
                    f'  <w:left w:w="100" w:type="dxa"/>'
                    f'  <w:right w:w="100" w:type="dxa"/>'
                    f'</w:tcMar>'
                )
            )
            if is_header:
                tc_pr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="F3F4F6"/>'))

            val = row_vals[c_idx] if c_idx < len(row_vals) else ""
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if (is_header or len(val) <= 18) else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.15
            _add_inline_content(p, val, stats, font_name=font_name, size_pt=11.0, base_bold=is_header)

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(4)


def _add_horizontal_rule(doc: Document) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(6)
    ppr = p._p.get_or_add_pPr()
    ppr.append(
        parse_xml(
            f'<w:pBdr {nsdecls("w")}>'
            f'  <w:bottom w:val="single" w:sz="6" w:space="1" w:color="444444"/>'
            f'</w:pBdr>'
        )
    )


def build_docx_from_pages(
    pages_markdown: list[tuple[int, str]],
    output_path: Path,
    *,
    font_name: str = "Times New Roman",
    preserve_page_breaks: bool = False,
    crop_figure_fn: Optional[Callable[[int, float, float, float, float], Optional[Path]]] = None,
) -> BuildStats:
    """Build a native Word .docx from per-page Markdown+LaTeX strings and optional figure cropper."""
    doc = Document()
    _configure_document(doc, font_name=font_name)
    stats = BuildStats()

    for page_pos, (page_index, md_text) in enumerate(pages_markdown):
        if page_pos > 0 and preserve_page_breaks:
            doc.add_page_break()

        lines = md_text.replace("\r\n", "\n").split("\n")
        i = 0
        n = len(lines)

        while i < n:
            raw = lines[i]
            stripped = raw.strip()

            if not stripped:
                i += 1
                continue

            # Fenced code block
            if stripped.startswith("```"):
                code_lines = []
                i += 1
                while i < n and not lines[i].strip().startswith("```"):
                    code_lines.append(lines[i])
                    i += 1
                i += 1  # consume closing ```
                p = doc.add_paragraph()
                p.paragraph_format.left_indent = Cm(0.5)
                p.paragraph_format.space_before = Pt(3)
                p.paragraph_format.space_after = Pt(5)
                r = p.add_run("\n".join(code_lines))
                _set_run_font(r, "Consolas", size_pt=10)
                continue

            # Display math block $$ ... $$ (single-line or multi-line)
            if stripped.startswith("$$"):
                if stripped.endswith("$$") and len(stripped) > 4:
                    eq_content = stripped[2:-2].strip()
                    i += 1
                else:
                    eq_lines = [stripped[2:]]
                    i += 1
                    while i < n and "$$" not in lines[i]:
                        eq_lines.append(lines[i])
                        i += 1
                    if i < n:
                        eq_lines.append(lines[i].split("$$", 1)[0])
                        i += 1
                    eq_content = "\n".join(eq_lines).strip()

                if eq_content:
                    p = doc.add_paragraph()
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p.paragraph_format.space_before = Pt(4)
                    p.paragraph_format.space_after = Pt(6)
                    p._p.append(latex_to_omath_para(eq_content, size_pt=12.0))
                    stats.equations_count += 1
                continue

            # Horizontal rule
            if HR_RE.match(stripped):
                _add_horizontal_rule(doc)
                i += 1
                continue

            # Cropped figure directive: ![caption](crop:ymin,xmin,ymax,xmax)
            crop_match = CROP_IMAGE_RE.match(stripped)
            if crop_match and crop_figure_fn is not None:
                caption = crop_match.group(1).strip()
                coords = tuple(float(crop_match.group(k)) for k in range(2, 6))
                img_path = crop_figure_fn(page_index, *coords)
                if img_path and img_path.exists():
                    p_img = doc.add_paragraph()
                    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p_img.paragraph_format.space_before = Pt(6)
                    p_img.paragraph_format.space_after = Pt(3 if caption else 8)
                    # Fit cleanly within 14.5 cm content width
                    p_img.add_run().add_picture(str(img_path), width=Cm(13.5))
                    stats.figures_cropped += 1
                    if caption:
                        p_cap = doc.add_paragraph()
                        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        p_cap.paragraph_format.space_before = Pt(0)
                        p_cap.paragraph_format.space_after = Pt(8)
                        _add_inline_content(p_cap, caption, stats, font_name=font_name, size_pt=10.5, base_italic=True)
                i += 1
                continue

            # Markdown table block
            if "|" in stripped and i + 1 < n and TABLE_SEP_RE.match(lines[i + 1].strip()):
                tbl_lines = [stripped]
                i += 1
                while i < n and "|" in lines[i].strip() and lines[i].strip():
                    tbl_lines.append(lines[i].strip())
                    i += 1
                _add_markdown_table(doc, tbl_lines, stats, font_name=font_name)
                continue

            # Heading (# to ####)
            h_match = HEADING_RE.match(stripped)
            if h_match:
                level = min(len(h_match.group(1)), 4)
                sz = {1: 16.0, 2: 14.0, 3: 12.5, 4: 12.0}[level]
                p = doc.add_paragraph(style=f"Heading {level}")
                _add_inline_content(p, h_match.group(2).strip(), stats, font_name=font_name, size_pt=sz, base_bold=True)
                i += 1
                continue

            # Bullet list item
            b_match = BULLET_RE.match(raw)
            if b_match:
                indent_level = min(len(b_match.group(1)) // 2, 3)
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                left_cm = 1.0 + indent_level * 0.6
                p.paragraph_format.left_indent = Cm(left_cm)
                p.paragraph_format.first_line_indent = Cm(-0.45)
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(3)
                p.paragraph_format.line_spacing = 1.15
                p.paragraph_format.tab_stops.add_tab_stop(Cm(left_cm))
                r_b = p.add_run("•\t")
                _set_run_font(r_b, font_name, size_pt=12.0)
                _add_inline_content(p, b_match.group(2).strip(), stats, font_name=font_name, size_pt=12.0)
                i += 1
                continue

            # Numbered list item
            num_match = NUMBERED_RE.match(raw)
            if num_match:
                indent_level = min(len(num_match.group(1)) // 2, 3)
                label = num_match.group(2)
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                left_cm = 1.1 + indent_level * 0.6
                p.paragraph_format.left_indent = Cm(left_cm)
                p.paragraph_format.first_line_indent = Cm(-0.65)
                p.paragraph_format.space_before = Pt(3)
                p.paragraph_format.space_after = Pt(4)
                p.paragraph_format.line_spacing = 1.15
                p.paragraph_format.tab_stops.add_tab_stop(Cm(left_cm))
                r_n = p.add_run(f"{label}\t")
                _set_run_font(r_n, font_name, size_pt=12.0)
                _add_inline_content(p, num_match.group(3).strip(), stats, font_name=font_name, size_pt=12.0)
                i += 1
                continue

            # Regular paragraph: merge consecutive plain text lines until blank or block starter
            para_lines = [stripped]
            i += 1
            while i < n:
                nxt = lines[i].strip()
                if (
                    not nxt
                    or nxt.startswith(("$$", "```", "#"))
                    or HR_RE.match(nxt)
                    or CROP_IMAGE_RE.match(nxt)
                    or BULLET_RE.match(lines[i])
                    or NUMBERED_RE.match(lines[i])
                    or ("|" in nxt and i + 1 < n and TABLE_SEP_RE.match(lines[i + 1].strip()))
                ):
                    break
                para_lines.append(nxt)
                i += 1

            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(5)
            p.paragraph_format.line_spacing = 1.15
            _add_inline_content(p, " ".join(para_lines), stats, font_name=font_name, size_pt=12.0)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return stats
