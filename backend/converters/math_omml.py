"""Pure-Python LaTeX -> MathML -> Office Math Markup Language (OMML) converter.

Generates ISO/IEC 29500-1 compliant <m:oMath> and <m:oMathPara> elements for
python-docx without external binaries (no Pandoc or Microsoft Word required).
"""

from __future__ import annotations

import re
from typing import Optional
from lxml import etree
import latex2mathml.converter

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"

BIG_NARY_OPS = {"∑", "∏", "∐", "∫", "∬", "∭", "∮", "⋃", "⋂", "⋁", "⋀", "⨁", "⨂"}
ACCENT_CHARS = {"^", "ˆ", "˜", "~", "¯", "ˉ", "˙", "¨", "→", "⃗", "ˇ", "˘", "ˊ", "ˋ"}
OPEN_DELIMS = {"(", "[", "{", "|", "‖", "⟨", "⌊", "⌈"}
CLOSE_DELIMS = {")", "]", "}", "|", "‖", "⟩", "⌋", "⌉"}
MATCHING_DELIMS = {"(": ")", "[": "]", "{": "}", "|": "|", "‖": "‖", "⟨": "⟩", "⌊": "⌋", "⌈": "⌉"}


def _m(tag: str) -> etree._Element:
    return etree.Element(f"{{{M_NS}}}{tag}")


def _w(tag: str) -> etree._Element:
    return etree.Element(f"{{{W_NS}}}{tag}")


def _local(tag: str) -> str:
    return tag.split("}", 1)[-1] if "}" in tag else tag


def _make_run_rpr(size_pt: float = 12.0, bold: bool = False) -> etree._Element:
    rpr = _w("rPr")
    rfonts = _w("rFonts")
    rfonts.set(f"{{{W_NS}}}ascii", "Cambria Math")
    rfonts.set(f"{{{W_NS}}}hAnsi", "Cambria Math")
    rpr.append(rfonts)
    if bold:
        rpr.append(_w("b"))
    half_pts = str(int(round(size_pt * 2)))
    sz = _w("sz")
    sz.set(f"{{{W_NS}}}val", half_pts)
    rpr.append(sz)
    szcs = _w("szCs")
    szcs.set(f"{{{W_NS}}}val", half_pts)
    rpr.append(szcs)
    return rpr


def make_math_run(
    text: str,
    *,
    normal: bool = False,
    size_pt: float = 12.0,
    bold: bool = False,
) -> etree._Element:
    """Build a schema-valid <m:r> element (<m:rPr> before <w:rPr> before <m:t>)."""
    r = _m("r")
    if normal:
        mrpr = _m("rPr")
        mrpr.append(_m("nor"))
        r.append(mrpr)
    r.append(_make_run_rpr(size_pt=size_pt, bold=bold))
    t = _m("t")
    if text.startswith(" ") or text.endswith(" ") or "  " in text:
        t.set(f"{{{XML_NS}}}space", "preserve")
    t.text = text
    r.append(t)
    return r


def _preprocess_latex(latex: str) -> str:
    """Normalize common LaTeX/chemistry macros that latex2mathml may struggle with."""
    s = latex.strip()
    # Strip outer $ / $$ / \[ \] / \( \) if passed accidentally
    s = re.sub(r"^\$\$|\$\$$", "", s).strip()
    s = re.sub(r"^\$|\$$", "", s).strip()
    s = re.sub(r"^\\\[|\\\]$", "", s).strip()
    s = re.sub(r"^\\\(|\\\)$", "", s).strip()

    # Basic \ce{...} support for common chemical formulas if emitted by LLMs
    def _expand_ce(match: re.Match[str]) -> str:
        inner = match.group(1)
        inner = inner.replace("->", r"\rightarrow ")
        inner = inner.replace("<=>", r"\rightleftharpoons ")
        inner = re.sub(r"\.(?=\d)", lambda _: r" \cdot ", inner)
        inner = re.sub(r"([A-Za-z\)])(\d+)", r"\1_{\2}", inner)
        return rf"\mathrm{{{inner}}}"

    s = re.sub(r"\\ce\{([^{}]+)\}", _expand_ce, s)
    s = s.replace(r"\implies", r"\Rightarrow")
    s = s.replace(r"\iff", r"\Leftrightarrow")
    s = s.replace(r"\dfrac", r"\frac")
    s = s.replace(r"\tfrac", r"\frac")
    s = s.replace(r"\operatorname", r"\mathrm")
    s = s.replace(r"\bm", r"\mathbf")
    s = s.replace(r"\boldsymbol", r"\mathbf")
    s = s.replace(r"\degree", r"^\circ")
    s = s.replace(r"\celsius", r"^\circ\text{C}")
    # Clean \left. or \right. invisible delimiters
    s = s.replace(r"\left.", "").replace(r"\right.", "")
    return s


def _fallback_unicode_text(latex: str) -> str:
    """Best-effort plain Unicode fallback when MathML conversion fails on malformed LaTeX."""
    replacements = [
        (r"\Delta", "Δ"), (r"\alpha", "α"), (r"\beta", "β"), (r"\gamma", "γ"),
        (r"\theta", "θ"), (r"\lambda", "λ"), (r"\mu", "μ"), (r"\pi", "π"),
        (r"\sigma", "σ"), (r"\omega", "ω"), (r"\Omega", "Ω"), (r"\infty", "∞"),
        (r"\rightarrow", "→"), (r"\to", "→"), (r"\Rightarrow", "⇒"),
        (r"\leftarrow", "←"), (r"\leftrightarrow", "↔"), (r"\downarrow", "↓"),
        (r"\uparrow", "↑"), (r"\approx", "≈"), (r"\neq", "≠"), (r"\ne", "≠"),
        (r"\leq", "≤"), (r"\le", "≤"), (r"\geq", "≥"), (r"\ge", "≥"),
        (r"\pm", "±"), (r"\times", "×"), (r"\cdot", "·"), (r"\sim", "∼"),
        (r"\circ", "°"), (r"\%", "%"), (r"\quad", "  "), (r"\qquad", "    "),
    ]
    out = latex
    for src, dst in replacements:
        out = out.replace(src, dst)
    out = re.sub(r"\\(?:text|mathrm|mathbf|mathit)\{([^{}]*)\}", r"\1", out)
    return out.strip()


def _convert_children(nodes: list[etree._Element], size_pt: float, bold: bool) -> list[etree._Element]:
    """Convert a sequence of MathML sibling nodes into OMML elements, collapsing fenced delimiters."""
    result: list[etree._Element] = []
    i = 0
    n = len(nodes)
    while i < n:
        node = nodes[i]
        tag = _local(node.tag)
        # Detect stretchy/fence delimiter pair <mo fence="true">(</mo> ... <mo fence="true">)</mo>
        if tag == "mo" and (node.text or "").strip() in OPEN_DELIMS and node.get("stretchy") != "false":
            open_ch = (node.text or "").strip()
            expected_close = MATCHING_DELIMS.get(open_ch)
            depth = 1
            j = i + 1
            matched = -1
            while j < n:
                t_j = _local(nodes[j].tag)
                txt_j = (nodes[j].text or "").strip()
                if t_j == "mo" and txt_j == open_ch and open_ch != expected_close:
                    depth += 1
                elif t_j == "mo" and txt_j == expected_close:
                    depth -= 1
                    if depth == 0:
                        matched = j
                        break
                j += 1
            if matched != -1 and matched > i + 1:
                inner_nodes = nodes[i + 1 : matched]
                # Use <m:d> auto-sizing delimiters cleanly
                d = _m("d")
                dpr = _m("dPr")
                beg = _m("begChr")
                beg.set(f"{{{M_NS}}}val", open_ch)
                end = _m("endChr")
                end.set(f"{{{M_NS}}}val", expected_close or ")")
                dpr.append(beg)
                dpr.append(end)
                d.append(dpr)
                e = _m("e")
                for child_omml in _convert_children(inner_nodes, size_pt, bold):
                    e.append(child_omml)
                d.append(e)
                result.append(d)
                i = matched + 1
                continue

        result.extend(_convert_node(node, size_pt, bold))
        i += 1
    return result


def _append_all(parent: etree._Element, elems: list[etree._Element]) -> None:
    for el in elems:
        parent.append(el)


def _convert_node(node: etree._Element, size_pt: float, bold: bool) -> list[etree._Element]:
    tag = _local(node.tag)
    children = list(node)
    text = node.text or ""

    if tag in ("math", "mrow", "mstyle", "mpadded", "merror", "semantics"):
        is_bold = bold or ("bold" in (node.get("mathvariant") or ""))
        return _convert_children(children, size_pt, is_bold)

    if tag == "annotation":
        return []

    if tag == "mi":
        variant = node.get("mathvariant", "")
        is_bold = bold or ("bold" in variant)
        # Single Latin letter = italic variable; multi-char (sin, log, cos) or normal variant = upright
        is_normal = (
            variant in ("normal", "bold")
            or len(text.strip()) > 1
            or text.strip() in ("Δ", "Ω", "Σ", "Π", "Γ", "Λ", "Φ", "Ψ")
        )
        return [make_math_run(text, normal=is_normal, size_pt=size_pt, bold=is_bold)] if text else []

    if tag == "mn":
        return [make_math_run(text, normal=True, size_pt=size_pt, bold=bold)] if text else []

    if tag == "mo":
        op = text
        if not op:
            return []
        # Normalize ASCII minus inside math; keep normal=False so Word applies native math operator spacing
        if op == "-":
            op = "−"
        return [make_math_run(op, normal=False, size_pt=size_pt, bold=bold)]

    if tag == "mtext":
        return [make_math_run(text, normal=True, size_pt=size_pt, bold=bold)] if text else []

    if tag == "mspace":
        return [make_math_run(" ", normal=True, size_pt=size_pt, bold=bold)]

    if tag == "mfrac" and len(children) >= 2:
        f = _m("f")
        fpr = _m("fPr")
        ftype = _m("type")
        ftype.set(f"{{{M_NS}}}val", "bar")
        fpr.append(ftype)
        f.append(fpr)
        num = _m("num")
        _append_all(num, _convert_node(children[0], size_pt, bold))
        den = _m("den")
        _append_all(den, _convert_node(children[1], size_pt, bold))
        f.append(num)
        f.append(den)
        return [f]

    if tag == "msub" and len(children) >= 2:
        el = _m("sSub")
        e = _m("e")
        _append_all(e, _convert_node(children[0], size_pt, bold))
        sub = _m("sub")
        _append_all(sub, _convert_node(children[1], size_pt, bold))
        el.append(e)
        el.append(sub)
        return [el]

    if tag == "msup" and len(children) >= 2:
        el = _m("sSup")
        e = _m("e")
        _append_all(e, _convert_node(children[0], size_pt, bold))
        sup = _m("sup")
        _append_all(sup, _convert_node(children[1], size_pt, bold))
        el.append(e)
        el.append(sup)
        return [el]

    if tag == "msubsup" and len(children) >= 3:
        base_txt = "".join(children[0].itertext()).strip()
        if base_txt in BIG_NARY_OPS:
            return [_build_nary(base_txt, children[1], children[2], size_pt, bold)]
        el = _m("sSubSup")
        e = _m("e")
        _append_all(e, _convert_node(children[0], size_pt, bold))
        sub = _m("sub")
        _append_all(sub, _convert_node(children[1], size_pt, bold))
        sup = _m("sup")
        _append_all(sup, _convert_node(children[2], size_pt, bold))
        el.append(e)
        el.append(sub)
        el.append(sup)
        return [el]

    if tag == "msqrt":
        rad = _m("rad")
        radpr = _m("radPr")
        dh = _m("degHide")
        dh.set(f"{{{M_NS}}}val", "1")
        radpr.append(dh)
        rad.append(radpr)
        rad.append(_m("deg"))
        e = _m("e")
        _append_all(e, _convert_children(children, size_pt, bold))
        rad.append(e)
        return [rad]

    if tag == "mroot" and len(children) >= 2:
        rad = _m("rad")
        deg = _m("deg")
        _append_all(deg, _convert_node(children[1], size_pt, bold))
        e = _m("e")
        _append_all(e, _convert_node(children[0], size_pt, bold))
        rad.append(deg)
        rad.append(e)
        return [rad]

    if tag == "mover" and len(children) >= 2:
        over_txt = "".join(children[1].itertext()).strip()
        if over_txt in ("¯", "ˉ", "‾", "_"):
            bar = _m("bar")
            bpr = _m("barPr")
            pos = _m("pos")
            pos.set(f"{{{M_NS}}}val", "top")
            bpr.append(pos)
            bar.append(bpr)
            e = _m("e")
            _append_all(e, _convert_node(children[0], size_pt, bold))
            bar.append(e)
            return [bar]
        if over_txt in ACCENT_CHARS:
            acc = _m("acc")
            apr = _m("accPr")
            ch = _m("chr")
            ch.set(f"{{{M_NS}}}val", over_txt)
            apr.append(ch)
            acc.append(apr)
            e = _m("e")
            _append_all(e, _convert_node(children[0], size_pt, bold))
            acc.append(e)
            return [acc]
        lim = _m("limUpp")
        e = _m("e")
        _append_all(e, _convert_node(children[0], size_pt, bold))
        l_el = _m("lim")
        _append_all(l_el, _convert_node(children[1], size_pt, bold))
        lim.append(e)
        lim.append(l_el)
        return [lim]

    if tag == "munder" and len(children) >= 2:
        lim = _m("limLow")
        e = _m("e")
        _append_all(e, _convert_node(children[0], size_pt, bold))
        l_el = _m("lim")
        _append_all(l_el, _convert_node(children[1], size_pt, bold))
        lim.append(e)
        lim.append(l_el)
        return [lim]

    if tag == "munderover" and len(children) >= 3:
        base_txt = "".join(children[0].itertext()).strip()
        if base_txt in BIG_NARY_OPS:
            return [_build_nary(base_txt, children[1], children[2], size_pt, bold)]
        # Nest limLow inside limUpp
        inner = _m("limLow")
        e_in = _m("e")
        _append_all(e_in, _convert_node(children[0], size_pt, bold))
        l_in = _m("lim")
        _append_all(l_in, _convert_node(children[1], size_pt, bold))
        inner.append(e_in)
        inner.append(l_in)

        outer = _m("limUpp")
        e_out = _m("e")
        e_out.append(inner)
        l_out = _m("lim")
        _append_all(l_out, _convert_node(children[2], size_pt, bold))
        outer.append(e_out)
        outer.append(l_out)
        return [outer]

    if tag == "mfenced":
        d = _m("d")
        dpr = _m("dPr")
        beg = _m("begChr")
        beg.set(f"{{{M_NS}}}val", node.get("open", "("))
        end = _m("endChr")
        end.set(f"{{{M_NS}}}val", node.get("close", ")"))
        dpr.append(beg)
        dpr.append(end)
        d.append(dpr)
        e = _m("e")
        _append_all(e, _convert_children(children, size_pt, bold))
        d.append(e)
        return [d]

    if tag == "mtable":
        m = _m("m")
        for row_node in children:
            if _local(row_node.tag) != "mtr":
                continue
            mr = _m("mr")
            for cell_node in list(row_node):
                if _local(cell_node.tag) != "mtd":
                    continue
                e = _m("e")
                _append_all(e, _convert_children(list(cell_node), size_pt, bold))
                mr.append(e)
            m.append(mr)
        return [m]

    # Unknown MathML tag: recurse into children or emit plain text
    if children:
        return _convert_children(children, size_pt, bold)
    if text.strip():
        return [make_math_run(text, normal=True, size_pt=size_pt, bold=bold)]
    return []


def _build_nary(
    op_char: str,
    sub_node: Optional[etree._Element],
    sup_node: Optional[etree._Element],
    size_pt: float,
    bold: bool,
) -> etree._Element:
    nary = _m("nary")
    npr = _m("naryPr")
    ch = _m("chr")
    ch.set(f"{{{M_NS}}}val", op_char)
    npr.append(ch)
    if sub_node is None:
        sh = _m("subHide")
        sh.set(f"{{{M_NS}}}val", "1")
        npr.append(sh)
    if sup_node is None:
        suh = _m("supHide")
        suh.set(f"{{{M_NS}}}val", "1")
        npr.append(suh)
    nary.append(npr)

    sub = _m("sub")
    if sub_node is not None:
        _append_all(sub, _convert_node(sub_node, size_pt, bold))
    nary.append(sub)

    sup = _m("sup")
    if sup_node is not None:
        _append_all(sup, _convert_node(sup_node, size_pt, bold))
    nary.append(sup)

    # Empty operand placeholder (following siblings render naturally right after nary)
    e = _m("e")
    e.append(make_math_run(" ", normal=True, size_pt=size_pt, bold=bold))
    nary.append(e)
    return nary


def latex_to_omath(latex: str, *, size_pt: float = 12.0, bold: bool = False) -> etree._Element:
    """Convert a LaTeX math expression into an <m:oMath> element."""
    cleaned = _preprocess_latex(latex)
    omath = _m("oMath")
    if not cleaned:
        return omath
    try:
        mathml_str = latex2mathml.converter.convert(cleaned)
        mathml_root = etree.fromstring(mathml_str.encode("utf-8"))
        elems = _convert_node(mathml_root, size_pt=size_pt, bold=bold)
        if elems:
            _append_all(omath, elems)
            return omath
    except Exception:
        pass

    # Safe fallback so malformed LLM LaTeX never breaks document creation
    omath.append(make_math_run(_fallback_unicode_text(cleaned), normal=True, size_pt=size_pt, bold=bold))
    return omath


def latex_to_omath_para(latex: str, *, size_pt: float = 12.0) -> etree._Element:
    """Convert a display LaTeX expression into a centered <m:oMathPara> block."""
    omp = _m("oMathPara")
    pr = _m("oMathParaPr")
    jc = _m("jc")
    jc.set(f"{{{M_NS}}}val", "center")
    pr.append(jc)
    omp.append(pr)
    omp.append(latex_to_omath(latex, size_pt=size_pt))
    return omp
