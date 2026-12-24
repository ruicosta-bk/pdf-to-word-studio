import pytest
from lxml import etree

from backend.converters.math_omml import M_NS, W_NS, latex_to_omath, latex_to_omath_para


def _local(tag: str) -> str:
    return tag.split("}", 1)[-1]


def _assert_omml_run_order(root: etree._Element) -> None:
    """Verify every <m:r> strictly orders <m:rPr> before <w:rPr> before <m:t>."""
    for mr in root.findall(f".//{{{M_NS}}}r"):
        child_tags = [_local(c.tag) for c in mr]
        order = {"rPr": 0, "t": 2}
        # Disambiguate m:rPr vs w:rPr
        ranks = []
        for c in mr:
            if c.tag == f"{{{M_NS}}}rPr":
                ranks.append(0)
            elif c.tag == f"{{{W_NS}}}rPr":
                ranks.append(1)
            elif c.tag == f"{{{M_NS}}}t":
                ranks.append(2)
            else:
                ranks.append(order.get(_local(c.tag), 99))
        assert ranks == sorted(ranks), f"Invalid OMML <m:r> child order: {child_tags}"


@pytest.mark.parametrize(
    "latex,expected_tags",
    [
        (r"\Delta H = \frac{-Q}{n} = \frac{-283.185}{0.025}", ["f", "num", "den"]),
        (r"m_1 = \log_2\left(\frac{\Delta t_{11}}{\Delta t_{12}}\right) \approx 1.032", ["sSub", "f", "d"]),
        (r"v = k[\text{Na}_2\text{S}_2\text{O}_3]^m[\text{H}_2\text{SO}_4]^n", ["sSub", "sSup"]),
        (r"\sqrt{a^2 + b^2}", ["rad", "sSup"]),
        (r"\sum_{i=1}^{n} x_i", ["nary", "sSub"]),
        (r"\begin{pmatrix} 1 & 2 \\ 3 & 4 \end{pmatrix}", ["m", "mr"]),
        (r"\ce{CuSO4 + 5H2O -> CuSO4.5H2O}", ["sSub"]),
    ],
)
def test_latex_to_omath_structures(latex, expected_tags):
    omath = latex_to_omath(latex)
    assert omath.tag == f"{{{M_NS}}}oMath"
    _assert_omml_run_order(omath)
    present_tags = {_local(el.tag) for el in omath.iter()}
    for tag in expected_tags:
        assert tag in present_tags, f"Expected <m:{tag}> in OMML for: {latex}"


def test_latex_to_omath_para_centered():
    omp = latex_to_omath_para(r"Q = (m_0 c_0 + mc)(t_2 - t_1)")
    assert omp.tag == f"{{{M_NS}}}oMathPara"
    jc = omp.find(f"./{{{M_NS}}}oMathParaPr/{{{M_NS}}}jc")
    assert jc is not None and jc.get(f"{{{M_NS}}}val") == "center"
    _assert_omml_run_order(omp)


def test_malformed_latex_falls_back_gracefully():
    omath = latex_to_omath(r"\frac{1}{2 \unclosed \Delta \rightarrow")
    assert omath.tag == f"{{{M_NS}}}oMath"
    text = "".join(omath.itertext())
    assert "Δ" in text and "→" in text
    _assert_omml_run_order(omath)
