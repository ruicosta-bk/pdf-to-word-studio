from pathlib import Path
from PIL import Image
from docx import Document

from backend.converters.math_omml import M_NS
from backend.converters.md_to_docx import build_docx_from_pages


SAMPLE_MD = """# UNIT 2: HEAT OF REACTION

## I. Experimental Results

The enthalpy is calculated using $\\Delta H = -Q / n$ where $n = 0.025\\text{ mol}$.

$$
Q = (m_0 c_0 + m c)\\left(t_3 - \\frac{t_1 + t_2}{2}\\right) = 283.185\\text{ cal}
$$

| Temperature (°C) | First Time | Second Time |
| --- | --- | --- |
| $t_1$ | 28.5 | |
| $t_2$ | 29.0 | |

- Heat loss to surroundings in **calorimeter** (`m0c0`).
- Moisture absorbed by CuSO<sub>4</sub>.

1) **Question:** Explain H<sup>+</sup> + OH<sup>-</sup> reaction.

![Titration curve](crop:100,100,500,800)
"""


def test_build_docx_from_pages_creates_valid_word_with_omml_and_figure(tmp_path: Path):
    dummy_img = tmp_path / "fig.png"
    Image.new("RGB", (200, 120), color=(30, 64, 175)).save(dummy_img)

    out_docx = tmp_path / "out.docx"
    stats = build_docx_from_pages(
        [(0, SAMPLE_MD)],
        out_docx,
        crop_figure_fn=lambda _p, _y0, _x0, _y1, _x1: dummy_img,
    )

    assert out_docx.exists()
    assert stats.equations_count >= 4
    assert stats.figures_cropped == 1

    # Re-open with python-docx and inspect XML structures
    doc = Document(str(out_docx))
    assert len(doc.tables) == 1
    assert len(doc.tables[0].rows) == 3
    assert len(doc.inline_shapes) == 1

    body_xml = doc.element.body
    omaths = body_xml.findall(f".//{{{M_NS}}}oMath")
    omath_paras = body_xml.findall(f".//{{{M_NS}}}oMathPara")
    assert len(omaths) >= 4
    assert len(omath_paras) == 1
