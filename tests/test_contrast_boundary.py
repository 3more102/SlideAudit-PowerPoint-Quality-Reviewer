"""Exercise real PowerPoint runs just below and above each contrast boundary."""

from io import BytesIO
import re

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt
import pytest

from reviewer import review_pptx


@pytest.mark.parametrize("size, color, threshold, below", [
    (18, (226, 41, 80), 4.5, True),
    (18, (51, 134, 80), 4.5, False),
    (24, (236, 112, 80), 3.0, True),
    (24, (217, 125, 80), 3.0, False),
])
def test_rgb_contrast_thresholds_do_not_round_up(size, color, threshold, below):
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(255, 255, 255)
    shape = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1))
    shape.text = "Threshold test"
    font = shape.text_frame.paragraphs[0].runs[0].font
    font.size = Pt(size)
    font.color.rgb = RGBColor(*color)
    out = BytesIO()
    deck.save(out)
    audited = review_pptx(out.getvalue()).slides[0]
    assert audited.metrics["contrast_runs_checked"] == 1
    contrast = [item for item in audited.findings if item.category == "Contrast"]
    assert bool(contrast) is below
    if below:
        match = re.search(r"contrast ([\d.]+):1", contrast[0].evidence)
        assert match and float(match[1]) < threshold
