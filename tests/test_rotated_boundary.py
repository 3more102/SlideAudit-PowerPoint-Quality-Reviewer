"""PowerPoint rotation coverage for the slide-boundary finding."""

from io import BytesIO

from pptx import Presentation
from pptx.util import Inches
import pytest

from reviewer import review_pptx


@pytest.mark.parametrize("left, top, width, height, angle, crosses", [
    (2, 0.5, 4, 2, 90, True),   # Unrotated box fits; rotated box extends above.
    (-1, 3, 4, 1, 90, False),  # Unrotated box clips left; rotated box fits.
    (7.7, 3, 2, 4, 45, True),  # A diagonal corner crosses the right edge.
    (2, 1, 4, 2, 90, False),   # Rotated shape exactly touches the top.
    (-1, 3, 4, 1, 0, True),    # Existing axis-aligned warning remains.
])
def test_slide_boundary_uses_rotated_geometry(left, top, width, height, angle, crosses):
    deck = Presentation()
    deck.slide_width = Inches(10)
    deck.slide_height = Inches(8)
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    shape = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    shape.name = "Rotated label"
    shape.text = "Inspect the frame"
    shape.rotation = angle
    buffer = BytesIO()
    deck.save(buffer)
    result = review_pptx(buffer.getvalue()).slides[0]
    findings = [item for item in result.findings if item.headline == "Content extends outside slide"]
    assert [item.shape for item in findings] == (["Rotated label"] if crosses else [])
