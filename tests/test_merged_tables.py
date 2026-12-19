from io import BytesIO
import unittest

from pptx import Presentation
from pptx.util import Inches, Pt

from reviewer import review_pptx


class MergedTableAuditTests(unittest.TestCase):
    def evaluate(self, ends):
        deck = Presentation()
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        table = slide.shapes.add_table(2, 3, Inches(1), Inches(2),
                                       Inches(7), Inches(2)).table
        origin = table.cell(0, 0)
        origin.merge(table.cell(*ends))
        origin.text = "Visible content"
        origin.text_frame.paragraphs[0].runs[0].font.size = Pt(24)
        right = table.cell(0, 2)
        right.text = "Standalone cell"
        right.text_frame.paragraphs[0].runs[0].font.size = Pt(20)
        for cell in table.iter_cells():
            if cell.is_spanned:
                # Merged descendants may retain XML text; only the origin displays.
                cell.text = "hidden " * 95
                cell.text_frame.paragraphs[0].runs[0].font.size = Pt(4)
        buffer = BytesIO()
        deck.save(buffer)
        return review_pptx(buffer.getvalue()).slides[0]

    def test_hidden_row_and_column_cells_do_not_add_visible_words(self):
        slide = self.evaluate((1, 1))
        self.assertEqual(slide.metrics["word_count"], 4)
        self.assertFalse(any(item.category == "Content density" for item in slide.findings))

    def test_merge_origin_and_unmerged_cell_keep_their_explicit_fonts(self):
        slide = self.evaluate((0, 1))
        self.assertEqual(slide.metrics["explicit_font_runs"], 2)
        self.assertEqual(slide.metrics["min_explicit_font_pt"], 20)
        self.assertFalse(any(item.headline == "Text under 14 pt" for item in slide.findings))
