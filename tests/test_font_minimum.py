"""Minimum content font-size checks for the Huawei wrapper."""
import unittest
from xml.etree import ElementTree as ET

from pptx import Presentation
from pptx.util import Pt

from scripts.huawei import inspect_pptx_font_sizes, inspect_svg_font_sizes


def svg(body):
    return ET.fromstring(f'<svg xmlns="http://www.w3.org/2000/svg">{body}</svg>')


class SvgFontFloor(unittest.TestCase):
    def test_accepts_10pt_boundary(self):
        inspect_svg_font_sizes(svg('<text font-size="13.33">文字</text>'), 1)

    def test_rejects_9pt_text(self):
        with self.assertRaisesRegex(ValueError, "10pt"):
            inspect_svg_font_sizes(svg('<text font-size="12">文字</text>'), 1)

    def test_inherits_group_size(self):
        inspect_svg_font_sizes(svg('<g font-size="14"><text>文字</text></g>'), 1)
        with self.assertRaisesRegex(ValueError, "10pt"):
            inspect_svg_font_sizes(svg('<g font-size="12"><text>文字</text></g>'), 1)

    def test_rejects_small_tspan(self):
        with self.assertRaisesRegex(ValueError, "10pt"):
            inspect_svg_font_sizes(
                svg('<text font-size="14">大<tspan font-size="12">小</tspan></text>'), 1
            )


class PptxFontFloor(unittest.TestCase):
    def test_rejects_run_below_10pt(self):
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        run = slide.shapes.add_textbox(0, 0, 200, 80).text_frame.paragraphs[0].add_run()
        run.text = "内容"
        run.font.size = Pt(9)
        with self.assertRaisesRegex(ValueError, "10pt"):
            inspect_pptx_font_sizes(slide, 1)
        run.font.size = Pt(10)
        inspect_pptx_font_sizes(slide, 1)


if __name__ == "__main__":
    unittest.main()
