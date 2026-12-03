"""Regression checks for the v1 figure conventions. No Office processes required."""

import json
import sys
import tempfile
import unittest
from pathlib import Path
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
EXAMPLE = ROOT / "示例"
sys.path.insert(0, str(ROOT / "mo-print-point" / "scripts"))

from plot_spectra import prepare
from ppt_export import write_ppt
from vector_base import write_base
from pptx import Presentation
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.oxml.ns import qn


class TestV1(unittest.TestCase):
    def setUp(self):
        self.spec = json.loads((EXAMPLE / "绘图配置.json").read_text("utf-8"))["panels"][0]
        self.spec["file"] = str(EXAMPLE / self.spec["file"])
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        # An isolated deep notch exercises clipping and upper-third placement.
        self.csv = self.folder / "dip.csv"
        self.csv.write_text("lambda_nm,A_dB,B_dB\n" + "\n".join(
            f"{1400 + 10*i},{-39 if i == 10 else -9},{-7 - i % 3}"
            for i in range(31)), encoding="utf-8")

    def assert_ticks(self, axis):
        ticks = axis["ticks"]
        self.assertIn(len(ticks), (5, 6, 7))
        self.assertEqual([ticks[0], ticks[-1]], axis["limits"])
        step = ticks[1] - ticks[0]
        self.assertGreater(step, 0)
        for a, b in zip(ticks, ticks[1:]):
            self.assertAlmostEqual(b - a, step)

    def test_auto_axes_keep_body_high_and_show_narrow_dip(self):
        spec = dict(self.spec, file=str(self.csv))
        del spec["ylim"]
        panel, = prepare({"panels": [spec]}, self.folder)
        for axis in ("xaxis", "yaxis"):
            self.assert_ticks(panel[axis])
        lo, hi = panel["yaxis"]["limits"]
        upper_third = lo + (hi - lo) * 2 / 3
        self.assertLessEqual(lo, -39)
        self.assertLess(-39, upper_third)
        self.assertLessEqual(upper_third, -9)
        self.assertGreaterEqual(hi, -7)

    def test_shared_axes_preserve_example_ticks_and_lower_panel(self):
        self.csv.write_text("lambda_nm,A_dB,B_dB\n1400,-39,-41\n1700,-40,-42\n", encoding="utf-8")
        second = dict(self.spec, file=str(self.csv))
        del second["ylim"]
        panels = prepare({"panels": [self.spec, second], "share_x": True, "share_y": True}, self.folder)
        for panel in panels:
            self.assertEqual(panel["xaxis"]["ticks"], list(range(1400, 1701, 50)))
            self.assertEqual(panel["yaxis"]["ticks"], list(range(-50, 1, 10)))
            self.assertEqual(panel["yaxis"]["limits"], [-50, 0])
        self.assertEqual(panels[1]["series"][1]["y"], [-41, -42])

    def test_ppt_rebuild_has_vector_and_four_editable_textboxes(self):
        panels = prepare({"panels": [self.spec]}, self.folder)
        svg = write_base(panels[0], self.folder / "panel.svg")
        slide = Presentation(write_ppt(panels, [svg], self.folder / "figure.pptx")).slides[0]
        boxes = [shape for shape in slide.shapes if shape.has_text_frame]
        self.assertCountEqual([s.text for s in boxes],
                              ["Core A", "Core B", "Wavelength (nm)", "Transmission (dB)"])
        for box in boxes:
            self.assertEqual(box.text_frame.auto_size, MSO_AUTO_SIZE.NONE)
            self.assertEqual(box.text_frame.paragraphs[0].runs[0].font.name, "Times New Roman")
        svg_link, = slide._element.xpath("//*[local-name()='svgBlip']")
        embedded = slide.part.related_part(svg_link.get(qn("r:embed"))).blob
        self.assertEqual(embedded, svg.read_bytes())
        root = ET.fromstring(embedded)
        self.assertTrue(root.findall(".//{http://www.w3.org/2000/svg}path"))
        self.assertFalse(root.findall(".//{http://www.w3.org/2000/svg}image"))


if __name__ == "__main__":
    unittest.main()
