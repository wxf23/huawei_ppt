"""Run from the skill root with python -m unittest discover -s tests."""
import json
from pathlib import Path
import shutil
import tempfile
import unittest
from zipfile import ZipFile

from scripts.huawei import ROOT, Presentation, build, validate, verify_text


class Delivery(unittest.TestCase):
    def setUp(self):
        self.fixture = ROOT / "tests/fixtures/generic-page"
        self.plan = json.loads((self.fixture / "outline.json").read_text())

    def test_one_source_page_cannot_expand(self):
        self.plan["slides"].append(dict(self.plan["slides"][0], slide=2))
        with self.assertRaisesRegex(ValueError, "最多输出一页"):
            validate(self.plan)
        self.plan["source_pages"] = 2
        with self.assertRaisesRegex(ValueError, "重复"):
            validate(self.plan)

    def test_missing_evidence(self):
        self.plan["evidence"]["E2"] = {
            "source": "未使用的示例证据",
            "type": "示例",
            "limit": "只用于测试未分配证据",
            "keep": ["未使用"],
        }
        with self.assertRaisesRegex(ValueError, "未分配"):
            validate(self.plan)

    def test_wrong_number(self):
        with self.assertRaisesRegex(ValueError, "45 分钟"):
            verify_text(["46 分钟"], ["45 分钟"], 1)

    def test_title_without_judgment(self):
        self.plan["slides"][0]["title"] = "复用已验证构建产物需求分析"
        with self.assertRaisesRegex(ValueError, "判断"):
            validate(self.plan)

    def test_native_chart_and_architecture(self):
        with tempfile.TemporaryDirectory() as tmp:
            work = Path(tmp)
            (work / "svg_output").mkdir()
            shutil.copy(ROOT / "tests/fixtures/chart.svg", work / "svg_output/01_测试.svg")
            self.plan["evidence"] = {"T": {"source": "合成测试", "type": "示意",
                                          "limit": "非实测", "keep": ["计算层", "存储层"]}}
            self.plan["slides"][0].update(
                title="示意数据中 B 是 A 的两倍", subtitle="", so_what="B 是 A 的两倍",
                charts=["示意柱图"], tables=[], kpis=[], annotations=[], caveats=[],
                evidence_ids=["T"], required_components=["metrics", "architecture"])
            (work / "outline.json").write_text(json.dumps(self.plan))
            build(work, "lock")
            build(work, "export")
            file = work / "exports/huawei.pptx"
            shapes = {s.name: s for s in Presentation(file).slides[0].shapes}
            self.assertEqual(tuple(shapes["metrics"].chart.series[0].values), (10, 20))
            self.assertGreaterEqual(len(shapes["architecture"].shapes), 3)
            with ZipFile(file) as z:
                self.assertTrue(any(f.endswith(".xlsx") for f in z.namelist()))

    def test_flow_node_frames_and_arrow_scale(self):
        from xml.etree import ElementTree as ET

        svg = next((self.fixture / "svg_output").glob("*.svg"))
        root = ET.parse(svg).getroot()
        nodes = []
        for group in root.iter():
            gid = group.get("id", "")
            if gid.startswith("node-"):
                nodes.append(gid)
                rects = [child for child in group if child.tag.endswith("rect")]
                self.assertEqual(len(rects), 1, gid)
                self.assertTrue(rects[0].get("stroke") and rects[0].get("stroke") != "none", gid)
        self.assertGreaterEqual(len(nodes), 3)
        markers = [el for el in root.iter() if el.tag.endswith("marker")]
        self.assertTrue(markers)
        for marker in markers:
            self.assertGreaterEqual(float(marker.get("markerWidth")), 4.6)

    def test_native_export(self):
        with tempfile.TemporaryDirectory() as tmp:
            work = Path(tmp)
            shutil.copy(self.fixture / "outline.json", work)
            shutil.copytree(self.fixture / "svg_output", work / "svg_output")
            build(work, "lock")
            build(work, "export")
            file = work / "exports/huawei.pptx"
            deck = Presentation(file)
            self.assertEqual(len(deck.slides), 1)
            self.assertEqual(len(deck.slide_masters), 4)
            slide = deck.slides[0]
            self.assertEqual(slide.slide_layout.name, "1_Chinese text page")
            self.assertIn("45 分钟", "".join(slide._element.xpath(".//a:t/text()")))
            self.assertNotIn("45 分钟", slide.notes_slide.notes_text_frame.text)
            self.assertGreater(len(slide._element.xpath(".//p:sp/p:txBody")), 8)
            with ZipFile(file) as z:
                self.assertIsNone(z.testzip())
            svg = next((work / "svg_output").glob("*.svg"))
            svg.write_text(svg.read_text().replace("45 分钟", "46 分钟"))
            with self.assertRaisesRegex(ValueError, "正文缺少"):
                build(work, "export")
            self.plan["slides"][0]["title"] += "，控制构建成本"
            (work / "outline.json").write_text(json.dumps(self.plan))
            with self.assertRaisesRegex(ValueError, "过期"):
                build(work, "export")

    def test_source_zone_clearance(self):
        with tempfile.TemporaryDirectory() as tmp:
            work = Path(tmp)
            shutil.copy(self.fixture / "outline.json", work)
            shutil.copytree(self.fixture / "svg_output", work / "svg_output")
            build(work, "lock")
            svg = next((work / "svg_output").glob("*.svg"))
            svg.write_text(svg.read_text().replace(
                'data-pptx-bounds="32 168 1216 452"',
                'data-pptx-bounds="32 168 1216 467"',
            ))
            with self.assertRaisesRegex(ValueError, "来源区"):
                build(work, "export")

    def test_examples_lock(self):
        for outline in sorted((ROOT / "examples").glob("*/outline.json")):
            with tempfile.TemporaryDirectory() as tmp:
                work = Path(tmp)
                shutil.copy(outline, work)
                build(work, "lock")
                self.assertTrue((work / "validation/content_01.json").is_file(), outline)
