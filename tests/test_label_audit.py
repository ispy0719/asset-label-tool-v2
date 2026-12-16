# -*- coding: utf-8 -*-
"""全量标签版式审核核心测试。"""
from __future__ import annotations

import os
import sys
import unittest
from unittest import mock

from PIL import Image

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "label-kit"))
sys.path.insert(0, os.path.join(ROOT, "label-app"))

import label_template as lt                                      # noqa: E402
from label_audit import audit_rows, issue_region, problem_text       # noqa: E402
from label_renderer import LabelRenderer                             # noqa: E402
import zpl_printer                                                # noqa: E402

ROWS = [
    {
        "row": 5, "cz": "C001", "zc": "Z001", "dept": "信息科",
        "name": "打印机", "model": "HP", "date": "2025-01-01",
        "raw": {},
    },
    {
        "row": 8, "cz": "C002", "zc": "Z002",
        "dept": "这是一个特别长的科室名称用于触发标签版面溢出",
        "name": "超长名称资产设备用于测试换行溢出",
        "model": "超长型号" * 20, "date": "2025-01-02",
        "raw": {},
    },
]


class TestLabelAudit(unittest.TestCase):
    def test_audit_rows_collects_only_problem_labels(self):
        template = lt.default_template("60x40")
        progress = []
        results = audit_rows(
            ROWS, template,
            progress=lambda done, total, bad: progress.append(
                (done, total, bad)))
        self.assertEqual([item["row"]["row"] for item in results], [8])
        self.assertTrue(results[0]["problems"])
        self.assertEqual(progress[-1], (2, 2, len(results)))

    def test_issue_region_maps_text_and_qr(self):
        self.assertEqual(
            issue_region(("dept label 超出安全打印区",)), "label:dept")
        self.assertEqual(
            issue_region(("model 折行溢出", "x")), "model")
        self.assertEqual(
            issue_region(("二维码保护框超出安全打印区",)), "qr")
        self.assertEqual(issue_region(("编号区纵向超界",)), "code")

    def test_audit_rows_uses_per_label_template_override(self):
        base = lt.default_template("60x40")
        override = lt.default_template("60x40")
        next(f for f in override["fields"]
             if f["key"] == "model")["visible"] = False
        override = lt.normalize_template(override)
        results = audit_rows(
            ROWS, base,
            template_for_row=lambda row: (
                override if row["row"] == 8 else base))
        self.assertEqual(results, [])

    def test_text_overlap_is_reported_and_mapped(self):
        """长财政编号在自由布局里折成两行后压住资产编号，审核必须报出来。"""
        template = lt.normalize_template(lt.default_template("60x40"))
        template["free_layout"] = True
        fields = {item["key"]: item for item in template["fields"]}
        for key in ("dept", "name", "model", "date"):
            fields[key]["visible"] = False
        fields["cz"]["label_box"].update({"x_mm": 2.03, "y_mm": 18.12})
        fields["cz"]["value_box"].update(
            {"x_mm": 2.03, "y_mm": 20.74, "font_mm": 4.0, "max_lines": 2})
        fields["zc"]["label_box"].update({"x_mm": 2.03, "y_mm": 24.47})
        fields["zc"]["value_box"].update(
            {"x_mm": 2.03, "y_mm": 27.09, "font_mm": 3.0, "max_lines": 2})
        row = {
            "row": 4, "dept": "信息科", "name": "数据库存储扩容",
            "model": "联想：IBM V3700", "date": "2025-11-19",
            "cz": "310101E78803438219000002",
            "zc": "06-71-2-9-0306-0059", "raw": {},
        }
        problems = LabelRenderer(template=template).layout_audit(row)
        overlap = [p for p in problems if p[0] == "文字重叠"]
        self.assertEqual(overlap, [("文字重叠", "value:cz", "value:zc")])
        self.assertEqual(problem_text(overlap[0], template),
                         "文字重叠：财政编号、资产编号")
        self.assertEqual(issue_region(overlap[0]), "value:cz")

    def test_free_code_boxes_reserve_room_for_wrapped_code(self):
        """自动排版要按自由布局折行算占位，资产编号不能落进编号折行区。"""
        template = lt.normalize_template(lt.default_template("60x40"))
        row = {
            "row": 4, "dept": "信息科", "name": "数据库存储扩容",
            "model": "联想：IBM V3700", "date": "2025-11-19",
            "cz": "310101E78803438219000002",
            "zc": "06-71-2-9-0306-0059", "raw": {},
        }
        boxes = LabelRenderer(template=template).free_code_component_boxes(row)
        self.assertGreaterEqual(boxes["label:zc"][1], boxes["value:cz"][3])
        self.assertGreaterEqual(boxes["value:zc"][1], boxes["label:zc"][3])
        # 整块编号区仍在 60×40mm 标签的安全区内（300dpi 下 38mm≈448px）
        self.assertLessEqual(boxes["value:zc"][3], int(38 / 25.4 * 300) + 1)

    def test_short_code_has_no_text_overlap(self):
        template = lt.default_template("60x40")
        row = dict(ROWS[0], cz="C001", zc="Z001")
        problems = LabelRenderer(template=template).layout_audit(row)
        self.assertFalse([p for p in problems if p[0] == "文字重叠"])

    def test_printer_uses_renderer_for_each_item(self):
        rendered = []

        class FakeRenderer:
            def __init__(self, name):
                self.name = name

            def render(self, _item):
                rendered.append(self.name)
                return Image.new("L", (10, 10), 255)

        with mock.patch.object(zpl_printer, "send_raw", return_value=1), \
                mock.patch.object(zpl_printer, "to_zpl", return_value=b"x"):
            zpl_printer.print_labels(
                [ROWS[0], ROWS[1]], printer="test", guard=False, gap_s=0,
                renderer_for_item=lambda row: FakeRenderer(row["row"]))
        self.assertEqual(rendered, [5, 8])

    def test_print_labels_rerenders_at_printer_dpi(self):
        """传入 300dpi 预览/审核渲染器，发送前仍按打印机 203dpi 重画。"""
        template = lt.default_template("60x40")
        source = LabelRenderer(template=template, dpi=300)
        sizes = []

        def fake_zpl(img, *_args, **_kwargs):
            sizes.append(img.size)
            return b"x"

        with mock.patch.object(zpl_printer, "send_raw", return_value=1), \
                mock.patch.object(zpl_printer, "to_zpl", side_effect=fake_zpl):
            zpl_printer.print_labels(
                [ROWS[0]], printer="test", guard=False, gap_s=0,
                renderer=source)
        # 203dpi 下 60×40mm = 480×320 点；300dpi 的 709×472 不能直接送打
        self.assertEqual(sizes, [(480, 320)])
        self.assertEqual(source.dpi, 300)


if __name__ == "__main__":
    unittest.main()
