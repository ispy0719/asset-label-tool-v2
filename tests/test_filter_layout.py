# -*- coding: utf-8 -*-
"""动态筛选栏四列网格布局测试（标签在上、控件在下）。"""
from __future__ import annotations

import os
import sys
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "label-app"))
sys.path.insert(0, os.path.join(ROOT, "tests"))

import filter_config as fc  # noqa: E402
import filter_layout as fl  # noqa: E402
from filter_fixture import build_filter_config  # noqa: E402

EXPECTED_1260 = [
    ("备注", 0, 0), ("待报", 0, 1), ("卡片编号", 0, 2), ("发票日期", 0, 3),
    ("原值（单价）", 1, 0), ("估值（单价）", 1, 1), ("数量", 1, 2),
    ("资产分类", 1, 3),
    ("价值类型", 2, 0), ("计量单位", 2, 1), ("使用年限（月）", 2, 2),
    ("归属", 2, 3),
    ("管理部门", 3, 0), ("使用部门", 3, 1), ("存放地点", 3, 2),
    ("使用状况", 3, 3),
    ("规格型号", 4, 0), ("资产分类代码", 4, 1),
]


def visible_fields():
    return fc.sorted_fields(build_filter_config(), visible_only=True)


class TestFilterGridLayout(unittest.TestCase):
    def test_control_and_cell_height_are_fixed(self):
        # 可读性基线：控件 34px、字段名行 23px（10pt 标签实际高度）、行距 3px。
        self.assertEqual(fl.CONTROL_HEIGHT_PX, 34)
        self.assertEqual(fl.LABEL_HEIGHT_PX, 23)
        self.assertEqual(
            fl.CELL_HEIGHT_PX,
            fl.LABEL_HEIGHT_PX + fl.LABEL_CONTROL_GAP_PX
            + fl.CONTROL_HEIGHT_PX)
        self.assertGreaterEqual(fl.CELL_HEIGHT_PX, 60)

    def test_target_widths_keep_required_columns(self):
        # 1440 / 1260 主界面左栏约 1024 / 844 px；1100 约 684 px
        self.assertEqual(fl.columns_for_width(1024), 4)
        self.assertEqual(fl.columns_for_width(844), 4)
        self.assertEqual(fl.columns_for_width(684), 3)

    def test_narrower_widths_downgrade_before_compressing(self):
        self.assertEqual(fl.columns_for_width(460), 2)
        self.assertEqual(fl.columns_for_width(200), 1)
        self.assertEqual(fl.columns_for_width(1), 1)

    def test_cell_widths_are_uniform_and_never_below_minimum(self):
        for available, columns in ((1024, 4), (844, 4), (684, 3)):
            width = fl.cell_width(available, columns)
            self.assertGreaterEqual(width, fl.MIN_CELL_WIDTH_PX)
            self.assertLessEqual(
                columns * width + (columns - 1) * fl.CELL_COL_GAP_PX,
                available)

    def test_field_order_and_last_row(self):
        fields = visible_fields()
        self.assertEqual(len(fields), 18)
        positions = [
            (f["label"],) + fl.grid_position(i, 4)
            for i, f in enumerate(fields)
        ]
        self.assertEqual(positions, EXPECTED_1260)
        self.assertEqual(
            [f["label"] for f in fields[-2:]],
            ["规格型号", "资产分类代码"])

    def test_grid_rows_match_column_count(self):
        self.assertEqual(fl.row_count(18, 4), 5)
        self.assertEqual(fl.row_count(18, 3), 6)
        self.assertEqual(fl.row_count(0, 4), 0)


if __name__ == "__main__":
    unittest.main()
