# -*- coding: utf-8 -*-
"""预览方向键只微调当前选中的可移动元素。"""
from __future__ import annotations

import os
import sys
import unittest
from types import SimpleNamespace
from unittest import mock

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "label-kit"))
sys.path.insert(0, os.path.join(ROOT, "label-app"))

from template_dialog import LabelTemplateDialog, manual_line_count  # noqa: E402


class TestTemplateKeyboardNudge(unittest.TestCase):
    def test_manual_line_count_counts_explicit_breaks(self):
        self.assertEqual(manual_line_count(""), 1)
        self.assertEqual(manual_line_count("第一行"), 1)
        self.assertEqual(manual_line_count("第一行\n第二行\n第三行"), 3)

    def test_plain_arrow_nudges_selected_component(self):
        dialog = object.__new__(LabelTemplateDialog)
        dialog._active_region = "value:model"
        dialog._nudge_active = mock.Mock(return_value="break")
        event = SimpleNamespace(keysym="Right")

        result = dialog._nudge_preview_selection(event)

        self.assertEqual(result, "break")
        dialog._nudge_active.assert_called_once_with(event)

    def test_plain_arrow_nudges_qr(self):
        dialog = object.__new__(LabelTemplateDialog)
        dialog._active_region = "qr"
        dialog._nudge_active = mock.Mock(return_value="break")

        dialog._nudge_preview_selection(SimpleNamespace(keysym="Down"))

        dialog._nudge_active.assert_called_once()

    def test_plain_arrow_ignores_non_movable_selection(self):
        dialog = object.__new__(LabelTemplateDialog)
        dialog._active_region = "header"
        dialog._nudge_active = mock.Mock()

        result = dialog._nudge_preview_selection(
            SimpleNamespace(keysym="Left"))

        self.assertIsNone(result)
        dialog._nudge_active.assert_not_called()

    def test_plain_arrow_nudges_header_elements(self):
        # 医院抬头与固定资产标识是两个独立可移动元素，普通方向键也要生效。
        for region in ("hospital", "asset_tag"):
            dialog = object.__new__(LabelTemplateDialog)
            dialog._active_region = region
            dialog._nudge_active = mock.Mock(return_value="break")

            result = dialog._nudge_preview_selection(
                SimpleNamespace(keysym="Right"))

            self.assertEqual(result, "break")
            dialog._nudge_active.assert_called_once()


class TestClampMove(unittest.TestCase):
    def test_normal_position_clamps_to_bounds(self):
        self.assertEqual(LabelTemplateDialog._clamp_move(10.0, 25.0, 2.0, 20.0),
                         20.0)
        self.assertEqual(LabelTemplateDialog._clamp_move(10.0, 0.0, 2.0, 20.0),
                         2.0)

    def test_already_out_of_bounds_item_is_not_jumped_to_edge(self):
        # 自动排版后内容本来已略超出安全区，按上键应正常上移 0.2mm，
        # 而不是被瞬间弹到边界上限压住上一行。
        self.assertAlmostEqual(
            LabelTemplateDialog._clamp_move(32.886, 32.686, 2.0, 29.703),
            32.686)
        # 继续往下越界时保持在原处，不再继续超出。
        self.assertAlmostEqual(
            LabelTemplateDialog._clamp_move(32.886, 33.086, 2.0, 29.703),
            32.886)


if __name__ == "__main__":
    unittest.main()
