# -*- coding: utf-8 -*-
"""模板保存不得把拖动前残留的字段输入框坐标写回覆盖新排版。"""
from __future__ import annotations

import copy
import os
import sys
import unittest
from unittest import mock

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "label-kit"))
sys.path.insert(0, os.path.join(ROOT, "label-app"))

import label_template as lt                                        # noqa: E402
from template_dialog import LabelTemplateDialog                  # noqa: E402


class FakeVar:
    def __init__(self, value=""):
        self.value = value

    def get(self):
        return self.value

    def set(self, value):
        self.value = value


def make_dialog(dept_y: float = 10.6, stale_y: float = 13.8):
    template = lt.normalize_template({
        "id": "single-15",
        "name": "单独标签 · 第 15 行",
        "preset": "60x40",
        "width_mm": 60.0,
        "height_mm": 40.0,
        "margin_mm": 2.0,
        "free_layout": True,
        "fields": [
            {
                "key": "dept", "label": "科室", "source": "科室",
                "visible": True, "font_mm": 2.2, "label_font_mm": 2.0,
                "label_box": {"x_mm": 2.03, "y_mm": dept_y,
                              "font_mm": 2.0},
                "value_box": {"x_mm": 8.64, "y_mm": dept_y,
                              "font_mm": 2.2},
            },
            {
                "key": "name", "label": "名称", "source": "名称",
                "visible": True, "font_mm": 2.2, "label_font_mm": 2.0,
                "label_box": {"x_mm": 2.03, "y_mm": 13.82,
                              "font_mm": 2.0},
                "value_box": {"x_mm": 8.64, "y_mm": 13.82,
                              "font_mm": 2.2},
            },
        ],
    })
    dialog = object.__new__(LabelTemplateDialog)
    dialog.config_data = {
        "version": lt.TEMPLATE_VERSION,
        "active_template_id": template["id"],
        "templates": [template],
    }
    dialog.active_id = template["id"]
    dialog._field_index = 0
    dialog._field_update_after = None
    dialog._header_update_after = None
    dialog._loading_field = False
    dialog._field_style_vars = {
        "label": {"x": FakeVar("2.03"), "y": FakeVar(str(stale_y))},
        "value": {"x": FakeVar("8.64"), "y": FakeVar(str(stale_y))},
    }
    return dialog


class TestTemplateSaveLayout(unittest.TestCase):
    def test_stale_controls_do_not_overwrite_dragged_coordinate(self):
        dialog = make_dialog(dept_y=10.6, stale_y=13.8)
        dialog._apply_field = mock.Mock()
        dialog._flush_pending_field_edit()
        dialog._apply_field.assert_not_called()
        dept = dialog._current()["fields"][0]
        self.assertAlmostEqual(dept["label_box"]["y_mm"], 10.6)
        self.assertAlmostEqual(dept["value_box"]["y_mm"], 10.6)

    def test_pending_field_edit_is_still_flushed(self):
        dialog = make_dialog()
        dialog._field_update_after = "after-id"
        dialog.after_cancel = mock.Mock()
        dialog._apply_field = mock.Mock()
        dialog._flush_pending_field_edit()
        dialog._apply_field.assert_called_once_with(silent=True)
        self.assertIsNone(dialog._field_update_after)

    def test_drag_syncs_active_field_coordinate_controls(self):
        dialog = make_dialog(dept_y=10.6, stale_y=13.8)
        dialog._sync_active_field_position_controls()
        self.assertEqual(dialog._field_style_vars["label"]["y"].get(), "10.6")
        self.assertEqual(dialog._field_style_vars["value"]["y"].get(), "10.6")
        self.assertEqual(dialog._field_style_vars["label"]["x"].get(), "2.03")
        self.assertFalse(dialog._loading_field)


if __name__ == "__main__":
    unittest.main()
