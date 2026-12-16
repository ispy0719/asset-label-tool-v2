# -*- coding: utf-8 -*-
"""打印期任务快照：worker 只读开始时的模板/渲染器/容量/几何。

覆盖需求：
a) 任务开始后修改当前模板/尺寸，worker 要么整体中止、要么全部使用同一快照，
   绝不会前半批旧模板、后半批新模板；渲染器也不会在运行中重新构造。
b) 多联页开始时 capacity=4，运行中当前模板 capacity 变成 2，
   页面仍按快照容量处理 4 行，不会静默只输出 2 行。
c) 快照包含审核序号与签名，运行中变更会中止并报告“审核已失效”。
"""
from __future__ import annotations

import copy
import os
import queue
import sys
import tempfile
import threading
import unittest
from unittest import mock

from PIL import Image

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "label-kit"))
sys.path.insert(0, os.path.join(ROOT, "label-app"))

import app as label_app                                           # noqa: E402
import label_template as lt                                       # noqa: E402

RED = (255, 0, 0)
GREEN = (0, 255, 0)
BLUE = (0, 0, 255)
YELLOW = (255, 255, 0)


class MarkerRenderer:
    """对象级假渲染器：只记录自己被哪一版模板构造出来。"""

    dpi = 203
    W = 10
    H = 10

    def __init__(self, marker):
        self.marker = marker

    def render(self, _row):
        return Image.new("L", (self.W, self.H), 255)

    def qr_payload(self, _row):
        return "payload"

    def layout_audit(self, _row):
        return []

    def sheet_geometry(self):
        return {"enabled": False, "page_w": self.W, "page_h": self.H,
                "left": 0, "top": 0, "gap_x": 0, "gap_y": 0,
                "cols": 1, "rows": 1}


class SolidRenderer:
    """多联页用：整张标签画成单一颜色，便于断言每个格子都被画到。"""

    def __init__(self, color, size):
        self.color = color
        self.size = size
        self.dpi = 300

    def render(self, _row):
        return Image.new("RGB", self.size, self.color)


def sheet_template(rows=2, cols=2) -> dict:
    """A4 多联页模板：capacity = rows * cols。"""
    template = copy.deepcopy(lt.default_template("60x40"))
    template["sheet"] = {
        "enabled": True,
        "rows": rows,
        "cols": cols,
        "page_width_mm": 210.0,
        "page_height_mm": 297.0,
        "gap_x_mm": 0.0,
        "gap_y_mm": 0.0,
    }
    return template


class SnapshotTestBase(unittest.TestCase):
    def rows(self, count=4):
        return [
            {"row": 2 + i, "cz": f"C{i}", "zc": f"Z{i}",
             "name": f"资产{i}", "dept": "信息科"}
            for i in range(count)
        ]

    def make_app(self, template=None, rows=None):
        """object.__new__ 构造：不创建任何 Tk 窗口。"""
        state = {"template": copy.deepcopy(
            template or lt.default_template("60x40"))}
        app = object.__new__(label_app.App)
        app._stop_flag = threading.Event()
        app._ui_q = queue.Queue()
        app.file_path = ""
        app.meta = {"sheet": "Sheet1", "header_row": 0}
        app.rows = list(rows or [])
        app.label_override_cfg = {"files": {}}
        app._layout_audit_seq = 0
        app.active_template = state["template"]
        app._current_template = lambda: state["template"]
        app._template_for_row = lambda _row: state["template"]
        return app, state

    @staticmethod
    def drain(app):
        messages = []
        while not app._ui_q.empty():
            messages.append(app._ui_q.get())
        return messages


class SnapshotFreezeTest(SnapshotTestBase):
    def test_snapshot_keeps_template_renderers_and_capacity(self):
        rows = self.rows(3)
        app, state = self.make_app(sheet_template(2, 2), rows)
        snapshot = app._build_task_snapshot(rows, dpi=203)

        # 任务开始后用户切换模板/尺寸（capacity 4 -> 2）
        state["template"] = sheet_template(1, 2)
        state["template"]["width_mm"] = 80.0

        self.assertEqual(snapshot.template["width_mm"], 60.0)
        self.assertEqual(snapshot.capacity, 4)
        for row in rows:
            self.assertEqual(snapshot.renderer_for(row).width_mm, 60.0)
            self.assertEqual(snapshot.template_for(row)["width_mm"], 60.0)
        self.assertEqual(snapshot.sheet_enabled, True)

    def test_snapshot_print_dpi_follows_printer_resolution(self):
        rows = self.rows(2)
        app, _state = self.make_app(rows=rows)
        # 模板/预览/审核保持模板 dpi，发送与二维码预校验用打印机 dpi
        snap203 = app._build_task_snapshot(rows, printer_dpi=203)
        self.assertEqual(snap203.dpi, 300)
        self.assertEqual(snap203.print_dpi, 203)
        self.assertEqual(snap203.low_renderer_for(rows[0]).dpi, 203)
        self.assertEqual(snap203.renderer_for(rows[0]).dpi, 300)

        snap300 = app._build_task_snapshot(rows, printer_dpi=300)
        self.assertEqual(snap300.dpi, 300)
        self.assertEqual(snap300.print_dpi, 300)
        self.assertEqual(snap300.low_renderer_for(rows[0]).dpi, 300)
        self.assertIs(snap300.low_renderer_for(rows[0]),
                      snap300.renderer_for(rows[0]))

    def test_worker_reuses_snapshot_renderers_when_live_factory_changes(self):
        """运行中即使渲染器工厂换了版本，worker 也只使用快照里的实例。"""
        rows = self.rows(3)
        app, _state = self.make_app(rows=rows)
        app._make_renderer = lambda *_args: MarkerRenderer("A")
        app._renderer_for_row = lambda *_args: MarkerRenderer("A")
        snapshot = app._build_task_snapshot(rows)

        app._make_renderer = lambda *_args: MarkerRenderer("B")
        app._renderer_for_row = lambda *_args: MarkerRenderer("B")

        used = []

        def fake_print(items, **_kwargs):
            factory = _kwargs["renderer_for_item"]
            for item in items:
                used.append(factory(item).marker)
            return [1] * len(items)

        with mock.patch.object(label_app, "verify",
                               return_value={"ok": True}), \
                mock.patch.object(label_app, "print_labels",
                                  side_effect=fake_print):
            app._print_worker(snapshot, "test-printer", guard=True)

        self.assertEqual(used, ["A", "A", "A"])

    def test_print_worker_aborts_when_template_changes_mid_task(self):
        rows = self.rows(3)
        app, state = self.make_app(rows=rows)
        snapshot = app._build_task_snapshot(rows)

        state["template"] = copy.deepcopy(state["template"])
        state["template"]["width_mm"] = 80.0

        with mock.patch.object(label_app, "verify",
                               return_value={"ok": True}), \
                mock.patch.object(label_app, "print_labels") as print_labels:
            app._print_worker(snapshot, "test-printer", guard=True)

        print_labels.assert_not_called()
        messages = self.drain(app)
        errors = [payload for kind, payload in messages if kind == "error"]
        self.assertTrue(errors)
        self.assertIn("审核已失效", errors[0])

    def test_png_worker_aborts_when_template_changes_mid_task(self):
        rows = self.rows(4)
        app, state = self.make_app(sheet_template(2, 2), rows)
        snapshot = app._build_task_snapshot(rows)
        state["template"] = sheet_template(1, 2)

        directory = tempfile.mkdtemp(prefix="png_snapshot_")
        app._png_export_worker(snapshot, directory)

        messages = self.drain(app)
        kinds = [kind for kind, _ in messages]
        self.assertIn("png_error", kinds)
        errors = [payload for kind, payload in messages if kind == "png_error"]
        self.assertIn("审核已失效", errors[0])
        self.assertEqual(os.listdir(directory), [])


class SheetCapacityTest(SnapshotTestBase):
    def _snapshot_with_colors(self, app, rows, colors):
        snapshot = app._build_task_snapshot(rows)
        size = (snapshot.label_w, snapshot.label_h)
        renderers = {snapshot.row_key(row): SolidRenderer(color, size)
                     for row, color in zip(rows, colors)}
        # 用可直接断言的纯色渲染器替换快照里的实例（快照容量/几何保持不变）。
        from dataclasses import replace
        return replace(snapshot, renderers=renderers,
                       low_renderers=renderers)

    def test_page_uses_snapshot_capacity_not_live_capacity(self):
        rows = self.rows(4)
        app, state = self.make_app(sheet_template(2, 2), rows)
        snapshot = self._snapshot_with_colors(
            app, rows, [RED, GREEN, BLUE, YELLOW])
        self.assertEqual(snapshot.capacity, 4)

        # 运行中把当前模板改成 2 联
        state["template"] = sheet_template(1, 2)
        self.assertEqual(lt.sheet_capacity(state["template"]), 2)

        page = app._render_sheet_for_rows(
            rows, snapshot.geometry, snapshot.capacity, snapshot.label_w,
            snapshot.label_h, snapshot.renderer_for)

        geometry = snapshot.geometry
        centers = []
        for index in range(4):
            row_index, col = divmod(index, geometry["cols"])
            x = geometry["left"] + col * (snapshot.label_w
                                          + geometry["gap_x"])
            y = geometry["top"] + row_index * (snapshot.label_h
                                               + geometry["gap_y"])
            centers.append((x + snapshot.label_w // 2,
                            y + snapshot.label_h // 2))
        self.assertEqual([page.getpixel(point) for point in centers],
                         [RED, GREEN, BLUE, YELLOW])

    def test_page_rejects_more_items_than_capacity(self):
        rows = self.rows(5)
        app, _state = self.make_app(sheet_template(2, 2), rows[:4])
        snapshot = self._snapshot_with_colors(
            app, rows[:4], [RED, GREEN, BLUE, YELLOW])

        with self.assertRaises(ValueError):
            app._render_sheet_for_rows(
                rows, snapshot.geometry, snapshot.capacity, snapshot.label_w,
                snapshot.label_h, snapshot.renderer_for)

    def test_pdf_worker_aborts_instead_of_truncating_a_page(self):
        rows = self.rows(4)
        app, state = self.make_app(sheet_template(2, 2), rows)
        snapshot = self._snapshot_with_colors(
            app, rows, [RED, GREEN, BLUE, YELLOW])
        state["template"] = sheet_template(1, 2)

        with mock.patch.object(label_app, "verify",
                               return_value={"ok": True}), \
                mock.patch.object(label_app, "write_label_pdf") as write_pdf:
            app._pdf_worker(snapshot, os.path.join(
                tempfile.mkdtemp(prefix="pdf_snapshot_"), "x.pdf"), True)

        write_pdf.assert_not_called()
        messages = self.drain(app)
        errors = [payload for kind, payload in messages if kind == "error"]
        self.assertTrue(errors)
        self.assertIn("审核已失效", errors[0])


class PerRowOverrideSnapshotTest(SnapshotTestBase):
    def test_override_template_is_deep_copied_into_snapshot(self):
        rows = self.rows(2)
        app, state = self.make_app(rows=rows)
        override = copy.deepcopy(state["template"])
        override["width_mm"] = 50.0
        app.label_override_cfg = {
            "files": {"": {"Sheet1:2": override}}}

        snapshot = app._build_task_snapshot(rows)

        # 任务开始后外部修改覆盖配置，不能影响已冻结的快照
        app.label_override_cfg["files"][""]["Sheet1:2"]["width_mm"] = 99.0
        self.assertEqual(snapshot.template_for(rows[0])["width_mm"], 50.0)
        self.assertTrue(snapshot.has_override(rows[0]))
        self.assertFalse(snapshot.has_override(rows[1]))


if __name__ == "__main__":
    unittest.main()
