# -*- coding: utf-8 -*-
"""批量打印必须基于当前模板的全量审核结果。"""
from __future__ import annotations

import os
import queue
import sys
import tempfile
import threading
import time
import unittest
from unittest import mock

from PIL import Image

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "label-kit"))
sys.path.insert(0, os.path.join(ROOT, "label-app"))

import app as label_app                                           # noqa: E402
import label_template as lt                                       # noqa: E402


class FakeRenderer:
    """对象级渲染器：不建 Tk 窗口，只验证 worker 的取模板/门禁行为。"""
    dpi = 203
    W = 10
    H = 10

    def render(self, _row):
        return Image.new("L", (10, 10), 255)

    def qr_payload(self, _row):
        return "payload"

    def layout_audit(self, _row):
        return []

    def sheet_geometry(self):
        return {"enabled": False, "page_w": self.W, "page_h": self.H,
                "left": 0, "top": 0, "gap_x": 0, "gap_y": 0,
                "cols": 1, "rows": 1}


def worker_snapshot(app, rows):
    """按 start_print/_print_to_pdf 的真实路径冻结快照。"""
    app.file_path = ""
    app.meta = {"sheet": "Sheet1", "header_row": 0}
    app.rows = list(rows)
    app.label_override_cfg = {"files": {}}
    app._layout_audit_seq = 0
    return app._build_task_snapshot(rows)


class TestBatchPrintAuditGate(unittest.TestCase):
    def _app(self, completed_sig=None, audit_thread=None):
        app = object.__new__(label_app.App)
        app._layout_audit_completed_sig = completed_sig
        app._layout_audit_thread = audit_thread
        app._layout_audit_results = []
        app._layout_audit_seq = 1
        app.meta = {"sheet": "Sheet1", "header_row": 0}
        app.file_path = ""
        app.rows = []
        app.label_override_cfg = {"files": {}}
        app._primary_key_audit_cache = None
        app._primary_key_audit_sig = None
        app._current_template = lambda: {"id": "current-template"}
        return app

    def _audit_current(self, app):
        app._layout_audit_completed_sig = app._audit_signature()

    def test_batch_print_requires_completed_audit(self):
        app = self._app()
        self.assertIn("未完成标签数据全量审核",
                      app._batch_print_audit_error())

    def test_batch_print_waits_for_running_audit(self):
        thread = mock.Mock()
        thread.is_alive.return_value = True
        app = self._app(audit_thread=thread)
        self.assertIn("审核尚未完成", app._batch_print_audit_error())

    def test_batch_print_allows_current_completed_audit(self):
        app = self._app()
        self._audit_current(app)
        self.assertEqual(app._batch_print_audit_error(), "")

    def test_start_print_blocks_more_than_one_label_without_audit(self):
        app = self._app()
        app._print_thread = None
        app._selected_rows = lambda: [
            {"row": 2, "cz": "C1", "zc": "Z1"},
            {"row": 3, "cz": "C2", "zc": "Z2"},
        ]
        with mock.patch.object(label_app.messagebox, "showwarning") as warning:
            app.start_print(only_selected=True)
        warning.assert_called_once()
        self.assertIn("全量审核", warning.call_args.args[1])

    def test_start_print_blocks_single_label_without_audit(self):
        """安全优先：单张也必须先完成全量版面审核。"""
        app = self._app()
        app._print_thread = None
        app._selected_rows = lambda: [{"row": 2, "cz": "C1", "zc": "Z1"}]
        app.var_printer = mock.Mock()
        app.var_printer.get.return_value = ""
        with mock.patch.object(label_app.messagebox, "showwarning") as warning, \
                mock.patch.object(label_app.messagebox, "showerror") as error:
            app.start_print(only_selected=True)
        warning.assert_called_once()
        self.assertIn("单张标签也必须审核", warning.call_args.args[1])
        error.assert_not_called()
        self.assertIn("全量审核", warning.call_args.args[0])

    def test_saving_or_clearing_override_invalidates_old_audit(self):
        template = lt.default_template("60x40")
        app = object.__new__(label_app.App)
        app.file_path = os.path.join(ROOT, "sample.xlsx")
        app.meta = {"sheet": "Sheet1"}
        app.label_override_cfg = {"files": {}}
        app._current_template = lambda: template
        app._preview_cache = {}
        app._reset_layout_audit = mock.Mock()
        row = {"row": 5}

        with mock.patch.object(label_app, "save_label_overrides"):
            app.save_label_override(row, template)
            app.clear_label_override(row)

        self.assertEqual(app._reset_layout_audit.call_count, 2)

    def test_print_gate_rejects_unbound_primary_key(self):
        app = self._app()
        app.rows = [{"row": 2, "cz": "C1", "zc": "Z1"}]
        template = lt.default_template("60x40")
        template["qr"]["primary_key_field"] = ""
        app._current_template = lambda: template
        app._make_renderer = lambda current: label_app.LabelRenderer(
            template=current)

        error = app._primary_key_validation_error()

        self.assertIn("未绑定二维码关联主键", error)

    def test_primary_key_audit_is_cached_for_same_template_and_rows(self):
        app = self._app()
        app.rows = [{"row": 2, "cz": "C1", "zc": "Z1"}]
        template = lt.default_template("60x40")
        app._current_template = lambda: template
        renderer = mock.Mock()
        renderer.primary_key_audit.return_value = {
            "ok": True, "field_key": "zc", "missing_rows": [],
            "duplicate_values": {}, "generated_duplicates": {}, "entries": [],
        }
        app._make_renderer = mock.Mock(return_value=renderer)

        self.assertEqual(app._primary_key_validation_error(), "")
        self.assertEqual(app._primary_key_validation_error(), "")

        renderer.primary_key_audit.assert_called_once_with(app.rows)

    def test_primary_key_problem_rows_are_split_and_exported(self):
        app = self._app()
        rows = [
            {"row": 2, "cz": "C1", "zc": "Z1", "name": "甲"},
            {"row": 3, "cz": "C2", "zc": "Z1", "name": "乙"},
            {"row": 4, "cz": "C3", "zc": "Z3", "name": "丙"},
        ]
        app.rows = rows
        template = lt.default_template("60x40")
        app._current_template = lambda: template
        audit = {
            "ok": False, "field_key": "zc", "missing_rows": [],
            "duplicate_values": {"Z1": [2, 3]},
            "generated_duplicates": {"Z1": [2, 3]},
            "entries": [
                {"row": 2, "cz": "C1", "zc": "Z1", "name": "甲"},
                {"row": 3, "cz": "C2", "zc": "Z1", "name": "乙"},
                {"row": 4, "cz": "C3", "zc": "Z3", "name": "丙"},
            ],
        }
        renderer = mock.Mock()
        renderer.primary_key_audit.return_value = audit
        app._make_renderer = mock.Mock(return_value=renderer)

        good, records, error = app._split_primary_key_items(rows)

        self.assertEqual(error, "")
        self.assertEqual([row["row"] for row in good], [4])
        self.assertEqual([record["row"] for record in records], [2, 3])
        self.assertIn("二维码主键原值重复「Z1」", records[0]["issues"])
        self.assertIn("生成主键重复「Z1」", records[0]["issues"])

    def test_primary_key_missing_binding_still_blocks(self):
        app = self._app()
        rows = [{"row": 2, "cz": "C1", "zc": "Z1"}]
        app.rows = rows
        template = lt.default_template("60x40")
        template["qr"]["primary_key_field"] = ""
        app._current_template = lambda: template
        audit = {"ok": False, "field_key": "", "reason": "未绑定二维码关联主键",
                 "missing_rows": [], "duplicate_values": {},
                 "generated_duplicates": {}, "entries": []}
        renderer = mock.Mock()
        renderer.primary_key_audit.return_value = audit
        app._make_renderer = mock.Mock(return_value=renderer)

        good, records, error = app._split_primary_key_items(rows)

        self.assertEqual(good, [])
        self.assertEqual(records, [])
        self.assertIn("未绑定二维码关联主键", error)

    def test_problem_labels_are_skipped_even_with_saved_override(self):
        app = self._app()
        rows = [
            {"row": 2, "cz": "C1", "zc": "Z1"},
            {"row": 3, "cz": "C2", "zc": "Z2"},
            {"row": 4, "cz": "C3", "zc": "Z3"},
        ]
        self._audit_current(app)
        app._layout_audit_results = [{"row": rows[0]}, {"row": rows[1]}]
        app._has_saved_label_override = lambda row: row["row"] == 3

        printable, skipped, manual_count = app._printable_audit_items(rows)

        self.assertEqual([row["row"] for row in printable], [4])
        self.assertEqual([row["row"] for row in skipped], [2, 3])
        self.assertEqual(manual_count, 0)

    def test_override_that_passes_reaudit_joins_the_printable_set(self):
        app = self._app()
        rows = [
            {"row": 2, "cz": "C1", "zc": "Z1"},
            {"row": 3, "cz": "C2", "zc": "Z2"},
            {"row": 4, "cz": "C3", "zc": "Z3"},
        ]
        self._audit_current(app)
        # 第 2 行未修改仍有问题；第 3 行保存单独模板后重新审核已通过（不在结果里）
        app._layout_audit_results = [{"row": rows[0], "problems": [("型号折行溢出",)]}]
        app._has_saved_label_override = lambda row: row["row"] == 3

        printable, skipped, manual_count = app._printable_audit_items(rows)

        self.assertEqual([row["row"] for row in printable], [3, 4])
        self.assertEqual([row["row"] for row in skipped], [2])
        self.assertEqual(manual_count, 1)

    def test_mixed_batch_prints_valid_subset(self):
        """合格 + 未修改问题 + 已修改且通过 + 已修改但仍失败。"""
        app = self._app()
        rows = [
            {"row": 2, "cz": "C1", "zc": "Z1"},   # 未修改，仍有问题
            {"row": 3, "cz": "C2", "zc": "Z2"},   # 人工修改且重新审核通过
            {"row": 4, "cz": "C3", "zc": "Z3"},   # 人工修改但仍 Logo 遮挡
            {"row": 5, "cz": "C4", "zc": "Z4"},   # 从未有问题
        ]
        self._audit_current(app)
        app._layout_audit_results = [
            {"row": rows[0], "problems": [("型号折行溢出",)]},
            {"row": rows[2], "problems": [("Logo遮挡文字", "value:dept")]},
        ]
        app._has_saved_label_override = lambda row: row["row"] in (3, 4)

        printable, skipped, approved = app._printable_audit_items(rows)

        self.assertEqual([row["row"] for row in printable], [3, 5])
        self.assertEqual([row["row"] for row in skipped], [2, 4])
        self.assertEqual(approved, 1)
        self.assertIn("Logo遮挡", str(app._layout_audit_results[1]["problems"]))

    def test_confirm_dialog_states_requested_skipped_and_printed_counts(self):
        template = lt.default_template("60x40")
        app = self._app()
        rows = [
            {"row": 2, "cz": "C1", "zc": "Z1"},
            {"row": 3, "cz": "C2", "zc": "Z2"},
            {"row": 4, "cz": "C3", "zc": "Z3"},
        ]
        app._print_thread = None
        app._selected_rows = lambda: rows
        app._current_template = lambda: template
        self._audit_current(app)
        app._layout_audit_results = [{
            "row": rows[1],
            "problems": [("Logo遮挡文字", "value:dept")]}]
        app._has_saved_label_override = lambda _row: False
        app.var_printer = mock.Mock()
        app.var_printer.get.return_value = "Zebra Test Printer"
        app.var_guard = mock.Mock()
        app.cfg = {}
        app.log = mock.Mock()

        with mock.patch.object(label_app, "save_app_config"), \
                mock.patch.object(label_app.messagebox,
                                  "askyesno", return_value=False) as confirm:
            app.start_print(only_selected=True)

        message = confirm.call_args.args[1]
        self.assertIn("请求 3 张", message)
        self.assertIn("跳过 1 张", message)
        self.assertIn("实际打印 2 张", message)
        self.assertIn("第3行", message)
        self.assertNotIn("整批已中止", message)
        app.log.assert_any_call(
            "[审核门禁] 请求 3 张，跳过 1 张，实际打印 2 张，跳过行号：第3行")

    def test_start_print_exports_primary_key_problems_and_prints_good_rows(self):
        template = lt.default_template("60x40")
        template["qr"]["primary_key_field"] = "zc"
        app = self._app()
        rows = [
            {"row": 2, "cz": "C1", "zc": "Z1", "name": "甲"},
            {"row": 3, "cz": "C2", "zc": "Z1", "name": "乙"},
            {"row": 4, "cz": "C3", "zc": "Z3", "name": "丙"},
        ]
        app.rows = rows
        app._print_thread = None
        app._selected_rows = lambda: rows
        app._current_template = lambda: template
        app._make_renderer = lambda current, dpi=None: label_app.LabelRenderer(
            template=current, dpi=dpi)
        app._export_primary_key_problem_rows = mock.Mock(
            return_value={"path": "D:/tmp/清单主键异常行.xlsx", "count": 2})
        self._audit_current(app)
        app._layout_audit_results = []
        app._has_saved_label_override = lambda _row: False
        app.var_printer = mock.Mock()
        app.var_printer.get.return_value = "Zebra Test Printer"
        app.var_guard = mock.Mock()
        app.cfg = {}
        app.log = mock.Mock()

        with mock.patch.object(
                label_app, "show_primary_key_problem_dialog",
                return_value="continue") as primary_dialog, \
                mock.patch.object(label_app, "save_app_config"), \
                mock.patch.object(label_app.messagebox,
                                  "askyesno", return_value=False) as confirm:
            app.start_print(only_selected=True)

        primary_dialog.assert_called_once()
        self.assertIn("重复原值", primary_dialog.call_args.args[1])
        confirm.assert_called_once()
        message = confirm.call_args.args[1]
        self.assertIn("有 2 行二维码主键重复或为空，已跳过", message)
        self.assertIn("实际打印 1 张", message)
        # 用户未点导出时，不自动导出；导出由弹窗里的按钮触发
        app._export_primary_key_problem_rows.assert_not_called()

    def test_start_print_primary_key_back_aborts(self):
        template = lt.default_template("60x40")
        template["qr"]["primary_key_field"] = "zc"
        app = self._app()
        rows = [
            {"row": 2, "cz": "C1", "zc": "Z1", "name": "甲"},
            {"row": 3, "cz": "C2", "zc": "Z1", "name": "乙"},
            {"row": 4, "cz": "C3", "zc": "Z3", "name": "丙"},
        ]
        app.rows = rows
        app._print_thread = None
        app._selected_rows = lambda: rows
        app._current_template = lambda: template
        app._make_renderer = lambda current, dpi=None: label_app.LabelRenderer(
            template=current, dpi=dpi)
        app._export_primary_key_problem_rows = mock.Mock()
        self._audit_current(app)
        app._layout_audit_results = []
        app._has_saved_label_override = lambda _row: False
        app.var_printer = mock.Mock()
        app.var_printer.get.return_value = "Zebra Test Printer"
        app.var_guard = mock.Mock()
        app.cfg = {}
        app.log = mock.Mock()

        with mock.patch.object(
                label_app, "show_primary_key_problem_dialog",
                return_value="back") as primary_dialog, \
                mock.patch.object(label_app, "save_app_config"), \
                mock.patch.object(label_app.messagebox,
                                  "askyesno") as confirm:
            app.start_print(only_selected=True)

        primary_dialog.assert_called_once()
        confirm.assert_not_called()
        app._export_primary_key_problem_rows.assert_not_called()

    def test_no_current_audit_does_not_release_any_item(self):
        app = self._app()
        row = {"row": 2, "cz": "C1", "zc": "Z1"}
        app._layout_audit_results = [{"row": row}]
        app._layout_audit_completed_sig = None

        printable, skipped, manual_count = app._printable_audit_items([row])

        self.assertEqual(printable, [])
        self.assertEqual(skipped, [row])
        self.assertEqual(manual_count, 0)

    def test_start_print_stops_only_when_no_label_is_printable(self):
        app = self._app()
        row = {"row": 2, "cz": "C1", "zc": "Z1"}
        app._print_thread = None
        app._selected_rows = lambda: [row]
        self._audit_current(app)
        app._layout_audit_results = [{"row": row}]
        app._has_saved_label_override = lambda _row: False
        app.log = mock.Mock()

        with mock.patch.object(label_app.messagebox, "showwarning") as warning:
            app.start_print(only_selected=True)

        warning.assert_called_once()
        self.assertIn("没有合格的标签", warning.call_args.args[0])
        self.assertIn("1 张", warning.call_args.args[1])
        self.assertIn("实际打印 0 张", warning.call_args.args[1])

    def test_batch_pdf_uses_the_same_valid_subset(self):
        template = lt.default_template("60x40")
        app = self._app()
        unmodified = {"row": 2, "cz": "C1", "zc": "Z1"}
        edited_fail = {"row": 3, "cz": "C2", "zc": "Z2"}
        passed = {"row": 4, "cz": "C3", "zc": "Z3"}
        app._print_thread = None
        app._selected_rows = lambda: [unmodified, edited_fail, passed]
        app._current_template = lambda: template
        self._audit_current(app)
        app._layout_audit_results = [
            {"row": unmodified, "problems": [("型号折行溢出",)]},
            {"row": edited_fail, "problems": [("Logo遮挡文字", "value:dept")]},
        ]
        app._has_saved_label_override = (
            lambda row: row["row"] == edited_fail["row"])
        app.var_printer = mock.Mock()
        app.var_printer.get.return_value = "Microsoft Print to PDF"
        app.cfg = {}
        app.log = mock.Mock()
        app._print_to_pdf = mock.Mock()

        with mock.patch.object(label_app, "save_app_config"):
            app.start_print(only_selected=True)

        printed = app._print_to_pdf.call_args.args[0]
        self.assertEqual([row["row"] for row in printed], [4])
        self.assertEqual(app._print_to_pdf.call_args.args[4], 3)
        self.assertEqual([row["row"] for row in app._print_to_pdf.call_args.args[5]],
                         [2, 3])

    def test_batch_pdf_includes_override_that_now_passes(self):
        template = lt.default_template("60x40")
        app = self._app()
        confirmed = {"row": 3, "cz": "C2", "zc": "Z2"}
        passed = {"row": 4, "cz": "C3", "zc": "Z3"}
        app._print_thread = None
        app._selected_rows = lambda: [confirmed, passed]
        app._current_template = lambda: template
        self._audit_current(app)
        app._layout_audit_results = []
        app._has_saved_label_override = (
            lambda row: row["row"] == confirmed["row"])
        app.var_printer = mock.Mock()
        app.var_printer.get.return_value = "Microsoft Print to PDF"
        app.cfg = {}
        app.log = mock.Mock()
        app._print_to_pdf = mock.Mock()

        with mock.patch.object(label_app, "save_app_config"):
            app.start_print(only_selected=True)

        printed = app._print_to_pdf.call_args.args[0]
        self.assertEqual([row["row"] for row in printed], [3, 4])

    def test_printer_skips_saved_override_that_still_fails_layout(self):
        template = lt.default_template("60x40")
        row = {"row": 2, "cz": "C1", "zc": "Z1"}
        app = object.__new__(label_app.App)
        app._stop_flag = threading.Event()
        app._ui_q = queue.Queue()
        app._current_template = lambda: template
        app._template_for_row = lambda _row: template
        app._has_saved_label_override = lambda _row: True

        class ProblemRenderer(FakeRenderer):
            def layout_audit(self, _row):
                return [("model 折行溢出",)]

        app._make_renderer = lambda *_args: ProblemRenderer()
        app._renderer_for_row = lambda *_args: ProblemRenderer()

        with mock.patch.object(
                label_app, "verify", return_value={"ok": True}), \
                mock.patch.object(
                    label_app, "print_labels",
                    return_value=[1]) as print_labels:
            app._print_worker(worker_snapshot(app, [row]), "test-printer",
                              guard=True)

        print_labels.assert_not_called()
        messages = []
        while not app._ui_q.empty():
            messages.append(app._ui_q.get())
        errors = [payload for kind, payload in messages if kind == "error"]
        self.assertTrue(errors)
        self.assertIn("都不合格", errors[0])

    def test_print_worker_skips_problem_labels_and_prints_the_rest(self):
        template = lt.default_template("60x40")
        rows = [
            {"row": 2, "cz": "C1", "zc": "Z1"},
            {"row": 3, "cz": "C2", "zc": "Z2"},
            {"row": 4, "cz": "C3", "zc": "Z3"},
            {"row": 5, "cz": "C4", "zc": "Z4"},
        ]
        app = object.__new__(label_app.App)
        app._stop_flag = threading.Event()
        app._ui_q = queue.Queue()
        app._current_template = lambda: template
        app._template_for_row = lambda _row: template
        app._has_saved_label_override = lambda row: row["row"] in (3, 4)

        class RowAwareRenderer(FakeRenderer):
            def layout_audit(self, row):
                if row["row"] == 2:
                    return [("model 折行溢出",)]
                if row["row"] == 4:
                    return [("Logo遮挡文字", "value:dept")]
                return []

        app._make_renderer = lambda *_args: RowAwareRenderer()
        app._renderer_for_row = lambda *_args: RowAwareRenderer()

        with mock.patch.object(
                label_app, "verify", return_value={"ok": True}), \
                mock.patch.object(
                    label_app, "print_labels",
                    return_value=[1, 2]) as print_labels:
            app._print_worker(worker_snapshot(app, rows), "test-printer",
                              guard=True)

        sent = print_labels.call_args.args[0]
        self.assertEqual([row["row"] for row in sent], [3, 5])
        messages = []
        while not app._ui_q.empty():
            messages.append(app._ui_q.get())
        logs = [payload for kind, payload in messages if kind == "log"]
        self.assertIn("[审核门禁] 跳过 2 张问题标签，实际打印 2 张", logs)
        self.assertNotIn("error", [kind for kind, _ in messages])

    def test_qr_decode_failure_skips_only_that_label(self):
        template = lt.default_template("60x40")
        rows = [
            {"row": 2, "cz": "C1", "zc": "Z1"},
            {"row": 3, "cz": "C2", "zc": "Z2"},
            {"row": 4, "cz": "C3", "zc": "Z3"},
        ]
        app = object.__new__(label_app.App)
        app._stop_flag = threading.Event()
        app._ui_q = queue.Queue()
        app._current_template = lambda: template
        app._template_for_row = lambda _row: template
        app._has_saved_label_override = lambda _row: True
        app._make_renderer = lambda *_args: FakeRenderer()
        app._renderer_for_row = lambda *_args: FakeRenderer()

        calls = {"n": 0}

        def second_fails(_image, _payload):
            calls["n"] += 1
            return {"ok": calls["n"] != 2, "required_fields": 7}

        with mock.patch.object(label_app, "verify", side_effect=second_fails), \
                mock.patch.object(
                    label_app, "print_labels",
                    return_value=[1, 2]) as print_labels:
            app._print_worker(worker_snapshot(app, rows), "test-printer",
                              guard=True)

        # 第 2 张（第 3 行）坏码只跳过该张，其余两张照常打印。
        sent = print_labels.call_args.args[0]
        self.assertEqual([row["row"] for row in sent], [2, 4])
        messages = []
        while not app._ui_q.empty():
            messages.append(app._ui_q.get())
        kinds = [kind for kind, _ in messages]
        self.assertNotIn("error", kinds)
        logs = [payload for kind, payload in messages if kind == "log"]
        self.assertTrue(any("[二维码] 跳过第 3 行" in line for line in logs))

    def test_all_qr_decode_failures_stop_without_printing(self):
        template = lt.default_template("60x40")
        rows = [
            {"row": 2, "cz": "C1", "zc": "Z1"},
            {"row": 3, "cz": "C2", "zc": "Z2"},
            {"row": 4, "cz": "C3", "zc": "Z3"},
        ]
        app = object.__new__(label_app.App)
        app._stop_flag = threading.Event()
        app._ui_q = queue.Queue()
        app._current_template = lambda: template
        app._template_for_row = lambda _row: template
        app._has_saved_label_override = lambda _row: True
        app._make_renderer = lambda *_args: FakeRenderer()
        app._renderer_for_row = lambda *_args: FakeRenderer()

        with mock.patch.object(
                label_app, "verify",
                return_value={"ok": False, "required_fields": 7}), \
                mock.patch.object(label_app, "print_labels") as print_labels:
            app._print_worker(worker_snapshot(app, rows), "test-printer",
                              guard=True)

        print_labels.assert_not_called()
        messages = []
        while not app._ui_q.empty():
            messages.append(app._ui_q.get())
        kinds = [kind for kind, _ in messages]
        self.assertIn("error", kinds)
        self.assertNotIn("done", kinds)
        errors = [payload for kind, payload in messages if kind == "error"]
        self.assertIn("都不合格", errors[0])
        self.assertIn("二维码无法完整解码", errors[0])

    def test_start_print_snapshot_holds_only_printable_items(self):
        """快照覆盖跳过的行用于生成说明，但 worker 只处理合格子集。"""
        template = lt.default_template("60x40")
        app = self._app()
        bad = {"row": 2, "cz": "C1", "zc": "Z1"}
        good = {"row": 3, "cz": "C2", "zc": "Z2"}
        app._print_thread = None
        app._selected_rows = lambda: [bad, good]
        app._current_template = lambda: template
        self._audit_current(app)
        app._layout_audit_results = [
            {"row": bad, "problems": [("型号折行溢出",)]}]
        app._has_saved_label_override = lambda _row: False
        app.var_printer = mock.Mock()
        app.var_printer.get.return_value = "Zebra Test Printer"
        app.var_guard = mock.Mock()
        app.var_guard.get.return_value = False
        app.cfg = {}
        app.log = mock.Mock()
        app.pb = mock.Mock()
        app.status = mock.Mock()
        app._show_task_progress = mock.Mock()
        app._close_task_progress = mock.Mock()
        app._set_busy = mock.Mock()
        app._print_worker = mock.Mock()
        app._stop_flag = threading.Event()

        with mock.patch.object(label_app, "save_app_config"), \
                mock.patch.object(label_app.messagebox,
                                  "askyesno", return_value=True):
            app.start_print(only_selected=True)

        snapshot = app._print_worker.call_args.args[0]
        self.assertEqual([row["row"] for row in snapshot.items], [3])

    def test_export_png_is_blocked_without_current_audit(self):
        app = self._app()
        app._selected_rows = lambda: [{"row": 2, "cz": "C1", "zc": "Z1"}]
        app.view = []
        with mock.patch.object(label_app.messagebox, "showwarning") as warning:
            app.export_png()
        warning.assert_called_once()
        self.assertIn("全量审核", warning.call_args.args[1])

    def test_override_change_invalidates_old_audit(self):
        template = lt.default_template("60x40")
        app = self._app()
        app.file_path = os.path.join(ROOT, "sample.xlsx")
        app.rows = [{"row": 2, "cz": "C1", "zc": "Z1", "name": "A"}]
        app._current_template = lambda: template
        app._layout_audit_completed_sig = app._audit_signature()
        self.assertTrue(app._has_current_layout_audit())

        override = lt.default_template("60x40")
        override["width_mm"] = 50.0
        scope = os.path.abspath(app.file_path)
        app.label_override_cfg = {
            "files": {scope: {"Sheet1:2": override}}}

        self.assertFalse(app._has_current_layout_audit())

    def test_logo_content_change_with_same_size_and_mtime_invalidates_audit(self):
        fd, path = tempfile.mkstemp(suffix=".png")
        os.close(fd)
        try:
            with open(path, "wb") as f:
                f.write(b"A" * 64)
            stat = os.stat(path)
            template = lt.default_template("60x40")
            template["logo"]["visible"] = True
            template["logo"]["path"] = path
            app = self._app()
            app.rows = [{"row": 2, "cz": "C1", "zc": "Z1", "name": "A"}]
            app._current_template = lambda: template
            app._layout_audit_completed_sig = app._audit_signature()
            self.assertTrue(app._has_current_layout_audit())

            # 同尺寸、同 mtime 的内容替换：只有内容哈希才能发现
            with open(path, "wb") as f:
                f.write(b"B" * 64)
            os.utime(path, ns=(stat.st_atime_ns, stat.st_mtime_ns))
            now = os.stat(path)
            self.assertEqual(now.st_size, stat.st_size)
            self.assertEqual(now.st_mtime_ns, stat.st_mtime_ns)

            self.assertFalse(app._has_current_layout_audit())
        finally:
            os.unlink(path)

    def test_stop_during_audit_stops_thread_and_discards_result(self):
        template = lt.default_template("60x40")
        app = self._app()
        app.rows = [{"row": 2, "cz": "C1", "zc": "Z1", "name": "A"}]
        app._current_template = lambda: template
        app._layout_audit_thread = None
        app._layout_audit_total = 0
        app.btn_layout_audit = mock.Mock()
        app.pb = mock.Mock()
        app.status = mock.Mock()
        app.log = mock.Mock()
        app._show_task_progress = mock.Mock()
        app._close_task_progress = mock.Mock()
        app._set_busy = mock.Mock()
        app._ui_q = queue.Queue()
        app._stop_flag = threading.Event()
        app._stop_flag.set()          # 上一次任务残留的停止标志
        captured = {}

        def fake_audit(rows, tpl, progress=None, should_stop=None,
                       template_for_row=None):
            captured["stop"] = should_stop
            deadline = time.time() + 5
            while not should_stop() and time.time() < deadline:
                time.sleep(0.005)
            return []

        with mock.patch.object(label_app, "audit_label_layouts",
                               side_effect=fake_audit):
            app.start_layout_audit(auto_open=False)
            token = app._layout_audit_seq
            # 新审核开始必须清掉旧的停止标志，否则会立刻自杀
            self.assertFalse(app._stop_flag.is_set())
            for _ in range(400):
                if captured.get("stop"):
                    break
                time.sleep(0.005)
            self.assertIsNotNone(captured.get("stop"))
            # 等同于 stop_print：重置审核序号，让 should_stop 立即为真
            app._layout_audit_seq += 1
            app._layout_audit_thread.join(3)

        self.assertFalse(app._layout_audit_thread.is_alive())
        # 中止的审核不能发出“完成”事件
        messages = []
        while not app._ui_q.empty():
            messages.append(app._ui_q.get())
        kinds = [kind for kind, _ in messages]
        self.assertNotIn("layout_audit_done", kinds)
        # 旧 token 的结果不得被标记为当前审核
        app._finish_layout_audit(token, template, 1, [], False)
        self.assertIsNone(app._layout_audit_completed_sig)
        self.assertFalse(app._has_current_layout_audit())




if __name__ == "__main__":
    unittest.main()
