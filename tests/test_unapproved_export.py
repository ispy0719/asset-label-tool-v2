# -*- coding: utf-8 -*-
"""打印成功后「标签未审核通过」副本：原格式保留 + worker 触发条件。

覆盖需求：
a) xlsx 原表头/前置行/列宽/行高/样式保留，只保留 skipped 行；
b) CSV 转 xlsx；
c) 文件名规则、Windows 非法字符、绝不覆盖原文件；
d) 合格行、人工修改重新审核通过的行不进入副本；
e) 没有 skipped 不导出；
f) 打印机成功路径与 PDF 成功路径都触发导出；
g) 用户取消、停止、全部不合格时不导出；单张坏码只跳过该张并进入副本；
h) 导出失败产生专用可见警告，同时保留 done/pdf_done，不出现通用 error。
"""
from __future__ import annotations

import os
import queue
import sys
import tempfile
import threading
import unittest
from datetime import datetime
from unittest import mock

from PIL import Image

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "label-kit"))
sys.path.insert(0, os.path.join(ROOT, "label-app"))

import app as label_app                                           # noqa: E402
import import_check as ic                                         # noqa: E402
import label_template as lt                                       # noqa: E402

HEADERS = ["资产名称", "财政编号", "资产编号", "使用部门"]
ROWS = [
    ["打印机A", "C001", "Z001", "信息科"],   # 第 4 行
    ["显示器B", "C002", "Z002", "财务科"],   # 第 5 行
    ["交换机C", "C003", "Z003", "总务科"],   # 第 6 行
    ["投影仪D", "C004", "Z004", "信息科"],   # 第 7 行
]


def build_styled_xlsx(path: str) -> None:
    """造一张带前置说明行、合并标题、列宽、行高、冻结、筛选的台账表。"""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    wb = Workbook()
    ws = wb.active
    ws.title = "资产台账"
    ws.append(["固定资产盘点表"])            # 1
    ws.append(["编制单位：测试单位"])          # 2
    ws.append(HEADERS)                       # 3
    for row in ROWS:
        ws.append(row)                       # 4–7
    ws.merge_cells("A1:D1")
    ws["A1"].font = Font(name="微软雅黑", size=16, bold=True)
    ws["A1"].fill = PatternFill("solid", fgColor="DDEBF7")
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 20
    ws.column_dimensions["D"].width = 16
    ws.row_dimensions[1].height = 32
    ws.row_dimensions[5].height = 27
    ws.row_dimensions[7].height = 21
    for column in range(1, len(HEADERS) + 1):
        cell = ws.cell(row=3, column=column)
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="FFF2CC")
    ws.cell(row=5, column=1).fill = PatternFill("solid", fgColor="C6EFCE")
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = "A3:D7"
    other = wb.create_sheet("历史数据")
    other["A1"] = "另一张工作表应原样保留"
    wb.save(path)


def build_csv(path: str) -> None:
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        f.write("资产名称,财政编号,资产编号\n")
        f.write("打印机C,C101,Z101\n")
        f.write("显示器D,C102,Z102\n")
        f.write("交换机E,C103,Z103\n")


def problem(row: int, issues: str = "型号折行溢出") -> dict:
    data = {"row": row, "issues": issues}
    index = row - 4
    if 0 <= index < len(ROWS):
        data.update({"cz": ROWS[index][1], "zc": ROWS[index][2],
                     "name": ROWS[index][0]})
    return data


class ProblemAnalysisExportTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="problem_analysis_")
        self.source = os.path.join(self.tmp, "资产台账.xlsx")
        build_styled_xlsx(self.source)
        self.target = ic.unapproved_export_path(self.source, suffix="问题数据")

    def test_adds_problem_analysis_column_on_original_template(self):
        from openpyxl import load_workbook
        records = [
            problem(5, "二维码主键（资产编号）原值「Z002」重复，不能生成标签"),
            problem(7, "二维码主键（资产编号）为空，不能生成标签"),
        ]
        result = ic.export_problem_rows_with_analysis_workbook(
            self.target, self.source, "资产台账", 3, records)

        self.assertEqual(result["count"], 2)
        self.assertTrue(self.target.endswith("问题数据.xlsx"))
        wb = load_workbook(self.target)
        # 原表结构保留，不额外新增对照表
        self.assertEqual(wb.sheetnames, ["资产台账", "历史数据"])
        ws = wb["资产台账"]
        self.assertEqual(ws.cell(3, 1).value, "资产名称")
        self.assertEqual(ws.cell(3, 5).value, "问题分析")
        self.assertTrue(ws.cell(3, 5).font.bold)
        self.assertEqual(ws.cell(4, 1).value, "显示器B")   # 原第 5 行
        self.assertEqual(ws.cell(5, 1).value, "投影仪D")   # 原第 7 行
        self.assertIn("原值「Z002」重复", ws.cell(4, 5).value)
        self.assertIn("为空", ws.cell(5, 5).value)
        self.assertEqual(ws.column_dimensions["A"].width, 26)
        self.assertIn("A1:D1", [str(rng) for rng in ws.merged_cells.ranges])

        # 原文件不受影响
        original = load_workbook(self.source)
        self.assertEqual(original["资产台账"].max_row, 7)
        self.assertIsNone(original["资产台账"].cell(3, 5).value)

    def test_hidden_rows_state_does_not_carry_over(self):
        from openpyxl import load_workbook
        # 原表存在隐藏行（筛选/折叠留下的行）
        wb_src = load_workbook(self.source)
        ws_src = wb_src["资产台账"]
        ws_src.row_dimensions[4].hidden = True
        ws_src.row_dimensions[5].hidden = True
        ws_src.row_dimensions[6].hidden = True
        for r in range(4, 12):
            ws_src.row_dimensions[r].hidden = True
            ws_src.row_dimensions[r].collapsed = True
        wb_src.save(self.source)
        wb_src.close()

        records = [
            problem(5, "原值重复"),
            problem(7, "原值为空"),
        ]
        ic.export_problem_rows_with_analysis_workbook(
            self.target, self.source, "资产台账", 3, records)
        wb = load_workbook(self.target)
        try:
            ws = wb["资产台账"]
            hidden = [r for r, dim in ws.row_dimensions.items()
                      if dim.hidden]
            self.assertEqual(hidden, [])
            self.assertFalse(any(dim.collapsed
                                 for dim in ws.row_dimensions.values()))
            # 数据行仍然完整可见
            self.assertEqual(ws.max_row, 5)
            self.assertEqual(ws.cell(4, 1).value, "显示器B")
            self.assertEqual(ws.cell(5, 1).value, "投影仪D")
        finally:
            wb.close()


class ExportWorkbookTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="unapproved_export_")
        self.source = os.path.join(self.tmp, "资产台账.xlsx")
        build_styled_xlsx(self.source)
        self.target = ic.unapproved_export_path(self.source)

    def _export(self, rows):
        return ic.export_unapproved_rows_workbook(
            self.target, self.source, "资产台账", 3, rows)

    def test_keeps_original_structure_and_only_problem_rows(self):
        from openpyxl import load_workbook
        result = self._export([problem(5), problem(7, "Logo遮挡文字：科室")])
        self.assertEqual(result["count"], 2)
        self.assertEqual(result["path"], os.path.abspath(self.target))
        self.assertNotEqual(os.path.abspath(self.target),
                            os.path.abspath(self.source))

        wb = load_workbook(self.target)
        try:
            self.assertEqual(wb.sheetnames,
                             ["资产台账", "历史数据", "原始行号对照"])
            self.assertEqual(wb["历史数据"]["A1"].value, "另一张工作表应原样保留")
            ws = wb["资产台账"]
            # 前置说明行、合并单元格、字体底色都保留
            self.assertEqual(ws["A1"].value, "固定资产盘点表")
            self.assertIn("A1:D1", [str(r) for r in ws.merged_cells.ranges])
            self.assertTrue(ws["A1"].font.bold)
            self.assertTrue(str(ws["A1"].fill.fgColor.rgb).endswith("DDEBF7"))
            # 列宽、表头、列数（没有插入行号列）
            self.assertEqual(ws.column_dimensions["A"].width, 26)
            self.assertEqual(ws.column_dimensions["B"].width, 18)
            self.assertEqual(ws.max_column, len(HEADERS))
            self.assertEqual([ws.cell(row=3, column=c).value
                              for c in range(1, 5)], HEADERS)
            # 数据区只剩被跳过的第 5、7 行，顺序和原值不变
            self.assertEqual(ws.max_row, 5)
            self.assertEqual([ws.cell(row=4, column=c).value
                              for c in range(1, 5)], ROWS[1])
            self.assertEqual([ws.cell(row=5, column=c).value
                              for c in range(1, 5)], ROWS[3])
            # 行高随行迁移，单元格底色保留
            self.assertEqual(ws.row_dimensions[4].height, 27)
            self.assertEqual(ws.row_dimensions[5].height, 21)
            self.assertTrue(str(ws.cell(row=4, column=1).fill.fgColor.rgb)
                            .endswith("C6EFCE"))
            self.assertEqual(ws.freeze_panes, "A4")
            self.assertEqual(ws.auto_filter.ref, "A3:D5")
        finally:
            wb.close()

    def test_map_sheet_lists_original_rows_and_reasons(self):
        from openpyxl import load_workbook
        self._export([problem(7, "Logo遮挡文字：科室"), problem(5)])
        wb = load_workbook(self.target)
        try:
            rows = list(wb["原始行号对照"].iter_rows(values_only=True))
        finally:
            wb.close()
        self.assertEqual(rows[0], ("原始 Excel 行号", "财政编号", "资产编号",
                                   "资产名称", "审核问题"))
        self.assertEqual(rows[1][:4], (5, "C002", "Z002", "显示器B"))
        self.assertEqual(rows[2][:4], (7, "C004", "Z004", "投影仪D"))
        self.assertIn("型号折行溢出", rows[1][4])
        self.assertIn("Logo遮挡文字", rows[2][4])

    def test_passed_rows_are_not_in_the_copy(self):
        from openpyxl import load_workbook
        self._export([problem(5)])
        wb = load_workbook(self.target)
        try:
            names = [wb["资产台账"].cell(row=r, column=1).value
                     for r in range(4, wb["资产台账"].max_row + 1)]
        finally:
            wb.close()
        self.assertEqual(names, ["显示器B"])
        self.assertNotIn("打印机A", names)
        self.assertNotIn("交换机C", names)

    def test_duplicate_rows_are_merged(self):
        from openpyxl import load_workbook
        result = self._export([
            problem(5, "型号折行溢出"),
            problem(5, "Logo遮挡文字：科室"),
            problem(5, "型号折行溢出"),
        ])
        self.assertEqual(result["count"], 1)
        wb = load_workbook(self.target)
        try:
            rows = list(wb["原始行号对照"].iter_rows(values_only=True))
            self.assertEqual(len(rows), 2)
            self.assertEqual(rows[1][0], 5)
            self.assertIn("型号折行溢出", rows[1][4])
            self.assertIn("Logo遮挡文字", rows[1][4])
        finally:
            wb.close()

    def test_no_problem_rows_writes_nothing(self):
        result = self._export([])
        self.assertEqual(result["count"], 0)
        self.assertEqual(result["path"], "")
        self.assertFalse(os.path.exists(self.target))

    def test_export_never_overwrites_source(self):
        with open(self.source, "rb") as f:
            before = f.read()
        self._export([problem(5)])
        with open(self.source, "rb") as f:
            after = f.read()
        self.assertEqual(before, after)
        self.assertTrue(os.path.isfile(self.target))
        with self.assertRaises(ValueError):
            ic.export_unapproved_rows_workbook(
                self.source, self.source, "资产台账", 3, [problem(5)])
        with self.assertRaises(ValueError):
            ic.export_unapproved_rows_workbook(
                os.path.join(self.tmp, "副本.csv"), self.source,
                "资产台账", 3, [problem(5)])

    def test_existing_copy_is_not_overwritten(self):
        result = self._export([problem(5)])
        self.assertEqual(result["count"], 1)
        with open(self.target, "rb") as f:
            first_bytes = f.read()

        # 基名已被占用：第二次导出必须换一个唯一文件名。
        second_target = ic.unapproved_export_path(self.source)
        self.assertNotEqual(os.path.abspath(second_target),
                            os.path.abspath(self.target))
        second = ic.export_unapproved_rows_workbook(
            second_target, self.source, "资产台账", 3, [problem(7)])
        self.assertEqual(second["count"], 1)
        self.assertTrue(os.path.isfile(second_target))
        with open(self.target, "rb") as f:
            self.assertEqual(f.read(), first_bytes)
        # 直接写入已存在的副本也要被拒绝，不能静默覆盖。
        with self.assertRaises(ValueError):
            ic.export_unapproved_rows_workbook(
                self.target, self.source, "资产台账", 3, [problem(7)])

    def test_csv_source_becomes_xlsx(self):
        from openpyxl import load_workbook
        csv_path = os.path.join(self.tmp, "盘点.csv")
        build_csv(csv_path)
        target = ic.unapproved_export_path(csv_path)
        self.assertTrue(target.endswith("盘点标签未审核通过.xlsx"))
        result = ic.export_unapproved_rows_workbook(
            target, csv_path, "盘点", 1,
            [{"row": 3, "cz": "C102", "zc": "Z102",
              "name": "显示器D", "issues": "型号折行溢出"}])
        self.assertEqual(result["count"], 1)
        wb = load_workbook(target)
        try:
            self.assertEqual(wb.sheetnames, ["盘点", "原始行号对照"])
            rows = list(wb["盘点"].iter_rows(values_only=True))
        finally:
            wb.close()
        self.assertEqual(rows[0], ("资产名称", "财政编号", "资产编号"))
        self.assertEqual(rows[1], ("显示器D", "C102", "Z102"))
        self.assertEqual(len(rows), 2)


class ExportFilenameTest(unittest.TestCase):
    def test_rule_appends_suffix_in_same_folder(self):
        folder = tempfile.mkdtemp(prefix="unapproved_name_")
        source = os.path.join(folder, "资产台账.xlsx")
        path = ic.unapproved_export_path(source)
        self.assertEqual(
            path, os.path.join(folder, "资产台账标签未审核通过.xlsx"))

    def test_windows_illegal_characters_are_filtered(self):
        cleaned = ic.sanitize_filename_part('资产<台账>:"/?*|\\备份')
        for char in '<>:"/?*|\\':
            self.assertNotIn(char, cleaned)
        self.assertIn("资产", cleaned)

    def test_empty_name_has_fallback(self):
        self.assertEqual(ic.sanitize_filename_part("   "), "未命名")
        self.assertEqual(ic.sanitize_filename_part("... "), "未命名")

    def test_generated_path_never_equals_source(self):
        for name in ("资产台账.xlsx", "资产台账标签未审核通过.xlsx", "a?.csv"):
            source = os.path.join(tempfile.gettempdir(), name)
            self.assertNotEqual(os.path.abspath(ic.unapproved_export_path(source)),
                                os.path.abspath(source))

    def test_existing_copy_gets_timestamped_unique_name(self):
        folder = tempfile.mkdtemp(prefix="unapproved_unique_")
        source = os.path.join(folder, "资产台账.xlsx")
        first = ic.unapproved_export_path(source)
        self.assertEqual(
            os.path.basename(first), "资产台账标签未审核通过.xlsx")
        open(first, "wb").close()

        stamp = datetime(2026, 12, 12, 22, 30, 0)
        second = ic.unapproved_export_path(source, now=stamp)
        self.assertEqual(
            os.path.basename(second),
            "资产台账标签未审核通过_20261212-223000.xlsx")
        self.assertNotEqual(os.path.abspath(second), os.path.abspath(first))
        self.assertNotEqual(os.path.abspath(second), os.path.abspath(source))
        # 同一秒内第三次调用仍然可预测，但会继续加序号，绝不覆盖第二个。
        open(second, "wb").close()
        third = ic.unapproved_export_path(source, now=stamp)
        suffix_path = ic.unapproved_export_path(
            source, suffix="主键异常行", now=stamp)
        self.assertTrue(suffix_path.endswith("主键异常行.xlsx"))
        self.assertNotEqual(suffix_path, first)
        self.assertEqual(
            os.path.basename(third),
            "资产台账标签未审核通过_20261212-223000_2.xlsx")


class _FakeRenderer:
    dpi = 203
    W = 10
    H = 10

    def __init__(self, problems=None):
        self.problems = problems or {}

    def render(self, _row):
        return Image.new("L", (10, 10), 255)

    def qr_payload(self, row):
        return f"row:{row.get('row')}"

    def layout_audit(self, row):
        return list(self.problems.get(int(row.get("row") or 0), []))

    def sheet_geometry(self):
        return {"enabled": False, "page_w": self.W, "page_h": self.H,
                "left": 0, "top": 0, "gap_x": 0, "gap_y": 0,
                "cols": 1, "rows": 1}


def _worker_app(problems=None) -> "label_app.App":
    template = lt.default_template("60x40")
    app = object.__new__(label_app.App)
    app._stop_flag = threading.Event()
    app._ui_q = queue.Queue()
    app.file_path = ""
    app.meta = {"sheet": "Sheet1", "header_row": 0}
    app.rows = []
    app.label_override_cfg = {"files": {}}
    app._layout_audit_seq = 0
    app._current_template = lambda: template
    app._template_for_row = lambda _row: template
    app._has_saved_label_override = lambda _row: False
    app._make_renderer = lambda *_args: _FakeRenderer(problems)
    app._renderer_for_row = lambda *_args: _FakeRenderer(problems)
    return app


def _snapshot(app, rows, ctx=None):
    """按真实入口的方式冻结任务快照（worker 只读快照）。"""
    if ctx:
        app.file_path = ctx["source_path"]
        app.meta = {"sheet": ctx["sheet_name"],
                    "header_row": ctx["header_row"]}
    return app._build_task_snapshot(rows)


def _drain(app):
    messages = []
    while not app._ui_q.empty():
        messages.append(app._ui_q.get())
    return messages


class PrintWorkerExportTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="unapproved_worker_")
        self.source = os.path.join(self.tmp, "资产台账.xlsx")
        build_styled_xlsx(self.source)
        self.ctx = {"source_path": os.path.abspath(self.source),
                    "sheet_name": "资产台账", "header_row": 3}
        self.rows = [
            {"row": 2, "cz": "C1", "zc": "Z1", "name": "打印机A"},
            {"row": 3, "cz": "C2", "zc": "Z2", "name": "显示器B"},
            {"row": 4, "cz": "C3", "zc": "Z3", "name": "交换机C"},
        ]
        self.target = ic.unapproved_export_path(self.source)

    def _patch_export(self, result=None, error=None):
        kwargs = {}
        if error is not None:
            kwargs["side_effect"] = error
        else:
            kwargs["return_value"] = result or {
                "path": os.path.abspath(self.target), "count": 1}
        return mock.patch.object(label_app.ic,
                                 "export_unapproved_rows_workbook", **kwargs)

    def test_print_success_triggers_export_with_gate_and_worker_records(self):
        app = _worker_app({2: [("型号折行溢出",)], 3: [("Logo遮挡文字", "dept")]})
        gate = [{"row": 2, "cz": "C1", "zc": "Z1", "name": "打印机A",
                 "issues": "型号折行溢出"}]
        with mock.patch.object(label_app, "verify",
                               return_value={"ok": True}), \
                mock.patch.object(label_app, "print_labels",
                                  return_value=[1]), \
                self._patch_export({"path": self.target, "count": 2}) as export:
            app._print_worker(_snapshot(app, self.rows, self.ctx),
                              "test-printer", guard=True, unapproved=gate)

        self.assertEqual(export.call_count, 1)
        args = export.call_args.args
        self.assertEqual(args[1], os.path.abspath(self.source))
        self.assertEqual(args[2], "资产台账")
        self.assertEqual(args[3], 3)
        records = args[4]
        self.assertEqual([r["row"] for r in records], [2, 3])
        self.assertIn("型号折行溢出", records[0]["issues"])
        messages = _drain(app)
        kinds = [kind for kind, _ in messages]
        self.assertIn("done", kinds)
        self.assertNotIn("error", kinds)
        self.assertIn("unapproved_export", kinds)

    def test_passed_rows_do_not_enter_export(self):
        # 第 3 行是人工改过模板并重新审核通过的行：worker 审核通过 → 不进副本
        app = _worker_app({2: [("型号折行溢出",)]})
        with mock.patch.object(label_app, "verify",
                               return_value={"ok": True}), \
                mock.patch.object(label_app, "print_labels",
                                  return_value=[1]), \
                self._patch_export() as export:
            app._print_worker(_snapshot(app, self.rows, self.ctx),
                              "test-printer", guard=True)
        records = export.call_args.args[4]
        self.assertEqual([r["row"] for r in records], [2])

    def test_no_skipped_rows_skips_export(self):
        app = _worker_app({})
        with mock.patch.object(label_app, "verify",
                               return_value={"ok": True}), \
                mock.patch.object(label_app, "print_labels",
                                  return_value=[1, 2, 3]), \
                self._patch_export() as export:
            app._print_worker(_snapshot(app, self.rows, self.ctx),
                              "test-printer", guard=True)
        export.assert_not_called()
        self.assertIn("done", [kind for kind, _ in _drain(app)])

    def test_cancelled_before_sending_does_not_export(self):
        app = _worker_app({2: [("型号折行溢出",)]})
        app._stop_flag.set()
        with mock.patch.object(label_app, "verify",
                               return_value={"ok": True}), \
                mock.patch.object(label_app, "print_labels") as print_labels, \
                self._patch_export() as export:
            app._print_worker(_snapshot(app, self.rows, self.ctx),
                              "test-printer", guard=True)
        print_labels.assert_not_called()
        export.assert_not_called()

    def test_cancel_during_print_reports_stopped_and_skips_export(self):
        # 打印中途点「停止」：print_labels 返回已发出的部分记录，
        # 只能上报“已停止 + 已发送张数”，不能生成未审核通过副本，
        # 也不能显示“完成”。
        app = _worker_app({2: [("型号折行溢出",)]})

        def fake_print(*_args, **_kwargs):
            app._stop_flag.set()
            return [1]

        with mock.patch.object(label_app, "verify",
                               return_value={"ok": True}), \
                mock.patch.object(label_app, "print_labels",
                                  side_effect=fake_print), \
                self._patch_export() as export:
            app._print_worker(_snapshot(app, self.rows, self.ctx),
                              "test-printer", guard=True)

        export.assert_not_called()
        messages = _drain(app)
        kinds = [kind for kind, _ in messages]
        self.assertIn("stopped", kinds)
        self.assertNotIn("done", kinds)
        self.assertNotIn("error", kinds)
        self.assertNotIn("unapproved_export", kinds)
        logs = [payload for kind, payload in messages if kind == "log"]
        self.assertTrue(any("[停止]" in line and "不导出" in line for line in logs))
        stopped = [payload for kind, payload in messages if kind == "stopped"]
        self.assertEqual(stopped[0]["stage"], "发送标签")
        self.assertEqual((stopped[0]["done"], stopped[0]["total"]), (1, 2))

    def test_single_bad_qr_is_skipped_and_enters_export(self):
        # 第 2 行二维码解不出：只跳过该张，第 3、4 行照常打印，
        # 坏码行写入未审核副本。
        app = _worker_app({})

        def fake_verify(_image, payload):
            row = int(str(payload).split(":")[1])
            return {"ok": row != 2, "required_fields": 2}

        with mock.patch.object(label_app, "verify",
                               side_effect=fake_verify), \
                mock.patch.object(label_app, "print_labels",
                                  return_value=[1, 2]) as print_labels, \
                self._patch_export({"path": self.target, "count": 1}) as export:
            app._print_worker(_snapshot(app, self.rows, self.ctx),
                              "test-printer", guard=True)

        sent = print_labels.call_args.args[0]
        self.assertEqual([row["row"] for row in sent], [3, 4])
        self.assertEqual(export.call_count, 1)
        records = export.call_args.args[4]
        self.assertEqual([r["row"] for r in records], [2])
        self.assertIn("二维码无法完整解码", records[0]["issues"])
        messages = _drain(app)
        kinds = [kind for kind, _ in messages]
        self.assertIn("done", kinds)
        self.assertIn("unapproved_export", kinds)
        self.assertNotIn("error", kinds)
        logs = [payload for kind, payload in messages if kind == "log"]
        self.assertTrue(any("[二维码] 跳过第 2 行" in line for line in logs))

    def test_all_bad_qr_stops_without_output(self):
        app = _worker_app({})
        with mock.patch.object(label_app, "verify",
                               return_value={"ok": False,
                                             "required_fields": 2}), \
                mock.patch.object(label_app, "print_labels") as print_labels, \
                self._patch_export() as export:
            app._print_worker(_snapshot(app, self.rows, self.ctx),
                              "test-printer", guard=True)
        print_labels.assert_not_called()
        export.assert_not_called()
        messages = _drain(app)
        kinds = [kind for kind, _ in messages]
        self.assertIn("error", kinds)
        self.assertNotIn("done", kinds)
        errors = [payload for kind, payload in messages if kind == "error"]
        self.assertIn("都不合格", errors[0])
        self.assertIn("二维码无法完整解码", errors[0])

    def test_export_failure_keeps_print_success(self):
        app = _worker_app({2: [("型号折行溢出",)]})
        with mock.patch.object(label_app, "verify",
                               return_value={"ok": True}), \
                mock.patch.object(label_app, "print_labels",
                                  return_value=[1, 2]), \
                self._patch_export(error=OSError("磁盘只读")):
            app._print_worker(_snapshot(app, self.rows, self.ctx),
                              "test-printer", guard=True)
        messages = _drain(app)
        kinds = [kind for kind, _ in messages]
        self.assertIn("done", kinds)
        self.assertNotIn("error", kinds)
        self.assertIn("unapproved_export_error", kinds)
        warning = [p for k, p in messages
                   if k == "unapproved_export_error"][0]
        self.assertIn("磁盘只读", warning["message"])
        self.assertEqual(warning["source"], os.path.abspath(self.source))
        logs = [payload for kind, payload in messages if kind == "log"]
        self.assertTrue(any("导出未审核通过标签失败" in line for line in logs))
        self.assertTrue(any(os.path.abspath(self.source) in line
                            for line in logs))

    def test_pdf_success_triggers_export(self):
        app = _worker_app({2: [("型号折行溢出",)]})
        pdf_path = os.path.join(self.tmp, "标签.pdf")

        def fake_write(_images, path, dpi=None):
            list(_images)
            with open(path, "wb") as f:
                f.write(b"%PDF-1.4 test")
            return 1

        with mock.patch.object(label_app, "verify",
                               return_value={"ok": True}), \
                mock.patch.object(label_app, "write_label_pdf",
                                  side_effect=fake_write), \
                self._patch_export() as export:
            app._pdf_worker(_snapshot(app, self.rows, self.ctx), pdf_path, True)

        self.assertEqual(export.call_count, 1)
        self.assertEqual([r["row"] for r in export.call_args.args[4]], [2])
        messages = _drain(app)
        kinds = [kind for kind, _ in messages]
        self.assertIn("pdf_done", kinds)
        self.assertNotIn("error", kinds)

    def test_pdf_cancel_does_not_export(self):
        app = _worker_app({2: [("型号折行溢出",)]})
        app._stop_flag.set()
        with mock.patch.object(label_app, "verify",
                               return_value={"ok": True}), \
                mock.patch.object(label_app, "write_label_pdf") as write_pdf, \
                self._patch_export() as export:
            app._pdf_worker(_snapshot(app, self.rows, self.ctx),
                            os.path.join(self.tmp, "x.pdf"), True)
        write_pdf.assert_not_called()
        export.assert_not_called()

    def test_pdf_all_unqualified_does_not_export(self):
        app = _worker_app({2: [("型号折行溢出",)],
                           3: [("型号折行溢出",)],
                           4: [("型号折行溢出",)]})
        with mock.patch.object(label_app, "verify",
                               return_value={"ok": True}), \
                mock.patch.object(label_app, "write_label_pdf") as write_pdf, \
                self._patch_export() as export:
            app._pdf_worker(_snapshot(app, self.rows, self.ctx),
                            os.path.join(self.tmp, "y.pdf"), True)
        write_pdf.assert_not_called()
        export.assert_not_called()

    def test_pdf_export_failure_keeps_pdf_success(self):
        app = _worker_app({2: [("型号折行溢出",)]})
        pdf_path = os.path.join(self.tmp, "z.pdf")

        def fake_write(_images, path, dpi=None):
            list(_images)
            with open(path, "wb") as f:
                f.write(b"%PDF-1.4 test")
            return 1

        with mock.patch.object(label_app, "verify",
                               return_value={"ok": True}), \
                mock.patch.object(label_app, "write_label_pdf",
                                  side_effect=fake_write), \
                self._patch_export(error=OSError("磁盘只读")):
            app._pdf_worker(_snapshot(app, self.rows, self.ctx), pdf_path, True)
        messages = _drain(app)
        kinds = [kind for kind, _ in messages]
        self.assertIn("pdf_done", kinds)
        self.assertNotIn("error", kinds)
        self.assertIn("unapproved_export_error", kinds)

    def test_pdf_single_bad_qr_is_skipped(self):
        app = _worker_app({})
        pdf_path = os.path.join(self.tmp, "skip.pdf")

        def fake_verify(_image, payload):
            row = int(str(payload).split(":")[1])
            return {"ok": row != 2, "required_fields": 2}

        def fake_write(_images, path, dpi=None):
            list(_images)
            with open(path, "wb") as f:
                f.write(b"%PDF-1.4 test")
            return 1

        with mock.patch.object(label_app, "verify",
                               side_effect=fake_verify), \
                mock.patch.object(label_app, "write_label_pdf",
                                  side_effect=fake_write), \
                self._patch_export({"path": self.target, "count": 1}) as export:
            app._pdf_worker(_snapshot(app, self.rows, self.ctx), pdf_path, True)

        self.assertEqual(export.call_count, 1)
        self.assertEqual([r["row"] for r in export.call_args.args[4]], [2])
        messages = _drain(app)
        kinds = [kind for kind, _ in messages]
        self.assertIn("pdf_done", kinds)
        self.assertNotIn("error", kinds)


class GateRecordsTest(unittest.TestCase):
    def test_gate_records_use_audit_problem_text(self):
        template = lt.default_template("60x40")
        app = object.__new__(label_app.App)
        app.meta = {"sheet": "资产台账"}
        app._layout_audit_results = [
            {"row": {"row": 5}, "problems": [("型号折行溢出",)]}]
        app._template_for_row = lambda _row: template
        row = {"row": 5, "cz": "C002", "zc": "Z002", "name": "显示器B"}

        records = app._gate_skipped_records([row])

        self.assertEqual(records[0]["row"], 5)
        self.assertEqual(records[0]["name"], "显示器B")
        self.assertIn("型号折行溢出", records[0]["issues"])

    def test_merge_keeps_one_record_per_row(self):
        merged = label_app.App._merge_unapproved_records(
            [{"row": 5, "cz": "C1", "zc": "Z1", "name": "A", "issues": "甲"}],
            [{"row": 5, "cz": "C1", "zc": "Z1", "name": "A", "issues": "乙"},
             {"row": 7, "cz": "C2", "zc": "Z2", "name": "B", "issues": "丙"}],
            [{"row": 0, "issues": "无效行号"}],
        )
        self.assertEqual([r["row"] for r in merged], [5, 7])
        self.assertEqual(merged[0]["issues"], "甲；乙")
        self.assertEqual(merged[1]["issues"], "丙")

    def test_export_context_requires_real_source_file(self):
        app = object.__new__(label_app.App)
        app.file_path = os.path.join(tempfile.gettempdir(), "不存在.xlsx")
        app.meta = {"sheet": "资产台账", "header_row": 3}
        self.assertIsNone(app._unapproved_export_context())

        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as fh:
            path = fh.name
        try:
            app.file_path = path
            ctx = app._unapproved_export_context()
            self.assertEqual(ctx["header_row"], 3)
            self.assertEqual(ctx["sheet_name"], "资产台账")
        finally:
            os.unlink(path)


if __name__ == "__main__":
    unittest.main()
