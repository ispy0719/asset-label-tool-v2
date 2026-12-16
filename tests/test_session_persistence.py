# -*- coding: utf-8 -*-
"""会话持久化回归：关闭重开保留上次导入文件、筛选/搜索/模板等设置；
只有确认导入新文件时才重置筛选设置。

真实 Tk 窗口 + 临时配置目录，不读写用户配置；无显示环境自动跳过。
"""
from __future__ import annotations

import json
import os
import shutil
import sys
import tempfile
import threading
import time
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "label-app"))
sys.path.insert(0, os.path.join(ROOT, "label-kit"))


def _write_sample(path: str, rows: list[tuple]) -> None:
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["归属", "资产名称", "财政编号", "使用状况", "规格型号",
               "资产编号", "使用部门", "存放地点", "入账日期", "管理部门",
               "资产分类代码"])
    for i, (owner, name, dept) in enumerate(rows, start=1):
        ws.append([owner, name, f"310101E000000000000001{i:02d}", "在用",
                   "测试型号", f"06-00-0-0-00-0000-000{i}",
                   dept, "机房", "2025-01-01", dept, "服务器"])
    wb.save(path)


def _pump(widget, seconds: float = 0.3):
    end = time.time() + seconds
    while time.time() < end:
        try:
            widget.update()
        except Exception:
            return
        time.sleep(0.02)


class TestSessionPersistence(unittest.TestCase):
    def setUp(self):
        try:
            import app as appmod
        except Exception as exc:                       # 无 Tk / 环境异常
            raise unittest.SkipTest(f"界面模块不可用：{exc}")
        self.appmod = appmod
        self.tmp = tempfile.mkdtemp(prefix="session_persist_")
        self._orig = {}
        for attr, filename in (
                ("CONFIG_PATH", "config.json"),
                ("SESSION_PATH", "session.json"),
                ("FILTER_CONFIG_PATH", "filter-config.json"),
                ("TEMPLATE_CONFIG_PATH", "label-templates.json"),
                ("LABEL_OVERRIDE_PATH", "label-overrides.json"),
        ):
            self._orig[attr] = getattr(appmod, attr)
            setattr(appmod, attr, os.path.join(self.tmp, filename))
        for name in ("filter-config.json", "label-templates.json",
                     "filter-config.schema.json",
                     "label-templates.schema.json"):
            src = os.path.join(ROOT, "label-app", name)
            if os.path.isfile(src):
                shutil.copyfile(src, os.path.join(self.tmp, name))
        self.x1 = os.path.join(self.tmp, "sample1.xlsx")
        self.x2 = os.path.join(self.tmp, "sample2.xlsx")
        _write_sample(self.x1, [
            ("信息", "网络审计", "信息科"),
            ("信息", "备份服务器", "信息科"),
            ("后勤", "针式打印机", "财务科"),
        ])
        _write_sample(self.x2, [
            ("后勤", "激光打印机", "总务科"),
            ("后勤", "复印机", "总务科"),
        ])
        self.apps = []

    def tearDown(self):
        for app in self.apps:
            try:
                app.destroy()
            except Exception:
                pass
        for attr, value in self._orig.items():
            setattr(self.appmod, attr, value)
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _new_app(self):
        try:
            app = self.appmod.App()
        except Exception as exc:
            raise unittest.SkipTest(f"无法创建主窗口：{exc}")
        self.apps.append(app)
        return app

    def _restore(self, app, timeout: float = 12.0):
        self.assertTrue(app.schedule_session_restore(delay=10))
        end = time.time() + timeout
        while time.time() < end:
            _pump(app, 0.05)
            if app.file_path and app.rows:
                break
        _pump(app, 0.3)

    def test_restore_keeps_file_filters_search_and_override_then_new_import_resets(self):
        app = self._new_app()
        app.load_file(self.x1, sheet="Sheet1", header_row=1, skip_rows=0)
        self.assertEqual(len(app.rows), 3)
        # 模拟用户多选筛选 + 搜索 + 单标签覆盖
        box = app.controls["owner"]["box"]
        box.vals = {"信息"}
        box._repaint()
        app._on_filter_change("owner")
        app.var_search.set("审计")
        _pump(app, 0.8)
        self.assertEqual(len(app.view), 1)
        self.assertEqual(app.state.get("owner"), ["信息"])
        app.save_label_override(app.rows[0], app._current_template())
        self.assertTrue(os.path.isfile(self.appmod.SESSION_PATH))
        app._on_app_close()
        _pump(app, 0.1)

        # 重新打开：自动恢复同一文件、筛选、搜索词、单标签覆盖
        app2 = self._new_app()
        self._restore(app2)
        self.assertEqual(os.path.abspath(app2.file_path),
                         os.path.abspath(self.x1))
        self.assertEqual(len(app2.rows), 3)
        self.assertEqual(app2.state.get("owner"), ["信息"])
        self.assertEqual(app2.var_search.get(), "审计")
        self.assertEqual(len(app2.view), 1)
        self.assertIsNotNone(app2.label_override(app2.rows[0]))
        self.assertIsNone(app2._task_progress)
        log_text = app2.txt.get("1.0", "end")
        self.assertIn("[恢复]", log_text)

        # 触发导入新文件：筛选和搜索重头开始
        app2.load_file(self.x2, sheet="Sheet1", header_row=1, skip_rows=0)
        _pump(app2, 0.8)
        self.assertEqual(os.path.abspath(app2.file_path),
                         os.path.abspath(self.x2))
        self.assertEqual(len(app2.rows), 2)
        self.assertEqual(app2.state.get("owner"), [])
        self.assertEqual(app2.var_search.get(), "")
        self.assertEqual(len(app2.view), 2)
        with open(self.appmod.SESSION_PATH, encoding="utf-8") as f:
            saved = json.load(f)
        self.assertEqual(os.path.abspath(saved["file"]["path"]),
                         os.path.abspath(self.x2))
        self.assertEqual(saved.get("search"), "")

        # 新会话再恢复，得到的是新文件与默认筛选
        app2._on_app_close()
        _pump(app2, 0.1)
        app3 = self._new_app()
        self._restore(app3)
        self.assertEqual(os.path.abspath(app3.file_path),
                         os.path.abspath(self.x2))
        self.assertEqual(app3.state.get("owner"), [])
        self.assertEqual(app3.var_search.get(), "")

    def test_restore_shows_progress_and_new_import_cancels_it(self):
        app = self._new_app()
        app.load_file(self.x1, sheet="Sheet1", header_row=1, skip_rows=0)
        self.assertEqual(len(app.rows), 3)
        app._on_app_close()
        _pump(app, 0.1)

        app2 = self._new_app()
        entered = threading.Event()
        release = threading.Event()
        real_read = type(app2)._read_import_data

        def slow_read(path, opts):
            if os.path.abspath(path) == os.path.abspath(self.x1):
                entered.set()
                release.wait(8)
            return real_read(path, opts)

        app2._read_import_data = slow_read
        try:
            self.assertTrue(app2.schedule_session_restore(delay=10))
            end = time.time() + 5
            while time.time() < end and not entered.is_set():
                _pump(app2, 0.05)
            self.assertTrue(entered.is_set(), "恢复线程未启动")
            _pump(app2, 0.15)
            self.assertTrue(app2._restore_active)
            dlg = app2._task_progress
            self.assertIsNotNone(dlg, "恢复时没有显示进度窗")
            self.assertEqual(dlg.title(), "恢复上次导入")
            self.assertEqual(str(dlg.bar.cget("mode")), "indeterminate")
            self.assertIn("选择 Excel 文件", dlg.var_detail.get())
            self.assertIn("正在恢复上次导入", app2.lbl_status.cget("text"))

            # 用户改选新文件：恢复被取消，进度窗关闭，迟到结果不再写入界面
            self.assertTrue(app2._cancel_session_restore("改用新文件"))
            self.assertFalse(app2._restore_active)
            self.assertIsNone(app2._task_progress)
            self.assertIsNone(app2._loading_thread)
            app2.load_file(self.x2, sheet="Sheet1", header_row=1, skip_rows=0)
            _pump(app2, 0.3)
            self.assertEqual(os.path.abspath(app2.file_path),
                             os.path.abspath(self.x2))
            self.assertEqual(len(app2.rows), 2)

            release.set()
            end = time.time() + 4
            while time.time() < end:
                _pump(app2, 0.1)
                if "已停止恢复上次导入的文件" in app2.txt.get("1.0", "end"):
                    _pump(app2, 0.3)
                    break
            self.assertEqual(os.path.abspath(app2.file_path),
                             os.path.abspath(self.x2))
            self.assertEqual(len(app2.rows), 2)
            self.assertIsNone(app2._task_progress)
            self.assertIn("已停止恢复上次导入的文件",
                          app2.txt.get("1.0", "end"))
        finally:
            release.set()

    def test_restore_keeps_saved_template_layout_and_table_settings(self):
        # 磁盘上保存的模板：用户拖动坐标、字号、二维码自由位置
        cfg, _ = self.appmod.lt.load_config(
            self.appmod.TEMPLATE_CONFIG_PATH)
        active_id = cfg["active_template_id"]
        tpl = next(t for t in cfg["templates"] if t["id"] == active_id)
        tpl["free_layout"] = True
        dept = next(f for f in tpl["fields"] if f["key"] == "dept")
        dept["label_box"]["x_mm"] = 7.77
        dept["label_box"]["y_mm"] = 8.88
        dept["font_mm"] = 3.3
        tpl["qr"].update({"position": "custom", "x_mm": 33.3, "y_mm": 4.4})
        self.appmod.lt.save_config(self.appmod.TEMPLATE_CONFIG_PATH, cfg)

        app = self._new_app()
        app.load_file(self.x1, sheet="Sheet1", header_row=1, skip_rows=0)
        # 模拟用户在模板编辑器里保存后的状态（运行时与磁盘一致）
        cfg, _ = self.appmod.lt.load_config(
            self.appmod.TEMPLATE_CONFIG_PATH)
        app.template_cfg = cfg
        app.active_template = self.appmod.lt.get_template(cfg, active_id)
        _pump(app, 0.3)
        app.tree.toggle_freeze("dept")
        app.tree.begin_column_drag("dept", app.tree.display_widths()["dept"], 200)
        app.tree.drag_column(260)
        app.tree.end_column_drag(260)
        expected_width = app.tree.display_widths()["dept"]
        app._toggle_filters()
        self.assertTrue(app._filter_collapsed)
        _pump(app, 0.8)
        app._on_app_close()
        _pump(app, 0.1)

        app2 = self._new_app()
        self._restore(app2)
        tpl2 = app2._current_template()
        dept2 = next(f for f in tpl2["fields"] if f["key"] == "dept")
        self.assertAlmostEqual(dept2["label_box"]["x_mm"], 7.77)
        self.assertAlmostEqual(dept2["label_box"]["y_mm"], 8.88)
        self.assertAlmostEqual(dept2["font_mm"], 3.3)
        self.assertEqual(tpl2["qr"]["position"], "custom")
        self.assertAlmostEqual(tpl2["qr"]["x_mm"], 33.3)
        self.assertAlmostEqual(tpl2["qr"]["y_mm"], 4.4)
        self.assertIn("dept", app2.tree.frozen_columns())
        self.assertEqual(app2.tree.display_widths()["dept"], expected_width)
        self.assertTrue(app2._filter_collapsed)
        self.assertEqual(app2.btn_collapse.cget("text"), "展开筛选")

    def test_missing_file_and_corrupt_session_do_not_block_startup(self):
        with open(self.appmod.SESSION_PATH, "w", encoding="utf-8") as f:
            json.dump({"version": 1, "file": {
                "path": os.path.join(self.tmp, "not-exist.xlsx")}},
                f)
        app = self._new_app()
        self._restore(app)
        self.assertEqual(app.rows, [])
        self.assertIn("不存在", app.txt.get("1.0", "end"))

        with open(self.appmod.SESSION_PATH, "w", encoding="utf-8") as f:
            f.write("{broken json")
        self.assertEqual(self.appmod.load_session(), {})
        app2 = self._new_app()
        self.assertEqual(app2.rows, [])


if __name__ == "__main__":
    unittest.main()
