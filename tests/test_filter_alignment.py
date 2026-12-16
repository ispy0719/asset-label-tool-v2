# -*- coding: utf-8 -*-
"""搜索行顶部按钮与筛选网格的对齐、3 行视口与控件统一尺寸回归（真实 Tk 窗口）。

验收点：
- 1440×900 / 1260×800 四列：搜索框右边 = 倒数第二列控件右边；
  “收起筛选”左边 = 最后一列控件左边；“筛选配置…”右边 = 最后一列控件右边；
- 顶部两个按钮严格等宽，中间只留 6~10px 小间距，文字不被截断；
- 筛选视口最多 3 行：行数 ≤3 按实际行数占高且无滚动条，>3 时固定 3 行并
  在右侧出现竖向滚动条，滚轮可上下滚动且不影响主资产表；
- 所有筛选控件（输入 / 单选 / 多选 / 日期区间）同宽同高，搜索框除外；
- 缩放、收起/展开、筛选配置重建后，以上状态全部恢复。

运行：
    python -m unittest discover -s tests -v
"""
from __future__ import annotations

import copy
import json
import os
import sys
import tempfile
import time
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "label-app"))
sys.path.insert(0, os.path.join(ROOT, "label-kit"))
sys.path.insert(0, os.path.join(ROOT, "tests"))

import filter_layout as fl                                   # noqa: E402
from filter_fixture import build_filter_config              # noqa: E402

CONFIG_FILES = [
    os.path.join(ROOT, "label-app", "filter-config.json"),
    os.path.join(ROOT, "label-app", "config.json"),
]
TOL = 1  # 允许 1px 几何误差


def pump(widget, n=40, dt=0.03):
    """运行事件循环，让 after/after_idle 排队的重排真正执行。"""
    for _ in range(n):
        widget.update()
        time.sleep(dt)


def right(widget):
    return widget.winfo_rootx() + widget.winfo_width()


def bottom(widget):
    return widget.winfo_rooty() + widget.winfo_height()


class FilterSearchAlignmentTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        try:
            import app as appmod
        except Exception as exc:                    # 无显示环境直接跳过
            raise unittest.SkipTest(f"界面模块不可用：{exc}")
        cls.appmod = appmod
        cls.config_mtimes = {
            path: os.path.getmtime(path)
            for path in CONFIG_FILES if os.path.exists(path)
        }

    def setUp(self):
        # 不读写用户真实的 filter-config.json：用固定 18 字段夹具的临时副本。
        self._tmp_dir = tempfile.mkdtemp(prefix="filter_layout_")
        self._fixture_path = os.path.join(self._tmp_dir, "filter-config.json")
        with open(self._fixture_path, "w", encoding="utf-8") as handle:
            json.dump(build_filter_config(), handle, ensure_ascii=False)
        self._orig_filter_config_path = self.appmod.FILTER_CONFIG_PATH
        self.appmod.FILTER_CONFIG_PATH = self._fixture_path
        try:
            self.app = self.appmod.App()
        except Exception as exc:                    # 无显示环境直接跳过
            self.appmod.FILTER_CONFIG_PATH = self._orig_filter_config_path
            self._cleanup_tmp()
            raise unittest.SkipTest(f"无法创建主窗口：{exc}")
        self.app.attributes("-topmost", True)

    def _cleanup_tmp(self):
        try:
            import shutil
            shutil.rmtree(self._tmp_dir, ignore_errors=True)
        except Exception:
            pass

    def tearDown(self):
        try:
            self.app.destroy()
        except Exception:
            pass
        finally:
            self.appmod.FILTER_CONFIG_PATH = self._orig_filter_config_path
            self._cleanup_tmp()

    # -- 辅助 --
    def _settle(self, size=None, n=40):
        if size:
            self.app.geometry(size)
        pump(self.app, n=n)
        self.app.update_idletasks()

    def _entry_of(self, label):
        for field in self.appmod.sorted_fields(
                self.app.filter_cfg, visible_only=True):
            if field["label"] == label:
                return self.app.controls[field["key"]]
        self.fail(f"筛选栏没有字段：{label}")

    def _control(self, label):
        return self._entry_of(label)["control_wrap"]

    def _column_control(self, column):
        """取某一列的任一控件外框（网格等宽，列内左右边界一致）。"""
        for entry in self.app.controls.values():
            info = entry["frame"].grid_info()
            try:
                if int(info.get("column", -1)) == column:
                    return entry["control_wrap"]
            except (TypeError, ValueError):
                continue
        self.fail(f"找不到第 {column} 列的筛选控件")

    def _rows(self):
        return fl.row_count(len(self.app.controls), self.app._filter_columns)

    def _assert_close(self, actual, expected, label):
        self.assertLessEqual(
            abs(actual - expected), TOL,
            f"{label} 未对齐：实际 {actual}，期望 {expected}")

    def _assert_grid_alignment(self, columns, tag):
        """搜索框贴倒数第二列右边，按钮组占满最后一列左右边界。"""
        entry = self.app.ent_search
        last = self._column_control(columns - 1)
        prev = self._column_control(columns - 2)
        self._assert_close(right(entry), right(prev),
                           f"{tag} 搜索框右边")
        self._assert_close(self.app.btn_collapse.winfo_rootx(),
                           last.winfo_rootx(), f"{tag} 收起筛选左边")
        self._assert_close(right(self.app.btn_filter_config), right(last),
                           f"{tag} 筛选配置右边")
        self._assert_close(self.app._search_actions.winfo_width(),
                           last.winfo_width(), f"{tag} 按钮组宽度")

    def _assert_buttons_equal(self, tag):
        """两个顶部按钮等宽、间距小、文字完整显示。"""
        a = self.app
        first, second = a.btn_collapse, a.btn_filter_config
        self.assertLessEqual(
            abs(first.winfo_width() - second.winfo_width()), TOL,
            f"{tag} 两个按钮不等宽：{first.winfo_width()} vs "
            f"{second.winfo_width()}")
        gap = second.winfo_rootx() - right(first)
        self.assertGreaterEqual(gap, 0, f"{tag} 两个按钮重叠")
        self.assertLessEqual(gap, 10, f"{tag} 两个按钮间距过大：{gap}px")
        for button, name in ((first, "收起筛选"), (second, "筛选配置")):
            self.assertGreaterEqual(
                button.winfo_width(), button.winfo_reqwidth() - TOL,
                f"{tag} {name} 被压窄：{button.winfo_width()}px < "
                f"需要 {button.winfo_reqwidth()}px")

    def _control_sizes(self):
        widths, heights = set(), set()
        for entry in self.app.controls.values():
            wrap = entry["control_wrap"]
            widths.add(wrap.winfo_width())
            heights.add(wrap.winfo_height())
        return widths, heights

    def _assert_controls_uniform(self, tag):
        """所有筛选控件同宽同高；搜索框是唯一例外。"""
        widths, heights = self._control_sizes()
        self.assertEqual(len(widths), 1, f"{tag} 控件宽度不统一：{sorted(widths)}")
        self.assertEqual(len(heights), 1,
                         f"{tag} 控件高度不统一：{sorted(heights)}")
        self.assertEqual(heights, {fl.CONTROL_HEIGHT_PX},
                         f"{tag} 控件高度不是 {fl.CONTROL_HEIGHT_PX}px")
        return widths.pop(), heights.pop()

    def _row_span(self):
        """实测单行高度：字段名 + 控件 + 行距（字体实际高度可能小于设计值）。"""
        for entry in self.app.controls.values():
            height = entry["frame"].winfo_height()
            if height > 1:
                return height + fl.CELL_ROW_GAP_PX
        return fl.CELL_HEIGHT_PX + fl.CELL_ROW_GAP_PX

    def _assert_filter_bar(self, tag, need):
        """筛选滚动条默认隐藏；只有鼠标进入且确实溢出时才显示。"""
        binder = self.app._filter_scroll_binder
        # 测试机器上真实鼠标可能刚好停在本窗口内，先把悬停状态复位。
        binder.pointer_probe = lambda: False
        binder.hide()
        pump(self.app, n=3, dt=0.01)
        self.assertEqual(binder.needs_scroll, need,
                         f"{tag} 滚动条溢出状态错误")
        self.assertFalse(bool(self.app.filter_scroll.winfo_ismapped()),
                         f"{tag} 滚动条默认必须隐藏")
        old_delay = binder.hide_delay
        binder.hide_delay = 0
        binder.pointer_probe = lambda: True
        binder.notify_enter()
        pump(self.app, n=6, dt=0.01)
        self.assertEqual(bool(self.app.filter_scroll.winfo_ismapped()), need,
                         f"{tag} 悬停后滚动条显隐与溢出不一致")
        binder.pointer_probe = lambda: False
        binder.notify_leave()
        pump(self.app, n=6, dt=0.01)
        self.assertFalse(bool(self.app.filter_scroll.winfo_ismapped()),
                         f"{tag} 移出后滚动条没有隐藏")
        binder.pointer_probe = None
        binder.hide_delay = old_delay

    def _assert_viewport(self, tag):
        """按总行数断言视口高度与滚动条状态。"""
        rows = self._rows()
        total = fl.visible_rows(rows)
        expect_height = total * self._row_span()
        self.assertLessEqual(
            abs(self.app.filter_view.winfo_height() - expect_height), TOL,
            f"{tag} 视口高度 {self.app.filter_view.winfo_height()}px，"
            f"期望 {expect_height}px（{total} 行）")
        need = fl.needs_scroll(rows)
        self.assertEqual(self.app._filter_scroll_visible, need,
                         f"{tag} 滚动条状态错误（总行数 {rows}）")
        self._assert_filter_bar(tag, need)
        self.assertEqual(str(self.app.filter_scroll.cget("orient")), "vertical",
                         f"{tag} 滚动条不是竖向")
        # 只允许筛选区域右侧竖向滚动条：没有横向滚动条、没有页面滚动条。
        self.assertFalse(str(self.app.filter_canvas.cget("xscrollcommand") or ""),
                         f"{tag} 出现横向滚动条")
        children = set(self.app.filter_view.winfo_children())
        self.assertEqual(children - {self.app.filter_canvas,
                                     self.app.filter_scroll}, set(),
                         f"{tag} 筛选区域出现额外滚动容器")
        return rows, total

    def _assert_no_overlap(self, tag):
        """控件互不重叠且都在窗口内，按钮不被裁切。"""
        a = self.app
        win_left, win_top = a.winfo_rootx(), a.winfo_rooty()
        win_right = win_left + a.winfo_width()
        win_bottom = win_top + a.winfo_height()
        for label, widget in (
                ("搜索框", a.ent_search),
                ("按钮组", a._search_actions),
                ("收起筛选", a.btn_collapse),
                ("筛选配置", a.btn_filter_config)):
            self.assertTrue(widget.winfo_ismapped(), f"{tag} {label}未显示")
            self.assertGreaterEqual(widget.winfo_rootx(), win_left - TOL,
                                    f"{tag} {label}越出窗口左边")
            self.assertGreaterEqual(widget.winfo_rooty(), win_top - TOL,
                                    f"{tag} {label}越出窗口上边")
            self.assertLessEqual(right(widget), win_right + TOL,
                                 f"{tag} {label}越出窗口右边")
            self.assertLessEqual(bottom(widget), win_bottom + TOL,
                                 f"{tag} {label}越出窗口下边")
            self.assertGreater(widget.winfo_height(), 20,
                               f"{tag} {label}高度被压成 "
                               f"{widget.winfo_height()}px")
        self.assertLessEqual(right(a.ent_search),
                             a._search_actions.winfo_rootx(),
                             f"{tag} 搜索框与按钮组重叠")
        self.assertLessEqual(right(a.btn_collapse),
                             a.btn_filter_config.winfo_rootx(),
                             f"{tag} 按钮组内部重叠")
        for button in (a.btn_collapse, a.btn_filter_config):
            self.assertGreaterEqual(
                button.winfo_width(), button.winfo_reqwidth() - TOL,
                f"{tag} 按钮被压窄裁切")
        if a._search_wrapped:
            self.assertLessEqual(bottom(a.ent_search),
                                 a._search_actions.winfo_rooty(),
                                 f"{tag} 换行后按钮组压住搜索框")

    def _with_fields(self, count):
        """临时用截断的配置副本重建筛选栏，不写真实配置文件。"""
        cfg = copy.deepcopy(self.app.filter_cfg)
        cfg["fields"] = copy.deepcopy(self._full_fields[:count])
        self.app.filter_cfg = cfg
        self.app._rebuild_filter_controls()
        self._settle()

    def _restore_config(self):
        cfg = copy.deepcopy(self.app.filter_cfg)
        cfg["fields"] = copy.deepcopy(self._full_fields)
        self.app.filter_cfg = cfg
        self.app._rebuild_filter_controls()
        self._settle()

    # -- a1) 1440x900 四列：三处对齐 + 按钮等宽 + 控件同宽同高 --
    def test_alignment_at_1440x900(self):
        self._settle("1440x900")
        self.assertEqual(self.app._filter_columns, 4)
        self.assertFalse(self.app._search_wrapped)
        self._assert_close(
            right(self.app.ent_search),
            right(self._control("卡片编号")), "1440x900 搜索框右边")
        self._assert_close(
            self.app.btn_collapse.winfo_rootx(),
            self._control("发票日期").winfo_rootx(),
            "1440x900 收起筛选左边")
        self._assert_close(
            right(self.app.btn_filter_config),
            right(self._control("发票日期")), "1440x900 筛选配置右边")
        self._assert_buttons_equal("1440x900")
        self._assert_grid_alignment(4, "1440x900")
        width, _ = self._assert_controls_uniform("1440x900")
        self.assertGreaterEqual(width, fl.MIN_CELL_WIDTH_PX,
                                "1440x900 单元格宽度低于最小宽度")
        self._assert_no_overlap("1440x900")
        # 搜索框必须横向铺开，而不是维持旧的固定宽度
        self.assertGreater(self.app.ent_search.winfo_width(), 600,
                           "1440x900 搜索框没有横向扩展")
        # 搜索框是唯一例外：明显宽于普通筛选控件
        self.assertGreater(self.app.ent_search.winfo_width(), width * 2,
                           "搜索框宽度与普通控件没有区分")

    # -- a2) 1260x800 四列 --
    def test_alignment_at_1260x800(self):
        self._settle("1260x800")
        self.assertEqual(self.app._filter_columns, 4)
        self._assert_close(
            right(self.app.ent_search),
            right(self._control("卡片编号")), "1260x800 搜索框右边")
        self._assert_close(
            self.app.btn_collapse.winfo_rootx(),
            self._control("发票日期").winfo_rootx(),
            "1260x800 收起筛选左边")
        self._assert_close(
            right(self.app.btn_filter_config),
            right(self._control("发票日期")), "1260x800 筛选配置右边")
        self._assert_buttons_equal("1260x800")
        self._assert_grid_alignment(4, "1260x800")
        self._assert_controls_uniform("1260x800")
        self._assert_no_overlap("1260x800")

    # -- b) 1440x900：5 行只显示 3 行 + 竖向滚动条 + 滚轮可滚动 --
    def test_three_row_viewport_scrolls_at_1440x900(self):
        self._settle("1440x900")
        rows, total = self._assert_viewport("1440x900")
        self.assertGreater(rows, 3, f"1440x900 只有 {rows} 行，用例前提不成立")
        self.assertEqual(total, 3)
        canvas = self.app.filter_canvas
        self.assertEqual(canvas.yview()[0], 0.0,
                         "筛选视口初始不在顶部")
        # 滚轮向下
        canvas.event_generate("<MouseWheel>", delta=-120)
        pump(self.app, n=6)
        self.assertGreater(canvas.yview()[0], 0.0, "滚轮没有滚动筛选区域")
        # yview 可以继续往下移动
        canvas.yview_moveto(1.0)
        pump(self.app, n=4)
        self.assertGreater(canvas.yview()[0], 0.0, "yview 无法向下移动")
        self.assertAlmostEqual(canvas.yview()[1], 1.0, places=2,
                               msg="滚动到底部时 yview 未到 1.0")
        # 滚到底后继续滚轮不能带动主资产表
        tree_before = self.app.tree.yview()
        canvas.event_generate("<MouseWheel>", delta=-240)
        pump(self.app, n=4)
        self.assertEqual(self.app.tree.yview(), tree_before,
                         "筛选区滚到底后仍把滚轮传给了主资产表")
        self.assertAlmostEqual(canvas.yview()[1], 1.0, places=2,
                               msg="筛选区滚到底后位置漂移")
        # 回到顶部后再用滚轮向上滚，主资产表也不能动
        canvas.yview_moveto(0.0)
        pump(self.app, n=4)
        tree_before = self.app.tree.yview()
        canvas.event_generate("<MouseWheel>", delta=240)
        pump(self.app, n=4)
        self.assertEqual(self.app.tree.yview(), tree_before,
                         "筛选区滚到顶后仍把滚轮传给了主资产表")
        self.assertEqual(canvas.yview()[0], 0.0, "筛选区滚到顶后位置漂移")

    # -- c) 1100x700 三列：行数 >3 仍滚动，控件同宽同高，对齐不重叠 --
    def test_narrow_window_three_columns(self):
        self._settle("1100x700")
        self.assertEqual(self.app._filter_columns, 3,
                         "1100x700 应为 3 列")
        rows, _ = self._assert_viewport("1100x700")
        self.assertGreater(rows, 3, f"1100x700 只有 {rows} 行，用例前提不成立")
        self._assert_controls_uniform("1100x700")
        self._assert_grid_alignment(3, "1100x700")
        self._assert_buttons_equal("1100x700")
        self._assert_no_overlap("1100x700")

    # -- d) 行数 ≤3：滚动条隐藏，高度按实际行数 --
    def test_short_filter_list_hides_scrollbar(self):
        self._settle("1440x900")
        self._full_fields = copy.deepcopy(self.app.filter_cfg["fields"])
        try:
            self._with_fields(8)                     # 4 列 → 2 行
            self.assertEqual(self.app._filter_columns, 4)
            self.assertEqual(self._rows(), 2)
            self._assert_viewport("减少字段-2行")
            self.assertFalse(self.app.filter_scroll.winfo_ismapped(),
                             "2 行时仍显示滚动条")
            self._assert_controls_uniform("减少字段-2行")
            self._assert_grid_alignment(4, "减少字段-2行")

            self._with_fields(9)                     # 4 列 → 3 行
            self.assertEqual(self._rows(), 3)
            self._assert_viewport("减少字段-3行")
            self.assertFalse(self.app.filter_scroll.winfo_ismapped(),
                             "正好 3 行时仍显示滚动条")
            self.assertGreater(self.app.filter_view.winfo_height(),
                               2 * self._row_span(),
                               "3 行视口没有比 2 行高")

            self._with_fields(12)                    # 4 列 → 3 行
            self.assertEqual(self._rows(), 3)
            self._assert_viewport("减少字段-3行整")

            self._with_fields(18)                    # 恢复 18 字段 → 5 行
            self.assertEqual(self._rows(), 5)
            self._assert_viewport("恢复字段-5行")
            self.assertTrue(self.app._filter_scroll_binder.needs_scroll,
                            "恢复 5 行后应重新具备滚动能力")
        finally:
            self._restore_config()

    # -- e) 1440 → 1100 → 1440 + 收起/展开 + 配置重建 --
    def test_resize_toggle_and_rebuild_restore_layout(self):
        self._full_fields = copy.deepcopy(self.app.filter_cfg["fields"])
        self._settle("1440x900")
        self._assert_viewport("往返-1440(前)")
        self._assert_grid_alignment(4, "往返-1440(前)")

        self._settle("1100x700")
        self.assertEqual(self.app._filter_columns, 3)
        self._assert_viewport("往返-1100")
        self._assert_grid_alignment(3, "往返-1100")
        self._assert_controls_uniform("往返-1100")
        self._assert_no_overlap("往返-1100")

        self._settle("1440x900")
        self.assertEqual(self.app._filter_columns, 4)
        self._assert_viewport("往返-1440(后)")
        self._assert_grid_alignment(4, "往返-1440(后)")
        self._assert_controls_uniform("往返-1440(后)")
        self._assert_buttons_equal("往返-1440(后)")
        self._assert_no_overlap("往返-1440(后)")

        # 收起再展开：视口与对齐恢复
        self.app._toggle_filters()
        self._settle(n=20)
        self.assertFalse(self.app._filter_row.winfo_ismapped(),
                         "收起筛选后筛选行仍显示")
        self.app._toggle_filters()
        self._settle()
        self._assert_viewport("收起展开后")
        self._assert_grid_alignment(4, "收起展开后")
        self._assert_buttons_equal("收起展开后")

        # 筛选配置重建（销毁并重建全部控件）
        self.app._rebuild_filter_controls()
        self._settle()
        self._assert_viewport("重建后")
        self._assert_grid_alignment(4, "重建后")
        self._assert_controls_uniform("重建后")
        self._assert_buttons_equal("重建后")

    # -- f) 只读窗口：不得写配置文件 --
    def test_config_files_untouched(self):
        self._settle("1440x900")
        for path, mtime in self.config_mtimes.items():
            self.assertEqual(os.path.getmtime(path), mtime,
                             f"测试改动了配置文件：{path}")


if __name__ == "__main__":
    unittest.main()
