# -*- coding: utf-8 -*-
"""标签模板配置窗口：尺寸、字段样式、二维码、纸张和绑定关系。"""
from __future__ import annotations

import copy
import csv
import json
import os
import re
import time
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, ttk

from PIL import Image, ImageDraw, ImageTk

from label_renderer import LabelRenderer, qr_payload_stats
import label_template as lt
from label_audit import problem_text
from primary_key_dialog import show_primary_key_problem_dialog
import import_check as ic
from ui_tooltip import attach_interactive_tooltips, attach_tooltip
import ui_controls
import ui_theme

LOGO_EXTENSIONS = {".jpg", ".jpeg", ".jpge", ".png"}
SAMPLE_ROW = {
    "row": 2,
    "dept": "信息科（黄）",
    "name": "高清视讯终端",
    "model": "视联动力：Venus-MGO-HDU2",
    "date": "2025-11-19",
    "cz": "310101E00000000000000008",
    "zc": "06-00-0-0-00-0000-0001",
}
QR_CONTENT_SOURCE_HINT = (
    "默认包含与标签显示字段相同的项目，但二维码字段值始终读取"
    " Excel 原始数据，不使用标签上的人工修改内容。"
    "可勾选或取消项目，也可加入标签上未显示的 Excel 列。")
QR_CONTENT_PRIVACY_HINT = (
    "注意：二维码会以明文包含所有已选字段，请确认其中没有敏感信息。"
    "字段越多、内容越长，二维码越密，热敏打印后越容易扫不出。")
REGION_NAMES = {
    "none": "未选中",
    "label": "整张标签",
    "page": "整页纸张",
    "header": "整个页眉",
    "hospital": "医院抬头",
    "asset_tag": "固定资产标识",
    "dept": "科室",
    "name": "名称",
    "model": "型号",
    "date": "入账日期",
    "cz": "财政编号",
    "zc": "资产编号",
    "code": "编号区域",
    "qr": "二维码",
    "logo": "Logo图片",
}
NUDGE_MM = 0.2
PREVIEW_ZOOM_STEPS = (0.5, 0.75, 1.0, 1.25, 1.5, 2.0, 3.0, 4.0)
AUTO_LAYOUT_MIN_WIDTH = 96   # 「自动排版」四个汉字的最小像素宽，禁止被右侧挤压

TEMPLATE_HELP = {
    "复制当前": "复制当前模板为独立副本。副本可以单独修改，不会影响原模板。",
    "删除当前": "删除当前模板。至少必须保留一套模板，删除前会再次确认。",
    "保存模板": "保存当前全部设置并应用到后续审核、预览、PNG、PDF 和打印。",
    "取消": "放弃本次未保存的模板修改。若有改动，会提示保存或放弃。",
    "−": "缩小预览显示。只改变查看比例，不改变标签或打印尺寸。",
    "+": "放大预览显示。只改变查看比例，不改变标签或打印尺寸。",
    "恢复": "恢复为 100% 自适应预览比例。",
    "撤回": "撤回上一步（Ctrl+Z）",
    "前进": "恢复下一步（Ctrl+Y）",
    "自动排版": "根据当前尺寸和显示字段重新生成一版基础布局，之后仍可手动调整。",
    "框选": "开启框选工具后，在预览图上拖动矩形。框到的医院抬头、固定资产标识、"
            "表头名称和字段内容会全部加入多选；再次点击关闭框选工具。",
    "模板名称": "模板在模板选择列表中显示的名称。建议写清尺寸和适用场景。",
    "尺寸预设": "选择常用标签或纸张规格。切换后会按所选尺寸重新生成布局。",
    "纸张方向": "切换横向或纵向。程序会交换纸张和标签宽高，并重新计算多联行列。",
    "标签宽度 mm": "单张标签的实际打印宽度，单位为毫米。",
    "标签高度 mm": "单张标签的实际打印高度，单位为毫米。",
    "安全边距 mm": "内容不能进入的标签四周安全区域，用于避免打印机偏移裁切。",
    "DPI": "模板输出分辨率（预览、PDF、PNG 用）。实际打印时会自动识别所选打印机的物理分辨率（如 203dpi、300dpi）并按它渲染，不依赖这里的值。",
    "字体": "模板默认字体。单个字段仍可在字段样式页单独覆盖。",
    "显示医院抬头与固定资产标识": "控制标签页眉是否显示医院名称和“固定资产”标识。",
    "医院抬头": "标签顶部显示的医院名称。可以按模板单独修改。",
    "固定资产标识": "标签顶部右侧显示的资产标识文字。",
    "显示文字": "该页眉元素在标签上的文字内容。两个页眉元素各自独立修改。",
    "页眉字号 mm": "医院抬头和固定资产标识共用的旧版字号；两个元素的新样式页签可分别覆盖。",
    "在标签上显示": "勾选后该字段会出现在标签和默认二维码字段列表中。",
    "表头名称": "该字段在标签上显示的标题。例如 Excel 表头是“资产名称”，这里可改为“名称”。",
    "手动填写字段内容": "勾选后使用人工内容代替 Excel 原值；只影响标签显示，二维码仍读原值。",
    "恢复原值": "取消人工内容，恢复读取当前资产行的 Excel 原始字段值。",
    "字段内容（可回车换行）": "可直接输入和按回车换行。开始输入后会自动进入手动内容模式。",
    "行距 mm（0=自动）": "设置多行内容的行间距。0 表示根据字号自动计算。",
    "X 坐标 mm": "元素左边距离标签左边的毫米位置。可用鼠标拖动或方向键微调。",
    "Y 坐标 mm": "元素顶部距离标签顶部的毫米位置。",
    "字号 mm": "当前表头或字段内容的字号。标签实际打印使用毫米单位。",
    "最大行数": "字段内容最多显示的行数。手动回车超过该数量时程序会自动提高上限。",
    "宽度 mm（空=自动）": "字段内容可使用的最大宽度。留空时自动使用剩余打印宽度。",
    "颜色": "文字颜色。支持 #RRGGBB，例如 #000000 是黑色。",
    "选色": "打开颜色选择器设置文字颜色。",
    "加粗": "让当前表头或字段内容以加粗效果显示。",
    "立即刷新（可选）": "手动立即应用当前字段设置。正常输入时预览也会自动刷新。",
    "上移": "把当前字段在标签显示顺序中向上移动。",
    "下移": "把当前字段在标签显示顺序中向下移动。",
    "左对齐": "将选中的多个元素按最左侧位置对齐。",
    "水平居中": "将选中的多个元素按水平中心对齐。",
    "右对齐": "将选中的多个元素按最右侧位置对齐。",
    "顶对齐": "将选中的多个元素按顶部位置对齐。",
    "垂直居中": "将选中的多个元素按垂直中心对齐。",
    "底对齐": "将选中的多个元素按底部位置对齐。",
    "横向等距": "让选中的多个元素在水平方向等间距排列。",
    "纵向等距": "让选中的多个元素在垂直方向等间距排列。",
    "应用到所选": "把当前字体、字号、颜色和加粗设置应用到全部框选元素。",
    "显示二维码": "控制二维码是否出现在标签上。",
    "位置": "选择二维码固定在右下、左下或自由位置。",
    "尺寸方式": "自动按二维码内容计算尺寸，或固定使用指定大小。",
    "二维码尺寸 mm": "固定尺寸模式下二维码的边长。",
    "最小尺寸 mm": "自动模式下二维码不能小于该边长。",
    "边距 mm": "二维码距离标签边缘的安全距离。",
    "保护边距 mm": "二维码四周留出的白色保护区，防止文字和噪声污染二维码。",
    "恢复默认字段": "二维码默认重新使用与标签显示字段相同的字段，但字段值仍读 Excel 原值。",
    "全选": "选中当前区域中的全部可选字段。",
    "清空": "清除当前区域的全部选择。",
    "主键字段": "选择移动端扫码后用于定位资产的唯一字段。存在空值或重复值时不能使用。",
    "导出主键映射…": "导出生成主键、原始字段值、Excel 行号和资产编号的 CSV 对照表。",
    "选择图片": "选择 JPG、JPEG 或 PNG 作为标签 Logo。插入后自动放到不压文字和二维码的空白处；"
                "未选择时标签保持原样。",
    "清除": "移除当前 Logo，不删除原始图片文件。",
    "在标签上显示 Logo": "控制 Logo 是否出现在标签、PNG、PDF 和实际打印中。",
    "最大宽度 mm": "Logo 可使用的最大宽度。保持比例时会自动缩小，不会拉伸。",
    "最大高度 mm": "Logo 可使用的最大高度。",
    "保持图片原始比例": "勾选后按原图宽高比缩放，避免 Logo 变形。",
    "绑定科室": "该模板优先匹配包含此科室名称的资产。留空表示不限制科室。",
    "绑定资产类型": "该模板优先匹配包含此资产类型的资产。留空表示不限制类型。",
}


def manual_line_count(text: str) -> int:
    return max(1, str(text or "").count("\n") + 1)


HEX_COLOR_RE = re.compile(r"#[0-9A-Fa-f]{6}")


def normalize_hex_color(value) -> str:
    """只接受完整的 #RRGGBB，返回大写；不完整或非法返回空串。"""
    value = str(value or "").strip()
    return value.upper() if HEX_COLOR_RE.fullmatch(value) else ""


def hex_to_rgb(color: str) -> tuple[int, int, int]:
    return (int(color[1:3], 16), int(color[3:5], 16), int(color[5:7], 16))


class ColorPickerDialog(tk.Toplevel):
    """应用内选色器：常用色块 + HEX 输入，点确定才把颜色交回调用方。

    不使用 Windows 原生颜色对话框，避免默认 RGB(0,0,0) 让人误以为选色
    失败。色块、大色块预览、HEX 与 RGB 始终同步；非法输入只提示并保留
    上一个有效颜色，不会静默变黑。
    """

    PRESET_COLORS = (
        ("黑色", "#000000"),
        ("白色", "#FFFFFF"),
        ("红色", "#E53935"),
        ("橙色", "#FB8C00"),
        ("黄色", "#FDD835"),
        ("绿色", "#43A047"),
        ("青色", "#00ACC1"),
        ("蓝色", "#1E88E5"),
        ("紫色", "#8E24AA"),
        ("粉色", "#EC407A"),
        ("棕色", "#6D4C41"),
        ("灰色", "#757575"),
    )
    COLUMNS = 4

    def __init__(self, master, initial: str = "#000000"):
        super().__init__(master)
        ui_theme.apply_theme(self)
        self.title("选择颜色")
        self.resizable(True, True)
        self.result = None
        self._loading = False
        self._valid_color = normalize_hex_color(initial) or "#000000"
        self.swatch_buttons: dict[str, tk.Button] = {}
        self._build()
        self._apply_color(self._valid_color, sync_entry=True)
        self.protocol("WM_DELETE_WINDOW", self._cancel)
        self.bind("<Escape>", lambda _e: self._cancel())
        self.bind("<Return>", lambda _e: self._confirm())
        self._center_on_parent()

    # ------------------------------------------------------------ 构建
    def _build(self):
        outer = ttk.Frame(self, padding=14)
        outer.pack(fill="both", expand=True)

        ttk.Label(outer, text="当前颜色", font=ui_theme.FONT_HEADING
                  ).pack(anchor="w")
        self.preview = tk.Canvas(
            outer, width=272, height=64, highlightthickness=2,
            highlightbackground=ui_theme.BORDER_STRONG, background="#000000")
        self.preview.pack(fill="x", pady=(4, 10))

        row = ttk.Frame(outer)
        row.pack(fill="x")
        ttk.Label(row, text="HEX").pack(side="left")
        self.var_hex = tk.StringVar(value=self._valid_color)
        self.ent_hex = ttk.Entry(row, textvariable=self.var_hex, width=12)
        self.ent_hex.pack(side="left", padx=(6, 12))
        self.lbl_rgb = ttk.Label(row, text="")
        self.lbl_rgb.pack(side="left")
        self.var_hex.trace_add("write", self._on_hex_changed)

        self.var_warning = tk.StringVar()
        self.lbl_warning = ttk.Label(
            outer, textvariable=self.var_warning,
            foreground=ui_theme.BRICK, wraplength=276, justify="left")
        self.lbl_warning.pack(anchor="w", pady=(4, 0))

        ttk.Label(outer, text="常用颜色（点击色块即选中）",
                  font=ui_theme.FONT_HEADING).pack(anchor="w", pady=(10, 4))
        grid = ttk.Frame(outer)
        grid.pack(fill="x")
        for index, (_name, color) in enumerate(self.PRESET_COLORS):
            button = tk.Button(
                grid, text="", width=6, height=2, borderwidth=0,
                relief="flat", background=color, activebackground=color,
                highlightthickness=1,
                highlightbackground=ui_theme.BORDER_STRONG,
                highlightcolor=ui_theme.BORDER_STRONG,
                command=lambda c=color: self._select_preset(c))
            button.grid(row=index // self.COLUMNS,
                        column=index % self.COLUMNS,
                        padx=4, pady=4, sticky="nsew")
            self.swatch_buttons[color] = button

        actions = ttk.Frame(outer)
        actions.pack(fill="x", pady=(14, 0))
        ttk.Button(actions, text="取消", command=self._cancel
                   ).pack(side="right")
        ttk.Button(actions, text="确定", style="Big.TButton",
                   command=self._confirm).pack(side="right", padx=(0, 8))

    def _center_on_parent(self):
        """按内容尺寸居中到父窗口，并夹在屏幕内，适配高 DPI 与窄屏。"""
        self.update_idletasks()
        width = self.winfo_reqwidth()
        height = self.winfo_reqheight()
        screen_w = self.winfo_screenwidth()
        screen_h = self.winfo_screenheight()
        width = min(width, max(200, screen_w - 40))
        height = min(height, max(200, screen_h - 60))
        parent = self.master
        try:
            px = parent.winfo_rootx()
            py = parent.winfo_rooty()
            pw = parent.winfo_width() or screen_w
            ph = parent.winfo_height() or screen_h
            x = px + (pw - width) // 2
            y = py + (ph - height) // 2
        except tk.TclError:
            x = (screen_w - width) // 2
            y = (screen_h - height) // 2
        x = max(0, min(x, screen_w - width))
        y = max(0, min(y, screen_h - height))
        self.geometry(f"{width}x{height}+{x}+{y}")

    # ------------------------------------------------------------ 状态
    def _apply_color(self, color: str, sync_entry: bool = False) -> bool:
        """把颜色同步到大色块、HEX、RGB 和色块选中态。"""
        color = normalize_hex_color(color)
        if not color:
            return False
        self._valid_color = color
        self._loading = True
        try:
            if sync_entry and self.var_hex.get().strip().upper() != color:
                self.var_hex.set(color)
        finally:
            self._loading = False
        self._paint_preview(color)
        self._update_rgb(color)
        self._update_swatch_selection(color)
        self.var_warning.set("")
        return True

    def _paint_preview(self, color: str):
        self.preview.configure(background=color)

    def _update_rgb(self, color: str):
        r, g, b = hex_to_rgb(color)
        self.lbl_rgb.configure(text=f"RGB({r}, {g}, {b})")

    def _update_swatch_selection(self, color: str):
        for swatch, button in self.swatch_buttons.items():
            selected = swatch.upper() == color
            button.configure(
                highlightthickness=3 if selected else 1,
                highlightbackground=(ui_theme.INK if selected
                                     else ui_theme.BORDER_STRONG),
                highlightcolor=(ui_theme.INK if selected
                                else ui_theme.BORDER_STRONG))

    def _select_preset(self, color: str):
        self._apply_color(color, sync_entry=True)
        self.ent_hex.focus_set()

    def _on_hex_changed(self, *_args):
        if self._loading:
            return
        text = self.var_hex.get().strip()
        color = normalize_hex_color(text)
        if color:
            self._apply_color(color, sync_entry=False)
        elif text:
            # 非法值只提示，保留大色块/HEX 上一次有效颜色，不静默变黑。
            self.var_warning.set(
                f"颜色无效：请输入完整的 #RRGGBB，例如 #E53935；"
                f"上次有效颜色 {self._valid_color}")
        else:
            self.var_warning.set("")

    # ------------------------------------------------------------ 动作
    def _confirm(self):
        color = normalize_hex_color(self.var_hex.get())
        if not color:
            self.var_warning.set(
                f"颜色无效：请输入完整的 #RRGGBB；"
                f"上次有效颜色 {self._valid_color}")
            self.ent_hex.focus_set()
            return
        self.result = color
        self.destroy()

    def _cancel(self):
        self.result = None
        self.destroy()

    def show(self):
        """模态显示并返回选中的 #RRGGBB；取消或关闭返回 None。"""
        try:
            self.deiconify()
            self.lift()
            self.update()
            self.grab_set()
        except tk.TclError:
            pass
        self.wait_window(self)
        return self.result


class LabelTemplateDialog(tk.Toplevel):
    """编辑并返回模板配置副本；原始文件和其他设置不受影响。"""

    def __init__(self, master, config: dict, active_id: str | None = None,
                 available_fields: list | None = None,
                 sample_row: dict | None = None,
                 auto_layout: bool = False,
                 all_rows: list | None = None,
                 source_path: str = "",
                 sheet_name: str = "",
                 header_row: int = 0):
        super().__init__(master)
        ui_theme.apply_theme(self)
        self.title("标签尺寸与模板配置")
        self.geometry("1080x760")
        self.minsize(920, 680)
        self.config_data = lt.normalize_config(config)
        self.available_fields = list(available_fields or [])
        self.sample_row = dict(SAMPLE_ROW)
        if sample_row:
            self.sample_row.update(sample_row)
        self.primary_rows = list(all_rows or [])
        if not self.primary_rows and sample_row:
            self.primary_rows = [dict(self.sample_row)]
        self.source_path = str(source_path or "")
        self.sheet_name = str(sheet_name or "")
        self.header_row = int(header_row or 0)
        self.active_id = active_id or self.config_data["active_template_id"]
        self.result_config = None
        self._loading = False
        self._preview_after = None
        self._preview_photo = None
        self._active_region = "label"
        self._preview_region_boxes = {}
        self._preview_origin = (0, 0)
        self._preview_scale = 1.0
        self._preview_image_size = (1, 1)
        self._preview_zoom = 1.0
        self._pending_zoom_anchor = None
        self._pending_focus_center = None
        self._drag_state = None
        self._selected_components = set()
        self._marquee_state = None
        self._marquee_item = None
        self._field_update_after = None
        self._loading_field = False
        self._header_update_after = None
        self._loading_header = False
        self._header_style_vars = {}
        self._header_color_buttons = {}
        self._header_xy_dirty = {}
        self._committing_color = False
        self._multi_style_loading = False
        self._multi_controls_dirty = False
        self._multi_update_after = None
        self._field_style_canvases = {}
        self._field_style_scrollbars = {}
        self._tab_scrolls = {}           # 页签名 → AutoHideScrollFrame
        self._editor_mode_after = None
        self._large_editor_mode = False
        self._undo_stack = []
        self._redo_stack = []
        self._undo_group = None
        self._undo_time = 0.0
        self._undo_restoring = False
        self._auto_layout_note = ""
        self._field_index = 0
        self.qr_content_vars = {}
        self._build()
        attach_interactive_tooltips(
            self, TEMPLATE_HELP,
            "修改后观察实时预览；点击底部“保存模板”后才会用于审核、导出和打印。")
        attach_tooltip(
            self.nb,
            "模板设置标签页：尺寸与页眉、字段与字号、二维码与纸张、"
            "二维码内容、Logo、默认绑定。所有设置保存后统一生效。")
        attach_tooltip(
            self.preview_canvas,
            "标签预览：单击选择元素；拖动调整位置；方向键微调；"
            "Ctrl+滚轮缩放。预览使用与打印相同的渲染器。")
        attach_tooltip(
            self.field_list,
            "当前模板的字段列表。勾号表示标签显示，叉号表示隐藏；"
            "选择字段后可在右侧修改表头和内容样式。")
        attach_tooltip(
            self.qr_scan_text,
            "扫码结果预览：显示二维码实际将编码的完整文本。"
            "第一行 PRIMARY_KEY 是关联主键，其余字段值始终读取 Excel 原始数据。")
        for var in (self.var_width, self.var_height, self.var_sheet_enabled):
            var.trace_add(
                "write", lambda *_: self._schedule_editor_scale_update())
        self._refresh_template_list()
        self._load_template(self.active_id)
        self._saved_snapshot = self._config_signature()
        if auto_layout:
            self.after_idle(
                lambda: self._auto_layout_current("已按新表格自动生成初版布局"))
        self.protocol("WM_DELETE_WINDOW", self._cancel)
        self.grab_set()

    def _build(self):
        # 先固定底部操作栏，避免可扩展的内容区把保存按钮挤出窗口。
        bottom = ttk.Frame(self, padding=(10, 0, 10, 10))
        bottom.pack(side="bottom", fill="x")
        ttk.Separator(self, orient="horizontal").pack(side="bottom", fill="x")
        self.btn_cancel = ttk.Button(
            bottom, text="取消", command=self._cancel)
        self.btn_cancel.pack(side="right")
        self.btn_save = ttk.Button(
            bottom, text="保存模板", style="Big.TButton",
            command=self._save)
        self.btn_save.pack(side="right", padx=8)

        body = ttk.Frame(self, padding=10)
        body.pack(side="top", fill="both", expand=True)
        self.body = body
        body.columnconfigure(0, weight=3)
        body.columnconfigure(1, weight=2)
        body.rowconfigure(1, weight=1)

        top = ttk.Frame(body)
        top.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 8))
        ttk.Label(top, text="模板",
                  font=ui_theme.FONT_HEADING).pack(side="left")
        self.var_template = tk.StringVar()
        self.cb_template = ttk.Combobox(top, textvariable=self.var_template,
                                        state="readonly", width=34)
        self.cb_template.pack(side="left", padx=(6, 8))
        self.cb_template.bind("<<ComboboxSelected>>",
                              self._on_template_selected)
        ttk.Button(top, text="复制当前", command=self._duplicate).pack(side="left")
        ttk.Button(top, text="删除当前", command=self._delete).pack(side="left",
                                                                  padx=6)
        ttk.Label(top, text="修改后先点「保存模板」，再关闭窗口生效。",
                  foreground="#666666").pack(side="right")

        self.nb = ttk.Notebook(body)
        self.nb.grid(row=1, column=0, sticky="nsew", padx=(0, 10))
        self._build_basic_tab()
        self._build_fields_tab()
        self._build_qr_tab()
        self._build_qr_content_tab()
        self._build_logo_tab()
        self._build_bind_tab()

        preview = ttk.LabelFrame(body, text="实时预览（与打印同一渲染器）",
                                 padding=8)
        preview.grid(row=1, column=1, sticky="nsew")
        self.preview_frame = preview
        preview_bar = ttk.Frame(preview)
        preview_bar.pack(fill="x")
        ttk.Label(preview_bar,
                  text="Ctrl+Z 撤回 · Ctrl+Y 前进 · Ctrl+滚轮缩放",
                  foreground="#666666").pack(side="left")
        control_bar = ttk.Frame(preview)
        control_bar.pack(fill="x", pady=(0, 6))
        # 三段固定布局：自动排版固定列宽在左，前进/撤回靠右，互不挤压。
        control_bar.columnconfigure(1, weight=1)
        self.btn_auto_layout = ui_controls.DieCutButton(
            control_bar, "自动排版",
            command=lambda: self._auto_layout_current("已重新自动排版"),
            min_width=AUTO_LAYOUT_MIN_WIDTH)
        self.btn_auto_layout.grid(row=0, column=0, sticky="w")
        control_bar.columnconfigure(
            0, minsize=max(AUTO_LAYOUT_MIN_WIDTH,
                           self.btn_auto_layout.winfo_reqwidth()))
        self.var_marquee_tool = tk.BooleanVar(value=False)
        self.btn_marquee = ttk.Checkbutton(
            control_bar, text="框选", variable=self.var_marquee_tool,
            style="Toolbutton", command=self._toggle_marquee_tool)
        self.btn_marquee.grid(row=0, column=1, sticky="w", padx=(12, 0))
        attach_tooltip(self.btn_marquee, TEMPLATE_HELP["框选"])
        # 前进/撤回用 30x30 紧凑曲箭头，不显示文字。
        self.btn_undo = ui_controls.icon_button(
            control_bar, "undo", command=self._undo, state="disabled")
        self.btn_undo.grid(row=0, column=3, sticky="e", padx=(4, 0))
        self.btn_redo = ui_controls.icon_button(
            control_bar, "redo", command=self._redo, state="disabled")
        self.btn_redo.grid(row=0, column=2, sticky="e")
        attach_tooltip(self.btn_undo, TEMPLATE_HELP["撤回"])
        attach_tooltip(self.btn_redo, TEMPLATE_HELP["前进"])
        # 缩放控件单独一行：10pt 字号下与撤回/前进同排会挤掉「+」和「恢复」。
        zoom_bar = ttk.Frame(preview)
        zoom_bar.pack(fill="x", pady=(0, 6))
        ttk.Button(
            zoom_bar, text="−", width=3,
            command=lambda: self._change_preview_zoom(-1)
        ).pack(side="left")
        self.var_preview_zoom = tk.StringVar(value="100")
        self.ent_preview_zoom = ttk.Entry(
            zoom_bar, textvariable=self.var_preview_zoom,
            width=5, justify="center")
        self.ent_preview_zoom.pack(side="left", padx=3)
        ttk.Label(zoom_bar, text="%").pack(side="left")
        self.ent_preview_zoom.bind(
            "<Return>", self._apply_preview_zoom_entry)
        self.ent_preview_zoom.bind(
            "<KP_Enter>", self._apply_preview_zoom_entry)
        self.ent_preview_zoom.bind(
            "<FocusOut>", self._apply_preview_zoom_entry)
        self.ent_preview_zoom.bind(
            "<FocusIn>",
            lambda _event: self.after_idle(
                lambda: self.ent_preview_zoom.selection_range(
                    0, "end")))
        ttk.Button(
            zoom_bar, text="+", width=3,
            command=lambda: self._change_preview_zoom(1)
        ).pack(side="left")
        ttk.Button(
            zoom_bar, text="恢复", command=self._reset_preview_zoom
        ).pack(side="left", padx=(6, 0))

        canvas_wrap = ttk.Frame(preview)
        canvas_wrap.pack(fill="both", expand=True)
        canvas_wrap.rowconfigure(0, weight=1)
        canvas_wrap.columnconfigure(0, weight=1)
        self.preview_canvas = tk.Canvas(
            canvas_wrap, bg=ui_theme.SUNKEN, highlightthickness=1,
            highlightbackground=ui_theme.BORDER_STRONG, width=360, height=470,
            takefocus=1)
        preview_vsb = ttk.Scrollbar(
            canvas_wrap, orient="vertical",
            command=self.preview_canvas.yview)
        preview_hsb = ttk.Scrollbar(
            canvas_wrap, orient="horizontal",
            command=self.preview_canvas.xview)
        self.preview_canvas.configure(
            xscrollcommand=preview_hsb.set,
            yscrollcommand=preview_vsb.set)
        self.preview_canvas.grid(row=0, column=0, sticky="nsew")
        # 预览滚动条默认隐藏：鼠标进入画布且对应方向溢出时才覆盖显示，
        # 不再用 grid 常驻占用右侧 / 底部 12px。
        self.preview_vsb = preview_vsb
        self.preview_hsb = preview_hsb
        self._preview_scrollbars = [
            ui_controls.AutoHideScrollbarBinder(
                self.preview_canvas, preview_vsb),
            ui_controls.AutoHideScrollbarBinder(
                self.preview_canvas, preview_hsb),
        ]
        self.preview_canvas.bind("<Button-1>", self._on_preview_click)
        self.preview_canvas.bind("<ButtonPress-1>", self._on_drag_start, add="+")
        self.preview_canvas.bind("<B1-Motion>", self._on_drag_motion, add="+")
        self.preview_canvas.bind("<ButtonRelease-1>", self._on_drag_end, add="+")
        self.preview_canvas.bind(
            "<MouseWheel>", self._on_preview_mousewheel, add="+")
        self.preview_canvas.bind(
            "<Button-4>", self._on_preview_mousewheel, add="+")
        self.preview_canvas.bind(
            "<Button-5>", self._on_preview_mousewheel, add="+")
        for key in ("Left", "Right", "Up", "Down"):
            self.bind(f"<Control-{key}>", self._nudge_active, add="+")
            self.preview_canvas.bind(
                f"<{key}>", self._nudge_preview_selection, add="+")
        self.bind("<Control-z>", self._undo, add="+")
        self.bind("<Control-Z>", self._undo, add="+")
        self.bind("<Control-y>", self._redo, add="+")
        self.bind("<Control-Y>", self._redo, add="+")
        self.lbl_preview = ttk.Label(
            preview, text="", foreground="#555555", wraplength=350,
            justify="left")
        self.lbl_preview.pack(fill="x", pady=(6, 0))
        self.lbl_layout_warning = ttk.Label(
            preview, text="", foreground="#C00000",
            font=ui_theme.FONT_HEADING, wraplength=350, justify="left")
        self.lbl_layout_warning.pack(fill="x", pady=(4, 0))

    def _bind_region(self, widget, region: str | callable):
        """控件获得焦点或点击时，把预览遮罩切到对应元素。"""
        def activate(_event=None):
            key = region() if callable(region) else region
            self._set_active_region(key)
        widget.bind("<FocusIn>", activate, add="+")
        widget.bind("<Button-1>", activate, add="+")

    def _toggle_marquee_tool(self):
        """切换显式框选模式；开启时用十字光标提示可以拖框。"""
        enabled = bool(self.var_marquee_tool.get())
        try:
            self.preview_canvas.configure(
                cursor="crosshair" if enabled else "")
        except tk.TclError:
            pass
        if enabled:
            self._selected_components.clear()
            self._active_region = "none"
            self._sync_multi_controls()
            self._schedule_preview()

    def _begin_marquee(self, canvas_x: float, canvas_y: float):
        """在预览图片范围内开始绘制框选矩形。"""
        local_x = canvas_x - self._preview_origin[0]
        local_y = canvas_y - self._preview_origin[1]
        width, height = self._preview_image_size
        if not (0 <= local_x <= width and 0 <= local_y <= height):
            return False
        self._selected_components.clear()
        self._sync_multi_controls()
        self._marquee_state = {
            "x": canvas_x, "y": canvas_y,
            "current_x": canvas_x, "current_y": canvas_y,
        }
        if self._marquee_item is not None:
            self.preview_canvas.delete(self._marquee_item)
        self._marquee_item = self.preview_canvas.create_rectangle(
            canvas_x, canvas_y, canvas_x, canvas_y,
            outline="#F57C00", width=2, dash=(4, 2),
            fill="#FFE0B2", stipple="gray25")
        return True

    def _set_active_region(self, region: str):
        region = region or "label"
        if region == self._active_region:
            return
        self._active_region = region
        if hasattr(self, "field_style_notebook"):
            if region.startswith("label:"):
                self.nb.select(1)
                self.field_style_notebook.select(0)
            elif region.startswith("value:"):
                self.nb.select(1)
                self.field_style_notebook.select(1)
        self._schedule_preview()

    def _push_undo(self, group: str | None = None):
        """保存编辑前快照；相同短操作组在短时间内合并。"""
        if self._undo_restoring:
            return
        now = time.monotonic()
        if (group and group == self._undo_group
                and now - self._undo_time < 0.7):
            self._undo_time = now
            return
        snapshot = self._history_snapshot()
        if self._undo_stack and self._undo_stack[-1] == snapshot:
            return
        self._undo_stack.append(snapshot)
        self._redo_stack.clear()
        if len(self._undo_stack) > 100:
            del self._undo_stack[0]
        self._undo_group = group
        self._undo_time = now
        self._update_history_buttons()

    def _history_snapshot(self) -> dict:
        return {
            "config": copy.deepcopy(self.config_data),
            "active_id": self.active_id,
        }

    def _restore_history_snapshot(self, snapshot: dict):
        self._undo_restoring = True
        self._undo_group = None
        try:
            self.config_data = copy.deepcopy(snapshot["config"])
            self.active_id = snapshot["active_id"]
            self.config_data["active_template_id"] = self.active_id
            self._refresh_template_list()
            self._load_template(self.active_id)
            self._schedule_preview()
        finally:
            self._undo_restoring = False
            self._update_history_buttons()

    def _update_history_buttons(self):
        if hasattr(self, "btn_undo"):
            self.btn_undo.configure(
                state="normal" if self._undo_stack else "disabled")
        if hasattr(self, "btn_redo"):
            self.btn_redo.configure(
                state="normal" if self._redo_stack else "disabled")

    def _undo(self, _event=None):
        """恢复上一份模板快照，可连续执行。"""
        if not self._undo_stack:
            return "break"
        current = self._history_snapshot()
        snapshot = self._undo_stack.pop()
        self._redo_stack.append(current)
        if len(self._redo_stack) > 100:
            del self._redo_stack[0]
        self._restore_history_snapshot(snapshot)
        return "break"

    def _redo(self, _event=None):
        """恢复下一次被撤回的模板状态，可连续执行。"""
        if not self._redo_stack:
            return "break"
        current = self._history_snapshot()
        snapshot = self._redo_stack.pop()
        self._undo_stack.append(current)
        if len(self._undo_stack) > 100:
            del self._undo_stack[0]
        self._restore_history_snapshot(snapshot)
        return "break"

    def _region_display_name(self, region: str) -> str:
        if ":" in region:
            role, key = region.split(":", 1)
            base = REGION_NAMES.get(key, key)
            return f"{base}的{'表头名称' if role == 'label' else '字段内容'}"
        return REGION_NAMES.get(region, region)

    @staticmethod
    def _preview_zoom_target(current: float, direction: int) -> float:
        index = min(
            range(len(PREVIEW_ZOOM_STEPS)),
            key=lambda i: abs(PREVIEW_ZOOM_STEPS[i] - current))
        return PREVIEW_ZOOM_STEPS[
            max(0, min(len(PREVIEW_ZOOM_STEPS) - 1, index + direction))]

    @staticmethod
    def _parse_preview_zoom(text: str):
        value = str(text or "").strip()
        if value.endswith("%"):
            value = value[:-1].strip()
        try:
            percent = float(value)
        except (TypeError, ValueError):
            return None
        if not 50.0 <= percent <= 400.0:
            return None
        return percent / 100.0

    @staticmethod
    def _format_preview_zoom(value: float) -> str:
        return f"{value * 100:g}"

    def _preview_focus_box(self):
        boxes = self._preview_region_boxes

        def box_for(key):
            if not key:
                return None
            box_key = ("qr_protected"
                       if key == "qr" and "qr_protected" in boxes else key)
            return boxes.get(box_key)

        selected = [
            box for box in (box_for(key)
                            for key in self._selected_components)
            if box
        ]
        if not selected:
            active = self._active_region or ""
            if active not in ("", "none", "label", "page"):
                box = box_for(active)
                if box:
                    selected = [box]
        if not selected:
            return None
        return (
            min(box[0] for box in selected),
            min(box[1] for box in selected),
            max(box[2] for box in selected),
            max(box[3] for box in selected),
        )

    def _set_preview_zoom(self, target: float, anchor=None):
        current = self._preview_zoom
        if abs(target - current) < 1e-9:
            return
        old_scale = self._preview_scale
        if old_scale > 1e-9:
            focus = self._preview_focus_box()
            if focus:
                viewport_x = self.preview_canvas.winfo_width() / 2
                viewport_y = self.preview_canvas.winfo_height() / 2
                target_x = self.preview_canvas.canvasx(viewport_x)
                target_y = self.preview_canvas.canvasy(viewport_y)
                content_x = ((focus[0] + focus[2]) / 2) / old_scale
                content_y = ((focus[1] + focus[3]) / 2) / old_scale
                self._pending_focus_center = (target_x, target_y)
            else:
                if anchor is None:
                    anchor = (self.preview_canvas.winfo_width() // 2,
                              self.preview_canvas.winfo_height() // 2)
                target_x = self.preview_canvas.canvasx(anchor[0])
                target_y = self.preview_canvas.canvasy(anchor[1])
                content_x = (
                    target_x - self._preview_origin[0]) / old_scale
                content_y = (
                    target_y - self._preview_origin[1]) / old_scale
            self._pending_zoom_anchor = (
                target_x, target_y, content_x, content_y)
        self._preview_zoom = target
        self.var_preview_zoom.set(self._format_preview_zoom(target))
        self._refresh_preview()

    def _change_preview_zoom(self, direction: int, anchor=None):
        target = self._preview_zoom_target(self._preview_zoom, direction)
        self._set_preview_zoom(target, anchor)

    def _apply_preview_zoom_entry(self, _event=None):
        target = self._parse_preview_zoom(self.var_preview_zoom.get())
        if target is None:
            self.bell()
            self.var_preview_zoom.set(
                self._format_preview_zoom(self._preview_zoom))
            return "break"
        self._set_preview_zoom(target)
        return "break"

    def _reset_preview_zoom(self):
        if abs(self._preview_zoom - 1.0) < 1e-9:
            return
        self._pending_zoom_anchor = None
        self._pending_focus_center = None
        self._preview_zoom = 1.0
        self.var_preview_zoom.set(self._format_preview_zoom(1.0))
        self._refresh_preview()

    def _center_preview_canvas(self, x: float, y: float):
        try:
            left, top, right, bottom = (
                float(value) for value in
                str(self.preview_canvas.cget("scrollregion")).split())
        except (TypeError, ValueError):
            return
        viewport_w = self.preview_canvas.winfo_width()
        viewport_h = self.preview_canvas.winfo_height()
        if right - left > viewport_w:
            fraction = (x - viewport_w / 2 - left) / (right - left)
            self.preview_canvas.xview_moveto(max(0.0, min(1.0, fraction)))
        if bottom - top > viewport_h:
            fraction = (y - viewport_h / 2 - top) / (bottom - top)
            self.preview_canvas.yview_moveto(max(0.0, min(1.0, fraction)))

    def _on_preview_mousewheel(self, event):
        ctrl = bool(getattr(event, "state", 0) & 0x0004)
        if ctrl:
            delta = getattr(event, "delta", 0)
            button = getattr(event, "num", None)
            direction = 1 if delta > 0 or button == 4 else -1
            self._change_preview_zoom(
                direction, anchor=(event.x, event.y))
            return "break"
        delta = getattr(event, "delta", 0)
        button = getattr(event, "num", None)
        direction = -1 if delta > 0 or button == 4 else 1
        self.preview_canvas.yview_scroll(direction, "units")
        return "break"

    def _hit_preview_region(self, event) -> str | None:
        x = self.preview_canvas.canvasx(event.x) - self._preview_origin[0]
        y = self.preview_canvas.canvasy(event.y) - self._preview_origin[1]
        qr_box = self._preview_region_boxes.get("qr_protected")
        if qr_box:
            x1, y1, x2, y2 = qr_box
            if x1 <= x <= x2 and y1 <= y <= y2:
                return "qr"
        # Logo 画在最上层，除二维码保护区外命中优先于文字和表头。
        logo_box = self._preview_region_boxes.get("logo")
        if logo_box:
            x1, y1, x2, y2 = logo_box
            if x1 <= x <= x2 and y1 <= y <= y2:
                return "logo"
        candidates = []
        for key, box in self._preview_region_boxes.items():
            # header 是两个元素的并集，只用于描边；坐标可独立移动后并集可能
            # 覆盖整张标签，必须排除在命中测试之外，否则框选和方向键都会失效。
            if key in ("label", "page", "header"):
                continue
            x1, y1, x2, y2 = box
            if x1 <= x <= x2 and y1 <= y <= y2:
                area = max(1, (x2 - x1) * (y2 - y1))
                candidates.append((area, key))
        if candidates:
            candidates.sort()
            return candidates[0][1]
        return None

    def _on_preview_click(self, event):
        self.preview_canvas.focus_set()
        marquee_var = getattr(self, "var_marquee_tool", None)
        if marquee_var is not None and marquee_var.get():
            return
        self._multi_controls_dirty = False
        region = self._hit_preview_region(event)
        if region:
            is_component = (
                ":" in region or region in ("hospital", "asset_tag"))
            ctrl = bool(getattr(event, "state", 0) & 0x0004)
            if is_component:
                if ctrl:
                    if region in self._selected_components:
                        self._selected_components.discard(region)
                    else:
                        self._selected_components.add(region)
                elif not (region in self._selected_components
                          and len(self._selected_components) > 1):
                    self._selected_components = {region}
            elif not ctrl:
                self._selected_components.clear()
            base = region.split(":", 1)[1] if ":" in region else region
            if region == "code":
                region = "cz" if "cz" in self._preview_region_boxes else "zc"
                base = region
            field_keys = {f["key"] for f in self._current()["fields"]}
            if base in field_keys:
                fields = self._current()["fields"]
                index = next((i for i, f in enumerate(fields)
                              if f["key"] == base), None)
                if index is not None:
                    self._field_index = index
                    self.nb.select(1)
                    self.field_list.selection_clear(0, "end")
                    self.field_list.selection_set(index)
                    self._load_field(index)
            elif region in ("hospital", "asset_tag", "header", "rule",
                            "vrule"):
                if region == "header":
                    self.nb.select(0)
                else:
                    self._reveal_header_style(region)
            elif region == "qr":
                self.nb.select(2)
            elif region == "logo":
                self.nb.select(self.logo_tab)
            self._sync_multi_controls()
            self._set_active_region(region)
        else:
            self._clear_preview_selection()
        self.preview_canvas.focus_set()

    def _clear_preview_selection(self):
        self._active_region = "none"
        self._selected_components.clear()
        self._sync_multi_controls()
        self._schedule_preview()

    def _materialize_free_layout(self):
        """首次拖动前，把当前流式位置固化为毫米坐标。"""
        template = self._current()
        renderer = LabelRenderer(template=template)
        components = renderer.component_boxes(self.sample_row)
        # 编号区在自由布局里按字号折行，自动排版要按真实折行占位，
        # 否则长财政编号折两行后会压住下面的资产编号。
        components.update(renderer.free_code_component_boxes(self.sample_row))
        for field in template["fields"]:
            if not field.get("visible"):
                continue
            for role in ("label", "value"):
                box = field.setdefault(f"{role}_box", {})
                if box.get("x_mm") is not None \
                        and box.get("y_mm") is not None:
                    continue
                pixels = components.get(f"{role}:{field['key']}")
                if not pixels:
                    continue
                box["x_mm"] = pixels[0] / renderer.dpi * 25.4
                box["y_mm"] = pixels[1] / renderer.dpi * 25.4
        template["free_layout"] = True
        self._replace_current(template)

    def _auto_layout_current(self, reason: str = "已自动生成初版布局",
                             record_undo: bool = True):
        """按当前字段生成一版可继续编辑的自动布局。"""
        if self._loading:
            return
        self._flush_pending_field_edit()
        self._sync_current()
        if record_undo:
            self._push_undo("auto_layout")
        template = self._current()
        for field in template["fields"]:
            for role in ("label", "value"):
                box = field.setdefault(f"{role}_box", {})
                box["x_mm"] = None
                box["y_mm"] = None
                if role == "value":
                    box["width_mm"] = None
        template["free_layout"] = False
        template["qr"].update({
            "position": "bottom_right",
            "x_mm": None,
            "y_mm": None,
        })
        self._replace_current(template)
        self._materialize_free_layout()
        self._auto_layout_note = reason
        if 0 <= self._field_index < len(self._current()["fields"]):
            self._load_field(self._field_index)
        self._refresh_preview()

    def _suggest_larger_size(self, template: dict, row: dict) -> str:
        """从后续预设中找第一个能通过版式检查的尺寸。"""
        current = template.get("preset")
        start = (lt.PRESET_ORDER.index(current) + 1
                 if current in lt.PRESET_ORDER else 0)
        for key in lt.PRESET_ORDER[start:]:
            preset = lt.PRESETS[key]
            if (preset["width_mm"] < float(template["width_mm"])
                    or preset["height_mm"] < float(template["height_mm"])):
                continue
            candidate = copy.deepcopy(template)
            candidate.update({
                "preset": key,
                "width_mm": preset["width_mm"],
                "height_mm": preset["height_mm"],
                "free_layout": False,
                "sheet": copy.deepcopy(preset["sheet"]),
            })
            for field in candidate["fields"]:
                for role in ("label", "value"):
                    box = field.setdefault(f"{role}_box", {})
                    box["x_mm"] = None
                    box["y_mm"] = None
            candidate["qr"].update({
                "position": "bottom_right", "x_mm": None, "y_mm": None})
            candidate = lt.normalize_template(candidate, key)
            if not LabelRenderer(template=candidate).layout_audit(row):
                return preset["name"]
        return ""

    def _materialize_qr_position(self):
        """把二维码角点位置转成自由毫米坐标。"""
        template = self._current()
        qr = template["qr"]
        if qr.get("x_mm") is not None and qr.get("y_mm") is not None:
            return template
        renderer = LabelRenderer(template=template)
        box = renderer.element_boxes(self.sample_row).get("qr")
        if box:
            qr["x_mm"] = box[0] / renderer.dpi * 25.4
            qr["y_mm"] = box[1] / renderer.dpi * 25.4
        qr["position"] = "custom"
        self.var_qr_position.set("自由位置")
        self._replace_current(template)
        return self._current()

    def _on_drag_start(self, event):
        canvas_x = self.preview_canvas.canvasx(event.x)
        canvas_y = self.preview_canvas.canvasy(event.y)
        marquee_var = getattr(self, "var_marquee_tool", None)
        if marquee_var is not None and marquee_var.get():
            self._begin_marquee(canvas_x, canvas_y)
            return
        # 先落盘防抖中的字段编辑，避免拖动过程中旧计时器回写覆盖新坐标。
        self._flush_pending_field_edit()
        region = self._hit_preview_region(event)
        if region in ("qr", "logo"):
            self._sync_current()
            self._drag_state = {
                "pending": True, "kind": region,
                "start_x": canvas_x, "start_y": canvas_y,
            }
            self._selected_components.clear()
            self._sync_multi_controls()
            self._set_active_region(region)
            if region == "logo":
                self.nb.select(self.logo_tab)
            return
        if region == "rule":
            self._sync_current()
            self._drag_state = {
                "pending": True, "kind": "rule",
                "start_x": canvas_x, "start_y": canvas_y,
            }
            self._selected_components.clear()
            self._sync_multi_controls()
            self._set_active_region("rule")
            self._reveal_header_style("rule")
            return
        if region == "vrule":
            self._sync_current()
            self._drag_state = {
                "pending": True, "kind": "vrule",
                "start_x": canvas_x, "start_y": canvas_y,
            }
            self._selected_components.clear()
            self._sync_multi_controls()
            self._set_active_region("vrule")
            self._reveal_header_style("vrule")
            return
        if region in ("hospital", "asset_tag"):
            multi_header = (
                len(self._selected_components) > 1
                and region in self._selected_components)
            if not multi_header:
                # 页眉两个元素各自独立拖动；单击只选中，移动超过阈值才改坐标。
                self._sync_current()
                self._drag_state = {
                    "pending": True, "kind": "header", "region": region,
                    "start_x": canvas_x, "start_y": canvas_y,
                }
                self._selected_components.clear()
                self._sync_multi_controls()
                self._set_active_region(region)
                self._reveal_header_style(region)
                return
        text_region = ":" in region or region in ("hospital", "asset_tag")
        if not region or not text_region:
            self._begin_marquee(canvas_x, canvas_y)
            return
        if region not in self._selected_components:
            self._selected_components = {region}
        self._sync_multi_controls()
        selected = list(self._selected_components) or [region]
        targets = [
            component for component in selected
            if ":" in component or component in ("hospital", "asset_tag")
        ]
        if not targets:
            return
        self._sync_current()
        self._drag_state = {
            "pending": True, "kind": "text",
            "start_x": canvas_x, "start_y": canvas_y,
            "targets": targets,
        }
        self._set_active_region(region)

    def _header_region_geometry(self, template: dict, region: str) -> dict:
        """页眉元素的锚点、文字宽高和安全边界，拖动和方向键微调共用。"""
        renderer = LabelRenderer(template=template)
        header = template["header"]
        style = renderer.header_element_style(region)
        font = float(style["size_mm"])
        hospital_x, hospital_y, asset_x, asset_y = renderer.header_anchors_mm()
        if region == "hospital":
            x, y = hospital_x, hospital_y
            text_w = renderer.wmm(renderer.org, font, style["family"])
            x_key, y_key, left_anchor = (
                "hospital_x_mm", "hospital_y_mm", True)
        else:
            x, y = asset_x, asset_y
            text_w = renderer.wmm(renderer.asset_tag, font, style["family"])
            x_key, y_key, left_anchor = (
                "asset_tag_x_mm", "asset_tag_y_mm", False)
        return {
            "region": region,
            "x_key": x_key, "y_key": y_key,
            "x": x, "y": y,
            "text_w": text_w, "text_h": font * 1.25,
            "left_anchor": left_anchor,
            "margin": float(template["margin_mm"]),
            "width": float(template["width_mm"]),
            "height": float(template["height_mm"]),
            # 默认锚点：默认位置本身就贴着边距，作为边界下限/上限保留，
            # 保证默认模板不被第一次微调顶动，同时限制文字不越出安全区。
            "default_x": (float(template["margin_mm"]) if left_anchor
                          else float(template["width_mm"])
                          - float(template["margin_mm"])),
            "default_y": float(header["y_mm"]),
        }

    @staticmethod
    def _clamp_move(old: float, new: float,
                    low: float, high: float) -> float:
        """移动时的边界夹紧：已越界的元素按当前方向移动时不被瞬间拉回。

        自动排版后的内容可能本来就已经贴近/略微超出安全区，若仍按
        ``[low, high]`` 硬夹紧，按一次方向键就会把元素从原位置弹到
        边界上限，压住相邻文字。这里只限制继续往外越界。
        """
        low = min(low, old)
        high = max(high, old)
        return min(max(new, low), high)

    @staticmethod
    def _clamp_header_position(geo: dict, x: float, y: float) -> tuple:
        """把页眉锚点限制在安全边距内，左右锚点分别按文字宽度换算。"""
        margin, text_w = geo["margin"], geo["text_w"]
        if geo["left_anchor"]:
            low_x = min(margin, geo["default_x"])
            high_x = max(low_x, geo["width"] - margin - text_w)
        else:
            low_x = margin + text_w
            high_x = max(low_x, min(geo["width"] - margin,
                                    geo["default_x"]))
        low_y = min(margin, geo["default_y"])
        high_y = max(low_y, geo["height"] - margin - geo["text_h"])
        return (min(max(x, low_x), high_x), min(max(y, low_y), high_y))

    def _prepare_drag_state(self):
        """鼠标真正移动后再固化坐标，避免单击选中改变整张布局。"""
        state = self._drag_state
        self._push_undo()
        if state["kind"] == "qr":
            template = self._materialize_qr_position()
            qr = template["qr"]
            renderer = LabelRenderer(template=template)
            protected = renderer.element_boxes(
                self.sample_row).get("qr_protected") or (0, 0, 0, 0)
            state.update({
                "pending": False,
                "qr": True,
                "box_x": float(qr.get("x_mm") or 0.0),
                "box_y": float(qr.get("y_mm") or 0.0),
                "dpi": float(template.get("dpi") or 300),
                "width_mm": (protected[2] - protected[0])
                / renderer.dpi * 25.4,
                "height_mm": (protected[3] - protected[1])
                / renderer.dpi * 25.4,
            })
            return
        if state["kind"] == "logo":
            template = self._current()
            renderer = LabelRenderer(template=template)
            rect = renderer.logo_rect_mm()
            if rect is None:
                self._drag_state = None
                return
            logo = template["logo"]
            state.update({
                "pending": False,
                "logo": True,
                "box_x": float(logo.get("x_mm") or 0.0),
                "box_y": float(logo.get("y_mm") or 0.0),
                "dpi": float(template.get("dpi") or 300),
                "width_mm": rect[2],
                "height_mm": rect[3],
            })
            return
        if state["kind"] == "rule":
            template = self._current()
            renderer = LabelRenderer(template=template)
            rule_x, rule_y, rule_w, rule_h, rule_color = \
                renderer.header_rule_box_mm()
            header = template["header"]
            header["rule_x_mm"] = round(rule_x, 3)
            header["rule_y_mm"] = round(rule_y, 3)
            header["rule_width_mm"] = round(rule_w, 3)
            header["rule_thickness_mm"] = round(rule_h, 3)
            header["rule_color"] = rule_color
            self._replace_current(template)
            state.update({
                "pending": False, "rule": True,
                "start_box_x": rule_x, "start_box_y": rule_y,
                "width_mm": rule_w, "height_mm": rule_h,
                "dpi": float(template.get("dpi") or 300),
            })
            return
        if state["kind"] == "vrule":
            template = self._current()
            renderer = LabelRenderer(template=template)
            v_x, v_y, v_w, v_h, v_color = renderer.vertical_rule_box_mm()
            header = template["header"]
            header["vrule"] = True
            header["vrule_x_mm"] = round(v_x, 3)
            header["vrule_y_mm"] = round(v_y, 3)
            header["vrule_length_mm"] = round(v_h, 3)
            header["vrule_thickness_mm"] = round(v_w, 3)
            header["vrule_color"] = v_color
            self._replace_current(template)
            state.update({
                "pending": False, "vrule": True,
                "start_box_x": v_x, "start_box_y": v_y,
                "width_mm": v_w, "height_mm": v_h,
                "dpi": float(template.get("dpi") or 300),
            })
            return
        if state["kind"] == "header":
            template = self._current()
            geo = self._header_region_geometry(template, state["region"])
            state.update({
                "pending": False, "header": True, "geo": geo,
                "start_box_x": geo["x"], "start_box_y": geo["y"],
                "dpi": float(template.get("dpi") or 300),
            })
            return
        self._materialize_free_layout()
        template = self._current()
        renderer = LabelRenderer(template=template)
        component_boxes = renderer.component_boxes(self.sample_row)
        items = []
        for target in state["targets"]:
            if target in ("hospital", "asset_tag"):
                style = renderer.header_element_style(target)
                hospital_x, hospital_y, asset_x, asset_y = \
                    renderer.header_anchors_mm()
                if target == "hospital":
                    x, y = hospital_x, hospital_y
                    text = renderer.org
                    left_anchor = True
                else:
                    x, y = asset_x, asset_y
                    text = renderer.asset_tag
                    left_anchor = False
                width_mm = renderer.wmm(
                    text, style["size_mm"], style["family"])
                items.append({
                    "kind": "header", "region": target,
                    "x": float(x), "y": float(y),
                    "width_mm": width_mm,
                    "height_mm": style["size_mm"] * 1.25,
                    "left_anchor": left_anchor,
                })
                continue
            if ":" not in target:
                continue
            role, key = target.split(":", 1)
            field = next((f for f in template["fields"]
                          if f["key"] == key), None)
            if field is None:
                continue
            box = field.setdefault(f"{role}_box", {})
            pixels = component_boxes.get(f"{role}:{key}")
            items.append({
                "kind": "field", "role": role, "key": key,
                "x": float(box.get("x_mm") or 0.0),
                "y": float(box.get("y_mm") or 0.0),
                "width_mm": ((pixels[2] - pixels[0])
                             / renderer.dpi * 25.4) if pixels else 1.0,
                "height_mm": ((pixels[3] - pixels[1])
                              / renderer.dpi * 25.4) if pixels else 1.0,
            })
        state.update({
            "pending": False, "items": items,
            "dpi": float(template.get("dpi") or 300),
        })

    def _on_drag_motion(self, event):
        canvas_x = self.preview_canvas.canvasx(event.x)
        canvas_y = self.preview_canvas.canvasy(event.y)
        if self._marquee_state:
            self._marquee_state["current_x"] = canvas_x
            self._marquee_state["current_y"] = canvas_y
            if self._marquee_item is not None:
                self.preview_canvas.coords(
                    self._marquee_item, self._marquee_state["x"],
                    self._marquee_state["y"], canvas_x, canvas_y)
            return
        if not self._drag_state:
            return
        state = self._drag_state
        if state.get("pending"):
            if abs(canvas_x - state["start_x"]) < 3 \
                    and abs(canvas_y - state["start_y"]) < 3:
                return
            self._prepare_drag_state()
            state = self._drag_state
        px_per_mm = max(0.001, self._preview_scale
                        * state["dpi"] / 25.4)
        dx_mm = (canvas_x - state["start_x"]) / px_per_mm
        dy_mm = (canvas_y - state["start_y"]) / px_per_mm
        template = self._current()
        margin = float(template["margin_mm"])
        max_x_edge = float(template["width_mm"]) - margin
        max_y_edge = float(template["height_mm"]) - margin
        if state.get("qr"):
            qr = template["qr"]
            qr["position"] = "custom"
            max_x = float(template["width_mm"]) - margin - state["width_mm"]
            max_y = float(template["height_mm"]) - margin - state["height_mm"]
            qr["x_mm"] = min(max(state["box_x"] + dx_mm, margin),
                             max(margin, max_x))
            qr["y_mm"] = min(max(state["box_y"] + dy_mm, margin),
                             max(margin, max_y))
            self.var_qr_position.set("自由位置")
            self._replace_current(template)
            self._schedule_preview()
            return
        if state.get("logo"):
            logo = template["logo"]
            max_x = max_x_edge - state["width_mm"]
            max_y = max_y_edge - state["height_mm"]
            logo["x_mm"] = min(max(state["box_x"] + dx_mm, margin),
                               max(margin, max_x))
            logo["y_mm"] = min(max(state["box_y"] + dy_mm, margin),
                               max(margin, max_y))
            self.var_logo_x.set(f"{logo['x_mm']:.2f}")
            self.var_logo_y.set(f"{logo['y_mm']:.2f}")
            self._replace_current(template)
            self._schedule_preview()
            return
        if state.get("rule"):
            header = template["header"]
            x = min(
                max(state["start_box_x"] + dx_mm, margin),
                max(margin, max_x_edge - state["width_mm"]))
            y = min(
                max(state["start_box_y"] + dy_mm, margin),
                max(margin, max_y_edge - state["height_mm"]))
            header["rule_x_mm"] = round(x, 3)
            header["rule_y_mm"] = round(y, 3)
            header["rule_width_mm"] = round(state["width_mm"], 3)
            header["rule_thickness_mm"] = round(state["height_mm"], 3)
            self._replace_current(template)
            self._sync_rule_position_controls(x, y)
            self._schedule_preview()
            return
        if state.get("vrule"):
            header = template["header"]
            x = min(
                max(state["start_box_x"] + dx_mm, margin),
                max(margin, max_x_edge - state["width_mm"]))
            y = min(
                max(state["start_box_y"] + dy_mm, margin),
                max(margin, max_y_edge - state["height_mm"]))
            header["vrule_x_mm"] = round(x, 3)
            header["vrule_y_mm"] = round(y, 3)
            header["vrule_length_mm"] = round(state["height_mm"], 3)
            header["vrule_thickness_mm"] = round(state["width_mm"], 3)
            self._replace_current(template)
            self._sync_vrule_position_controls(x, y)
            self._schedule_preview()
            return
        if state.get("header"):
            geo = state["geo"]
            x, y = self._clamp_header_position(
                geo, state["start_box_x"] + dx_mm,
                state["start_box_y"] + dy_mm)
            header = template["header"]
            header[geo["x_key"]] = round(x, 3)
            header[geo["y_key"]] = round(y, 3)
            self._replace_current(template)
            self._sync_header_position_controls(state["region"], x, y)
            self._schedule_preview()
            return
        for item in state["items"]:
            if item.get("kind") == "header":
                region = item["region"]
                max_x = (max_x_edge - item["width_mm"]
                         if item["left_anchor"] else max_x_edge)
                x = self._clamp_move(item["x"], item["x"] + dx_mm,
                                     margin, max_x)
                y = self._clamp_move(item["y"], item["y"] + dy_mm,
                                     margin, max_y_edge - item["height_mm"])
                header = template["header"]
                header[f"{region}_x_mm"] = round(x, 3)
                header[f"{region}_y_mm"] = round(y, 3)
                self._sync_header_position_controls(region, x, y)
                continue
            field = next((f for f in template["fields"]
                          if f["key"] == item["key"]), None)
            if field is None:
                continue
            box = field.setdefault(f"{item['role']}_box", {})
            max_x = max_x_edge - item["width_mm"]
            max_y = max_y_edge - item["height_mm"]
            box["x_mm"] = self._clamp_move(item["x"], item["x"] + dx_mm,
                                           margin, max_x)
            box["y_mm"] = self._clamp_move(item["y"], item["y"] + dy_mm,
                                           margin, max_y)
        field_moved = any(item.get("kind") == "field"
                          for item in state["items"])
        if field_moved:
            template["free_layout"] = True
        self._replace_current(template)
        if field_moved:
            self._sync_active_field_position_controls()
        self._schedule_preview()

    def _on_drag_end(self, _event=None):
        if self._marquee_state:
            state = self._marquee_state
            x1, x2 = sorted((state["x"], state["current_x"]))
            y1, y2 = sorted((state["y"], state["current_y"]))
            selected = set()
            for key, box in self._preview_region_boxes.items():
                if (key not in ("hospital", "asset_tag")
                        and not key.startswith(("label:", "value:"))):
                    continue
                bx1 = box[0] + self._preview_origin[0]
                by1 = box[1] + self._preview_origin[1]
                bx2 = box[2] + self._preview_origin[0]
                by2 = box[3] + self._preview_origin[1]
                if bx1 < x2 and bx2 > x1 and by1 < y2 and by2 > y1:
                    selected.add(key)
            self._selected_components = selected
            if self._marquee_item is not None:
                self.preview_canvas.delete(self._marquee_item)
                self._marquee_item = None
            self._marquee_state = None
            self._sync_multi_controls()
            if selected:
                self._set_active_region(sorted(selected)[0])
            self._schedule_preview()
        self._drag_state = None

    def _nudge_active(self, event):
        """Ctrl+方向键每次微调当前表头或内容 0.2mm。"""
        moves = {
            "Left": (-NUDGE_MM, 0.0),
            "Right": (NUDGE_MM, 0.0),
            "Up": (0.0, -NUDGE_MM),
            "Down": (0.0, NUDGE_MM),
        }
        dx, dy = moves.get(event.keysym, (0.0, 0.0))
        if not dx and not dy:
            return None
        self._flush_pending_field_edit()
        self._sync_current()
        region = self._active_region or ""
        if region == "logo":
            self._push_undo()
            template = self._current()
            renderer = LabelRenderer(template=template)
            rect = renderer.logo_rect_mm()
            if rect is None:
                return "break"
            logo = template["logo"]
            margin = float(template["margin_mm"])
            logo["x_mm"] = min(
                max(float(logo.get("x_mm") or 0.0) + dx, margin),
                max(margin, float(template["width_mm"])
                    - margin - rect[2]))
            logo["y_mm"] = min(
                max(float(logo.get("y_mm") or 0.0) + dy, margin),
                max(margin, float(template["height_mm"])
                    - margin - rect[3]))
            self.var_logo_x.set(f"{logo['x_mm']:.2f}")
            self.var_logo_y.set(f"{logo['y_mm']:.2f}")
            self._replace_current(template)
            self._schedule_preview()
            return "break"
        if region == "qr":
            self._push_undo()
            template = self._materialize_qr_position()
            qr = template["qr"]
            renderer = LabelRenderer(template=template)
            protected = renderer.element_boxes(
                self.sample_row).get("qr_protected") or (0, 0, 0, 0)
            width = (protected[2] - protected[0]) / renderer.dpi * 25.4
            height = (protected[3] - protected[1]) / renderer.dpi * 25.4
            margin = float(template["margin_mm"])
            qr["position"] = "custom"
            qr["x_mm"] = min(max(float(qr.get("x_mm") or 0.0) + dx, margin),
                             max(margin, float(template["width_mm"])
                                 - margin - width))
            qr["y_mm"] = min(max(float(qr.get("y_mm") or 0.0) + dy, margin),
                             max(margin, float(template["height_mm"])
                                 - margin - height))
            self.var_qr_position.set("自由位置")
            self._replace_current(template)
            self._schedule_preview()
            return "break"
        if region == "rule":
            self._push_undo()
            template = self._current()
            renderer = LabelRenderer(template=template)
            rule_x, rule_y, rule_w, rule_h, rule_color = \
                renderer.header_rule_box_mm()
            margin = float(template["margin_mm"])
            x = min(max(rule_x + dx, margin),
                    max(margin, float(template["width_mm"])
                        - margin - rule_w))
            y = min(max(rule_y + dy, margin),
                    max(margin, float(template["height_mm"])
                        - margin - rule_h))
            template["header"].update({
                "rule_x_mm": round(x, 3),
                "rule_y_mm": round(y, 3),
                "rule_width_mm": round(rule_w, 3),
                "rule_thickness_mm": round(rule_h, 3),
                "rule_color": rule_color,
            })
            self._replace_current(template)
            self._sync_rule_position_controls(x, y)
            self._schedule_preview()
            return "break"
        if region == "vrule":
            self._push_undo()
            template = self._current()
            renderer = LabelRenderer(template=template)
            v_x, v_y, v_w, v_h, v_color = \
                renderer.vertical_rule_box_mm()
            margin = float(template["margin_mm"])
            x = min(max(v_x + dx, margin),
                    max(margin, float(template["width_mm"])
                        - margin - v_w))
            y = min(max(v_y + dy, margin),
                    max(margin, float(template["height_mm"])
                        - margin - v_h))
            template["header"].update({
                "vrule": True,
                "vrule_x_mm": round(x, 3),
                "vrule_y_mm": round(y, 3),
                "vrule_length_mm": round(v_h, 3),
                "vrule_thickness_mm": round(v_w, 3),
                "vrule_color": v_color,
            })
            self._replace_current(template)
            self._sync_vrule_position_controls(x, y)
            self._schedule_preview()
            return "break"
        if (region in ("hospital", "asset_tag")
                and not (len(self._selected_components) > 1
                         and region in self._selected_components)):
            self._push_undo()
            template = self._current()
            geo = self._header_region_geometry(template, region)
            x, y = self._clamp_header_position(
                geo, geo["x"] + dx, geo["y"] + dy)
            template["header"][geo["x_key"]] = round(x, 3)
            template["header"][geo["y_key"]] = round(y, 3)
            self._replace_current(template)
            self._sync_header_position_controls(region, x, y)
            self._schedule_preview()
            return "break"
        self._materialize_free_layout()
        template = self._current()
        renderer = LabelRenderer(template=template)
        component_boxes = renderer.component_boxes(self.sample_row)
        margin = float(template["margin_mm"])
        max_x_edge = float(template["width_mm"]) - margin
        max_y_edge = float(template["height_mm"]) - margin
        selected = [item for item in self._selected_components
                    if ":" in item or item in ("hospital", "asset_tag")]
        if selected:
            targets = selected
        elif ":" in region:
            role, key = region.split(":", 1)
            targets = [region]
        elif region in ("hospital", "asset_tag"):
            targets = [region]
        else:
            field = next((f for f in template["fields"]
                          if f["key"] == region), None)
            if field is None:
                return "break"
            targets = [f"label:{region}", f"value:{region}"]
        self._push_undo()
        changed = False
        for target in targets:
            if target in ("hospital", "asset_tag"):
                style = renderer.header_element_style(target)
                hx, hy, ax, ay = renderer.header_anchors_mm()
                x, y = (hx, hy) if target == "hospital" else (ax, ay)
                text = renderer.org if target == "hospital" else renderer.asset_tag
                width = renderer.wmm(text, style["size_mm"], style["family"])
                height = style["size_mm"] * 1.25
                left_anchor = target == "hospital"
                max_x = max_x_edge - width if left_anchor else max_x_edge
                template["header"][f"{target}_x_mm"] = round(
                    self._clamp_move(x, x + dx, margin, max_x), 3)
                template["header"][f"{target}_y_mm"] = round(
                    self._clamp_move(y, y + dy, margin,
                                     max_y_edge - height), 3)
                changed = True
                continue
            if ":" not in target:
                continue
            role, key = target.split(":", 1)
            field = next((f for f in template["fields"]
                          if f["key"] == key), None)
            if field is None:
                continue
            box = field.setdefault(f"{role}_box", {})
            pixels = component_boxes.get(f"{role}:{key}") or (0, 0, 0, 0)
            width = (pixels[2] - pixels[0]) / renderer.dpi * 25.4
            height = (pixels[3] - pixels[1]) / renderer.dpi * 25.4
            old_x = float(box.get("x_mm") or 0.0)
            old_y = float(box.get("y_mm") or 0.0)
            box["x_mm"] = self._clamp_move(old_x, old_x + dx,
                                           margin, max_x_edge - width)
            box["y_mm"] = self._clamp_move(old_y, old_y + dy,
                                           margin, max_y_edge - height)
            changed = True
        if changed:
            template["free_layout"] = True
            self._replace_current(template)
            for target in targets:
                if target in ("hospital", "asset_tag"):
                    self._sync_header_position_controls(
                        target,
                        float(template["header"][f"{target}_x_mm"]),
                        float(template["header"][f"{target}_y_mm"]))
            if any(":" in target for target in targets):
                self._sync_active_field_position_controls()
            self._schedule_preview()
        return "break"

    def _nudge_preview_selection(self, event):
        """预览画布获得焦点时，方向键微调当前选中的可移动元素。"""
        region = self._active_region or ""
        if region in ("", "none", "label", "page", "header"):
            return None
        return self._nudge_active(event)

    def _scroll_page(self, title: str):
        """新建一个整页可滚动的页签，返回 (页签, 内容区, 滚动容器)。

        所有页签统一用自动隐藏滚动条：内容放不下时可滚，放得下时不显示。
        """
        tab = ttk.Frame(self.nb)
        self.nb.add(tab, text=title)
        scroll = ui_controls.AutoHideScrollFrame(tab)
        scroll.pack(fill="both", expand=True)
        page = ttk.Frame(scroll.content, padding=12)
        page.pack(fill="both", expand=True)
        self._tab_scrolls[title] = scroll
        return tab, page, scroll

    def _finish_scroll_page(self, scroll, *sinks):
        """页签控件全部建好后挂滚轮处理，并把内层滚动区登记给外层。

        先登记内层滚动区再挂外层滚轮，外层才会跳过内层子树，
        不会出现同一个滚轮被外层和内层同时处理。
        """
        for widget in sinks:
            scroll.register_wheel_sink(widget, widget.yview_scroll)
        scroll.bind_wheel_tree()

    def _build_basic_tab(self):
        tab, page, scroll = self._scroll_page("尺寸与页眉")
        form = ttk.Frame(page)
        form.pack(fill="x")

        self.var_name = tk.StringVar()
        self.var_preset = tk.StringVar()
        self.var_orientation = tk.StringVar()
        self.var_width = tk.StringVar()
        self.var_height = tk.StringVar()
        self.var_margin = tk.StringVar()
        self.var_dpi = tk.StringVar()
        self.var_font_family = tk.StringVar()
        self.var_header_visible = tk.BooleanVar(value=True)

        rows = [
            ("模板名称", self.var_name, "entry", None),
            ("尺寸预设", self.var_preset, "combo",
             [lt.preset_size_label(k) for k in lt.PRESET_ORDER] + ["自定义"]),
            ("纸张方向", self.var_orientation, "combo", ["横向", "纵向"]),
            ("标签宽度 mm", self.var_width, "spin", (20, 300, 0.1)),
            ("标签高度 mm", self.var_height, "spin", (10, 420, 0.1)),
            ("安全边距 mm", self.var_margin, "spin", (0, 30, 0.1)),
            ("DPI", self.var_dpi, "spin", (96, 1200, 1)),
            ("字体", self.var_font_family, "combo", list(lt.FONT_FILES)),
        ]
        for row, (label, var, kind, values) in enumerate(rows):
            ttk.Label(form, text=label).grid(row=row, column=0, sticky="w",
                                             pady=3)
            if kind == "combo":
                widget = ttk.Combobox(form, textvariable=var, values=values,
                                      state="readonly", width=24)
            elif kind == "spin":
                low, high, step = values
                widget = ttk.Spinbox(form, textvariable=var, from_=low, to=high,
                                     increment=step, width=26)
            else:
                widget = ttk.Entry(form, textvariable=var, width=27)
            widget.grid(row=row, column=1, sticky="w", pady=3)
            self._bind_region(widget, "label")
            if label == "尺寸预设":
                widget.bind("<<ComboboxSelected>>", self._on_preset_changed)
            elif label == "纸张方向":
                widget.bind(
                    "<<ComboboxSelected>>", self._on_orientation_changed)

        head = ttk.LabelFrame(page, text="页眉", padding=8)
        head.pack(fill="x", pady=(14, 0))
        self.header_visible_widget = ttk.Checkbutton(
            head, text="显示医院抬头与固定资产标识",
            variable=self.var_header_visible)
        self.header_visible_widget.grid(row=0, column=0, sticky="w")
        self._bind_region(self.header_visible_widget, "header")
        self.header_style_notebook = ttk.Notebook(head)
        self.header_style_notebook.grid(row=1, column=0, sticky="ew",
                                        pady=(8, 0))
        head.columnconfigure(0, weight=1)
        self._build_header_style_group("hospital", "医院抬头样式")
        self._build_header_style_group("asset_tag", "固定资产标识样式")
        self._build_rule_style_group()
        self._build_vertical_rule_style_group()

        for var in (self.var_name, self.var_width, self.var_height,
                    self.var_margin, self.var_dpi, self.var_font_family):
            var.trace_add("write", lambda *_: self._schedule_preview())
        self.var_header_visible.trace_add(
            "write", lambda *_: self._schedule_preview())
        self.var_header_visible.trace_add(
            "write", lambda *_: self._refresh_qr_content_checks())
        self._finish_scroll_page(scroll)

    def _build_header_style_group(self, region: str, title: str):
        """页眉元素独立样式组：文字、字体、字号、颜色、加粗、坐标。"""
        frame = ttk.Frame(self.header_style_notebook, padding=8)
        self.header_style_notebook.add(frame, text=title)
        vars_ = {
            "text": tk.StringVar(),
            "family": tk.StringVar(value="黑体"),
            "font": tk.StringVar(value="2.1"),
            "color": tk.StringVar(value="#000000"),
            "bold": tk.BooleanVar(value=False),
            "x": tk.StringVar(),
            "y": tk.StringVar(),
        }
        self._header_style_vars[region] = vars_
        if region == "hospital":
            self.var_hospital = vars_["text"]
            text_label = "医院抬头"
        else:
            self.var_asset_tag = vars_["text"]
            text_label = "固定资产标识"

        ttk.Label(frame, text="显示文字").grid(
            row=0, column=0, sticky="w", pady=3)
        ent_text = ttk.Entry(frame, textvariable=vars_["text"], width=40)
        ent_text.grid(row=0, column=1, sticky="w", pady=3)
        self._bind_region(ent_text, region)

        ttk.Label(frame, text="字体").grid(row=1, column=0, sticky="w",
                                           pady=3)
        cb_family = ttk.Combobox(
            frame, textvariable=vars_["family"], values=list(lt.FONT_FILES),
            state="readonly", width=17)
        cb_family.grid(row=1, column=1, sticky="w", pady=3)
        self._bind_region(cb_family, region)

        ttk.Label(frame, text="字号 mm").grid(row=2, column=0, sticky="w",
                                              pady=3)
        sp_font = ttk.Spinbox(frame, textvariable=vars_["font"], from_=1,
                              to=10, increment=0.1, width=15)
        sp_font.grid(row=2, column=1, sticky="w", pady=3)
        self._bind_region(sp_font, region)

        ttk.Label(frame, text="颜色").grid(row=3, column=0, sticky="w",
                                           pady=3)
        color_wrap = ttk.Frame(frame)
        color_wrap.grid(row=3, column=1, sticky="w", pady=3)
        ent_color = ttk.Entry(color_wrap, textvariable=vars_["color"],
                              width=11)
        ent_color.pack(side="left")
        self._bind_region(ent_color, region)
        color_btn = tk.Button(
            color_wrap, text="选色", width=4, relief="raised", borderwidth=1,
            background=self._color_or_default(vars_["color"].get()),
            foreground="#FFFFFF",
            command=lambda r=region: self._pick_header_color(r))
        color_btn.pack(side="left", padx=(5, 0))
        self._header_color_buttons[region] = color_btn
        self._bind_region(color_btn, region)

        chk_bold = ttk.Checkbutton(frame, text="加粗", variable=vars_["bold"])
        chk_bold.grid(row=4, column=0, columnspan=2, sticky="w", pady=4)
        self._bind_region(chk_bold, region)

        for row, (label, var) in enumerate(
                (("X 坐标 mm", vars_["x"]), ("Y 坐标 mm", vars_["y"])),
                start=5):
            ttk.Label(frame, text=label).grid(row=row, column=0, sticky="w",
                                              pady=3)
            widget = ttk.Spinbox(frame, textvariable=var, from_=-50, to=600,
                                 increment=0.1, width=15)
            widget.grid(row=row, column=1, sticky="w", pady=3)
            self._bind_region(widget, region)
        ttk.Label(
            frame, text=f"{text_label}可单独拖动、按方向键或 Ctrl+方向键微调，"
                        "样式修改即时预览。",
            foreground="#666666", wraplength=420).grid(
                row=7, column=0, columnspan=2, sticky="w", pady=(6, 0))

        for name in ("text", "family", "font", "bold"):
            vars_[name].trace_add(
                "write", lambda *_: self._schedule_live_header_update())
        for axis in ("x", "y"):
            self._header_xy_dirty[(region, axis)] = False
            vars_[axis].trace_add(
                "write", lambda *_a, r=region, ax=axis:
                self._on_header_coord_edited(r, ax))
        vars_["color"].trace_add(
            "write", lambda *_a, r=region: self._refresh_header_color_button(r))
        vars_["color"].trace_add(
            "write", lambda *_a, r=region: self._on_header_color_typed(r))

    def _build_rule_style_group(self):
        """页眉横线独立样式：显示、颜色、线粗、长度和坐标。"""
        frame = ttk.Frame(self.header_style_notebook, padding=8)
        self.header_style_notebook.add(frame, text="页眉横线样式")
        vars_ = {
            "visible": tk.BooleanVar(value=True),
            "color": tk.StringVar(value="#000000"),
            "thickness": tk.StringVar(value="0.18"),
            "width": tk.StringVar(),
            "x": tk.StringVar(),
            "y": tk.StringVar(),
        }
        self._header_style_vars["rule"] = vars_
        self.var_rule_visible = vars_["visible"]

        chk_visible = ttk.Checkbutton(
            frame, text="显示页眉横线", variable=vars_["visible"])
        chk_visible.grid(row=0, column=0, columnspan=2, sticky="w", pady=4)
        self._bind_region(chk_visible, "rule")

        ttk.Label(frame, text="颜色").grid(
            row=1, column=0, sticky="w", pady=3)
        color_wrap = ttk.Frame(frame)
        color_wrap.grid(row=1, column=1, sticky="w", pady=3)
        ent_color = ttk.Entry(
            color_wrap, textvariable=vars_["color"], width=11)
        ent_color.pack(side="left")
        self._bind_region(ent_color, "rule")
        color_btn = tk.Button(
            color_wrap, text="选色", width=4, relief="raised",
            borderwidth=1,
            background=self._color_or_default(vars_["color"].get()),
            foreground="#FFFFFF",
            command=lambda: self._pick_header_color("rule"))
        color_btn.pack(side="left", padx=(5, 0))
        self._header_color_buttons["rule"] = color_btn
        self._bind_region(color_btn, "rule")

        rows = [
            ("线粗 mm", vars_["thickness"], 0.05, 5.0, 0.05),
            ("长度 mm（空=自动）", vars_["width"], 1.0, 400.0, 0.1),
            ("X 坐标 mm", vars_["x"], -50.0, 600.0, 0.1),
            ("Y 坐标 mm", vars_["y"], -50.0, 600.0, 0.1),
        ]
        for row, (label, var, low, high, step) in enumerate(rows, start=2):
            ttk.Label(frame, text=label).grid(
                row=row, column=0, sticky="w", pady=3)
            widget = ttk.Spinbox(
                frame, textvariable=var, from_=low, to=high,
                increment=step, width=15)
            widget.grid(row=row, column=1, sticky="w", pady=3)
            self._bind_region(widget, "rule")

        ttk.Label(
            frame,
            text="横线可在预览中直接拖动，也可按方向键或 Ctrl+方向键微调；"
                 "颜色、线粗和长度修改会即时预览。",
            foreground="#666666", wraplength=420).grid(
                row=6, column=0, columnspan=2, sticky="w", pady=(6, 0))

        for name in ("visible", "thickness", "width"):
            vars_[name].trace_add(
                "write", lambda *_: self._schedule_live_header_update())
        for axis in ("x", "y"):
            self._header_xy_dirty[("rule", axis)] = False
            vars_[axis].trace_add(
                "write", lambda *_a, ax=axis: self._on_rule_coord_edited(ax))
        vars_["color"].trace_add(
            "write", lambda *_: self._refresh_header_color_button("rule"))
        vars_["color"].trace_add(
            "write", lambda *_: self._on_header_color_typed("rule"))

    def _build_vertical_rule_style_group(self):
        """页面竖线独立样式：显示、颜色、线粗、长度和坐标。"""
        frame = ttk.Frame(self.header_style_notebook, padding=8)
        self.header_style_notebook.add(frame, text="页面竖线样式")
        vars_ = {
            "visible": tk.BooleanVar(value=False),
            "color": tk.StringVar(value="#000000"),
            "thickness": tk.StringVar(value="0.18"),
            "length": tk.StringVar(),
            "x": tk.StringVar(),
            "y": tk.StringVar(),
        }
        self._header_style_vars["vrule"] = vars_
        self.var_vrule_visible = vars_["visible"]

        chk_visible = ttk.Checkbutton(
            frame, text="显示页面竖线", variable=vars_["visible"])
        chk_visible.grid(row=0, column=0, columnspan=2, sticky="w", pady=4)
        self._bind_region(chk_visible, "vrule")

        ttk.Label(frame, text="颜色").grid(
            row=1, column=0, sticky="w", pady=3)
        color_wrap = ttk.Frame(frame)
        color_wrap.grid(row=1, column=1, sticky="w", pady=3)
        ent_color = ttk.Entry(
            color_wrap, textvariable=vars_["color"], width=11)
        ent_color.pack(side="left")
        self._bind_region(ent_color, "vrule")
        color_btn = tk.Button(
            color_wrap, text="选色", width=4, relief="raised",
            borderwidth=1,
            background=self._color_or_default(vars_["color"].get()),
            foreground="#FFFFFF",
            command=lambda: self._pick_header_color("vrule"))
        color_btn.pack(side="left", padx=(5, 0))
        self._header_color_buttons["vrule"] = color_btn
        self._bind_region(color_btn, "vrule")

        rows = [
            ("线粗 mm", vars_["thickness"], 0.05, 5.0, 0.05),
            ("长度 mm（空=自动）", vars_["length"], 1.0, 600.0, 0.1),
            ("X 坐标 mm", vars_["x"], -50.0, 600.0, 0.1),
            ("Y 坐标 mm", vars_["y"], -50.0, 600.0, 0.1),
        ]
        for row, (label, var, low, high, step) in enumerate(rows, start=2):
            ttk.Label(frame, text=label).grid(
                row=row, column=0, sticky="w", pady=3)
            widget = ttk.Spinbox(
                frame, textvariable=var, from_=low, to=high,
                increment=step, width=15)
            widget.grid(row=row, column=1, sticky="w", pady=3)
            self._bind_region(widget, "vrule")

        ttk.Label(
            frame,
            text="竖线可在预览中直接拖动，也可按方向键或 Ctrl+方向键微调；"
                 "纸张改为纵向时可用它分隔左右区域。",
            foreground="#666666", wraplength=420).grid(
                row=6, column=0, columnspan=2, sticky="w", pady=(6, 0))

        for name in ("visible", "thickness", "length"):
            vars_[name].trace_add(
                "write", lambda *_: self._schedule_live_header_update())
        for axis in ("x", "y"):
            self._header_xy_dirty[("vrule", axis)] = False
            vars_[axis].trace_add(
                "write", lambda *_a, ax=axis: self._on_rule_coord_edited(
                    ax, "vrule"))
        vars_["color"].trace_add(
            "write", lambda *_: self._refresh_header_color_button("vrule"))
        vars_["color"].trace_add(
            "write", lambda *_: self._on_header_color_typed("vrule"))

    def _build_fields_tab(self):
        tab, page, scroll = self._scroll_page("字段与字号")
        multi = ttk.LabelFrame(page, text="框选多元素编辑", padding=6)
        multi.pack(fill="x", pady=(0, 8))
        self.lbl_multi = ttk.Label(
            multi, text="在预览空白处拖动框选多个表头或内容",
            foreground="#666666", wraplength=270)
        self.lbl_multi.grid(row=0, column=0, columnspan=8, sticky="w")
        ttk.Label(multi, text="字体").grid(row=1, column=0, sticky="w",
                                           pady=(5, 0))
        self.var_multi_family = tk.StringVar(value="黑体")
        self.cb_multi_family = ttk.Combobox(
            multi, textvariable=self.var_multi_family,
            values=list(lt.FONT_FILES), state="readonly", width=10)
        self.cb_multi_family.grid(row=1, column=1, sticky="w", padx=(3, 8),
                                  pady=(5, 0))
        ttk.Label(multi, text="字号").grid(row=1, column=2, sticky="w",
                                           pady=(5, 0))
        self.var_multi_size = tk.StringVar(value="2.2")
        self.sp_multi_size = ttk.Spinbox(
            multi, textvariable=self.var_multi_size, from_=1, to=30,
            increment=0.1, width=7)
        self.sp_multi_size.grid(row=1, column=3, sticky="w", padx=(3, 8),
                                pady=(5, 0))
        ttk.Label(multi, text="颜色").grid(row=1, column=4, sticky="w",
                                           pady=(5, 0))
        self.var_multi_color = tk.StringVar(value="#000000")
        self.ent_multi_color = ttk.Entry(
            multi, textvariable=self.var_multi_color, width=9)
        self.ent_multi_color.grid(row=1, column=5, sticky="w", padx=(3, 2),
                                  pady=(5, 0))
        self.btn_multi_color = tk.Button(
            multi, text="选色", width=4, relief="raised", borderwidth=1,
            background="#000000", foreground="#FFFFFF",
            command=self._pick_multi_color)
        self.btn_multi_color.grid(row=1, column=6, sticky="w", pady=(5, 0))
        self.var_multi_bold = tk.BooleanVar(value=False)
        self.chk_multi_bold = ttk.Checkbutton(
            multi, text="加粗", variable=self.var_multi_bold)
        self.chk_multi_bold.grid(row=1, column=7, sticky="w", padx=(8, 0),
                                 pady=(5, 0))
        align_bar = ttk.Frame(multi)
        align_bar.grid(row=2, column=0, columnspan=8, sticky="w", pady=(7, 0))
        self.btn_multi_aligns = []
        for index, (text, mode) in enumerate((
                ("左对齐", "left"), ("水平居中", "center_x"),
                ("右对齐", "right"), ("顶对齐", "top"),
                ("垂直居中", "center_y"), ("底对齐", "bottom"),
                ("横向等距", "distribute_x"),
                ("纵向等距", "distribute_y"))):
            btn = ttk.Button(
                align_bar, text=text,
                command=lambda m=mode: self._align_selected(m))
            btn.grid(row=index // 4, column=index % 4, sticky="w",
                     padx=(0, 4), pady=2)
            self.btn_multi_aligns.append(btn)
        self.btn_multi_apply = ttk.Button(
            multi, text="应用到所选", command=self._apply_multi_style)
        self.btn_multi_apply.grid(row=3, column=0, columnspan=8,
                                  sticky="e", pady=(5, 0))
        self._multi_style_loading = False
        self._multi_controls_dirty = False
        self._multi_update_after = None
        for var in (self.var_multi_family, self.var_multi_size,
                    self.var_multi_bold):
            var.trace_add("write", self._schedule_multi_style_update)
        self.var_multi_color.trace_add(
            "write", lambda *_: self._refresh_multi_color_button())
        # 颜色输入完整后立即应用，不依赖多选样式防抖或字号是否可解析。
        self.var_multi_color.trace_add(
            "write", lambda *_: self._on_multi_color_typed())

        left = ttk.Frame(page)
        left.pack(side="left", fill="both", expand=True)
        ttk.Label(
            left, text="勾选字段后，可在右侧预览中分别拖动表头名称和字段内容；"
                       "选中后按 Ctrl+方向键每次微调 0.2mm。",
            foreground="#666666", wraplength=300).pack(anchor="w", pady=(0, 5))
        self.field_list = tk.Listbox(left, exportselection=False, height=12,
                                     font=ui_theme.FONT_BODY)
        self.field_list.pack(fill="both", expand=True)
        self.field_list_vsb = ttk.Scrollbar(
            left, orient="vertical", command=self.field_list.yview)
        self.field_list.configure(yscrollcommand=self.field_list_vsb.set)
        self._field_list_scrollbar = ui_controls.AutoHideScrollbarBinder(
            self.field_list, self.field_list_vsb)
        self.field_list.bind("<<ListboxSelect>>", self._on_field_selected)
        move = ttk.Frame(left)
        move.pack(fill="x", pady=(6, 0))
        ttk.Button(move, text="上移", command=lambda: self._move_field(-1)
                   ).pack(side="left")
        ttk.Button(move, text="下移", command=lambda: self._move_field(1)
                   ).pack(side="left", padx=6)

        edit = ttk.LabelFrame(page, text="当前字段", padding=8)
        edit.pack(side="right", fill="both", padx=(10, 0))
        self.var_field_visible = tk.BooleanVar(value=True)
        self.var_field_label = tk.StringVar()
        self.var_field_lines = tk.StringVar()
        self.var_field_indent = tk.StringVar()
        self.var_field_line_height = tk.StringVar()
        self.var_field_manual_content = tk.BooleanVar(value=False)
        self._field_style_vars = {}
        self._field_color_buttons = {}
        for role in ("label", "value"):
            self._field_style_vars[role] = {
                "x": tk.StringVar(), "y": tk.StringVar(),
                "width": tk.StringVar(), "font": tk.StringVar(),
                "family": tk.StringVar(), "color": tk.StringVar(),
                "bold": tk.BooleanVar(value=False),
            }
        self.var_label_x = self._field_style_vars["label"]["x"]
        self.var_label_y = self._field_style_vars["label"]["y"]
        self.var_label_font = self._field_style_vars["label"]["font"]
        self.var_label_family = self._field_style_vars["label"]["family"]
        self.var_label_color = self._field_style_vars["label"]["color"]
        self.var_label_bold = self._field_style_vars["label"]["bold"]
        self.var_value_x = self._field_style_vars["value"]["x"]
        self.var_value_y = self._field_style_vars["value"]["y"]
        self.var_value_width = self._field_style_vars["value"]["width"]
        self.var_value_font = self._field_style_vars["value"]["font"]
        self.var_value_family = self._field_style_vars["value"]["family"]
        self.var_value_color = self._field_style_vars["value"]["color"]
        self.var_value_bold = self._field_style_vars["value"]["bold"]
        # 兼容旧代码中的字段字号/加粗引用
        self.var_field_font = self.var_value_font
        self.var_field_bold = self.var_value_bold
        chk_visible = ttk.Checkbutton(
            edit, text="在标签上显示", variable=self.var_field_visible)
        chk_visible.grid(row=0, column=0, columnspan=2, sticky="w")
        self._bind_region(chk_visible, self._active_field_region)
        ttk.Label(edit, text="表头名称").grid(row=1, column=0, sticky="w",
                                              pady=4)
        ent_label = ttk.Entry(edit, textvariable=self.var_field_label, width=24)
        ent_label.grid(row=1, column=1, sticky="w", pady=4)
        self._bind_region(ent_label, lambda: f"label:{self._active_field_key()}")

        inner = ttk.Notebook(edit)
        self.field_style_notebook = inner
        inner.grid(row=2, column=0, columnspan=2, sticky="nsew", pady=(8, 0))
        edit.rowconfigure(2, weight=1)

        def build_style_tab(role: str, title: str):
            outer = ttk.Frame(inner)
            inner.add(outer, text=title)
            canvas = tk.Canvas(
                outer, highlightthickness=0, borderwidth=0)
            scrollbar = ttk.Scrollbar(
                outer, orient="vertical", command=canvas.yview)
            canvas.configure(yscrollcommand=scrollbar.set)
            canvas.pack(side="left", fill="both", expand=True)
            self._field_style_canvases[role] = canvas
            self._field_style_scrollbars[role] = \
                ui_controls.AutoHideScrollbarBinder(canvas, scrollbar)
            frame = ttk.Frame(canvas, padding=8)
            window = canvas.create_window(
                (0, 0), anchor="nw", window=frame)
            frame.bind(
                "<Configure>",
                lambda _event, c=canvas: c.configure(
                    scrollregion=c.bbox("all")))
            canvas.bind(
                "<Configure>",
                lambda event, c=canvas, w=window: c.itemconfigure(
                    w, width=event.width))
            v = self._field_style_vars[role]
            row = 0
            if role == "value":
                content_bar = ttk.Frame(frame)
                content_bar.grid(row=row, column=0, columnspan=2,
                                 sticky="ew", pady=(0, 5))
                chk_manual = ttk.Checkbutton(
                    content_bar, text="手动填写字段内容",
                    variable=self.var_field_manual_content)
                chk_manual.pack(side="left")
                self.btn_restore_field_content = ttk.Button(
                    content_bar, text="恢复原值",
                    command=self._restore_excel_field_content,
                    state="disabled")
                self.btn_restore_field_content.pack(side="right")
                self._bind_region(
                    chk_manual,
                    lambda: f"value:{self._active_field_key()}")
                self._bind_region(
                    self.btn_restore_field_content,
                    lambda: f"value:{self._active_field_key()}")
                row += 1
                ttk.Label(frame, text="字段内容（可回车换行）").grid(
                    row=row, column=0, sticky="nw", pady=3)
                content_wrap = ttk.Frame(frame)
                content_wrap.grid(
                    row=row, column=1, sticky="w", pady=3)
                self.txt_field_content = tk.Text(
                    content_wrap, width=24, height=3, wrap="word",
                    font=ui_theme.FONT_BODY, relief="solid", borderwidth=1,
                    state="normal")
                content_scroll = ttk.Scrollbar(
                    content_wrap, orient="vertical",
                    command=self.txt_field_content.yview)
                self.txt_field_content.configure(
                    yscrollcommand=content_scroll.set)
                self.txt_field_content.pack(side="left")
                self._field_content_scrollbar = \
                    ui_controls.AutoHideScrollbarBinder(
                        self.txt_field_content, content_scroll)
                self.txt_field_content.bind(
                    "<<Modified>>", self._on_field_content_modified)
                self._bind_region(
                    self.txt_field_content,
                    lambda: f"value:{self._active_field_key()}")
                row += 1
                ttk.Label(frame, text="行距 mm（0=自动）").grid(
                    row=row, column=0, sticky="w", pady=3)
                line_height = ttk.Spinbox(
                    frame, textvariable=self.var_field_line_height,
                    from_=0, to=30, increment=0.1, width=15)
                line_height.grid(row=row, column=1, sticky="w", pady=3)
                self._bind_region(
                    line_height,
                    lambda: f"value:{self._active_field_key()}")
                row += 1
            rows = [
                ("X 坐标 mm", v["x"], "coord"),
                ("Y 坐标 mm", v["y"], "coord"),
                ("字体", v["family"], "font"),
                ("字号 mm", v["font"], "size"),
            ]
            if role == "value":
                rows.append(("最大行数", self.var_field_lines, "lines"))
                rows.append(("宽度 mm（空=自动）", v["width"], "width"))
            for label, var, kind in rows:
                ttk.Label(frame, text=label).grid(row=row, column=0,
                                                   sticky="w", pady=3)
                if kind == "font":
                    widget = ttk.Combobox(
                        frame, textvariable=var, values=list(lt.FONT_FILES),
                        state="readonly", width=17)
                elif kind == "coord":
                    widget = ttk.Spinbox(
                        frame, textvariable=var, from_=-50, to=600,
                        increment=0.1, width=15)
                else:
                    widget = ttk.Spinbox(
                        frame, textvariable=var, from_=1, to=100,
                        increment=1 if kind == "lines" else 0.1, width=15)
                widget.grid(row=row, column=1, sticky="w", pady=3)
                self._bind_region(
                    widget, lambda r=role: f"{r}:{self._active_field_key()}")
                row += 1
            ttk.Label(frame, text="颜色").grid(row=row, column=0,
                                               sticky="w", pady=3)
            color_wrap = ttk.Frame(frame)
            color_wrap.grid(row=row, column=1, sticky="w", pady=3)
            ent_color = ttk.Entry(color_wrap, textvariable=v["color"], width=11)
            ent_color.pack(side="left")
            self._bind_region(
                ent_color, lambda r=role: f"{r}:{self._active_field_key()}")
            color_btn = tk.Button(
                color_wrap, text="选色", width=4, relief="raised",
                borderwidth=1, background=self._color_or_default(
                    v["color"].get()), foreground="#FFFFFF",
                command=lambda r=role: self._pick_color(r))
            color_btn.pack(side="left", padx=(5, 0))
            self._field_color_buttons[role] = color_btn
            self._bind_region(
                color_btn, lambda r=role: f"{r}:{self._active_field_key()}")
            v["color"].trace_add(
                "write", lambda *_a, r=role: self._refresh_color_button(r))
            chk_bold = ttk.Checkbutton(frame, text="加粗", variable=v["bold"])
            chk_bold.grid(row=row + 1, column=0, columnspan=2, sticky="w",
                          pady=4)
            self._bind_region(
                chk_bold, lambda r=role: f"{r}:{self._active_field_key()}")
            return frame

        build_style_tab("label", "表头名称样式")
        build_style_tab("value", "字段内容样式")
        btn_apply = ttk.Button(edit, text="立即刷新（可选）",
                               command=self._apply_field)
        btn_apply.grid(row=3, column=0, columnspan=2, pady=(8, 0))
        self._bind_region(btn_apply, self._active_field_region)
        for role in ("label", "value"):
            for name, var in self._field_style_vars[role].items():
                # 颜色走独立即时提交通道，不再等待整表防抖。
                if name == "color":
                    continue
                var.trace_add("write", self._schedule_live_field_update)
        for role in ("label", "value"):
            self._field_style_vars[role]["color"].trace_add(
                "write", lambda *_a, r=role: self._on_field_color_typed(r))
        for var in (self.var_field_label, self.var_field_visible,
                    self.var_field_lines, self.var_field_line_height):
            var.trace_add("write", self._schedule_live_field_update)
        self.var_field_manual_content.trace_add(
            "write", self._on_field_content_mode_changed)
        self._set_multi_controls_enabled(False)
        self._finish_scroll_page(
            scroll, self.txt_field_content, *self._field_style_canvases.values())

    def _active_field_key(self) -> str:
        fields = self._current().get("fields") or []
        if 0 <= self._field_index < len(fields):
            return fields[self._field_index]["key"]
        return ""

    def _ask_color(self, initial: str):
        """打开应用内选色器；返回 #RRGGBB，取消返回 None。"""
        dialog = ColorPickerDialog(self, initial=initial)
        try:
            return dialog.show()
        finally:
            # 选色器关闭后把模态 grab 还给模板窗口。
            try:
                self.grab_set()
            except tk.TclError:
                pass

    def _pick_color(self, role: str):
        var = self._field_style_vars[role]["color"]
        # 打开前固定选中目标，避免对话框关闭后选中态变化改错元素。
        targets = self._color_targets(role)
        color = self._normalize_hex(
            self._ask_color(var.get() or "#000000"))
        if color:
            # 选色后立即写入模板，不再依赖整张字段表单的防抖提交。
            self._committing_color = True
            try:
                var.set(color)
            finally:
                self._committing_color = False
            self._refresh_color_button(role)
            self._commit_field_color(role, color, targets=targets)

    @staticmethod
    def _normalize_hex(value) -> str:
        """只接受完整的 #RRGGBB；不完整输入返回空串。"""
        return normalize_hex_color(value)

    def _color_targets(self, role: str) -> list[tuple[str, str]]:
        """返回本次颜色要写入的 (role, field_key)。

        预览里框选/单击高亮的元素优先，避免误改列表里之前选中的字段。
        """
        fields = {f["key"]: f for f in self._current().get("fields") or []}
        selected = []
        for component in self._selected_components:
            if ":" not in component:
                continue
            item_role, key = component.split(":", 1)
            if item_role in ("label", "value") and key in fields:
                selected.append((item_role, key))
        if selected:
            return selected
        active = self._active_region or ""
        if ":" in active:
            item_role, key = active.split(":", 1)
            if item_role in ("label", "value") and key in fields:
                return [(item_role, key)]
        key = self._active_field_key()
        if key in fields:
            return [(role, key)]
        return []

    def _commit_field_color(self, role: str, color: str,
                            targets: list[tuple[str, str]] | None = None
                            ) -> bool:
        """把颜色直接写入当前选中元素的 label_box/value_box 并立即刷新。"""
        color = self._normalize_hex(color)
        if not color:
            return False
        if targets is None:
            targets = self._color_targets(role)
        if not targets:
            return False
        self._push_undo(f"color:{targets[0][0]}:{targets[0][1]}")
        template = self._current()
        fields = {f["key"]: f for f in template.get("fields") or []}
        for item_role, key in targets:
            field = fields.get(key)
            if field is None:
                continue
            field.setdefault(f"{item_role}_box", {})["color"] = color
        # 不再为改颜色强行切到自由布局：流式/自由布局都读取 box 颜色，
        # 这样只改颜色、不动原有排版位置。
        self._replace_current(template)
        self._sync_color_controls(targets, color)
        self._refresh_preview()
        return True

    def _sync_color_controls(self, targets: list[tuple[str, str]],
                             color: str):
        """让当前字段的颜色输入框和色块按钮立即显示新颜色。"""
        current_key = self._active_field_key()
        self._committing_color = True
        try:
            for role, key in targets:
                if key != current_key:
                    continue
                var = self._field_style_vars[role]["color"]
                if var.get().upper() != color:
                    self._loading_field = True
                    try:
                        var.set(color)
                    finally:
                        self._loading_field = False
                self._refresh_color_button(role)
        finally:
            self._committing_color = False

    def _on_field_color_typed(self, role: str):
        """输入完整的 #RRGGBB 时立即应用；不完整时保持原预览。"""
        if (self._loading or self._loading_field
                or self._committing_color):
            return
        color = self._normalize_hex(
            self._field_style_vars[role]["color"].get())
        if color:
            self._commit_field_color(role, color)

    # ------------------------------------------------ 页眉独立样式
    def _on_header_coord_edited(self, region: str, axis: str):
        """用户手动改 X/Y 时标记为显式坐标，保存时不再回落到边距默认值。"""
        if self._loading or self._loading_header:
            return
        self._header_xy_dirty[(region, axis)] = True
        self._schedule_live_header_update()

    def _on_rule_coord_edited(self, axis: str, region: str = "rule"):
        """横线或竖线坐标输入后立即作为显式坐标保存。"""
        if self._loading or self._loading_header:
            return
        self._header_xy_dirty[(region, axis)] = True
        self._schedule_live_header_update()

    def _schedule_live_header_update(self, *_args):
        if self._loading or self._loading_header:
            return
        if self._header_update_after:
            try:
                self.after_cancel(self._header_update_after)
            except tk.TclError:
                pass
        self._header_update_after = self.after(
            120, self._apply_header_style)

    def _apply_header_style(self):
        """把两个页眉元素的独立样式写回模板并刷新预览。"""
        pending = self._header_update_after
        self._header_update_after = None
        if pending:
            try:
                self.after_cancel(pending)
            except tk.TclError:
                pass
        if self._loading or self._loading_header:
            return
        template = self._current()
        header = template["header"]
        self._push_undo("header_style")
        changed = False
        for region in ("hospital", "asset_tag"):
            vars_ = self._header_style_vars.get(region)
            if not vars_:
                continue
            text_key = ("hospital_text" if region == "hospital"
                        else "asset_tag_text")
            text = vars_["text"].get().strip()
            if text and text != header.get(text_key):
                header[text_key] = text
                changed = True
            try:
                size = float(vars_["font"].get())
            except (TypeError, ValueError):
                size = None
            current_size = float(header.get(f"{region}_font_mm")
                                 or header["font_mm"])
            if size is not None and abs(size - current_size) > 1e-9:
                header[f"{region}_font_mm"] = size
                changed = True
            family = vars_["family"].get()
            if (family in lt.FONT_FILES
                    and family != header.get(f"{region}_font_family")):
                header[f"{region}_font_family"] = family
                changed = True
            color = self._normalize_hex(vars_["color"].get())
            if color and color != header.get(f"{region}_color"):
                header[f"{region}_color"] = color
                changed = True
            bold = bool(vars_["bold"].get())
            if bold != bool(header.get(f"{region}_bold")):
                header[f"{region}_bold"] = bold
                changed = True
            typed = {}
            for axis in ("x", "y"):
                if not self._header_xy_dirty.get((region, axis)):
                    continue
                try:
                    typed[axis] = float(vars_[axis].get())
                except (TypeError, ValueError):
                    continue
            if typed:
                # 手输坐标也必须留在安全边距内，并回写实际生效值，
                # 避免输入 600 保存成 60 后界面仍显示 600。
                geo = self._header_region_geometry(template, region)
                x, y = self._clamp_header_position(
                    geo, typed.get("x", geo["x"]), typed.get("y", geo["y"]))
                for axis, value in (("x", x), ("y", y)):
                    key = f"{region}_{axis}_mm"
                    if header.get(key) is None \
                            or abs(value - float(header[key])) > 1e-9:
                        header[key] = round(value, 3)
                        changed = True
                self._loading_header = True
                try:
                    vars_["x"].set(f"{x:.2f}")
                    vars_["y"].set(f"{y:.2f}")
                finally:
                    self._loading_header = False
        rule_vars = self._header_style_vars.get("rule")
        if rule_vars:
            visible = bool(rule_vars["visible"].get())
            if visible != bool(header.get("rule", True)):
                header["rule"] = visible
                changed = True
            try:
                thickness = float(rule_vars["thickness"].get())
            except (TypeError, ValueError):
                thickness = None
            if (thickness is not None
                    and abs(thickness
                            - float(header.get("rule_thickness_mm") or 0.18))
                    > 1e-9):
                header["rule_thickness_mm"] = max(0.05, min(5.0, thickness))
                changed = True
            try:
                width_text = rule_vars["width"].get().strip()
                rule_width = float(width_text) if width_text else None
            except (TypeError, ValueError):
                rule_width = None
            if rule_width is not None:
                rule_width = max(1.0, min(float(template["width_mm"]),
                                          rule_width))
            if rule_width != header.get("rule_width_mm"):
                header["rule_width_mm"] = (
                    None if rule_width is None else round(rule_width, 3))
                changed = True
            color = self._normalize_hex(rule_vars["color"].get())
            if color and color != header.get("rule_color"):
                header["rule_color"] = color
                changed = True
            typed = {}
            for axis in ("x", "y"):
                if not self._header_xy_dirty.get(("rule", axis)):
                    continue
                try:
                    typed[axis] = float(rule_vars[axis].get())
                except (TypeError, ValueError):
                    continue
            if typed:
                margin = float(template["margin_mm"])
                width_mm = float(header.get("rule_width_mm")
                                 or template["width_mm"] - margin * 2)
                default_y = LabelRenderer(
                    template=template).header_rule_y_mm()
                x = min(max(typed.get("x", float(header.get("rule_x_mm")
                                                 or margin)), margin),
                        max(margin, float(template["width_mm"])
                            - margin - width_mm))
                y = min(max(typed.get("y", default_y), margin),
                        max(margin, float(template["height_mm"]) - margin))
                for axis, value in (("x", x), ("y", y)):
                    key = f"rule_{axis}_mm"
                    if header.get(key) is None \
                            or abs(value - float(header[key])) > 1e-9:
                        header[key] = round(value, 3)
                        changed = True
                self._loading_header = True
                try:
                    rule_vars["x"].set(f"{x:.2f}")
                    rule_vars["y"].set(f"{y:.2f}")
                finally:
                    self._loading_header = False
        vrule_vars = self._header_style_vars.get("vrule")
        if vrule_vars:
            visible = bool(vrule_vars["visible"].get())
            if visible != bool(header.get("vrule", False)):
                header["vrule"] = visible
                changed = True
            try:
                thickness = float(vrule_vars["thickness"].get())
            except (TypeError, ValueError):
                thickness = None
            if (thickness is not None
                    and abs(thickness
                            - float(header.get("vrule_thickness_mm") or 0.18))
                    > 1e-9):
                header["vrule_thickness_mm"] = max(
                    0.05, min(5.0, thickness))
                changed = True
            try:
                length_text = vrule_vars["length"].get().strip()
                vrule_length = float(length_text) if length_text else None
            except (TypeError, ValueError):
                vrule_length = None
            if vrule_length is not None:
                vrule_length = max(
                    1.0, min(float(template["height_mm"]), vrule_length))
            if vrule_length != header.get("vrule_length_mm"):
                header["vrule_length_mm"] = (
                    None if vrule_length is None
                    else round(vrule_length, 3))
                changed = True
            color = self._normalize_hex(vrule_vars["color"].get())
            if color and color != header.get("vrule_color"):
                header["vrule_color"] = color
                changed = True
            typed = {}
            for axis in ("x", "y"):
                if not self._header_xy_dirty.get(("vrule", axis)):
                    continue
                try:
                    typed[axis] = float(vrule_vars[axis].get())
                except (TypeError, ValueError):
                    continue
            if typed:
                margin = float(template["margin_mm"])
                thickness = float(header.get("vrule_thickness_mm") or 0.18)
                length = float(header.get("vrule_length_mm")
                               or template["height_mm"] - margin * 2)
                default_x, default_y, _w, _h, _c = LabelRenderer(
                    template=template).vertical_rule_box_mm()
                x = min(max(typed.get("x", default_x), margin),
                        max(margin, float(template["width_mm"])
                            - margin - thickness))
                y = min(max(typed.get("y", default_y), margin),
                        max(margin, float(template["height_mm"])
                            - margin - length))
                for axis, value in (("x", x), ("y", y)):
                    key = f"vrule_{axis}_mm"
                    if header.get(key) is None \
                            or abs(value - float(header[key])) > 1e-9:
                        header[key] = round(value, 3)
                        changed = True
                self._loading_header = True
                try:
                    vrule_vars["x"].set(f"{x:.2f}")
                    vrule_vars["y"].set(f"{y:.2f}")
                finally:
                    self._loading_header = False
        if not changed:
            return
        self._replace_current(template)
        self._refresh_preview()

    def _pick_header_color(self, region: str):
        """应用内选色器；点确定后立即写模板、刷新预览和色块。"""
        var = self._header_style_vars[region]["color"]
        color = self._normalize_hex(
            self._ask_color(var.get() or "#000000"))
        if not color:
            return
        self._committing_color = True
        try:
            var.set(color)
        finally:
            self._committing_color = False
        self._refresh_header_color_button(region)
        self._commit_header_color(region, color)

    def _commit_header_color(self, region: str, color: str) -> bool:
        color = self._normalize_hex(color)
        if not color:
            return False
        template = self._current()
        header = template["header"]
        if header.get(f"{region}_color") != color:
            self._push_undo(f"header_color:{region}")
            header[f"{region}_color"] = color
            self._replace_current(template)
        self._refresh_header_color_button(region)
        self._refresh_preview()
        return True

    def _on_header_color_typed(self, region: str):
        """输入完整的 #RRGGBB 时立即应用；不完整时保留上一块颜色。"""
        if (self._loading or self._loading_header
                or self._committing_color):
            return
        color = self._normalize_hex(
            self._header_style_vars[region]["color"].get())
        if color:
            self._commit_header_color(region, color)

    def _refresh_header_color_button(self, region: str):
        button = self._header_color_buttons.get(region)
        if button is None:
            return
        color = self._normalize_hex(
            self._header_style_vars[region]["color"].get())
        if color:
            self._set_color_button(button, color)

    def _sync_header_position_controls(self, region: str,
                                       x: float | None = None,
                                       y: float | None = None):
        """拖动/微调后把最新坐标写回 X/Y 输入框，不触发重复提交。"""
        vars_ = getattr(self, "_header_style_vars", {}).get(region)
        if not vars_:
            return
        if x is None or y is None:
            hx, hy, ax, ay = LabelRenderer(
                template=self._current()).header_anchors_mm()
            x, y = (hx, hy) if region == "hospital" else (ax, ay)
        self._loading_header = True
        try:
            vars_["x"].set(f"{x:.2f}")
            vars_["y"].set(f"{y:.2f}")
        finally:
            self._loading_header = False

    def _sync_rule_position_controls(self, x: float | None = None,
                                     y: float | None = None):
        """拖动或微调横线后同步 X/Y 输入框。"""
        vars_ = getattr(self, "_header_style_vars", {}).get("rule")
        if not vars_:
            return
        if x is None or y is None:
            rule_x, rule_y, _w, _h, _color = LabelRenderer(
                template=self._current()).header_rule_box_mm()
            x, y = rule_x, rule_y
        self._loading_header = True
        try:
            vars_["x"].set(f"{x:.2f}")
            vars_["y"].set(f"{y:.2f}")
        finally:
            self._loading_header = False

    def _sync_vrule_position_controls(self, x: float | None = None,
                                      y: float | None = None):
        """拖动或微调竖线后同步 X/Y 输入框。"""
        vars_ = getattr(self, "_header_style_vars", {}).get("vrule")
        if not vars_:
            return
        if x is None or y is None:
            v_x, v_y, _w, _h, _color = LabelRenderer(
                template=self._current()).vertical_rule_box_mm()
            x, y = v_x, v_y
        self._loading_header = True
        try:
            vars_["x"].set(f"{x:.2f}")
            vars_["y"].set(f"{y:.2f}")
        finally:
            self._loading_header = False

    def _reveal_header_style(self, region: str):
        """点击预览里的页眉元素时，切到基础页对应样式子页签。"""
        self.nb.select(0)
        notebook = getattr(self, "header_style_notebook", None)
        if notebook is None:
            return
        notebook.select({"hospital": 0, "asset_tag": 1, "rule": 2,
                         "vrule": 3}.get(region, 0))
        scroll = getattr(self, "_tab_scrolls", {}).get("尺寸与页眉")
        if scroll is None:
            return
        try:
            self.update_idletasks()
            total = scroll.content.winfo_height()
            if total <= 1:
                return
            offset = (notebook.winfo_rooty()
                      - scroll.content.winfo_rooty())
            scroll.canvas.yview_moveto(
                max(0.0, min(0.9, offset / total)))
        except tk.TclError:
            pass

    def _set_field_content_controls(self):
        manual = bool(self.var_field_manual_content.get())
        self.txt_field_content.configure(state="normal")
        self.btn_restore_field_content.configure(
            state="normal" if manual else "disabled")

    def _get_field_content_text(self) -> str:
        return self.txt_field_content.get("1.0", "end-1c")

    def _set_field_content_text(self, text: str):
        self.txt_field_content.configure(state="normal")
        self.txt_field_content.delete("1.0", "end")
        self.txt_field_content.insert("1.0", text or "")
        self.txt_field_content.edit_modified(False)
        self._set_field_content_controls()

    def _on_field_content_modified(self, _event=None):
        if not self.txt_field_content.edit_modified():
            return
        self.txt_field_content.edit_modified(False)
        if self._loading or self._loading_field:
            return
        if not self.var_field_manual_content.get():
            self.var_field_manual_content.set(True)
        self._schedule_live_field_update()

    def _source_sample_field_text(self, field: dict) -> str:
        renderer = LabelRenderer(template=self._current())
        source = copy.deepcopy(field)
        source["content_mode"] = "source"
        return renderer.source_field_value(self.sample_row, source)

    def _on_field_content_mode_changed(self, *_args):
        if self._loading or self._loading_field:
            return
        if not self.var_field_manual_content.get():
            fields = self._current().get("fields") or []
            if 0 <= self._field_index < len(fields):
                self._loading_field = True
                try:
                    self._set_field_content_text(
                        self._source_sample_field_text(
                            fields[self._field_index]))
                finally:
                    self._loading_field = False
        self._set_field_content_controls()
        self._schedule_live_field_update()

    def _restore_excel_field_content(self):
        self.var_field_manual_content.set(False)

    def _pick_multi_color(self):
        # 打开前固定选中集合，关闭后仍一次写到打开前选中的全部元素。
        selected = set(self._selected_components)
        color = self._normalize_hex(
            self._ask_color(self.var_multi_color.get() or "#000000"))
        if color:
            self._multi_style_loading = True
            try:
                self.var_multi_color.set(color)
            finally:
                self._multi_style_loading = False
            self._refresh_multi_color_button()
            self._commit_multi_color(color, selected=selected)

    def _commit_multi_color(self, color: str,
                            selected: set[str] | None = None) -> bool:
        """多选时把颜色一次写入全部已框选元素并立即刷新。"""
        color = self._normalize_hex(color)
        if selected is None:
            selected = self._selected_components
        if not color or len(selected) < 2:
            return False
        template = self._current()
        fields = {f["key"]: f for f in template.get("fields") or []}
        targets = []
        header_targets = []
        for component in selected:
            if component in ("hospital", "asset_tag"):
                header_targets.append(component)
                continue
            if ":" not in component:
                continue
            role, key = component.split(":", 1)
            if role in ("label", "value") and key in fields:
                targets.append((role, key))
        if not targets and not header_targets:
            return False
        self._push_undo("multi_color")
        for region in header_targets:
            template["header"][f"{region}_color"] = color
        for role, key in targets:
            fields[key].setdefault(f"{role}_box", {})["color"] = color
        self._replace_current(template)
        self._sync_color_controls(targets, color)
        for region in header_targets:
            vars_ = self._header_style_vars.get(region)
            if vars_:
                self._loading_header = True
                try:
                    vars_["color"].set(color)
                finally:
                    self._loading_header = False
            self._refresh_header_color_button(region)
        self._refresh_preview()
        return True

    def _on_multi_color_typed(self):
        """多选颜色输入框输入完整值时立即应用。"""
        if (self._loading or self._multi_style_loading
                or len(self._selected_components) < 2):
            return
        self._multi_controls_dirty = True
        color = self._normalize_hex(self.var_multi_color.get())
        if color:
            self._commit_multi_color(color)

    @staticmethod
    def _color_or_default(value: str, default: str = "#000000") -> str:
        value = str(value or "")
        if (len(value) == 7 and value.startswith("#")
                and all(c in "0123456789abcdefABCDEF" for c in value[1:])):
            return value.upper()
        return default

    def _set_color_button(self, button, value: str):
        color = self._color_or_default(value)
        r, g, b = (int(color[1:3], 16), int(color[3:5], 16),
                   int(color[5:7], 16))
        foreground = "#FFFFFF" if (r * 299 + g * 587 + b * 114) < 145000 \
            else "#000000"
        button.configure(background=color, activebackground=color,
                         foreground=foreground, activeforeground=foreground)

    def _refresh_color_button(self, role: str):
        button = self._field_color_buttons.get(role)
        if button is None:
            return
        color = self._normalize_hex(
            self._field_style_vars[role]["color"].get())
        if color:
            # 输入不完整时保留上一块有效颜色，不闪回黑色。
            self._set_color_button(button, color)

    def _refresh_multi_color_button(self):
        if not hasattr(self, "btn_multi_color"):
            return
        color = self._normalize_hex(self.var_multi_color.get())
        if color:
            self._set_color_button(self.btn_multi_color, color)

    def _set_multi_controls_enabled(self, enabled: bool):
        state = "normal" if enabled else "disabled"
        self.cb_multi_family.configure(state="readonly" if enabled
                                       else "disabled")
        for widget in (self.sp_multi_size, self.ent_multi_color,
                       self.btn_multi_color, self.chk_multi_bold,
                       self.btn_multi_apply, *self.btn_multi_aligns):
            widget.configure(state=state)

    def _sync_multi_controls(self):
        selected = list(self._selected_components)
        enabled = len(selected) >= 2
        self._set_multi_controls_enabled(enabled)
        self.lbl_multi.configure(
            text=(f"已框选 {len(selected)} 个元素；拖动任一选中元素"
                  "或按 Ctrl+方向键可整体移动" if enabled
                  else "可框选多个文字，或按 Ctrl+单击组合页眉和字段文字"))
        if not enabled:
            return
        if self._multi_controls_dirty:
            return
        primary = self._active_region
        if primary not in selected:
            primary = selected[0]
        if primary in ("hospital", "asset_tag"):
            style = LabelRenderer(
                template=self._current()).header_element_style(primary)
            self._multi_style_loading = True
            try:
                self.var_multi_family.set(style["family"])
                self.var_multi_size.set(str(style["size_mm"]))
                self.var_multi_color.set(style["color"])
                self.var_multi_bold.set(bool(style["bold"]))
            finally:
                self._multi_style_loading = False
            return
        if ":" not in primary:
            return
        role, key = primary.split(":", 1)
        field = next((f for f in self._current()["fields"]
                      if f["key"] == key), None)
        if field is None:
            return
        box = field.get(f"{role}_box") or {}
        self._multi_style_loading = True
        try:
            self.var_multi_family.set(box.get("font_family")
                                      or self._current().get(
                                          "font_family", "黑体"))
            self.var_multi_size.set(str(box.get("font_mm") or 2.2))
            self.var_multi_color.set(box.get("color") or "#000000")
            self.var_multi_bold.set(bool(box.get("bold")))
        finally:
            self._multi_style_loading = False

    def _schedule_multi_style_update(self, *_args):
        if (self._multi_style_loading or self._loading
                or len(self._selected_components) < 2):
            return
        self._multi_controls_dirty = True
        if self._multi_update_after:
            try:
                self.after_cancel(self._multi_update_after)
            except tk.TclError:
                pass
        self._multi_update_after = self.after(
            140, self._apply_multi_style)

    def _apply_multi_style(self):
        self._multi_update_after = None
        if len(self._selected_components) < 2:
            return
        try:
            size = float(self.var_multi_size.get())
        except ValueError:
            return
        color = self.var_multi_color.get() or "#000000"
        family = self.var_multi_family.get()
        bold = bool(self.var_multi_bold.get())
        self._push_undo("multi_style")
        self._sync_current()
        template = self._current()
        touched_fields = False
        for component in self._selected_components:
            if component in ("hospital", "asset_tag"):
                header = template["header"]
                header[f"{component}_font_family"] = family
                header[f"{component}_font_mm"] = size
                header[f"{component}_color"] = self._color_or_default(
                    color, header.get(f"{component}_color") or "#000000")
                header[f"{component}_bold"] = bold
                vars_ = self._header_style_vars.get(component)
                if vars_:
                    self._loading_header = True
                    try:
                        vars_["family"].set(family)
                        vars_["font"].set(str(size))
                        vars_["color"].set(header[f"{component}_color"])
                        vars_["bold"].set(bold)
                    finally:
                        self._loading_header = False
                    self._refresh_header_color_button(component)
                continue
            if ":" not in component:
                continue
            role, key = component.split(":", 1)
            field = next((f for f in template["fields"]
                          if f["key"] == key), None)
            if field is None:
                continue
            box = field.setdefault(f"{role}_box", {})
            box["font_family"] = family
            box["font_mm"] = size
            # 颜色没输全时保留各自原颜色。
            box["color"] = self._color_or_default(
                color, box.get("color") or "#000000")
            box["bold"] = bold
            touched_fields = True
        if touched_fields:
            template["free_layout"] = True
        self._replace_current(template)
        self._multi_controls_dirty = False
        if 0 <= self._field_index < len(self._current()["fields"]):
            self._loading_field = True
            try:
                field = self._current()["fields"][self._field_index]
                defaults = self._field_box_defaults(field)
                for role in ("label", "value"):
                    box = field.get(f"{role}_box") or {}
                    fallback = defaults.get(role) or {}
                    vars_ = self._field_style_vars[role]
                    if box:
                        vars_["font"].set(str(box.get(
                            "font_mm", fallback.get("font_mm", 2.0))))
                        vars_["family"].set(box.get(
                            "font_family", fallback.get(
                                "font_family", "黑体")))
                        vars_["color"].set(box.get(
                            "color", fallback.get("color", "#000000")))
                        vars_["bold"].set(bool(box.get(
                            "bold", fallback.get("bold", False))))
            finally:
                self._loading_field = False
        self._schedule_preview()

    def _align_selected(self, mode: str):
        """按选中元素整体边界执行对齐或等距分布。"""
        if len(self._selected_components) < 2:
            return
        self._flush_pending_field_edit()
        self._push_undo(f"align:{mode}")
        self._sync_current()
        self._materialize_free_layout()
        template = self._current()
        renderer = LabelRenderer(template=template)
        boxes = renderer.component_boxes(self.sample_row)
        element_boxes = renderer.element_boxes(self.sample_row)
        margin = float(template["margin_mm"])
        max_x_edge = float(template["width_mm"]) - margin
        max_y_edge = float(template["height_mm"]) - margin
        items = []
        for component in self._selected_components:
            if component in ("hospital", "asset_tag"):
                pixels = element_boxes.get(component)
                if not pixels:
                    continue
                hx, hy, ax, ay = renderer.header_anchors_mm()
                x, y = (hx, hy) if component == "hospital" else (ax, ay)
                items.append({
                    "kind": "header", "region": component,
                    "left_anchor": component == "hospital",
                    "x": float(x), "y": float(y),
                    "w": (pixels[2] - pixels[0]) / renderer.dpi * 25.4,
                    "h": (pixels[3] - pixels[1]) / renderer.dpi * 25.4,
                })
                continue
            if ":" not in component:
                continue
            role, key = component.split(":", 1)
            field = next((f for f in template["fields"]
                          if f["key"] == key), None)
            pixels = boxes.get(component)
            if field is None or not pixels:
                continue
            box = field.setdefault(f"{role}_box", {})
            items.append({
                "kind": "field", "role": role, "key": key, "box": box,
                "x": pixels[0] / renderer.dpi * 25.4,
                "y": pixels[1] / renderer.dpi * 25.4,
                "w": (pixels[2] - pixels[0]) / renderer.dpi * 25.4,
                "h": (pixels[3] - pixels[1]) / renderer.dpi * 25.4,
            })
        if len(items) < 2:
            return
        left = min(item["x"] for item in items)
        right = max(item["x"] + item["w"] for item in items)
        top = min(item["y"] for item in items)
        bottom = max(item["y"] + item["h"] for item in items)
        center_x = (left + right) / 2
        center_y = (top + bottom) / 2

        def set_item_x(item, value):
            if item["kind"] == "header":
                template["header"][f"{item['region']}_x_mm"] = (
                    value if item["left_anchor"] else value + item["w"])
            else:
                item["box"]["x_mm"] = value

        def set_item_y(item, value):
            if item["kind"] == "header":
                template["header"][f"{item['region']}_y_mm"] = value
            else:
                item["box"]["y_mm"] = value

        for item in items:
            if mode == "left":
                set_item_x(item, left)
            elif mode == "center_x":
                set_item_x(item, center_x - item["w"] / 2)
            elif mode == "right":
                set_item_x(item, right - item["w"])
            elif mode == "top":
                set_item_y(item, top)
            elif mode == "center_y":
                set_item_y(item, center_y - item["h"] / 2)
            elif mode == "bottom":
                set_item_y(item, bottom - item["h"])
        if mode in ("distribute_x", "distribute_y"):
            horizontal = mode == "distribute_x"
            ordered = sorted(
                items, key=lambda item: item["x"] if horizontal else item["y"])
            span_start = ordered[0]["x"] if horizontal else ordered[0]["y"]
            span_end = (max(item["x"] + item["w"] for item in ordered)
                        if horizontal
                        else max(item["y"] + item["h"] for item in ordered))
            total_size = sum(item["w"] if horizontal else item["h"]
                             for item in ordered)
            if span_end - span_start < total_size:
                span_start = margin
                span_end = max_x_edge if horizontal else max_y_edge
            gap = (span_end - span_start - total_size) / (len(ordered) - 1)
            cursor = span_start
            for item in ordered:
                if horizontal:
                    set_item_x(item, cursor)
                    cursor += item["w"] + gap
                else:
                    set_item_y(item, cursor)
                    cursor += item["h"] + gap
        for item in items:
            if item["kind"] == "header":
                header = template["header"]
                x_key = f"{item['region']}_x_mm"
                y_key = f"{item['region']}_y_mm"
                max_x = (max_x_edge - item["w"]
                         if item["left_anchor"] else max_x_edge)
                header[x_key] = round(min(
                    max(float(header.get(x_key) or margin), margin),
                    max(margin, max_x)), 3)
                header[y_key] = round(min(
                    max(float(header.get(y_key) or margin), margin),
                    max(margin, max_y_edge - item["h"])), 3)
            else:
                box = item["box"]
                box["x_mm"] = min(
                    max(float(box.get("x_mm") or margin), margin),
                    max(margin, max_x_edge - item["w"]))
                box["y_mm"] = min(
                    max(float(box.get("y_mm") or margin), margin),
                    max(margin, max_y_edge - item["h"]))
        field_moved = any(item["kind"] == "field" for item in items)
        if field_moved:
            template["free_layout"] = True
        self._replace_current(template)
        if field_moved:
            self._sync_active_field_position_controls()
        self._schedule_preview()

    def _active_field_region(self) -> str:
        fields = self._current().get("fields") or []
        if 0 <= self._field_index < len(fields):
            return fields[self._field_index]["key"]
        return "label"

    def _build_qr_tab(self):
        tab, page, scroll = self._scroll_page("二维码与纸张")
        qr = ttk.LabelFrame(page, text="二维码", padding=8)
        qr.pack(fill="x")
        self.var_qr_visible = tk.BooleanVar(value=True)
        self.var_qr_position = tk.StringVar()
        self.var_qr_size_mode = tk.StringVar()
        self.var_qr_size = tk.StringVar()
        self.var_qr_min = tk.StringVar()
        self.var_qr_margin = tk.StringVar()
        self.var_qr_protect = tk.StringVar()
        ttk.Checkbutton(qr, text="显示二维码", variable=self.var_qr_visible).grid(
            row=0, column=0, columnspan=2, sticky="w")
        items = [
            ("位置", self.var_qr_position, "combo",
             [lt.QR_POSITION_LABELS[k] for k in lt.QR_POSITIONS]),
            ("尺寸方式", self.var_qr_size_mode, "combo",
             ["自动按内容", "固定尺寸"]),
            ("固定尺寸 mm", self.var_qr_size, "spin"),
            ("最小尺寸 mm", self.var_qr_min, "spin"),
            ("离边距离 mm", self.var_qr_margin, "spin"),
            ("遮挡保护边距 mm", self.var_qr_protect, "spin"),
        ]
        for row, (label, var, kind, *rest) in enumerate(items, 1):
            ttk.Label(qr, text=label).grid(row=row, column=0, sticky="w",
                                           pady=4)
            if kind == "combo":
                widget = ttk.Combobox(qr, textvariable=var, values=rest[0],
                                      state="readonly", width=18)
            else:
                widget = ttk.Spinbox(qr, textvariable=var, from_=0, to=60,
                                     increment=0.1, width=15)
            widget.grid(row=row, column=1, sticky="w", pady=4)
            self._bind_region(widget, "qr")
        ttk.Label(
            qr, text="在预览中选中二维码后，可直接按方向键或 "
                     "Ctrl+方向键微调 0.2mm。",
            foreground="#666666", wraplength=430).grid(
                row=len(items) + 1, column=0, columnspan=2,
                sticky="w", pady=(8, 0))

        code = ttk.LabelFrame(page, text="编号拆行", padding=8)
        code.pack(fill="x", pady=(12, 0))
        self.var_split_long = tk.BooleanVar(value=True)
        self.var_code_lines = tk.StringVar()
        self.var_code_gap = tk.StringVar()
        chk_split = ttk.Checkbutton(
            code, text="编号超宽时自动拆行", variable=self.var_split_long)
        chk_split.grid(row=0, column=0, columnspan=2, sticky="w")
        self._bind_region(chk_split, "code")
        ttk.Label(code, text="最多行数").grid(row=1, column=0, sticky="w",
                                              pady=4)
        sp_lines = ttk.Spinbox(code, textvariable=self.var_code_lines,
                               from_=1, to=4, increment=1, width=12)
        sp_lines.grid(row=1, column=1, sticky="w")
        self._bind_region(sp_lines, "code")
        ttk.Label(code, text="行间距 mm").grid(row=2, column=0, sticky="w",
                                               pady=4)
        sp_gap = ttk.Spinbox(code, textvariable=self.var_code_gap,
                             from_=0, to=4, increment=0.1, width=12)
        sp_gap.grid(row=2, column=1, sticky="w")
        self._bind_region(sp_gap, "code")

        sheet = ttk.LabelFrame(page, text="纸张与多联布局", padding=8)
        sheet.pack(fill="x", pady=(12, 0))
        self.var_sheet_enabled = tk.BooleanVar(value=False)
        self.var_page_w = tk.StringVar()
        self.var_page_h = tk.StringVar()
        self.var_sheet_rows = tk.StringVar()
        self.var_sheet_cols = tk.StringVar()
        self.var_gap_x = tk.StringVar()
        self.var_gap_y = tk.StringVar()
        chk_sheet = ttk.Checkbutton(
            sheet, text="按整页多联排版", variable=self.var_sheet_enabled)
        chk_sheet.grid(row=0, column=0, columnspan=4, sticky="w")
        self._bind_region(chk_sheet, self._sheet_region)
        labels = [
            ("纸张宽", self.var_page_w), ("纸张高", self.var_page_h),
            ("行数", self.var_sheet_rows), ("列数", self.var_sheet_cols),
            ("横向间隙", self.var_gap_x), ("纵向间隙", self.var_gap_y),
        ]
        for index, (label, var) in enumerate(labels):
            row, col = 1 + index // 2, (index % 2) * 2
            ttk.Label(sheet, text=label).grid(row=row, column=col,
                                               sticky="w", pady=3)
            ent = ttk.Entry(sheet, textvariable=var, width=12)
            ent.grid(row=row, column=col + 1, sticky="w", padx=(4, 12),
                     pady=3)
            self._bind_region(ent, self._sheet_region)

        for var in (self.var_qr_visible, self.var_qr_position,
                    self.var_qr_size_mode, self.var_qr_size, self.var_qr_min,
                    self.var_qr_margin, self.var_qr_protect,
                    self.var_split_long,
                    self.var_code_lines, self.var_code_gap,
                    self.var_sheet_enabled, self.var_page_w, self.var_page_h,
                    self.var_sheet_rows, self.var_sheet_cols, self.var_gap_x,
                    self.var_gap_y):
            var.trace_add("write", lambda *_: self._schedule_preview())
        self._finish_scroll_page(scroll)

    def _sheet_region(self) -> str:
        return "page" if self.var_sheet_enabled.get() else "label"

    def _build_qr_content_tab(self):
        tab, page, scroll = self._scroll_page("二维码内容")
        self.qr_content_page = page
        ttk.Label(
            page,
            text=QR_CONTENT_SOURCE_HINT,
            foreground="#555555", wraplength=650, justify="left").pack(
                anchor="w", pady=(0, 6))
        ttk.Label(
            page,
            text=QR_CONTENT_PRIVACY_HINT,
            foreground="#B45309", wraplength=650, justify="left").pack(
                anchor="w", pady=(0, 8))
        bar = ttk.Frame(page)
        bar.pack(fill="x", pady=(0, 6))
        ttk.Button(bar, text="恢复默认字段",
                   command=self._qr_content_follow_label).pack(side="left")
        ttk.Button(bar, text="全选", command=lambda: self._qr_content_set_all(True)
                   ).pack(side="left", padx=6)
        ttk.Button(bar, text="清空", command=lambda: self._qr_content_set_all(False)
                   ).pack(side="left")
        self.lbl_qr_mode = ttk.Label(bar, text="", foreground="#666666")
        self.lbl_qr_mode.pack(side="right")

        primary = ttk.LabelFrame(page, text="关联主键", padding=8)
        primary.pack(fill="x", pady=(4, 0))
        ttk.Label(primary, text="主键字段").pack(side="left")
        self.var_primary_key = tk.StringVar()
        self._primary_key_display_to_key = {}
        self.cb_primary_key = ttk.Combobox(
            primary, textvariable=self.var_primary_key,
            state="readonly", width=28)
        self.cb_primary_key.pack(side="left", padx=(6, 8))
        self.cb_primary_key.bind(
            "<<ComboboxSelected>>", self._on_primary_key_changed)
        self.btn_primary_key_export = ttk.Button(
            primary, text="导出主键映射…",
            command=self._export_primary_key_mapping)
        self.btn_primary_key_export.pack(side="right")
        self.lbl_primary_key_mapping = ttk.Label(
            primary, text="", foreground="#666666",
            wraplength=620, justify="left")
        self.lbl_primary_key_mapping.pack(
            anchor="w", pady=(6, 0))

        scan = ttk.LabelFrame(page, text="扫码结果预览", padding=6)
        scan.pack(side="bottom", fill="x", pady=(8, 0))
        self.lbl_qr_payload_stats = ttk.Label(
            scan, text="", justify="left", wraplength=620)
        self.lbl_qr_payload_stats.pack(anchor="w", pady=(0, 2))
        self.lbl_qr_scan_count = ttk.Label(
            scan, text="", foreground="#666666")
        self.lbl_qr_scan_count.pack(anchor="w", pady=(0, 4))
        text_wrap = ttk.Frame(scan)
        text_wrap.pack(fill="x")
        self.qr_scan_text = tk.Text(
            text_wrap, height=8, wrap="word", font=ui_theme.FONT_BODY,
            background=ui_theme.SURFACE, foreground=ui_theme.INK,
            relief="solid", borderwidth=1)
        scan_bar = ttk.Scrollbar(text_wrap, orient="vertical",
                                 command=self.qr_scan_text.yview)
        self.qr_scan_text.configure(yscrollcommand=scan_bar.set)
        self.qr_scan_text.pack(side="left", fill="x", expand=True)
        self._qr_scan_scrollbar = ui_controls.AutoHideScrollbarBinder(
            self.qr_scan_text, scan_bar)
        self.qr_scan_text.configure(state="disabled")

        wrap = ttk.Frame(page)
        wrap.pack(fill="both", expand=True)
        self.qr_content_canvas = tk.Canvas(
            wrap, highlightthickness=0, background=ui_theme.SURFACE)
        sb = ttk.Scrollbar(wrap, orient="vertical",
                           command=self.qr_content_canvas.yview)
        self.qr_content_canvas.configure(yscrollcommand=sb.set)
        self.qr_content_canvas.pack(side="left", fill="both", expand=True)
        self._qr_content_scrollbar = ui_controls.AutoHideScrollbarBinder(
            self.qr_content_canvas, sb)
        self.qr_content_inner = ttk.Frame(self.qr_content_canvas)
        win = self.qr_content_canvas.create_window(
            (0, 0), anchor="nw", window=self.qr_content_inner)
        self.qr_content_inner.bind(
            "<Configure>", lambda e: self.qr_content_canvas.configure(
                scrollregion=self.qr_content_canvas.bbox("all")))
        self.qr_content_canvas.bind(
            "<Configure>",
            lambda e: self.qr_content_canvas.itemconfigure(win, width=e.width))
        self.qr_content_canvas.bind(
            "<MouseWheel>",
            lambda e: self.qr_content_canvas.yview_scroll(
                -1 if e.delta > 0 else 1, "units"))
        # 页签整体可滚，二维码内容列表是内层滚动区：滚轮交给内层，
        # 列表之外的区域才滚整页。
        self._finish_scroll_page(
            scroll, self.qr_content_canvas, self.qr_scan_text)

    def _refresh_primary_key_choices(self):
        if self._loading or not hasattr(self, "cb_primary_key"):
            return
        descriptors = [
            desc for desc in self._content_descriptors()
            if not desc.get("qr_only")
            and desc.get("key") not in ("hospital", "asset_tag")
        ]
        mapping = {"（不使用主键）": ""}
        used_names = {}
        for desc in descriptors:
            key = str(desc.get("key") or "")
            if not key:
                continue
            label = str(desc.get("label") or key)
            used_names[label] = used_names.get(label, 0) + 1
            if used_names[label] > 1:
                label = f"{label}（{desc.get('source') or key}）"
            mapping[label] = key
        self._primary_key_display_to_key = mapping
        self.cb_primary_key.configure(values=list(mapping))
        current = str(
            (self._current().get("qr") or {}).get("primary_key_field") or "")
        display = next(
            (name for name, key in mapping.items() if key == current),
            "（不使用主键）")
        self.var_primary_key.set(display)
        self._last_primary_key_display = display
        self._update_primary_key_preview()

    def _selected_primary_key_field(self) -> str:
        return self._primary_key_display_to_key.get(
            self.var_primary_key.get(), "")

    def _on_primary_key_changed(self, _event=None):
        if self._loading:
            return
        field_key = self._selected_primary_key_field()
        # 主键有重复/空值不再禁止选择：问题行在打印时跳过并按原表样式
        # 导出，其余合格行照常打印；唯一性提示仍显示在预览说明里。
        self._sync_current()
        template = self._current()
        template["qr"]["primary_key_field"] = field_key
        self._replace_current(template)
        self._last_primary_key_display = self.var_primary_key.get()
        self._update_primary_key_preview()
        self._refresh_qr_scan_preview()
        self._schedule_preview()

    def _primary_mapping_rows(self) -> list:
        return self.primary_rows or [self.sample_row]

    def _primary_key_audit(self, field_key: str | None = None) -> dict:
        template = copy.deepcopy(self._current())
        template["qr"]["primary_key_field"] = (
            self._selected_primary_key_field()
            if field_key is None else field_key)
        template = lt.normalize_template(template)
        renderer = LabelRenderer(template=template)
        return renderer.primary_key_audit(self._primary_mapping_rows())

    def _update_primary_key_preview(self):
        if not hasattr(self, "lbl_primary_key_mapping"):
            return
        field_key = self._selected_primary_key_field()
        if not field_key:
            self.lbl_primary_key_mapping.configure(
                text="未绑定关联主键，二维码标签不可打印。")
            self.btn_primary_key_export.configure(state="disabled")
            return
        self._sync_current()
        audit = self._primary_key_audit(field_key)
        renderer = LabelRenderer(template=self._current())
        mapping = renderer.primary_key_mapping(self.sample_row)
        original = mapping["original"] or "（空值）"
        if audit["ok"]:
            self.lbl_primary_key_mapping.configure(
                text=(f"唯一性校验通过。当前示例："
                      f"{mapping['primary_key']} ↔ {original}"
                      f"（Excel 第 {mapping['row']} 行）"))
            self.btn_primary_key_export.configure(state="normal")
        else:
            self.lbl_primary_key_mapping.configure(
                text=("唯一性校验未通过："
                      + LabelRenderer.primary_key_audit_message(audit)))
            self.btn_primary_key_export.configure(state="disabled")

    def _export_primary_key_mapping(self):
        field_key = self._selected_primary_key_field()
        if not field_key:
            messagebox.showinfo("未选择主键", "请先选择一个主键字段。", parent=self)
            return
        audit = self._primary_key_audit(field_key)
        if not audit["ok"]:
            messagebox.showerror(
                "主键映射无法导出",
                LabelRenderer.primary_key_audit_message(audit),
                parent=self)
            return
        self._sync_current()
        template = self._current()
        renderer = LabelRenderer(template=template)
        initial_dir = (os.path.dirname(self.source_path)
                       if self.source_path else os.path.expanduser("~"))
        path = filedialog.asksaveasfilename(
            title="导出二维码主键映射",
            parent=self,
            initialdir=initial_dir,
            initialfile="资产二维码主键映射.csv",
            defaultextension=".csv",
            filetypes=[("CSV 文件", "*.csv")])
        if not path:
            return
        rows = []
        for row in self._primary_mapping_rows():
            mapping = renderer.primary_key_mapping(row)
            mapping["source_file"] = self.source_path
            mapping["sheet"] = self.sheet_name
            rows.append(mapping)
        columns = [
            "primary_key", "field_key", "field_label", "original",
            "row", "cz", "zc", "name", "source_file", "sheet",
        ]
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.DictWriter(f, fieldnames=columns)
            writer.writeheader()
            writer.writerows(rows)
        messagebox.showinfo(
            "主键映射已导出",
            f"已导出 {len(rows)} 条主键映射：\n{path}", parent=self)

    def _content_descriptors(self) -> list:
        out, seen = [], set()
        for item in self.available_fields:
            key = item.get("key")
            if key and key not in seen:
                seen.add(key)
                out.append(dict(item))
        for field in self._current().get("fields") or []:
            if field["key"] in seen:
                continue
            seen.add(field["key"])
            out.append({"key": field["key"], "label": field["label"],
                        "source": field.get("source") or field["label"],
                        "raw_key": field.get("raw_key") or "",
                        "kind": field.get("kind") or "raw",
                        "qr_only": False})
        if "hospital" not in seen:
            out.insert(0, {"key": "hospital", "label": "医院抬头",
                           "kind": "header", "qr_only": True})
        if "asset_tag" not in seen:
            out.append({"key": "asset_tag", "label": "固定资产标识",
                        "kind": "header", "qr_only": True})
        return out

    def _label_content_keys(self, template: dict | None = None) -> list:
        template = template or self._current()
        keys = []
        if template["header"].get("visible", True):
            keys.append("hospital")
        keys.extend(field["key"] for field in template["fields"]
                    if field.get("visible") and field["key"] not in ("cz", "zc"))
        keys.extend(field["key"] for field in template["fields"]
                    if field.get("visible") and field["key"] in ("cz", "zc"))
        return list(dict.fromkeys(keys))

    def _refresh_qr_content_checks(self):
        if self._loading or not hasattr(self, "qr_content_inner"):
            return
        template = self._current()
        qr = template["qr"]
        mode = qr.get("content_mode", "label")
        checked = (self._label_content_keys(template)
                   if mode == "label"
                   else list(qr.get("content_fields") or []))
        self._qr_refreshing = True
        try:
            for child in self.qr_content_inner.winfo_children():
                child.destroy()
            self.qr_content_vars = {}
            checked_set = set(checked)
            descriptors = [
                desc for _index, desc in sorted(
                    enumerate(self._content_descriptors()),
                    key=lambda item: (
                        0 if item[1]["key"] in checked_set else 1,
                        item[0]))
            ]
            field_map = {f["key"]: f for f in template["fields"]}
            for index, desc in enumerate(descriptors):
                key = desc["key"]
                var = tk.BooleanVar(value=key in checked)
                suffix = ""
                field = field_map.get(key)
                if field is not None and not field.get("visible"):
                    suffix = "（标签未显示）"
                cb = ttk.Checkbutton(
                    self.qr_content_inner,
                    text=f"{desc.get('label') or key}{suffix}",
                    variable=var,
                    command=lambda k=key: self._on_qr_content_toggle(k))
                cb.grid(row=index // 2, column=index % 2,
                        sticky="w", padx=6, pady=4)
                self._bind_region(cb, "qr")
                attach_tooltip(
                    cb,
                    f"勾选「{desc.get('label') or key}」后，该字段会写入二维码。"
                    "字段值始终使用 Excel 原始数据，不使用标签人工修改内容。")
                self.qr_content_vars[key] = var
            self.lbl_qr_mode.configure(
                text=("当前：跟随标签" if mode == "label"
                      else f"当前：自定义（{len(checked)} 项）"))
        finally:
            self._qr_refreshing = False
        # 列表每次重建都会生成新的勾选框，重新挂一遍滚轮处理，
        # 保证指针在任意一行上滚轮都能滚动内层列表。
        scroll = self._tab_scrolls.get("二维码内容")
        if scroll is not None:
            scroll.refresh_wheel_sinks()
        self._refresh_primary_key_choices()
        self._refresh_qr_scan_preview()

    def _refresh_qr_scan_preview(self):
        if self._loading or not hasattr(self, "qr_scan_text"):
            return
        template = self._current()
        renderer = LabelRenderer(template=template)
        payload = renderer.qr_payload(self.sample_row)
        lines = payload.splitlines() if payload else []
        self.qr_scan_text.configure(state="normal")
        self.qr_scan_text.delete("1.0", "end")
        if lines:
            self.qr_scan_text.insert("1.0", payload)
        else:
            self.qr_scan_text.insert("1.0", "（当前没有勾选任何二维码内容）")
        self.qr_scan_text.configure(state="disabled")
        self.lbl_qr_scan_count.configure(
            text=(f"实际扫码将得到 {len(lines)} 行 / "
                  f"{len(payload)} 个字符"
                  if lines else "当前没有二维码内容"))
        self._refresh_qr_payload_stats(renderer, payload)

    def _refresh_qr_payload_stats(self, renderer, payload):
        """实时显示已选字段数、载荷字符/字节数和预计密度等级。"""
        if not hasattr(self, "lbl_qr_payload_stats"):
            return
        stats = qr_payload_stats(payload)
        field_count = len(renderer.qr_field_keys())
        colors = {"normal": "#1F7A1F", "high": "#B45309",
                  "too_high": "#C00000"}
        text = (f"已选字段 {field_count} 个 · 载荷 {stats['chars']} 字符 / "
                f"{stats['bytes']} 字节 · 预计密度：{stats['level_text']}"
                f"（软阈值 {stats['warn_threshold']} / "
                f"硬阈值 {stats['danger_threshold']} 字节）")
        if stats["danger"]:
            text += "\n已超过硬阈值，203dpi 热敏打印很可能无法解码：" \
                    "建议减少二维码字段或缩短字段内容。"
        elif stats["warn"]:
            text += "\n已超过软阈值，请确认现场扫码效果。" \
                    "如扫不出，可减少字段或缩短内容。"
        self.lbl_qr_payload_stats.configure(
            text=text, foreground=colors[stats["level"]])

    def _on_qr_content_toggle(self, _key=None):
        if self._qr_refreshing:
            return
        self._push_undo()
        self._sync_current()
        template = self._current()
        selected = {key for key, var in self.qr_content_vars.items()
                    if var.get()}
        checked = [desc["key"] for desc in self._content_descriptors()
                   if desc["key"] in selected]
        template["qr"]["content_mode"] = "custom"
        template["qr"]["content_fields"] = checked
        self._replace_current(template)
        self._refresh_qr_content_checks()
        self._set_active_region("qr")
        self._schedule_preview()

    def _qr_content_follow_label(self):
        self._push_undo()
        self._sync_current()
        template = self._current()
        template["qr"]["content_mode"] = "label"
        template["qr"]["content_fields"] = []
        self._replace_current(template)
        self._refresh_qr_content_checks()
        self._set_active_region("qr")
        self._schedule_preview()

    def _qr_content_set_all(self, selected: bool):
        self._push_undo()
        self._sync_current()
        template = self._current()
        keys = [desc["key"] for desc in self._content_descriptors()]
        template["qr"]["content_mode"] = "custom"
        template["qr"]["content_fields"] = keys if selected else []
        self._replace_current(template)
        self._refresh_qr_content_checks()
        self._set_active_region("qr")
        self._schedule_preview()

    def _replace_current(self, template: dict):
        normalized = lt.normalize_template(template, template.get("preset"))
        self.config_data["templates"] = [
            normalized if t["id"] == self.active_id else t
            for t in self.config_data["templates"]]
        self.config_data["active_template_id"] = self.active_id

    def _build_logo_tab(self):
        tab, page, scroll = self._scroll_page("Logo")
        self.logo_tab = tab
        ttk.Label(
            page,
            text="可选插入 JPG、JPEG、PNG 图片。未选择图片时，标签保持当前布局不变。\n"
                 "插入后会自动放到不压文字和二维码的空白处；整块空白放不下时"
                 "按原始比例缩小。",
            foreground="#555555", wraplength=620,
            justify="left").pack(anchor="w", pady=(0, 10))

        self.var_logo_visible = tk.BooleanVar(value=False)
        self.var_logo_path = tk.StringVar()
        self.var_logo_x = tk.StringVar(value="2")
        self.var_logo_y = tk.StringVar(value="1.5")
        self.var_logo_width = tk.StringVar(value="15")
        self.var_logo_height = tk.StringVar(value="10")
        self.var_logo_keep_ratio = tk.BooleanVar(value=True)

        chk = ttk.Checkbutton(
            page, text="在标签上显示 Logo",
            variable=self.var_logo_visible)
        chk.pack(anchor="w", pady=(0, 8))
        self._bind_region(chk, "logo")

        file_bar = ttk.LabelFrame(page, text="图片文件", padding=8)
        file_bar.pack(fill="x", pady=(0, 10))
        ent_path = ttk.Entry(
            file_bar, textvariable=self.var_logo_path,
            state="readonly", width=58)
        ent_path.pack(side="left", fill="x", expand=True)
        attach_tooltip(
            ent_path,
            "当前 Logo 图片的完整路径。图片支持 JPG、JPEG 和 PNG；"
            "只保存路径，不会修改或删除原始图片。")
        self._bind_region(ent_path, "logo")
        ttk.Button(
            file_bar, text="选择图片", command=self._choose_logo
        ).pack(side="left", padx=(6, 3))
        ttk.Button(
            file_bar, text="清除", command=self._clear_logo
        ).pack(side="left")

        self.lbl_logo_file = ttk.Label(
            page, text="未选择图片", foreground="#666666")
        self.lbl_logo_file.pack(anchor="w", pady=(0, 6))

        # Logo 压到文字或二维码保护区时，必须在 Logo 页签直接显示红字，
        # 不能只依赖预览下方的通用“内容放不下”提示。
        self.lbl_logo_warning = ttk.Label(
            page, text="", foreground="#C00000",
            font=ui_theme.FONT_HEADING, wraplength=620, justify="left")
        self.lbl_logo_warning.pack(anchor="w", fill="x", pady=(0, 10))

        position = ttk.LabelFrame(page, text="位置与大小", padding=8)
        position.pack(fill="x", pady=(0, 10))
        fields = [
            ("X 坐标 mm", self.var_logo_x),
            ("Y 坐标 mm", self.var_logo_y),
            ("最大宽度 mm", self.var_logo_width),
            ("最大高度 mm", self.var_logo_height),
        ]
        for index, (label, var) in enumerate(fields):
            row, col = divmod(index, 2)
            ttk.Label(position, text=label).grid(
                row=row, column=col * 2, sticky="w", pady=4)
            spin = ttk.Spinbox(
                position, textvariable=var, from_=0, to=600,
                increment=0.1, width=14)
            spin.grid(row=row, column=col * 2 + 1,
                      sticky="w", padx=(4, 20), pady=4)
            self._bind_region(spin, "logo")
        chk_ratio = ttk.Checkbutton(
            position, text="保持图片原始比例",
            variable=self.var_logo_keep_ratio)
        chk_ratio.grid(row=2, column=0, columnspan=4,
                       sticky="w", pady=(6, 0))
        self._bind_region(chk_ratio, "logo")

        for var in (self.var_logo_visible, self.var_logo_x,
                    self.var_logo_y, self.var_logo_width,
                    self.var_logo_height, self.var_logo_keep_ratio):
            var.trace_add("write", lambda *_: self._schedule_preview())
        self._finish_scroll_page(scroll)

    def _update_logo_file_label(self):
        path = self.var_logo_path.get().strip()
        self.lbl_logo_file.configure(
            text=os.path.basename(path) if path else "未选择图片")

    def _choose_logo(self):
        path = filedialog.askopenfilename(
            title="选择 Logo 图片",
            parent=self,
            filetypes=[
                ("图片文件", "*.jpg *.jpeg *.jpge *.png"),
                ("JPG 图片", "*.jpg *.jpeg *.jpge"),
                ("PNG 图片", "*.png"),
            ])
        if not path:
            return
        if os.path.splitext(path)[1].lower() not in LOGO_EXTENSIONS:
            messagebox.showerror(
                "格式不支持", "Logo 只支持 JPG、JPEG、PNG 图片。", parent=self)
            return
        try:
            with Image.open(path) as image:
                image.verify()
        except Exception as e:
            messagebox.showerror(
                "图片无法读取", f"无法打开该图片：\n{e}", parent=self)
            return
        self.var_logo_path.set(os.path.abspath(path))
        self.var_logo_visible.set(True)
        self._update_logo_file_label()
        self._push_undo("logo")
        self._place_logo_in_blank()
        self._sync_current()
        self._set_active_region("logo")
        self.nb.select(self.logo_tab)
        self._refresh_preview()

    def _place_logo_in_blank(self) -> bool:
        """插入 Logo 后自动放到不压内容的空白处，放不下按比例缩小。"""
        template = self._current()
        logo = dict(template.get("logo") or {})

        def num(var, default):
            try:
                return float(var.get())
            except (TypeError, ValueError):
                return default

        logo.update({
            "visible": True,
            "path": self.var_logo_path.get().strip(),
            "x_mm": num(self.var_logo_x, 2.0),
            "y_mm": num(self.var_logo_y, 1.5),
            "width_mm": num(self.var_logo_width, 15.0),
            "height_mm": num(self.var_logo_height, 10.0),
            "keep_ratio": bool(self.var_logo_keep_ratio.get()),
        })
        template["logo"] = logo
        placement = LabelRenderer(
            template=lt.normalize_template(template, template.get("preset"))
        ).auto_logo_placement(self.sample_row)
        if not placement:
            return False
        self.var_logo_x.set(f"{placement['x_mm']:.2f}")
        self.var_logo_y.set(f"{placement['y_mm']:.2f}")
        self.var_logo_width.set(f"{placement['width_mm']:.2f}")
        self.var_logo_height.set(f"{placement['height_mm']:.2f}")
        return True

    def _clear_logo(self):
        self.var_logo_path.set("")
        self.var_logo_visible.set(False)
        self._update_logo_file_label()
        self._sync_current()
        self._refresh_preview()

    def _build_bind_tab(self):
        tab, page, scroll = self._scroll_page("默认绑定")
        ttk.Label(
            page, text="尺寸匹配后，系统优先选择科室和资产类型都吻合的模板；"
                      "留空表示该尺寸下的通用模板。",
            foreground="#555555", wraplength=620, justify="left").pack(
                anchor="w", pady=(0, 12))
        self.var_bind_dept = tk.StringVar()
        self.var_bind_type = tk.StringVar()
        form = ttk.Frame(page)
        form.pack(fill="x")
        for row, (label, var) in enumerate((
                ("绑定科室", self.var_bind_dept),
                ("绑定资产类型", self.var_bind_type))):
            ttk.Label(form, text=label).grid(row=row, column=0,
                                             sticky="w", pady=5)
            ent = ttk.Entry(form, textvariable=var, width=46)
            ent.grid(row=row, column=1, sticky="w", pady=5)
            self._bind_region(ent, "label")
        ttk.Label(form, text="例：科室填「信息科」，资产类型填「打印机」。",
                  foreground="#666666").grid(row=2, column=1, sticky="w")
        for var in (self.var_bind_dept, self.var_bind_type):
            var.trace_add("write", lambda *_: self._schedule_preview())
        self._finish_scroll_page(scroll)

    # ------------------------------------------------------------ 模板操作
    def _current(self) -> dict:
        return lt.get_template(self.config_data, self.active_id)

    def _refresh_template_list(self):
        names = [t["name"] for t in self.config_data["templates"]]
        self.cb_template.configure(values=names)
        current = self._current()
        self.var_template.set(current["name"])

    def _ensure_available_fields(self, template: dict) -> dict:
        """把当前 Excel 的新列补进模板字段表，默认隐藏但可随时勾选。"""
        existing = {f["key"] for f in template.get("fields") or []}
        for desc in self.available_fields:
            key = desc.get("key")
            if (not key or desc.get("qr_only") or key in ("hospital", "asset_tag")
                    or key in existing):
                continue
            template["fields"].append({
                "key": key,
                "label": desc.get("label") or key,
                "source": desc.get("source") or key,
                "raw_key": desc.get("raw_key") or "",
                "kind": desc.get("kind") or "raw",
                "visible": False,
                "font_mm": 2.2,
                "label_font_mm": 1.5,
                "bold": False,
                "max_lines": 1,
                "indent_mm": 0.0,
            })
            existing.add(key)
        return lt.normalize_template(template, template.get("preset"))

    def _load_template(self, template_id: str):
        self.active_id = template_id
        template = self._ensure_available_fields(self._current())
        self._replace_current(template)
        self._loading = True
        try:
            self.var_template.set(template["name"])
            self.var_name.set(template["name"])
            preset = template.get("preset")
            self.var_preset.set(
                lt.preset_size_label(preset) if preset in lt.PRESETS
                else "自定义")
            sheet = template["sheet"]
            landscape = (sheet["page_width_mm"] >= sheet["page_height_mm"]
                         if sheet["enabled"]
                         else template["width_mm"] >= template["height_mm"])
            self.var_orientation.set("横向" if landscape else "纵向")
            self.var_width.set(str(template["width_mm"]))
            self.var_height.set(str(template["height_mm"]))
            self.var_margin.set(str(template["margin_mm"]))
            self.var_dpi.set(str(template["dpi"]))
            self.var_font_family.set(template["font_family"])
            header = template["header"]
            self.var_header_visible.set(header["visible"])
            renderer = LabelRenderer(template=template)
            hx, hy, ax, ay = renderer.header_anchors_mm()
            self._loading_header = True
            try:
                for region, x, y in (("hospital", hx, hy),
                                     ("asset_tag", ax, ay)):
                    vars_ = self._header_style_vars[region]
                    style = renderer.header_element_style(region)
                    vars_["text"].set(
                        header["hospital_text" if region == "hospital"
                               else "asset_tag_text"])
                    vars_["family"].set(style["family"])
                    vars_["font"].set(str(style["size_mm"]))
                    vars_["color"].set(style["color"])
                    vars_["bold"].set(bool(style["bold"]))
                    vars_["x"].set(f"{x:.2f}")
                    vars_["y"].set(f"{y:.2f}")
                    self._header_xy_dirty[(region, "x")] = False
                    self._header_xy_dirty[(region, "y")] = False
                    self._refresh_header_color_button(region)
                rule_vars = self._header_style_vars.get("rule")
                if rule_vars:
                    rule_x, rule_y, rule_w, rule_h, rule_color = \
                        renderer.header_rule_box_mm()
                    rule_vars["visible"].set(bool(header.get("rule", True)))
                    rule_vars["color"].set(rule_color)
                    rule_vars["thickness"].set(str(round(rule_h, 2)))
                    rule_vars["width"].set(
                        "" if header.get("rule_width_mm") is None
                        else str(round(rule_w, 2)))
                    rule_vars["x"].set(f"{rule_x:.2f}")
                    rule_vars["y"].set(f"{rule_y:.2f}")
                    self._header_xy_dirty[("rule", "x")] = False
                    self._header_xy_dirty[("rule", "y")] = False
                    self._refresh_header_color_button("rule")
                vrule_vars = self._header_style_vars.get("vrule")
                if vrule_vars:
                    v_x, v_y, v_w, v_h, v_color = \
                        renderer.vertical_rule_box_mm()
                    vrule_vars["visible"].set(
                        bool(header.get("vrule", False)))
                    vrule_vars["color"].set(v_color)
                    vrule_vars["thickness"].set(str(round(v_w, 2)))
                    vrule_vars["length"].set(
                        "" if header.get("vrule_length_mm") is None
                        else str(round(v_h, 2)))
                    vrule_vars["x"].set(f"{v_x:.2f}")
                    vrule_vars["y"].set(f"{v_y:.2f}")
                    self._header_xy_dirty[("vrule", "x")] = False
                    self._header_xy_dirty[("vrule", "y")] = False
                    self._refresh_header_color_button("vrule")
            finally:
                self._loading_header = False
            qr = template["qr"]
            self.var_qr_visible.set(qr["visible"])
            self.var_qr_position.set(
                lt.QR_POSITION_LABELS.get(qr["position"], "右下角"))
            self.var_qr_size_mode.set(
                "固定尺寸" if qr["size_mode"] == "fixed" else "自动按内容")
            self.var_qr_size.set(str(qr["size_mm"]))
            self.var_qr_min.set(str(qr["min_mm"]))
            self.var_qr_margin.set(str(qr["margin_mm"]))
            self.var_qr_protect.set(str(qr.get("protect_mm", 1.0)))
            code = template["code"]
            self.var_split_long.set(code["split_long"])
            self.var_code_lines.set(str(code["max_lines"]))
            self.var_code_gap.set(str(code["line_gap_mm"]))
            self.var_sheet_enabled.set(sheet["enabled"])
            self.var_page_w.set(str(sheet["page_width_mm"]))
            self.var_page_h.set(str(sheet["page_height_mm"]))
            self.var_sheet_rows.set(str(sheet["rows"]))
            self.var_sheet_cols.set(str(sheet["cols"]))
            self.var_gap_x.set(str(sheet["gap_x_mm"]))
            self.var_gap_y.set(str(sheet["gap_y_mm"]))
            logo = template.get("logo") or {}
            self.var_logo_visible.set(bool(logo.get("visible")))
            self.var_logo_path.set(str(logo.get("path") or ""))
            self.var_logo_x.set(str(logo.get("x_mm", 2.0)))
            self.var_logo_y.set(str(logo.get("y_mm", 1.5)))
            self.var_logo_width.set(str(logo.get("width_mm", 15.0)))
            self.var_logo_height.set(str(logo.get("height_mm", 10.0)))
            self.var_logo_keep_ratio.set(
                bool(logo.get("keep_ratio", True)))
            self._update_logo_file_label()
            self.var_bind_dept.set(template["bind"]["dept"])
            self.var_bind_type.set(template["bind"]["asset_type"])
            self._fill_field_list(template)
        finally:
            self._loading = False
        self._refresh_qr_content_checks()
        self._schedule_preview()
        self._apply_editor_scale(template)

    def _on_template_selected(self, _evt=None):
        name = self.var_template.get()
        target = next((t for t in self.config_data["templates"]
                       if t["name"] == name), None)
        if target is not None:
            self._load_template(target["id"])
            if _evt is not None:
                self._show_printer_advice(self._current())

    def _sync_current(self):
        """把表单写回当前模板；预览和保存前都调用。"""
        if self._loading:
            return
        template = self._current()

        def num(var, default):
            try:
                return float(var.get())
            except (TypeError, ValueError):
                return default

        template["name"] = self.var_name.get().strip() or template["name"]
        preset = lt.size_key_for_label(self.var_preset.get())
        template["preset"] = preset
        template["width_mm"] = num(self.var_width, template["width_mm"])
        template["height_mm"] = num(self.var_height, template["height_mm"])
        template["margin_mm"] = num(self.var_margin, template["margin_mm"])
        template["dpi"] = int(num(self.var_dpi, template["dpi"]))
        template["font_family"] = self.var_font_family.get()
        header = template["header"]
        header["visible"] = bool(self.var_header_visible.get())
        # 显示文字为空时保留上一份有效文字，避免保存后突然变回默认机构名。
        if self.var_hospital.get().strip():
            header["hospital_text"] = self.var_hospital.get().strip()
        if self.var_asset_tag.get().strip():
            header["asset_tag_text"] = self.var_asset_tag.get().strip()
        dirty = getattr(self, "_header_xy_dirty", {})
        for region in ("hospital", "asset_tag"):
            vars_ = getattr(self, "_header_style_vars", {}).get(region)
            if not vars_:
                continue
            header[f"{region}_font_mm"] = num(
                vars_["font"],
                float(header.get(f"{region}_font_mm") or header["font_mm"]))
            family = vars_["family"].get()
            if family in lt.FONT_FILES:
                header[f"{region}_font_family"] = family
            header[f"{region}_color"] = self._color_or_default(
                vars_["color"].get(),
                header.get(f"{region}_color") or "#000000")
            header[f"{region}_bold"] = bool(vars_["bold"].get())
            for axis, key in (("x", f"{region}_x_mm"),
                              ("y", f"{region}_y_mm")):
                if not dirty.get((region, axis)):
                    continue
                try:
                    header[key] = float(vars_[axis].get())
                except (TypeError, ValueError):
                    continue
        rule_vars = getattr(self, "_header_style_vars", {}).get("rule")
        if rule_vars:
            header["rule"] = bool(rule_vars["visible"].get())
            header["rule_color"] = self._color_or_default(
                rule_vars["color"].get(),
                header.get("rule_color") or "#000000")
            header["rule_thickness_mm"] = num(
                rule_vars["thickness"],
                float(header.get("rule_thickness_mm") or 0.18))
            width_text = rule_vars["width"].get().strip()
            if width_text:
                try:
                    header["rule_width_mm"] = max(
                        1.0, min(float(template["width_mm"]),
                                 float(width_text)))
                except (TypeError, ValueError):
                    pass
            else:
                header["rule_width_mm"] = None
            for axis, key in (("x", "rule_x_mm"), ("y", "rule_y_mm")):
                if not dirty.get(("rule", axis)):
                    continue
                try:
                    header[key] = float(rule_vars[axis].get())
                except (TypeError, ValueError):
                    continue
        vrule_vars = getattr(self, "_header_style_vars", {}).get("vrule")
        if vrule_vars:
            header["vrule"] = bool(vrule_vars["visible"].get())
            header["vrule_color"] = self._color_or_default(
                vrule_vars["color"].get(),
                header.get("vrule_color") or "#000000")
            header["vrule_thickness_mm"] = num(
                vrule_vars["thickness"],
                float(header.get("vrule_thickness_mm") or 0.18))
            length_text = vrule_vars["length"].get().strip()
            if length_text:
                try:
                    header["vrule_length_mm"] = max(
                        1.0, min(float(template["height_mm"]),
                                 float(length_text)))
                except (TypeError, ValueError):
                    pass
            else:
                header["vrule_length_mm"] = None
            for axis, key in (("x", "vrule_x_mm"), ("y", "vrule_y_mm")):
                if not dirty.get(("vrule", axis)):
                    continue
                try:
                    header[key] = float(vrule_vars[axis].get())
                except (TypeError, ValueError):
                    continue
        qr_position = next(
            (k for k, v in lt.QR_POSITION_LABELS.items()
             if v == self.var_qr_position.get()), "bottom_right")
        template["qr"].update({
            "visible": bool(self.var_qr_visible.get()),
            "position": qr_position,
            "size_mode": ("fixed" if self.var_qr_size_mode.get() == "固定尺寸"
                          else "auto"),
            "size_mm": num(self.var_qr_size, template["qr"]["size_mm"]),
            "min_mm": num(self.var_qr_min, template["qr"]["min_mm"]),
            "margin_mm": num(self.var_qr_margin,
                             template["qr"]["margin_mm"]),
            "protect_mm": num(self.var_qr_protect,
                              template["qr"].get("protect_mm", 1.0)),
            "primary_key_field": self._selected_primary_key_field(),
        })
        if qr_position != "custom":
            template["qr"]["x_mm"] = None
            template["qr"]["y_mm"] = None
        template["code"].update({
            "split_long": bool(self.var_split_long.get()),
            "max_lines": int(num(self.var_code_lines,
                                 template["code"]["max_lines"])),
            "line_gap_mm": num(self.var_code_gap,
                               template["code"]["line_gap_mm"]),
        })
        template["sheet"].update({
            "enabled": bool(self.var_sheet_enabled.get()),
            "page_width_mm": num(self.var_page_w,
                                 template["sheet"]["page_width_mm"]),
            "page_height_mm": num(self.var_page_h,
                                  template["sheet"]["page_height_mm"]),
            "rows": int(num(self.var_sheet_rows,
                            template["sheet"]["rows"])),
            "cols": int(num(self.var_sheet_cols,
                            template["sheet"]["cols"])),
            "gap_x_mm": num(self.var_gap_x,
                            template["sheet"]["gap_x_mm"]),
            "gap_y_mm": num(self.var_gap_y,
                            template["sheet"]["gap_y_mm"]),
        })
        template["bind"] = {
            "dept": self.var_bind_dept.get().strip(),
            "asset_type": self.var_bind_type.get().strip(),
        }
        logo_path = self.var_logo_path.get().strip()
        template["logo"] = {
            "visible": bool(self.var_logo_visible.get()) and bool(logo_path),
            "path": logo_path,
            "x_mm": num(self.var_logo_x, 2.0),
            "y_mm": num(self.var_logo_y, 1.5),
            "width_mm": num(self.var_logo_width, 15.0),
            "height_mm": num(self.var_logo_height, 10.0),
            "keep_ratio": bool(self.var_logo_keep_ratio.get()),
        }
        normalized = lt.normalize_template(template, preset)
        for index, item in enumerate(self.config_data["templates"]):
            if item["id"] == self.active_id:
                self.config_data["templates"][index] = normalized
                break
        self.config_data["active_template_id"] = self.active_id

    def _on_preset_changed(self, _evt=None):
        self._push_undo("preset")
        key = lt.size_key_for_label(self.var_preset.get())
        if key not in lt.PRESETS:
            if _evt is not None:
                self._sync_current()
                self._show_printer_advice(self._current())
            return
        preset = lt.PRESETS[key]
        self.var_width.set(str(preset["width_mm"]))
        self.var_height.set(str(preset["height_mm"]))
        sheet = preset["sheet"]
        landscape = (sheet["page_width_mm"] >= sheet["page_height_mm"]
                     if sheet["enabled"]
                     else preset["width_mm"] >= preset["height_mm"])
        self.var_orientation.set("横向" if landscape else "纵向")
        self.var_sheet_enabled.set(sheet["enabled"])
        self.var_page_w.set(str(sheet["page_width_mm"]))
        self.var_page_h.set(str(sheet["page_height_mm"]))
        self.var_sheet_rows.set(str(sheet["rows"]))
        self.var_sheet_cols.set(str(sheet["cols"]))
        self.var_gap_x.set(str(sheet["gap_x_mm"]))
        self.var_gap_y.set(str(sheet["gap_y_mm"]))
        self._auto_layout_current(
            f"已按 {preset['name']} 自动生成初版布局",
            record_undo=False)
        self._apply_editor_scale(self._current())
        if _evt is not None:
            self._sync_current()
            self._show_printer_advice(self._current())

    @staticmethod
    def _multicell_shape(label_w: float, label_h: float,
                         page_w: float, page_h: float,
                         gap_x: float, gap_y: float) -> tuple:
        cols = int((page_w + gap_x + 1e-9) // (label_w + gap_x))
        rows = int((page_h + gap_y + 1e-9) // (label_h + gap_y))
        return max(1, min(20, rows)), max(1, min(20, cols))

    def _on_orientation_changed(self, _evt=None):
        if self._loading:
            return

        def number(var, default):
            try:
                return float(var.get())
            except (TypeError, ValueError):
                return default

        sheet_enabled = bool(self.var_sheet_enabled.get())
        width = number(self.var_width, 60.0)
        height = number(self.var_height, 40.0)
        page_w = number(self.var_page_w, width)
        page_h = number(self.var_page_h, height)
        current_landscape = (page_w >= page_h if sheet_enabled
                             else width >= height)
        wanted_landscape = self.var_orientation.get() == "横向"
        if wanted_landscape == current_landscape:
            return

        self._push_undo("orientation")
        self.var_width.set(str(height))
        self.var_height.set(str(width))
        if sheet_enabled:
            gap_x = number(self.var_gap_x, 0.0)
            gap_y = number(self.var_gap_y, 0.0)
            self.var_page_w.set(str(page_h))
            self.var_page_h.set(str(page_w))
            rows, cols = self._multicell_shape(
                height, width, page_h, page_w, gap_x, gap_y)
            self.var_sheet_rows.set(str(rows))
            self.var_sheet_cols.set(str(cols))
        self.var_preset.set("自定义")
        self._sync_current()
        self._auto_layout_current(
            f"纸张已切换为{self.var_orientation.get()}并重新排版",
            record_undo=False)
        self._apply_editor_scale(self._current())
        if _evt is not None:
            self._show_printer_advice(self._current())

    @staticmethod
    def _is_large_template(template: dict) -> bool:
        sheet = template.get("sheet") or {}
        return (bool(sheet.get("enabled"))
                or float(template.get("width_mm") or 0) >= 99.5
                or float(template.get("height_mm") or 0) >= 59.5)

    def _schedule_editor_scale_update(self):
        if self._loading:
            return
        if self._editor_mode_after:
            try:
                self.after_cancel(self._editor_mode_after)
            except tk.TclError:
                pass
        self._editor_mode_after = self.after(
            180, self._update_editor_scale_from_form)

    def _update_editor_scale_from_form(self):
        self._editor_mode_after = None

        def number(var, default):
            try:
                return float(var.get())
            except (TypeError, ValueError):
                return default

        self._apply_editor_scale({
            "width_mm": number(self.var_width, 60.0),
            "height_mm": number(self.var_height, 40.0),
            "sheet": {"enabled": bool(self.var_sheet_enabled.get())},
        })

    def _apply_editor_scale(self, template: dict):
        large = self._is_large_template(template)
        if large == self._large_editor_mode:
            return
        self._large_editor_mode = large
        self._preview_zoom = 1.0
        self._pending_zoom_anchor = None
        self._pending_focus_center = None
        self.var_preview_zoom.set(self._format_preview_zoom(1.0))
        if large:
            screen_w = self.winfo_screenwidth()
            screen_h = self.winfo_screenheight()
            width = max(900, min(1700, screen_w - 40))
            height = max(700, min(1000, screen_h - 80))
            self.geometry(
                f"{width}x{height}+{max(0, (screen_w - width) // 2)}"
                f"+{max(0, (screen_h - height) // 2)}")
            self.minsize(1100, 720)
            self.title("标签尺寸与模板配置 · 大纸张编辑预览")
            self.preview_frame.grid_configure(
                row=1, column=0, sticky="nsew", padx=(0, 12))
            self.nb.grid_configure(
                row=1, column=1, sticky="nsew", padx=(0, 0))
            self.body.columnconfigure(0, weight=5, minsize=700)
            self.body.columnconfigure(1, weight=4, minsize=570)
            self.preview_canvas.configure(width=820, height=660)
            self.lbl_preview.configure(wraplength=800)
            self.lbl_layout_warning.configure(wraplength=800)
        else:
            self.geometry("1080x760")
            self.minsize(920, 680)
            self.title("标签尺寸与模板配置")
            self.preview_frame.grid_configure(
                row=1, column=1, sticky="nsew", padx=(0, 0))
            self.nb.grid_configure(
                row=1, column=0, sticky="nsew", padx=(0, 10))
            self.body.columnconfigure(0, weight=3, minsize=0)
            self.body.columnconfigure(1, weight=2, minsize=0)
            self.preview_canvas.configure(width=360, height=470)
            self.lbl_preview.configure(wraplength=350)
            self.lbl_layout_warning.configure(wraplength=350)
        self.after_idle(self._refresh_preview)

    def _show_printer_advice(self, template: dict):
        title, body = lt.format_printer_advice(template)
        messagebox.showinfo(title, body, parent=self)

    def _duplicate(self):
        self._sync_current()
        self._push_undo()
        new = lt.duplicate_template(self.config_data, self.active_id)
        self.config_data["templates"].append(new)
        self.active_id = new["id"]
        self.config_data["active_template_id"] = new["id"]
        self._refresh_template_list()
        self._load_template(new["id"])

    def _delete(self):
        if len(self.config_data["templates"]) <= 1:
            messagebox.showinfo("不能删除", "至少保留一套模板。", parent=self)
            return
        if not messagebox.askyesno("删除模板", "确定删除当前模板？", parent=self):
            return
        self._push_undo()
        self.config_data["templates"] = [
            t for t in self.config_data["templates"] if t["id"] != self.active_id]
        self.active_id = self.config_data["templates"][0]["id"]
        self.config_data["active_template_id"] = self.active_id
        self._refresh_template_list()
        self._load_template(self.active_id)

    # ------------------------------------------------------------ 字段操作
    def _fill_field_list(self, template):
        self.field_list.delete(0, "end")
        for field in template["fields"]:
            mark = "✓" if field["visible"] else "×"
            self.field_list.insert(
                "end", f"{mark}  {field['label']}  {field['font_mm']}mm")
        if template["fields"]:
            self._field_index = min(self._field_index,
                                    len(template["fields"]) - 1)
            self.field_list.selection_set(self._field_index)
            self._load_field(self._field_index)

    def _on_field_selected(self, _evt=None):
        sel = self.field_list.curselection()
        if sel:
            self._field_index = sel[0]
            self._load_field(self._field_index)

    def _load_field(self, index: int):
        self._loading_field = True
        if self._field_update_after:
            try:
                self.after_cancel(self._field_update_after)
            except tk.TclError:
                pass
            self._field_update_after = None
        field = self._current()["fields"][index]
        try:
            for canvas in self._field_style_canvases.values():
                canvas.yview_moveto(0)
            self._set_active_region(field["key"])
            self.var_field_visible.set(field["visible"])
            self.var_field_label.set(field["label"])
            manual_content = field.get("content_mode") == "manual"
            self.var_field_manual_content.set(manual_content)
            self._set_field_content_text(
                str(field.get("content_text") or "")
                if manual_content else self._source_sample_field_text(field))
            self._set_field_content_controls()
            defaults = self._field_box_defaults(field)
            for role in ("label", "value"):
                box_cfg = field.get(f"{role}_box") or {}
                fallback = defaults.get(role) or {}
                vars_ = self._field_style_vars[role]
                x_mm = box_cfg.get("x_mm")
                y_mm = box_cfg.get("y_mm")
                if x_mm is None:
                    x_mm = fallback.get("x_mm", 0.0)
                if y_mm is None:
                    y_mm = fallback.get("y_mm", 0.0)
                vars_["x"].set(str(round(float(x_mm), 2)))
                vars_["y"].set(str(round(float(y_mm), 2)))
                vars_["width"].set(
                    "" if box_cfg.get("width_mm") in (None, "")
                    else str(round(float(box_cfg["width_mm"]), 2)))
                vars_["font"].set(str(box_cfg.get("font_mm", fallback.get(
                    "font_mm", 2.0))))
                vars_["family"].set(box_cfg.get(
                    "font_family", fallback.get("font_family", "黑体")))
                vars_["color"].set(box_cfg.get(
                    "color", fallback.get("color", "#000000")))
                vars_["bold"].set(bool(box_cfg.get(
                    "bold", fallback.get("bold", False))))
            self.var_field_lines.set(str(
                (field.get("value_box") or {}).get(
                    "max_lines", field.get("max_lines", 1))))
            self.var_field_line_height.set(str(
                (field.get("value_box") or {}).get(
                    "line_height_mm", 0.0)))
            self.var_field_indent.set(str(field["indent_mm"]))
        finally:
            self._loading_field = False

    def _sync_active_field_position_controls(self):
        """拖动/微调/对齐后把当前字段的 X/Y 输入框同步为模板真实坐标。

        预览里直接拖动只改模板坐标，如果不同步输入框，保存时旧的
        ``_flush_pending_field_edit`` 会把拖动前的坐标写回去，导致刚排好
        的页面保存后突然重叠。
        """
        fields = self._current().get("fields") or []
        if not 0 <= self._field_index < len(fields):
            return
        field = fields[self._field_index]
        style_vars = getattr(self, "_field_style_vars", None) or {}
        self._loading_field = True
        try:
            for role in ("label", "value"):
                vars_ = style_vars.get(role)
                if not vars_:
                    continue
                box_cfg = field.get(f"{role}_box") or {}
                x_mm = box_cfg.get("x_mm")
                y_mm = box_cfg.get("y_mm")
                if x_mm is not None:
                    vars_["x"].set(str(round(float(x_mm), 2)))
                if y_mm is not None:
                    vars_["y"].set(str(round(float(y_mm), 2)))
        finally:
            self._loading_field = False

    def _field_box_defaults(self, field: dict) -> dict:
        """流式布局下计算表头/内容的初始自由坐标。"""
        template = self._current()
        renderer = LabelRenderer(template=template)
        try:
            boxes = renderer.component_boxes(self.sample_row)
        except Exception:
            boxes = {}
        out = {}
        for role in ("label", "value"):
            box = boxes.get(f"{role}:{field['key']}")
            if not box:
                continue
            x_mm = box[0] / renderer.dpi * 25.4
            y_mm = box[1] / renderer.dpi * 25.4
            box_cfg = field.get(f"{role}_box") or {}
            out[role] = {
                "x_mm": x_mm,
                "y_mm": y_mm,
                "width_mm": max(2.0, (box[2] - box[0]) / renderer.dpi * 25.4),
                "font_mm": float(box_cfg.get("font_mm")
                                 or (field.get("label_font_mm")
                                     if role == "label"
                                     else field.get("font_mm")) or 2.0),
                "font_family": box_cfg.get("font_family")
                or template.get("font_family", "黑体"),
                "color": box_cfg.get("color") or "#000000",
                "bold": bool(box_cfg.get("bold")),
            }
        return out

    def _schedule_live_field_update(self, *_args):
        if self._loading or self._loading_field:
            return
        if self._field_update_after:
            try:
                self.after_cancel(self._field_update_after)
            except tk.TclError:
                pass
        self._field_update_after = self.after(
            120, self._apply_live_field)

    def _apply_live_field(self):
        self._field_update_after = None
        try:
            self._apply_field(silent=True)
        except (TypeError, ValueError, KeyError, tk.TclError):
            # 用户正在输入不完整的数字或颜色时保留当前预览，下一次修改再同步。
            pass

    def _update_field_list_item(self, field: dict):
        index = self._field_index
        mark = "✓" if field["visible"] else "×"
        self.field_list.delete(index)
        self.field_list.insert(
            index, f"{mark}  {field['label']}  {field['font_mm']}mm")
        self.field_list.selection_clear(0, "end")
        self.field_list.selection_set(index)

    def _apply_field(self, silent=False):
        self._sync_current()
        template = self._current()
        field = template["fields"][self._field_index]
        self._push_undo(f"field:{field['key']}")
        was_visible = bool(field.get("visible"))

        def num(var, default):
            try:
                return float(var.get())
            except (TypeError, ValueError):
                return default

        field["visible"] = bool(self.var_field_visible.get())
        field["label"] = self.var_field_label.get().strip() or field["label"]
        field["content_mode"] = (
            "manual" if self.var_field_manual_content.get() else "source")
        field["content_text"] = (
            self._get_field_content_text()
            if field["content_mode"] == "manual" else "")
        configured_lines = int(num(
            self.var_field_lines,
            field["value_box"].get("max_lines", 1)))
        if field["content_mode"] == "manual":
            configured_lines = max(
                configured_lines,
                min(10, manual_line_count(field["content_text"])))
            if self.var_field_lines.get() != str(configured_lines):
                self.var_field_lines.set(str(configured_lines))
        for role in ("label", "value"):
            v = self._field_style_vars[role]
            box = field.setdefault(f"{role}_box", {})
            box["x_mm"] = num(v["x"], box.get("x_mm") or 0.0)
            box["y_mm"] = num(v["y"], box.get("y_mm") or 0.0)
            width = v["width"].get().strip()
            box["width_mm"] = (num(v["width"], 20.0)
                               if width else None)
            box["font_mm"] = num(v["font"], box.get("font_mm") or 2.0)
            box["font_family"] = v["family"].get()
            # 颜色没输全时保留原颜色，避免输入过程中被整表提交刷成黑色。
            box["color"] = self._color_or_default(
                v["color"].get(), box.get("color") or "#000000")
            box["bold"] = bool(v["bold"].get())
        field["value_box"]["max_lines"] = configured_lines
        field["value_box"]["line_height_mm"] = max(
            0.0, num(self.var_field_line_height,
                     field["value_box"].get("line_height_mm", 0.0)))
        field["font_mm"] = field["value_box"]["font_mm"]
        field["bold"] = field["value_box"]["bold"]
        field["max_lines"] = field["value_box"]["max_lines"]
        field["label_font_mm"] = field["label_box"]["font_mm"]
        field["indent_mm"] = num(self.var_field_indent, field["indent_mm"])
        template["free_layout"] = True
        renderer = LabelRenderer(template=template)
        component_boxes = renderer.component_boxes(self.sample_row)
        margin = float(template["margin_mm"])
        safe_w = float(template["width_mm"]) - 2 * margin
        for role in ("label", "value"):
            box = field[f"{role}_box"]
            pixels = component_boxes.get(f"{role}:{field['key']}")
            width = ((pixels[2] - pixels[0]) / renderer.dpi * 25.4
                     if pixels else 1.0)
            height = ((pixels[3] - pixels[1]) / renderer.dpi * 25.4
                      if pixels else 1.0)
            if role == "value" and box.get("width_mm") is not None:
                box["width_mm"] = min(float(box["width_mm"]), safe_w)
            max_x = float(template["width_mm"]) - margin - width
            max_y = float(template["height_mm"]) - margin - height
            box["x_mm"] = min(max(float(box["x_mm"]), margin),
                              max(margin, max_x))
            box["y_mm"] = min(max(float(box["y_mm"]), margin),
                              max(margin, max_y))
        self.config_data["templates"] = [
            lt.normalize_template(template) if t["id"] == template["id"] else t
            for t in self.config_data["templates"]]
        if silent:
            self._update_field_list_item(self._current()["fields"][
                self._field_index])
        else:
            self._fill_field_list(self._current())
        self._refresh_qr_content_checks()
        if was_visible != bool(field["visible"]):
            self._auto_layout_current(
                "标签显示字段已变化，系统已自动生成初版布局",
                record_undo=False)
        else:
            self._schedule_preview()

    def _move_field(self, delta):
        self._push_undo(f"move:{delta}")
        self._sync_current()
        template = self._current()
        target = self._field_index + delta
        if not 0 <= target < len(template["fields"]):
            return
        fields = template["fields"]
        fields[self._field_index], fields[target] = fields[target], fields[self._field_index]
        self._field_index = target
        self.config_data["templates"] = [
            lt.normalize_template(template) if t["id"] == template["id"] else t
            for t in self.config_data["templates"]]
        self._fill_field_list(self._current())
        self._refresh_qr_content_checks()
        self._schedule_preview()

    # ------------------------------------------------------------ 预览与保存
    def _schedule_preview(self):
        if self._loading:
            return
        if self._preview_after:
            try:
                self.after_cancel(self._preview_after)
            except tk.TclError:
                pass
        self._preview_after = self.after(180, self._refresh_preview)

    def _refresh_preview(self):
        # 直接刷新时撤销仍在排队的防抖刷新，避免重复渲染或销毁后残留回调。
        pending = self._preview_after
        self._preview_after = None
        if pending:
            try:
                self.after_cancel(pending)
            except tk.TclError:
                pass
        self._sync_current()
        template = self._current()
        try:
            renderer = LabelRenderer(template=template)
            if template["sheet"]["enabled"]:
                image = renderer.render_sheet([self.sample_row])
            else:
                image = renderer.render(self.sample_row)
            box_w = max(100, self.preview_canvas.winfo_width() - 16)
            box_h = max(100, self.preview_canvas.winfo_height() - 16)
            fit_scale = min(box_w / image.width, box_h / image.height)
            scale = fit_scale * self._preview_zoom
            self._preview_scale = scale
            show = image.resize(
                (max(1, int(image.width * scale)),
                 max(1, int(image.height * scale))),
                Image.LANCZOS)
            self._preview_image_size = (show.width, show.height)
            page = template["sheet"]
            boxes = renderer.element_boxes(
                self.sample_row, include_sheet=bool(page["enabled"]))
            active = (self._active_region
                      if self._active_region in boxes else None)
            self._active_region = active or "none"

            # 用低透明度填充和清晰边框标出当前元素，文字/二维码仍可辨认。
            rgba = show.convert("RGBA")
            overlay = Image.new("RGBA", rgba.size, (0, 0, 0, 0))
            draw = ImageDraw.Draw(overlay)
            sx = rgba.width / image.width
            sy = rgba.height / image.height
            self._preview_region_boxes = {}
            for key, box in boxes.items():
                self._preview_region_boxes[key] = (
                    int(round(box[0] * sx)), int(round(box[1] * sy)),
                    int(round(box[2] * sx)), int(round(box[3] * sy)))
            selected = [key for key in self._selected_components
                        if key in self._preview_region_boxes]
            if not selected and active:
                selected = [active]
            for key in selected:
                box_key = ("qr_protected"
                           if key == "qr" and "qr_protected"
                           in self._preview_region_boxes else key)
                box = self._preview_region_boxes[box_key]
                is_active = key == active
                alpha = (10 if key in ("label", "page")
                         else 32 if is_active else 22)
                draw.rounded_rectangle(
                    box, radius=4, fill=(255, 193, 7, alpha),
                    outline=(245, 124, 0,
                             255 if is_active else 190),
                    width=3 if is_active else 2)
            show = Image.alpha_composite(rgba, overlay).convert("RGB")
            self._preview_photo = ImageTk.PhotoImage(show)
            self.preview_canvas.delete("all")
            viewport_w = self.preview_canvas.winfo_width()
            viewport_h = self.preview_canvas.winfo_height()
            pending = self._pending_zoom_anchor
            focus_center = self._pending_focus_center
            if pending and (show.width > viewport_w or show.height > viewport_h):
                anchor_x, anchor_y, content_x, content_y = pending
                x = int(round(anchor_x - content_x * scale))
                y = int(round(anchor_y - content_y * scale))
            else:
                x = (viewport_w - show.width) // 2
                y = (viewport_h - show.height) // 2
            self._pending_zoom_anchor = None
            self._pending_focus_center = None
            self._preview_origin = (x, y)
            left = min(0, x)
            top = min(0, y)
            right = max(viewport_w, x + show.width)
            bottom = max(viewport_h, y + show.height)
            self.preview_canvas.configure(
                scrollregion=(left, top, right, bottom))
            self.preview_canvas.create_image(x, y, anchor="nw",
                                             image=self._preview_photo)
            if focus_center:
                self.after_idle(
                    lambda center=focus_center:
                    self._center_preview_canvas(*center))
            note = (f"{template['width_mm']:.1f}×{template['height_mm']:.1f}mm"
                    f" · {template['dpi']}dpi")
            self.var_preview_zoom.set(
                self._format_preview_zoom(self._preview_zoom))
            if page["enabled"]:
                note += (f" · 纸张 {page['page_width_mm']:.0f}×"
                         f"{page['page_height_mm']:.0f}mm"
                         f" · {page['cols']}×{page['rows']} 联")
            if self._auto_layout_note:
                note += f" · {self._auto_layout_note}"
            if not selected:
                note += " · 未选中元素"
            elif len(selected) > 1:
                note += f" · 已框选 {len(selected)} 个元素"
            else:
                note += f" · 当前遮罩：{self._region_display_name(active)}"
            self.lbl_preview.configure(text=note)
            issues = renderer.layout_audit(self.sample_row)
            self._update_logo_warning(template, issues)
            logo_issues = [item for item in issues
                           if str(item[0]).startswith("Logo")]
            other_issues = [item for item in issues
                            if not str(item[0]).startswith("Logo")]
            if logo_issues:
                shown = "；".join(
                    problem_text(item, template) for item in logo_issues[:3])
                if len(logo_issues) > 3:
                    shown += f"；另有 {len(logo_issues) - 3} 项"
                text = "警告：Logo 正在遮挡标签内容，打印前必须挪开：" + shown
                if other_issues:
                    text += f"；另有 {len(other_issues)} 项版面问题"
                self.lbl_layout_warning.configure(text=text)
            elif other_issues:
                warnings = list(dict.fromkeys(
                    str(item[0]) for item in other_issues if item))
                shown = "；".join(warnings[:4])
                if len(warnings) > 4:
                    shown += f"；另有 {len(warnings) - 4} 项"
                suggested = self._suggest_larger_size(
                    template, self.sample_row)
                if suggested:
                    shown += f"；建议改用 {suggested} 或更大尺寸"
                else:
                    shown += "；建议减少显示字段或改用自定义大尺寸"
                self.lbl_layout_warning.configure(
                    text="警告：当前内容放不下，可以继续手动调整：" + shown)
            else:
                self.lbl_layout_warning.configure(text="")
            self._sync_multi_controls()
            self._refresh_qr_scan_preview()
        except Exception as e:
            self.preview_canvas.delete("all")
            self.lbl_layout_warning.configure(text=f"预览失败：{e}")
            if getattr(self, "lbl_logo_warning", None) is not None:
                self.lbl_logo_warning.configure(text="")
            self.preview_canvas.create_text(16, 16, anchor="nw",
                                            text=f"预览失败：{e}",
                                            fill="#b00020", width=320)

    def _update_logo_warning(self, template: dict, issues: list):
        """Logo 页签的红字提示：直接写出被遮住的字段，便于马上整改。"""
        label = getattr(self, "lbl_logo_warning", None)
        if label is None:
            return
        logo_issues = [item for item in issues
                       if item and str(item[0]).startswith("Logo")]
        if not logo_issues:
            label.configure(text="")
            return
        shown = "；".join(
            problem_text(item, template) for item in logo_issues[:3])
        if len(logo_issues) > 3:
            shown += f"；另有 {len(logo_issues) - 3} 项"
        label.configure(text=shown)

    def _flush_pending_field_edit(self):
        pending_field = bool(getattr(self, "_field_update_after", None))
        if pending_field:
            try:
                self.after_cancel(self._field_update_after)
            except tk.TclError:
                pass
            self._field_update_after = None
        if getattr(self, "_header_update_after", None):
            try:
                self.after_cancel(self._header_update_after)
            except tk.TclError:
                pass
            self._header_update_after = None
            try:
                self._apply_header_style()
            except (TypeError, ValueError, KeyError, tk.TclError):
                pass
        # 只有确实存在尚未落盘的字段编辑时才回写。拖动/对齐已经直接改写
        # 模板坐标，无条件 _apply_field 会拿输入框里过期的 X/Y 覆盖回来。
        if pending_field and self._current().get("fields"):
            self._apply_field(silent=True)

    def _config_signature(self) -> str:
        return json.dumps(
            self.config_data, ensure_ascii=False, sort_keys=True)

    def _has_unsaved_changes(self) -> bool:
        self._flush_pending_field_edit()
        return self._config_signature() != self._saved_snapshot

    def _save(self):
        self._flush_pending_field_edit()
        self._sync_current()
        template = self._current()
        primary_field = self._selected_primary_key_field()
        if primary_field:
            audit = self._primary_key_audit(primary_field)
            if not audit["ok"]:
                records = LabelRenderer.primary_key_problem_records(audit)

                def export_problem_rows():
                    if not self.source_path \
                            or not os.path.isfile(self.source_path):
                        return {"error": "当前没有可导出的源表格文件"}
                    if self.header_row < 1:
                        return {"error": "缺少表头行信息，无法导出问题数据"}
                    target = ic.unapproved_export_path(
                        self.source_path, suffix="问题数据")
                    return ic.export_problem_rows_with_analysis_workbook(
                        target, self.source_path, self.sheet_name,
                        self.header_row, records)

                choice = show_primary_key_problem_dialog(
                    self, LabelRenderer.primary_key_audit_message(audit),
                    export_problem_rows)
                if choice != "continue":
                    return
        template["revision"] = int(template.get("revision") or 1) + 1
        template["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self.config_data["templates"] = [
            template if t["id"] == template["id"] else t
            for t in self.config_data["templates"]]
        self.config_data["active_template_id"] = template["id"]
        errors = lt.validate_config(self.config_data)
        if errors:
            messagebox.showerror("模板配置有误", "\n".join(errors), parent=self)
            return
        self.result_config = lt.normalize_config(self.config_data)
        self.destroy()

    def _cancel(self):
        if self._has_unsaved_changes():
            choice = messagebox.askyesnocancel(
                "模板尚未保存",
                "当前模板有未保存的修改。\n\n"
                "如果直接关闭，主界面标签预览、二维码内容和打印仍会使用"
                "原始模板数据。\n\n是否保存模板？",
                parent=self)
            if choice is None:
                return
            if choice:
                self._save()
                return
        self.result_config = None
        self.destroy()
