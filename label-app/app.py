# -*- coding: utf-8 -*-
"""资产标签打印工具 —— 60×40mm 固定资产标签，分批盘点用。

用法：双击「启动标签打印工具.bat」，或在命令行 python app.py

流程：选择 Excel → 自动识别表头 → 左侧列表 → 右侧预览 → 打印选中 / 打印全部

筛选栏由 filter-config.json 驱动：Excel 表头 → 字段候选池 → 后台配置启用 →
动态渲染 input/select/multi_select/date_range 控件 → 数据过滤 → 列表/预览/打印。
旧版 7 个固定筛选作为默认配置保留，换表不会丢能力。

打印按「合格子集」执行：先按当前全量审核结果跳过有问题的标签，只打印合格标签，
并明确告知请求/跳过/实际打印张数。单张二维码无法完整解码时只跳过该张并写入
未审核副本；全部标签的二维码都失败时才整批停止。

依赖 label-kit（同项目上层的 label-kit 目录），版式规则见 label-kit/DESIGN.md。
"""
import copy
import hashlib
import os
import re
import sys
import json
import subprocess
import threading
import queue
import traceback
from dataclasses import dataclass, replace
from functools import lru_cache
from html.parser import HTMLParser
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, font as tkfont

HERE = os.path.dirname(os.path.abspath(__file__))
KIT = os.path.join(os.path.dirname(HERE), "label-kit")

# 打包成 exe 后（PyInstaller）：__file__ 在临时解包目录里，源码位置不可用。
# 依赖已经随包打进 exe 内部，label-kit 目录只是「源码方式运行」时才需要。
FROZEN = getattr(sys, "frozen", False)
if not FROZEN:
    sys.path.insert(0, KIT)

from PIL import Image, ImageDraw, ImageFont, ImageTk              # noqa: E402
from label_renderer import (LabelRenderer, read_any_sheet,         # noqa: E402
                           verify, DEFAULT_FONT)
from zpl_printer import (print_labels, list_printers, DEFAULT_PRINTER,  # noqa: E402
                         printer_dpi_info)
from pdf_writer import write_label_pdf                              # noqa: E402
import pinyin as py                                                  # noqa: E402
import frozen_tree as ft                                             # noqa: E402
import label_template as lt                                          # noqa: E402
from template_dialog import LabelTemplateDialog                      # noqa: E402
from primary_key_dialog import show_primary_key_problem_dialog       # noqa: E402
from label_audit import audit_rows as audit_label_layouts              # noqa: E402
from label_audit import has_logo_conflict, problem_text             # noqa: E402
from layout_audit_dialog import LayoutAuditDialog                    # noqa: E402
from ui_tooltip import attach_interactive_tooltips, attach_tooltip   # noqa: E402
import ui_theme                                                      # noqa: E402
import ui_controls                                                   # noqa: E402

from filter_config import (ensure_config, save_config, default_config,  # noqa: E402
                           sorted_fields, default_state, reconcile_state,
                           apply_saved_defaults, candidate_columns,
                           candidate_field_for, find_field,
                           normalize_field, validate_field, CONTROL_TYPES,
                           OPTION_MODES, control_label, control_value,
                           option_mode_label, option_mode_value,
                           parse_position, position_to_order, visible_positions,
                           header_raw_keys, is_imported_field,
                           imported_field_changes, table_visible_fields,
                           table_column_id)
from atomic_io import atomic_write_json                           # noqa: E402
import filter_engine as fe                                           # noqa: E402
import filter_layout as fl                                           # noqa: E402
import import_check as ic                                            # noqa: E402
from import_dialog import ImportCheckDialog                          # noqa: E402

# 配置文件落在可写的地方：源码运行时在程序目录，装成 exe 后放 %APPDATA%
# （否则装在 Program Files 里普通用户没权限写，保存打印机设置会静默失败）
if FROZEN:
    CFG_DIR = os.path.join(os.environ.get("APPDATA")
                           or os.path.expanduser("~"), "AssetLabel")
else:
    CFG_DIR = HERE
try:
    os.makedirs(CFG_DIR, exist_ok=True)
except OSError:
    CFG_DIR = HERE
CONFIG_PATH = os.path.join(CFG_DIR, "config.json")
SESSION_PATH = os.path.join(CFG_DIR, "session.json")
FILTER_CONFIG_PATH = os.path.join(CFG_DIR, "filter-config.json")
TEMPLATE_CONFIG_PATH = os.path.join(CFG_DIR, "label-templates.json")
LABEL_OVERRIDE_PATH = os.path.join(CFG_DIR, "label-overrides.json")
APP_ICON_ICO = os.path.join(HERE, "label_icon.ico")   # Windows 多尺寸图标
APP_ICON_PNG = os.path.join(HERE, "label_icon.png")   # 512 透明底，iconphoto 用
PREVIEW_W, PREVIEW_H = 340, 240          # 预览画布；图片按真实比例自适应
PRINT_GAP = 2.0                          # 每张之间的间隔秒数
VERIFY_DPI = 203                         # 打印前二维码预校验使用的低分辨率
QR_UNREADABLE_REASON = "二维码无法完整解码"  # 单张坏码跳过原因（写入副本/日志）
ALL_TEXT = "全部"
PAGE_CHOICES = ("50", "100", "200", "500", "1000")
APP_VERSION = "1.0.7"
APP_HOSPITAL = "上海市黄浦区香山中医医院"
APP_DEPARTMENT = "信息科"
APP_IDENTITY = f"{APP_HOSPITAL} · {APP_DEPARTMENT} · v{APP_VERSION}"
MANUAL_BASENAME = f"资产标签打印工具_使用说明_v{APP_VERSION}"
MANUAL_HTML_NAME = MANUAL_BASENAME + ".html"
MANUAL_PDF_NAME = MANUAL_BASENAME + ".pdf"
DOCS_DIR = (os.path.join(HERE, "docs") if FROZEN
            else os.path.join(os.path.dirname(HERE), "docs"))
MANUAL_HTML_PATH = os.path.join(DOCS_DIR, MANUAL_HTML_NAME)
MANUAL_PDF_PATH = os.path.join(DOCS_DIR, MANUAL_PDF_NAME)
SHORTCUT_HELP = """通用窗口
• F1：打开本帮助窗口；帮助窗口已经打开时会切换到最前面。
• Esc：关闭帮助窗口、筛选配置窗口、字段搜索弹出框或当前候选面板。
• Tab / Shift+Tab：在当前窗口的控件之间向后 / 向前移动焦点。
• 文本输入框：支持 Ctrl+A 全选、Ctrl+C 复制、Ctrl+X 剪切、Ctrl+V 粘贴。

主界面搜索
• 搜索框 ↓ / ↑：在联想候选中向下 / 向上移动。
• 搜索框 Enter：应用当前联想候选。
• 搜索框 Esc：收起搜索联想。
• 搜索框输入中文或拼音首字母：实时联想并筛选，例如 xxk = 信息科。
• 资产表 Ctrl+单击：增加或取消单个选择。
• 资产表 Shift+单击：连续选择一段资产。

动态筛选与多选下拉
• 筛选输入框 ↓ 或 Enter：打开候选面板。
• 筛选输入框 Esc：关闭候选面板。
• 候选面板 ↑ / ↓：移动当前候选。
• 候选面板 空格：勾选或取消当前候选。
• 鼠标滚轮：滚动候选面板或筛选配置列表。
• 输入中文或拼音首字母：实时联想并筛选。

标签模板编辑
• 预览画布获得焦点时按方向键：选中元素后每次微调 0.2mm。
• Ctrl+方向键：在模板设置窗口中微调选中的表头、字段内容、二维码或 Logo。
• Ctrl+单击元素：增加或取消多选元素。
• 预览空白处拖动：框选多个表头或字段内容。
• Ctrl+Z：连续撤回模板编辑，最多保留 100 步。
• Ctrl+Y：连续前进恢复被撤回的编辑。
• 鼠标拖动元素：调整表头、字段内容、二维码或 Logo 的位置。

标签预览缩放
• Ctrl+鼠标滚轮：以当前选中区域为中心放大或缩小预览。
• 缩放数字框 Enter 或小键盘 Enter：应用输入框中的缩放百分比。
• 普通鼠标滚轮：上下滚动预览画布。

导入校验
• 字段搜索框 Esc：关闭字段搜索弹出框。
• 鼠标滚轮：滚动字段列表、原始数据或问题数据列表。
• 每页条数和分页按钮：查看原始数据与问题数据的不同页。

文件与后台任务
• 导入、PNG、全量审核、PDF 和打印任务运行时，进度窗口会显示当前阶段。
• 后台任务运行期间不要重复启动同一任务。"""

APP_HELP = {
    "选择 Excel 文件…": "选择本次要导入和打印的 Excel、XLSM 或 CSV 文件。"
                       "选择后会先打开导入校验窗口，不会直接覆盖主数据。",
    "帮助": "打开使用帮助，集中查看医院、科室、版本号和全部可用快捷键。"
            "也可以随时按 F1 打开。",
    "模板设置…": "打开标签尺寸、字段、二维码、Logo、纸张和绑定模板设置。",
    "标签样式全量审核": "按当前模板检查全部已导入标签的版面、文字、Logo 和二维码状态。"
                       "未完成审核不能批量打印。",
    "收起筛选": "隐藏或展开动态筛选栏，数据列表和已选结果不会丢失。",
    "筛选配置…": "配置哪些 Excel 字段作为筛选项、控件类型、显示名、排序和默认值。",
    "搜索": "在所有可搜索字段中查找资产。支持中文包含、编号以及拼音首字母。",
    "清空": "清除全部筛选条件和搜索词，恢复显示当前表的全部资产。",
    "全选结果": "选择当前筛选结果的全部资产，不只当前页；后续可打印选中或导出。",
    "反选结果": "在当前筛选结果中反转勾选状态，已经选中的取消，未选中的选中。",
    "上一页": "查看上一页资产数据。",
    "下一页": "查看下一页资产数据。",
    "每页": "设置资产表每页显示多少条。修改后当前筛选和勾选状态保持不变。",
    "标签尺寸": "从主界面切换常用标签尺寸，系统会选择该尺寸对应的模板。",
    "当前模板": "选择当前尺寸下要用于预览、审核、导出和打印的模板。",
    "标签预览": "显示当前资产使用实际打印渲染器生成的标签效果。",
    "上一张": "切换到上一个已选资产的标签预览。",
    "下一张": "切换到下一个已选资产的标签预览。",
    "打印机": "选择实际标签打印机或 Microsoft Print to PDF。",
    "刷新": "重新读取 Windows 当前可用打印机列表。",
    "导出 PNG…": "将当前选择或筛选结果导出为 PNG。任务在后台执行并显示进度。",
    "打印选中": "只打印当前勾选的资产。审核有问题的标签会被跳过，只打印合格标签。",
    "打印全部结果": "打印全部筛选结果，不只当前页。打印前必须完成全量审核，不合格标签自动跳过。",
    "停止": "停止正在进行的打印、审核或导出任务。已经完成的部分不会回滚。",
    "打印前校验二维码": "打印前逐张解码二维码并模拟热敏劣化。单张二维码无法"
                        "完整解码时只跳过该张并记入未审核副本，其余标签照常打印；"
                        "全部标签的二维码都失败时才整批停止。",
    "医院抬头": "标签顶部显示的医院名称。",
    "固定资产标识": "标签顶部显示的固定资产标识文字。",
    "模板名称": "当前模板的显示名称。",
    "归属": "按资产归属类别筛选，例如信息、后勤。支持多选。",
    "管理部门": "按归口管理部门筛选。选项会随其他筛选条件联动。",
    "使用部门": "按实际使用部门筛选，可结合拼音首字母快速查找。",
    "存放地点": "按资产实际存放位置筛选；未填写的地点会归入未填项。",
    "使用状况": "按在用、闲置、待报等使用状态筛选。",
    "资产分类代码": "按资产分类名称或分类代码筛选。",
    "规格型号": "按设备型号或规格筛选，支持中文和拼音首字母。",
    "卡片编号": "按资产卡片编号输入筛选，适合精确查找单台资产。",
    "资产分类": "按资产分类筛选，可与具体规格型号联动。",
    "价值类型": "按原值、估值等价值口径筛选。",
    "原值（单价）": "按资产原值单价输入筛选条件。",
    "估值（单价）": "按资产估值单价输入筛选条件。",
    "发票日期": "按发票日期筛选资产。",
    "使用年限（月）": "按使用年限的月份数筛选。",
    "数量": "按资产登记数量筛选。",
    "计量单位": "按资产计量单位筛选，例如台、套、个。",
    "备注": "在备注列中搜索关键字。",
    "待报": "在待报信息中搜索关键字。",
}


def load_app_config() -> dict:
    try:
        with open(CONFIG_PATH, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def save_app_config(cfg: dict):
    """原子写应用配置（config.json）。

    写盘失败必须抛给上层提示，不能像旧实现那样 ``except: pass``：
    静默失败会让用户以为设置已保存，下次启动又回到旧值。
    """
    atomic_write_json(CONFIG_PATH, cfg)


def load_label_overrides() -> dict:
    try:
        with open(LABEL_OVERRIDE_PATH, encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict) and isinstance(data.get("files"), dict):
            return data
    except Exception:
        pass
    return {"version": 1, "files": {}}


def save_label_overrides(data: dict):
    """原子写单行模板覆盖；失败抛异常，由界面提示。"""
    atomic_write_json(LABEL_OVERRIDE_PATH, data)


SESSION_VERSION = 1


def load_session() -> dict:
    """读取上次会话（上次导入的文件、导入选项、筛选状态、搜索词）。

    容错读取：文件不存在、损坏、版本不符一律返回空字典，回到全新启动。
    """
    try:
        with open(SESSION_PATH, encoding="utf-8") as f:
            data = json.load(f)
    except Exception:
        return {}
    if not isinstance(data, dict):
        return {}
    try:
        version = int(data.get("version") or 0)
    except (TypeError, ValueError):
        return {}
    if version != SESSION_VERSION or not isinstance(data.get("file"), dict):
        return {}
    return data


def save_session(data: dict) -> None:
    """原子写会话文件；失败抛异常，由调用方记录日志。"""
    atomic_write_json(SESSION_PATH, data)


def _hit(text: str, kw: str, pinyin_enabled: bool = True) -> bool:
    if not kw:
        return True
    if kw in (text or "").lower():
        return True
    return bool(pinyin_enabled and py.hit(text or "", kw))


def _is_pdf_printer(name: str) -> bool:
    upper = (name or "").upper()
    return "PRINT TO PDF" in upper or "打印到PDF" in upper


class _TaskStopped(Exception):
    """用户点了「停止」：按正常控制流返回，不当作错误弹 traceback。"""


def _stopped_payload(stage: str, done: int = 0, total: int = 0,
                     note: str = "") -> dict:
    """停止事件统一结构：阶段、已完成、计划总数、补充说明。"""
    return {"stage": stage, "done": int(done or 0),
            "total": int(total or 0), "note": note or ""}


def _unique_output_path(path: str) -> str:
    """同名文件自动加序号，绝不静默覆盖已有导出文件。"""
    if not os.path.exists(path):
        return path
    folder, name = os.path.split(path)
    stem, ext = os.path.splitext(name)
    index = 2
    while True:
        candidate = os.path.join(folder, f"{stem}({index}){ext}")
        if not os.path.exists(candidate):
            return candidate
        index += 1


def _required_field_value(row: dict, field: dict) -> str:
    """按用户校验时勾选的字段，取该资产行里的真实单元格值。"""
    raw = row.get("raw") or {}
    for name in (field.get("source"), field.get("label")):
        if name and raw.get(name):
            return str(raw[name]).strip()
    key = field.get("key")
    if key == "dept":
        return str(row.get("dept_raw") or "").strip()
    if key:
        value = row.get(key)
        if value not in (None, ""):
            return str(value).strip()
    return ""


def _pdf_initial_filename(items: list, required_fields: list) -> str:
    """用必填字段真实值生成 PDF 默认文件名。"""
    first = items[0] if items else {}
    values = []
    for field in required_fields or []:
        value = _required_field_value(first, field)
        if value and value not in values:
            values.append(value)
    if not values:
        values = [str(first.get("cz") or first.get("zc")
                      or first.get("name") or "资产标签").strip()]
    safe = "_".join(values)
    safe = "".join(ch for ch in safe
                   if ch not in '\\/:*?"<>|' and ord(ch) >= 32)
    safe = safe.strip(" .")[:120] or "资产标签"
    if len(items) > 1:
        safe += f"_等{len(items)}张"
    return safe + ".pdf"


_TOOLTIP_IMAGE_CACHE = {}


def _skip_rows_help_image() -> Image.Image:
    """生成“表头后跳过行数”示意图，避免把大段文字挤成一团。"""
    real_path = os.path.join(HERE, "help-images", "skip_rows_real_excel.png")
    if os.path.isfile(real_path):
        with Image.open(real_path) as source:
            return source.convert("RGB").copy()

    width, height = 470, 235
    img = Image.new("RGB", (width, height), "#fffdf0")
    draw = ImageDraw.Draw(img)
    try:
        font = ImageFont.truetype(DEFAULT_FONT, 15)
        small = ImageFont.truetype(DEFAULT_FONT, 13)
    except OSError:
        font = small = ImageFont.load_default()

    draw.text((14, 10), "例：表头在第 3 行，表头后跳过行数 = 1",
              fill="#222222", font=font)
    rows = [
        ("第 3 行", "表头：财政编号 / 资产编号 / 资产名称",
         "#dcecff", "#1f4f85"),
        ("第 4 行", "小计  ←  被跳过",
         "#ffe6a8", "#8a4b00"),
        ("第 5 行", "资产 A  ←  从这里开始导入",
         "#dff4df", "#176b2c"),
        ("第 6 行", "资产 B  ←  正常导入",
         "#f7f7f7", "#333333"),
    ]
    y = 45
    for row_name, text, fill, color in rows:
        draw.rounded_rectangle((18, y, 452, y + 36), radius=4,
                               fill=fill, outline="#999999")
        draw.text((28, y + 9), row_name, fill=color, font=small)
        draw.text((92, y + 9), text, fill=color, font=small)
        y += 43

    draw.text((18, 216), "跳过行数=2 时，会继续跳过第 5 行，从第 6 行导入。",
              fill="#555555", font=small)
    return img


def _tooltip_photo(master, image_key):
    if image_key in _TOOLTIP_IMAGE_CACHE:
        return _TOOLTIP_IMAGE_CACHE[image_key]
    makers = {"skip_rows": _skip_rows_help_image}
    maker = makers.get(image_key)
    if maker is None:
        return None
    photo = ImageTk.PhotoImage(maker(), master=master)
    _TOOLTIP_IMAGE_CACHE[image_key] = photo
    return photo


class AppIconRef:
    """应用图标句柄。Tk 不持有 PhotoImage 的引用，丢掉后任务栏图标会变空白。"""

    __slots__ = ("photo", "via", "warnings")

    def __init__(self):
        self.photo = None
        self.via = ""
        self.warnings = []


def _icon_warning(message: str):
    """图标只是外观：失败只记 warning，绝不打断启动。"""
    try:
        print(f"[图标] {message}", file=sys.stderr)
    except Exception:
        pass


def apply_app_icon(window, png_path=None, ico_path=None) -> AppIconRef:
    """给窗口显式挂上 label_icon；返回的句柄必须由调用方长期持有。

    先 iconphoto(png) 兜底，再 iconbitmap(ico) 优先：Windows 上后者最后设置、
    生效于标题栏与任务栏，ICO 里 16~256 多尺寸由系统按场景挑。
    png 覆盖 iconbitmap 不可用的环境。任一步失败都只写 warning 并退回系统图标。
    """
    ref = AppIconRef()
    png_path = png_path or APP_ICON_PNG
    ico_path = ico_path or APP_ICON_ICO

    try:
        with Image.open(png_path) as source:
            photo = ImageTk.PhotoImage(source.convert("RGBA"), master=window)
        window.iconphoto(True, photo)
        ref.photo = photo
        ref.via = "png"
    except Exception as e:
        message = f"iconphoto 加载失败（{png_path}）：{e}"
        ref.warnings.append(message)
        _icon_warning(message)

    try:
        # 本窗口单独设一次：Windows 上 HICON 后设者生效，ICO 覆盖前面的 iconphoto，
        # 标题栏与任务栏才能拿到 16~256 的多尺寸；-default 让后续 Toplevel 也继承。
        window.iconbitmap(ico_path)
        window.iconbitmap(default=ico_path)
        ref.via = "ico"
    except Exception as e:
        message = f"iconbitmap 加载失败（{ico_path}）：{e}"
        ref.warnings.append(message)
        _icon_warning(message)
    return ref


class Tooltip:
    """轻量悬停说明。

    - 鼠标停留片刻才弹出，避免划过时乱闪
    - 浮框是 overrideredirect 的 Toplevel，无标题栏、不抢焦点
    - 鼠标离开、点击或按键输入时立即消失，不拦截原控件的操作
    """

    DELAY_MS = 450          # 停留多久弹出（毫秒）
    WRAP = 300              # 浮框自动换行宽度（像素）
    _request_seq = 0
    _scheduled_owner = None
    _active = None

    def __init__(self, widget, text, wraplength=None, image_key=None):
        self.widget = widget
        self.text = text
        self.wraplength = wraplength or self.WRAP
        self.image_key = image_key
        self._photo = None
        self._tip = None
        self._after = None
        widget.bind("<Enter>", self._schedule, add="+")
        widget.bind("<Leave>", self._hide, add="+")
        widget.bind("<ButtonPress>", self._hide, add="+")
        widget.bind("<KeyPress>", self._hide, add="+")
        widget.bind("<Destroy>", self._hide, add="+")
        # 窗口最小化或切走时也收起浮框，避免置顶浮框残留
        top = widget.winfo_toplevel()
        top.bind("<Unmap>", self._hide, add="+")
        top.bind("<FocusOut>", self._hide, add="+")

    def _schedule(self, _event=None):
        if not self.text:
            return
        Tooltip._close_current()
        Tooltip._request_seq += 1
        token = Tooltip._request_seq
        Tooltip._scheduled_owner = (token, self)
        self._after = self.widget.after(self.DELAY_MS, self._show, token)

    @classmethod
    def _close_current(cls):
        if cls._scheduled_owner is not None:
            owner = cls._scheduled_owner[1]
            owner._cancel()
            cls._scheduled_owner = None
        if cls._active is not None:
            cls._active._hide()
            cls._active = None

    def _cancel(self):
        if self._after is not None:
            try:
                self.widget.after_cancel(self._after)
            except tk.TclError:
                pass
            self._after = None

    def _show(self, token):
        scheduled = Tooltip._scheduled_owner
        if not scheduled or scheduled[0] != token or scheduled[1] is not self:
            return
        Tooltip._scheduled_owner = None
        self._after = None
        Tooltip._close_current()
        if self._tip is not None or not self.text:
            return
        try:
            if not self.widget.winfo_exists():
                return
            x = self.widget.winfo_rootx() + 12
            y = self.widget.winfo_rooty() + self.widget.winfo_height() + 6
        except tk.TclError:
            return
        tip = None
        try:
            tip = tk.Toplevel(self.widget)
            tip.wm_overrideredirect(True)      # 无边框，不参与焦点管理
            tip.wm_attributes("-topmost", True)
            body = tk.Frame(tip, background=ui_theme.SURFACE,
                            relief="solid", borderwidth=1,
                            highlightbackground=ui_theme.BORDER_STRONG)
            body.pack()
            photo = _tooltip_photo(self.widget, self.image_key)
            if photo is not None:
                self._photo = photo
                tk.Label(body, image=photo, background=ui_theme.SURFACE).pack(
                    padx=4, pady=(5, 3))
            tk.Label(body, text=self.text, justify="left",
                     background=ui_theme.SURFACE,
                     wraplength=self.wraplength,
                     font=ui_theme.FONT_SMALL).pack(
                padx=5, pady=(2, 5))
            tip.update_idletasks()
            tw, th = tip.winfo_reqwidth(), tip.winfo_reqheight()
            sw, sh = tip.winfo_screenwidth(), tip.winfo_screenheight()
            if y + th > sh - 4:                # 底部放不下就翻到控件上方
                y = self.widget.winfo_rooty() - th - 6
            x = max(4, min(x, sw - tw - 4))     # 右侧越界时向左收
            y = max(4, y)
            tip.wm_geometry(f"+{x}+{y}")
        except tk.TclError:
            if tip is not None:
                try:
                    tip.destroy()
                except tk.TclError:
                    pass
            return
        self._tip = tip
        Tooltip._active = self

    def _hide(self, _event=None):
        self._cancel()
        if Tooltip._scheduled_owner and Tooltip._scheduled_owner[1] is self:
            Tooltip._scheduled_owner = None
        if self._tip is not None:
            try:
                self._tip.destroy()
            except tk.TclError:
                pass
            self._tip = None
        if Tooltip._active is self:
            Tooltip._active = None


class TaskProgressDialog(tk.Toplevel):
    """统一的后台任务进度提示，不阻塞主窗口。"""

    def __init__(self, master, title: str, message: str,
                 total: int | None = None):
        super().__init__(master)
        ui_theme.apply_theme(self)
        self.title(title)
        self.resizable(True, True)
        # 关闭按钮只隐藏进度窗，后台任务继续；主界面仍有“停止”按钮。
        self.protocol("WM_DELETE_WINDOW", self.withdraw)
        self.var_message = tk.StringVar(value=message)
        self.var_detail = tk.StringVar(value="")
        body = ttk.Frame(self, padding=16)
        body.pack(fill="both", expand=True)
        ttk.Label(
            body, textvariable=self.var_message,
            font=ui_theme.FONT_HEADING).pack(anchor="w")
        self.bar = ttk.Progressbar(body, length=420)
        if total is None:
            self.bar.configure(mode="indeterminate")
            self.bar.start(12)
        else:
            self.bar.configure(mode="determinate", maximum=max(1, total),
                               value=0)
        self.bar.pack(fill="x", pady=(10, 6))
        ttk.Label(
            body, textvariable=self.var_detail,
            foreground="#666666").pack(anchor="w")
        self.update_idletasks()
        try:
            x = master.winfo_rootx() + max(
                20, (master.winfo_width() - self.winfo_reqwidth()) // 2)
            y = master.winfo_rooty() + max(
                20, (master.winfo_height() - self.winfo_reqheight()) // 3)
            self.geometry(f"+{x}+{y}")
        except tk.TclError:
            pass

    def set_progress(self, done: int | None = None,
                     total: int | None = None, detail: str | None = None):
        if total is not None:
            if str(self.bar.cget("mode")) != "determinate":
                self.bar.stop()
                self.bar.configure(mode="determinate")
            self.bar.configure(maximum=max(1, total))
        if done is not None:
            self.bar.configure(value=done)
        if detail is not None:
            self.var_detail.set(detail)

    def close(self):
        try:
            self.bar.stop()
        except tk.TclError:
            pass
        self.destroy()


class _ManualTextParser(HTMLParser):
    """把单文件 HTML 说明书转换成帮助窗口可滚动阅读的纯文本。"""

    SKIP_TAGS = {"script", "style", "svg"}
    BLOCK_TAGS = {
        "article", "div", "footer", "h1", "h2", "h3", "header",
        "li", "p", "section", "table", "tr",
    }

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.parts = []
        self._skip_depth = 0

    def handle_starttag(self, tag, _attrs):
        if tag in self.SKIP_TAGS:
            self._skip_depth += 1
            return
        if self._skip_depth:
            return
        if tag == "li":
            self.parts.append("\n• ")
        elif tag in {"td", "th"}:
            self.parts.append("  ")
        elif tag in self.BLOCK_TAGS:
            self.parts.append("\n")

    def handle_endtag(self, tag):
        if tag in self.SKIP_TAGS:
            self._skip_depth = max(0, self._skip_depth - 1)
            return
        if not self._skip_depth and tag in self.BLOCK_TAGS:
            self.parts.append("\n")

    def handle_data(self, data):
        if self._skip_depth:
            return
        text = re.sub(r"\s+", " ", data)
        if text.strip():
            self.parts.append(text)

    def text(self):
        raw = "".join(self.parts)
        lines = [re.sub(r"[ \t]+", " ", line).strip()
                 for line in raw.splitlines()]
        return "\n".join(line for line in lines if line)


@lru_cache(maxsize=2)
def load_manual_text(path=MANUAL_HTML_PATH):
    """读取当前说明书 HTML；文件缺失时在帮助窗口给出明确提示。"""
    try:
        with open(path, encoding="utf-8") as file:
            html = file.read()
    except OSError as exc:
        return (f"未找到随软件发布的使用说明书。\n\n文件：{path}\n"
                f"原因：{exc}\n\n请重新安装完整版本。")
    parser = _ManualTextParser()
    parser.feed(html)
    return parser.text()


class HelpDialog(tk.Toplevel):
    def __init__(self, master, on_close=None):
        super().__init__(master)
        ui_theme.apply_theme(self)
        self.title(f"使用帮助 · v{APP_VERSION}")
        self.geometry("900x740")
        self.minsize(680, 560)
        self._on_close = on_close
        body = ttk.Frame(self, padding=14)
        body.pack(fill="both", expand=True)
        ttk.Label(
            body, text="固定资产标签打印系统",
            style="Title.TLabel").pack(anchor="w")
        ttk.Label(
            body,
            text=(f"医院：{APP_HOSPITAL}\n"
                  f"科室：{APP_DEPARTMENT}\n"
                  f"版本：v{APP_VERSION}"),
            justify="left", foreground=ui_theme.INK_MUTED).pack(
                anchor="w", pady=(4, 10))
        self.notebook = ttk.Notebook(body)
        self.notebook.pack(fill="both", expand=True)
        manual_page = ttk.Frame(self.notebook, padding=6)
        shortcut_page = ttk.Frame(self.notebook, padding=6)
        self.notebook.add(manual_page, text="使用说明")
        self.notebook.add(shortcut_page, text="快捷键与操作")
        self._manual_text = self._add_readonly_text(
            manual_page, load_manual_text())
        self._shortcut_text = self._add_readonly_text(
            shortcut_page, SHORTCUT_HELP)
        buttons = ttk.Frame(body)
        buttons.pack(fill="x", pady=(10, 0))
        ttk.Button(
            buttons, text="打开图文版说明书",
            command=lambda: self._open_document(
                MANUAL_HTML_PATH, "图文版说明书")).pack(side="left")
        ttk.Button(
            buttons, text="打开 PDF 说明书",
            command=lambda: self._open_document(
                MANUAL_PDF_PATH, "PDF 说明书")).pack(side="left", padx=(8, 0))
        ttk.Button(
            buttons, text="关闭", command=self._close).pack(side="right")
        self.protocol("WM_DELETE_WINDOW", self._close)
        self.bind("<Escape>", lambda _event: self._close())

    def _add_readonly_text(self, parent, content):
        wrap = ttk.Frame(parent)
        wrap.pack(fill="both", expand=True)
        text = tk.Text(
            wrap, wrap="word", font=ui_theme.FONT_BODY, relief="solid",
            borderwidth=1, padx=10, pady=8, background=ui_theme.SURFACE,
            foreground=ui_theme.INK, highlightthickness=0)
        scroll = ttk.Scrollbar(wrap, orient="vertical", command=text.yview)
        text.configure(yscrollcommand=scroll.set)
        text.pack(side="left", fill="both", expand=True)
        text._autohide_binder = ui_controls.AutoHideScrollbarBinder(text, scroll)
        text.insert("1.0", content)
        text.configure(state="disabled")
        return text

    def _open_document(self, path, label):
        if not os.path.isfile(path):
            messagebox.showerror(
                "说明书不存在",
                f"未找到{label}：\n{path}\n\n请重新安装完整版本。",
                parent=self)
            return
        try:
            if os.name == "nt":
                os.startfile(path)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", path])
            else:
                subprocess.Popen(["xdg-open", path])
        except OSError as exc:
            messagebox.showerror(
                "无法打开说明书",
                f"{label}打开失败：\n{exc}",
                parent=self)

    def _close(self):
        if self._on_close:
            self._on_close()
        self.destroy()


class FilterBox(ui_controls.FieldSlot):
    """一个多选的筛选框。

    - 整个外框（含右侧砖红箭头）就是点击区，不再额外放一个方形按钮
    - 点框弹出勾选面板，可以同时勾多个值（例如「机房」「二机房」）
    - 面板里只列「当前其他条件筛完之后还剩的取值」，所以联动还在
    - 勾过的值如果因为别的条件变化不可能存在了，会被自动剔除，不会把人卡在 0 台
    - 一个都不勾 = 不加这个条件（显示「全部」）
    """

    def __init__(self, master, label, all_label, width, on_change, app, field=None):
        super().__init__(master)
        self.app = app
        self.field = field or {}
        self.all_label = all_label
        self.on_change = on_change
        self.vals = set()        # 已勾选的值，空集 = 全部
        self._all = set()        # 全表出现过的取值
        self._avail = {}         # 联动之后可选的取值 → 台数（按台数降序）
        self._panel = None       # 勾选面板，第一次打开时才建

        self.var = tk.StringVar(value=all_label)
        self.ent = tk.Entry(
            self.content, textvariable=self.var, bd=0, relief="flat",
            highlightthickness=0, background=ui_theme.SURFACE,
            foreground=ui_theme.INK, readonlybackground=ui_theme.SURFACE,
            disabledbackground=ui_theme.SUNKEN,
            disabledforeground=ui_theme.DISABLED_FG,
            insertbackground=ui_theme.BRICK, font=ui_theme.FONT_BODY,
            state="readonly", cursor="hand2")
        self.ent.pack(side="left", fill="both", expand=True)
        self.arrow = self.add_arrow()
        self.track(self.ent)
        for widget in (self.ent, self.arrow):
            widget.bind("<Button-1>", lambda e: self.open_panel())
            widget.bind("<Down>", lambda e: self.open_panel())
            widget.bind("<Return>", lambda e: self.open_panel())

    # -- 当前筛选值 --
    def want(self) -> set:
        return set(self.vals)

    def matches(self, value: str) -> bool:
        return True if not self.vals else value in self.vals

    # -- 选项维护 --
    def set_all(self, names):
        self._all = set(names)

    def set_available(self, table):
        self._avail = table if isinstance(table, dict) else {v: None for v in table}
        self._repaint()

    def _repaint(self):
        """框里只显示摘要：全部 / 单个值 / 「机房 等3项」。"""
        if not self.vals:
            text = self.all_label
        else:
            order = [v for v in self._avail if v in self.vals]
            if not order:                  # 还没联动过（_avail 为空）时的兜底
                order = sorted(self.vals)[:1]
            text = order[0] if len(order) == 1 else f"{order[0]} 等{len(order)}项"
        if self.var.get() != text:
            self.var.set(text)

    def auto_clear(self, names) -> bool:
        """勾过的值在联动后不存在了 → 从选择里剔掉。"""
        if not self.vals or not names:
            return False
        keep = {v for v in self.vals if v in names}
        if keep != self.vals:
            self.vals = keep
            self._repaint()
            return True
        return False

    # -- 改值 --
    def toggle(self, v):
        self.vals.symmetric_difference_update({v})
        self.commit()

    def set_single(self, v):
        self.vals = {v}
        self.commit()

    def set_many(self, vs):
        self.vals = set(vs)
        self.commit()

    def commit(self):
        self._repaint()
        self.on_change()

    def reset(self):
        if self.vals:
            self.vals = set()
            self._repaint()

    # -- 面板 --
    def open_panel(self):
        if self.panel_open():
            self.close_panel()
            return "break"
        for p in self.app._panels:      # 同时只开一个
            p.close()
        if self._panel is None:
            self._panel = MultiPanel(self.app, self)
            self.app._panels.append(self._panel)
        self._panel.open()
        return "break"

    def close_panel(self):
        if self._panel is not None:
            self._panel.close()

    def panel_open(self) -> bool:
        return self._panel is not None and self._panel.is_open()


class MultiPanel:
    """多选面板：顶部过滤框 + 勾选列表 + 全选/清空/关闭。

    面板一打开就把当时的可选取值拍个快照，勾选过程中列表不跟着联动变化，
    这样点一个不会导致其它行跳位置。
    """

    CHECKED, UNCHECKED = "■", "□"

    def __init__(self, app, fb):
        self.app, self.fb = app, fb
        self.snapshot = {}       # {值: 台数}，打开时固定
        self.rows = []           # 当前显示的行 [(值, 台数)]
        self.box = None
        self._build()

    def _build(self):
        box = tk.Frame(self.app._left, background=ui_theme.BORDER_STRONG, bd=0)
        inner = tk.Frame(box, background=ui_theme.SURFACE)
        inner.pack(fill="both", expand=True, padx=1, pady=1)

        self.var = tk.StringVar()
        self.var.trace_add("write", lambda *a: self.refresh())
        self.ent = ttk.Entry(inner, textvariable=self.var, width=16)
        self.ent.pack(fill="x", padx=6, pady=(6, 4))
        self.ent.bind("<Escape>", lambda e: (self.close(), "break")[1])
        self.ent.bind("<Down>", lambda e: self._move(1))
        self.ent.bind("<Up>", lambda e: self._move(-1))

        wrap = tk.Frame(inner, background=ui_theme.SURFACE)
        wrap.pack(fill="both", expand=True, padx=6)
        self.lb = tk.Listbox(wrap, activestyle="none", exportselection=False,
                             font=ui_theme.FONT_BODY, borderwidth=0, takefocus=1,
                             highlightthickness=0, selectbackground=ui_theme.SELECT_BG,
                             selectforeground=ui_theme.INK)
        sb = ttk.Scrollbar(wrap, orient="vertical", command=self.lb.yview)
        self.lb.configure(yscrollcommand=sb.set)
        self.lb.pack(side="left", fill="both", expand=True)
        self._list_scrollbar = ui_controls.AutoHideScrollbarBinder(self.lb, sb)
        self.lb.bind("<ButtonPress-1>", self._click)
        self.lb.bind("<space>", lambda e: self._toggle_cur())
        self.lb.bind("<Escape>", lambda e: (self.close(), "break")[1])

        bar = tk.Frame(inner, background=ui_theme.SURFACE)
        bar.pack(fill="x", padx=6, pady=6)
        ttk.Button(bar, text="全选", width=6,
                   command=self.pick_all).pack(side="left")
        ttk.Button(bar, text="清空", width=6,
                   command=self.pick_none).pack(side="left", padx=4)
        ttk.Button(bar, text="关闭", width=6,
                   command=self.close).pack(side="right")
        self.box = box

    # -- 开关 --
    def is_open(self) -> bool:
        return self.box is not None and self.box.winfo_ismapped()

    def contains(self, widget) -> bool:
        w = widget
        while w is not None:
            if w is self.box:
                return True
            w = getattr(w, "master", None)
        return False

    def open(self):
        self.snapshot = dict(self.fb._avail)
        self.var.set("")
        self.refresh()
        e = self.fb.ent
        # 用屏幕绝对坐标换算到 _left，嵌在网格里位置也不会偏
        x = e.winfo_rootx() - self.app._left.winfo_rootx()
        y = e.winfo_rooty() - self.app._left.winfo_rooty() + e.winfo_height() + 1
        wid, hgt = 300, 300
        # 靠右的筛选列不把面板顶出左栏
        x = max(2, min(x, self.app._left.winfo_width() - wid - 2))
        if self.app._left.winfo_height() - y < 200:   # 位置不够就往上翻
            y = max(2, y - e.winfo_height() - hgt - 2)
        self.box.place(x=x, y=y, width=wid, height=hgt)
        self.box.lift()
        self.ent.focus_set()

    def close(self):
        if self.box is not None:
            self.box.place_forget()

    # -- 列表 --
    def refresh(self, keep=None):
        kw = self.var.get().strip().lower()
        use_py = self.app.filter_cfg.get("pinyin_enabled", True)
        # 面板顶部的过滤框也认拼音首字母：打 jf 能找到「机房」
        self.rows = [(v, c) for v, c in self.snapshot.items()
                     if _hit(v, kw, use_py)]
        self.lb.delete(0, "end")
        for v, c in self.rows:
            if c == 0:                       # 当前其它条件下没有这类设备
                self.lb.insert("end", f" · {v}   0 台")
                continue
            mark = self.CHECKED if v in self.fb.vals else self.UNCHECKED
            tail = f"   {c} 台" if c else ""
            self.lb.insert("end", f" {mark} {v}{tail}")
        if self.rows:
            i = keep if keep is not None and 0 <= keep < len(self.rows) else 0
            self.lb.selection_clear(0, "end")
            self.lb.selection_set(i)
            self.lb.activate(i)
            self.lb.see(i)

    def _hit(self, y) -> int:
        i = self.lb.nearest(y)
        if i < 0 or i >= len(self.rows):
            return -1
        bb = self.lb.bbox(i)
        if bb and bb[1] <= y <= bb[1] + bb[3]:
            return i
        return -1

    def _click(self, ev):
        i = self._hit(ev.y)
        if i >= 0 and self.rows[i][1] != 0:
            self.fb.toggle(self.rows[i][0])
            self.refresh(keep=i)
        return "break"

    def _move(self, step):
        if not self.rows:
            return "break"
        cur = self.lb.curselection()
        i = (cur[0] + step) % len(self.rows) if cur else 0
        self.lb.selection_clear(0, "end")
        self.lb.selection_set(i)
        self.lb.activate(i)
        self.lb.see(i)
        return "break"

    def _toggle_cur(self):
        cur = self.lb.curselection()
        if cur and cur[0] < len(self.rows) and self.rows[cur[0]][1] != 0:
            self.fb.toggle(self.rows[cur[0]][0])
            self.refresh(keep=cur[0])
        return "break"

    # -- 批量 --
    def pick_all(self):
        self.fb.set_many({v for v, c in self.snapshot.items() if c != 0})
        self.refresh()

    def pick_none(self):
        self.fb.set_many(set())
        self.refresh()


class FilterConfigDialog(tk.Toplevel):
    """筛选配置窗口：字段启停、显示名、控件、排序、默认值、必填、拼音、选项子集。"""

    # 悬停文案：每个键说明「这个配置是什么」+「应该怎么用」
    FIELD_TIPS = {
        "source": "Excel源列名：这个筛选项从 Excel 的哪一列取数。填表头文字即可；"
                  "同名列会带「列名#2」后缀。改完保存后按新列读取。",
        "key": "内部标识（只读）：这是程序识别字段的固定编号，不是给使用者看的名称。\n\n"
               "例子：\n"
               "「归属」字段有自己的内部标识\n"
               "「使用部门」字段有自己的内部标识\n"
               "「供应商」列的内部标识可能直接使用列名\n\n"
               "程序保存默认值、上下级联动和筛选条件时都靠它对应。"
               "修改它会让旧配置失去关联，所以这里不能改。\n\n"
               "想让界面显示不同名称，请修改下面的「显示名」。"
               "例如内部标识保持不变，只把显示名改成「资产归属」。",
        "label": "显示名：筛选栏和数据表里看到的名字。用业务叫法更好找，"
                 "例如把「使用部门」写成「部门」。",
        "control": "控件类型：筛选栏用哪种输入方式。\n\n"
                   "文本输入：适合编号、名称等可自由输入的内容。\n"
                   "下拉单选：只能选择一个值。\n"
                   "下拉多选：可以同时选择多个值。\n"
                   "日期区间：填写开始和结束日期，例如 2025-01-01 至 2025-12-31。",
        "order": "位置（行-列）：配置编辑器用 4 列表示字段的先后顺序，\n"
                  "主界面的实际列数会随窗口宽度自动变化。\n"
                  "1-1 = 第 1 行第 1 个，1-2 = 第 1 行第 2 个，\n"
                  "2-2 = 第 2 行第 2 个；窗口较窄时会向下换行，不出现横向滚动。\n"
                 "改这里可以直接换位；也可以用左下角的「上移/下移」调整。\n"
                 "隐藏字段不占筛选栏位置，显示「—」。",
        "default": "默认值：程序打开或重新加载表格后，自动带入筛选栏的初始条件。"
                   "它只影响一开始显示哪些资产，不会修改Excel表格本身。\n\n"
                   "不同字段的例子：\n"
                   "1. 资产名称选「文本输入」，填「打印机」：打开后先显示名称中包含"
                   "「打印机」的资产。\n"
                   "2. 使用状况选「下拉单选」，填「在用」：打开后只显示在用资产。\n"
                   "3. 使用部门选「下拉多选」，填「信息科、财务科」：打开后同时选中"
                   "这两个部门。\n"
                   "4. 入账日期选「日期区间」，填 2025-01-01~2025-12-31："
                   "只显示这个时间段入账的资产。\n"
                   "5. 供应商选「下拉多选」，填「供应商1、供应商2」：只显示这两个"
                   "供应商的资产。\n\n"
                   "留空表示不做默认限制，显示全部资产。多个值用顿号或逗号分隔。",
        "option_mode": "选项模式：决定筛选下拉框里的候选值从哪里来。\n\n"
                       "自动使用数据中的全部值：从当前Excel列自动提取。\n\n"
                       "只使用我填写的自定义值：选择它以后，要向下找到同一页的"
                       "「自定义选项」文本框，在那里每行填写一个候选值，例如：\n"
                       "在用\n"
                       "闲置\n"
                       "报废\n"
                       "填写后点「保存并应用」，筛选下拉框就只会出现这三项。"
                       "如果没有填写，自定义下拉框会没有可选项。",
        "parent": "上级字段：把本字段做成联动子筛选。选定上级后，"
                  "这里的候选值只保留上级已选范围内出现过的值；选「（无）」表示不联动。",
        "empty_label": "空值占位：单元格为空时显示的文字，例如「未填写」；"
                       "留空则原样显示空白。",
        "visible": "在筛选栏显示：勾选后这个字段会出现在主界面的筛选栏；"
                   "不勾选则只在配置里保留，不占筛选栏位置。",
        "required": "必填：勾选后必须先选值才算通过。一般筛选不必勾，"
                    "只有确实需要强制条件的字段才用。",
        "fuzzy": "模糊匹配：勾选后文本输入按「包含」匹配，而不是完全相等，"
                 "例如输入「打印」能命中「激光打印机」。\n\n"
                 "输入中文片段会自动联想，例如「打印」联想「激光打印机」。\n"
                 "输入拼音首字母也会联想，例如「dyj」联想「打印机」；"
                 "但这还取决于本字段的「支持拼音首字母」和全局拼音开关。\n"
                 "点击候选即可填入并立即筛选；也可以用上下键选择、回车确认、Esc 关闭。\n"
                 "不勾选时不弹自动联想。",
        "pinyin": "支持拼音首字母：输入拼音首字母也能命中中文，例如 xxk 命中「信息科」。"
                  "还需要在「全局与数据源」里也启用拼音。",
        "table_visible": "在数据表显示该列：勾选后主界面数据表会多出这一列；"
                         "不勾选只用于筛选、不在列表里展示。",
        "custom_options": "自定义选项的用法：\n"
                          "1. 先把上面的「选项模式」设为「只使用我填写的自定义值」。\n"
                          "2. 在这个文本框里每行填一个值。\n"
                          "3. 点「保存并应用」后，筛选下拉只会出现你填写的值。\n\n"
                          "例子：\n"
                          "在用\n"
                          "闲置\n"
                          "报废\n\n"
                          "如果选项模式是「自动使用数据中的全部值」，这里的内容不会生效。",
    }
    GLOBAL_TIPS = {
        "pinyin_enabled": "启用拼音首字母：全局开关。打开后搜索框和筛选框都支持拼音首字母"
                          "（如 xxk → 信息科）；关闭则只按原文匹配。",
        "page_size": "每页条数：数据表一页显示多少行，范围 10~1000。"
                     "行数多时调大能少翻页，但渲染会变慢。",
        "search_fields": "搜索字段：底部搜索框会在这几列里查找，多个列名用逗号分隔；"
                         "留空表示搜索全部可见列。",
        "sheet": "工作表：指定读取哪个工作表，留空=自动选第一个有表头的工作表。"
                 "工作簿里有多张表或改名后填这里。",
        "header_row": "表头行：表头所在行号（从 1 开始），0=自动扫描。"
                      "自动识别不准时手工填，例如表头在第 3 行就填 3。",
        "header_scan": "表头扫描行数：当上面的「表头行」填 0 时，程序会从第 1 行"
                       "开始逐行检查，寻找包含「财政编号」或「资产编号」的表头。"
                       "这个数字表示最多检查到前多少行。\n\n"
                       "默认 15 不是必须值。多数Excel表格前面只有标题、说明和少量"
                       "空白行，15 行通常足够识别；数字越大，查找范围越宽，但读表会"
                       "稍微慢一点。\n\n"
                       "详细例子：\n"
                       "假设真正表头在第 19 行，前 18 行都是说明。\n"
                       "• 表头扫描行数填 15：程序只检查第 1~15 行，找不到表头。\n"
                       "• 改成 20：程序会检查到第 19 行，从而识别表头。\n"
                       "• 如果已经知道表头在第 19 行，可以直接把「表头行」填 19。"
                       "这时程序只检查第 19 行，扫描行数设置不再影响定位。",
        "skip_rows": "表头后跳过行数：表头下方紧接着需要忽略的行数。\n\n"
                     "图中是真实Excel示例：第 3 行是表头，第 4 行是「小计」。"
                     "如果填 1，程序会跳过第 4 行，从第 5 行开始导入。\n\n"
                     "填 0：从第 4 行直接开始导入。\n"
                     "填 2：跳过第 4、5 行，从第 6 行开始导入。",
        "source_hint": "表头行、表头扫描行数、表头后跳过行数都是数据源级配置。"
                       "表头行填实际行号（0=自动扫描）；扫描行数控制自动找表头时往下看几行；"
                       "跳过行数忽略表头下的说明或「小计」行。保存后会重新读表。",
    }
    BUTTON_TIPS = {
        "up": "上移：把当前字段在筛选栏里往前挪一位，位置标签自动重排。",
        "down": "下移：把当前字段在筛选栏里往后挪一位，位置标签自动重排。",
        "restore": "恢复默认：把所有字段和全局设置还原成出厂配置（包含默认字段）。"
                   "会先弹窗确认，点「保存并应用」后才真正生效。",
        "add_hidden": "加入字段（隐藏）：把候选池里选中的列加进配置，但先不在筛选栏显示。"
                      "之后可在左侧选中它并勾选「在筛选栏显示」。",
        "add_enabled": "加入并启用：把候选池里选中的列加进配置并立即在筛选栏显示，"
                       "点「保存并应用」后生效。",
        "add_hint": "候选池里选一列，点「加入并启用」，再点「保存并应用」，"
                    "这个字段就会出现在筛选栏。",
        "cancel": "取消：关闭窗口，放弃本次所有修改（已保存的配置保持不变）。",
        "save": "保存并应用：校验字段后写入 filter-config.json，"
                "主界面会按新配置重建筛选栏和数据表。",
    }
    LIST_TIPS = {
        "fields": "筛选项列表：按筛选栏位置排列所有已配置字段。"
                  "「显示」=是否进筛选栏，「控件」=输入方式，"
                  "「位置」=配置编辑器里的参考行-列；主界面会按窗口宽度自动换行，"
                  "「必填」=是否强制，「源列」=对应 Excel 列。"
                  "点一行在右侧编辑；顺序用下方上移/下移调整。",
        "candidates": "字段候选池：当前 Excel 里还没加进配置的列。选中一列后，"
                      "点下方「加入字段（隐藏）」或「加入并启用」。",
    }

    def __init__(self, app):
        super().__init__(app)
        ui_theme.apply_theme(self)
        self.app = app
        self.title("筛选配置 · filter-config.json")
        self.geometry("1080x760")
        self.minsize(960, 680)
        self.grab_set()

        self.cfg = copy.deepcopy(app.filter_cfg)
        self.fields = sorted_fields(self.cfg)
        # 保存前用来比较的初始快照：只有导入字段的属性变了才弹确认警告
        self._initial_fields = copy.deepcopy(self.fields)
        self._source_hint_shown = False
        self.candidates = candidate_columns(app.meta.get("column_meta", []), self.cfg)
        self.saved = False
        self._loading = False
        self._cur_key = None
        self._tips = []          # 持有 Tooltip 引用，防止被垃圾回收

        self._build()
        self._refresh_tree()
        self._refresh_candidates()
        self._load_global()
        if self.fields:
            self._select_key(self.fields[0]["key"])

    def _tip(self, widget, text, wraplength=300, image_key=None):
        """给控件挂一个悬停说明；文案为空则跳过。"""
        if text:
            self._tips.append(Tooltip(widget, text, wraplength, image_key))

    # ------------------------------------------------------------ 布局 ----
    def _build(self):
        top = ttk.Frame(self, padding=(12, 10, 12, 4))
        top.pack(fill="x")
        ttk.Label(top, text="字段配置", style="Title.TLabel").pack(side="left")
        ttk.Label(top, text=f"配置文件：{FILTER_CONFIG_PATH}",
                  style="Hint.TLabel").pack(side="left", padx=12)

        body = ttk.PanedWindow(self, orient="horizontal")
        body.pack(fill="both", expand=True, padx=12, pady=4)

        left = ttk.Frame(body)
        body.add(left, weight=3)
        right = ttk.Frame(body, padding=(12, 0, 0, 0))
        body.add(right, weight=2)

        # ---- 左：字段列表 ----
        lf = ttk.LabelFrame(left, text="筛选项（按筛选栏位置排列）", padding=6)
        lf.pack(fill="both", expand=True)
        cols = ("on", "label", "control", "order", "req", "source")
        heads = ("显示", "显示名", "控件", "位置", "必填", "源列")
        widths = (46, 112, 112, 56, 44, 104)
        self.tree = ft.FrozenTreeview(
            lf, [ft.Column(c, h, w)
                 for c, h, w in zip(cols, heads, widths, strict=True)],
            height=9, selectmode="browse")
        self.tree.pack(fill="both", expand=True)
        self.tree.bind("<<TreeviewSelect>>", lambda e: self._on_pick())
        self._tip(self.tree, self.LIST_TIPS["fields"], 320)

        btns = ttk.Frame(lf)
        btns.pack(fill="x", pady=(6, 0))
        up = ttk.Button(btns, text="上移", width=7,
                        command=lambda: self._move(-1))
        up.pack(side="left")
        down = ttk.Button(btns, text="下移", width=7,
                          command=lambda: self._move(1))
        down.pack(side="left", padx=4)
        restore = ttk.Button(btns, text="恢复默认", width=9,
                             command=self._restore_defaults)
        restore.pack(side="right")
        self._tip(up, self.BUTTON_TIPS["up"])
        self._tip(down, self.BUTTON_TIPS["down"])
        self._tip(restore, self.BUTTON_TIPS["restore"], 260)

        # ---- 左：候选池 ----
        cf = ttk.LabelFrame(left, text="字段候选池（当前 Excel 中新出现的列，默认隐藏）",
                            padding=6)
        cf.pack(fill="both", expand=True, pady=(8, 0))
        ccols = ("source", "index", "dtype", "unique", "samples")
        cheads = ("源列名", "列号", "类型", "取值数", "样例")
        cwidths = (110, 46, 52, 56, 190)
        self.ctree = ft.FrozenTreeview(
            cf, [ft.Column(c, h, w)
                 for c, h, w in zip(ccols, cheads, cwidths, strict=True)],
            height=5, selectmode="browse")
        self.ctree.pack(fill="both", expand=True)
        self._tip(self.ctree, self.LIST_TIPS["candidates"], 320)
        cbtns = ttk.Frame(cf)
        cbtns.pack(fill="x", pady=(6, 0))
        add_hidden = ttk.Button(cbtns, text="加入字段（隐藏）",
                                command=lambda: self._add_candidate(False))
        add_hidden.pack(side="left")
        add_enabled = ttk.Button(cbtns, text="加入并启用",
                                 command=lambda: self._add_candidate(True))
        add_enabled.pack(side="left", padx=6)
        add_hint = ttk.Label(cbtns, text="先启用再保存，即可在筛选栏出现",
                             style="Hint.TLabel")
        add_hint.pack(side="left", padx=8)
        self._tip(add_hidden, self.BUTTON_TIPS["add_hidden"], 280)
        self._tip(add_enabled, self.BUTTON_TIPS["add_enabled"], 280)
        self._tip(add_hint, self.BUTTON_TIPS["add_hint"], 280)

        # ---- 右：字段编辑 / 全局（用 Notebook 分页，避免小屏把保存按钮挤掉）----
        nb = ttk.Notebook(right)
        nb.pack(fill="both", expand=True)
        tab_field = ttk.Frame(nb, padding=8)
        tab_global = ttk.Frame(nb, padding=8)
        nb.add(tab_field, text="字段属性")
        nb.add(tab_global, text="全局与数据源")

        ef = ttk.Frame(tab_field)
        ef.pack(fill="both", expand=True)
        self.v = {}
        rows = [
            ("Excel源列名", "source", "entry"),
            ("内部标识（只读）", "key", "entry"),
            ("显示名", "label", "entry"),
            ("控件类型", "control", "combo"),
            ("位置（行-列）", "order", "entry"),
            ("默认值", "default", "entry"),
            ("选项模式", "option_mode", "combo"),
            ("上级字段", "parent", "combo"),
            ("空值占位", "empty_label", "entry"),
        ]
        r = 0
        for text, key, kind in rows:
            lab = ttk.Label(ef, text=text)
            lab.grid(row=r, column=0, sticky="w", pady=3)
            var = tk.StringVar()
            self.v[key] = var
            if kind == "combo" and key == "control":
                # 下拉框只列中文说明，选中后由 control_value 换回内部值
                w = ttk.Combobox(ef, textvariable=var,
                                 values=[control_label(t) for t in CONTROL_TYPES],
                                 state="readonly", width=22)
            elif kind == "combo" and key == "option_mode":
                w = ttk.Combobox(ef, textvariable=var,
                                 values=[option_mode_label(m) for m in OPTION_MODES],
                                 state="readonly", width=22)
            elif kind == "combo":
                self.v["parent_widget"] = ttk.Combobox(ef, textvariable=var,
                                                       values=["（无）"],
                                                       state="readonly", width=22)
                w = self.v["parent_widget"]
            elif key == "key":
                # 字段键是配置内部标识，改动会让已保存的默认值/上级关系失联
                w = ttk.Entry(ef, textvariable=var, width=24, state="readonly")
            else:
                w = ttk.Entry(ef, textvariable=var, width=24)
            w.grid(row=r, column=1, sticky="ew", pady=3)
            if key == "source":
                # 源列名是直接读文件的键；聚焦时提示一次（不弹框骚扰）
                w.bind("<FocusIn>", self._on_source_focus)
            tip = self.FIELD_TIPS.get(key, "")
            self._tip(lab, tip)
            self._tip(w, tip)
            r += 1

        self.v["visible"] = tk.BooleanVar()
        self.v["required"] = tk.BooleanVar()
        self.v["fuzzy"] = tk.BooleanVar()
        self.v["pinyin"] = tk.BooleanVar()
        self.v["table_visible"] = tk.BooleanVar()
        for text, key in (("在筛选栏显示", "visible"), ("必填", "required"),
                          ("模糊匹配", "fuzzy"), ("支持拼音首字母", "pinyin"),
                          ("在数据表显示该列", "table_visible")):
            cb = ttk.Checkbutton(ef, text=text, variable=self.v[key])
            cb.grid(row=r, column=0, columnspan=2, sticky="w", pady=1)
            self._tip(cb, self.FIELD_TIPS[key])
            r += 1

        custom_lab = ttk.Label(
            ef, text="自定义选项（选项模式选「只使用我填写的自定义值」时，每行填一个）",
            wraplength=330)
        custom_lab.grid(row=r, column=0, columnspan=2, sticky="w", pady=(6, 2))
        self._tip(custom_lab, self.FIELD_TIPS["custom_options"], 320)
        r += 1
        self.txt_custom = tk.Text(ef, height=5, width=32,
                                  font=ui_theme.FONT_BODY,
                                  relief="solid", borderwidth=1)
        self.txt_custom.grid(row=r, column=0, columnspan=2, sticky="nsew")
        self._tip(self.txt_custom, self.FIELD_TIPS["custom_options"], 320)
        ef.columnconfigure(1, weight=1)
        ef.rowconfigure(r, weight=1)
        r += 1
        default_hint = ttk.Label(ef, text="默认值：多选与自定义填写用顿号/逗号分隔；"
                                          "日期区间写 2025-01-01~2025-12-31",
                                 style="Hint.TLabel", wraplength=330)
        default_hint.grid(row=r, column=0, columnspan=2, sticky="w", pady=(4, 0))
        self._tip(default_hint, self.FIELD_TIPS["default"], 320)

        # ---- 右：全局 ----
        gf = ttk.Frame(tab_global)
        gf.pack(fill="both", expand=True)
        self.g = {}
        gr = 0

        def grow(text, key, width=12, values=None):
            nonlocal gr
            lab = ttk.Label(gf, text=text)
            lab.grid(row=gr, column=0, sticky="w", pady=2)
            var = tk.StringVar()
            self.g[key] = var
            if values is None:
                w = ttk.Entry(gf, textvariable=var, width=width)
            else:
                w = ttk.Combobox(gf, textvariable=var, values=values,
                                 state="readonly", width=width)
            w.grid(row=gr, column=1, sticky="ew", pady=2)
            tip = self.GLOBAL_TIPS.get(key, "")
            image_key = "skip_rows" if key == "skip_rows" else None
            wrap = 620 if image_key else 300
            self._tip(lab, tip, wrap, image_key)
            self._tip(w, tip, wrap, image_key)
            gr += 1
            return w

        self.g["pinyin_enabled"] = tk.BooleanVar()
        py_cb = ttk.Checkbutton(gf, text="启用拼音首字母（搜索与筛选框）",
                                variable=self.g["pinyin_enabled"])
        py_cb.grid(row=gr, column=0, columnspan=2, sticky="w", pady=2)
        self._tip(py_cb, self.GLOBAL_TIPS["pinyin_enabled"], 320)
        gr += 1
        grow("每页条数", "page_size", 8)
        grow("搜索字段（逗号分隔）", "search_fields", 28)
        grow("工作表（空=自动）", "sheet", 18)
        grow("表头行（0=自动扫描）", "header_row", 8)
        grow("表头扫描行数", "header_scan", 8)
        grow("表头后跳过行数", "skip_rows", 8)
        gf.columnconfigure(1, weight=1)
        source_hint = ttk.Label(gf, text="表头行/跳过行是数据源级配置；改了以后保存会重新读表。",
                                style="Hint.TLabel", wraplength=330)
        source_hint.grid(row=gr, column=0, columnspan=2, sticky="w", pady=(4, 0))
        self._tip(source_hint, self.GLOBAL_TIPS["source_hint"], 320)

        # ---- 底：保存 ----
        bot = ttk.Frame(self, padding=(12, 6, 12, 12))
        bot.pack(side="bottom", fill="x", before=body)
        cancel = ttk.Button(bot, text="取消", command=self.destroy)
        cancel.pack(side="right")
        save = ttk.Button(bot, text="保存并应用", style="Big.TButton",
                          command=self._save)
        save.pack(side="right", padx=8)
        self._tip(cancel, self.BUTTON_TIPS["cancel"], 280)
        self._tip(save, self.BUTTON_TIPS["save"], 280)
        self.lbl_err = ttk.Label(bot, text="", style="Hint.TLabel")
        self.lbl_err.pack(side="left")

    # ------------------------------------------------------------ 列表 ----
    def _refresh_tree(self):
        self.fields.sort(key=lambda f: (f["order"], f["label"]))
        self.tree.delete(*self.tree.get_children())
        pos = visible_positions(self.fields)
        for f in self.fields:
            self.tree.insert("", "end", iid=f["key"],
                             values=self._row_values(f, pos))
        self._refresh_parent_values()

    @staticmethod
    def _row_values(f, pos):
        """列表一行：控件列显示中文说明，排序列显示「行-列」位置，隐藏字段显示「—」。"""
        return ("✓" if f["visible"] else "",
                f["label"],
                control_label(f["control"]),
                pos.get(f["key"], "—"),
                "是" if f["required"] else "",
                f.get("raw_source") or f["source"])

    def _refresh_parent_values(self):
        vals = ["（无）"] + [f"{f['key']} · {f['label']}" for f in self.fields]
        if "parent_widget" in self.v:
            self.v["parent_widget"].configure(values=vals)

    def _refresh_candidates(self):
        self.ctree.delete(*self.ctree.get_children())
        for i, c in enumerate(self.candidates):
            self.ctree.insert("", "end", iid=str(i), values=(
                c.get("raw_key") or c["source"], c["index"], c["dtype"], c["unique"],
                "、".join(c["samples"][:3]),
            ))

    def _select_key(self, key):
        if key in self.tree.get_children():
            self.tree.selection_set(key)
            self.tree.see(key)
            self._on_pick()

    def _on_pick(self):
        if self._loading:
            return
        sel = self.tree.selection()
        if not sel:
            return
        key = sel[0]
        if self._cur_key and key != self._cur_key:
            # 切换到另一个字段前，先把当前表单落到内存，避免编辑丢失
            old = self._cur_key
            if not self._collect_form():
                self.tree.selection_set(old)
                return
            # 位置输入可能改了排序，整表刷新后恢复选中
            self._loading = True
            try:
                self._refresh_tree()
                if key in self.tree.get_children():
                    self.tree.selection_set(key)
                    self.tree.see(key)
            finally:
                self._loading = False
        f = next((x for x in self.fields if x["key"] == key), None)
        if f is None:
            return
        self._cur_key = key
        self._loading = True
        try:
            self.v["source"].set(f["source"])
            self.v["key"].set(f["key"])
            self.v["label"].set(f["label"])
            self.v["control"].set(control_label(f["control"]))
            self.v["order"].set(visible_positions(self.fields).get(f["key"], "—"))
            self.v["option_mode"].set(option_mode_label(f["option_mode"]))
            self.v["parent"].set("（无）" if not f["parent"] else
                                 next((f"{x['key']} · {x['label']}" for x in self.fields
                                       if x["key"] == f["parent"]), "（无）"))
            self.v["empty_label"].set(f.get("empty_label") or "")
            self.v["visible"].set(f["visible"])
            self.v["required"].set(f["required"])
            self.v["fuzzy"].set(f["fuzzy"])
            self.v["pinyin"].set(f["pinyin"])
            self.v["table_visible"].set(f["table_visible"])
            d = f["default"]
            if f["control"] == "multi_select":
                text = "、".join(d) if isinstance(d, list) else ""
            elif f["control"] == "date_range":
                text = f"{d.get('from', '')}~{d.get('to', '')}" if isinstance(d, dict) else ""
            else:
                text = str(d or "")
            self.v["default"].set(text)
            self.txt_custom.delete("1.0", "end")
            self.txt_custom.insert("1.0", "\n".join(f.get("custom_options") or []))
        finally:
            self._loading = False

    def _place_at(self, index, key):
        """把字段放到筛选栏第 index 个位置（0 基，只数可见字段），返回它的新 order。"""
        visible = sorted((f for f in self.fields if f["visible"]),
                         key=lambda f: (f["order"], f["label"]))
        cur = next((i for i, f in enumerate(visible) if f["key"] == key), None)
        if cur is None:
            return next(f["order"] for f in self.fields if f["key"] == key)
        index = max(0, min(index, len(visible) - 1))
        if index == cur:
            return visible[cur]["order"]
        moving = visible.pop(cur)
        visible.insert(index, moving)
        for i, f in enumerate(visible):
            f["order"] = position_to_order(i)
        return moving["order"]

    def _order_from_form(self, old, visible):
        """「位置（行-列）」输入 → order。隐藏字段不占位置，保持原 order。"""
        text = self.v["order"].get().strip()
        if not visible:
            if text not in ("", "—", "-"):
                return old["order"], "隐藏字段不占筛选栏位置：请先勾选「在筛选栏显示」"
            return old["order"], ""
        if text in ("", "—", "-"):
            # 刚从隐藏改成显示：沿用原 order，由排列决定最终位置
            return old["order"], ""
        try:
            index = parse_position(text)
        except ValueError as e:
            return old["order"], str(e)
        return self._place_at(index, old["key"]), ""

    def _collect_form(self) -> bool:
        if not self._cur_key or self._loading:
            return True
        idx = next((i for i, f in enumerate(self.fields)
                    if f["key"] == self._cur_key), None)
        if idx is None:
            return True
        old = self.fields[idx]
        # 下拉框显示中文说明，落配置前换回内部值（旧配置兼容）
        ctrl = control_value(self.v["control"].get())
        parent = self.v["parent"].get()
        parent = None if parent.startswith("（无）") else parent.split(" · ", 1)[0]
        default_text = self.v["default"].get().strip()
        if ctrl == "multi_select":
            default = [x.strip() for x in default_text.replace("，", "、").replace(",", "、")
                       .split("、") if x.strip()]
        elif ctrl == "date_range":
            a, _, b = default_text.partition("~")
            default = {"from": a.strip(), "to": b.strip()}
        else:
            default = default_text
        custom = [x.strip() for x in self.txt_custom.get("1.0", "end").splitlines()
                  if x.strip()]
        new_source = self.v["source"].get().strip()
        # 真实读取键默认跟着 source 改名；重名列（raw_source 是「列名#2」）保持不变
        raw_source = old.get("raw_source") or old.get("source") or new_source
        if new_source and raw_source == (old.get("source") or ""):
            raw_source = new_source
        visible = self.v["visible"].get()
        f = normalize_field({
            "source": new_source,
            "raw_source": raw_source,
            "key": self.v["key"].get(),
            "label": self.v["label"].get(),
            "control": ctrl,
            "visible": visible,
            "order": old["order"],
            "default": default,
            "required": self.v["required"].get(),
            "fuzzy": self.v["fuzzy"].get(),
            "pinyin": self.v["pinyin"].get(),
            "option_mode": option_mode_value(self.v["option_mode"].get()),
            "custom_options": custom,
            "parent": parent,
            "table_visible": self.v["table_visible"].get(),
            "empty_label": self.v["empty_label"].get(),
            "always_all": old.get("always_all", False),
        }, fallback_order=old["order"])
        errs = validate_field(f, {x["key"] for x in self.fields})
        if errs:
            self.lbl_err.configure(text="；".join(errs))
            return False
        order, err = self._order_from_form(old, visible)
        if err:
            self.lbl_err.configure(text=err)
            return False
        f["order"] = order
        self.fields[idx] = f
        self.fields.sort(key=lambda x: (x["order"], x["label"]))
        self._cur_key = f["key"]
        return True

    def _move(self, step):
        if not self._collect_form() or not self._cur_key:
            return
        i = next((i for i, f in enumerate(self.fields)
                  if f["key"] == self._cur_key), None)
        if i is None:
            return
        j = i + step
        if not (0 <= j < len(self.fields)):
            return
        self.fields[i], self.fields[j] = self.fields[j], self.fields[i]
        for n, f in enumerate(self.fields):
            f["order"] = position_to_order(n)
        key = self.fields[j]["key"]
        self._refresh_tree()
        self._select_key(key)

    def _add_candidate(self, enable: bool):
        sel = self.ctree.selection()
        if not sel:
            self.lbl_err.configure(text="先在候选池里选一列")
            return
        c = self.candidates[int(sel[0])]
        if not self._collect_form():
            return
        probe = copy.deepcopy(self.cfg)
        probe["fields"] = self.fields
        f = candidate_field_for(c, probe)
        f["visible"] = enable
        f["order"] = position_to_order(len(self.fields))
        self.fields.append(normalize_field(f))
        raw_key = c.get("raw_key") or c["source"]
        self.candidates = [x for x in self.candidates
                           if (x.get("raw_key") or x["source"]) != raw_key]
        self._refresh_candidates()
        self._refresh_tree()
        self._select_key(f["key"])
        self.lbl_err.configure(text=f"已加入「{f['label']}」"
                                    f"{'并启用' if enable else '（隐藏）'}，保存后生效")

    def _restore_defaults(self):
        if not messagebox.askyesno("恢复默认",
                                   "恢复默认会把字段和全局设置全部还原（包括新表头字段）。"
                                   "继续？", parent=self):
            return
        d = default_config()
        self.fields = d["fields"]
        self.cfg = d
        self.candidates = candidate_columns(self.app.meta.get("column_meta", []), d)
        self._refresh_candidates()
        self._cur_key = None
        self._refresh_tree()
        self._load_global()
        self._select_key(self.fields[0]["key"])
        self.lbl_err.configure(text="已恢复默认，点「保存并应用」后生效")

    def _load_global(self):
        cfg = self.cfg
        self.g["pinyin_enabled"].set(bool(cfg.get("pinyin_enabled", True)))
        self.g["page_size"].set(str(cfg.get("page_size", 100)))
        self.g["search_fields"].set("，".join(cfg.get("search_fields") or []))
        ex = cfg.get("excel") or {}
        self.g["sheet"].set(str(ex.get("sheet") or ""))
        self.g["header_row"].set(str(ex.get("header_row") or 0))
        self.g["header_scan"].set(str(ex.get("header_scan") or 15))
        self.g["skip_rows"].set(str(ex.get("skip_rows") or 0))

    def _on_source_focus(self, _evt=None):
        """源列名输入框首次聚焦时提示一次：该字段直接读当前导入文件。"""
        if self._source_hint_shown or not self._cur_key:
            return
        f = next((x for x in self.fields if x["key"] == self._cur_key), None)
        if f is None:
            return
        header_keys = header_raw_keys(self.app.meta.get("column_meta", []))
        if not is_imported_field(f, header_keys):
            return
        self._source_hint_shown = True
        self.lbl_err.configure(
            text="提示：该字段来自当前导入文件，源列名必须与表头完全一致，"
                 "修改默认值/选项/联动前请确认。")

    def _confirm_imported_changes(self, changes) -> bool:
        """保存前确认：列出被改动的导入字段，点「确认继续保存」才继续。"""
        dlg = tk.Toplevel(self)
        dlg.title("确认修改导入字段")
        dlg.resizable(True, True)
        dlg.grab_set()

        body = ttk.Frame(dlg, padding=16)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text="该字段来自当前导入的 Excel/CSV 文件",
                  style="Title.TLabel").pack(anchor="w")
        detail = ("随意修改源列名、字段类型、默认值、选项或联动关系，"
                  "可能导致筛选异常或文件读取报错。\n\n"
                  "建议只修改显示名、位置等展示属性；源列名必须与文件表头完全一致。\n\n"
                  "本次被修改的字段：")
        ttk.Label(body, text=detail, wraplength=460, justify="left").pack(
            anchor="w", pady=(8, 4))
        names = "\n".join(f"· {c['label']}（{'、'.join(c['changed'])}）"
                          for c in changes)
        ttk.Label(body, text=names, wraplength=460, justify="left").pack(anchor="w")
        ttk.Label(body, text="确认继续保存？", style="Hint.TLabel").pack(
            anchor="w", pady=(10, 0))

        result = {"ok": False}

        def _ok():
            result["ok"] = True
            dlg.destroy()

        btns = ttk.Frame(body)
        btns.pack(fill="x", pady=(14, 0))
        ttk.Button(btns, text="确认继续保存", style="Big.TButton",
                   command=_ok).pack(side="right")
        ttk.Button(btns, text="取消返回", command=dlg.destroy).pack(
            side="right", padx=8)
        dlg.bind("<Escape>", lambda e: dlg.destroy())
        dlg.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - dlg.winfo_width()) // 2
        y = self.winfo_rooty() + (self.winfo_height() - dlg.winfo_height()) // 3
        dlg.geometry(f"+{max(0, x)}+{max(0, y)}")
        dlg.focus_set()
        self.wait_window(dlg)
        if self.winfo_exists():
            # 子窗口销毁会释放 grab，配置窗口要保持模态，否则能点到主界面
            self.grab_set()
        return result["ok"]

    def _save(self):
        if not self._collect_form():
            return
        keys = {f["key"] for f in self.fields}
        for f in self.fields:
            errs = validate_field(f, keys)
            if errs:
                self.lbl_err.configure(
                    text=f"字段「{f['label']}」：" + "；".join(errs))
                self._select_key(f["key"])
                return
        try:
            page_size = max(10, min(1000, int(self.g["page_size"].get())))
            header_row = max(0, int(self.g["header_row"].get() or 0))
            header_scan = max(1, min(200, int(self.g["header_scan"].get() or 15)))
            skip_rows = max(0, int(self.g["skip_rows"].get() or 0))
        except ValueError:
            self.lbl_err.configure(text="分页/表头行/扫描行数必须是整数")
            return
        search_fields = [x.strip() for x in self.g["search_fields"].get()
                         .replace("，", ",").split(",") if x.strip()]
        # 导入字段被改动时先确认；取消则完全不动配置文件，窗口保持打开
        changes = imported_field_changes(
            self._initial_fields, self.fields,
            self.app.meta.get("column_meta", []))
        if changes and not self._confirm_imported_changes(changes):
            self.lbl_err.configure(text="已取消保存，配置文件未改动")
            return
        cfg = {
            "version": self.cfg.get("version", 1),
            "pinyin_enabled": bool(self.g["pinyin_enabled"].get()),
            "page_size": page_size,
            "search_fields": search_fields,
            "excel": {
                "sheet": self.g["sheet"].get().strip(),
                "header_row": header_row,
                "header_scan": header_scan,
                "skip_rows": skip_rows,
            },
            "fields": [normalize_field(f, fallback_order=(i + 1) * 10)
                       for i, f in enumerate(self.fields)],
        }
        try:
            self.cfg = save_config(FILTER_CONFIG_PATH, cfg)
        except OSError as e:
            messagebox.showerror("保存失败", f"无法写入配置：\n{e}", parent=self)
            return
        self.saved = True
        self.destroy()


@dataclass(frozen=True)
class TaskSnapshot:
    """打印/PDF/PNG 任务开始时的不可变输入快照。

    worker 只读这里的内容，不再回读 ``self._current_template()`` /
    ``self._template_for_row()`` / ``self._renderer_for_row()``，因此任务
    运行期间切换模板、尺寸或导入新文件都不会影响正在生成的那一批。
    字段名以 ``frozen=True`` 锁死，内部字典也只在本类构造时写入。
    """

    items: tuple
    template: dict
    row_templates: dict          # 稳定行键 -> 该行实际使用的模板
    renderers: dict              # 稳定行键 -> 任务 DPI 渲染器
    low_renderers: dict          # 稳定行键 -> 二维码预校验渲染器（按打印机 dpi）
    override_keys: frozenset     # 使用单行覆盖模板的行键
    base_renderer: object
    dpi: int                     # 任务 DPI（预览/审核/PDF/PNG 用，默认模板 dpi）
    print_dpi: int               # 实际发送用：自动识别到的打印机物理 dpi
    sheet_enabled: bool
    capacity: int
    geometry: dict
    label_w: int
    label_h: int
    sheet_name: str
    header_row: int
    source_path: str
    export_ctx: dict | None
    row_count: int
    audit_seq: int
    template_sig: str
    audit_sig: str

    def row_key(self, row: dict) -> str:
        """稳定行键：工作表 + Excel 行号，与字典对象身份无关。"""
        return f"{self.sheet_name}:{int(row.get('row') or 0)}"

    def renderer_for(self, row: dict):
        return self.renderers[self.row_key(row)]

    def low_renderer_for(self, row: dict):
        return self.low_renderers[self.row_key(row)]

    def template_for(self, row: dict) -> dict:
        return self.row_templates[self.row_key(row)]

    def has_override(self, row: dict) -> bool:
        return self.row_key(row) in self.override_keys


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        # 显式加载应用图标：concept-01 的 ICO/PNG。失败只 warning，不影响启动。
        self.app_icon = apply_app_icon(self)
        # 固定 96dpi 文字缩放：高 DPI 屏幕下避免控件按物理像素放大，
        # 使 1100x700 等目标分辨率的布局保持一致（纯视觉设置，不影响业务逻辑）。
        try:
            self.tk.call("tk", "scaling", 1.0)
        except tk.TclError:
            pass
        self.title(f"资产标签打印工具 · v{APP_VERSION}")
        self.geometry("1260x800")
        self.minsize(1100, 700)

        self.cfg = load_app_config()
        self.label_override_cfg = load_label_overrides()
        self.filter_cfg, self._filter_warn = ensure_config(FILTER_CONFIG_PATH)
        self.template_cfg, self._template_warn = lt.load_config(
            TEMPLATE_CONFIG_PATH)
        self.fields = sorted_fields(self.filter_cfg)
        self.state = default_state(self.fields)
        self.active_template_id = (
            self.cfg.get("active_template_id")
            or self.template_cfg["active_template_id"])
        if not any(t["id"] == self.active_template_id
                   for t in self.template_cfg["templates"]):
            self.active_template_id = self.template_cfg["active_template_id"]
        self.active_template = lt.get_template(
            self.template_cfg, self.active_template_id)

        self.rows = []                   # 全量数据
        self.view = []                   # 当前筛选后展示的（全部结果，不只是当前页）
        self._in_filter = False          # 防止筛选内部改值又把筛选递归调一遍
        self._setting_ui = False
        self.meta = {}
        self.file_path = ""
        self._template_auto_layout_pending = False
        self.import_required_fields = []
        self._preview_cache = {}         # row -> (PhotoImage, verify)
        self._preview_img = None
        self._preview_sel_pos = 0
        self._keep_preview_pos = False
        self._preview_render_meta = {}
        self._print_thread = None
        self._loading_thread = None
        self._task_running = False        # 打印/PDF/PNG/审核任务进行中
        self._task_progress = None
        self._help_dialog = None
        self._layout_audit_thread = None
        self._layout_audit_seq = 0
        self._layout_audit_results = []
        self._layout_audit_total = 0
        self._layout_audit_template_sig = None
        self._layout_audit_completed_sig = None
        self._primary_key_audit_cache = None
        self._primary_key_audit_sig = None
        self._stop_flag = threading.Event()
        self._ui_q = queue.Queue()
        # 启动恢复与自动保存会话（session.json）
        self._import_origin = {}
        self._session_save_after_id = None
        self._session_save_error = None
        self._pending_restore = None
        self._restore_after_id = None
        self._restore_token = 0
        self._restore_active = False
        # 搜索联想
        self._sug = None                 # 候选列表（主窗口内 place，建一次反复用）
        self._sug_lb = None
        self._sug_items = []             # 当前候选 [(值, 类型)]
        self._sug_sel = 0
        self._sug_pool = []              # 候选池，随筛选联动重建
        # 筛选输入框联想（只服务模糊匹配的 input，独立于工具栏搜索联想）
        self._fsug = None
        self._fsug_lb = None
        self._fsug_items = []
        self._fsug_sel = 0
        self._fsug_key = None
        self._fsug_ent = None
        self._panels = []                # 多选面板，点别处一起收起
        # 筛选控件与分页
        self.controls = {}               # key -> {kind, frame, var, box}
        self.page = 1
        self.page_info = fe.paginate([], 1, 100)
        self._page_indices = []
        self._sel = set()                # 选中项在 self.view 里的下标（跨页保留）
        self._suppress_sel = False
        self._table_fields = []
        self._filter_collapsed = False
        self._filter_row = None
        self._action_row = None
        self._filter_layout_after = None
        self._filter_columns = 0
        self._filter_cell_width = 0
        self._c3_buttons = []            # Canvas 模切按钮，供统一挂悬浮说明

        self._build_ui()
        self._update_template_controls()
        self._rebuild_filter_controls()
        self._configure_tree_columns()
        attach_tooltip(
            self.tree,
            "资产数据表：第一列是序号，其余列由筛选配置决定。"
            "单击选择行，Ctrl 或 Shift 可多选；选中结果会同步到标签预览。")
        attach_tooltip(
            self.cv,
            "标签预览区域：显示当前选中资产。预览与 PNG、PDF 和打印共用同一渲染器。")
        attach_tooltip(
            self.txt,
            "运行日志：显示导入、读取、审核、导出、打印和错误信息，便于追踪任务结果。")
        attach_tooltip(self.btn_help, APP_HELP["帮助"], wraplength=380)
        attach_tooltip(
            self.lbl_identity,
            "当前系统归属与版本：显示医院、科室和程序版本号。"
            "反馈问题时请同时提供这里显示的版本号。",
            wraplength=380)
        attach_interactive_tooltips(
            self, APP_HELP,
            "修改后观察资产列表或标签预览；涉及打印的配置通常需要重新审核后生效。")
        # Canvas 按钮不是 Tk 标准 Button 类，按文字补挂主界面悬浮说明。
        for button in self._c3_buttons:
            text = str(button.cget("text") or "")
            detail = APP_HELP.get(text)
            if detail:
                attach_tooltip(button, detail, wraplength=380)
        self.bind_all("<Button-1>", self._sug_global_click, add="+")
        self.bind_all("<Button-1>", self._fsug_global_click, add="+")
        self.bind_all("<F1>", self._open_help_event, add="+")
        self._refresh_printers()
        self.protocol("WM_DELETE_WINDOW", self._on_app_close)
        self._poll_id = self.after(80, self._poll_ui)
        if self._filter_warn:
            self.log("[配置] " + self._filter_warn)
        if self._template_warn:
            self.log("[模板] " + self._template_warn)

    def destroy(self):
        for attr in ("_poll_id", "_session_save_after_id"):
            ident = getattr(self, attr, None)
            if ident:
                try:
                    self.after_cancel(ident)
                except tk.TclError:
                    pass
                setattr(self, attr, None)
        super().destroy()

    # ------------------------------------------------------------ 界面 ----
    def _c3_button(self, parent, text, command=None, kind="normal",
                   width=None, state="normal"):
        """主界面统一使用 Canvas 模切按钮（C3 按钮优化版）。"""
        widget = ui_controls.DieCutButton(
            parent, text, command, kind=kind, width=width, state=state)
        self._c3_buttons.append(widget)
        return widget

    def _build_ui(self):
        # 共享主题统一负责配色、字体与三类按钮；此处不再单独指定 vista。
        ui_theme.apply_theme(self)

        # ---- 顶部：选文件 ----
        top = ttk.Frame(self, padding=(12, 8, 12, 4))
        top.pack(fill="x")
        top_right = ttk.Frame(top)
        top_right.pack(side="right")
        self.btn_layout_audit = self._c3_button(
            top_right, "标签样式全量审核",
            self.open_layout_audit_results, state="disabled")
        self.btn_layout_audit.pack(side="right", padx=(0, 8))
        self.btn_help = self._c3_button(
            top_right, "帮助", self.open_help, width=6)
        self.btn_help.pack(side="right", padx=(8, 0))
        self.lbl_identity = ttk.Label(
            top_right, text=APP_IDENTITY, style="Identity.TLabel")
        self.lbl_identity.pack(side="right")
        self.btn_choose_file = self._c3_button(
            top, "选择 Excel 文件…", self.choose_file, kind="primary")
        self.btn_choose_file.pack(side="left")
        self.lbl_file = ttk.Label(top, text="未选择文件", style="Title.TLabel")
        self.lbl_file.pack(side="left", padx=12)
        self.lbl_meta = ttk.Label(top, text="", style="Hint.TLabel")
        self.lbl_meta.pack(side="left", padx=4)

        # ---- 标签尺寸与模板：尺寸变化会重新选择并渲染对应模板 ----
        design = ttk.Frame(self, padding=(12, 0, 12, 4))
        design.pack(fill="x")
        ttk.Label(design, text="标签尺寸").pack(side="left")
        self.var_label_size = tk.StringVar()
        self.cb_label_size = ttk.Combobox(
            design, textvariable=self.var_label_size, width=18,
            state="readonly",
            values=[lt.preset_size_label(k) for k in lt.PRESET_ORDER]
            + ["自定义"])
        self.cb_label_size.pack(side="left", padx=(4, 14))
        self.cb_label_size.bind("<<ComboboxSelected>>",
                                self._on_label_size_changed)
        ttk.Label(design, text="当前模板").pack(side="left")
        self.var_template_name = tk.StringVar()
        self.cb_template_name = ttk.Combobox(
            design, textvariable=self.var_template_name, width=24,
            state="readonly")
        self.cb_template_name.pack(side="left", padx=(4, 8))
        self.cb_template_name.bind("<<ComboboxSelected>>",
                                   self._on_template_changed)
        self.btn_template_config = self._c3_button(
            design, "模板设置…", self.open_template_config)
        self.btn_template_config.pack(side="left")
        self.lbl_template_meta = ttk.Label(design, text="", style="Hint.TLabel")
        self.lbl_template_meta.pack(side="left", padx=12)
        ttk.Label(design, text="拼音：xxk = 信息科",
                  style="Hint.TLabel").pack(side="right", padx=(0, 4))

        # ---- 中部：列表 + 预览 ----
        mid = ttk.Frame(self, padding=(12, 0, 12, 0))
        # mid 在底部操作区构建完成后再 pack：让底部与日志优先获得高度，
        # 1100x700 下不被挤出窗口。控件几何和事件绑定均保持不变。

        left = ttk.Frame(mid)
        self._left = left

        # 搜索行
        bar1 = ttk.Frame(left)
        bar1.pack(fill="x", pady=(0, 2))
        self._bar1 = bar1
        self._search_wrapped = False
        self._search_layout_after = None
        self._search_retries = 0
        # 搜索框横向铺满标签与按钮组之间的全部空间；按钮组宽度按筛选网格
        # 最后一列的实际宽度对齐（见 _relayout_search_bar），不再固定字符宽。
        self._search_actions = ttk.Frame(bar1)
        self._search_action_row = ttk.Frame(bar1)
        self._search_label = ttk.Label(bar1, text="搜索")
        self._search_label.pack(side="left")
        self.var_search = tk.StringVar()
        self.var_search.trace_add("write", lambda *a: self.apply_filter())
        self.ent_search = ttk.Entry(bar1, textvariable=self.var_search)
        self.btn_filter_config = self._c3_button(
            self._search_actions, "筛选配置…", self.open_filter_config)
        self.btn_collapse = self._c3_button(
            self._search_actions, "收起筛选", self._toggle_filters, width=9)
        # 三列网格：按钮 | 固定小间距 | 按钮。两个按钮列同组 uniform，
        # 始终等宽分摊最后一列，不再左右各贴一边留出大块空白。
        self._search_actions.columnconfigure(0, weight=1, uniform="searchbtn")
        self._search_actions.columnconfigure(
            1, weight=0, minsize=fl.BUTTON_GAP_PX)
        self._search_actions.columnconfigure(2, weight=1, uniform="searchbtn")
        self._search_actions.rowconfigure(0, weight=1)
        self.btn_collapse.grid(row=0, column=0, sticky="nsew")
        self.btn_filter_config.grid(row=0, column=2, sticky="nsew")
        # 记录按钮组自然尺寸：窄窗口换行时按自然宽度摆放，避免被压扁裁切。
        self._search_actions_natural_size = self._measure_search_actions()
        # pack 顺序：标签 → 按钮组（贴右，留出与网格相同的列距）→ 搜索框。
        self._search_actions.pack(side="right", padx=(0, fl.CELL_COL_GAP_PX))
        self.ent_search.pack(side="left", fill="x", expand=True,
                             padx=(4, fl.CELL_COL_GAP_PX))
        bar1.bind("<Configure>", self._on_search_resize, add="+")
        self.ent_search.bind("<KeyRelease>", self._sug_on_key)
        self.ent_search.bind("<Down>", lambda e: self._sug_move(1))
        self.ent_search.bind("<Up>", lambda e: self._sug_move(-1))
        self.ent_search.bind("<Return>", self._sug_on_return)
        self.ent_search.bind("<Escape>", lambda e: (self._sug_hide(), "break")[1])
        self.ent_search.bind("<FocusOut>", lambda e: self.after(140, self._sug_maybe_hide))

        # 动态筛选行：按实际可用宽度自动换行，不使用横向滚动。
        # 视口高度最多 3 行；行数超出时只在筛选区域右侧出现竖向滚动条。
        self._filter_row = ttk.Frame(left)
        self._filter_row.pack(fill="x", pady=(0, 3))
        self.filter_view = ttk.Frame(self._filter_row)
        self.filter_view.pack(fill="x")
        self.filter_view.pack_propagate(False)
        self.filter_canvas = tk.Canvas(
            self.filter_view, highlightthickness=0, bd=0,
            background=ui_theme.PAPER, height=fl.viewport_height(1))
        self.filter_scroll = ttk.Scrollbar(
            self.filter_view, orient="vertical",
            command=self.filter_canvas.yview)
        self.filter_canvas.configure(yscrollcommand=self.filter_scroll.set)
        self.filter_canvas.pack(side="left", fill="both", expand=True)
        self._filter_scroll_visible = False
        self._search_gutter = 0
        self.filter_inner = ttk.Frame(self.filter_canvas)
        self._filter_window = self.filter_canvas.create_window(
            (0, 0), window=self.filter_inner, anchor="nw")
        self.filter_inner.bind("<Configure>", self._on_filter_resize)
        self.filter_inner.bind("<Configure>",
                               self._sync_filter_scrollregion, add="+")
        self.filter_canvas.bind("<Configure>",
                                self._on_filter_canvas_configure)
        # 筛选区滚动条同样默认隐藏，鼠标进入筛选网格且超过 3 行时才显示。
        self._filter_scroll_binder = ui_controls.AutoHideScrollbarBinder(
            self.filter_canvas, self.filter_scroll)

        # 操作 + 分页行
        action = ttk.Frame(left)
        action.pack(fill="x", pady=(0, 3))
        self._action_row = action
        self._c3_button(action, "清空", self.clear_filters,
                        width=6).pack(side="left", padx=(0, 4))
        self._c3_button(action, "全选结果", self.select_all,
                        width=8).pack(side="left")
        self._c3_button(action, "反选结果", self.invert_select,
                        width=8).pack(side="left", padx=(4, 0))
        self.lbl_sel = ttk.Label(action, text="已选 0 台", style="Hint.TLabel")
        self.lbl_sel.pack(side="left", padx=10)

        self._c3_button(action, "下一页",
                        lambda: self._change_page(1),
                        width=7).pack(side="right")
        self.lbl_page = ttk.Label(action, text="1/1", style="Hint.TLabel")
        self.lbl_page.pack(side="right", padx=6)
        self._c3_button(action, "上一页",
                        lambda: self._change_page(-1),
                        width=7).pack(side="right")
        self.var_page_size = tk.StringVar(value=str(self.filter_cfg["page_size"]))
        cb_size = ttk.Combobox(action, textvariable=self.var_page_size, width=5,
                               values=list(PAGE_CHOICES), state="readonly")
        cb_size.pack(side="right", padx=(4, 8))
        cb_size.bind("<<ComboboxSelected>>", lambda e: self._on_page_size())
        ttk.Label(action, text="每页", style="Hint.TLabel").pack(side="right")
        self.lbl_count = ttk.Label(action, text="", style="Hint.TLabel")
        self.lbl_count.pack(side="right", padx=12)

        # 数据表：左侧冻结区 + 右侧滚动区，表头带冻结按钮和列宽拖拽
        wrap = ttk.Frame(left)
        wrap.pack(fill="both", expand=True)
        self.tree_wrap = wrap
        self.tree = ft.FrozenTreeview(
            wrap, height=9, selectmode="extended",
            on_layout_change=self._on_table_layout_changed)
        self.tree.pack(fill="both", expand=True)
        self.tree.tag_configure("warn", foreground="#b00020")
        self.tree.bind("<<TreeviewSelect>>", self.on_select)

        # 右侧预览（先占位，保证 1280 窄屏下不被列表挤掉）
        # 右栏内容改用滚动容器：窗口变矮时字段明细可滚动查看，不再被裁切。
        right = ttk.Frame(mid, padding=(12, 0, 0, 0))
        right.pack(side="right", fill="y")
        left.pack(side="left", fill="both", expand=True)
        rc = tk.Canvas(right, highlightthickness=0, bd=0,
                       background=ui_theme.PAPER, width=PREVIEW_W + 26)
        rsb = ttk.Scrollbar(right, orient="vertical", command=rc.yview)
        rc.pack(side="left", fill="both", expand=True)
        rc.configure(yscrollcommand=rsb.set)
        self._right_scrollbar = ui_controls.AutoHideScrollbarBinder(rc, rsb)
        rinner = ttk.Frame(rc, padding=(0, 0, 4, 0))
        rc.create_window((0, 0), window=rinner, anchor="nw")
        rinner.bind("<Configure>",
                    lambda _e: rc.configure(scrollregion=rc.bbox("all")))
        rc.bind("<MouseWheel>",
                lambda e: rc.yview_scroll(int(-1 * (e.delta / 120)), "units"))
        self._right_canvas = rc
        ttk.Label(rinner, text="标签预览", style="Title.TLabel").pack(anchor="w")
        self.cv = tk.Canvas(rinner, width=PREVIEW_W, height=PREVIEW_H,
                            bg=ui_theme.SUNKEN, highlightthickness=1,
                            highlightbackground=ui_theme.BORDER_STRONG)
        self.cv.pack(pady=(6, 6))
        nav = ttk.Frame(rinner)
        nav.pack(fill="x", pady=(0, 4))
        self.btn_prev_preview = self._c3_button(
            nav, "上一张", lambda: self._change_preview_selection(-1),
            width=7)
        self.btn_prev_preview.pack(side="left")
        self.lbl_preview_nav = ttk.Label(nav, text="未选择", style="Hint.TLabel")
        self.lbl_preview_nav.pack(side="left", expand=True)
        self.btn_next_preview = self._c3_button(
            nav, "下一张", lambda: self._change_preview_selection(1),
            width=7)
        self.btn_next_preview.pack(side="right")
        self.lbl_qr = ttk.Label(rinner, text="—", style="Hint.TLabel")
        self.lbl_qr.pack(anchor="w")

        det = ttk.LabelFrame(rinner, text="字段", padding=8)
        det.pack(fill="both", expand=True, pady=(8, 0))
        self.det = {}
        for i, key in enumerate(("科室", "名称", "型号", "入账日期", "财政编号", "资产编号")):
            ttk.Label(det, text=key, style="Hint.TLabel").grid(
                row=i, column=0, sticky="nw", padx=(0, 6), pady=1)
            v = ttk.Label(det, text="", wraplength=250, justify="left",
                          font=ui_theme.FONT_BODY)
            v.grid(row=i, column=1, sticky="w", pady=1)
            self.det[key] = v
        ttk.Label(rinner, text="预览与打印共用同一模板和渲染器；"
                              "字段样式、二维码和拆行规则由模板决定。",
                  style="Hint.TLabel", wraplength=PREVIEW_W - 20,
                  justify="left").pack(anchor="w", pady=(8, 0))

        # ---- 底部：打印 ----
        bot = ttk.Frame(self, padding=(12, 6, 12, 8))
        bot.pack(side="bottom", fill="x")
        row1 = ttk.Frame(bot)
        row1.pack(fill="x")
        ttk.Label(row1, text="打印机").pack(side="left")
        self.var_printer = tk.StringVar(value=self.cfg.get("printer", DEFAULT_PRINTER))
        self.cb_printer = ttk.Combobox(row1, textvariable=self.var_printer,
                                       width=24, state="readonly")
        self.cb_printer.pack(side="left", padx=(4, 4))
        self.cb_printer.bind("<<ComboboxSelected>>", self._on_printer_changed)
        self._c3_button(row1, "刷新", self._refresh_printers,
                        width=6).pack(side="left")

        guard_saved = self.cfg.get("verify_qr_before_print", True)
        self.var_guard = tk.BooleanVar(
            value=guard_saved if isinstance(guard_saved, bool) else True)
        self.btn_stop = self._c3_button(
            row1, "停止", self.stop_print, kind="danger", width=8,
            state="disabled")
        self.btn_stop.pack(side="right", padx=(6, 0))
        self.btn_all = self._c3_button(
            row1, "打印全部结果", lambda: self.start_print(False),
            kind="primary")
        self.btn_all.pack(side="right", padx=(6, 0))
        self.btn_sel = self._c3_button(
            row1, "打印选中", lambda: self.start_print(True),
            kind="primary")
        self.btn_sel.pack(side="right", padx=(6, 0))
        self.btn_png = self._c3_button(row1, "导出 PNG…", self.export_png)
        self.btn_png.pack(side="right", padx=(6, 0))

        row2 = ttk.Frame(bot)
        row2.pack(fill="x", pady=(6, 0))
        self.pb = ttk.Progressbar(row2, mode="determinate", length=380)
        self.pb.pack(side="left")
        self.lbl_status = ttk.Label(row2, text="就绪", style="Hint.TLabel")
        self.lbl_status.pack(side="left", padx=10)
        ttk.Checkbutton(row2, text="打印前校验二维码",
                        variable=self.var_guard,
                        command=self._on_guard_toggled).pack(side="left", padx=12)

        # 日志
        self.txt = tk.Text(self, height=3, font=ui_theme.FONT_SMALL,
                           wrap="word", bg=ui_theme.SURFACE, relief="flat", highlightthickness=1,
                           highlightbackground=ui_theme.BORDER_STRONG)
        self.txt.pack(side="bottom", fill="x", padx=12, pady=(0, 8))
        self.txt.configure(state="disabled")

        # 底部已占位，中部再取剩余空间；窗口变小时先压缩列表而非裁掉操作区。
        mid.pack(fill="both", expand=True)

    # -------------------------------------------------- 标签尺寸与模板 ----
    def _current_template(self) -> dict:
        self.active_template = lt.get_template(
            self.template_cfg, self.active_template_id)
        return self.active_template

    def _make_renderer(self, template: dict | None = None,
                       dpi: int | None = None) -> LabelRenderer:
        """预览、PDF、PNG、打印统一从这里构造渲染器。"""
        return LabelRenderer(template=template or self._current_template(),
                             dpi=dpi)

    def _override_scope_key(self) -> str:
        return os.path.abspath(self.file_path) if self.file_path else ""

    def _override_row_key(self, row: dict) -> str:
        return f"{self.meta.get('sheet', '')}:{int(row.get('row') or 0)}"

    def label_override(self, row: dict) -> dict | None:
        scope = self.label_override_cfg.get("files", {}).get(
            self._override_scope_key(), {})
        template = scope.get(self._override_row_key(row))
        return lt.normalize_template(template) if template else None

    def _has_saved_label_override(self, row: dict) -> bool:
        try:
            return self.label_override(row) is not None
        except Exception:
            return False

    def _save_label_overrides_or_warn(self, action: str) -> bool:
        """原子保存单行模板覆盖；失败弹窗并返回 False，调用方回滚内存。"""
        try:
            save_label_overrides(self.label_override_cfg)
            return True
        except Exception as e:                       # noqa: BLE001
            self.log(f"[单标签模板] {action}保存失败：{e}")
            self.status(f"单标签模板未保存：{action}失败")
            try:
                messagebox.showerror(
                    "单标签模板未保存",
                    f"{action}未能写入 label-overrides.json：\n{e}\n\n"
                    "本次修改只在当前窗口有效，重启后会丢失。",
                    parent=self)
            except Exception:
                pass
            return False

    def save_label_override(self, row: dict, template: dict):
        scope_key = self._override_scope_key()
        files = self.label_override_cfg.setdefault("files", {})
        scope = files.setdefault(scope_key, {})
        base = self._current_template()
        # 单标签覆盖只改版式与样式，保持批次纸张尺寸/DPI一致。
        template = copy.deepcopy(template)
        for key in ("width_mm", "height_mm", "margin_mm", "dpi", "sheet"):
            template[key] = copy.deepcopy(base[key])
        template["name"] = f"单独标签 · 第 {row.get('row', '')} 行"
        template = lt.normalize_template(template, base.get("preset"))
        row_key = self._override_row_key(row)
        previous = scope.get(row_key)
        scope[row_key] = template
        if not self._save_label_overrides_or_warn("保存单独标签模板"):
            # 写盘失败：回滚内存，避免界面显示“已保存”但磁盘没有。
            if previous is None:
                scope.pop(row_key, None)
            else:
                scope[row_key] = previous
            return False
        self._preview_cache.clear()
        self._reset_layout_audit()
        return True

    def clear_label_override(self, row: dict):
        scope_key = self._override_scope_key()
        scope = self.label_override_cfg.get("files", {}).get(scope_key, {})
        row_key = self._override_row_key(row)
        previous = scope.pop(row_key, None)
        if previous is not None \
                and not self._save_label_overrides_or_warn("清除单独标签模板"):
            scope[row_key] = previous
            return False
        self._preview_cache.clear()
        self._reset_layout_audit()
        return True

    def _template_for_row(self, row: dict) -> dict:
        return self.label_override(row) or self._current_template()

    def _renderer_for_row(self, row: dict,
                          dpi: int | None = None) -> LabelRenderer:
        return LabelRenderer(template=self._template_for_row(row), dpi=dpi)

    def _build_task_snapshot(self, items, dpi: int | None = None,
                             printer_dpi: int | None = None) -> TaskSnapshot:
        """冻结本次任务的模板、单行覆盖、渲染器、纸张几何与审核签名。

        只在任务开始时调用一次；之后 worker 只读返回的快照。
        ``dpi`` 是任务输出分辨率（模板/PDF/PNG），``printer_dpi`` 是自动识别
        到的打印机物理分辨率（发送与二维码预校验按它渲染）。
        """
        template = copy.deepcopy(self._current_template())
        sheet = template.get("sheet") or {}
        sheet_enabled = bool(sheet.get("enabled"))
        task_dpi = int(dpi or template.get("dpi") or VERIFY_DPI)
        send_dpi = int(printer_dpi or dpi or VERIFY_DPI)
        base_renderer = self._make_renderer(template, task_dpi)
        base_low = (base_renderer if task_dpi == send_dpi
                    else self._make_renderer(template, send_dpi))
        geometry = base_renderer.sheet_geometry()
        capacity = max(1, int(lt.sheet_capacity(template)))
        meta = self.meta or {}
        sheet_name = str(meta.get("sheet") or "")
        header_row = int(meta.get("header_row") or 0)
        row_templates, renderers, low_renderers, override_keys = (
            {}, {}, {}, set())
        for item in items:
            key = f"{sheet_name}:{int(item.get('row') or 0)}"
            override = self.label_override(item)
            if override:
                # 单行覆盖必须是独立副本，不能被后续修改影响。
                row_template = copy.deepcopy(override)
                row_templates[key] = row_template
                renderers[key] = self._make_renderer(row_template, task_dpi)
                low_renderers[key] = (
                    renderers[key] if task_dpi == send_dpi
                    else self._make_renderer(row_template, send_dpi))
                override_keys.add(key)
            else:
                # 未覆盖行共用快照里的全局模板/渲染器，避免上千行重复拷贝。
                row_templates[key] = template
                renderers[key] = base_renderer
                low_renderers[key] = base_low
        return TaskSnapshot(
            items=tuple(items),
            template=template,
            row_templates=row_templates,
            renderers=renderers,
            low_renderers=low_renderers,
            override_keys=frozenset(override_keys),
            base_renderer=base_renderer,
            dpi=task_dpi,
            print_dpi=send_dpi,
            sheet_enabled=sheet_enabled,
            capacity=capacity,
            geometry=geometry,
            label_w=int(base_renderer.W),
            label_h=int(base_renderer.H),
            sheet_name=sheet_name,
            header_row=header_row,
            source_path=(os.path.abspath(self.file_path)
                         if self.file_path else ""),
            export_ctx=self._unapproved_export_context(),
            row_count=len(self.rows or []),
            audit_seq=int(self._layout_audit_seq),
            template_sig=self._layout_template_signature(template),
            audit_sig=self._audit_signature(template))

    def _task_start_invalid_reason(self, snapshot: TaskSnapshot) -> str:
        """任务启动瞬间再核对一次完整审核签名（含数据行集合）。"""
        if self._audit_signature() != snapshot.audit_sig:
            return "审核已失效：任务开始时模板/单标签模板/数据与审核时不一致"
        return ""

    def _task_invalid_reason(self, snapshot: TaskSnapshot) -> str:
        """任务运行中检查审核是否失效；空串表示仍可继续。"""
        if int(self._layout_audit_seq) != snapshot.audit_seq:
            return "审核已失效：任务开始后审核状态被重置"
        if self._layout_template_signature() != snapshot.template_sig:
            return "审核已失效：任务开始后模板或单标签模板被修改"
        if len(self.rows or []) != snapshot.row_count:
            return "审核已失效：任务开始后数据行发生变化"
        return ""

    def _render_sheet_for_rows(self, items: list, geometry: dict,
                               capacity: int, label_w: int, label_h: int,
                               renderer_for):
        """按调用方给定的几何/容量/渲染器绘制多联页。

        模板、容量、几何都由任务快照传入，函数内部不再读取任何实时状态。
        """
        if len(items) > capacity:
            # 宁可显式报错，也不静默丢弃超出容量的行。
            raise ValueError(
                f"多联页一次最多 {capacity} 张，收到 {len(items)} 张，"
                "已中止以避免静默少打。")
        page = Image.new(
            "RGB", (geometry["page_w"], geometry["page_h"]), "white")
        for index, item in enumerate(items):
            row_renderer = renderer_for(item)
            row_index, col = divmod(index, geometry["cols"])
            x = geometry["left"] + col * (label_w + geometry["gap_x"])
            y = geometry["top"] + row_index * (label_h + geometry["gap_y"])
            rendered = row_renderer.render(item)
            if rendered.size != (label_w, label_h):
                rendered = rendered.resize(
                    (label_w, label_h), Image.LANCZOS)
            page.paste(rendered, (x, y))
        return page

    def _auto_layout_template(self, template: dict, row: dict) -> dict:
        """按当前字段生成运行时初版自由布局，不立即改磁盘模板文件。"""
        template = copy.deepcopy(template)
        for field in template.get("fields") or []:
            for role in ("label", "value"):
                box = field.setdefault(f"{role}_box", {})
                box["x_mm"] = None
                box["y_mm"] = None
                if role == "value":
                    box["width_mm"] = None
        template["free_layout"] = False
        template["qr"].update({
            "position": "bottom_right", "x_mm": None, "y_mm": None})
        template = lt.normalize_template(template, template.get("preset"))
        renderer = LabelRenderer(template=template)
        components = renderer.component_boxes(row)
        # 编号区在自由布局里按字号折行，坐标要用自由布局的真实占位，
        # 否则长财政编号折成两行后会压住下面的资产编号。
        components.update(renderer.free_code_component_boxes(row))
        for field in template["fields"]:
            if not field.get("visible"):
                continue
            for role in ("label", "value"):
                pixels = components.get(f"{role}:{field['key']}")
                if not pixels:
                    continue
                box = field.setdefault(f"{role}_box", {})
                box["x_mm"] = pixels[0] / renderer.dpi * 25.4
                box["y_mm"] = pixels[1] / renderer.dpi * 25.4
        template["free_layout"] = True
        return lt.normalize_template(template, template.get("preset"))

    def _store_runtime_template(self, template: dict):
        self.template_cfg["templates"] = [
            template if item["id"] == template["id"] else item
            for item in self.template_cfg["templates"]
        ]
        self.active_template = template

    def _update_template_controls(self):
        template = self._current_template()
        self.active_template_id = template["id"]
        self.template_cfg["active_template_id"] = template["id"]
        self.var_template_name.set(template["name"])
        self.cb_template_name.configure(
            values=[t["name"] for t in self.template_cfg["templates"]])
        preset = template.get("preset")
        size_text = (lt.preset_size_label(preset)
                     if preset in lt.PRESETS else "自定义")
        self.var_label_size.set(size_text)
        self.lbl_template_meta.configure(
            text=(f"{template['width_mm']:.1f}×{template['height_mm']:.1f}mm"
                  f" · {template['dpi']}dpi · 版本 {template['revision']}"))
        self.title(
            f"资产标签打印工具 · v{APP_VERSION} · "
            f"{template['width_mm']:g}×{template['height_mm']:g}mm")

    def _selected_context(self) -> tuple:
        rows = self._selected_rows() if hasattr(self, "view") else []
        if not rows:
            return "", ""
        row = rows[min(self._preview_sel_pos, len(rows) - 1)]
        asset_type = (row.get("cat") or (row.get("raw") or {}).get(
            "资产分类代码") or "")
        return str(row.get("dept_raw") or row.get("dept") or ""), asset_type

    def _show_printer_advice(self, template: dict | None = None):
        title, body = lt.format_printer_advice(template or self._current_template())
        messagebox.showinfo(title, body, parent=self)

    def _on_label_size_changed(self, _evt=None):
        if self._task_busy_block("修改标签尺寸"):
            self._update_template_controls()
            return
        key = lt.size_key_for_label(self.var_label_size.get())
        if key == "custom":
            self.var_label_size.set("自定义")
            self.open_template_config()
            if _evt is not None:
                self._show_printer_advice()
            return
        dept, asset_type = self._selected_context()
        template = lt.choose_template(
            self.template_cfg, key, dept, asset_type)
        if template.get("preset") != key:
            messagebox.showinfo(
                "没有可用模板",
                f"尺寸「{lt.preset_size_label(key)}」下没有模板，"
                "请在「模板设置」中复制并保存一套该尺寸模板。")
            self._update_template_controls()
            return
        rows = self._selected_rows() or list(self.view)
        if rows and self._template_auto_layout_pending:
            template = self._auto_layout_template(template, rows[0])
            self._template_auto_layout_pending = False
        self._store_runtime_template(copy.deepcopy(template))
        self.active_template_id = template["id"]
        self.active_template = template
        self.template_cfg["active_template_id"] = template["id"]
        self.cfg["active_template_id"] = template["id"]
        self._persist_app_config("切换模板")
        self._update_template_controls()
        self._preview_cache.clear()
        self.on_select()
        self._reset_layout_audit()
        self.status("尺寸已切换，请确认标签显示字段和排版后点击"
                    "「标签样式全量审核」")
        if _evt is not None:
            self._show_printer_advice(template)

    def _on_template_changed(self, _evt=None):
        if self._task_busy_block("切换模板"):
            self._update_template_controls()
            return
        name = self.var_template_name.get()
        template = next(
            (t for t in self.template_cfg["templates"] if t["name"] == name),
            None)
        if template is None:
            return
        rows = self._selected_rows() or list(self.view)
        if rows and self._template_auto_layout_pending:
            template = self._auto_layout_template(template, rows[0])
            self._template_auto_layout_pending = False
        self._store_runtime_template(copy.deepcopy(template))
        self.active_template_id = template["id"]
        self.active_template = template
        self.template_cfg["active_template_id"] = template["id"]
        self.cfg["active_template_id"] = template["id"]
        self._persist_app_config("切换模板")
        self._update_template_controls()
        self._preview_cache.clear()
        self.on_select()
        self._reset_layout_audit()
        self.status("模板已切换，请确认标签显示字段和排版后点击"
                    "「标签样式全量审核」")
        if _evt is not None:
            self._show_printer_advice(template)

    def _available_label_fields(self) -> list:
        """把当前导入表头转成模板可勾选字段，标准列与原始列都保留。"""
        out, seen = [], set()
        standard_labels = {
            "dept": "科室", "name": "名称", "model": "型号",
            "date": "入账日期", "cz": "财政编号", "zc": "资产编号",
        }
        for key, label in standard_labels.items():
            out.append({"key": key, "label": label, "source": label,
                        "raw_key": "", "kind": "standard", "qr_only": False})
            seen.add(key)
        for column in self.meta.get("column_meta", []):
            raw_key = str(column.get("raw_key") or column.get("source") or "")
            if not raw_key:
                continue
            standard_key = column.get("key")
            key = standard_key if standard_key else f"raw:{raw_key}"
            if key in seen:
                if standard_key in standard_labels:
                    item = next(x for x in out if x["key"] == standard_key)
                    item["source"] = column.get("source") or item["source"]
                    item["raw_key"] = raw_key
                continue
            seen.add(key)
            out.append({
                "key": key,
                "label": ((column.get("source") or raw_key)
                          if standard_key else raw_key),
                "source": column.get("source") or raw_key,
                "raw_key": raw_key,
                "kind": "standard" if standard_key else "raw",
                "qr_only": False,
            })
        out.extend([
            {"key": "hospital", "label": "医院抬头", "source": "医院抬头",
             "raw_key": "", "kind": "header", "qr_only": True},
            {"key": "asset_tag", "label": "固定资产标识",
             "source": "固定资产标识", "raw_key": "", "kind": "header",
             "qr_only": True},
        ])
        return out

    def open_template_config(self):
        if self._task_busy_block("修改模板设置"):
            return
        prior_audit_state = self.btn_layout_audit.cget("state")
        self.btn_layout_audit.configure(state="disabled")
        selected = self._selected_rows()
        sample = selected[self._preview_sel_pos] if selected else (
            self.view[0] if self.view else None)
        auto_layout = self._template_auto_layout_pending
        try:
            dlg = LabelTemplateDialog(
                self, self.template_cfg, self.active_template_id,
                available_fields=self._available_label_fields(),
                sample_row=sample, auto_layout=auto_layout,
                all_rows=self.rows, source_path=self.file_path,
                sheet_name=self.meta.get("sheet", ""),
                header_row=int(self.meta.get("header_row") or 0))
        except Exception:
            self.btn_layout_audit.configure(state=prior_audit_state)
            raise
        if auto_layout:
            self._template_auto_layout_pending = False
        try:
            self.wait_window(dlg)
        except Exception:
            self.btn_layout_audit.configure(state=prior_audit_state)
            raise
        if dlg.result_config is None:
            self.btn_layout_audit.configure(state=prior_audit_state)
            return
        try:
            self.template_cfg = lt.save_config(
                TEMPLATE_CONFIG_PATH, dlg.result_config)
        except Exception as e:                       # noqa: BLE001 - 盘满/只读
            messagebox.showerror(
                "保存失败",
                f"无法写入模板配置（已保留原配置）：\n{e}", parent=self)
            self.btn_layout_audit.configure(state=prior_audit_state)
            return
        self.active_template_id = self.template_cfg["active_template_id"]
        self.cfg["active_template_id"] = self.active_template_id
        self._persist_app_config("保存模板")
        self._preview_cache.clear()
        self._update_template_controls()
        self.on_select()
        self.log(f"[模板] 已保存 {TEMPLATE_CONFIG_PATH}")
        self._reset_layout_audit()
        self.btn_layout_audit.configure(
            text="标签样式审核中…", state="disabled")
        self.after_idle(
            lambda: self.start_layout_audit(auto_open=False))

    @staticmethod
    def _logo_content_signature(template: dict | None) -> str:
        """Logo 内容哈希：同尺寸同 mtime 的替换也要让旧审核失效。"""
        logo = (template or {}).get("logo") or {}
        path = str(logo.get("path") or "")
        if not logo.get("visible") or not path:
            return ""
        try:
            with open(path, "rb") as f:
                return hashlib.sha256(f.read()).hexdigest()
        except OSError:
            return "missing"

    def _overrides_signature(self) -> str:
        """当前文件范围内的单行模板规范化内容，参与审核签名。"""
        cfg = getattr(self, "label_override_cfg", None) or {}
        scope = (cfg.get("files") or {}).get(self._override_scope_key(), {})
        normalized = {}
        for key in sorted(scope):
            try:
                normalized[key] = lt.normalize_template(scope[key])
            except Exception:
                normalized[key] = repr(scope[key])
        return json.dumps(normalized, ensure_ascii=False, sort_keys=True)

    def _data_signature(self) -> str:
        """工作表、表头行与数据行集合的稳定签名。"""
        meta = self.meta or {}
        digest = hashlib.sha256()
        digest.update((self.file_path or "").encode("utf-8"))
        digest.update(
            f"|{meta.get('sheet', '')}|{int(meta.get('header_row') or 0)}|"
            .encode("utf-8"))
        for row in self.rows or []:
            digest.update(
                f"{row.get('row')}|{row.get('cz')}|{row.get('zc')}|"
                f"{row.get('name')}\n".encode("utf-8"))
        return digest.hexdigest()

    def _layout_template_signature(self, template: dict | None = None) -> str:
        """模板签名：全局模板 + 单行覆盖 + Logo 内容哈希。

        单行覆盖模板和 Logo 内容都参与渲染，因此都必须让旧审核失效。
        """
        data = template or self._current_template()
        return "|".join([
            json.dumps(data, ensure_ascii=False, sort_keys=True),
            self._overrides_signature(),
            self._logo_content_signature(data),
        ])

    def _audit_signature(self, template: dict | None = None) -> str:
        """审核签名：模板/覆盖/Logo + 数据行集合，覆盖实际渲染输入。"""
        return (self._layout_template_signature(template)
                + "|data:" + self._data_signature())

    def _reset_layout_audit(self):
        self._layout_audit_seq += 1
        self._layout_audit_results = []
        self._layout_audit_template_sig = None
        self._layout_audit_completed_sig = None
        self._primary_key_audit_cache = None
        self._primary_key_audit_sig = None
        if hasattr(self, "btn_layout_audit"):
            self.btn_layout_audit.configure(
                text="标签样式全量审核",
                state="normal" if self.rows else "disabled")

    def open_layout_audit_results(self):
        if not self.rows:
            messagebox.showinfo("没有数据", "请先导入资产表。")
            return
        if self._task_busy_block("重新审核标签样式"):
            return
        # 只有“已完成”的审核结果且模板/覆盖/Logo/数据都没变时才复用；
        # 保存模板或换图后必须重新逐行计算，不能拿旧结果充数。
        signature = self._audit_signature()
        if self._layout_audit_results \
                and signature == self._layout_audit_completed_sig:
            self._open_layout_audit_dialog()
            return
        self.start_layout_audit(auto_open=True)

    def start_layout_audit(self, auto_open: bool = True):
        if not self.rows:
            return
        if self._task_busy_block("重新审核标签样式"):
            return
        template = copy.deepcopy(self._current_template())
        rows = list(self.rows)
        scope = self.label_override_cfg.get("files", {}).get(
            self._override_scope_key(), {})
        overrides = {}
        for key, value in scope.items():
            try:
                overrides[key] = lt.normalize_template(value)
            except Exception:
                continue

        def template_for_row(row):
            return overrides.get(self._override_row_key(row), template)

        resolver = template_for_row if overrides else None
        # 审核也是任务：清掉上一次任务残留的停止标志，避免刚开始就被判停。
        self._stop_flag.clear()
        self._layout_audit_seq += 1
        token = self._layout_audit_seq
        signature = self._audit_signature(template)
        self._layout_audit_template_sig = signature
        self._layout_audit_completed_sig = None
        self._layout_audit_results = []
        self.btn_layout_audit.configure(
            text="标签样式审核中…", state="disabled")
        self.pb.configure(maximum=len(rows), value=0)
        self.status(f"正在审核全部 {len(rows)} 张标签…")
        self._show_task_progress(
            "标签样式全量审核", f"正在审核 {len(rows)} 张标签…",
            total=len(rows))
        # 审核也属于任务：同一时间不允许改模板/尺寸/导入/再开审核。
        self._set_busy(True)

        def worker():
            try:
                results = audit_label_layouts(
                    rows, template,
                    progress=lambda done, total, issue_count: self._ui_q.put(
                        ("layout_audit_progress",
                         (done, total, issue_count))),
                    should_stop=lambda: (
                        token != self._layout_audit_seq
                        or self._stop_flag.is_set()),
                    template_for_row=resolver)
                if token != self._layout_audit_seq \
                        or self._stop_flag.is_set():
                    # 已停止/已重置：部分结果不能当作“审核完成”。
                    return
                self._ui_q.put(
                    ("layout_audit_done",
                     (token, template, len(rows), results, auto_open)))
            except Exception as e:
                self._ui_q.put(("layout_audit_error", (token, str(e))))

        self._layout_audit_thread = threading.Thread(
            target=worker, daemon=True)
        self._layout_audit_thread.start()

    def _open_layout_audit_dialog(self):
        if not self._layout_audit_results:
            return
        dlg = LayoutAuditDialog(
            self, self._current_template(), self._layout_audit_results,
            self._layout_audit_total,
            available_fields=self._available_label_fields(),
            get_override=self.label_override,
            save_override=self.save_label_override,
            clear_override=self.clear_label_override)
        self.wait_window(dlg)
        self.after(80, lambda: self.start_layout_audit(auto_open=False))

    def _finish_layout_audit(self, token, template, total, results,
                             auto_open):
        if token != self._layout_audit_seq:
            # 审核已被重置/停止：结果作废，绝不标记为当前审核。
            return
        self._set_busy(False)
        completed_sig = self._audit_signature(template)
        if completed_sig != self._audit_signature():
            # 审核期间模板/覆盖/Logo/数据被改动，结果与当前输入不一致。
            self._layout_audit_results = []
            self._layout_audit_completed_sig = None
            self._layout_audit_template_sig = None
            self._close_task_progress()
            self.btn_layout_audit.configure(
                text="标签样式全量审核",
                state="normal" if self.rows else "disabled")
            self.status("审核期间输入已变更，审核结果作废，请重新审核")
            self.log("[标签样式全量审核] 审核期间模板/数据被修改，"
                     "本次结果作废，未标记为当前审核。")
            return
        self._layout_audit_results = list(results)
        self._layout_audit_total = total
        self._layout_audit_template_sig = completed_sig
        self._layout_audit_completed_sig = completed_sig
        self.pb.configure(value=total)
        self._update_task_progress(total, total)
        self._close_task_progress()
        if results:
            self.btn_layout_audit.configure(
                text=f"标签样式审核（问题 {len(results)}）", state="normal")
            self.status(f"审核完成：{len(results)}/{total} 张标签存在版式问题")
            self.log(f"[标签样式全量审核] {len(results)}/{total} 张有问题，"
                     "可点击审核按钮逐个查看。")
            if auto_open:
                self.after_idle(self._open_layout_audit_dialog)
        else:
            self.btn_layout_audit.configure(
                text="标签样式全量审核", state="normal")
            self.status(f"审核完成：全部 {total} 张标签版面通过")
            self.log(f"[标签样式全量审核] 全部 {total} 张标签版面通过。")

    # ------------------------------------------------------ 动态筛选栏 ----
    def _toggle_filters(self, schedule_save: bool = True):
        if self._filter_collapsed:
            self._filter_row.pack(fill="x", pady=(0, 4), before=self._action_row)
            self.btn_collapse.configure(text="收起筛选")
            # 重新显示后按当前行列恢复 3 行视口与滚动条状态。
            self.after_idle(self._apply_filter_viewport)
        else:
            self._filter_row.pack_forget()
            self.btn_collapse.configure(text="展开筛选")
        self._filter_collapsed = not self._filter_collapsed
        if schedule_save:
            self._schedule_session_save()

    def _on_search_resize(self, _event=None):
        """搜索行宽度变化后决定按钮是否整体换行（不缩小搜索框）。"""
        self._search_retries = 0
        if self._search_layout_after is not None:
            try:
                self.after_cancel(self._search_layout_after)
            except tk.TclError:
                pass
        self._search_layout_after = self.after(
            60, self._relayout_search_bar)

    def _relayout_search_bar(self):
        """搜索框与按钮组按筛选网格的实际列宽重新对齐。

        宽屏四列时：搜索框右边缘对齐倒数第二列的控件右边，按钮组占满最后
        一列，组内两个按钮等宽分摊该列，中间只保留固定小间距。最后一列窄到
        按钮放不下时，按钮组整体换到下一行，搜索框铺满整行。
        """
        self._search_layout_after = None
        try:
            available = self._bar1.winfo_width()
            label_width = self._search_label.winfo_reqwidth()
            entry_min = self.ent_search.winfo_reqwidth()
        except (tk.TclError, AttributeError):
            return
        if available <= 1:
            return
        target = self._search_actions_target_width()
        actions_min = self._measure_search_actions()[0]
        # 网格单元格可能还停留在缩放前的宽度：按容器宽度估算的应有宽度
        # 不一致时说明布局尚未完成，稍后再量一次（有限次，避免死循环）。
        inner_width = self.filter_inner.winfo_width()
        expected = None
        columns = max(1, self._filter_columns)
        if self._filter_columns and inner_width > 1:
            expected = max(1, (inner_width - fl.CELL_COL_GAP_PX * columns)
                           // columns)
        if expected is not None and abs(target - expected) > 1:
            self._search_retries += 1
            if self._search_retries <= 10:
                self._search_layout_after = self.after(
                    80, self._relayout_search_bar)
        else:
            self._search_retries = 0
        # 标签 + 输入框左间距 + 最小搜索框 + 右间距 + 按钮组 + 列距
        needed = (label_width + 4 + entry_min + fl.CELL_COL_GAP_PX + target
                  + fl.CELL_COL_GAP_PX)
        # 最后一列连两个按钮的自然宽度都放不下时才换行，避免文字被截断。
        too_narrow = target < actions_min
        if available < needed or too_narrow:
            if not self._search_wrapped:
                self._search_actions.pack_forget()
                self._size_search_actions(None)
                self._search_action_row.pack(side="bottom", fill="x",
                                             pady=(3, 0),
                                             padx=(0, self._search_gutter))
                self._search_actions.pack(in_=self._search_action_row,
                                          side="right",
                                          padx=(0, fl.CELL_COL_GAP_PX))
                # 搜索框最后 pack，换行时只占第一行，不会压住按钮行。
                self._pack_search_entry()
                self._search_wrapped = True
        else:
            if self._search_wrapped:
                self._search_actions.pack_forget()
                self._search_action_row.pack_forget()
                self._search_actions.pack(
                    in_=self._bar1, side="right",
                    padx=(0, fl.CELL_COL_GAP_PX))
                self._pack_search_entry()
                self._search_wrapped = False
            self._size_search_actions(target)

    def _pack_search_entry(self):
        """重新 pack 搜索框，使它始终排在按钮组之后，按剩余空间拉伸。"""
        self.ent_search.pack_forget()
        self.ent_search.pack(side="left", fill="x", expand=True,
                             padx=(4, fl.CELL_COL_GAP_PX))

    def _measure_search_actions(self):
        """按钮组自然尺寸：两个按钮取较大请求宽度，等宽后加固定间距。"""
        widths = [w.winfo_reqwidth()
                  for w in (self.btn_collapse, self.btn_filter_config)]
        heights = [w.winfo_reqheight()
                   for w in (self.btn_collapse, self.btn_filter_config)]
        return (2 * max(widths) + fl.BUTTON_GAP_PX, max(heights))

    def _search_actions_target_width(self):
        """按钮组目标宽度：筛选网格最后一列单元格的实际宽度。"""
        natural = self._search_actions_natural_size[0]
        columns = self._filter_columns
        if columns <= 0 or not self.controls:
            return natural
        for entry in self.controls.values():
            info = entry["frame"].grid_info()
            try:
                column = int(info.get("column", -1))
            except (TypeError, ValueError):
                continue
            if column == columns - 1:
                width = entry["control_wrap"].winfo_width()
                if width > 1:
                    return width
        # 界面尚未完成布局时按网格宽度均分估算，不写死具体像素。
        inner_width = self.filter_inner.winfo_width()
        if inner_width > 1:
            return max(1, (inner_width - fl.CELL_COL_GAP_PX * columns)
                       // columns)
        return natural

    def _size_search_actions(self, width):
        """固定按钮组宽度以占满最后一列；width 为 None 时还原自然宽度。"""
        try:
            # 按钮由 grid 管理，尺寸传播必须用 grid_propagate 才能关掉。
            if width is None:
                self._search_actions.grid_propagate(True)
                self._search_actions.configure(width=0)
                self._search_actions.columnconfigure(
                    1, minsize=fl.BUTTON_GAP_PX)
            else:
                # 间距在 6~7px 之间微调，让扣除间距后的宽度能被 2 整除，
                # 两个按钮才能严格等宽（奇数宽时多出的 1px 给间距）。
                gap = fl.BUTTON_GAP_PX
                if (int(width) - gap) % 2:
                    gap += 1
                self._search_actions.columnconfigure(1, minsize=gap)
                # 高度按组内按钮的实际请求高度取，避免拿到未布局时的 1px。
                height = max(
                    [self._search_actions_natural_size[1]]
                    + [child.winfo_reqheight()
                       for child in self._search_actions.winfo_children()])
                self._search_actions.grid_propagate(False)
                self._search_actions.configure(width=int(width),
                                               height=height)
        except tk.TclError:
            pass

    def _set_search_gutter(self, gutter):
        """滚动条出现时给搜索行右侧留出同宽空位，保持顶部对齐基准不变。"""
        gutter = max(0, int(gutter or 0))
        if gutter == self._search_gutter:
            return
        self._search_gutter = gutter
        try:
            self._bar1.pack_configure(padx=(0, gutter))
            if self._search_wrapped:
                self._search_action_row.pack_configure(padx=(0, gutter))
        except tk.TclError:
            return
        self._on_search_resize()

    def _filter_available_width(self):
        """筛选网格可用宽度（含滚动条槽位，避免显隐导致列数来回抖动）。"""
        width = self.filter_view.winfo_width()
        if width <= 1:
            width = self.filter_inner.winfo_width()
        if width <= 1:
            try:
                width = self._left.winfo_width() - 24
            except (tk.TclError, AttributeError):
                width = 880
        if width <= 1:
            width = 880
        return width

    def _on_filter_resize(self, _event=None):
        """窗口宽度变化后重新计算列数，合并短时间内的连续事件。"""
        if self._filter_layout_after is not None:
            try:
                self.after_cancel(self._filter_layout_after)
            except tk.TclError:
                pass
        self._filter_layout_after = self.after(
            60, self._relayout_filter_controls)

    def _relayout_filter_controls(self):
        self._filter_layout_after = None
        if not self.controls:
            return
        columns = fl.columns_for_width(self._filter_available_width())
        # 单元格宽度按画布实际宽度均分并写成整数列宽：uniform 自动分配会
        # 让同一行的控件出现 1px 差异，这里直接算好，保证全表同宽。
        inner_width = self.filter_inner.winfo_width()
        if inner_width <= 1:
            inner_width = max(1, self._filter_available_width()
                              - fl.CELL_COL_GAP_PX)
        cell = max(fl.MIN_CELL_WIDTH_PX,
                   (inner_width - fl.CELL_COL_GAP_PX * columns) // columns)
        if columns != self._filter_columns:
            old_columns = max(self._filter_columns, columns)
            for col in range(old_columns):
                active = col < columns
                self.filter_inner.columnconfigure(
                    col, weight=0, uniform="",
                    minsize=cell + fl.CELL_COL_GAP_PX if active else 0)
            for i, field in enumerate(
                    sorted_fields(self.filter_cfg, visible_only=True)):
                entry = self.controls[field["key"]]
                row, col = fl.grid_position(i, columns)
                # 每列右侧都留同一间距，所有单元格宽度才能完全一致。
                entry["frame"].grid(row=row, column=col, sticky="nsew",
                                    padx=(0, fl.CELL_COL_GAP_PX),
                                    pady=(0, fl.CELL_ROW_GAP_PX))
            self._filter_columns = columns
        elif cell != self._filter_cell_width:
            for col in range(columns):
                self.filter_inner.columnconfigure(
                    col, minsize=cell + fl.CELL_COL_GAP_PX)
        self._filter_cell_width = cell
        # 依据当前列数重新计算 3 行视口高度与滚动条状态。
        self._apply_filter_viewport()
        # 搜索行右侧让出「滚动条 + 取整余量」，按钮右边缘才与网格右边缘齐平。
        grid_width = columns * (cell + fl.CELL_COL_GAP_PX)
        try:
            gutter = int(self.filter_view.winfo_width()) - grid_width
        except tk.TclError:
            gutter = 0
        self._set_search_gutter(max(0, gutter))
        # 列数或单元格宽度变化后重新测量搜索行，保证顶部按钮组仍贴合最后一列。
        self.after_idle(self._relayout_search_bar)

    # -- 筛选视口：最多 3 行 + 右侧竖向滚动条 --
    def _on_filter_canvas_configure(self, event):
        """视口宽度变化时让网格跟着拉伸，并重算列数。"""
        try:
            self.filter_canvas.itemconfigure(
                self._filter_window, width=max(1, int(event.width)))
        except tk.TclError:
            return
        self._sync_filter_scrollregion()
        self._on_filter_resize()

    def _sync_filter_scrollregion(self, _event=None):
        try:
            self.filter_canvas.configure(
                scrollregion=self.filter_canvas.bbox("all") or (0, 0, 0, 0))
        except tk.TclError:
            pass

    def _filter_row_span(self):
        """实际单行高度（字段名 + 控件 + 行距），随系统字体缩放变化。"""
        for entry in self.controls.values():
            frame_h = entry["frame"].winfo_height()
            if frame_h > 1:
                return frame_h + fl.CELL_ROW_GAP_PX
        return fl.CELL_HEIGHT_PX + fl.CELL_ROW_GAP_PX

    def _apply_filter_viewport(self):
        """按当前行列设置视口高度；超过 3 行时显示右侧竖向滚动条。"""
        if not self.controls:
            return
        columns = max(1, self._filter_columns)
        total_rows = fl.row_count(len(self.controls), columns)
        rows = fl.visible_rows(total_rows)
        # 按实测行高算 3 行视口，避免字体实际高度小于设计值时露出第 4 行。
        height = max(1, rows * self._filter_row_span())
        try:
            self.filter_view.configure(height=height)
            self.filter_canvas.configure(height=height)
        except tk.TclError:
            return
        need = fl.needs_scroll(total_rows)
        if need != self._filter_scroll_visible:
            self._filter_scroll_visible = need
            if not need:
                self.filter_canvas.yview_moveto(0)
        # 滚动条本身仍由 binder 覆盖显示，这里只更新溢出状态。
        self._filter_scroll_binder.refresh()
        self._sync_filter_scrollregion()

    def _on_filter_wheel(self, event):
        """滚轮只在筛选视口内滚动；到顶/底后吞掉事件，不带动主资产表。"""
        if self._filter_scroll_visible:
            step = 0
            delta = getattr(event, "delta", 0) or 0
            if delta:
                step = -1 if delta > 0 else 1
            elif getattr(event, "num", None) == 4:
                step = -1
            elif getattr(event, "num", None) == 5:
                step = 1
            if step:
                self.filter_canvas.yview_scroll(step * 3, "units")
        return "break"

    def _bind_filter_wheel(self, widget):
        """给筛选区每个子控件绑定滚轮，避免事件冒泡到主资产表。

        配置重建会反复调用本方法，容器控件会一直存活：已经绑定过的控件跳过，
        否则一次滚轮会按重建次数重复滚动。
        """
        if not widget.bind("<MouseWheel>"):
            for sequence in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
                widget.bind(sequence, self._on_filter_wheel, add="+")
        for child in widget.winfo_children():
            self._bind_filter_wheel(child)

    def _rebuild_filter_controls(self):
        for p in self._panels:
            try:
                if p.box is not None:
                    p.box.destroy()
            except tk.TclError:
                pass
        self._panels = []
        self._sug_hide()
        self._fsug_hide()
        for child in self.filter_inner.winfo_children():
            child.destroy()
        self.controls = {}
        self.fbox = {}
        self._filter_columns = 0
        # 字段名在上、控件在下：每格统一 34px 控件外框和固定行距。
        for f in sorted_fields(self.filter_cfg, visible_only=True):
            fr = tk.Frame(self.filter_inner, background=ui_theme.PAPER)
            label = f["label"] + (" *" if f["required"] else "")
            ttk.Label(
                fr, text=label, anchor="w", style="Hint.TLabel",
                font=ui_theme.FONT_SMALL, foreground=ui_theme.INK_MUTED,
                background=ui_theme.PAPER,
            ).pack(fill="x", pady=(0, fl.LABEL_CONTROL_GAP_PX))
            control_wrap = tk.Frame(
                fr, background=ui_theme.PAPER, height=fl.CONTROL_HEIGHT_PX)
            control_wrap.pack(fill="x")
            control_wrap.pack_propagate(False)
            key = f["key"]
            ctrl = f["control"]
            entry = {
                "kind": ctrl, "frame": fr, "field": f,
                "control_wrap": control_wrap,
            }
            if ctrl == "multi_select":
                fb = FilterBox(control_wrap, "", ALL_TEXT, 1,
                               lambda k=key: self._on_filter_change(k),
                               self, field=f)
                fb.pack(fill="both", expand=True)
                entry["box"] = fb
                self.fbox[key] = fb
            elif ctrl == "select":
                var = tk.StringVar(value=ALL_TEXT)
                sel = ui_controls.SelectField(
                    control_wrap, values=[ALL_TEXT], textvariable=var)
                sel.pack(fill="both", expand=True)
                sel.bind("<<ComboboxSelected>>",
                         lambda e, k=key: self._on_filter_change(k))
                entry["var"] = var
                entry["widget"] = sel
            elif ctrl == "date_range":
                v1, v2 = tk.StringVar(), tk.StringVar()
                date_field = ui_controls.DateRangeField(
                    control_wrap, vars=(v1, v2))
                date_field.pack(fill="both", expand=True)
                v1.trace_add("write", lambda *a, k=key: self._on_filter_change(k))
                v2.trace_add("write", lambda *a, k=key: self._on_filter_change(k))
                entry["vars"] = (v1, v2)
            else:
                var = tk.StringVar()
                field_input = ui_controls.InputField(
                    control_wrap, textvariable=var)
                field_input.pack(fill="both", expand=True)
                var.trace_add("write", lambda *a, k=key: self._on_filter_change(k))
                entry["var"] = var
                entry["widget"] = field_input.entry
                self._bind_fsug(field_input.entry, key)
            self.controls[key] = entry
        # 重建后从顶部开始看，滚轮绑定到新控件，再按新的行列重算视口。
        try:
            self.filter_canvas.yview_moveto(0)
        except tk.TclError:
            pass
        self._bind_filter_wheel(self._filter_row)
        self._relayout_filter_controls()
        self.after_idle(self._relayout_filter_controls)
        self._set_all_controls(self.state)
        attach_interactive_tooltips(
            self.filter_inner, APP_HELP,
            "该筛选项来自 Excel 表头。选择或输入条件后资产列表、分页和标签预览会立即更新。")

    def _on_filter_change(self, key):
        if self._in_filter or self._setting_ui:
            return
        if key in self.controls:
            self.state[key] = self._control_value(key)
        self.page = 1
        self.apply_filter()

    def _control_value(self, key):
        c = self.controls.get(key)
        if not c:
            return self.state.get(key)
        if c["kind"] == "multi_select":
            return list(c["box"].want())
        if c["kind"] == "select":
            v = c["var"].get()
            return "" if v == ALL_TEXT else v
        if c["kind"] == "date_range":
            return {"from": c["vars"][0].get().strip(),
                    "to": c["vars"][1].get().strip()}
        return c["var"].get().strip()

    def _set_control_value(self, key, value):
        c = self.controls.get(key)
        if not c:
            return
        self._setting_ui = True
        try:
            if c["kind"] == "multi_select":
                c["box"].vals = set(value or [])
                c["box"]._repaint()
            elif c["kind"] == "select":
                c["var"].set(value if value else ALL_TEXT)
            elif c["kind"] == "date_range":
                v = value if isinstance(value, dict) else {}
                c["vars"][0].set(v.get("from", ""))
                c["vars"][1].set(v.get("to", ""))
            else:
                c["var"].set(str(value or ""))
        finally:
            self._setting_ui = False

    def _set_all_controls(self, state):
        for key in self.controls:
            self._set_control_value(key, state.get(key))

    def _sync_state_from_controls(self):
        for key in self.controls:
            self.state[key] = self._control_value(key)

    # ------------------------------------------------------------ 日志 ----
    def log(self, msg):
        self.txt.configure(state="normal")
        self.txt.insert("end", msg + "\n")
        self.txt.see("end")
        self.txt.configure(state="disabled")

    def status(self, msg):
        self.lbl_status.configure(text=msg)

    def _show_task_progress(self, title: str, message: str,
                            total: int | None = None):
        self._close_task_progress()
        self._task_progress = TaskProgressDialog(
            self, title, message, total=total)

    def _update_task_progress(self, done: int | None = None,
                              total: int | None = None,
                              detail: str | None = None):
        if self._task_progress is not None:
            self._task_progress.set_progress(done, total, detail)

    def _close_task_progress(self):
        if self._task_progress is not None:
            try:
                self._task_progress.close()
            except tk.TclError:
                pass
            self._task_progress = None

    # ------------------------------------------------- 会话保存与恢复 ----
    def _on_printer_changed(self, _evt=None):
        printer = self.var_printer.get().strip()
        if printer and self.cfg.get("printer") != printer:
            self.cfg["printer"] = printer
            self._persist_app_config("保存打印机")

    def _on_guard_toggled(self):
        value = bool(self.var_guard.get())
        if self.cfg.get("verify_qr_before_print") != value:
            self.cfg["verify_qr_before_print"] = value
            self._persist_app_config("保存校验开关")

    def _build_session_snapshot(self) -> dict | None:
        if not self.file_path or not getattr(self, "rows", None) or not self.meta:
            return None
        origin = getattr(self, "_import_origin", None) or {}
        exclude_rows = []
        for value in origin.get("exclude_rows") or []:
            try:
                exclude_rows.append(int(value))
            except (TypeError, ValueError):
                continue
        try:
            sheet = str(origin.get("sheet") or self.meta.get("sheet") or "")
            header_row = int(origin.get("header_row")
                             or self.meta.get("header_row") or 0)
            skip_rows = int(origin.get("skip_rows") or 0)
        except (TypeError, ValueError):
            sheet, header_row, skip_rows = "", 0, 0
        return {
            "version": SESSION_VERSION,
            "file": {
                "path": os.path.abspath(self.file_path),
                "sheet": sheet,
                "header_row": header_row,
                "skip_rows": skip_rows,
                "exclude_rows": sorted(set(exclude_rows)),
                "required_fields": copy.deepcopy(
                    origin.get("required_fields") or []),
            },
            "filters": copy.deepcopy(self.state),
            "search": self.var_search.get() if hasattr(self, "var_search") else "",
            "table": self._table_layout_state(),
            "ui": {"filter_collapsed": bool(self._filter_collapsed)},
        }

    def _table_layout_state(self) -> dict:
        tree = getattr(self, "tree", None)
        if tree is None or not hasattr(tree, "layout_state"):
            return {}
        try:
            return tree.layout_state()
        except Exception:
            return {}

    def _on_table_layout_changed(self):
        """列宽拖动/冻结列变化后写入会话，重开时恢复。"""
        self._schedule_session_save()

    def _restore_session_ui(self, session: dict):
        table = session.get("table")
        if isinstance(table, dict) and table:
            try:
                self.tree.apply_layout_state(table)
            except Exception:
                pass
        collapsed = bool((session.get("ui") or {}).get("filter_collapsed"))
        if collapsed != bool(self._filter_collapsed):
            self._toggle_filters(schedule_save=False)

    def _save_session_now(self) -> bool:
        if self._session_save_after_id is not None:
            try:
                self.after_cancel(self._session_save_after_id)
            except tk.TclError:
                pass
            self._session_save_after_id = None
        snapshot = self._build_session_snapshot()
        if snapshot is None:
            return False
        try:
            save_session(snapshot)
        except Exception as e:
            message = str(e)
            if message != self._session_save_error:
                self._session_save_error = message
                try:
                    self.log(f"[恢复] 保存上次会话失败：{e}")
                except Exception:
                    pass
            return False
        self._session_save_error = None
        return True

    def _schedule_session_save(self, delay: int = 400):
        if not self.file_path or not getattr(self, "rows", None):
            return
        if self._session_save_after_id is not None:
            try:
                self.after_cancel(self._session_save_after_id)
            except tk.TclError:
                pass
            self._session_save_after_id = None
        try:
            self._session_save_after_id = self.after(
                delay, self._save_session_now)
        except tk.TclError:
            self._session_save_after_id = None

    def _on_app_close(self):
        self._save_session_now()
        try:
            printer = self.var_printer.get().strip()
            if printer:
                self.cfg["printer"] = printer
            if hasattr(self, "var_guard"):
                self.cfg["verify_qr_before_print"] = bool(self.var_guard.get())
            save_app_config(self.cfg)
        except Exception as e:
            try:
                self.log(f"[配置] 退出保存设置失败：{e}")
            except Exception:
                pass
        self.destroy()

    RESTORE_HINT = ("正在读取上次导入的 Excel 数据，请稍候…"
                    "如需改看别的表，直接点「选择 Excel 文件…」，"
                    "会自动停止恢复并改用新文件。")

    def schedule_session_restore(self, delay: int = 120):
        """主入口在没有命令行文件参数时调用：异步恢复上次导入与设置。"""
        session = load_session()
        if not session:
            return False
        path = str((session.get("file") or {}).get("path") or "")
        if not path:
            return False
        self._pending_restore = session
        self._restore_token += 1
        token = self._restore_token
        if self._restore_after_id is not None:
            try:
                self.after_cancel(self._restore_after_id)
            except tk.TclError:
                pass
            self._restore_after_id = None
        try:
            self._restore_after_id = self.after(
                delay, lambda: self._start_session_restore(token))
        except tk.TclError:
            self._restore_after_id = None
            return False
        return True

    def _cancel_session_restore(self, reason: str = "") -> bool:
        """停止等待中或正在进行的上次会话恢复；迟到的后台结果按令牌丢弃。"""
        active = bool(self._restore_active)
        pending = (self._pending_restore is not None
                   or self._restore_after_id is not None)
        if self._restore_after_id is not None:
            try:
                self.after_cancel(self._restore_after_id)
            except tk.TclError:
                pass
            self._restore_after_id = None
        self._pending_restore = None
        self._restore_token += 1
        self._restore_active = False
        if active:
            # 恢复线程仍在后台读盘也不等了：令牌已作废，结果不会再写入界面。
            self._loading_thread = None
            self._close_task_progress()
        if not (active or pending):
            return False
        self.log("[恢复] 已停止恢复上次导入的文件"
                 + (f"：{reason}" if reason else ""))
        if active:
            self.status("已停止恢复上次文件，正在改用新选择的文件")
        return True

    def _start_session_restore(self, token: int | None = None):
        self._restore_after_id = None
        if token is not None and token != self._restore_token:
            return
        session = self._pending_restore
        self._pending_restore = None
        if not session or self.file_path or getattr(self, "rows", None):
            return
        if not token:
            token = self._restore_token
        info = session.get("file") or {}
        path = str(info.get("path") or "")
        if not path or not os.path.isfile(path):
            self.log(f"[恢复] 上次导入的文件不存在：{path or '（空）'}，"
                     "请重新选择 Excel 文件。")
            self.status("上次导入文件不存在，请重新选择 Excel 文件")
            return
        if self._loading_thread and self._loading_thread.is_alive():
            self._pending_restore = session
            try:
                self._restore_after_id = self.after(
                    300, lambda: self._start_session_restore(token))
            except tk.TclError:
                self._restore_after_id = None
            return
        opts = self._excel_opts()
        if info.get("sheet"):
            opts["sheet"] = info["sheet"]
        if info.get("header_row"):
            try:
                opts["header_row"] = int(info["header_row"]) or None
            except (TypeError, ValueError):
                pass
        try:
            opts["skip_rows"] = int(info.get("skip_rows") or 0)
        except (TypeError, ValueError):
            opts["skip_rows"] = 0
        name = os.path.basename(path)
        self._restore_active = True
        self._show_task_progress("恢复上次导入",
                                 f"正在恢复上次导入的文件：{name}…")
        self._update_task_progress(detail=self.RESTORE_HINT)
        self.status(f"正在恢复上次导入：{name}…")

        def worker():
            try:
                rows, meta, notice = self._read_import_data(path, opts)
            except Exception as e:
                self._ui_q.put(("restore_error", (token, path, str(e))))
            else:
                self._ui_q.put((
                    "restore_done", (token, session, path, rows, meta, notice)))

        self._loading_thread = threading.Thread(target=worker, daemon=True)
        self._loading_thread.start()

    # -------------------------------------------------------- 文件读取 ----
    def choose_file(self):
        if self._task_busy_block("选择新文件"):
            return
        init = self.cfg.get("last_dir") or os.path.expanduser("~\\Desktop")
        p = filedialog.askopenfilename(
            title="选择这一批要打印的资产表",
            initialdir=init,
            filetypes=[("Excel / CSV", "*.xlsx *.xlsm *.csv"),
                       ("Excel 文件", "*.xlsx *.xlsm"),
                       ("CSV 文件", "*.csv"),
                       ("所有文件", "*.*")])
        if not p:
            return
        self.open_import_check(p)

    def open_import_check(self, path):
        """选文件后先开导入校验窗口；取消则完全不碰主数据表。"""
        if self._task_busy_block("导入新文件"):
            return
        try:
            sheets = ic.open_sheets(path)
        except Exception as e:
            self._load_fail(path, e)
            return
        dlg = ImportCheckDialog(self, path, sheets, self._excel_opts())
        self.wait_window(dlg)
        if not dlg.result:
            self.log(f"[取消] 未导入 {os.path.basename(path)}")
            return
        res = dlg.result
        # 新文件已确认导入：立刻停止上次会话的恢复，迟到的恢复结果不再写入界面
        self._cancel_session_restore(f"改用新文件 {os.path.basename(path)}")
        self._load_file_async(path, res)

    def _excel_opts(self) -> dict:
        ex = self.filter_cfg.get("excel") or {}
        return {
            "sheet": ex.get("sheet") or None,
            "header_row": int(ex.get("header_row") or 0) or None,
            "header_scan": int(ex.get("header_scan") or 15),
            "skip_rows": int(ex.get("skip_rows") or 0),
        }

    @staticmethod
    def _read_import_data(path, opts):
        notice = ""
        try:
            rows, meta = read_any_sheet(path, **opts)
        except Exception:
            if not opts.get("sheet"):
                raise
            opts2 = dict(opts, sheet=None)
            rows, meta = read_any_sheet(path, **opts2)
            notice = (
                f"[提示] 指定的工作表「{opts['sheet']}」不存在，已自动识别为"
                f"「{meta['sheet']}」，可在筛选配置里更正。")
        return rows, meta, notice

    def _load_file_async(self, path: str, result: dict):
        if self._restore_active:
            self._cancel_session_restore(
                f"改用新文件 {os.path.basename(path)}")
        if self._loading_thread and self._loading_thread.is_alive():
            messagebox.showinfo(
                "正在读取", "上一个 Excel 仍在后台读取，请稍候。", parent=self)
            return
        opts = self._excel_opts()
        opts["sheet"] = result.get("sheet")
        opts["header_row"] = int(result.get("header_row") or 0) or None
        opts["skip_rows"] = int(result.get("skip_rows") or 0)
        self._show_task_progress(
            "读取 Excel", f"正在后台读取 {os.path.basename(path)}…")

        def worker():
            try:
                rows, meta, notice = self._read_import_data(path, opts)
                self._ui_q.put((
                    "import_done", (path, rows, meta, notice, result)))
            except Exception as e:
                self._ui_q.put(("import_error", (path, str(e))))

        self._loading_thread = threading.Thread(target=worker, daemon=True)
        self._loading_thread.start()

    def load_file(self, path, reset_filters=True, sheet=None, header_row=None,
                  skip_rows=None, check_summary=None, exclude_rows=None,
                  required_fields=None, preloaded=None, restore_state=None,
                  restore_search=None, restored=False):
        opts = self._excel_opts()
        # 导入校验窗口确认的工作表/表头行只用于本次读取，不改写筛选配置
        if sheet is not None:
            opts["sheet"] = sheet
        if header_row is not None:
            opts["header_row"] = int(header_row) or None
        if skip_rows is not None:
            opts["skip_rows"] = int(skip_rows)
        if preloaded is None:
            try:
                rows, meta, notice = self._read_import_data(path, opts)
                if notice:
                    self.log(notice)
            except Exception as e:
                self._load_fail(path, e)
                return
        else:
            rows, meta = preloaded
        if not rows:
            reasons = meta.get("skipped_reasons", {})
            messagebox.showwarning(
                "没有数据",
                f"表里没读到带编号的行。\n"
                f"两列编号都为空：{reasons.get('both_codes_empty', 0)} 行；"
                f"空白行：{reasons.get('blank_row', 0)} 行；"
                f"按配置跳过：{reasons.get('manual_skip', 0)} 行。\n"
                "这种行没法出标签。" + self._stale_batch_note())
            return

        removed_by_check = 0
        if exclude_rows:
            issues = [{"row": r} for r in exclude_rows]
            before = len(rows)
            rows, _excluded = ic.filter_valid_rows(rows, issues)
            removed_by_check = before - len(rows)
            meta["count"] = len(rows)
            meta["removed_by_check"] = removed_by_check
            if not rows:
                messagebox.showwarning(
                    "没有合格数据",
                    "本次校验的问题行已全部被排除，没有剩余合格行可导入。\n"
                    "可以返回校验窗口调整必填字段或选择保留全部行。"
                    + self._stale_batch_note())
                return

        self.file_path = path
        self.import_required_fields = list(required_fields or [])
        try:
            effective_sheet = str(meta.get("sheet") or opts.get("sheet") or "")
            effective_header = int(meta.get("header_row")
                                   or opts.get("header_row") or 0)
            effective_skip = int(skip_rows if skip_rows is not None
                                 else (opts.get("skip_rows") or 0))
        except (TypeError, ValueError):
            effective_sheet = str(meta.get("sheet") or "")
            effective_header = int(meta.get("header_row") or 0) \
                if str(meta.get("header_row") or "").isdigit() else 0
            effective_skip = 0
        excluded_rows = []
        for value in exclude_rows or []:
            try:
                excluded_rows.append(int(value))
            except (TypeError, ValueError):
                continue
        self._import_origin = {
            "sheet": effective_sheet,
            "header_row": effective_header,
            "skip_rows": effective_skip,
            "exclude_rows": sorted(set(excluded_rows)),
            "required_fields": copy.deepcopy(required_fields or []),
        }
        self.cfg["last_dir"] = os.path.dirname(path)
        self._persist_app_config("记录上次目录")
        self.rows, self.meta = rows, meta
        self._primary_key_audit_cache = None
        self._primary_key_audit_sig = None
        self._template_auto_layout_pending = True
        self._preview_cache.clear()
        self._sel.clear()
        self.page = 1
        if reset_filters:
            self.state = default_state(self.fields)
        elif restore_state is not None:
            self.state = reconcile_state(self.fields, restore_state)

        miss = [{"cz": "财政编号", "zc": "资产编号", "name": "资产名称",
                 "dept": "使用部门", "loc": "存放地点", "model": "规格型号",
                 "date": "入账日期", "mgmt": "管理部门", "status": "使用状况",
                 "cat": "资产分类代码", "owner": "归属"}[k]
                for k in meta["missing"]]
        self.lbl_file.configure(text=os.path.basename(path))
        info = (f"{meta['count']} 台 · sheet「{meta['sheet']}」· "
                f"表头第 {meta['header_row']} 行")
        if meta.get("no_cz"):
            info += f" · {meta['no_cz']} 台无财政编号"
        if meta.get("no_zc"):
            info += f" · {meta['no_zc']} 台无资产编号"
        if meta.get("skipped"):
            info += f" · 跳过 {meta['skipped']} 行"
        if meta.get("skipped_manual"):
            info += f" · 手动跳过 {meta['skipped_manual']} 行"
        if meta.get("candidates"):
            info += f" · {len(meta['candidates'])} 个新列待配置"
        if miss:
            info += f" · 缺列：{'、'.join(miss)}"
        self.lbl_meta.configure(text=info)

        self._sug_hide()
        for p in self._panels:
            p.close()
        self._in_filter = True
        try:
            self.var_search.set("" if restore_state is None
                                else str(restore_search or ""))
        finally:
            self._in_filter = False
        self._rebuild_filter_controls()
        self._sync_state_from_controls()
        self.apply_filter()
        # 换文件后旧审核结果一律作废：即使默认筛选把数据全隐藏（self.view 为空），
        # 也不能让上一份文件的全量审核结果继续给打印门禁放行。
        self._reset_layout_audit()
        if self.view:
            if restored:
                # 恢复上次会话：严格沿用磁盘里保存的模板（含用户拖动坐标、
                # 二维码位置、字号等），不能按新表重新自动排版，否则重开后
                # 模板修改会被覆盖掉。
                runtime_template = copy.deepcopy(self._current_template())
            else:
                runtime_template = self._auto_layout_template(
                    self._current_template(), self.view[0])
            self._store_runtime_template(runtime_template)
            self._template_auto_layout_pending = False
            self._preview_cache.clear()
            self.on_select()
            self.status("数据已导入，请先确认标签显示字段和排版，"
                        "再点击「标签样式全量审核」")
        self.log(f"[读取] {os.path.basename(path)} → {meta['count']} 台"
                 + (f"，缺列 {'、'.join(miss)}" if miss else ""))
        reasons = meta.get("skipped_reasons", {})
        if reasons.get("both_codes_empty"):
            self.log(f"       跳过 {reasons['both_codes_empty']} 行：财政编号和资产编号"
                     "都为空，无法出标签。")
        if reasons.get("blank_row"):
            self.log(f"       跳过 {reasons['blank_row']} 行空白行。")
        if reasons.get("manual_skip"):
            self.log(f"       按配置跳过表头后 {reasons['manual_skip']} 行。")
        if meta.get("no_cz"):
            self.log(f"       {meta['no_cz']} 台没有财政编号，标签上会改用资产编号"
                     "当主编号，二维码里财政编号为空。")
        if meta.get("no_zc"):
            self.log(f"       {meta['no_zc']} 台没有资产编号，二维码的字段会有一位为空；"
                     "打印前会再次提醒。")
        if meta.get("candidates"):
            self.log(f"       发现 {len(meta['candidates'])} 个未映射列（"
                     + "、".join(c["source"] for c in meta["candidates"][:8])
                     + "），可在「筛选配置」里启用。")
        if check_summary:
            s = check_summary
            if ((opts.get("sheet") and meta["sheet"] != opts["sheet"])
                    or (opts.get("header_row")
                        and meta["header_row"] != opts["header_row"])):
                self.log("[校验] 实际读取的工作表/表头与校验时不同，统计仅供参考。")
            else:
                if removed_by_check:
                    self.log(
                        f"[校验] 数据 {s['data_rows']} 行，问题行 {s['issue_rows']} 行，"
                        f"问题 {s['issue_count']} 条；排除 {removed_by_check} 行，"
                        f"只导入 {len(rows)} 行合格数据。")
                else:
                    tip = ("已保留全部行，仅作提示。" if s["issue_count"]
                           else "未发现空值问题。")
                    self.log(
                        f"[校验] 数据 {s['data_rows']} 行，问题行 {s['issue_rows']} 行，"
                        f"问题 {s['issue_count']} 条；{tip}")
        if restored:
            self.log(f"[恢复] 已恢复上次导入的文件与设置："
                     f"{os.path.basename(path)}，{meta['count']} 台，"
                     "筛选条件与搜索词已保留。")
            self.status("已恢复上次导入的文件与设置"
                        "（打印前需重新完成「标签样式全量审核」）")
        self._save_session_now()
        self.after(150, self._warm_pinyin)

    def _stale_batch_note(self) -> str:
        """导入失败时明确告诉用户：界面还是上一批数据，不是新文件。"""
        if not self.rows:
            return "\n\n当前没有任何已导入数据。"
        name = os.path.basename(self.file_path) if self.file_path else "（未命名）"
        return (f"\n\n本次新文件没有导入，当前仍显示上一批数据："
                f"{name}（{len(self.rows)} 台）。")

    def _load_fail(self, path, err):
        note = self._stale_batch_note()
        messagebox.showerror("读取失败", f"{err}{note}", parent=self)
        self.log(f"[失败] {os.path.basename(path)}：{err}")
        if self.rows:
            self.log(f"[失败] 本次新文件未导入，界面仍显示上一批："
                     f"{os.path.basename(self.file_path)}（{len(self.rows)} 台）")
            self.status("导入失败，仍显示上一批数据")

    def _warm_pinyin(self):
        if not self.rows:
            return
        fields = [
            f for f in self.fields if f["visible"] and f["pinyin"]]
        for r in self.rows:
            for field in fields:
                py.first_letters(fe.field_value(r, field))

    # -------------------------------------------------------- 搜索联想 ----
    SUG_KINDS = [("zc", "资产编号"), ("cz", "财政编号"), ("name", "资产名称"),
                 ("model", "规格型号")]

    def _sug_kinds(self):
        out = list(self.SUG_KINDS)
        for f in sorted_fields(self.filter_cfg, visible_only=True):
            if f["control"] in ("select", "multi_select"):
                out.append((f["key"], f["label"]))
        return out

    def _build_sug_pool(self, pool):
        out, seen = [], set()
        for key, kind in self._sug_kinds():
            f = find_field(self.filter_cfg, key)
            for r in pool:
                v = fe.field_value(r, f) if f else str(r.get(key) or "").strip()
                if not v:
                    continue
                k = (kind, v)
                if k in seen:
                    continue
                seen.add(k)
                out.append((v, kind, key))
        return out

    def _sug_on_key(self, ev):
        if ev.keysym in ("Up", "Down", "Left", "Right", "Home", "End", "Return",
                         "Escape", "Tab", "Shift_L", "Shift_R", "Control_L",
                         "Control_R", "Alt_L", "Alt_R"):
            return
        self._sug_update()

    def _sug_update(self):
        kw = self.var_search.get().strip().lower()
        if not kw:
            self._sug_hide()
            return
        use_py = self.filter_cfg.get("pinyin_enabled", True)
        hits = sorted(((v, k, key) for v, k, key in self._sug_pool
                       if _hit(v, kw, use_py)), key=lambda x: (len(x[0]), x[0]))[:9]
        if not hits:
            self._sug_hide()
            return
        self._sug_items, self._sug_sel = hits, 0
        self._sug_paint()

    def _sug_paint(self):
        if self._sug is None:
            box = tk.Frame(self._left, background=ui_theme.BORDER_STRONG, bd=0,
                           highlightthickness=0)
            lb = tk.Listbox(box, activestyle="none", exportselection=False,
                            font=ui_theme.FONT_BODY, borderwidth=0, relief="flat",
                            highlightthickness=0, takefocus=0,
                            selectbackground=ui_theme.SELECT_BG, selectforeground=ui_theme.INK)
            lb.pack(fill="both", expand=True, padx=1, pady=1)
            lb.bind("<ButtonPress-1>", self._sug_click)
            lb.bind("<Motion>", self._sug_hover)
            self._sug, self._sug_lb = box, lb
        lb = self._sug_lb
        lb.delete(0, "end")
        for v, kind, _key in self._sug_items:
            lb.insert("end", f"  {v}    · {kind}")
        lb.configure(height=len(self._sug_items))
        lb.selection_clear(0, "end")
        lb.selection_set(self._sug_sel)
        lb.activate(self._sug_sel)
        lb.see(self._sug_sel)

        e = self.ent_search
        x = self._bar1.winfo_x() + e.winfo_x()
        y = self._bar1.winfo_y() + e.winfo_y() + e.winfo_height() + 1
        # 搜索框会随窗口拉伸，候选列表宽度封顶，避免撑出窗口或显得过宽。
        wid = max(316, min(e.winfo_width() + 226, 520))
        hgt = len(self._sug_items) * 22 + 6
        self._sug.place(x=x, y=y, width=wid, height=hgt)
        self._sug.lift()

    def _sug_at(self, y):
        try:
            return self._sug_lb.nearest(y)
        except tk.TclError:
            return -1

    def _sug_hover(self, ev):
        i = self._sug_at(ev.y)
        if 0 <= i < len(self._sug_items):
            self._sug_sel = i
            self._sug_lb.selection_clear(0, "end")
            self._sug_lb.selection_set(i)

    def _sug_click(self, ev):
        return self._sug_take(self._sug_at(ev.y))

    def _sug_move(self, step):
        if not self._sug_items:
            return "break"
        self._sug_sel = (self._sug_sel + step) % len(self._sug_items)
        self._sug_lb.selection_clear(0, "end")
        self._sug_lb.selection_set(self._sug_sel)
        self._sug_lb.activate(self._sug_sel)
        self._sug_lb.see(self._sug_sel)
        return "break"

    def _sug_on_return(self, ev):
        if self._sug_items:
            return self._sug_take(self._sug_sel)
        return None

    def _sug_take(self, i):
        if not (0 <= i < len(self._sug_items)):
            self._sug_hide()
            return "break"
        v, _kind, key = self._sug_items[i]
        self._sug_hide()
        c = self.controls.get(key)
        if c is not None:
            self.var_search.set("")
            if c["kind"] == "multi_select":
                self.state[key] = [v]
                self._set_control_value(key, [v])
            elif c["kind"] == "select":
                self.state[key] = v
                self._set_control_value(key, v)
            else:
                self.state[key] = v
                self._set_control_value(key, v)
            self.page = 1
            self.apply_filter()
            return "break"
        self.var_search.set(v)
        self.ent_search.icursor("end")
        self.ent_search.focus_set()
        return "break"

    def _sug_hide(self):
        if self._sug is not None:
            self._sug.place_forget()
        self._sug_items = []

    def _sug_maybe_hide(self):
        try:
            if self.focus_get() is self._sug_lb:
                return
        except (KeyError, tk.TclError):
            pass
        self._sug_hide()

    def _sug_global_click(self, ev):
        w = ev.widget
        x = w
        while x is not None:
            if isinstance(x, FilterBox):
                if self._sug_items:
                    self._sug_hide()
                return
            x = getattr(x, "master", None)
        hit = None
        for p in self._panels:
            if p.is_open() and p.contains(w):
                hit = p
                break
        for p in self._panels:
            if p is not hit:
                p.close()
        if not self._sug_items:
            return
        x = w
        while x is not None:
            if x is self._sug or x is self.ent_search:
                return
            x = getattr(x, "master", None)
        self._sug_hide()

    # ---------------------------------------------------- 筛选输入联想 ----
    def _bind_fsug(self, entry, key):
        """给文本输入框挂联想事件；是否弹出由字段的「模糊匹配」决定。"""
        entry.bind("<KeyRelease>", lambda e, k=key: self._fsug_on_key(e, k), add="+")
        entry.bind("<Down>", lambda e, k=key: self._fsug_move(1, k), add="+")
        entry.bind("<Up>", lambda e, k=key: self._fsug_move(-1, k), add="+")
        entry.bind("<Return>", lambda e, k=key: self._fsug_on_return(k), add="+")
        entry.bind("<Escape>", lambda e, k=key: self._fsug_escape(k), add="+")
        entry.bind("<FocusOut>", lambda e: self.after(140, self._fsug_maybe_hide),
                   add="+")

    def _fsug_on_key(self, ev, key):
        if ev.keysym in ("Up", "Down", "Left", "Right", "Home", "End", "Return",
                         "Escape", "Tab", "Shift_L", "Shift_R", "Control_L",
                         "Control_R", "Alt_L", "Alt_R"):
            return
        self._fsug_update(key)

    def _fsug_update(self, key):
        c = self.controls.get(key)
        field = c.get("field") if c else None
        if (field is None or c["kind"] != "input"
                or not field.get("fuzzy")):
            self._fsug_hide()
            return
        kw = c["var"].get().strip()
        if not kw:
            self._fsug_hide()
            return
        items = fe.suggest_values(self.rows, field, kw,
                                  self.filter_cfg.get("pinyin_enabled", True))
        if not items:
            self._fsug_hide()
            return
        self._fsug_key, self._fsug_ent = key, c["widget"]
        self._fsug_items, self._fsug_sel = items, 0
        self._fsug_paint()

    def _fsug_paint(self):
        if self._fsug is None:
            box = tk.Frame(self, background=ui_theme.BORDER_STRONG, bd=0,
                           highlightthickness=0)
            lb = tk.Listbox(box, activestyle="none", exportselection=False,
                            font=ui_theme.FONT_BODY, borderwidth=0, relief="flat",
                            highlightthickness=0, takefocus=0,
                            selectbackground=ui_theme.SELECT_BG, selectforeground=ui_theme.INK)
            lb.pack(fill="both", expand=True, padx=1, pady=1)
            lb.bind("<ButtonPress-1>", self._fsug_click)
            lb.bind("<Motion>", self._fsug_hover)
            self._fsug, self._fsug_lb = box, lb
        lb = self._fsug_lb
        lb.delete(0, "end")
        for value in self._fsug_items:
            lb.insert("end", "  " + value)
        lb.configure(height=len(self._fsug_items))
        lb.selection_clear(0, "end")
        lb.selection_set(self._fsug_sel)
        lb.activate(self._fsug_sel)
        lb.see(self._fsug_sel)
        ent = self._fsug_ent
        if ent is None:
            return
        x = ent.winfo_rootx() - self.winfo_rootx()
        y = ent.winfo_rooty() - self.winfo_rooty() + ent.winfo_height() + 1
        wid = max(ent.winfo_width(), self._fsug_width())
        hgt = len(self._fsug_items) * 22 + 6
        self._fsug.place(x=x, y=y, width=wid, height=hgt)
        self._fsug.lift()

    def _fsug_width(self):
        """按最长候选估算宽度，避免长名称只露出前几个字。"""
        try:
            font = tkfont.Font(font=ui_theme.FONT_BODY)
            text_w = max(font.measure("  " + v) for v in self._fsug_items)
        except (tk.TclError, ValueError):
            text_w = 200
        return min(480, max(160, text_w + 16))

    def _fsug_at(self, y):
        try:
            return self._fsug_lb.nearest(y)
        except tk.TclError:
            return -1

    def _fsug_hover(self, ev):
        i = self._fsug_at(ev.y)
        if 0 <= i < len(self._fsug_items):
            self._fsug_sel = i
            self._fsug_lb.selection_clear(0, "end")
            self._fsug_lb.selection_set(i)

    def _fsug_click(self, ev):
        return self._fsug_take(self._fsug_at(ev.y))

    def _fsug_move(self, step, key):
        if not self._fsug_items or self._fsug_key != key:
            return None
        self._fsug_sel = (self._fsug_sel + step) % len(self._fsug_items)
        self._fsug_lb.selection_clear(0, "end")
        self._fsug_lb.selection_set(self._fsug_sel)
        self._fsug_lb.activate(self._fsug_sel)
        self._fsug_lb.see(self._fsug_sel)
        return "break"

    def _fsug_escape(self, key):
        """只在本框的候选列表打开时拦截 Esc，避免影响其它默认绑定。"""
        if self._fsug_items and self._fsug_key == key:
            self._fsug_hide()
            return "break"
        return None

    def _fsug_on_return(self, key):
        if self._fsug_items and self._fsug_key == key:
            return self._fsug_take(self._fsug_sel)
        return None

    def _fsug_take(self, i):
        if not (0 <= i < len(self._fsug_items)):
            self._fsug_hide()
            return "break"
        value = self._fsug_items[i]
        key, ent = self._fsug_key, self._fsug_ent
        self._fsug_hide()
        c = self.controls.get(key)
        if c is None:
            return "break"
        # 写入输入框；var 的 trace 会立即应用筛选
        c["var"].set(value)
        if ent is not None:
            try:
                ent.icursor("end")
                ent.focus_set()
            except tk.TclError:
                pass
        return "break"

    def _fsug_hide(self):
        if self._fsug is not None:
            try:
                self._fsug.place_forget()
            except tk.TclError:
                pass
        self._fsug_items = []
        self._fsug_sel = 0
        self._fsug_key = None
        self._fsug_ent = None

    def _fsug_maybe_hide(self):
        try:
            if self.focus_get() is self._fsug_lb:
                return
        except (KeyError, tk.TclError):
            pass
        self._fsug_hide()

    def _fsug_global_click(self, ev):
        """点候选列表或正在输入的框时保留，点其它位置一律收起。"""
        if not self._fsug_items:
            return
        x = ev.widget
        while x is not None:
            if x is self._fsug or x is self._fsug_ent:
                return
            x = getattr(x, "master", None)
        self._fsug_hide()

    # ------------------------------------------------------------ 列表 ----
    def clear_filters(self):
        self._sug_hide()
        self._fsug_hide()
        for p in self._panels:
            p.close()
        self.var_search.set("")
        for f in self.fields:
            key, ctrl = f["key"], f["control"]
            if ctrl == "multi_select":
                self.state[key] = []
            elif ctrl == "date_range":
                self.state[key] = {"from": "", "to": ""}
            else:
                self.state[key] = ""
            self._set_control_value(key, self.state[key])
        self.page = 1
        self._sel.clear()
        self.apply_filter()

    def _row_ok_nonkw(self, r) -> bool:
        """所有筛选条件都满足、但不看搜索词 —— 联想的候选只从这里出。"""
        return fe.row_matches(r, self.fields, self.state,
                              pinyin_enabled=self.filter_cfg.get("pinyin_enabled", True))

    def apply_filter(self):
        if self._in_filter:
            return
        self._in_filter = True
        self._sel.clear()
        self.page = 1
        try:
            fields = self.fields
            kw = self.var_search.get().strip()
            use_py = self.filter_cfg.get("pinyin_enabled", True)
            search_fields = self.filter_cfg.get("search_fields") or []
            # 选项联动：勾过的值在其它条件下不存在 → 自动剔除，重复到稳定
            for _ in range(len(fields) + 2):
                changed = False
                for f in fields:
                    if not f["visible"]:
                        continue
                    key = f["key"]
                    table = fe.options_for(self.rows, fields, self.state, key, kw,
                                           search_fields, use_py)
                    c = self.controls.get(key)
                    if c is None:
                        continue
                    if c["kind"] == "multi_select":
                        c["box"].set_available(table)
                        live = set(table) if f.get("always_all") else {
                            v for v, n in table.items() if n > 0}
                        cur = set(self.state.get(key) or [])
                        keep = cur & live
                        if keep != cur:
                            self.state[key] = sorted(keep)
                            self._set_control_value(key, sorted(keep))
                            changed = True
                    elif c["kind"] == "select":
                        c["widget"].configure(values=[ALL_TEXT] + list(table))
                        cur = self.state.get(key) or ""
                        if cur and cur not in table:
                            self.state[key] = ""
                            self._set_control_value(key, "")
                            changed = True
                if not changed:
                    break

            self.view, diag = fe.filter_rows(
                self.rows, fields, self.state, kw, search_fields, use_py)
            if diag.get("required_missing"):
                self.lbl_count.configure(
                    text="必填筛选未选择：" + "、".join(diag["required_missing"]))
            self._sug_pool = self._build_sug_pool(
                [r for r in self.rows if self._row_ok_nonkw(r)])
            self.page = 1 if self.page < 1 else self.page
        finally:
            self._in_filter = False
        self.page_info = fe.paginate(self.view, self.page,
                                     int(self.filter_cfg.get("page_size") or 100))
        self.page = self.page_info["page"]
        self._fill_tree(diag)
        self.on_select()
        self._schedule_session_save()

    def _change_page(self, delta):
        if not self.view:
            return
        self._capture_selection()
        self.page = self.page_info["page"] + delta
        self.page_info = fe.paginate(self.view, self.page,
                                     int(self.filter_cfg.get("page_size") or 100))
        self.page = self.page_info["page"]
        self._fill_tree({"required_missing": []})
        self.on_select()

    def _on_page_size(self):
        try:
            size = int(self.var_page_size.get())
        except ValueError:
            return
        self.filter_cfg["page_size"] = size
        try:
            self.filter_cfg = save_config(FILTER_CONFIG_PATH, self.filter_cfg)
        except OSError:
            pass
        self.page = 1
        self._sel.clear()
        self.apply_filter()

    def _capture_selection(self):
        vis = {int(i) for i in self.tree.selection() if str(i).isdigit()}
        page = set(self._page_indices)
        self._sel = (self._sel - page) | vis

    def _configure_tree_columns(self):
        base = [("no", "#", 58, "center", False),
                ("cz", "财政编号", 190, "w", False),
                ("zc", "资产编号", 164, "w", False),
                ("name", "资产名称", 180, "w", True),
                ("dept", "科室", 214, "w", True),
                ("tip", "提示", 84, "w", False)]
        # 所有 table_visible=True 的字段都要成为动态列（含使用部门原始值、
        # 规格型号、入账日期等标准字段）。固定列由 TABLE_FIXED_KEYS 排除。
        self._table_fields = table_visible_fields(self.filter_cfg)
        columns = [ft.Column(cid, head, w, anchor, st)
                   for cid, head, w, anchor, st in base]
        for f in self._table_fields:
            # 稳定列 ID：字段顺序/可见性变化后，列宽和冻结仍跟随原字段。
            columns.append(ft.Column(table_column_id(f["key"]),
                                     f["label"], 120, "w"))
        self._tree_cols = [c.id for c in columns]
        self.tree.set_columns(columns)

    def _fill_tree(self, diag=None):
        from collections import Counter
        self._suppress_sel = True
        try:
            self.tree.delete(*self.tree.get_children())
            info = self.page_info
            self._page_indices = list(range(info["start"], info["end"]))
            cnt = Counter(r["cz"] for r in self.rows if r["cz"])
            for off, r in enumerate(info["items"]):
                gi = info["start"] + off
                tips = []
                if not r["cz"]:
                    tips.append("无财政编号")
                if not r["zc"]:
                    tips.append("资产编号空")
                if r["cz"] and cnt[r["cz"]] > 1:
                    tips.append(f"编号重复×{cnt[r['cz']]}")
                tag = ("warn",) if tips else ()
                vals = [gi + 1, r["cz"] or "—", r["zc"] or "—", r["name"],
                        r["dept"], "；".join(tips)]
                for f in self._table_fields:
                    vals.append(fe.field_value(r, f))
                self.tree.insert("", "end", iid=str(gi), values=vals, tags=tag)
            if self._sel:
                children = set(self.tree.get_children())
                keep = [str(i) for i in self._sel if str(i) in children]
                if keep:
                    self.tree.selection_set(keep)
        finally:
            self._suppress_sel = False
        if not self.rows:
            self.lbl_count.configure(text="先点左上角「选择 Excel 文件…」")
            self.lbl_page.configure(text="1/1")
            self.lbl_sel.configure(text="已选 0 台")
            return
        if diag and diag.get("required_missing"):
            pass                               # 上面已显示必填提示
        elif len(self.view) != len(self.rows):
            self.lbl_count.configure(
                text=f"{len(self.view)}/{len(self.rows)} 台")
        else:
            self.lbl_count.configure(text=f"{len(self.rows)} 台")
        info = self.page_info
        self.lbl_page.configure(text=f"{info['page']}/{info['pages']}")
        self.lbl_sel.configure(text=f"已选 {len(self._sel)} 台")

    def _show_page_selection(self):
        """Treeview 只显示本页勾选状态，跨页选中集合保存在 self._sel。"""
        self._suppress_sel = True
        try:
            on = [str(i) for i in self._page_indices if i in self._sel]
            self.tree.selection_set(on)
        finally:
            self._suppress_sel = False

    def select_all(self):
        """全选 = 全部筛选结果（跨页），不是当前页。"""
        self._capture_selection()
        self._sel = fe.select_all_indices(len(self.view))
        self._show_page_selection()
        self.lbl_sel.configure(text=f"已选 {len(self._sel)} 台")
        self.on_select()

    def invert_select(self):
        """反选 = 在全部筛选结果范围内取反，当前页同步显示。"""
        self._capture_selection()
        self._sel = fe.invert_selection(self._sel, len(self.view))
        self._show_page_selection()
        self.lbl_sel.configure(text=f"已选 {len(self._sel)} 台")
        self.on_select()

    def _selected_rows(self):
        return [self.view[i] for i in sorted(self._sel) if 0 <= i < len(self.view)]

    # ------------------------------------------------------------ 预览 ----
    def on_select(self, _evt=None):
        if self._suppress_sel or self._in_filter:
            return
        self._capture_selection()
        indices = sorted(self._sel)
        selected = self._selected_rows()
        self.lbl_sel.configure(text=f"已选 {len(selected)} 台")
        if not selected:
            self.cv.delete("all")
            self._preview_img = None
            self.lbl_qr.configure(text="—")
            self.lbl_preview_nav.configure(text="未选择")
            self.btn_prev_preview.configure(state="disabled")
            self.btn_next_preview.configure(state="disabled")
            for v in self.det.values():
                v.configure(text="")
            return

        focus = self.tree.focus()
        if self._keep_preview_pos:
            self._keep_preview_pos = False
        elif str(focus).isdigit():
            try:
                focus_index = int(focus)
                if focus_index in indices:
                    self._preview_sel_pos = indices.index(focus_index)
            except ValueError:
                pass
        self._preview_sel_pos = max(
            0, min(self._preview_sel_pos, len(selected) - 1))
        r = selected[self._preview_sel_pos]
        template = self._current_template()
        row_template = self._template_for_row(r)
        template_sig = hash(json.dumps(row_template, ensure_ascii=False,
                                      sort_keys=True))
        renderer = self._make_renderer(row_template)
        capacity = lt.sheet_capacity(template)
        page_start = (self._preview_sel_pos // capacity) * capacity
        page_items = selected[page_start:page_start + capacity]
        key = (template_sig, r["row"], r["cz"], r["zc"],
               self._preview_sel_pos // capacity)
        photo = self._preview_cache.get(key)
        if photo is None:
            audit = renderer.audit(r)
            label_img = renderer.render(r)
            qr_result = verify(label_img, renderer.qr_payload(r))
            if template["sheet"]["enabled"]:
                base = self._make_renderer(template)
                preview_src = self._render_sheet_for_rows(
                    page_items, base.sheet_geometry(), capacity,
                    base.W, base.H, lambda item: self._renderer_for_row(item))
            else:
                preview_src = label_img
            scale = min(PREVIEW_W / preview_src.width,
                        PREVIEW_H / preview_src.height)
            show = preview_src.resize(
                (max(1, int(preview_src.width * scale)),
                 max(1, int(preview_src.height * scale))),
                Image.LANCZOS)
            photo = ImageTk.PhotoImage(show)
            if len(self._preview_cache) > 80:
                self._preview_cache.clear()
            self._preview_cache[key] = (photo, qr_result, audit,
                                        preview_src.size)
        else:
            photo, qr_result, audit, _src_size = photo
        self._preview_img = photo
        self.cv.delete("all")
        x = (PREVIEW_W - photo.width()) // 2
        y = (PREVIEW_H - photo.height()) // 2
        self.cv.create_image(x, y, anchor="nw", image=photo)
        self.lbl_preview_nav.configure(
            text=(f"第 {self._preview_sel_pos + 1}/{len(selected)} 张 · "
                  f"原表第 {r['row']} 行"))
        self.btn_prev_preview.configure(
            state="normal" if self._preview_sel_pos > 0 else "disabled")
        self.btn_next_preview.configure(
            state=("normal" if self._preview_sel_pos < len(selected) - 1
                   else "disabled"))
        if qr_result.get("skipped"):
            self.lbl_qr.configure(text="未装 zxing-cpp，跳过扫码校验")
        elif qr_result.get("ok"):
            self.lbl_qr.configure(
                text=(f"二维码校验 ✓  {qr_result.get('fields', 0)}/"
                      f"{qr_result.get('required_fields', 0)} 字段可解"))
        else:
            self.lbl_qr.configure(text="二维码校验 ✗ 请检查该行数据")
        if audit:
            self.lbl_qr.configure(
                text=self.lbl_qr.cget("text") + " · 版式提示："
                + "、".join(str(item[0]) for item in audit[:2]))

        for k, lab in (("科室", r["dept"]), ("名称", r["name"]),
                       ("型号", r["model"] or "（空）"), ("入账日期", r["date"]),
                       ("财政编号", r["cz"]), ("资产编号", r["zc"] or "（空）")):
            self.det[k].configure(text=lab)
        if len(selected) > 1:
            self.lbl_qr.configure(
                text=self.lbl_qr.cget("text")
                + f"　（已选 {len(selected)} 台）")

    def _change_preview_selection(self, delta):
        selected = self._selected_rows()
        if not selected:
            return
        self._preview_sel_pos = max(
            0, min(self._preview_sel_pos + delta, len(selected) - 1))
        self._keep_preview_pos = True
        self.on_select()

    # ------------------------------------------------------------ 帮助 ----
    def open_help(self):
        dialog = self._help_dialog
        if dialog is not None:
            try:
                if dialog.winfo_exists():
                    dialog.deiconify()
                    dialog.lift()
                    dialog.focus_force()
                    return
            except tk.TclError:
                pass
            self._help_dialog = None
        self._help_dialog = HelpDialog(
            self, on_close=self._clear_help_dialog)

    def _open_help_event(self, _event=None):
        self.open_help()
        return "break"

    def _clear_help_dialog(self):
        self._help_dialog = None

    # ------------------------------------------------------ 筛选配置 ----
    def open_filter_config(self):
        if self._task_busy_block("修改筛选配置"):
            return
        dlg = FilterConfigDialog(self)
        self.wait_window(dlg)
        if not dlg.saved:
            return
        self._apply_saved_filter_config(dlg.cfg)

    def _apply_saved_filter_config(self, cfg):
        """保存后的统一应用路径：字段/默认值/控件/表格列全部即时刷新。"""
        old_excel = self._excel_opts()
        old_fields = self.fields
        self.filter_cfg = cfg
        self.fields = sorted_fields(self.filter_cfg)
        # 默认值改了要即时生效；用户自己选过的值保留
        self.state = apply_saved_defaults(self.fields, self.state, old_fields)
        self.var_page_size.set(str(self.filter_cfg["page_size"]))
        self._rebuild_filter_controls()
        self._configure_tree_columns()
        new_excel = self._excel_opts()
        if self.file_path and old_excel != new_excel:
            self.load_file(self.file_path, reset_filters=False)
        else:
            self.apply_filter()
        self.log(f"[配置] 已保存 {FILTER_CONFIG_PATH}（{len(self.fields)} 个字段，"
                 f"{len(sorted_fields(self.filter_cfg, True))} 个显示）")

    # -------------------------------------------------------- 打印机 ----
    def _refresh_printers(self):
        ps = list_printers()
        self.cb_printer.configure(values=ps)
        cur = self.var_printer.get()
        if ps and cur not in ps:
            prefer = [p for p in ps if "DASCOM" in p.upper() or "DL-210" in p.upper()]
            self.var_printer.set(prefer[0] if prefer else ps[0])
        elif not ps:
            self.var_printer.set("")

    # ------------------------------------------------------------ 打印 ----
    def _set_busy(self, busy):
        """任务运行期间锁住所有会改变输出内容或审核状态的入口。"""
        busy = bool(busy)
        self._task_running = busy
        st = "disabled" if busy else "normal"
        for b in (self.btn_sel, self.btn_all, self.btn_png,
                  self.btn_choose_file, self.btn_template_config,
                  self.btn_filter_config):
            b.configure(state=st)
        for combo in (self.cb_label_size, self.cb_template_name):
            combo.configure(state="disabled" if busy else "readonly")
        self.btn_layout_audit.configure(
            state="disabled" if busy or not self.rows else "normal")
        self.btn_stop.configure(state="normal" if busy else "disabled")

    def _task_busy_block(self, action: str) -> bool:
        """任务进行中拦截会改输出/审核状态的入口，并给出可见提示。"""
        # tk.Tk.__getattr__ 会转发到 self.tk，这里只查实例字典。
        if not self.__dict__.get("_task_running", False):
            return False
        text = (f"打印/导出/审核任务正在运行，暂不能{action}。\n"
                "请等任务结束，或点「停止」后再操作。")
        self.status(f"任务进行中，暂不能{action}")
        self.log(f"[任务进行中] 已拦截：{action}")
        try:
            messagebox.showwarning("任务进行中", text, parent=self)
        except Exception:
            pass
        return True

    def _persist_app_config(self, action: str = "保存设置") -> bool:
        """保存应用配置并保证失败可见（原子写 + 明确提示）。"""
        try:
            save_app_config(self.cfg)
            return True
        except Exception as e:                       # noqa: BLE001 - 盘满/只读/占用
            self.log(f"[配置] {action}保存失败：{e}")
            self.status(f"{action}未保存：配置写入失败")
            try:
                messagebox.showwarning(
                    "设置未保存",
                    f"{action}未能写入配置：\n{e}\n\n"
                    "本次运行仍按当前设置生效，但重启后会丢失。\n"
                    "请检查程序目录是否只读、磁盘是否已满。",
                    parent=self)
            except Exception:
                pass
            return False

    def _batch_print_audit_error(self) -> str:
        """所有打印路径（含单张）只认当前输入一致的全量审核结果。"""
        if self._has_current_layout_audit():
            return ""
        thread = self._layout_audit_thread
        if thread is not None and thread.is_alive():
            return "标签样式全量审核尚未完成，请等待审核结束后再打印。"
        return ("未完成标签数据全量审核，不能打印（单张标签也必须审核）。\n\n"
                "请先确认标签显示字段和排版，再点击"
                "「标签样式全量审核」。")

    def _primary_key_audit(self) -> dict:
        """按当前模板与全部已载入行做二维码主键唯一性检查（带签名缓存）。"""
        if not self.rows:
            return {"ok": True}
        signature = (
            self._layout_template_signature(), self.file_path,
            len(self.rows),
        )
        if signature != self._primary_key_audit_sig:
            renderer = self._make_renderer(self._current_template())
            self._primary_key_audit_cache = renderer.primary_key_audit(
                self.rows)
            self._primary_key_audit_sig = signature
        return self._primary_key_audit_cache or {"ok": True}

    def _primary_key_validation_error(self) -> str:
        audit = self._primary_key_audit()
        if audit.get("ok"):
            return ""
        return LabelRenderer.primary_key_audit_message(audit)

    def _split_primary_key_items(self, items: list):
        """按主键校验拆出可打印行与问题行记录。

        返回 ``(合格行, 问题行记录, 阻塞错误)``：
        - 未绑定主键字段仍返回阻塞错误（这是配置问题，没有可导出的行）；
        - 主键重复或为空不再阻塞：问题行转成原表样式导出记录，合格行继续。
        """
        audit = self._primary_key_audit()
        if audit.get("ok"):
            return list(items), [], ""
        if audit.get("reason"):
            return [], [], LabelRenderer.primary_key_audit_message(audit)
        records = LabelRenderer.primary_key_problem_records(audit)
        bad_rows = {int(record["row"]) for record in records}
        good = [it for it in items if int(it.get("row") or 0) not in bad_rows]
        return good, records, ""

    def _export_primary_key_problem_rows(self, records: list) -> dict:
        """把主键异常行按原始表格样式导出副本；失败只记日志并返回错误。"""
        if not records:
            return {}
        ctx = self._unapproved_export_context()
        if not ctx:
            return {"error": "当前表格没有可用的源文件，无法导出主键异常行"}
        source = ctx["source_path"]
        try:
            if not os.path.isfile(source):
                raise FileNotFoundError(f"源文件不存在：{source}")
            target = ic.unapproved_export_path(source, suffix="问题数据")
            result = ic.export_problem_rows_with_analysis_workbook(
                target, source, ctx.get("sheet_name") or "",
                int(ctx.get("header_row") or 0), records)
            if not result.get("count"):
                return {}
            path = result.get("path") or target
            self.log(
                f"[主键校验] 已导出问题数据 {result['count']} 行"
                f"（含「问题分析」列）-> {path}")
            return {"path": path, "count": result["count"]}
        except Exception as e:
            self.log(f"[主键校验] 导出问题数据失败：{e}（源文件：{source}）")
            return {"error": str(e) or e.__class__.__name__,
                    "count": len(records)}

    def _has_current_layout_audit(self) -> bool:
        return (self._layout_audit_completed_sig is not None
                and self._layout_audit_completed_sig == self._audit_signature())

    def _layout_audit_result_for(self, row: dict):
        """按 Excel 行号找到该行当前的全量审核结果。"""
        key = self._override_row_key(row)
        for result in self._layout_audit_results:
            if result.get("row") \
                    and self._override_row_key(result["row"]) == key:
                return result
        return None

    def _printable_audit_items(self, items: list):
        """按当前全量审核结果筛出合格标签（2026-12-12 门禁修订）。

        - 没有当前有效的全量审核：一张都不放行（不返回“全部可打印”）；
        - 审核无问题：合格，允许打印；
        - 人工保存单标签模板后重新审核通过（不再出现在问题结果里）：合格；
        - 仍有问题（含 Logo 遮挡）：跳过，不再因为保存过单独模板就自动放行。

        返回 ``(合格, 跳过, 合格中含人工模板的张数)``。
        """
        if not self._has_current_layout_audit():
            return [], list(items), 0
        results_by_key = {}
        for result in self._layout_audit_results:
            row = result.get("row")
            if row:
                results_by_key[self._override_row_key(row)] = result
        printable, skipped, approved_overrides = [], [], 0
        for item in items:
            if self._override_row_key(item) in results_by_key:
                skipped.append(item)
                continue
            printable.append(item)
            if self._has_saved_label_override(item):
                approved_overrides += 1
        return printable, skipped, approved_overrides

    def _skipped_rows_text(self, skipped: list, limit: int = 12) -> str:
        names = "、".join(
            f"第{item.get('row', '')}行" for item in skipped[:limit])
        if len(skipped) > limit:
            names += f" 等 {len(skipped)} 行"
        return names

    def _gate_detail(self, requested: int, skipped: list,
                     approved_overrides: int = 0) -> str:
        """打印确认弹框里的「请求/跳过/实际」三行说明。"""
        lines = [f"请求 {requested} 张，跳过 {len(skipped)} 张，"
                 f"实际打印 {requested - len(skipped)} 张。"]
        if skipped:
            lines.append(f"跳过的行号：{self._skipped_rows_text(skipped)}")
            # 一次建表，避免逐行线性扫描审核结果（全表不合格时是 O(n²)）
            results_by_key = {
                self._override_row_key(result["row"]): result
                for result in self._layout_audit_results
                if result.get("row")}
            logo_skipped = [
                item for item in skipped
                if has_logo_conflict(
                    (results_by_key.get(self._override_row_key(item))
                     or {}).get("problems"))]
            if logo_skipped:
                lines.append(
                    f"其中 {len(logo_skipped)} 张存在 Logo 遮挡文字或二维码保护区，"
                    "需先把 Logo 挪到空白处并重新审核。")
        if approved_overrides:
            lines.append(
                f"合格标签中有 {approved_overrides} 张使用人工保存的单独模板，"
                "且重新审核已通过。")
        return "\n".join(lines)

    # ------------------------------------------- 未审核通过标签副本 ----
    def _unapproved_export_context(self):
        """问题标签副本需要的源文件信息；当前不是可导出的台账时返回 None。"""
        path = (self.file_path or "").strip()
        if not path or not os.path.isfile(path):
            return None
        if os.path.splitext(path)[1].lower() not in (".xlsx", ".xlsm", ".csv"):
            return None
        header_row = int((self.meta or {}).get("header_row") or 0)
        if header_row < 1:
            return None
        return {
            "source_path": os.path.abspath(path),
            "sheet_name": (self.meta or {}).get("sheet") or "",
            "header_row": header_row,
        }

    @staticmethod
    def _unapproved_row_record(row: dict, issues: str = "") -> dict:
        """把一行数据转成导出记录，只保留人工处理需要的字段。"""
        return {
            "row": int(row.get("row") or 0),
            "cz": row.get("cz") or "",
            "zc": row.get("zc") or "",
            "name": row.get("name") or "",
            "issues": issues or "",
        }

    def _gate_skipped_records(self, skipped: list,
                              snapshot: TaskSnapshot | None = None) -> list:
        """把审核门禁阶段跳过（未发送）的行转成导出记录。"""
        results_by_key = {
            self._override_row_key(result["row"]): result
            for result in self._layout_audit_results
            if result.get("row")}
        records = []
        for item in skipped or []:
            result = results_by_key.get(self._override_row_key(item)) or {}
            row_template = (snapshot.template_for(item) if snapshot
                            else self._template_for_row(item))
            detail = "；".join(
                problem_text(problem, row_template)
                for problem in result.get("problems") or [] if problem)
            records.append(self._unapproved_row_record(item, detail))
        return records

    @staticmethod
    def _merge_unapproved_records(*groups) -> list:
        """合并门禁与 worker 预校验两阶段的问题行，按原始行号去重并升序。"""
        merged = {}
        for group in groups:
            for record in group or []:
                try:
                    row = int(record.get("row") or 0)
                except (TypeError, ValueError):
                    continue
                if row <= 0:
                    continue
                current = merged.get(row)
                if current is None:
                    merged[row] = {
                        "row": row,
                        "cz": record.get("cz") or "",
                        "zc": record.get("zc") or "",
                        "name": record.get("name") or "",
                        "issues": str(record.get("issues") or "").strip(),
                    }
                    continue
                text = str(record.get("issues") or "").strip()
                if text and text not in (current["issues"] or ""):
                    current["issues"] = "；".join(
                        part for part in (current["issues"], text) if part)
        return [merged[row] for row in sorted(merged)]

    def _export_unapproved_after_success(self, export_ctx, *groups) -> None:
        """打印/PDF 成功后生成问题标签副本。

        导出失败只产生专用的 ``unapproved_export_error`` 事件，由主线程弹出
        可见警告；已经成功的打印/PDF 状态保持不变，也不触发通用 error。
        """
        if not export_ctx:
            return
        source = export_ctx.get("source_path") or ""
        try:
            records = self._merge_unapproved_records(*groups)
            if not records:
                return
            if not os.path.isfile(source):
                raise FileNotFoundError(f"源文件不存在：{source}")
            target = ic.unapproved_export_path(source)
            result = ic.export_unapproved_rows_workbook(
                target, source, export_ctx.get("sheet_name") or "",
                int(export_ctx.get("header_row") or 0), records)
            if not result.get("count"):
                return
            path = result.get("path") or target
            self._ui_q.put((
                "log",
                f"[问题标签] 已生成未审核通过标签 {result['count']} 行 -> {path}"))
            self._ui_q.put(("unapproved_export", (path, result["count"])))
        except Exception as e:
            # 完整错误写日志；UI 用专用事件提示“打印/PDF 已成功但副本失败”。
            self._ui_q.put((
                "log",
                f"[问题标签] 导出未审核通过标签失败：{e}（源文件：{source}）"))
            self._ui_q.put((
                "unapproved_export_error",
                {"message": str(e) or e.__class__.__name__,
                 "source": source}))

    def start_print(self, only_selected: bool):
        if self._print_thread and self._print_thread.is_alive():
            return
        if self._task_busy_block("开始新的打印任务"):
            return
        items = self._selected_rows() if only_selected else list(self.view)
        if not items:
            messagebox.showinfo("没有要打印的", "请先在左侧选中要打印的行。"
                                if only_selected else "当前筛选结果是空的。")
            return
        items, pk_records, primary_error = self._split_primary_key_items(items)
        if primary_error:
            messagebox.showerror(
                "二维码主键唯一性校验未通过",
                primary_error + "\n\n请重新选择唯一主键字段后再打印。",
                parent=self)
            return
        primary_note = ""
        if pk_records:
            export_info = {}

            def export_problem_rows():
                outcome = self._export_primary_key_problem_rows(pk_records)
                if outcome.get("path"):
                    export_info["path"] = outcome["path"]
                return outcome

            choice = show_primary_key_problem_dialog(
                self, LabelRenderer.primary_key_audit_message(
                    self._primary_key_audit()), export_problem_rows)
            if choice != "continue":
                return
            primary_note = (
                f"有 {len(pk_records)} 行二维码主键重复或为空，已跳过"
                "（问题数据未生成标签）")
            if export_info.get("path"):
                primary_note += f"；问题数据已导出：{export_info['path']}"
            self.log(f"[主键校验] {primary_note}")
        if not items:
            messagebox.showwarning(
                "没有可打印的合格标签",
                "本次选择的标签全部存在二维码主键重复或为空，没有可打印的标签。"
                + (f"\n\n{primary_note}" if primary_note else ""),
                parent=self)
            return
        # 单张与批量走同一门禁：没有当前有效的全量审核，一张也不打印。
        error = self._batch_print_audit_error()
        if error:
            messagebox.showwarning(
                "请先完成标签数据全量审核", error, parent=self)
            return
        requested_count = len(items)
        items, skipped, approved_overrides = self._printable_audit_items(items)
        scope_text = "选中的" if only_selected else "待打印的"
        if not items:
            messagebox.showwarning(
                "没有合格的标签，不能打印",
                f"本次{scope_text} {requested_count} 张标签审核都有问题，"
                "没有一张合格标签，本次已停止。\n\n"
                f"{self._gate_detail(requested_count, skipped)}",
                parent=self)
            self.log(
                f"[审核门禁] 没有合格标签，已停止：{len(skipped)} 张全部有问题："
                f"{self._skipped_rows_text(skipped)}")
            return
        gate_text = self._gate_detail(
            requested_count, skipped, approved_overrides)
        if skipped:
            self.log(f"[审核门禁] 请求 {requested_count} 张，跳过 {len(skipped)} 张，"
                     f"实际打印 {len(items)} 张，跳过行号："
                     f"{self._skipped_rows_text(skipped)}")
        printer = self.var_printer.get().strip()
        if not printer:
            messagebox.showerror("没有打印机", "没选到打印机，请点「刷新」。")
            return
        template = self._current_template()
        if template["sheet"]["enabled"] and not _is_pdf_printer(printer):
            messagebox.showerror(
                "该模板需要整页打印",
                f"当前模板为 {template['name']}，适用 A4/整页多联排版。\n"
                "请选择 Microsoft Print to PDF 或普通整页打印机；"
                "实际标签机只支持单张标签模板。")
            return
        self.cfg["printer"] = printer
        self._persist_app_config("保存打印机")

        no_cz = [it for it in items if not (it.get("cz") or "").strip()]
        no_zc = [it for it in items if not (it.get("zc") or "").strip()]
        warn = ""
        if no_cz:
            head = "、".join((x["zc"] or f"第{x['row']}行") for x in no_cz[:5])
            warn += (f"\n\n⚠ 其中 {len(no_cz)} 台没有财政编号（{head}"
                     f"{' 等' if len(no_cz) > 5 else ''}），"
                     "标签会用资产编号当主标识。")
        if no_zc:
            head = "、".join((x["cz"] or f"第{x['row']}行") for x in no_zc[:5])
            warn += (f"\n\n⚠ 其中 {len(no_zc)} 台没有资产编号（{head}"
                     f"{' 等' if len(no_zc) > 5 else ''}），"
                     "二维码里资产编号为空，照片索引会缺键。")
        # 任务快照在确认前后都不再读实时状态：模板、单行覆盖、渲染器、
        # 容量、几何、审核序号和签名都在这里一次定稿。
        printer_is_pdf = _is_pdf_printer(printer)
        printer_dpi = None
        if not printer_is_pdf:
            # 实际打印时自动识别打印机物理分辨率（203/300/600…），
            # PDF 仍按模板 DPI 输出，不参与识别。
            dpi_info = printer_dpi_info(printer)
            printer_dpi = int(dpi_info.get("dpi") or VERIFY_DPI)
            self.log(
                f"[打印机] {printer} 自动识别分辨率 {printer_dpi}dpi"
                f"（{dpi_info.get('source')}：{dpi_info.get('evidence')}）")
        snapshot = self._build_task_snapshot(list(items) + list(skipped),
                                             printer_dpi=printer_dpi)
        # 打印成功后要把这些行单独导出成原版格式副本；源文件信息在这里定稿，
        # worker 不再读界面状态，避免打印期间换文件导致错配。
        export_ctx = self._unapproved_export_context()
        gate_records = (self._gate_skipped_records(skipped, snapshot)
                        if export_ctx else [])
        # 快照覆盖“合格 + 门禁跳过”的行（跳过的行需要模板生成问题说明），
        # 但任务本身只处理合格子集。
        snapshot = replace(snapshot, items=tuple(items))
        if printer_is_pdf:
            self._print_to_pdf(items, printer, warn, only_selected,
                               requested_count, skipped, approved_overrides,
                               gate_records, snapshot, primary_note)
            return
        skip_note = "版式有问题的标签已按上方行号跳过。" if skipped else ""
        if not messagebox.askyesno(
                "确认打印",
                f"将向【{printer}】发送 {len(items)} 张 "
                f"{template['width_mm']:g}×{template['height_mm']:g}mm 标签。\n"
                f"模板：{template['name']}\n"
                f"打印机分辨率：{printer_dpi}dpi（按驱动自动识别）\n\n"
                f"范围：{'当前选中' if only_selected else '全部筛选结果（不只是当前页）'}\n"
                + (f"{primary_note}\n" if primary_note else "")
                + f"{gate_text}\n\n"
                f"打印前会逐张校验二维码，无法完整解码的标签只跳过该张。{skip_note}"
                f"{warn}\n\n"
                f"确认开始？"):
            return

        self._stop_flag.clear()
        self._set_busy(True)
        self.pb.configure(maximum=len(items), value=0)
        self.status(f"准备打印 {len(items)} 张…")
        self._show_task_progress(
            "打印标签", f"正在预校验并打印 {len(items)} 张标签…",
            total=len(items))
        self.log(f"[打印] 请求 {requested_count} 张，跳过 {len(skipped)} 张，"
                 f"实际打印 {len(items)} 张 -> {printer}")

        guard = self.var_guard.get()
        self._print_thread = threading.Thread(
            target=self._print_worker,
            args=(snapshot, printer, guard, list(gate_records)),
            daemon=True)
        self._print_thread.start()

    def _print_to_pdf(self, items, printer, warn, only_selected,
                      requested=None, skipped=(), approved_overrides=0,
                      unapproved=(), snapshot=None, primary_note=""):
        """PDF 虚拟打印机不能接收 ZPL RAW 数据，改为直接生成标准 PDF。"""
        requested = len(items) if requested is None else requested
        skipped = list(skipped)
        initial_dir = self.cfg.get("last_dir") or os.path.join(
            os.path.expanduser("~"), "Documents")
        path = filedialog.asksaveasfilename(
            title="保存标签 PDF",
            initialdir=initial_dir,
            initialfile=_pdf_initial_filename(
                items, self.import_required_fields),
            defaultextension=".pdf",
            filetypes=[("PDF 文件", "*.pdf")])
        if not path:
            return
        pdf_gate_text = self._gate_detail(
            requested, skipped, approved_overrides).replace(
                "实际打印", "实际生成")
        if not messagebox.askyesno(
                "生成 PDF",
                f"当前选择的是【{printer}】。\n"
                "该虚拟打印机不能直接接收 ZPL，程序将生成真正的 PDF 文件。\n\n"
                f"范围：{'当前选中' if only_selected else '全部筛选结果'}\n"
                + (f"{primary_note}\n" if primary_note else "")
                + f"{pdf_gate_text}"
                f"{warn}\n\n确认生成？"):
            return
        self._stop_flag.clear()
        self._set_busy(True)
        self.pb.configure(maximum=len(items), value=0)
        self.status(f"准备生成 PDF：{len(items)} 张…")
        self._show_task_progress(
            "生成标签 PDF", f"正在校验并生成 {len(items)} 张标签…",
            total=len(items))
        self.log(f"[PDF] 请求 {requested} 张，跳过 {len(skipped)} 张，"
                 f"实际生成 {len(items)} 张 -> {path}")
        if skipped:
            self.log("[审核门禁] 跳过的问题行："
                     + "、".join(str(item.get("row", "")) for item in skipped))
        if snapshot is None:
            snapshot = replace(
                self._build_task_snapshot(list(items) + list(skipped)),
                items=tuple(items))
        self._print_thread = threading.Thread(
            target=self._pdf_worker,
            args=(snapshot, path, self.var_guard.get(), list(unapproved)),
            daemon=True)
        self._print_thread.start()

    def _pdf_worker(self, snapshot: TaskSnapshot, path, guard,
                    unapproved=()):
        try:
            items = list(snapshot.items)
            total = len(items)
            export_ctx = snapshot.export_ctx
            reason = self._task_start_invalid_reason(snapshot)
            if reason:
                self._ui_q.put(("error", f"{reason}，PDF 未生成。"))
                return
            # 版式不合格只跳过该张；二维码解码失败仍是致命错误。
            valid, skipped = [], []
            for i, it in enumerate(items, 1):
                if self._stop_flag.is_set():
                    self._ui_q.put(("log", f"[停止] PDF 未生成，{total - i + 1} 张未处理"))
                    self._ui_q.put(("stopped", _stopped_payload(
                        "生成 PDF（预校验）", i - 1, total,
                        "PDF 未生成，已停止。")))
                    return
                reason = self._task_invalid_reason(snapshot)
                if reason:
                    self._ui_q.put((
                        "error", f"{reason}，PDF 未生成，已中止。"))
                    return
                self._ui_q.put(("status", f"校验中 {i}/{total} · {it['cz'] or it['zc']}"))
                if guard:
                    # 预校验使用打印最低分辨率，最终 PDF 仍按模板 DPI
                    # 渲染一次，避免同一标签重复做两次高分辨率绘制。
                    renderer = snapshot.low_renderer_for(it)
                    image = renderer.render(it)
                    v = verify(image, renderer.qr_payload(it))
                    if not v.get("skipped") and not v.get("ok"):
                        # 单张坏码只跳过该张并写入未审核副本；全部坏码才不生成。
                        skipped.append((it, QR_UNREADABLE_REASON))
                        self._ui_q.put((
                            "log",
                            f"[二维码] 跳过第 {it.get('row', '')} 行："
                            f"{QR_UNREADABLE_REASON}"))
                        self._ui_q.put(("progress", i))
                        continue
                    # 版式审核必须与全量审核同一分辨率；203dpi 低分辨率
                    # 只用于二维码可读性预校验，字宽取整不同会误报折行重叠。
                    audit = snapshot.renderer_for(it).layout_audit(it)
                    if audit:
                        row_template = snapshot.template_for(it)
                        detail = "；".join(problem_text(item, row_template)
                                          for item in audit if item)
                        skipped.append((it, detail))
                        self._ui_q.put((
                            "log",
                            f"[审核门禁] 跳过第 {it.get('row', '')} 行：{detail}"))
                        self._ui_q.put(("progress", i))
                        continue
                valid.append(it)
                self._ui_q.put(("progress", i))
            if not valid:
                detail = "\n".join(
                    f"第 {item.get('row', '')} 行：{text}"
                    for item, text in skipped[:5])
                self._ui_q.put((
                    "error",
                    f"本次请求的 {total} 张标签都不合格，没有可生成 PDF 的合格"
                    f"标签，PDF 未生成。\n{detail}"))
                return
            # 门禁阶段和本阶段跳过的问题行合并去重，PDF 成功后才落盘。
            unapproved = self._merge_unapproved_records(
                unapproved, [self._unapproved_row_record(it, text)
                             for it, text in skipped])
            if skipped:
                self._ui_q.put((
                    "log", f"[审核门禁] 跳过 {len(skipped)} 张问题标签，"
                           f"实际生成 {len(valid)} 张"))

            # 停止按正常控制流抛出 _TaskStopped：写 PDF 的临时文件会被
            # write_label_pdf 清理，不会留下半截 PDF，也不弹“打印中止”错误框。
            made = [0]

            def images():
                if snapshot.sheet_enabled:
                    capacity = snapshot.capacity
                    for start in range(0, len(valid), capacity):
                        if self._stop_flag.is_set():
                            raise _TaskStopped()
                        reason = self._task_invalid_reason(snapshot)
                        if reason:
                            raise RuntimeError(f"{reason}，PDF 未生成")
                        page_items = valid[start:start + capacity]
                        self._ui_q.put((
                            "status",
                            f"写入 PDF 第 {start // capacity + 1} 页"))
                        yield self._render_sheet_for_rows(
                            page_items, snapshot.geometry, snapshot.capacity,
                            snapshot.label_w, snapshot.label_h,
                            snapshot.renderer_for)
                        made[0] += 1
                else:
                    for i, it in enumerate(valid, 1):
                        if self._stop_flag.is_set():
                            raise _TaskStopped()
                        reason = self._task_invalid_reason(snapshot)
                        if reason:
                            raise RuntimeError(f"{reason}，PDF 未生成")
                        self._ui_q.put((
                            "status",
                            f"写入 PDF {i}/{len(valid)} · {it['cz'] or it['zc']}"))
                        yield snapshot.renderer_for(it).render(it)
                        made[0] += 1

            pages = write_label_pdf(images(), path, dpi=snapshot.dpi)
            with open(path, "rb") as f:
                header = f.read(5)
            if pages <= 0 or header != b"%PDF-" or os.path.getsize(path) == 0:
                raise RuntimeError("PDF 生成结果无效，请检查保存路径和磁盘空间")
            if self._stop_flag.is_set():
                # 停止请求发生在最后一页之后：仍按“已停止”上报，不谎报完成；
                # 已完整写出的 PDF 保留，并在提示里给出路径。
                self._ui_q.put(("stopped", _stopped_payload(
                    "生成 PDF", pages, pages,
                    f"停止请求在最后一页之后到达，PDF 已完整生成：{path}")))
                return
            # 先处理问题标签副本，再报成功：导出慢也不会让成功状态提前解除。
            self._export_unapproved_after_success(export_ctx, unapproved)
            self._ui_q.put(("pdf_done", (pages, path)))
        except _TaskStopped:
            self._ui_q.put(("log", "[停止] 已停止生成 PDF，临时文件已清理"))
            self._ui_q.put(("stopped", _stopped_payload(
                "生成 PDF", made[0], len(snapshot.items),
                "PDF 未生成（停止前写入的临时文件已清理）。")))
        except Exception as e:
            self._ui_q.put(("error", f"{e}\n\n{traceback.format_exc(limit=2)}"))

    def _print_worker(self, snapshot: TaskSnapshot, printer, guard,
                      unapproved=()):
        try:
            legacy = isinstance(snapshot, (list, tuple))
            if legacy:
                items = list(snapshot)
                export_ctx = None
                start_invalid_reason = lambda: ""
                run_invalid_reason = lambda: ""
                low_renderer_for = lambda _it: self._make_renderer()
                template_for = self._template_for_row
                renderer_for = self._renderer_for_row
                base_renderer = self._make_renderer()
            else:
                items = list(snapshot.items)
                export_ctx = snapshot.export_ctx
                start_invalid_reason = lambda: \
                    self._task_start_invalid_reason(snapshot)
                run_invalid_reason = lambda: \
                    self._task_invalid_reason(snapshot)
                low_renderer_for = snapshot.low_renderer_for
                template_for = snapshot.template_for
                renderer_for = snapshot.renderer_for
                base_renderer = snapshot.base_renderer
            total = len(items)
            reason = start_invalid_reason()
            if reason:
                self._ui_q.put(("error", f"{reason}，未发送任何标签。"))
                return
            # ---- 第一遍：预校验。单张二维码无法解码或版式不合格都只跳过
            #      该张并写入未审核副本；全部标签都不可用时才停止。
            valid, skipped = [], []
            for i, it in enumerate(items, 1):
                if self._stop_flag.is_set():
                    # 预校验阶段停止：一张都没发，必须报“已停止”而不是“完成”。
                    self._ui_q.put((
                        "log", f"[停止] 预校验阶段已取消，{total - i + 1} 张未发送"))
                    self._ui_q.put(("stopped", _stopped_payload(
                        "打印预校验", i - 1, total,
                        "一张都没有发送，未导出未审核通过标签副本。")))
                    return
                reason = run_invalid_reason()
                if reason:
                    self._ui_q.put((
                        "error", f"{reason}，未发送任何标签，已中止。"))
                    return
                self._ui_q.put(("status", f"校验中 {i}/{total} · {it['cz'] or it['zc']}"))
                if guard:
                    r203 = low_renderer_for(it)
                    image = r203.render(it)
                    v = verify(image, r203.qr_payload(it))
                    if not v.get("skipped") and not v.get("ok"):
                        # 单张二维码解不出只跳过该张，坏码行写入未审核副本；
                        # 真正的渲染/文件系统异常仍由外层 except 中止整批。
                        skipped.append((it, QR_UNREADABLE_REASON))
                        self._ui_q.put((
                            "log",
                            f"[二维码] 跳过第 {it.get('row', '')} 行："
                            f"{QR_UNREADABLE_REASON}"))
                        self._ui_q.put(("progress", i))
                        continue
                    # 版式审核与全量审核同用任务 DPI，避免 203dpi 取整差异误报。
                    audit = renderer_for(it).layout_audit(it)
                    if audit:
                        row_template = template_for(it)
                        detail = "；".join(problem_text(item, row_template)
                                          for item in audit if item)
                        skipped.append((it, detail))
                        self._ui_q.put((
                            "log",
                            f"[审核门禁] 跳过第 {it.get('row', '')} 行：{detail}"))
                        self._ui_q.put(("progress", i))
                        continue
                valid.append(it)
                self._ui_q.put(("progress", i))
            if not valid:
                detail = "\n".join(
                    f"第 {item.get('row', '')} 行：{text}"
                    for item, text in skipped[:5])
                self._ui_q.put((
                    "error",
                    f"本次请求的 {total} 张标签都不合格，没有可打印的合格标签，"
                    f"未发送任何标签。\n{detail}"))
                return
            # 门禁阶段与本阶段跳过的问题行合并去重，打印成功后才落盘。
            unapproved = self._merge_unapproved_records(
                unapproved, [self._unapproved_row_record(it, text)
                             for it, text in skipped])
            if skipped:
                self._ui_q.put((
                    "log", f"[审核门禁] 跳过 {len(skipped)} 张问题标签，"
                           f"实际打印 {len(valid)} 张"))

            # ---- 第二遍：逐张发送（校验已在上面过完，这里关掉以免重复开销）
            def progress(done, tot, it, rec):
                self._ui_q.put(("status", f"打印中 {done}/{tot} · {it['cz'] or it['zc']}"))
                self._ui_q.put(("progress_sent", done))

            invalidated = []

            def should_stop():
                if self._stop_flag.is_set():
                    return True
                reason = run_invalid_reason()
                if reason:
                    invalidated.append(reason)
                    return True
                return False

            res = print_labels(valid, printer=printer, guard=False,
                               gap_s=PRINT_GAP, on_progress=progress,
                               should_stop=should_stop,
                               dpi=(None if legacy else snapshot.print_dpi),
                               renderer=base_renderer,
                               renderer_for_item=renderer_for)
            if invalidated:
                # 审核在发送过程中失效：停住后续发送，明确报告而不是“完成”。
                self._ui_q.put((
                    "error",
                    f"{invalidated[0]}，已停止发送（已发送 {len(res)}/"
                    f"{len(valid)} 张），未导出未审核通过标签副本。"))
                return
            # 用户点了停止：print_labels 会返回已经发出的部分记录，这不是
            # 一次正常完成，只按已发送张数上报 done，绝不导出未审核通过副本。
            if self._stop_flag.is_set():
                self._ui_q.put((
                    "log",
                    f"[停止] 已发送 {len(res)}/{len(valid)} 张，"
                    "不导出未审核通过标签副本"))
                self._ui_q.put(("stopped", _stopped_payload(
                    "发送标签", len(res), len(valid),
                    "已发出的标签不回滚；未导出未审核通过标签副本。")))
                return
            # 先处理问题标签副本，再报成功：导出慢也不会误报打印失败。
            self._export_unapproved_after_success(export_ctx, unapproved)
            self._ui_q.put(("done", (len(res), len(valid))))
        except Exception as e:
            self._ui_q.put(("error", f"{e}\n\n{traceback.format_exc(limit=2)}"))

    def stop_print(self):
        self._stop_flag.set()
        self.status("正在停止…")
        # 不确定当前在预校验还是发送中，只说“尽快中止”，不承诺“这张发完”。
        self.log("[停止] 已请求中止，正在当前步骤结束后停止")
        thread = self._layout_audit_thread
        if thread is not None and thread.is_alive():
            # 审核是独立任务：停止要让它真的退出，且旧结果不能标记为当前。
            self._reset_layout_audit()
            self._close_task_progress()
            self._set_busy(False)
            self.status("已停止标签样式全量审核")
            self.log("[停止] 已中止标签样式全量审核，旧结果已作废")

    def _poll_ui(self):
        try:
            while True:
                kind, payload = self._ui_q.get_nowait()
                if kind == "import_done":
                    path, rows, meta, notice, result = payload
                    self._loading_thread = None
                    self._close_task_progress()
                    if notice:
                        self.log(notice)
                    self.load_file(
                        path, sheet=result["sheet"],
                        header_row=result["header_row"],
                        skip_rows=result["skip_rows"],
                        check_summary=result["summary"],
                        exclude_rows=result.get("exclude_rows"),
                        required_fields=result.get("required_fields"),
                        preloaded=(rows, meta))
                elif kind == "import_error":
                    path, message = payload
                    self._loading_thread = None
                    self._close_task_progress()
                    self._load_fail(path, message)
                elif kind == "restore_done":
                    token, session, path, rows, meta, notice = payload
                    if not self._restore_active or token != self._restore_token:
                        # 用户已选新文件取消恢复：迟到的旧结果丢弃，不覆盖新导入
                        continue
                    self._restore_active = False
                    self._loading_thread = None
                    if notice:
                        self.log(notice)
                    info = session.get("file") or {}
                    self._restore_session_ui(session)
                    self._update_task_progress(
                        detail="正在恢复上次的筛选条件、模板与打印设置…")
                    self.status(f"正在恢复上次导入：{os.path.basename(path)}…")
                    try:
                        self.load_file(
                            path, reset_filters=False,
                            sheet=info.get("sheet"),
                            header_row=info.get("header_row"),
                            skip_rows=info.get("skip_rows"),
                            exclude_rows=info.get("exclude_rows"),
                            required_fields=info.get("required_fields"),
                            preloaded=(rows, meta),
                            restore_state=session.get("filters"),
                            restore_search=session.get("search", ""),
                            restored=True)
                    finally:
                        self._close_task_progress()
                elif kind == "restore_error":
                    token, path, message = payload
                    if not self._restore_active or token != self._restore_token:
                        continue
                    self._restore_active = False
                    self._loading_thread = None
                    self._close_task_progress()
                    self.log(f"[恢复] 上次导入的文件恢复失败：{message}")
                    self.status("上次导入的恢复失败，请重新选择 Excel 文件")
                elif kind == "status":
                    self.status(payload)
                elif kind == "log":
                    self.log(payload)
                elif kind == "progress":
                    self.pb.configure(value=payload)
                    self._update_task_progress(
                        done=payload, total=self.pb.cget("maximum"),
                        detail=f"已完成 {payload}/{self.pb.cget('maximum')}")
                elif kind == "progress_sent":
                    self.pb.configure(value=payload)
                    self._update_task_progress(
                        done=payload, total=self.pb.cget("maximum"),
                        detail=f"已发送 {payload}/{self.pb.cget('maximum')}")
                elif kind == "layout_audit_progress":
                    done, total, issue_count = payload
                    self.pb.configure(maximum=total, value=done)
                    self._update_task_progress(
                        done, total, f"已审核 {done}/{total}，问题 {issue_count} 张")
                    self.status(
                        f"标签样式全量审核 {done}/{total} · "
                        f"已发现 {issue_count} 张问题标签")
                elif kind == "layout_audit_done":
                    self._finish_layout_audit(*payload)
                elif kind == "layout_audit_error":
                    token, message = payload
                    if token == self._layout_audit_seq:
                        self._close_task_progress()
                        self._set_busy(False)
                        self.btn_layout_audit.configure(
                            text="标签样式全量审核", state="normal")
                        self.status("标签样式全量审核失败")
                        self.log("[标签样式全量审核] " + message)
                elif kind == "png_progress":
                    done, total, detail = payload
                    self.pb.configure(maximum=max(1, total), value=done)
                    self._update_task_progress(done, total, detail)
                    self.status(f"导出 PNG：{detail}")
                elif kind == "png_done":
                    saved_paths, directory, requested, errors = payload
                    self._set_busy(False)
                    self._close_task_progress()
                    if not saved_paths:
                        self.status("导出失败：没有生成任何 PNG")
                        self.log(
                            f"[导出失败] 0/{requested} 张 -> {directory}")
                        for error in errors[:5]:
                            self.log("[导出失败] " + error)
                        messagebox.showerror(
                            "PNG 导出失败",
                            "没有成功生成任何 PNG 文件。\n\n"
                            + ("\n".join(errors[:5]) or "请检查保存目录是否可写。"),
                            parent=self)
                        return
                    self.status(f"导出完成：{len(saved_paths)}/{requested} 张")
                    self.log(
                        f"[导出] OK {len(saved_paths)}/{requested} 张 -> {directory}")
                    for error in errors[:5]:
                        self.log("[导出失败] " + error)
                    if len(errors) > 5:
                        self.log(f"[导出失败] 另有 {len(errors) - 5} 条")
                    self._reveal_saved_file(saved_paths[0])
                    note = "已打开保存位置并选中首个文件。"
                    if errors:
                        note += f"\n另有 {len(errors)} 张失败，详见运行日志。"
                    messagebox.showinfo(
                        "导出完成",
                        f"已导出 {len(saved_paths)}/{requested} 张 PNG 到："
                        f"\n{directory}\n\n{note}")
                elif kind == "stopped":
                    info = payload or {}
                    stage = info.get("stage") or "任务"
                    done = int(info.get("done") or 0)
                    total = int(info.get("total") or 0)
                    note = info.get("note") or ""
                    text = f"已停止：{stage}"
                    if total:
                        # 停止文案不使用“完成”二字，避免被误读为正常完成。
                        text += f"，已处理 {done}/{total}"
                        if total > done:
                            text += f"，未处理 {total - done}"
                    self.status(text)
                    self.log("[停止] " + text + (f"（{note}）" if note else ""))
                    self._set_busy(False)
                    self._close_task_progress()
                    messagebox.showinfo(
                        "已停止", text + (f"\n\n{note}" if note else ""),
                        parent=self)
                elif kind == "png_error":
                    self._set_busy(False)
                    self._close_task_progress()
                    self.status("PNG 导出失败")
                    self.log("[PNG 导出失败] " + str(payload).splitlines()[0])
                    messagebox.showerror("PNG 导出失败", payload)
                elif kind == "done":
                    sent, total = payload
                    self.status(f"完成：已发送 {sent} 张")
                    self.log(f"[完成] 已发送 {sent}/{total} 张，队列已交给打印机")
                    if sent < total:
                        self.log("        有未发送的，检查是否点了停止。")
                    self._set_busy(False)
                    self._close_task_progress()
                elif kind == "pdf_done":
                    pages, path = payload
                    self.status(f"PDF 已生成：{pages} 页")
                    self.log(f"[PDF] 已生成 {pages} 页 -> {path}")
                    self._set_busy(False)
                    self._close_task_progress()
                    self._reveal_saved_file(path)
                    messagebox.showinfo(
                        "PDF 已生成",
                        f"已生成 {pages} 页标签 PDF：\n{path}\n\n"
                        "已打开保存位置并选中该文件。")
                elif kind == "unapproved_export":
                    _path, count = payload
                    self.status(f"未审核通过标签 {count} 行已单独导出")
                elif kind == "unapproved_export_error":
                    # 打印/PDF 已经成功，仅副本导出失败：只提示，不回滚成功状态，
                    # 也不能落到下面的通用 error 分支弹出“打印中止”。
                    info = payload or {}
                    message = str(info.get("message") or "未知错误")
                    source = str(info.get("source") or "")
                    self.status("未审核副本导出失败（打印/PDF 已成功）")
                    self.log(f"[问题标签] 导出失败摘要：{message}")
                    detail = f"错误摘要：{message}"
                    if source:
                        detail += f"\n源文件：{source}"
                    messagebox.showwarning(
                        "未审核副本导出失败",
                        "打印/PDF 已成功，但未审核副本导出失败。\n\n"
                        + detail
                        + "\n\n请根据运行日志处理，已完成的打印/PDF 不受影响。",
                        parent=self)
                elif kind == "error":
                    self.status("出错，已中止")
                    self.log("[出错] " + str(payload).splitlines()[0])
                    self._set_busy(False)
                    self._close_task_progress()
                    messagebox.showerror("打印中止", payload)
        except queue.Empty:
            pass
        self._poll_id = self.after(100, self._poll_ui)

    # -------------------------------------------------------- 导出 PNG ----
    def _reveal_saved_file(self, path: str):
        path = os.path.abspath(path)
        if not os.path.exists(path):
            self.log(f"[定位文件] 文件不存在：{path}")
            return
        try:
            if os.name == "nt":
                subprocess.Popen(
                    ["explorer.exe", f"/select,{path}"],
                    stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            elif sys.platform == "darwin":
                subprocess.Popen(
                    ["open", "-R", path],
                    stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            else:
                subprocess.Popen(
                    ["xdg-open", os.path.dirname(path)],
                    stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        except Exception as e:
            self.log(f"[定位文件] 无法打开保存位置：{e}")

    def export_png(self):
        if self._task_busy_block("开始新的导出任务"):
            return
        items = self._selected_rows() or list(self.view)
        if not items:
            messagebox.showinfo("没有内容", "当前筛选结果是空的。")
            return
        items, pk_records, primary_error = self._split_primary_key_items(items)
        if primary_error:
            messagebox.showerror(
                "二维码主键唯一性校验未通过",
                primary_error + "\n\n请重新选择唯一主键字段后再导出。",
                parent=self)
            return
        if pk_records:
            choice = show_primary_key_problem_dialog(
                self, LabelRenderer.primary_key_audit_message(
                    self._primary_key_audit()),
                lambda: self._export_primary_key_problem_rows(pk_records))
            if choice != "continue":
                return
            self.log(f"[主键校验] 有 {len(pk_records)} 行二维码主键重复或为空，"
                     "已跳过（问题数据未导出 PNG）")
            if not items:
                messagebox.showwarning(
                    "没有可导出的合格标签",
                    "本次选择的标签全部存在二维码主键重复或为空，"
                    "没有可导出的标签。", parent=self)
                return
        # PNG 也是标签交付物：与打印共用同一全量审核门禁。
        error = self._batch_print_audit_error()
        if error:
            messagebox.showwarning(
                "请先完成标签数据全量审核", error, parent=self)
            return
        requested_count = len(items)
        items, skipped, approved_overrides = self._printable_audit_items(items)
        if not items:
            messagebox.showwarning(
                "没有合格的标签，不能导出",
                f"本次请求 {requested_count} 张标签审核都有问题，"
                "没有一张合格标签，本次已停止。\n\n"
                f"{self._gate_detail(requested_count, skipped)}",
                parent=self)
            return
        d = filedialog.askdirectory(title=f"选择保存目录（将导出 {len(items)} 张 PNG）")
        if not d:
            return
        snapshot = self._build_task_snapshot(items)
        total_units = (
            (len(items) + snapshot.capacity - 1) // snapshot.capacity
            if snapshot.sheet_enabled else len(items))
        self._stop_flag.clear()
        self._set_busy(True)
        self.pb.configure(maximum=max(1, total_units), value=0)
        self.status(f"准备导出 {len(items)} 张 PNG…")
        self._show_task_progress(
            "导出标签 PNG", f"正在导出 {len(items)} 张标签…",
            total=total_units)
        self._print_thread = threading.Thread(
            target=self._png_export_worker,
            args=(snapshot, d), daemon=True)
        self._print_thread.start()

    def _png_export_worker(self, snapshot: TaskSnapshot, directory):
        try:
            items = list(snapshot.items)
            template = snapshot.template
            reason = self._task_start_invalid_reason(snapshot)
            if reason:
                self._ui_q.put(("png_error", f"{reason}，未导出任何文件。"))
                return
            saved_paths = []
            errors = []
            capacity = snapshot.capacity
            # ---- 第一遍：逐张二维码校验。单张坏码只跳过该张（记入
            #      qr_skipped），全部坏码才停止、不导出任何文件。
            valid, qr_skipped = [], []
            for i, item in enumerate(items, 1):
                if self._stop_flag.is_set():
                    self._ui_q.put((
                        "log", f"[停止] PNG 导出已取消，{len(items) - i + 1} 张未处理"))
                    self._ui_q.put(("stopped", _stopped_payload(
                        "导出 PNG（校验）", i - 1, len(items),
                        "未导出任何文件。")))
                    return
                reason = self._task_invalid_reason(snapshot)
                if reason:
                    self._ui_q.put((
                        "png_error",
                        f"{reason}，已停止导出（未写出任何文件）。"))
                    return
                self._ui_q.put((
                    "status",
                    f"校验中 {i}/{len(items)} · {item['cz'] or item['zc']}"))
                renderer = snapshot.low_renderer_for(item)
                image = renderer.render(item)
                check = verify(image, renderer.qr_payload(item))
                if not check.get("skipped") and not check.get("ok"):
                    qr_skipped.append((item, QR_UNREADABLE_REASON))
                    self._ui_q.put((
                        "log",
                        f"[二维码] 跳过第 {item.get('row', '')} 行："
                        f"{QR_UNREADABLE_REASON}"))
                    continue
                valid.append(item)
            if not valid:
                detail = "\n".join(
                    f"第 {item.get('row', '')} 行：{text}"
                    for item, text in qr_skipped[:5])
                self._ui_q.put((
                    "png_error",
                    f"本次请求的 {len(items)} 张标签都不合格，所有二维码都无法"
                    f"完整解码，未导出任何文件。\n{detail}"))
                return
            total = ((len(valid) + capacity - 1) // capacity
                     if snapshot.sheet_enabled else len(valid))
            # ---- 第二遍：按快照渲染并保存；同名文件自动加序号。
            invalid_reason = ""
            if snapshot.sheet_enabled:
                for page, start in enumerate(
                        range(0, len(valid), capacity), 1):
                    if self._stop_flag.is_set():
                        break
                    invalid_reason = self._task_invalid_reason(snapshot)
                    if invalid_reason:
                        break
                    try:
                        image = self._render_sheet_for_rows(
                            valid[start:start + capacity], snapshot.geometry,
                            snapshot.capacity, snapshot.label_w,
                            snapshot.label_h, snapshot.renderer_for)
                        name = f"{template['name']}_第{page}页.png"
                        name = "".join(
                            c for c in name if c not in '\\/:*?"<>|')
                        output_path = _unique_output_path(
                            os.path.join(directory, name))
                        image.save(
                            output_path, dpi=(snapshot.dpi, snapshot.dpi))
                        saved_paths.append(output_path)
                    except Exception as e:
                        errors.append(f"第{page}页：{e}")
                    self._ui_q.put(
                        ("png_progress", (page, total, f"第 {page}/{total} 页")))
            else:
                for index, item in enumerate(valid, 1):
                    if self._stop_flag.is_set():
                        break
                    invalid_reason = self._task_invalid_reason(snapshot)
                    if invalid_reason:
                        break
                    try:
                        safe = "".join(
                            c for c in (item["cz"] or item["zc"])
                            if c not in '\\/:*?"<>|')
                        name = (f"{safe}_{item['zc']}.png"
                                if item["cz"] and item["zc"]
                                else f"{safe}.png")
                        output_path = _unique_output_path(
                            os.path.join(directory, name))
                        snapshot.renderer_for(item).render(item).save(
                            output_path, dpi=(snapshot.dpi, snapshot.dpi))
                        saved_paths.append(output_path)
                    except Exception as e:
                        errors.append(f"{item['cz'] or item['zc']}：{e}")
                    if index % 10 == 0 or index == total:
                        self._ui_q.put((
                            "png_progress",
                            (index, total, f"第 {index}/{total} 张")))
            if invalid_reason:
                self._ui_q.put((
                    "png_error",
                    f"{invalid_reason}，已停止导出（已保存 "
                    f"{len(saved_paths)}/{total} 个文件）。"))
                return
            if self._stop_flag.is_set():
                self._ui_q.put(("stopped", _stopped_payload(
                    "导出 PNG", len(saved_paths), total,
                    f"已保存 {len(saved_paths)}/{total} 个文件，"
                    f"保存在：{directory}")))
                return
            # 坏码标签已跳过，把原因带回完成提示，避免用户以为全部导出成功。
            errors.extend(f"第{item.get('row', '')}行：{text}"
                          for item, text in qr_skipped)
            self._ui_q.put((
                "png_done",
                (saved_paths, directory, len(items), errors)))
        except Exception as e:
            self._ui_q.put((
                "png_error", f"{e}\n\n{traceback.format_exc(limit=2)}"))


if __name__ == "__main__":
    app = App()
    if "--selftest" in sys.argv:
        # 无界面自检：读表 + 渲染 + 扫码解码，确认核心链路通
        # 用法：python app.py --selftest [某个 Excel]
        # 打包成 exe 后没有控制台，把结果写到 %TEMP%\assetlabel_selftest.txt，
        # 现场排查「打不出来」时先看这个文件
        if FROZEN:
            log_path = os.path.join(os.environ.get("TEMP", "."),
                                    "assetlabel_selftest.txt")
            sys.stdout = sys.stderr = open(log_path, "w",
                                           encoding="utf-8", buffering=1)
        i = sys.argv.index("--selftest")
        p = (sys.argv[i + 1] if len(sys.argv) > i + 1
             else r"C:\Users\ASUS\Desktop\信息资产（新）xlsx(1).xlsx")
        rows, meta = read_any_sheet(p)
        print(f"文件: {os.path.basename(p)}")
        print(f"读取 {meta['count']} 台 | sheet={meta['sheet']} 表头行={meta['header_row']}")
        print(f"识别列: {meta['columns']}")
        print(f"缺失字段: {meta['missing']}")
        print(f"无财政编号: {meta.get('no_cz')} | 无资产编号: {meta.get('no_zc')}"
              f" | 跳过: {meta.get('skipped_reasons')}")
        print(f"列元数据: {len(meta['column_meta'])} 列 | 候选字段: "
              f"{[c['source'] for c in meta['candidates']]}")
        manual_text = load_manual_text()
        if "新版概览与阅读路线" not in manual_text:
            raise RuntimeError(f"帮助说明书读取失败：{MANUAL_HTML_PATH}")
        print(f"帮助说明书: {len(manual_text)} 字符 | 正文=OK "
              f"| HTML={'OK' if os.path.isfile(MANUAL_HTML_PATH) else '缺失'} "
              f"| PDF={'OK' if os.path.isfile(MANUAL_PDF_PATH) else '缺失'}")
        r203 = LabelRenderer(dpi=203)
        bad = 0
        for it in rows:
            probs = r203.audit(it)
            if probs:
                bad += 1
                print(f"  [版面] {it['cz'] or it['zc']}: {probs}")
        print(f"版面体检: {len(rows)} 台，问题 {bad} 台")
        for it in rows[:3]:
            v = verify(r203.render(it), r203.qr_payload(it))
            print(f"  {it['cz'] or it['zc']} 科室={it['dept']!r} 校验={'OK' if v.get('ok') else 'FAIL'}")
        app.destroy()
    else:
        # 支持「把 Excel 拖到启动器上」直接打开；带文件参数时不恢复旧会话
        opened_from_arg = False
        for a in sys.argv[1:]:
            if a.lower().endswith((".xlsx", ".xlsm", ".csv")) and os.path.isfile(a):
                app.open_import_check(a)
                opened_from_arg = True
                break
        if not opened_from_arg:
            app.schedule_session_restore()
        app.mainloop()
