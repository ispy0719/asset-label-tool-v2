# -*- coding: utf-8 -*-
"""资产标签渲染器 —— 多尺寸模板标签，含可配置内容二维码。

设计规格见同目录 DESIGN.md。
本模块只产出 PIL Image，不涉及打印机，便于嵌进前端/后端/桌面程序。

核心约束（改动前务必读 DESIGN.md 的「硬约束」一节）：
- 二维码默认承载标签上显示的全部字段，模块数随字段增减，因此边长必须动态计算，
  按模块数动态放大，且每模块落纸宽度不小于 QR_MIN_MODULE_MM（0.33mm）；
  低于该密度在热敏打印后会因墨晕扫不出来。
- 24 位财政编号单行会缩到 3mm 以下，失去主标识地位，必须拆两行。

用法：
    from label_renderer import LabelRenderer, load_rows
    r = LabelRenderer(dpi=300)              # 屏显/PDF 用 300
    img = r.render(item)                     # item 见 load_rows() 返回结构
    img.save("label.png", dpi=(300, 300))
"""
from __future__ import annotations

import os
import re
import json
import math
import unicodedata
import hashlib
from collections import Counter
from PIL import Image, ImageDraw, ImageFont, ImageOps
import qrcode
from label_template import (FONT_FILES, default_template, normalize_template,
                            sheet_capacity)

# ---------------------------------------------------------------- 默认值 ----
DEFAULT_FONT = r"C:\Windows\Fonts\simhei.ttf"          # 黑体，笔画实，热敏打印不糊
ORG_DEFAULT = "上海市黄浦区香山中医医院（黄家路院区）"   # 标签机构名（用户指定保留院区）
HOSPITAL_TAG = "固定资产"

# ------------------------------------------------------ 版面常量（毫米）----
W_MM, H_MM = 60.0, 40.0
MARGIN = 2.0                # 安全边距
X0, XR = MARGIN, W_MM - MARGIN          # 2.0 / 58.0
CODE_W = 36.0               # 编号区可用宽度（x 2.0 -> 38.0）

HEADER_SZ = 2.1             # 页眉字号
HEADER_Y = 1.5
RULE_Y = 4.2                # 页眉分隔线
RULE_H = 1.2

BODY = 2.2                  # 正文字号（科室/名称/型号/入账日期）
BODY_TOP = 5.0
STEP_1LINE = 3.4            # 型号单行时的正文行距
STEP_2LINE = 2.9            # 型号折两行时收紧
INDENT = 4.6                # 型号续行缩进（约两字）
MODEL_LINE_H = 3.1          # 型号行高

CZ_LABEL_Y = 20.2
CZ_VALUE_Y = 21.4
CZ_LABEL_SZ = 1.5
CZ_MAX_SZ = 4.0             # 财政编号最大字号（主标识）
CZ_SPLIT_MIN_SZ = 2.8       # 拆两行后的字号下限
ZC_MAX_SZ = 3.0             # 资产编号字号（次标识，固定小于财政编号）

QR_MIN = 17.2               # 二维码默认最小边长（实际由模块数×最小模块宽动态决定）
QR_QUIET = 2                # 静区模块数
QR_DOTS_PER_MODULE = 3      # @203dpi 每模块最少打印点数（2 点热敏墨晕会糊边）
QR_MIN_MODULE_MM = 0.33     # 每模块落纸最小宽度（按渲染 dpi 换算点数：203→3、300→4、600→8）

LINE_GAP = 0.5              # 编号行间距
ZC_LABEL_GAP = 0.9          # 资产编号小标签相对上一块底部的间距
ZC_VALUE_GAP = 1.2

# ------------------------------------------------------ Logo 自动找位（毫米）----
LOGO_GAP_MM = 0.4           # Logo 与已有内容之间至少留出的空隙
LOGO_SCAN_STEP_MM = 0.5     # 空白位置扫描步长；固定步长保证同输入结果可重复
LOGO_SHRINK_STEP = 0.9      # 找不到整块空白时每次缩小的比例（保持宽高比）
LOGO_MIN_SIZE_MM = 3.0      # 自动缩小到这个尺寸仍放不下就放弃，交给手动摆放

BREAK_AFTER = set("：（）、，。；/·)）")

# 二维码载荷密度阈值（UTF-8 字节）。只用于界面提示，不自动删字段：
# 软阈值以上提示“偏高”，硬阈值以上提示“过高”，203dpi 热敏打印很可能解不出。
QR_PAYLOAD_WARN_BYTES = 220
QR_PAYLOAD_DANGER_BYTES = 400


def qr_payload_stats(payload: str) -> dict:
    """统计二维码载荷的字符/字节/字段规模，并给出密度等级。

    与 ``verify()`` 的逐张硬校验互补：这里只做编辑期提示，
    真正能否解码仍以打印前每张标签的 verify 结果为准。
    """
    text = payload or ""
    char_count = len(text)
    byte_count = len(text.encode("utf-8"))
    field_count = sum(1 for line in text.splitlines() if line.strip())
    if byte_count <= QR_PAYLOAD_WARN_BYTES:
        level, level_text = "normal", "正常"
    elif byte_count <= QR_PAYLOAD_DANGER_BYTES:
        level, level_text = "high", "偏高"
    else:
        level, level_text = "too_high", "过高"
    return {
        "chars": char_count,
        "bytes": byte_count,
        "fields": field_count,
        "level": level,
        "level_text": level_text,
        "warn": byte_count > QR_PAYLOAD_WARN_BYTES,
        "danger": byte_count > QR_PAYLOAD_DANGER_BYTES,
        "warn_threshold": QR_PAYLOAD_WARN_BYTES,
        "danger_threshold": QR_PAYLOAD_DANGER_BYTES,
    }


# ------------------------------------------------------------ 工具函数 ----
def clean_model(s: str) -> str:
    """去掉型号字段里的「另附：」等引导词（三类变体），保留其余内容与括号。"""
    if not s:
        return ""
    for p in ("另附：", "另附:", "另附 "):
        s = s.replace(p, "")
    return s.replace("另附", "").strip()


def display_width(s: str) -> int:
    """估算显示宽度：全角算 2，半角算 1。用于挑「最长」样张。"""
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in s)


# 地点字段里这些写法等于「没有地点」，不能当成真实库房拼进科室
LOC_EMPTY = {"", "无", "/", "-", "—", "－", "／", "未知", "待定"}


def merge_dept(dept: str, loc: str) -> str:
    """使用部门 + 存放地点合并成「科室」：地点已在部门内则不重复。

    地点写「无」/空/斜杠这类占位值时只保留部门，否则会拼成
    「财务科（黄）（无）」这种明显是数据缺陷的样子。
    """
    dept = (dept or "").strip()
    loc = (loc or "").strip()
    if loc in LOC_EMPTY or loc in dept:
        return dept
    return f"{dept}（{loc}）"


def primary_code(it: dict) -> tuple:
    """返回 (主标识文本, 行首标签, 是否存在财政编号)。

    有财政编号时它就是主标识，资产编号排在下面一行；
    分批盘点表里没有财政编号时，资产编号顶到主标识位，不会留一行空白。
    """
    cz = (it.get("cz") or "").strip()
    if cz:
        return cz, "财政编号", True
    return (it.get("zc") or "").strip(), "资产编号", False


# --------------------------------------------------------------- 渲染器 ----
class LabelRenderer:
    """按模板渲染标签；预览、PNG、PDF、ZPL 共用同一条绘制路径。"""

    def __init__(self, dpi: int | None = None, org: str | None = None,
                 font_path: str | None = None, template: dict | None = None):
        self.template = normalize_template(template or default_template())
        self.dpi = int(dpi or self.template["dpi"])
        self.org = (org if org is not None
                    else self.template["header"]["hospital_text"])
        self.asset_tag = self.template["header"]["asset_tag_text"]
        self.font_path = (font_path
                          or FONT_FILES.get(self.template.get("font_family"),
                                            DEFAULT_FONT))
        self.width_mm = float(self.template["width_mm"])
        self.height_mm = float(self.template["height_mm"])
        self.margin = float(self.template["margin_mm"])
        self.W = int(round(self.width_mm / 25.4 * self.dpi))
        self.H = int(round(self.height_mm / 25.4 * self.dpi))
        self._font_cache = {}
        self._qr_required_cache = {}
        self._qr_matrix_cache = {}
        self._qr_payload_cache = {}
        self._primary_key_mapping_cache = {}
        # 行级缓存按“稳定行键 + 模板签名”区分，不用 id(dict)：对象回收后
        # id 可能被新行复用，旧缓存会串到新行，二维码内容就会错。
        self._cache_sig = self._template_cache_signature()
        self._logo_source_key = None
        self._logo_source_image = None
        self._logo_render_key = None
        self._logo_render_image = None

    # -- 行级缓存键 --
    def _template_cache_signature(self) -> str:
        """模板缓存签名：模板内容 + 机构名 + 资产标识，任一变化即换键。"""
        try:
            body = json.dumps(self.template, ensure_ascii=False, sort_keys=True)
        except (TypeError, ValueError):
            body = str(self.template)
        return hashlib.sha256(
            f"{body}|{self.org}|{self.asset_tag}".encode("utf-8")).hexdigest()

    def _row_cache_key(self, it: dict) -> tuple:
        """稳定行键：Excel 行号、完整行内容和模板签名。

        任一参与显示、主键或二维码的字段变化都会换键，不会命中旧值。
        """
        try:
            content = json.dumps(
                it, ensure_ascii=False, sort_keys=True, default=str)
        except (TypeError, ValueError):
            content = str(it)
        content_sig = hashlib.sha256(
            content.encode("utf-8")).hexdigest()[:16]
        return (int(it.get("row") or 0), str(it.get("cz") or ""),
                str(it.get("zc") or ""), content_sig, self._cache_sig)

    def clear_row_caches(self) -> None:
        """切换文件/批次后清空行级缓存（二维码载荷、主键映射）。"""
        self._qr_payload_cache.clear()
        self._primary_key_mapping_cache.clear()

    def _cache_put(self, cache: dict, key, value) -> None:
        # 有界缓存：极端大批量时不无限增长；超出上限整体清空最省事。
        if len(cache) >= 20000:
            cache.clear()
        cache[key] = value

    # -- 单位与字体 --
    def mm(self, v: float) -> float:
        return v / 25.4 * self.dpi

    def font(self, sz_mm: float,
             family: str | None = None) -> ImageFont.FreeTypeFont:
        family = family if family in FONT_FILES else self.template.get(
            "font_family", "黑体")
        path = FONT_FILES.get(family, self.font_path)
        key = (path, round(float(sz_mm), 3))
        if key not in self._font_cache:
            self._font_cache[key] = ImageFont.truetype(
                path, max(6, int(round(self.mm(sz_mm)))))
        return self._font_cache[key]

    def wmm(self, s: str, sz_mm: float,
            family: str | None = None) -> float:
        b = self.font(sz_mm, family).getbbox(s)
        return (b[2] - b[0]) / self.dpi * 25.4

    def fit_sz(self, s: str, max_w: float, max_sz: float, min_sz: float) -> float:
        sz = max_sz
        while sz > min_sz and self.wmm(s, sz) > max_w:
            sz -= 0.05
        return round(sz, 2)

    def _text(self, draw, xy, text, size_mm, bold=False,
              family: str | None = None, color: str = "#000000", **kwargs):
        stroke = max(0, int(round(self.mm(0.07)))) if bold else 0
        draw.text(xy, text, font=self.font(size_mm, family), fill=color,
                  stroke_width=stroke, stroke_fill=color, **kwargs)

    def _field(self, key: str) -> dict:
        return next((f for f in self.template["fields"] if f["key"] == key),
                    {"key": key, "label": key, "visible": False,
                     "font_mm": 2.2, "bold": False, "max_lines": 1,
                     "indent_mm": 0.0, "label_font_mm": 1.5})

    def _field_value(self, it: dict, field: dict) -> str:
        """读取标签正文内容；人工填写时优先使用人工内容。"""
        if field.get("content_mode") == "manual":
            return str(field.get("content_text") or "")
        return self.source_field_value(it, field)

    def source_field_value(self, it: dict, field: dict) -> str:
        """读取字段对应的 Excel 原值，不受人工内容影响。"""
        key = field.get("key") or ""
        if key in it and key not in ("raw", "raw_by_index"):
            return str(it.get(key) or "").strip()
        raw = it.get("raw") or {}
        raw_key = (field.get("raw_key") or field.get("source")
                   or field.get("label") or key)
        return str(raw.get(raw_key) or raw.get(key) or "").strip()

    def primary_key_field(self) -> str:
        field_key = str(
            (self.template.get("qr") or {}).get("primary_key_field") or ""
        ).strip()
        if not field_key:
            return ""
        valid = {field["key"] for field in self.template.get("fields") or []}
        if field_key in valid:
            return field_key
        for desc in self.template.get("_available_fields") or []:
            if desc.get("key") == field_key:
                return field_key
        return field_key

    def primary_key_mapping(self, it: dict) -> dict:
        """返回二维码主键与 Excel 原始值的对应关系。"""
        cache_key = self._row_cache_key(it)
        cached = self._primary_key_mapping_cache.get(cache_key)
        if cached is not None:
            return dict(cached)
        field_key = self.primary_key_field()
        if not field_key:
            return {
                "primary_key": "", "field_key": "", "field_label": "",
                "original": "", "row": int(it.get("row") or 0),
                "cz": str(it.get("cz") or ""), "zc": str(it.get("zc") or ""),
                "name": str(it.get("name") or ""),
            }
        field = self._field(field_key)
        original = self.source_field_value(it, field)
        if re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9._-]{0,63}", original or ""):
            primary_key = original
        else:
            asset_identity = (
                str(it.get("cz") or "").strip()
                or str(it.get("zc") or "").strip()
                or f"row:{it.get('row') or ''}")
            seed = "\0".join([
                field_key, asset_identity, str(it.get("row") or ""),
            ])
            primary_key = "AK" + hashlib.sha256(
                seed.encode("utf-8")).hexdigest()[:10].upper()
        result = {
            "primary_key": primary_key,
            "field_key": field_key,
            "field_label": str(field.get("label") or field_key),
            "original": original,
            "row": int(it.get("row") or 0),
            "cz": str(it.get("cz") or ""),
            "zc": str(it.get("zc") or ""),
            "name": str(it.get("name") or ""),
        }
        self._cache_put(self._primary_key_mapping_cache, cache_key, dict(result))
        return result

    def primary_key_value(self, it: dict) -> str:
        return self.primary_key_mapping(it)["primary_key"]

    def primary_key_audit(self, rows: list) -> dict:
        """全量检查主键原值和生成主键是否唯一。"""
        field_key = self.primary_key_field()
        if not field_key:
            return {
                "ok": False, "field_key": "",
                "reason": "未绑定二维码关联主键",
                "missing_rows": [],
                "duplicate_values": {}, "generated_duplicates": {},
                "entries": [],
            }
        entries = [self.primary_key_mapping(row) for row in rows]
        by_original = {}
        by_generated = {}
        missing_rows = []
        for entry in entries:
            if not entry["original"]:
                missing_rows.append(entry["row"])
            by_original.setdefault(entry["original"], []).append(entry["row"])
            by_generated.setdefault(
                entry["primary_key"], []).append(entry["row"])
        duplicate_values = {
            value: row_numbers for value, row_numbers in by_original.items()
            if value and len(row_numbers) > 1
        }
        generated_duplicates = {
            key: row_numbers for key, row_numbers in by_generated.items()
            if key and len(row_numbers) > 1
        }
        return {
            "ok": (not missing_rows and not duplicate_values
                   and not generated_duplicates),
            "field_key": field_key,
            "missing_rows": missing_rows,
            "duplicate_values": duplicate_values,
            "generated_duplicates": generated_duplicates,
            "entries": entries,
        }

    @staticmethod
    def primary_key_problem_records(audit: dict) -> list:
        """把主键校验结果转成可直接导出的问题行记录。

        每行含 ``row/cz/zc/name/issues``；``issues`` 即「问题分析」列内容，
        说明该行资产为什么不能生成标签（主键为空/原值重复/生成主键重复）。
        """
        problems: dict = {}

        def add(row_no, text):
            try:
                row_no = int(row_no)
            except (TypeError, ValueError):
                return
            if row_no <= 0:
                return
            current = problems.get(row_no)
            if current and text in current:
                return
            problems[row_no] = "；".join(
                part for part in (current, text) if part)

        entries = {
            int(entry.get("row") or 0): entry
            for entry in audit.get("entries") or []
            if entry.get("row")}
        field_label = ""
        for entry in entries.values():
            field_label = str(entry.get("field_label") or "").strip()
            if field_label:
                break
        if not field_label:
            field_label = str(audit.get("field_key") or "主键")

        for row_no in audit.get("missing_rows") or []:
            add(row_no,
                f"二维码主键（{field_label}）为空，无法生成唯一二维码主键，"
                "不能生成标签")
        for value, rows in (audit.get("duplicate_values") or {}).items():
            rows = list(rows or [])
            where = "、".join(str(r) for r in rows[:8])
            if len(rows) > 8:
                where += " 等"
            text = (f"二维码主键原值重复「{value}」"
                    f"（出现在第 {where} 行），主键不唯一，不能生成标签")
            for row_no in rows:
                add(row_no, text)
        for key, rows in (audit.get("generated_duplicates") or {}).items():
            rows = list(rows or [])
            where = "、".join(str(r) for r in rows[:8])
            if len(rows) > 8:
                where += " 等"
            text = (f"生成主键重复「{key}」"
                    f"（出现在第 {where} 行），主键不唯一，不能生成标签")
            for row_no in rows:
                add(row_no, text)
        records = []
        for row_no in sorted(problems):
            entry = entries.get(row_no) or {}
            records.append({
                "row": row_no,
                "cz": entry.get("cz") or "",
                "zc": entry.get("zc") or "",
                "name": entry.get("name") or "",
                "issues": problems[row_no],
            })
        return records

    @staticmethod
    def primary_key_audit_message(audit: dict) -> str:
        if audit.get("ok"):
            return ""
        if audit.get("reason"):
            return str(audit["reason"])
        parts = []
        missing = audit.get("missing_rows") or []
        if missing:
            shown = "、".join(str(row) for row in missing[:12])
            parts.append(
                f"有 {len(missing)} 行主键为空（Excel 第 {shown} 行"
                f"{' 等' if len(missing) > 12 else ''}）")
        duplicates = audit.get("duplicate_values") or {}
        if duplicates:
            examples = []
            for value, rows in list(duplicates.items())[:5]:
                row_text = "、".join(str(row) for row in rows[:8])
                examples.append(f"「{value}」出现在第 {row_text} 行")
            parts.append(
                f"有 {len(duplicates)} 个重复原值：" + "；".join(examples))
        generated = audit.get("generated_duplicates") or {}
        if generated:
            examples = []
            for key, rows in list(generated.items())[:5]:
                examples.append(
                    f"{key} 出现在第 "
                    + "、".join(str(row) for row in rows[:8]) + " 行")
            parts.append(
                f"生成主键重复 {len(generated)} 个：" + "；".join(examples))
        return "。\n".join(parts) + "。"

    def _logo_source(self):
        logo = self.template.get("logo") or {}
        path = str(logo.get("path") or "")
        if not logo.get("visible") or not path or not os.path.isfile(path):
            return None
        try:
            mtime = os.path.getmtime(path)
            key = (os.path.abspath(path), mtime)
            if key != self._logo_source_key:
                with Image.open(path) as source:
                    self._logo_source_image = source.convert("RGBA").copy()
                self._logo_source_key = key
                self._logo_render_key = None
            return self._logo_source_image
        except Exception:
            return None

    def _logo_render_image_for(self, box_w_px: int, box_h_px: int,
                               keep_ratio: bool):
        """按像素外框缩放 Logo；同一外框只算一次，预览和打印共用。"""
        key = (self._logo_source_key, box_w_px, box_h_px, bool(keep_ratio))
        if key != self._logo_render_key:
            source = self._logo_source()
            if source is None:
                return None
            if keep_ratio:
                fitted = ImageOps.contain(
                    source, (box_w_px, box_h_px), Image.Resampling.LANCZOS)
            else:
                fitted = source.resize(
                    (box_w_px, box_h_px), Image.Resampling.LANCZOS)
            self._logo_render_image = fitted
            self._logo_render_key = key
        return self._logo_render_image

    def logo_render_size_mm(self, width_mm: float, height_mm: float,
                            keep_ratio: bool | None = None):
        """给定外框尺寸，返回 Logo 实际落在标签上的毫米宽高；无图返回 None。"""
        if self._logo_source() is None:
            return None
        if keep_ratio is None:
            keep_ratio = bool((self.template.get("logo") or {}).get(
                "keep_ratio", True))
        box_w = max(1, int(round(self.mm(max(1.0, float(width_mm))))))
        box_h = max(1, int(round(self.mm(max(1.0, float(height_mm))))))
        image = self._logo_render_image_for(box_w, box_h, bool(keep_ratio))
        if image is None:
            return None
        return (image.width / self.dpi * 25.4,
                image.height / self.dpi * 25.4)

    def logo_rect_mm(self):
        logo = self.template.get("logo") or {}
        if not logo.get("visible"):
            return None
        if self._logo_source() is None:
            return None
        box_w = max(1, int(round(self.mm(float(logo["width_mm"])))))
        box_h = max(1, int(round(self.mm(float(logo["height_mm"])))))
        image = self._logo_render_image_for(
            box_w, box_h, logo.get("keep_ratio", True))
        if image is None:
            return None
        return (
            float(logo["x_mm"]), float(logo["y_mm"]),
            image.width / self.dpi * 25.4,
            image.height / self.dpi * 25.4,
        )

    # -- 自动找位：先量障碍区，再在安全区里找最空的一块 --
    def header_anchors_mm(self) -> tuple:
        """返回 (医院抬头 x, y, 固定资产标识 x, y)，单位毫米。

        医院抬头 x 是文字左锚点，固定资产标识 x 是文字右锚点，y 都是文字顶部。
        旧模板没有独立坐标时回落到默认位置：左右边距对齐、共用 header.y_mm。
        """
        header = self.template["header"]
        shared_y = float(header["y_mm"])
        hospital_x = header.get("hospital_x_mm")
        hospital_y = header.get("hospital_y_mm")
        asset_x = header.get("asset_tag_x_mm")
        asset_y = header.get("asset_tag_y_mm")
        return (
            self.margin if hospital_x is None else float(hospital_x),
            shared_y if hospital_y is None else float(hospital_y),
            (self.width_mm - self.margin) if asset_x is None
            else float(asset_x),
            shared_y if asset_y is None else float(asset_y),
        )

    def header_element_style(self, region: str) -> dict:
        """页眉元素自己的字号/字体/颜色/加粗；旧模板缺键时回落共享设置。"""
        header = self.template["header"]
        prefix = "hospital" if region == "hospital" else "asset_tag"
        size = header.get(f"{prefix}_font_mm")
        family = header.get(f"{prefix}_font_family")
        return {
            "size_mm": float(header["font_mm"]) if size in (None, "")
            else float(size),
            "family": (family if family in FONT_FILES
                       else self.template.get("font_family", "黑体")),
            "color": header.get(f"{prefix}_color") or "#000000",
            "bold": bool(header.get(f"{prefix}_bold", False)),
        }

    def header_rule_y_mm(self) -> float:
        """页眉横线随两个元素各自字号下移，取两者底部较高的一条。"""
        configured = self.template["header"].get("rule_y_mm")
        if configured is not None:
            return float(configured)
        _hx, hospital_y, _ax, asset_y = self.header_anchors_mm()
        hospital = self.header_element_style("hospital")
        asset = self.header_element_style("asset_tag")
        return max(hospital_y + hospital["size_mm"] * 1.2,
                   asset_y + asset["size_mm"] * 1.2)

    def header_rule_box_mm(self) -> tuple:
        """返回横线的 x、y、长度、厚度和颜色。"""
        header = self.template["header"]
        x = header.get("rule_x_mm")
        width = header.get("rule_width_mm")
        return (
            self.margin if x is None else float(x),
            self.header_rule_y_mm(),
            max(1.0, self.width_mm - self.margin * 2)
            if width is None else float(width),
            float(header.get("rule_thickness_mm") or 0.18),
            header.get("rule_color") or "#000000",
        )

    def vertical_rule_box_mm(self) -> tuple:
        """返回竖线的 x、y、厚度、长度和颜色。"""
        header = self.template["header"]
        x = header.get("vrule_x_mm")
        length = header.get("vrule_length_mm")
        return (
            self.width_mm / 2 if x is None else float(x),
            self.margin if header.get("vrule_y_mm") is None
            else float(header["vrule_y_mm"]),
            float(header.get("vrule_thickness_mm") or 0.18),
            max(1.0, self.height_mm - self.margin * 2)
            if length is None else float(length),
            header.get("vrule_color") or "#000000",
        )

    def header_body_top_mm(self) -> float:
        """正文起点：两个页眉元素各自底部再留 0.9mm 间距。"""
        _hx, hospital_y, _ax, asset_y = self.header_anchors_mm()
        hospital = self.header_element_style("hospital")
        asset = self.header_element_style("asset_tag")
        return max(hospital_y + hospital["size_mm"] * 1.25,
                   asset_y + asset["size_mm"] * 1.25) + 0.9

    def _text_boxes_mm(self, it: dict) -> list:
        """返回 (元素键, x, y, 宽, 高) 的文字占位块，单位毫米。"""
        boxes = []

        def add(key, x, y, width, height):
            boxes.append((key, float(x), float(y),
                          max(0.01, float(width)), max(0.01, float(height))))

        header = self.template["header"]
        if header.get("visible", True):
            hospital_x, hospital_y, asset_x, asset_y = \
                self.header_anchors_mm()
            hospital = self.header_element_style("hospital")
            asset = self.header_element_style("asset_tag")
            add("header", hospital_x, hospital_y,
                self.wmm(self.org, hospital["size_mm"], hospital["family"]),
                hospital["size_mm"] * 1.25)
            asset_w = self.wmm(self.asset_tag, asset["size_mm"],
                               asset["family"])
            add("header", asset_x - asset_w, asset_y,
                asset_w, asset["size_mm"] * 1.25)

        if self.template.get("free_layout"):
            for part in self._free_layout_parts(it):
                text = part.get("text", "")
                add(f"{part['role']}:{part['key']}",
                    float(part["x_mm"]), float(part["y_mm"]),
                    self.wmm(text, float(part["size"]), part.get("family")),
                    float(part["size"]))
        else:
            body_parts, cursor, _ = self._body_layout(it)
            for part in body_parts:
                field = part["field"]
                family = (field.get("value_box") or {}).get("font_family")
                for index, line in enumerate(part["lines"]):
                    x = part["x"] + (part["indent"] if index else 0)
                    add(f"value:{field['key']}", x,
                        part["y"] + index * part["line_h"],
                        self.wmm(line, part["size"], family),
                        part["line_h"])
            qr_size, _ = self.qr_size_mm(self.qr_payload(it))
            code_parts, _bottom, _ = self._code_layout(it, cursor, qr_size)
            for part in code_parts:
                add(f"{part['role']}:{part['key']}",
                    part["x"], part["y"],
                    self.wmm(part["text"], part["size"]), part["size"])
        return boxes

    def logo_obstacle_boxes_mm(self, it: dict) -> list:
        """Logo 不能压住的区域：全部文字 + 页眉横线 + 二维码保护区。

        安全边距不在这里算，改为限制自动找位的搜索范围。
        """
        boxes = [(key, x, y, x + width, y + height)
                 for key, x, y, width, height in self._text_boxes_mm(it)]
        header = self.template["header"]
        if header.get("visible", True) and header.get("rule", True):
            rule_x, rule_y, rule_w, rule_h, _rule_color = \
                self.header_rule_box_mm()
            boxes.append(("header", rule_x, rule_y,
                          rule_x + rule_w, rule_y + rule_h))
        if header.get("visible", True) and header.get("vrule", False):
            v_x, v_y, v_w, v_h, _v_color = self.vertical_rule_box_mm()
            boxes.append(("header", v_x, v_y,
                          v_x + v_w, v_y + v_h))
        qr_box = self.qr_protected_box_mm(it)
        if qr_box:
            boxes.append(("qr", float(qr_box[0]), float(qr_box[1]),
                          float(qr_box[2]), float(qr_box[3])))
        return boxes

    @staticmethod
    def _rects_overlap(a, b, gap: float = 0.0) -> bool:
        return (a[0] < b[2] + gap and a[2] > b[0] - gap
                and a[1] < b[3] + gap and a[3] > b[1] - gap)

    @staticmethod
    def _rect_gap(a, b) -> float:
        dx = max(b[0] - a[2], a[0] - b[2], 0.0)
        dy = max(b[1] - a[3], a[1] - b[3], 0.0)
        return (dx * dx + dy * dy) ** 0.5

    @staticmethod
    def _floor2(value: float) -> float:
        """向下取 2 位小数，避免四舍五入把 Logo 顶出安全边距。"""
        return math.floor(value * 100 + 1e-9) / 100

    @staticmethod
    def _logo_axis_candidates(low: float, high: float) -> list:
        """固定步长生成候选坐标；步长固定、顺序固定，保证结果可重复。"""
        values = []
        step = LOGO_SCAN_STEP_MM
        count = int((high - low) / step + 1e-9)
        for index in range(count + 1):
            values.append(round(low + index * step, 2))
        if not values or abs(values[-1] - high) > 1e-9:
            values.append(LabelRenderer._floor2(high))
        return values

    def _scan_logo_blank(self, width_mm: float, height_mm: float,
                         obstacles: list, area: tuple):
        """在安全区内按固定网格找最空的落点，返回 (x, y) 或 None。"""
        left, top, right, bottom = area
        max_x = right - width_mm
        max_y = bottom - height_mm
        if max_x < left - 1e-9 or max_y < top - 1e-9:
            return None
        best, best_score = None, None
        for y in self._logo_axis_candidates(top, max_y):
            for x in self._logo_axis_candidates(left, max_x):
                rect = (x, y, x + width_mm, y + height_mm)
                if any(self._rects_overlap(rect, (box[1], box[2],
                                                  box[3], box[4]),
                                           LOGO_GAP_MM)
                       for box in obstacles):
                    continue
                clearance = min(
                    (self._rect_gap(rect, (box[1], box[2], box[3], box[4]))
                     for box in obstacles), default=float("inf"))
                score = (round(clearance, 3), -y, -x)
                if best_score is None or score > best_score:
                    best, best_score = (x, y), score
        return best

    def auto_logo_placement(self, it: dict):
        """为当前 Logo 找一个不压内容的空白位置；放不下就按比例缩小。

        返回 {"x_mm", "y_mm", "width_mm", "height_mm"}；无图或完全没空间返回 None。
        扫描用固定步长、固定排序，同尺寸同内容每次得到同一位置。
        """
        logo = self.template.get("logo") or {}
        if self._logo_source() is None:
            return None
        keep_ratio = bool(logo.get("keep_ratio", True))
        start_w = max(1.0, float(logo.get("width_mm") or 15.0))
        start_h = max(1.0, float(logo.get("height_mm") or 10.0))
        obstacles = self.logo_obstacle_boxes_mm(it)
        area = (self.margin, self.margin,
                self.width_mm - self.margin, self.height_mm - self.margin)
        scale = 1.0
        while True:
            box_w = start_w * scale
            box_h = start_h * scale
            size = self.logo_render_size_mm(box_w, box_h, keep_ratio)
            if size is None:
                return None
            width_mm, height_mm = size
            spot = self._scan_logo_blank(width_mm, height_mm, obstacles, area)
            if spot:
                return {
                    "x_mm": round(spot[0], 2),
                    "y_mm": round(spot[1], 2),
                    "width_mm": round(box_w, 2),
                    "height_mm": round(box_h, 2),
                }
            if min(box_w, box_h) * LOGO_SHRINK_STEP < LOGO_MIN_SIZE_MM:
                return None
            scale *= LOGO_SHRINK_STEP

    def logo_draw(self, img: Image.Image) -> Image.Image:
        rect = self.logo_rect_mm()
        if rect is None or self._logo_render_image is None:
            return img
        x = int(round(self.mm(rect[0])))
        y = int(round(self.mm(rect[1])))
        img.paste(self._logo_render_image, (x, y),
                  self._logo_render_image)
        return img

    def qr_field_keys(self) -> list:
        qr = self.template.get("qr") or {}
        if qr.get("content_mode") == "custom":
            return list(qr.get("content_fields") or [])
        keys = []
        if self.template["header"].get("visible", True):
            keys.append("hospital")
        keys.extend(field["key"] for field in self.template["fields"]
                    if field.get("visible") and field["key"] not in ("cz", "zc"))
        keys.extend(field["key"] for field in self.template["fields"]
                    if field.get("visible") and field["key"] in ("cz", "zc"))
        return list(dict.fromkeys(keys))

    # -- 二维码内容：字段可配置，但值始终来自 Excel 原始数据 --
    def qr_payload(self, it: dict) -> str:
        cache_key = self._row_cache_key(it)
        if cache_key in self._qr_payload_cache:
            return self._qr_payload_cache[cache_key]
        lines = []
        primary_key = self.primary_key_value(it)
        if primary_key:
            lines.append(f"PRIMARY_KEY:{primary_key}")
        for key in self.qr_field_keys():
            if key == "hospital":
                lines.append(f"医院：{self.org}")
                continue
            if key == "asset_tag":
                lines.append(f"固定资产：{self.asset_tag}")
                continue
            field = self._field(key)
            lines.append(
                f"{field['label']}：{self.source_field_value(it, field)}")
        payload = "\n".join(lines)
        self._qr_payload_cache[cache_key] = payload
        return payload

    # -- 编号：优先单行，缩太小则按模板允许行数拆分 --
    def split_code(self, c: str, avail: float, max_sz: float,
                   min_sz: float = CZ_SPLIT_MIN_SZ,
                   max_lines: int = 2, split_long: bool = True):
        c = c or ""
        sz = self.fit_sz(c, avail, max_sz, min_sz)
        if self.wmm(c, sz) <= avail:
            return [c], sz
        if not split_long or max_lines <= 1:
            return [c], sz
        step = max(1, (len(c) + max_lines - 1) // max_lines)
        parts = [c[i:i + step] for i in range(0, len(c), step)]
        widest = max(parts, key=lambda p: self.wmm(p, max_sz))
        sz2 = self.fit_sz(widest, avail, max_sz, min_sz)
        return parts[:max_lines], sz2

    # -- 折行：优先标点，其次中英交界，避免拆开英文型号 --
    def wrap(self, s: str, sz: float, first_avail: float, rest_avail: float,
             max_lines: int = 2):
        lines, cur, avail = [], "", first_avail
        i = 0

        def is_ascii(c):
            return ord(c) < 128 and c.isalnum()

        while i < len(s):
            ch = s[i]
            if self.wmm(cur + ch, sz) <= avail:
                cur += ch
                i += 1
                continue
            if not cur:
                cur, i = ch, i + 1
            best = None
            for j in range(len(cur) - 1, max(0, len(cur) - 6), -1):
                if cur[j] in BREAK_AFTER:
                    best = j + 1
                    break
            if best is None:
                for j in range(len(cur) - 1, max(0, len(cur) - 6), -1):
                    nxt = cur[j + 1] if j + 1 < len(cur) else ""
                    if nxt and (is_ascii(cur[j]) != is_ascii(nxt)):
                        best = j + 1
                        break
            if best is None:
                j = len(cur)
                while j > 0 and is_ascii(cur[j - 1]):
                    j -= 1
                best = j if j > 0 else len(cur)
            lines.append(cur[:best])
            cur = cur[best:]
            avail = rest_avail
            if len(lines) >= max_lines - 1:
                cur += s[i:]
                break
        if cur:
            lines.append(cur)
        lines = lines[:max_lines]
        overflow = bool(lines) and self.wmm(
            lines[-1], sz) > (first_avail if len(lines) == 1 else rest_avail)
        return lines, overflow

    # -- 二维码：按模块数定尺寸，保证低分辨率热敏打印仍可解 --
    def qr_required_size_mm(self, text: str) -> tuple:
        encoded_len = len((text or "").encode("utf-8"))
        cache_key = (encoded_len, (text or "").isascii(),
                     (text or "").isdigit())
        if cache_key in self._qr_required_cache:
            return self._qr_required_cache[cache_key]
        probe = text
        if not text:
            probe = " "
        n = len(self._qr_matrix(probe))
        # 按当前渲染 dpi 换算物理模块宽度：203dpi→3 点(0.375mm)、
        # 300dpi→4 点(0.339mm)、600dpi→8 点(0.339mm)，避免高 dpi 下
        # 模块反而变小导致热敏打印糊边。
        dots = max(1, int(math.ceil(QR_MIN_MODULE_MM * self.dpi / 25.4 - 1e-9)))
        need = n * dots / self.dpi * 25.4
        result = (max(float(self.template["qr"]["min_mm"]), need + 0.3), n)
        self._qr_required_cache[cache_key] = result
        return result

    def _qr_matrix(self, text: str):
        key = text or " "
        if key not in self._qr_matrix_cache:
            q = qrcode.QRCode(
                error_correction=qrcode.constants.ERROR_CORRECT_M,
                border=QR_QUIET)
            q.add_data(key)
            q.make(fit=True)
            self._qr_matrix_cache[key] = q.get_matrix()
        return self._qr_matrix_cache[key]

    def qr_size_mm(self, text: str) -> tuple:
        required, n = self.qr_required_size_mm(text)
        qr = self.template["qr"]
        if qr.get("size_mode") == "fixed":
            return float(qr["size_mm"]), n
        return required, n

    def qr_protected_box_mm(self, it: dict):
        qr = self.template["qr"]
        if not qr.get("visible", True):
            return None
        size, _ = self.qr_size_mm(self.qr_payload(it))
        if qr.get("x_mm") is not None and qr.get("y_mm") is not None:
            x, y = float(qr["x_mm"]), float(qr["y_mm"])
        else:
            protect = float(qr.get("protect_mm") or 0)
            pad = max(float(qr.get("margin_mm") or 0),
                      self.margin + protect)
            x = pad if qr.get("position") == "bottom_left" \
                else self.width_mm - size - pad
            y = self.height_mm - size - pad
        protect = float(qr.get("protect_mm") or 0)
        return (x - protect, y - protect,
                x + size + protect, y + size + protect)

    @staticmethod
    def _vertical_overlap(y, line_h, box) -> bool:
        return bool(box) and y < box[3] and y + line_h > box[1]

    def _safe_text_width(self, x: float, y: float, line_h: float,
                         requested: float, qr_box, gap: float = 0.5) -> float:
        if not self._vertical_overlap(y, line_h, qr_box):
            return requested
        left, _top, right, _bottom = qr_box
        if x < left and x + requested > left:
            return max(1.0, left - x - gap)
        if left <= x < right:
            return max(1.0, min(requested, self.width_mm - self.margin - x))
        return requested

    def _take_text_line(self, text: str, size_mm: float, width_mm: float,
                        family: str | None = None) -> tuple:
        """按当前可用宽度取一行，优先在标点或空格附近断开。"""
        text = text or ""
        if not text:
            return "", ""
        newline = text.find("\n")
        visible = text if newline < 0 else text[:newline]
        cut = 0
        for index in range(1, len(visible) + 1):
            if self.wmm(visible[:index], size_mm, family) <= width_mm:
                cut = index
            else:
                break
        if cut >= len(visible):
            if newline >= 0:
                return visible.rstrip(), text[newline + 1:]
            return text, ""
        if cut <= 0:
            return visible[:1], text[1:]
        best = cut
        for index in range(cut, max(0, cut - 10), -1):
            if visible[index - 1] in BREAK_AFTER \
                    or visible[index - 1].isspace():
                best = index
                break
        return text[:best].rstrip(), text[best:].lstrip(" \t")

    def _wrap_avoiding_qr(self, text: str, size_mm: float, x_mm: float,
                          y_mm: float, width_mm: float, max_lines: int,
                          line_h_mm: float, family: str | None,
                          qr_box) -> tuple:
        """二维码保护框挡住文字时自动缩短该行并换行。"""
        lines = []
        remaining = text or ""
        adjusted_y = y_mm
        if (qr_box and qr_box[0] <= x_mm < qr_box[2]
                and self._vertical_overlap(y_mm, line_h_mm, qr_box)):
            adjusted_y = qr_box[3] + 0.5
        for index in range(max(1, max_lines)):
            if not remaining:
                break
            line_y = adjusted_y + index * line_h_mm
            safe_w = self._safe_text_width(
                x_mm, line_y, line_h_mm, width_mm, qr_box)
            if safe_w < 3.0 and qr_box \
                    and line_y < qr_box[3]:
                adjusted_y = qr_box[3] + 0.5
                line_y = adjusted_y + index * line_h_mm
                safe_w = width_mm
            line, remaining = self._take_text_line(
                remaining, size_mm, safe_w, family)
            lines.append(line)
        return lines, bool(remaining), adjusted_y - y_mm

    @staticmethod
    def _field_line_height(size_mm: float, box: dict | None = None) -> float:
        custom = float((box or {}).get("line_height_mm") or 0.0)
        return custom if custom > 0 else max(size_mm * 1.38, size_mm + 0.5)

    def qr_draw(self, d: ImageDraw.ImageDraw, text: str):
        """按整数点数绘制二维码模块，并在名义尺寸框内居中。

        模块数随载荷变化，box//n 可能小于名义尺寸；2 点模块在 203dpi
        热敏打印后只有 0.25mm，点扩散会把相邻模块糊在一起。实际落纸
        取能放下的最大整数点数，再把点阵居中，避免二维码缩在框的左上角。
        """
        qr = self.template["qr"]
        if not qr.get("visible", True):
            return 0, 0, 0, 0, 0
        m = self._qr_matrix(text)
        n = len(m)
        size, _ = self.qr_size_mm(text)
        box = max(1, int(round(self.mm(size))))
        mod = max(1, box // n)
        draw_box = mod * n
        protect_mm = float(qr.get("protect_mm") or 0)
        protect = max(0, int(round(self.mm(protect_mm))))
        pad_mm = max(float(qr.get("margin_mm") or 0),
                     self.margin + protect_mm)
        pad = int(round(self.mm(pad_mm)))
        if qr.get("x_mm") is not None and qr.get("y_mm") is not None:
            x = int(round(self.mm(float(qr["x_mm"]))))
            y = int(round(self.mm(float(qr["y_mm"]))))
        else:
            x = pad if qr.get("position") == "bottom_left" \
                else self.W - box - pad
            y = self.H - box - pad
        # 先清出保护区域，保证底层文字、线条或颜色不会污染二维码和静区。
        d.rectangle([x - protect, y - protect,
                     x + box + protect - 1, y + box + protect - 1],
                    fill="white")
        qx = x + (box - draw_box) // 2
        qy = y + (box - draw_box) // 2
        for r in range(n):
            for c in range(n):
                if m[r][c]:
                    d.rectangle([qx + c * mod, qy + r * mod,
                                 qx + (c + 1) * mod - 1,
                                 qy + (r + 1) * mod - 1],
                                fill=0)
        return size, n, mod, qx, qy

    # -- 主渲染 --
    def _render_legacy_60x40(self, it: dict) -> Image.Image:
        """it 需含键：dept / name / model / date / cz / zc"""
        img = Image.new("RGB", (self.W, self.H), "white")
        d = ImageDraw.Draw(img)
        mm, wmm, font = self.mm, self.wmm, self.font

        # 页眉
        d.text((mm(X0), mm(HEADER_Y)), self.org, font=font(HEADER_SZ), fill=0)
        d.text((mm(XR), mm(HEADER_Y)), HOSPITAL_TAG, font=font(HEADER_SZ),
               fill=0, anchor="ra")
        d.rectangle([mm(X0), mm(RULE_Y), mm(XR), mm(RULE_Y) + RULE_H], fill=0)

        # 正文
        lines, overflow = self.wrap("型号：" + it["model"], BODY,
                                    XR - X0, XR - X0 - INDENT, 2)
        n = len(lines)
        step = STEP_2LINE if n == 2 else STEP_1LINE
        d.text((mm(X0), mm(BODY_TOP)), f"科室：{it['dept']}", font=font(BODY), fill=0)
        d.text((mm(X0), mm(BODY_TOP + step)), f"名称：{it['name']}",
               font=font(BODY), fill=0)
        y0 = BODY_TOP + 2 * step
        for li, ln in enumerate(lines):
            xx = X0 if li == 0 else X0 + INDENT
            d.text((mm(xx), mm(y0 + li * MODEL_LINE_H)), ln, font=font(BODY), fill=0)
        if overflow:
            # 截断：先把整行盖白到图片右缘，否则超宽字符会残留成重影
            s2 = lines[-1]
            while s2 and wmm(s2 + "…", BODY) > XR - X0 - INDENT:
                s2 = s2[:-1]
            d.rectangle([mm(X0), mm(y0 + (n - 1) * MODEL_LINE_H - 0.6), self.W,
                         mm(y0 + (n - 1) * MODEL_LINE_H + MODEL_LINE_H)], fill=255)
            d.text((mm(X0 + INDENT), mm(y0 + (n - 1) * MODEL_LINE_H)), s2 + "…",
                   font=font(BODY), fill=0)
        d.text((mm(X0), mm(y0 + n * MODEL_LINE_H + 0.2)), f"入账日期：{it['date']}",
               font=font(BODY), fill=0)

        # 编号区不绘制日期行下方横线。

        # 分批盘点表常常没有财政编号，这时把资产编号提到主标识位，
        # 避免打出一行空白的「财政编号」。
        main_txt, main_lbl, has_cz = primary_code(it)
        cz_lines, sz_cz = self.split_code(main_txt, CODE_W, CZ_MAX_SZ)
        d.text((mm(X0), mm(CZ_LABEL_Y)), main_lbl, font=font(CZ_LABEL_SZ), fill=0)
        for i, ln in enumerate(cz_lines):
            d.text((mm(X0), mm(CZ_VALUE_Y + i * (sz_cz + LINE_GAP))), ln,
                   font=font(sz_cz), fill=0)

        if has_cz:
            cz_bottom = CZ_VALUE_Y + len(cz_lines) * (sz_cz + LINE_GAP)
            zc_lines, sz_zc = self.split_code(it["zc"], CODE_W, ZC_MAX_SZ)
            zc_lbl = cz_bottom + ZC_LABEL_GAP
            d.text((mm(X0), mm(zc_lbl)), "资产编号", font=font(CZ_LABEL_SZ), fill=0)
            for i, ln in enumerate(zc_lines):
                d.text((mm(X0), mm(zc_lbl + ZC_VALUE_GAP + i * (sz_zc + 0.4))), ln,
                       font=font(sz_zc), fill=0)

        # 二维码（右下角）
        self.qr_draw(d, self.qr_payload(it))
        return img

    # -- 版面体检：返回可能的溢出项，正常应为空列表 --
    def _audit_legacy_60x40(self, it: dict) -> list:
        problems = []
        main_txt, _main_lbl, has_cz = primary_code(it)
        cz_lines, sz_cz = self.split_code(main_txt, CODE_W, CZ_MAX_SZ)
        zc_lines, sz_zc = self.split_code(it.get("zc", ""), CODE_W, ZC_MAX_SZ)
        for ln in cz_lines:
            if self.wmm(ln, sz_cz) > CODE_W + 0.01:
                problems.append(("主标识溢出", ln))
        for ln in zc_lines:
            if self.wmm(ln, sz_zc) > CODE_W + 0.01:
                problems.append(("资产编号溢出", ln))
        cz_bottom = CZ_VALUE_Y + len(cz_lines) * (sz_cz + LINE_GAP)
        if has_cz:
            zc_bottom = cz_bottom + ZC_LABEL_GAP + ZC_VALUE_GAP + \
                len(zc_lines) * (sz_zc + 0.4)
            if zc_bottom > H_MM - MARGIN:
                problems.append(("纵向超界", round(zc_bottom, 1)))
        else:
            if cz_bottom > H_MM - MARGIN:
                problems.append(("纵向超界", round(cz_bottom, 1)))
        # 主标识不得小于拆行下限；低于 2.8mm 视为不可接受
        if sz_cz < 2.8 - 1e-6:
            problems.append(("主标识字号过小", sz_cz))
        # 资产编号缺失会导致照片索引键不全
        if not (it.get("zc") or "").strip():
            problems.append(("资产编号为空", ""))
        return problems

    def _body_layout(self, it: dict) -> tuple:
        """按模板顺序计算正文行，预览和打印共用这一份排版结果。"""
        header = self.template["header"]
        if header.get("visible", True):
            cursor = self.header_body_top_mm()
        else:
            cursor = self.margin
        parts, overflows = [], []
        inner_w = self.width_mm - 2 * self.margin
        qr_box = self.qr_protected_box_mm(it)
        for field in self.template["fields"]:
            if field["key"] in ("cz", "zc") or not field.get("visible"):
                continue
            text = f"{field['label']}：{self._field_value(it, field)}"
            sz = float(field["font_mm"])
            indent = float(field.get("indent_mm") or 0)
            value_box = field.get("value_box") or {}
            line_h = self._field_line_height(sz, value_box)
            family = value_box.get("font_family")
            lines, overflow, y_shift = self._wrap_avoiding_qr(
                text, sz, self.margin, cursor, inner_w,
                int(field.get("max_lines") or 1),
                line_h, family, qr_box)
            part_y = cursor + y_shift
            parts.append({
                "field": field, "lines": lines, "x": self.margin,
                "y": part_y, "size": sz, "line_h": line_h,
                "indent": indent, "overflow": overflow,
                # 流式排版也按表头/内容各自颜色绘制，保持布局不变只改颜色。
                "label_color": (field.get("label_box") or {}).get("color")
                or "#000000",
                "value_color": (field.get("value_box") or {}).get("color")
                or "#000000",
            })
            if overflow:
                overflows.append((f"{field['label']}折行溢出", lines[-1]))
            cursor = part_y + len(lines) * line_h + 0.15
        return parts, cursor, overflows

    def _code_layout(self, it: dict, start_y: float, qr_size: float) -> tuple:
        """计算编号区位置；编号超宽时按模板决定是否拆行。"""
        code = self.template["code"]
        cz_field, zc_field = self._field("cz"), self._field("zc")
        cz_text = self._field_value(it, cz_field)
        zc_text = self._field_value(it, zc_field)
        main_key = None
        if cz_field.get("visible") and (cz_text or zc_field.get("visible")):
            main_key = "cz"
        if not cz_text.strip() and zc_field.get("visible"):
            main_key = "zc"
        if main_key is None:
            return [], start_y, []
        main_field = cz_field if main_key == "cz" else zc_field
        main_txt = cz_text if main_key == "cz" else zc_text
        if not main_txt:
            return [], start_y, []

        qr = self.template["qr"]
        reserve = (qr_size + float(code.get("qr_gap_mm") or 0)
                   if qr.get("visible", True) else 0)
        code_w = max(8.0, self.width_mm - 2 * self.margin - reserve)
        code_x = (self.margin + reserve
                  if qr.get("position") == "bottom_left"
                  and qr.get("visible", True)
                  else self.margin)
        parts, overflows = [], []
        y = start_y + 0.35

        def add_field(field, text):
            nonlocal y
            lines, sz = self.split_code(
                text, code_w, float(field["font_mm"]),
                min_sz=CZ_SPLIT_MIN_SZ,
                max_lines=int(code.get("max_lines") or 2),
                split_long=bool(code.get("split_long", True)))
            for line in lines:
                if self.wmm(line, sz) > code_w + 0.01:
                    overflows.append((f"{field['label']}溢出", line))
            label_sz = float(field.get("label_font_mm") or 1.5)
            label_color = ((field.get("label_box") or {}).get("color")
                           or "#000000")
            value_color = ((field.get("value_box") or {}).get("color")
                           or "#000000")
            parts.append({"key": field["key"], "role": "label",
                          "text": field["label"],
                          "x": code_x, "y": y,
                          "size": label_sz, "bold": False,
                          "color": label_color})
            y += label_sz + 1.1
            for line in lines:
                parts.append({"key": field["key"], "role": "value",
                              "text": line,
                              "x": code_x, "y": y, "size": sz,
                              "bold": bool(field.get("bold")),
                              "color": value_color})
                y += sz + float(code.get("line_gap_mm") or 0.5)
            y += 0.35

        add_field(main_field, main_txt)
        if (main_key == "cz" and zc_field.get("visible")
                and zc_text.strip()):
            add_field(zc_field, zc_text)
        return parts, y, overflows

    def _default_component_boxes(self, it: dict) -> dict:
        """流式排版下的表头/内容像素边界，用于首次切换自由布局。"""
        def box_union(items):
            items = [b for b in items if b]
            if not items:
                return None
            return (min(b[0] for b in items), min(b[1] for b in items),
                    max(b[2] for b in items), max(b[3] for b in items))

        out = {}
        body_parts, cursor, _ = self._body_layout(it)
        for part in body_parts:
            field = part["field"]
            key = field["key"]
            family = (field.get("value_box") or {}).get("font_family")
            label_text = f"{field['label']}："
            label_w = max(1, int(round(self.mm(
                self.wmm(label_text, part["size"], family)))))
            label_h = max(1, int(round(self.mm(part["line_h"]))))
            label_box = (
                int(round(self.mm(part["x"]))),
                int(round(self.mm(part["y"]))),
                int(round(self.mm(part["x"]))) + label_w,
                int(round(self.mm(part["y"]))) + label_h)
            value_boxes = []
            for index, line in enumerate(part["lines"]):
                x = part["x"] + (part["indent"] if index else 0)
                if index == 0 and line.startswith(label_text):
                    x += self.wmm(label_text, part["size"], family)
                width_mm = max(1.0, self.width_mm - self.margin - x)
                value_boxes.append((
                    int(round(self.mm(x))),
                    int(round(self.mm(part["y"] + index * part["line_h"]))),
                    int(round(self.mm(x + width_mm))),
                    int(round(self.mm(
                        part["y"] + (index + 1) * part["line_h"])))))
            out[f"label:{key}"] = label_box
            out[f"value:{key}"] = box_union(value_boxes)

        qr_size = 0.0
        if self.template["qr"].get("visible", True):
            qr_size, _ = self.qr_size_mm(self.qr_payload(it))
        code_parts, _bottom, _ = self._code_layout(it, cursor, qr_size)
        for key in ("cz", "zc"):
            label_boxes = [
                (int(round(self.mm(p["x"]))), int(round(self.mm(p["y"]))),
                 int(round(self.mm(p["x"] + self.wmm(
                     p["text"], p["size"], None)))),
                 int(round(self.mm(p["y"] + p["size"]))))
                for p in code_parts
                if p.get("key") == key and p.get("role") == "label"]
            value_boxes = [
                (int(round(self.mm(p["x"]))), int(round(self.mm(p["y"]))),
                 int(round(self.mm(p["x"] + self.wmm(
                     p["text"], p["size"], None)))),
                 int(round(self.mm(p["y"] + p["size"]))))
                for p in code_parts
                if p.get("key") == key and p.get("role") == "value"]
            if label_boxes:
                out[f"label:{key}"] = box_union(label_boxes)
            if value_boxes:
                out[f"value:{key}"] = box_union(value_boxes)
        return {key: box for key, box in out.items() if box}

    def _free_layout_parts(self, it: dict) -> list:
        """自由布局模式：表头名称和字段内容按各自坐标与样式绘制。"""
        component_boxes = self.component_boxes(it)
        qr_box = self.qr_protected_box_mm(it)
        parts = []
        for field in self.template["fields"]:
            if not field.get("visible"):
                continue
            key = field["key"]
            label_box = field.get("label_box") or {}
            value_box = field.get("value_box") or {}
            label_text = f"{field['label']}："
            value_text = self._field_value(it, field)
            label_px = component_boxes.get(f"label:{key}")
            value_px = component_boxes.get(f"value:{key}")
            if label_px:
                parts.append({
                    "key": key, "role": "label", "text": label_text,
                    "width_mm": max(2.0, self.wmm(
                        label_text, float(label_box.get("font_mm")
                                         or field.get("label_font_mm") or 1.5),
                        label_box.get("font_family"))),
                    "x_mm": label_px[0] / self.dpi * 25.4,
                    "y_mm": label_px[1] / self.dpi * 25.4,
                    "size": float(label_box.get("font_mm")
                                  or field.get("label_font_mm") or 1.5),
                    "family": label_box.get("font_family"),
                    "color": label_box.get("color") or "#000000",
                    "bold": bool(label_box.get("bold")),
                    "max_lines": 1,
                })
            if value_px:
                x_mm = value_px[0] / self.dpi * 25.4
                y_mm = value_px[1] / self.dpi * 25.4
                width_mm = (value_box.get("width_mm")
                            or max(2.0, self.width_mm - x_mm - self.margin))
                family = value_box.get("font_family")
                size = float(value_box.get("font_mm")
                             or field.get("font_mm") or 2.2)
                max_lines = int(value_box.get("max_lines")
                                or field.get("max_lines") or 1)
                line_h = self._field_line_height(size, value_box)
                lines, overflow, y_shift = self._wrap_avoiding_qr(
                    value_text, size, x_mm, y_mm, width_mm, max_lines,
                    line_h, family, qr_box)
                for index, line in enumerate(lines):
                    parts.append({
                        "key": key, "role": "value", "text": line,
                        "x_mm": x_mm,
                        "y_mm": y_mm + y_shift + index * line_h,
                        "size": size, "family": family,
                        "color": value_box.get("color") or "#000000",
                        "bold": bool(value_box.get("bold")),
                        "max_lines": max_lines,
                        "overflow": overflow and index == len(lines) - 1,
                        "width_mm": width_mm,
                    })
        return parts

    def component_boxes(self, it: dict) -> dict:
        """返回 label:字段 / value:字段 的独立边界。"""
        defaults = self._default_component_boxes(it)
        if not self.template.get("free_layout"):
            return defaults
        out = {}
        qr_box = self.qr_protected_box_mm(it)
        for field in self.template["fields"]:
            if not field.get("visible"):
                continue
            key = field["key"]
            for role, text in (
                    ("label", f"{field['label']}："),
                    ("value", self._field_value(it, field))):
                box_cfg = field.get(f"{role}_box") or {}
                default_box = defaults.get(f"{role}:{key}")
                x_mm = box_cfg.get("x_mm")
                y_mm = box_cfg.get("y_mm")
                if x_mm is None and default_box:
                    x_mm = default_box[0] / self.dpi * 25.4
                if y_mm is None and default_box:
                    y_mm = default_box[1] / self.dpi * 25.4
                if x_mm is None or y_mm is None:
                    continue
                size = float(box_cfg.get("font_mm")
                             or (field.get("label_font_mm") if role == "label"
                                 else field.get("font_mm")) or 2.0)
                family = box_cfg.get("font_family")
                max_lines = int(box_cfg.get("max_lines") or 1)
                width_mm = (box_cfg.get("width_mm")
                            or max(2.0, self.width_mm - x_mm - self.margin))
                line_h = (self._field_line_height(size, box_cfg)
                          if role == "value"
                          else max(size * 1.38, size + 0.5))
                if role == "label":
                    lines = [text]
                    y_shift = 0.0
                else:
                    lines, _overflow, y_shift = self._wrap_avoiding_qr(
                        text, size, x_mm, y_mm, width_mm, max_lines,
                        line_h, family, qr_box)
                longest = max(
                    [self.wmm(line, size, family) for line in lines]
                    or [self.wmm(text, size, family)])
                width = max(1, int(round(self.mm(longest))))
                height = max(1, int(round(self.mm(
                    max(1, len(lines)) * line_h))))
                out[f"{role}:{key}"] = (
                    int(round(self.mm(x_mm))),
                    int(round(self.mm(y_mm + y_shift))),
                    int(round(self.mm(x_mm))) + width,
                    int(round(self.mm(y_mm + y_shift))) + height)
        return out

    def free_code_component_boxes(self, it: dict) -> dict:
        """自由布局下编号区（财政编号 / 资产编号）的实际占位。

        自由布局渲染编号时按字段字号折行、行高取 ``_field_line_height``；
        流式布局的 ``_code_layout`` 则会先缩字号。自动排版如果拿流式坐标
        当自由布局用，长财政编号折成两行后就会压住下面的资产编号。
        这里按自由布局的真实折行结果计算坐标，供自动排版预留高度。
        """
        fields = {field["key"]: field for field in self.template["fields"]}
        cz_field, zc_field = fields.get("cz"), fields.get("zc")
        cz_text = self._field_value(it, cz_field) if cz_field else ""
        zc_text = self._field_value(it, zc_field) if zc_field else ""

        # 与流式编号区一致：有财政编号时它排上面，否则资产编号顶到主标识位。
        order = []
        if cz_field and cz_field.get("visible") and (cz_text or (
                zc_field and zc_field.get("visible"))):
            order.append(("cz", cz_field, cz_text))
            if zc_field and zc_field.get("visible") and zc_text:
                order.append(("zc", zc_field, zc_text))
        elif zc_field and zc_field.get("visible") and zc_text:
            order.append(("zc", zc_field, zc_text))

        _body, cursor, _ = self._body_layout(it)
        qr_box = self.qr_protected_box_mm(it)
        out = {}
        y = cursor + 0.35
        for key, field, text in order:
            label_sz = float(field.get("label_font_mm") or 1.5)
            sz = float(field.get("font_mm") or 2.2)
            value_box = field.get("value_box") or {}
            family = value_box.get("font_family")
            line_h = self._field_line_height(sz, value_box)
            x_mm = self.margin
            width_mm = max(2.0, self.width_mm - x_mm - self.margin)

            out[f"label:{key}"] = (
                int(round(self.mm(x_mm))),
                int(round(self.mm(y))),
                int(round(self.mm(x_mm + self.wmm(
                    f"{field['label']}：", label_sz)))),
                int(round(self.mm(y + label_sz))))
            y += label_sz + 1.1

            lines, _overflow, y_shift = self._wrap_avoiding_qr(
                text, sz, x_mm, y, width_mm,
                int(field.get("max_lines") or 1), line_h, family, qr_box)
            if lines:
                width = max(self.wmm(line, sz, family) for line in lines)
                top = y + y_shift
                out[f"value:{key}"] = (
                    int(round(self.mm(x_mm))),
                    int(round(self.mm(top))),
                    int(round(self.mm(x_mm))) + max(
                        1, int(round(self.mm(width)))),
                    int(round(self.mm(
                        top + (len(lines) - 1) * line_h + sz))))
                y = top + len(lines) * line_h
            y += 0.35
        return out

    def _text_ink_boxes_mm(self, it: dict) -> list:
        """返回文字真实墨迹占位 (元素键, x, y, 宽, 高)，单位毫米。

        用字体 getbbox 取墨迹范围而不是拿字号当高度：字号只是字身的
        名义高度，直接当框会把正常紧挨的两行误判成重叠。
        """
        boxes = []
        unit = 25.4 / self.dpi

        def add(key, x, y, text, size, family=None):
            if not text:
                return
            bbox = self.font(size, family).getbbox(text)
            if not bbox:
                return
            x0, y0, x1, y1 = bbox
            boxes.append((key, float(x) + x0 * unit, float(y) + y0 * unit,
                          max(0.01, (x1 - x0) * unit),
                          max(0.01, (y1 - y0) * unit)))

        header = self.template["header"]
        if header.get("visible", True):
            hospital_x, hospital_y, asset_x, asset_y = \
                self.header_anchors_mm()
            hospital = self.header_element_style("hospital")
            asset = self.header_element_style("asset_tag")
            add("header", hospital_x, hospital_y, self.org,
                hospital["size_mm"], hospital["family"])
            asset_w = self.wmm(self.asset_tag, asset["size_mm"],
                               asset["family"])
            add("header", asset_x - asset_w, asset_y, self.asset_tag,
                asset["size_mm"], asset["family"])

        if self.template.get("free_layout"):
            for part in self._free_layout_parts(it):
                add(f"{part['role']}:{part['key']}",
                    part["x_mm"], part["y_mm"], part["text"], part["size"],
                    part.get("family"))
        else:
            body_parts, cursor, _ = self._body_layout(it)
            for part in body_parts:
                field = part["field"]
                family = (field.get("value_box") or {}).get("font_family")
                for index, line in enumerate(part["lines"]):
                    x = part["x"] + (part["indent"] if index else 0)
                    add(f"value:{field['key']}", x,
                        part["y"] + index * part["line_h"], line,
                        part["size"], family)
            qr_size = 0.0
            if self.template["qr"].get("visible", True):
                qr_size, _ = self.qr_size_mm(self.qr_payload(it))
            code_parts, _bottom, _ = self._code_layout(it, cursor, qr_size)
            for part in code_parts:
                add(f"{part['role']}:{part['key']}",
                    part["x"], part["y"], part["text"], part["size"])
        return boxes

    def _text_overlap_problems(self, it: dict) -> list:
        """检查文字与文字是否互相压叠（例如编号折行压住下一行）。"""
        boxes = self._text_ink_boxes_mm(it)
        problems, seen = [], set()
        tol = 0.05                      # 小于 0.05mm 的贴边不算重叠
        for i in range(len(boxes)):
            ka, ax, ay, aw, ah = boxes[i]
            for j in range(i + 1, len(boxes)):
                kb, bx, by, bw, bh = boxes[j]
                overlap_x = min(ax + aw, bx + bw) - max(ax, bx)
                overlap_y = min(ay + ah, by + bh) - max(ay, by)
                if overlap_x <= tol or overlap_y <= tol:
                    continue
                # 同一字段的标签和值显示名相同，按“字段对”去重，避免报两遍
                pair = tuple(sorted((
                    ka.split(":", 1)[-1], kb.split(":", 1)[-1])))
                if pair in seen:
                    continue
                seen.add(pair)
                problems.append(("文字重叠", ka, kb))
        return problems

    def render(self, it: dict) -> Image.Image:
        """模板化绘制入口；预览、PNG、PDF、ZPL 均复用此方法。"""
        img = Image.new("RGB", (self.W, self.H), "white")
        draw = ImageDraw.Draw(img)
        header = self.template["header"]
        if header.get("visible", True):
            hospital_x, hospital_y, asset_x, asset_y = \
                self.header_anchors_mm()
            hospital = self.header_element_style("hospital")
            asset = self.header_element_style("asset_tag")
            self._text(draw, (self.mm(hospital_x), self.mm(hospital_y)),
                       self.org, hospital["size_mm"], hospital["bold"],
                       family=hospital["family"], color=hospital["color"])
            self._text(draw, (self.mm(asset_x), self.mm(asset_y)),
                       self.asset_tag, asset["size_mm"], asset["bold"],
                       family=asset["family"], color=asset["color"],
                       anchor="ra")
            if header.get("rule", True):
                rule_x, rule_y, rule_w, rule_h, rule_color = \
                    self.header_rule_box_mm()
                draw.rectangle(
                    [self.mm(rule_x), self.mm(rule_y),
                     self.mm(rule_x + rule_w), self.mm(rule_y + rule_h)],
                    fill=rule_color)
            if header.get("vrule", False):
                v_x, v_y, v_w, v_h, v_color = \
                    self.vertical_rule_box_mm()
                draw.rectangle(
                    [self.mm(v_x), self.mm(v_y),
                     self.mm(v_x + v_w), self.mm(v_y + v_h)],
                    fill=v_color)

        qr_size = 0.0
        if self.template["qr"].get("visible", True):
            qr_size, _ = self.qr_size_mm(self.qr_payload(it))
        if self.template.get("free_layout"):
            for part in self._free_layout_parts(it):
                text = part["text"]
                if part.get("overflow"):
                    width = float(part.get("width_mm") or 20.0)
                    while text and self.wmm(
                            text + "…", part["size"], part.get("family")) > width:
                        text = text[:-1]
                    text += "…"
                self._text(draw, (self.mm(part["x_mm"]),
                                  self.mm(part["y_mm"])), text,
                           part["size"], part["bold"],
                           family=part.get("family"),
                           color=part.get("color") or "#000000")
        else:
            body_parts, cursor, _ = self._body_layout(it)
            for part in body_parts:
                field = part["field"]
                label_text = f"{field['label']}："
                label_color = part.get("label_color") or "#000000"
                value_color = part.get("value_color") or "#000000"
                bold = bool(field.get("bold"))
                for index, line in enumerate(part["lines"]):
                    text = line
                    if index == len(part["lines"]) - 1 and part["overflow"]:
                        max_w = (self.width_mm - 2 * self.margin
                                 - (part["indent"] if index else 0))
                        while text and self.wmm(
                                text + "…", part["size"]) > max_w:
                            text = text[:-1]
                        text += "…"
                    x = part["x"] + (part["indent"] if index else 0)
                    y = part["y"] + index * part["line_h"]
                    # 首行把表头与内容分开画，使两种颜色互不影响；
                    # 坐标与原来整行一次画完全一致，布局不变。
                    if index == 0 and text.startswith(label_text):
                        label_w = self.wmm(label_text, part["size"])
                        self._text(draw, (self.mm(x), self.mm(y)),
                                   label_text, part["size"], bold,
                                   color=label_color)
                        rest = text[len(label_text):]
                        if rest:
                            self._text(
                                draw, (self.mm(x + label_w), self.mm(y)),
                                rest, part["size"], bold,
                                color=value_color)
                    else:
                        self._text(draw, (self.mm(x), self.mm(y)), text,
                                   part["size"], bold, color=value_color)

            code_parts, _bottom, _ = self._code_layout(it, cursor, qr_size)
            for part in code_parts:
                self._text(draw, (self.mm(part["x"]), self.mm(part["y"])),
                           part["text"], part["size"], part["bold"],
                           color=part.get("color") or "#000000")
        self.qr_draw(draw, self.qr_payload(it))
        # Logo 最后画：普通内容与二维码之后显示在最上层，方便选中和拖动。
        # 二维码保护区在点击命中上仍优先于 Logo（见模板编辑器 _hit_preview_region）。
        img = self.logo_draw(img)
        return img

    def sheet_geometry(self) -> dict:
        """返回整页像素尺寸及首个标签格的位置。"""
        sheet = self.template["sheet"]
        if not sheet.get("enabled"):
            return {"enabled": False, "page_w": self.W, "page_h": self.H,
                    "left": 0, "top": 0, "gap_x": 0, "gap_y": 0,
                    "cols": 1, "rows": 1}
        page_w = int(round(self.mm(float(sheet["page_width_mm"]))))
        page_h = int(round(self.mm(float(sheet["page_height_mm"]))))
        cols = max(1, int(sheet["cols"]))
        rows = max(1, int(sheet["rows"]))
        gap_x = int(round(self.mm(float(sheet.get("gap_x_mm") or 0))))
        gap_y = int(round(self.mm(float(sheet.get("gap_y_mm") or 0))))
        used_w = cols * self.W + (cols - 1) * gap_x
        used_h = rows * self.H + (rows - 1) * gap_y
        left = max(0, (page_w - used_w) // 2)
        top = max(0, (page_h - used_h) // 2)
        return {"enabled": True, "page_w": page_w, "page_h": page_h,
                "left": left, "top": top, "gap_x": gap_x, "gap_y": gap_y,
                "cols": cols, "rows": rows}

    def render_sheet(self, items: list) -> Image.Image:
        """按模板纸张布局组合一页；普通标签模板只返回第一张标签。"""
        sheet = self.template["sheet"]
        if not sheet.get("enabled"):
            return self.render(items[0]) if items else Image.new(
                "RGB", (self.W, self.H), "white")
        geometry = self.sheet_geometry()
        page = Image.new("RGB", (geometry["page_w"], geometry["page_h"]),
                         "white")
        left, top = geometry["left"], geometry["top"]
        for index, item in enumerate(items[:sheet_capacity(self.template)]):
            row, col = divmod(index, geometry["cols"])
            page.paste(self.render(item),
                       (left + col * (self.W + geometry["gap_x"]),
                        top + row * (self.H + geometry["gap_y"])))
        return page

    def element_boxes(self, it: dict, include_sheet: bool = False) -> dict:
        """返回预览中可高亮元素的像素边界，文字内容不被裁切。"""
        def union(boxes):
            boxes = [b for b in boxes if b]
            if not boxes:
                return None
            return (min(b[0] for b in boxes), min(b[1] for b in boxes),
                    max(b[2] for b in boxes), max(b[3] for b in boxes))

        def text_box(x_mm, y_mm, text, size_mm, anchor="la", line_h_mm=0,
                     family=None, bold=False):
            font = self.font(size_mm, family)
            bbox = font.getbbox(text or " ")
            width = max(1, bbox[2] - bbox[0])
            height = max(1, bbox[3] - bbox[1])
            # 加粗用描边实现，包围盒要含描边，右锚点才不会压出 1px。
            pad = max(0, int(round(self.mm(0.07)))) if bold else 0
            x = int(round(self.mm(x_mm)))
            y = int(round(self.mm(y_mm)))
            if anchor == "ra":
                x -= width
            height = max(height, int(round(self.mm(line_h_mm))))
            return (max(0, x - 2 - pad), max(0, y - 2 - pad),
                    min(self.W, x + width + 2 + pad),
                    min(self.H, y + height + 3 + pad))

        boxes = {"label": (0, 0, self.W, self.H)}
        header = self.template["header"]
        if header.get("visible", True):
            hospital_x, hospital_y, asset_x, asset_y = \
                self.header_anchors_mm()
            hospital = self.header_element_style("hospital")
            asset = self.header_element_style("asset_tag")
            left = text_box(hospital_x, hospital_y, self.org,
                            hospital["size_mm"], family=hospital["family"],
                            bold=hospital["bold"])
            right = text_box(asset_x, asset_y, self.asset_tag,
                             asset["size_mm"], anchor="ra",
                             family=asset["family"], bold=asset["bold"])
            boxes["hospital"] = left
            boxes["asset_tag"] = right
            boxes["header"] = union([left, right])
            if header.get("rule", True):
                rule_x, rule_y, rule_w, rule_h, _rule_color = \
                    self.header_rule_box_mm()
                pad = max(2, int(round(self.mm(0.35))))
                boxes["rule"] = (
                    max(0, int(round(self.mm(rule_x))) - pad),
                    max(0, int(round(self.mm(rule_y))) - pad),
                    min(self.W, int(round(self.mm(rule_x + rule_w))) + pad),
                    min(self.H, int(round(self.mm(rule_y + rule_h))) + pad),
                )
            if header.get("vrule", False):
                v_x, v_y, v_w, v_h, _v_color = \
                    self.vertical_rule_box_mm()
                pad = max(2, int(round(self.mm(0.35))))
                boxes["vrule"] = (
                    max(0, int(round(self.mm(v_x))) - pad),
                    max(0, int(round(self.mm(v_y))) - pad),
                    min(self.W, int(round(self.mm(v_x + v_w))) + pad),
                    min(self.H, int(round(self.mm(v_y + v_h))) + pad),
                )

        logo_rect = self.logo_rect_mm()
        if logo_rect:
            boxes["logo"] = (
                int(round(self.mm(logo_rect[0]))),
                int(round(self.mm(logo_rect[1]))),
                int(round(self.mm(logo_rect[0] + logo_rect[2]))),
                int(round(self.mm(logo_rect[1] + logo_rect[3]))),
            )

        body_parts, cursor, _ = self._body_layout(it)
        for part in body_parts:
            line_boxes = []
            for index, line in enumerate(part["lines"]):
                x = part["x"] + (part["indent"] if index else 0)
                line_boxes.append(text_box(
                    x, part["y"] + index * part["line_h"], line,
                    part["size"], line_h_mm=part["line_h"]))
            boxes[part["field"]["key"]] = union(line_boxes)

        qr_size = 0.0
        if self.template["qr"].get("visible", True):
            qr_size, _ = self.qr_size_mm(self.qr_payload(it))
        code_parts, _bottom, _ = self._code_layout(it, cursor, qr_size)
        code_boxes = []
        for key in ("cz", "zc"):
            key_boxes = []
            for part in code_parts:
                if part.get("key") != key:
                    continue
                key_boxes.append(text_box(
                    part["x"], part["y"], part["text"], part["size"],
                    line_h_mm=part["size"]))
            key_box = union(key_boxes)
            if key_box:
                boxes[key] = key_box
                code_boxes.append(key_box)
        if code_boxes:
            boxes["code"] = union(code_boxes)

        qr = self.template["qr"]
        if qr.get("visible", True):
            qr_box = max(1, int(round(self.mm(qr_size))))
            protect_mm = float(qr.get("protect_mm") or 0)
            protect = max(0, int(round(self.mm(protect_mm))))
            pad_mm = max(float(qr.get("margin_mm") or 0),
                         self.margin + protect_mm)
            pad = int(round(self.mm(pad_mm)))
            if qr.get("x_mm") is not None and qr.get("y_mm") is not None:
                x = int(round(self.mm(float(qr["x_mm"]))))
                y = int(round(self.mm(float(qr["y_mm"]))))
            else:
                x = pad if qr.get("position") == "bottom_left" \
                    else self.W - qr_box - pad
                y = self.H - qr_box - pad
            boxes["qr"] = (x, y, x + qr_box, y + qr_box)
            boxes["qr_protected"] = (
                x - protect, y - protect,
                x + qr_box + protect, y + qr_box + protect)

        components = self.component_boxes(it)
        boxes.update(components)
        for field in self.template["fields"]:
            key = field["key"]
            group = [components.get(f"label:{key}"),
                     components.get(f"value:{key}")]
            grouped = union(group)
            if grouped:
                boxes[key] = grouped
        code_group = union([
            boxes.get("cz"), boxes.get("zc")])
        if code_group:
            boxes["code"] = code_group

        if include_sheet and self.template["sheet"].get("enabled"):
            geometry = self.sheet_geometry()
            shifted = {
                key: (box[0] + geometry["left"], box[1] + geometry["top"],
                      box[2] + geometry["left"], box[3] + geometry["top"])
                for key, box in boxes.items() if box
            }
            shifted["page"] = (0, 0, geometry["page_w"], geometry["page_h"])
            shifted["label"] = (geometry["left"], geometry["top"],
                                geometry["left"] + self.W,
                                geometry["top"] + self.H)
            return shifted
        return {key: box for key, box in boxes.items() if box}

    def _qr_text_overlap_keys(self, it: dict) -> list:
        """按真实文字宽度检查文字是否压住二维码保护框。"""
        qr = self.qr_protected_box_mm(it)
        if not qr:
            return []
        overlaps = {
            key for key, x, y, width, height in self._text_boxes_mm(it)
            if (x < qr[2] and x + width > qr[0]
                and y < qr[3] and y + height > qr[1])
        }
        return sorted(overlaps)

    def audit(self, it: dict) -> list:
        """模板版面的统一体检，打印校验前也会调用。"""
        problems = []
        logo = self.template.get("logo") or {}
        if logo.get("visible"):
            logo_path = str(logo.get("path") or "")
            if not logo_path or not os.path.isfile(logo_path):
                problems.append(("Logo图片文件不存在", logo_path))
            else:
                rect = self.logo_rect_mm()
                if rect and (
                        rect[0] < self.margin - 0.01
                        or rect[1] < self.margin - 0.01
                        or rect[0] + rect[2]
                        > self.width_mm - self.margin + 0.01
                        or rect[1] + rect[3]
                        > self.height_mm - self.margin + 0.01):
                    problems.append(("Logo超出安全打印区",
                                     round(rect[0], 1),
                                     round(rect[1], 1)))
                if rect:
                    problems.extend(self._logo_overlap_problems(rect, it))
        if self.template.get("free_layout"):
            for part in self._free_layout_parts(it):
                width = float(part.get("width_mm") or 2.0)
                size = float(part["size"])
                if (part["x_mm"] < self.margin - 0.01
                        or part["y_mm"] < self.margin - 0.01
                        or part["x_mm"] + width
                        > self.width_mm - self.margin + 0.01
                        or part["y_mm"] + size
                        > self.height_mm - self.margin + 0.01):
                    problems.append((f"{part['key']} {part['role']} "
                                     "超出安全打印区",
                                     round(part["x_mm"], 1),
                                     round(part["y_mm"], 1)))
                if part.get("overflow"):
                    problems.append((f"{part['key']} 内容折行溢出",
                                     part.get("text", "")))
        else:
            _body, cursor, body_overflows = self._body_layout(it)
            problems.extend(body_overflows)
        qr_text = self.qr_payload(it)
        qr_size, _ = (self.qr_size_mm(qr_text)
                      if self.template["qr"].get("visible", True)
                      else (0.0, 0))
        if not self.template.get("free_layout"):
            code_parts, code_bottom, code_overflows = self._code_layout(
                it, cursor, qr_size)
            problems.extend(code_overflows)
            if code_parts and code_bottom > self.height_mm - self.margin + 0.01:
                problems.append(("编号区纵向超界", round(code_bottom, 1)))
        if self.template["qr"].get("visible", True):
            required, _ = self.qr_required_size_mm(qr_text)
            if (self.template["qr"].get("size_mode") == "fixed"
                    and qr_size + 1e-6 < required):
                problems.append(("二维码尺寸过小", round(qr_size, 1)))
            qr_cfg = self.template["qr"]
            protected = self.qr_protected_box_mm(it)
            if protected and (
                    protected[0] < self.margin - 0.01
                    or protected[1] < self.margin - 0.01
                    or protected[2] > self.width_mm - self.margin + 0.01
                    or protected[3] > self.height_mm - self.margin + 0.01):
                problems.append(("二维码保护框超出安全打印区",
                                 round(protected[0], 1),
                                 round(protected[1], 1)))
            if qr_cfg.get("x_mm") is not None \
                    and qr_cfg.get("y_mm") is not None:
                x = float(qr_cfg["x_mm"])
                y = float(qr_cfg["y_mm"])
                if (x < -0.01 or y < -0.01
                        or x + qr_size > self.width_mm + 0.01
                        or y + qr_size > self.height_mm + 0.01):
                    problems.append(("二维码超出标签", round(x, 1),
                                     round(y, 1)))
            for key in self._qr_text_overlap_keys(it):
                problems.append(("二维码被文字遮挡", key))
        # 文字之间的压叠单独检查：原先只查溢出/超界/二维码和 Logo 遮挡，
        # 编号折行压住下一行这类问题会漏过去。
        problems.extend(self._text_overlap_problems(it))
        if not (it.get("zc") or "").strip():
            problems.append(("资产编号为空", ""))
        return problems

    def _logo_overlap_problems(self, rect, it: dict) -> list:
        """Logo 手动压到文字或二维码保护区时必须报出来，避免打印遮挡。"""
        problem_list = []
        box = (rect[0], rect[1], rect[0] + rect[2], rect[1] + rect[3])
        text_keys, qr_hit = [], False
        for key, x1, y1, x2, y2 in self.logo_obstacle_boxes_mm(it):
            if not self._rects_overlap(box, (x1, y1, x2, y2)):
                continue
            if key == "qr":
                qr_hit = True
            else:
                text_keys.append(key)
        if text_keys:
            shown = "、".join(sorted(set(text_keys))[:3])
            if len(set(text_keys)) > 3:
                shown += " 等"
            problem_list.append(("Logo遮挡文字", shown))
        if qr_hit:
            problem_list.append(("Logo遮挡二维码保护区",
                                 round(rect[0], 1), round(rect[1], 1)))
        return problem_list

    def layout_audit(self, it: dict) -> list:
        """只返回版式和打印区域问题，不包含字段数据缺失。"""
        return [item for item in self.audit(it)
                if item and item[0] != "资产编号为空"]


# -------------------------------------------------- 按表头名读任意表格 ----
# 分批盘点表每次列序可能不同（比如多一列备注或二维码），所以按表头名识别，
# 不写死列号。别名按优先级排列，先精确匹配再包含匹配。
COLUMN_ALIASES = {
    "cz":    ["财政编号", "财政编码", "财政码", "财政"],
    "zc":    ["资产编号", "资产编码", "资产码", "资产号", "卡片编号",
              "设备编号", "设备编码"],
    "name":  ["资产名称", "设备名称", "名称", "品名"],
    "dept":  ["使用部门", "使用科室", "科室", "部门"],
    "loc":   ["存放地点", "存放位置", "地点", "位置"],
    "model": ["规格型号", "型号", "规格"],
    "date":  ["入账日期", "购置日期", "购入日期", "购建日期", "日期"],
    # 以下五项标签版面上不打，只用于程序里做筛选联动
    "owner": ["归属", "资产归属", "归属类别", "设备归属"],
    "mgmt":  ["管理部门", "归口部门", "归口科室", "管理科室"],
    "status": ["使用状况", "使用状态", "资产状况", "资产状态", "使用情况"],
    "cat":   ["资产分类代码", "资产分类编码", "分类代码", "分类编码"],
}
# 财政编号、资产编号至少要有一个，否则这张标签无法唯一对应到一台设备。
# 分批盘点表经常只有其中一个，所以不强制要求 cz 必须存在。
REQUIRED_ANY = ["cz", "zc"]


def _cell_text(v) -> str:
    """单元格值统一成字符串：日期取日期部分，整数型浮点去掉 .0。"""
    if v is None:
        return ""
    if hasattr(v, "strftime"):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def _map_columns(header_cells) -> dict:
    """把表头行映射成 {字段: 列号(1 基)}。

    先全表做一轮精确匹配，再对没找到的字段做包含匹配，且**不重复占用同一列**——
    否则「使用部门」的包含匹配会把「管理部门」那列抢走。
    """
    names = {i: _cell_text(v) for i, v in enumerate(header_cells, 1)}
    found = {}
    # 第一轮：精确
    for field, aliases in COLUMN_ALIASES.items():
        for a in aliases:
            hit = next((c for c, t in names.items() if t == a), None)
            if hit:
                found[field] = hit
                break
    # 第二轮：包含（长的别名优先，避免「编号」误配到「资产编号」）
    for field, aliases in COLUMN_ALIASES.items():
        if field in found:
            continue
        taken = set(found.values())
        for a in aliases:
            hit = next((c for c, t in names.items()
                        if a in t and c not in taken), None)
            if hit:
                found[field] = hit
                break
    return found


class _CsvSheet:
    """把 CSV 包成和 openpyxl 工作表一样的取值接口，让读取逻辑只有一套。"""

    class _Cell:
        __slots__ = ("value",)

        def __init__(self, v):
            self.value = v

    def __init__(self, data, title):
        self._d = data
        self.title = title
        self.max_row = len(data)
        self.max_column = max((len(r) for r in data), default=0)

    def cell(self, row, column):
        r = self._d[row - 1] if 0 < row <= len(self._d) else []
        return self._Cell(r[column - 1] if 0 < column <= len(r) else None)


def _open_workbook(path: str):
    """打开 xlsx/xlsm/csv；.xls 老格式给出明确提示，不让用户对着乱码猜。"""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        import csv
        last = None
        for enc in ("utf-8-sig", "gbk", "utf-16", "gb18030"):
            try:
                with open(path, encoding=enc, newline="") as f:
                    data = [r for r in csv.reader(f)]
                return [_CsvSheet(data, os.path.splitext(os.path.basename(path))[0])]
            except UnicodeError as e:
                last = e
        raise ValueError(f"CSV 编码认不出来（试过 UTF-8 / GBK）：{last}")
    if ext == ".xls":
        raise ValueError("这是老的 .xls 格式，读不了。请用 Excel 打开后"
                         "「另存为」.xlsx，再选它。")
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True)
    return [wb[s] for s in wb.sheetnames]


def _infer_dtype(values) -> str:
    """从非空样本推断列类型：date / number / text。"""
    vals = [v for v in values if v]
    if not vals:
        return "text"
    date_re = re.compile(r"^\d{4}[-/.]\d{1,2}[-/.]\d{1,2}([ T].*)?$")
    if all(date_re.match(v) for v in vals):
        return "date"
    num = 0
    for v in vals:
        try:
            float(v.replace(",", ""))
            num += 1
        except ValueError:
            return "text"
    return "number" if num == len(vals) else "text"


def _column_meta(header_cells, column_values, mapping) -> list:
    """生成逐列表头元数据，供后台配置窗口展示与建字段。

    未知列也保留，只是 key=None、labelable=False，进入「字段候选池」。
    """
    known = {col: key for key, col in mapping.items()}
    seen_keys = set()
    out = []
    for idx, raw_name in enumerate(header_cells, 1):
        name = _cell_text(raw_name)
        if not name:
            continue
        # 重名列加后缀，保证 raw 映射不互相覆盖；表头本身含 #N 时也继续递增
        raw_key, n = name, 1
        while raw_key in seen_keys:
            n += 1
            raw_key = f"{name}#{n}"
        seen_keys.add(raw_key)
        vals = column_values.get(idx, [])
        clean = [v for v in vals if v]
        freq = Counter(clean)
        top = [v for v, _ in sorted(freq.items(), key=lambda kv: (-kv[1], kv[0]))[:20]]
        key = known.get(idx)
        out.append({
            "source": name,
            "raw_key": raw_key,
            "index": idx,
            "key": key,
            "label": name,
            "standard": key is not None,
            "dtype": _infer_dtype(clean[:200]),
            "samples": clean[:5],
            "values": top,
            "unique": len(freq),
            "labelable": key in ("cz", "zc", "name", "dept", "loc", "model", "date"),
        })
    return out


def read_any_sheet(path: str, sheet: str | None = None, header_scan: int = 15,
                   header_row: int | None = None,
                   skip_rows: int = 0) -> tuple:
    """按表头名读取任意结构的资产表，返回 (rows, meta)。

    能自动处理：表头不在第 1 行、列序与总表不同、多出无关列、
    日期是 datetime 对象、编号是数字型、CSV（UTF-8/GBK）。
    sheet 不指定时，自动挑第一个能认出编号列的工作表。

    表头定位可配置：``header_row`` 指定固定表头行（1 基），``header_scan``
    控制自动扫描行数，``skip_rows`` 跳过表头后的前 N 行（说明行/小计行）。

    rows 结构兼容旧版：保留 dept/name/model/date/cz/zc 等标准字段，
    另带 ``raw``（全部源列名 → 文本）与 ``raw_by_index``，任意表头都能参与筛选。
    meta 除旧字段外，新增 ``column_meta``（逐列元数据）、``candidates``
    （未映射的新列，进入字段候选池）、``skipped_reasons``（跳过原因计数）。
    """
    sheets = _open_workbook(path)
    sheet_names = [ws.title for ws in sheets]

    # 选 sheet：指定优先，否则找第一个能在前 N 行里认出编号列的表头
    target, cols, hrow = None, {}, 0
    scan_errors = []
    for ws in sheets:
        if sheet and ws.title != sheet:
            continue
        if header_row:
            rows_to_scan = [header_row] if header_row <= ws.max_row else []
        else:
            rows_to_scan = range(1, min(header_scan, ws.max_row) + 1)
        for r in rows_to_scan:
            cells = [ws.cell(row=r, column=c).value
                     for c in range(1, ws.max_column + 1)]
            c = _map_columns(cells)
            if any(f in c for f in REQUIRED_ANY):
                target, cols, hrow = ws, c, r
                break
        if target is not None:
            break
        if header_row:
            scan_errors.append(ws.title)
    if target is None:
        if header_row:
            raise ValueError(
                f"指定的表头行（第 {header_row} 行）里没找到「财政编号」或「资产编号」列。"
                f"已检查工作表：{'、'.join(sheet_names)}。")
        raise ValueError(
            "这个文件里没找到「财政编号」或「资产编号」列。"
            f"请确认表头里有其中一列，且在表头前 {header_scan} 行内。")

    ws = target
    headers = [ws.cell(row=hrow, column=c).value
               for c in range(1, ws.max_column + 1)]

    # 先扫一遍各列原始值，用于类型推断、候选值和字段候选池
    column_values = {i: [] for i in range(1, ws.max_column + 1)}
    data_start = hrow + 1 + max(0, int(skip_rows or 0))
    for r in range(hrow + 1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            column_values[c].append(_cell_text(ws.cell(row=r, column=c).value))
    column_meta = _column_meta(headers, column_values, cols)
    raw_key_by_col = {m["index"]: m["raw_key"] for m in column_meta}

    out = []
    skipped = 0          # 两个编号都空、但有其它内容 → 无法出标签
    skipped_blank = 0    # 整行空白（表尾空行等）
    skipped_manual = 0   # 用户配置跳过的说明行
    no_cz = 0            # 只有资产编号，标签会用资产编号当主标识
    no_zc = 0            # 只有财政编号
    for r in range(hrow + 1, ws.max_row + 1):
        if r < data_start:
            skipped_manual += 1
            continue

        def get(field, row=r):
            col = cols.get(field)
            return (_cell_text(ws.cell(row=row, column=col).value)
                    if col else "")

        raw = {}
        raw_by_index = {}
        for c in range(1, ws.max_column + 1):
            v = _cell_text(ws.cell(row=r, column=c).value)
            raw_by_index[str(c)] = v
            key = raw_key_by_col.get(c)
            if key:
                raw[key] = v

        cz, zc = get("cz"), get("zc")
        if not (cz or zc):
            content = any(v for v in raw_by_index.values())
            if content:
                skipped += 1
            else:
                skipped_blank += 1
            continue
        if cz == "":
            no_cz += 1
        if zc == "":
            no_zc += 1
        out.append({
            "row": r,
            "dept": merge_dept(get("dept"), get("loc")),
            "dept_raw": get("dept"),   # 只含使用部门，供按科室筛选
            "loc_raw": get("loc"),
            "owner": get("owner"),     # 归属（不上标签，仅供筛选：信息/后勤/…）
            "mgmt": get("mgmt"),       # 管理部门（不上标签，仅供筛选）
            "status": get("status"),   # 使用状况
            "cat": get("cat"),         # 资产分类代码
            "name": get("name"),
            "model": clean_model(get("model")),
            "date": get("date"),
            "cz": cz,
            "zc": zc,
            "raw": raw,
            "raw_by_index": raw_by_index,
        })

    mapped_sources = set()
    for m in column_meta:
        if m["standard"]:
            mapped_sources.add(m["source"])
    candidates = [m for m in column_meta if not m["standard"]]

    meta = {
        "sheet": ws.title,
        "sheets": sheet_names,
        "header_row": hrow,
        "header_scan": header_scan,
        "skip_rows": int(skip_rows or 0),
        "columns": cols,
        "column_meta": column_meta,
        "candidates": candidates,
        "header_names": [m["source"] for m in column_meta],
        "mapped_sources": sorted(mapped_sources),
        "missing": [f for f in COLUMN_ALIASES if f not in cols],
        "count": len(out),
        "no_cz": no_cz,
        "no_zc": no_zc,
        "skipped": skipped,
        "skipped_blank": skipped_blank,
        "skipped_manual": skipped_manual,
        "skipped_reasons": {
            "both_codes_empty": skipped,
            "blank_row": skipped_blank,
            "manual_skip": skipped_manual,
        },
        "total_rows": ws.max_row - hrow,
    }
    return out, meta


# ------------------------------------------------------------ 数据来源 ----
def load_rows(xlsx_path: str, sheet: str = "Sheet1") -> list:
    """从资产表读成 [{row, dept, name, model, date, cz, zc}]，跳过无财政编号的行。

    列位（1 基）：
      C=3 资产编号 · E=5 财政编号 · G=7 资产名称 ·
      L=12 入账日期 · P=16 使用部门 · R=18 存放地点 · U=21 规格型号
    """
    from openpyxl import load_workbook
    ws = load_workbook(xlsx_path)[sheet]
    out = []
    for r in range(2, ws.max_row + 1):
        cz = str(ws.cell(row=r, column=5).value or "").strip()
        if not cz:
            continue
        out.append({
            "row": r,
            "dept": merge_dept(ws.cell(row=r, column=16).value,
                               ws.cell(row=r, column=18).value),
            "name": str(ws.cell(row=r, column=7).value or "").strip(),
            "model": clean_model(str(ws.cell(row=r, column=21).value or "").strip()),
            "date": str(ws.cell(row=r, column=12).value or "")[:10],
            "cz": cz,
            "zc": str(ws.cell(row=r, column=3).value or "").strip(),
        })
    return out


def pick_samples(rows: list) -> list:
    """挑 6 台最有代表性的极端样张，用于出稿评审或打样。"""
    return [
        ("① 24位财政编号", max(rows, key=lambda x: len(x["cz"]))),
        ("② 型号最长", max(rows, key=lambda x: display_width(x["model"]))),
        ("③ 名称最长", max(rows, key=lambda x: display_width(x["name"]))),
        ("④ 科室+地点最长", max(rows, key=lambda x: display_width(x["dept"]))),
        ("⑤ 典型12位码", [x for x in rows if len(x["cz"]) == 12][100]),
        ("⑥ 资产编号最长", max(rows, key=lambda x: len(x["zc"]))),
    ]


# -------------------------------------------------------------- 校验 ----
def verify(img, expect: str) -> dict:
    """打印/出稿前的硬校验：两个分辨率层级都必须能解出完整内容。

    - raw      : 位图直接解码
    - degraded : 高斯模糊 1.0 + 阈值 150，模拟热敏点扩散与墨晕
    需要 zxingcpp（pip install zxing-cpp）；缺失时返回 skipped。
    """
    try:
        import zxingcpp
        from PIL import ImageFilter
    except ImportError:
        return {"skipped": True}

    g = img.convert("L")
    r1 = zxingcpp.read_barcodes(g)
    deg = g.filter(ImageFilter.GaussianBlur(1.0)).point(lambda v: 0 if v < 150 else 255)
    r2 = zxingcpp.read_barcodes(deg)
    t1 = r1[0].text if r1 else None
    t2 = r2[0].text if r2 else None
    expected_keys = list(dict.fromkeys(
        line.split("：", 1)[0] for line in (expect or "").splitlines()
        if "：" in line))
    fields = sum(1 for key in expected_keys
                 if f"{key}：" in (t1 or ""))
    return {"raw": t1, "degraded": t2,
            "ok_raw": t1 == expect, "ok_degraded": t2 == expect,
            "fields": fields, "required_fields": len(expected_keys),
            "ok": (t1 == expect and t2 == expect
                   and fields == len(expected_keys))}


if __name__ == "__main__":
    import os
    XLSX = r"C:\Users\ASUS\Desktop\信息资产（新）xlsx(1).xlsx"
    OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "out")
    os.makedirs(OUT, exist_ok=True)
    rows = load_rows(XLSX)
    r300 = LabelRenderer(dpi=300)
    print(f"{len(rows)} 台，版式 60x40mm，二维码最小 {QR_MIN}mm")
    for title, it in pick_samples(rows):
        img = r300.render(it)
        v = verify(img, r300.qr_payload(it))
        probs = r300.audit(it)
        print(f"  {title:14s} 第{it['row']:>5}行 cz={it['cz']} "
              f"{'PASS' if v.get('ok') else 'FAIL'} 字段{v.get('fields')}/7 问题{probs}")
