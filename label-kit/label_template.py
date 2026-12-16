# -*- coding: utf-8 -*-
"""标签尺寸与模板配置：JSON 存储、版本合并、尺寸预设和默认模板选择。"""
from __future__ import annotations

import copy
import json
import os
import re
import uuid
from datetime import datetime

from atomic_io import atomic_write_json

TEMPLATE_VERSION = 1
ORG_DEFAULT = "上海市黄浦区香山中医医院（黄家路院区）"
FONT_FILES = {
    "黑体": r"C:\Windows\Fonts\simhei.ttf",
    "微软雅黑": r"C:\Windows\Fonts\msyh.ttc",
    "宋体": r"C:\Windows\Fonts\simsun.ttc",
}

PRESET_ORDER = ("60x40", "70x50", "80x50", "100x60", "a4_8")
PRESETS = {
    "60x40": {
        "name": "60×40mm", "width_mm": 60.0, "height_mm": 40.0,
        "sheet": {"enabled": False, "rows": 1, "cols": 1,
                  "page_width_mm": 60.0, "page_height_mm": 40.0,
                  "gap_x_mm": 0.0, "gap_y_mm": 0.0},
    },
    "70x50": {
        "name": "70×50mm", "width_mm": 70.0, "height_mm": 50.0,
        "sheet": {"enabled": False, "rows": 1, "cols": 1,
                  "page_width_mm": 70.0, "page_height_mm": 50.0,
                  "gap_x_mm": 0.0, "gap_y_mm": 0.0},
    },
    "80x50": {
        "name": "80×50mm", "width_mm": 80.0, "height_mm": 50.0,
        "sheet": {"enabled": False, "rows": 1, "cols": 1,
                  "page_width_mm": 80.0, "page_height_mm": 50.0,
                  "gap_x_mm": 0.0, "gap_y_mm": 0.0},
    },
    "100x60": {
        "name": "100×60mm", "width_mm": 100.0, "height_mm": 60.0,
        "sheet": {"enabled": False, "rows": 1, "cols": 1,
                  "page_width_mm": 100.0, "page_height_mm": 60.0,
                  "gap_x_mm": 0.0, "gap_y_mm": 0.0},
    },
    "a4_8": {
        "name": "A4 多联（2×4）", "width_mm": 100.0, "height_mm": 70.0,
        "sheet": {"enabled": True, "rows": 4, "cols": 2,
                  "page_width_mm": 210.0, "page_height_mm": 297.0,
                  "gap_x_mm": 3.0, "gap_y_mm": 4.0},
    },
}

DEFAULT_FIELDS = [
    {"key": "dept", "label": "科室", "visible": True, "font_mm": 2.2,
     "bold": False, "max_lines": 1, "indent_mm": 0.0},
    {"key": "name", "label": "名称", "visible": True, "font_mm": 2.2,
     "bold": False, "max_lines": 1, "indent_mm": 0.0},
    {"key": "model", "label": "型号", "visible": True, "font_mm": 2.2,
     "bold": False, "max_lines": 2, "indent_mm": 4.6},
    {"key": "date", "label": "入账日期", "visible": True, "font_mm": 2.2,
     "bold": False, "max_lines": 1, "indent_mm": 0.0},
    {"key": "cz", "label": "财政编号", "visible": True, "font_mm": 2.9,
     "label_font_mm": 1.5, "bold": False, "max_lines": 2, "indent_mm": 0.0},
    {"key": "zc", "label": "资产编号", "visible": True, "font_mm": 3.0,
     "label_font_mm": 1.5, "bold": False, "max_lines": 2, "indent_mm": 0.0},
]

QR_POSITIONS = ("bottom_right", "bottom_left", "custom")
QR_POSITION_LABELS = {
    "bottom_right": "右下角",
    "bottom_left": "左下角",
    "custom": "自由位置",
}


def _clamp(value, low, high, default):
    try:
        value = float(value)
    except (TypeError, ValueError):
        value = default
    return max(low, min(high, value))


def _color(value, default="#000000") -> str:
    value = str(value or "")
    return value.upper() if re.fullmatch(r"#[0-9A-Fa-f]{6}", value) else default


def _optional_coord(value):
    try:
        return max(-50.0, min(600.0, float(value)))
    except (TypeError, ValueError):
        return None


def preset_key_for(width_mm: float, height_mm: float,
                   sheet_enabled: bool = False) -> str:
    """按实际尺寸找预设；找不到时返回 custom。"""
    width_mm, height_mm = float(width_mm), float(height_mm)
    for key, preset in PRESETS.items():
        if (abs(preset["width_mm"] - width_mm) < 0.01
                and abs(preset["height_mm"] - height_mm) < 0.01
                and bool(preset["sheet"]["enabled"]) == bool(sheet_enabled)):
            return key
    return "custom"


def preset_size_label(key: str) -> str:
    return PRESETS.get(key, {}).get("name", "自定义")


def size_key_for_label(label: str) -> str:
    for key, preset in PRESETS.items():
        if preset["name"] == label:
            return key
    return "custom"


def normalize_template(template: dict | None,
                       fallback_preset: str = "60x40") -> dict:
    """把模板补全并限制到安全范围，兼容旧模板缺字段。"""
    source = copy.deepcopy(template or {})
    preset_key = source.get("preset")
    if preset_key != "custom" and preset_key not in PRESETS:
        preset_key = fallback_preset if fallback_preset in PRESETS else "60x40"
    preset = PRESETS.get(preset_key, PRESETS["60x40"])
    tid = str(source.get("id") or f"{preset_key}-default")
    width = _clamp(source.get("width_mm"), 20.0, 300.0,
                   preset["width_mm"])
    height = _clamp(source.get("height_mm"), 10.0, 420.0,
                    preset["height_mm"])
    margin = _clamp(source.get("margin_mm"), 0.0, min(width, height) / 3,
                    2.0)

    default_by_key = {item["key"]: item for item in DEFAULT_FIELDS}
    fields, seen = [], set()
    for source_item in source.get("fields") or []:
        if not isinstance(source_item, dict) or not source_item.get("key"):
            continue
        key = str(source_item["key"])
        if key in seen:
            continue
        default = default_by_key.get(key, {
            "key": key, "label": source_item.get("label") or key,
            "visible": False, "font_mm": 2.2, "bold": False,
            "max_lines": 1, "indent_mm": 0.0, "label_font_mm": 1.5,
        })
        item = dict(default)
        item.update(copy.deepcopy(source_item))
        item["key"] = key
        item["label"] = str(item.get("label") or default["label"])
        item["source"] = str(item.get("source") or item["label"])
        item["raw_key"] = str(item.get("raw_key") or item.get("source") or "")
        item["kind"] = ("standard" if key in default_by_key
                        else "raw")
        item["content_mode"] = (
            "manual" if item.get("content_mode") == "manual" else "source")
        item["content_text"] = str(item.get("content_text") or "")
        item["visible"] = bool(item.get("visible", False))
        item["bold"] = bool(item.get("bold", False))
        item["font_mm"] = _clamp(item.get("font_mm"), 1.2, 16.0,
                                 default["font_mm"])
        item["label_font_mm"] = _clamp(
            item.get("label_font_mm", 1.5), 1.0, 8.0, 1.5)
        item["max_lines"] = int(_clamp(item.get("max_lines"), 1, 6,
                                       default["max_lines"]))
        item["indent_mm"] = _clamp(item.get("indent_mm"), 0.0, 20.0,
                                   default["indent_mm"])
        item["label_font_mm"] = _clamp(
            item.get("label_font_mm", 1.5), 1.0, 16.0, 1.5)
        family = (item.get("font_family")
                  if item.get("font_family") in FONT_FILES
                  else (source.get("font_family")
                        if source.get("font_family") in FONT_FILES else "黑体"))

        def optional_coord(value):
            try:
                return max(-50.0, min(600.0, float(value)))
            except (TypeError, ValueError):
                return None

        def normalize_box(raw_box, default_font, default_bold,
                          default_lines, family=family):
            raw_box = raw_box if isinstance(raw_box, dict) else {}
            width = raw_box.get("width_mm")
            width = (_clamp(width, 2.0, 400.0, 20.0)
                     if width not in (None, "") else None)
            return {
                "x_mm": optional_coord(raw_box.get("x_mm")),
                "y_mm": optional_coord(raw_box.get("y_mm")),
                "width_mm": width,
                "font_mm": _clamp(raw_box.get("font_mm"), 1.0, 30.0,
                                  default_font),
                "font_family": (raw_box.get("font_family")
                                if raw_box.get("font_family") in FONT_FILES
                                else family),
                "color": _color(raw_box.get("color")),
                "bold": bool(raw_box.get("bold", default_bold)),
                "max_lines": int(_clamp(raw_box.get("max_lines"), 1, 10,
                                        default_lines)),
                "line_height_mm": _clamp(
                    raw_box.get("line_height_mm"), 0.0, 30.0, 0.0),
            }

        item["label_box"] = normalize_box(
            item.get("label_box"), item["label_font_mm"], False, 1)
        item["value_box"] = normalize_box(
            item.get("value_box"), item["font_mm"], item["bold"],
            item["max_lines"])
        fields.append(item)
        seen.add(key)
    for default in DEFAULT_FIELDS:
        if default["key"] in seen:
            continue
        item = dict(default)
        item["source"] = item["label"]
        item["raw_key"] = ""
        item["kind"] = "standard"
        item["label_font_mm"] = float(item.get("label_font_mm", 1.5))
        item["font_family"] = (source.get("font_family")
                               if source.get("font_family") in FONT_FILES
                               else "黑体")
        item["label_box"] = {
            "x_mm": None, "y_mm": None, "width_mm": None,
            "font_mm": item["label_font_mm"],
            "font_family": item["font_family"],
            "color": "#000000", "bold": False, "max_lines": 1,
        }
        item["value_box"] = {
            "x_mm": None, "y_mm": None, "width_mm": None,
            "font_mm": item["font_mm"],
            "font_family": item["font_family"],
            "color": "#000000", "bold": item["bold"],
            "max_lines": item["max_lines"],
        }
        fields.append(item)

    sheet_source = source.get("sheet") or {}
    sheet_default = preset["sheet"]
    sheet = {
        "enabled": bool(sheet_source.get("enabled",
                                         sheet_default["enabled"])),
        "rows": int(_clamp(sheet_source.get("rows"), 1, 20,
                           sheet_default["rows"])),
        "cols": int(_clamp(sheet_source.get("cols"), 1, 20,
                           sheet_default["cols"])),
        "page_width_mm": _clamp(sheet_source.get("page_width_mm"),
                                20.0, 500.0, sheet_default["page_width_mm"]),
        "page_height_mm": _clamp(sheet_source.get("page_height_mm"),
                                 20.0, 600.0, sheet_default["page_height_mm"]),
        "gap_x_mm": _clamp(sheet_source.get("gap_x_mm"), 0.0, 30.0,
                           sheet_default["gap_x_mm"]),
        "gap_y_mm": _clamp(sheet_source.get("gap_y_mm"), 0.0, 30.0,
                           sheet_default["gap_y_mm"]),
    }
    header_source = source.get("header") or {}
    template_family = (source.get("font_family")
                       if source.get("font_family") in FONT_FILES else "黑体")

    def header_coord(value, limit):
        """页眉元素独立坐标：限制在标签范围内，缺省为 None（渲染时回落默认位置）。"""
        try:
            return round(max(0.0, min(float(limit), float(value))), 3)
        except (TypeError, ValueError):
            return None

    def header_family(value) -> str:
        """页眉元素字体：缺省沿用模板字体，保证旧模板外观不变。"""
        return value if value in FONT_FILES else template_family

    header_font = _clamp(header_source.get("font_mm"), 1.0, 10.0, 2.1)
    rule_width_source = header_source.get("rule_width_mm")
    rule_width = (
        None if rule_width_source in (None, "")
        else round(_clamp(rule_width_source, 1.0, width, width), 3)
    )
    vrule_length_source = header_source.get("vrule_length_mm")
    vrule_length = (
        None if vrule_length_source in (None, "")
        else round(_clamp(vrule_length_source, 1.0, height, height), 3)
    )

    def header_style(region: str) -> dict:
        """两个页眉元素各自的字号/字体/颜色/加粗，缺省回落旧共享设置。"""
        return {
            f"{region}_font_family": header_family(
                header_source.get(f"{region}_font_family")),
            f"{region}_font_mm": _clamp(
                header_source.get(f"{region}_font_mm"), 1.0, 10.0,
                header_font),
            f"{region}_color": _color(header_source.get(f"{region}_color")),
            f"{region}_bold": bool(header_source.get(f"{region}_bold", False)),
        }

    qr_source = source.get("qr") or {}
    code_source = source.get("code") or {}
    bind_source = source.get("bind") or {}
    logo_source = source.get("logo") or {}
    logo_path = str(logo_source.get("path") or "")
    return {
        "id": tid,
        "name": str(source.get("name") or f"{preset['name']} 默认模板"),
        "version": TEMPLATE_VERSION,
        "revision": max(1, int(source.get("revision") or 1)),
        "updated_at": str(source.get("updated_at") or ""),
        "preset": preset_key,
        "width_mm": width,
        "height_mm": height,
        "margin_mm": margin,
        "dpi": int(_clamp(source.get("dpi"), 96, 1200, 300)),
        "free_layout": bool(source.get("free_layout", False)),
        "font_family": template_family,
        "header": {
            "visible": bool(header_source.get("visible", True)),
            "hospital_text": str(header_source.get("hospital_text")
                                 or ORG_DEFAULT),
            "asset_tag_text": str(header_source.get("asset_tag_text")
                                  or "固定资产"),
            "font_mm": header_font,
            "y_mm": _clamp(header_source.get("y_mm"), 0.0, 20.0, 1.5),
            # 医院抬头 x 为文字左锚点，固定资产标识 x 为文字右锚点，y 为文字顶部。
            # 旧模板没有这些键时保持 None，渲染阶段回落到左右边距对齐 + y_mm。
            "hospital_x_mm": header_coord(
                header_source.get("hospital_x_mm"), width),
            "hospital_y_mm": header_coord(
                header_source.get("hospital_y_mm"), height),
            "asset_tag_x_mm": header_coord(
                header_source.get("asset_tag_x_mm"), width),
            "asset_tag_y_mm": header_coord(
                header_source.get("asset_tag_y_mm"), height),
            # 两个页眉元素各自的样式；缺省值等于旧共享字号/模板字体/黑色/不加深，
            # 因此旧模板不改渲染位置和外观。
            **header_style("hospital"),
            **header_style("asset_tag"),
            "rule": bool(header_source.get("rule", True)),
            # 横线是独立可选元素；None 表示继续使用旧版自动位置。
            "rule_x_mm": header_coord(
                header_source.get("rule_x_mm"), width),
            "rule_y_mm": header_coord(
                header_source.get("rule_y_mm"), height),
            "rule_width_mm": rule_width,
            "rule_thickness_mm": _clamp(
                header_source.get("rule_thickness_mm"), 0.05, 5.0, 0.18),
            "rule_color": _color(
                header_source.get("rule_color"), "#000000"),
            "vrule": bool(header_source.get("vrule", False)),
            "vrule_x_mm": header_coord(
                header_source.get("vrule_x_mm"), width),
            "vrule_y_mm": header_coord(
                header_source.get("vrule_y_mm"), height),
            "vrule_length_mm": vrule_length,
            "vrule_thickness_mm": _clamp(
                header_source.get("vrule_thickness_mm"), 0.05, 5.0, 0.18),
            "vrule_color": _color(
                header_source.get("vrule_color"), "#000000"),
        },
        "fields": fields,
        "logo": {
            "visible": bool(logo_source.get("visible", False)) and bool(logo_path),
            "path": logo_path,
            "x_mm": _clamp(logo_source.get("x_mm"), 0.0, 500.0, 2.0),
            "y_mm": _clamp(logo_source.get("y_mm"), 0.0, 600.0, 1.5),
            "width_mm": _clamp(
                logo_source.get("width_mm"), 2.0, 200.0, 15.0),
            "height_mm": _clamp(
                logo_source.get("height_mm"), 2.0, 200.0, 10.0),
            "keep_ratio": bool(logo_source.get("keep_ratio", True)),
        },
        "qr": {
            "visible": bool(qr_source.get("visible", True)),
            "position": (qr_source.get("position")
                         if qr_source.get("position") in QR_POSITIONS
                         else "bottom_right"),
            "size_mode": ("fixed" if qr_source.get("size_mode") == "fixed"
                          else "auto"),
            "size_mm": _clamp(qr_source.get("size_mm"), 8.0, 60.0, 17.2),
            "min_mm": _clamp(qr_source.get("min_mm"), 8.0, 60.0, 17.2),
            "margin_mm": _clamp(qr_source.get("margin_mm"), 0.0, 20.0, 2.0),
            "protect_mm": _clamp(qr_source.get("protect_mm"),
                                 0.0, 10.0, 1.0),
            "x_mm": _optional_coord(qr_source.get("x_mm")),
            "y_mm": _optional_coord(qr_source.get("y_mm")),
            "content_mode": ("custom"
                             if qr_source.get("content_mode") == "custom"
                             else "label"),
            "content_fields": list(dict.fromkeys(
                str(key) for key in qr_source.get("content_fields") or []
                if str(key).strip())),
            "primary_key_field": str(
                "zc" if qr_source.get("primary_key_field") is None
                else qr_source.get("primary_key_field")),
        },
        "code": {
            "split_long": bool(code_source.get("split_long", True)),
            "max_lines": int(_clamp(code_source.get("max_lines"), 1, 4, 2)),
            "line_gap_mm": _clamp(code_source.get("line_gap_mm"),
                                  0.0, 4.0, 0.5),
            "qr_gap_mm": _clamp(code_source.get("qr_gap_mm"),
                                0.0, 20.0, 2.0),
        },
        "bind": {
            "dept": str(bind_source.get("dept") or "").strip(),
            "asset_type": str(bind_source.get("asset_type") or "").strip(),
        },
        "sheet": sheet,
    }


def default_template(preset: str = "60x40", template_id: str | None = None,
                     name: str | None = None, revision: int = 1) -> dict:
    preset = preset if preset in PRESETS else "60x40"
    p = PRESETS[preset]
    raw = {
        "id": template_id or f"{preset}-default",
        "name": name or f"{p['name']} 默认模板",
        "revision": revision,
        "preset": preset,
        "width_mm": p["width_mm"],
        "height_mm": p["height_mm"],
        "sheet": copy.deepcopy(p["sheet"]),
        # 默认只编码两个编号：全部字段载荷约 280 字节、69 个模块，
        # 203dpi 下每模块只能分到 2 个打印点（0.25mm），热敏墨晕后会糊成
        # 一片扫不出；两个编号约 112 字节、45 个模块，可稳定分到 3 点。
        "qr": {
            "content_mode": "custom",
            "content_fields": ["cz", "zc"],
        },
    }
    return normalize_template(raw, preset)


def default_config() -> dict:
    templates = [default_template(key) for key in PRESET_ORDER]
    return {
        "version": TEMPLATE_VERSION,
        "active_template_id": templates[0]["id"],
        "templates": templates,
    }


def normalize_config(config: dict | None) -> dict:
    source = copy.deepcopy(config or {})
    templates = []
    seen_ids = set()
    for item in source.get("templates") or []:
        template = normalize_template(item)
        if template["id"] in seen_ids:
            template["id"] = f"{template['id']}-{uuid.uuid4().hex[:6]}"
        seen_ids.add(template["id"])
        templates.append(template)
    if not templates:
        return default_config()
    active = source.get("active_template_id")
    if active not in seen_ids:
        active = templates[0]["id"]
    return {
        "version": TEMPLATE_VERSION,
        "active_template_id": active,
        "templates": templates,
    }


def load_config(path: str) -> tuple:
    try:
        with open(path, encoding="utf-8") as f:
            return normalize_config(json.load(f)), ""
    except FileNotFoundError:
        return default_config(), ""
    except Exception as e:
        return default_config(), f"模板配置读取失败，已恢复默认：{e}"


def schema() -> dict:
    """供后台或文档展示的 JSON Schema 摘要。"""
    return {
        "$schema": "https://json-schema.org/draft/2020-12/schema",
        "title": "固定资产标签模板配置",
        "type": "object",
        "required": ["version", "active_template_id", "templates"],
        "properties": {
            "version": {"type": "integer", "minimum": TEMPLATE_VERSION},
            "active_template_id": {"type": "string"},
            "templates": {
                "type": "array",
                "minItems": 1,
                "items": {
                    "type": "object",
                    "required": ["id", "name", "width_mm", "height_mm",
                                 "margin_mm", "dpi", "fields", "qr", "code"],
                    "properties": {
                        "id": {"type": "string"},
                        "name": {"type": "string"},
                        "revision": {"type": "integer", "minimum": 1},
                        "width_mm": {"type": "number", "minimum": 20,
                                     "maximum": 300},
                        "height_mm": {"type": "number", "minimum": 10,
                                      "maximum": 420},
                        "margin_mm": {"type": "number", "minimum": 0},
                        "dpi": {"type": "integer", "minimum": 96,
                                "maximum": 1200},
                        "free_layout": {"type": "boolean"},
                        "font_family": {"enum": list(FONT_FILES)},
                        "header": {
                            "type": "object",
                            "properties": {
                                "visible": {"type": "boolean"},
                                "hospital_text": {"type": "string"},
                                "asset_tag_text": {"type": "string"},
                                "font_mm": {"type": "number"},
                                "y_mm": {"type": "number"},
                                "hospital_x_mm": {
                                    "type": ["number", "null"]},
                                "hospital_y_mm": {
                                    "type": ["number", "null"]},
                                "asset_tag_x_mm": {
                                    "type": ["number", "null"]},
                                "asset_tag_y_mm": {
                                    "type": ["number", "null"]},
                                "hospital_font_family": {
                                    "enum": list(FONT_FILES)},
                                "hospital_font_mm": {"type": "number"},
                                "hospital_color": {"type": "string"},
                                "hospital_bold": {"type": "boolean"},
                                "asset_tag_font_family": {
                                    "enum": list(FONT_FILES)},
                                "asset_tag_font_mm": {"type": "number"},
                                "asset_tag_color": {"type": "string"},
                                "asset_tag_bold": {"type": "boolean"},
                                "rule": {"type": "boolean"},
                            },
                        },
                        "fields": {"type": "array"},
                        "logo": {
                            "type": "object",
                            "properties": {
                                "visible": {"type": "boolean"},
                                "path": {"type": "string"},
                                "x_mm": {"type": "number"},
                                "y_mm": {"type": "number"},
                                "width_mm": {"type": "number", "minimum": 2},
                                "height_mm": {"type": "number", "minimum": 2},
                                "keep_ratio": {"type": "boolean"},
                            },
                        },
                        "qr": {
                            "type": "object",
                            "properties": {
                                "visible": {"type": "boolean"},
                                "position": {"enum": list(QR_POSITIONS)},
                                "size_mode": {
                                    "enum": ["auto", "fixed"]},
                                "size_mm": {"type": "number"},
                                "min_mm": {"type": "number"},
                                "protect_mm": {"type": "number", "minimum": 0},
                                "x_mm": {"type": ["number", "null"]},
                                "y_mm": {"type": ["number", "null"]},
                                "content_mode": {
                                    "enum": ["label", "custom"]},
                                "content_fields": {
                                    "type": "array",
                                    "items": {"type": "string"},
                                },
                                "primary_key_field": {"type": "string"},
                            },
                        },
                        "code": {"type": "object"},
                        "sheet": {"type": "object"},
                        "bind": {"type": "object"},
                    },
                },
            },
        },
    }


def save_config(path: str, config: dict) -> dict:
    """原子保存模板配置和 schema；写盘失败向上抛，由界面提示，不留半截 JSON。"""
    config = normalize_config(config)
    folder = os.path.dirname(path) or "."
    os.makedirs(folder, exist_ok=True)
    # 先写 schema 再写模板配置：即使 schema 失败，模板配置仍是上一版完整内容。
    atomic_write_json(os.path.join(folder, "label-templates.schema.json"),
                      schema())
    atomic_write_json(path, config)
    return config


def get_template(config: dict, template_id: str | None = None) -> dict:
    config = normalize_config(config)
    wanted = template_id or config["active_template_id"]
    for template in config["templates"]:
        if template["id"] == wanted:
            return copy.deepcopy(template)
    return copy.deepcopy(config["templates"][0])


def unique_name(config: dict, base: str) -> str:
    names = {t["name"] for t in config.get("templates") or []}
    if base not in names:
        return base
    n = 2
    while f"{base} {n}" in names:
        n += 1
    return f"{base} {n}"


def duplicate_template(config: dict, template_id: str) -> dict:
    source = get_template(config, template_id)
    source["id"] = f"tpl-{uuid.uuid4().hex[:10]}"
    source["name"] = unique_name(config, source["name"] + " 副本")
    source["revision"] = 1
    source["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    return normalize_template(source, source.get("preset", "60x40"))


def validate_config(config: dict) -> list:
    errors = []
    config = normalize_config(config)
    names = [t["name"].strip() for t in config["templates"]]
    if len(names) != len(set(names)):
        errors.append("模板名称不能重复。")
    if not any(t["id"] == config["active_template_id"]
               for t in config["templates"]):
        errors.append("当前模板不存在。")
    for template in config["templates"]:
        if not template["name"].strip():
            errors.append(f"模板 {template['id']} 缺少名称。")
        if template["width_mm"] > template["sheet"]["page_width_mm"] \
                and template["sheet"]["enabled"]:
            errors.append(f"模板「{template['name']}」单格宽度超过纸张宽度。")
        if template["height_mm"] > template["sheet"]["page_height_mm"] \
                and template["sheet"]["enabled"]:
            errors.append(f"模板「{template['name']}」单格高度超过纸张高度。")
    return errors


def binding_score(template: dict, size_key: str, dept: str,
                  asset_type: str) -> tuple:
    """返回 (是否尺寸匹配, 科室精确, 资产类型精确, 通用绑定)。"""
    same_size = (template.get("preset") == size_key
                 or (size_key == "custom"
                     and template.get("preset") == "custom"))
    if not same_size:
        return None
    bind = template.get("bind") or {}
    bind_dept = (bind.get("dept") or "").strip()
    bind_type = (bind.get("asset_type") or "").strip()
    dept_match = bool(bind_dept and bind_dept in (dept or ""))
    type_match = bool(bind_type and bind_type in (asset_type or ""))
    if bind_dept and not dept_match:
        return None
    if bind_type and not type_match:
        return None
    return (dept_match, type_match, not bind_dept and not bind_type,
            int(template.get("revision") or 1))


def choose_template(config: dict, size_key: str, dept: str = "",
                    asset_type: str = "") -> dict:
    """按尺寸、科室、资产类型挑默认模板；无绑定匹配时回退到同尺寸模板。"""
    config = normalize_config(config)
    scored = []
    for template in config["templates"]:
        score = binding_score(template, size_key, dept, asset_type)
        if score is not None:
            scored.append((score, template))
    if scored:
        scored.sort(key=lambda item: item[0], reverse=True)
        return copy.deepcopy(scored[0][1])
    for template in config["templates"]:
        if template.get("preset") == size_key:
            return copy.deepcopy(template)
    for template in config["templates"]:
        if template.get("preset") == "60x40":
            return copy.deepcopy(template)
    return copy.deepcopy(config["templates"][0])


def sheet_capacity(template: dict) -> int:
    sheet = template.get("sheet") or {}
    if not sheet.get("enabled"):
        return 1
    return max(1, int(sheet.get("rows") or 1) * int(sheet.get("cols") or 1))


def printer_advice(template: dict) -> dict:
    """按模板尺寸给出打印机类型、最小介质能力和使用提示。"""
    template = normalize_template(template)
    width = float(template["width_mm"])
    height = float(template["height_mm"])
    sheet = template["sheet"]
    size_text = f"{width:g}×{height:g}mm"
    if sheet.get("enabled"):
        paper = (f"{float(sheet['page_width_mm']):g}×"
                 f"{float(sheet['page_height_mm']):g}mm")
        return {
            "title": "A4 整页多联打印机建议",
            "template_name": template["name"],
            "current_label": size_text,
            "printer_type": "A4 激光打印机、喷墨打印机或 Microsoft Print to PDF",
            "recommended_dpi": "建议 300dpi 对应的 PDF/图像输出",
            "minimum_media": f"纸张至少支持 A4：{paper}",
            "note": (f"当前为 {sheet['cols']}×{sheet['rows']} 多联排版，"
                     "不适用单张 ZPL 标签打印机。"),
        }
    high_detail = width < 50 or height < 30
    dpi = "300dpi（小字或二维码较密时优先）" if high_detail \
        else "203dpi 起；要求小字更清晰时选 300dpi"
    min_hint = "常见桌面标签机建议具备 20×10mm 左右的最小介质能力"
    if width < 20 or height < 10:
        min_hint = "当前尺寸接近或低于常见标签机最小介质范围，必须核对设备规格"
    return {
        "title": "固定资产标签打印机建议",
        "template_name": template["name"],
        "current_label": size_text,
        "printer_type": "桌面型热敏/热转印标签打印机",
        "recommended_dpi": dpi,
        "minimum_media": f"至少需支持 {size_text}；{min_hint}",
        "note": "请在驱动中建立对应纸型并开启间隙/黑标检测，打印前保持二维码校验开启。",
    }


def format_printer_advice(template: dict) -> tuple:
    advice = printer_advice(template)
    body = (
        f"当前模板：{advice['template_name']}\n"
        f"当前标签：{advice['current_label']}\n\n"
        f"推荐打印机：{advice['printer_type']}\n"
        f"推荐分辨率：{advice['recommended_dpi']}\n"
        f"最小介质能力：{advice['minimum_media']}\n\n"
        f"注意事项：{advice['note']}"
    )
    return advice["title"], body
