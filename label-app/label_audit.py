# -*- coding: utf-8 -*-
"""全量标签版式审核：只处理当前模板和已导入数据，不修改文件。"""
from __future__ import annotations

import json

from label_renderer import LabelRenderer

# 版面问题里出现的区域键，转成界面可读的中文名。
REGION_LABELS = {
    "header": "页眉",
    "hospital": "医院抬头",
    "asset_tag": "固定资产标识",
    "label": "整张标签",
    "page": "整页纸张",
    "qr": "二维码保护区",
    "code": "编号区域",
    "logo": "Logo图片",
}
FIELD_LABELS = {
    "dept": "科室",
    "name": "名称",
    "model": "型号",
    "date": "入账日期",
    "cz": "财政编号",
    "zc": "资产编号",
}


def region_label(key: str, template: dict | None = None) -> str:
    """把 ``value:dept`` 之类的元素键转成“科室”这样的界面名称。"""
    key = str(key or "").strip()
    if not key:
        return ""
    if key in REGION_LABELS:
        return REGION_LABELS[key]
    role, _, field_key = key.partition(":")
    field_key = field_key or role
    fields = (template or {}).get("fields") or []
    field = next(
        (item for item in fields if item.get("key") == field_key), None)
    if field:
        label = str(field.get("label") or "").strip()
        if label:
            return label
    return FIELD_LABELS.get(field_key, field_key)


def problem_text(problem, template: dict | None = None) -> str:
    """把一条版面问题转成界面可读文字；Logo 遮挡要带上具体字段名。"""
    if not problem:
        return ""
    title = str(problem[0])
    if title == "文字重叠":
        names = []
        for key in problem[1:3]:
            name = region_label(key, template)
            if name and name not in names:
                names.append(name)
        return f"{title}：{'、'.join(names)}" if names else title
    if title == "Logo遮挡文字":
        keys = [part.strip() for part in str(problem[1]).split("、")
                if part.strip()]
        more = any(key.endswith("等") for key in keys)
        names = []
        for key in keys:
            key = key[:-1].strip() if key.endswith("等") else key
            name = region_label(key, template)
            if name and name not in names:
                names.append(name)
        if names:
            shown = "、".join(names)
            return f"{title}：{shown}{' 等' if more else ''}"
        return title
    return title


def issue_region(problem) -> str:
    """把版面问题文本映射到可高亮的元素键。"""
    text = str(problem[0] if problem else "")
    if text.startswith("文字重叠"):
        # 高亮参与重叠的第一个元素（如 value:cz），框住它的实际占位
        return str(problem[1]) if len(problem) > 1 else "label"
    if text.startswith("二维码"):
        return "qr"
    if text.startswith("Logo"):
        return "logo"
    if text.startswith("编号区"):
        return "code"
    parts = text.split()
    if not parts:
        return "label"
    key = parts[0]
    if len(parts) > 1 and parts[1] in ("label", "value"):
        return f"{parts[1]}:{key}"
    return key


def has_logo_conflict(problems) -> bool:
    """是否存在 Logo 遮挡文字或二维码保护区的问题。"""
    return any(str(item[0]).startswith("Logo遮挡")
               for item in problems or [] if item)


def audit_rows(rows: list, template: dict, progress=None, should_stop=None,
               template_for_row=None):
    """逐行检查版式，返回存在问题的标签汇总列表。"""
    renderer = LabelRenderer(template=template)
    renderer_cache = {}
    total = len(rows)
    results = []
    for index, row in enumerate(rows, 1):
        if should_stop and should_stop():
            break
        row_template = template_for_row(row) if template_for_row else template
        signature = json.dumps(row_template, ensure_ascii=False, sort_keys=True)
        if template_for_row:
            current_renderer = renderer_cache.get(signature)
            if current_renderer is None:
                current_renderer = LabelRenderer(template=row_template)
                renderer_cache[signature] = current_renderer
        else:
            current_renderer = renderer
        problems = current_renderer.layout_audit(row)
        if problems:
            results.append({
                "row": row,
                "problems": problems,
                "text": "；".join(
                    problem_text(item, row_template) for item in problems),
            })
        if progress and (index % 25 == 0 or index == total):
            progress(index, total, len(results))
    return results
