# -*- coding: utf-8 -*-
"""筛选栏布局测试专用的 18 字段配置夹具。

测试不能依赖 label-app/filter-config.json：那是用户运行时可改的配置，
字段数量和显示顺序随时会变。这里固定 18 个可见字段（6 个文本输入、
5 个下拉单选、7 个下拉多选），顺序与历史界面截图/布局断言一致。
"""
from __future__ import annotations

FIELD_SPECS = [
    ("备注", "input"),
    ("待报", "input"),
    ("卡片编号", "input"),
    ("发票日期", "input"),
    ("原值（单价）", "input"),
    ("估值（单价）", "input"),
    ("数量", "select"),
    ("资产分类", "select"),
    ("价值类型", "select"),
    ("计量单位", "select"),
    ("使用年限（月）", "select"),
    ("归属", "multi_select"),
    ("管理部门", "multi_select"),
    ("使用部门", "multi_select"),
    ("存放地点", "multi_select"),
    ("使用状况", "multi_select"),
    ("规格型号", "multi_select"),
    ("资产分类代码", "multi_select"),
]

FIXTURE_LABELS = [label for label, _control in FIELD_SPECS]


def build_filter_config() -> dict:
    """返回一份可直接传给 sorted_fields / 写入临时配置文件的配置字典。"""
    fields = []
    for index, (label, control) in enumerate(FIELD_SPECS):
        default = [] if control == "multi_select" else ""
        fields.append({
            "source": label,
            "raw_source": label,
            "key": f"fixture_{index}",
            "label": label,
            "control": control,
            "visible": True,
            "order": (index + 1) * 10,
            "default": default,
            "required": False,
            "fuzzy": False,
            "pinyin": True,
            "option_mode": "all",
            "custom_options": [],
            "parent": None,
            "table_visible": False,
        })
    return {
        "version": 1,
        "pinyin_enabled": True,
        "page_size": 100,
        "search_fields": ["cz", "zc", "name"],
        "excel": {"sheet": "", "header_row": 0, "header_scan": 15,
                  "skip_rows": 0},
        "fields": fields,
    }
