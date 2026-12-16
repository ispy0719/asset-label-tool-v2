# -*- coding: utf-8 -*-
"""导入前预览与必填字段校验：纯逻辑，不依赖 tkinter。

只读工作表，不改文件、不改筛选配置。行号、列号都是 1 基，与 Excel 左侧行号一致：
- ``guess_header_row`` 沿用主读取逻辑的编号列识别，自动找表头；
- ``header_columns`` 把表头行变成带列号的字段候选；
- ``validate_required`` 从「表头下一行 + 跳过行数」扫到最后一行，逐格报空值。

校验只做提示，问题行不会被排除；是否继续导入由用户决定。
"""
from __future__ import annotations

import os
import re
from collections import Counter
from copy import copy
from datetime import datetime

# 复用主读取入口与单元格转文本规则，避免 xls/csv 编码、日期格式出现两套行为
from label_renderer import (_cell_text, _map_columns, _open_workbook,
                            REQUIRED_ANY)

MAX_PREVIEW_ROWS = 30
MAX_PREVIEW_COLUMNS = 80    # 表尾散落的格式列可能把 max_column 撑到上万，预览要限宽
PREVIEW_PAGE_SIZES = (30, 50, 100, 200, 500, 1000)
# 问题数据与原始数据预览共用同一组每页条数，避免两个下拉框选项不一致。
ISSUE_PAGE_SIZES = PREVIEW_PAGE_SIZES
REASON_EMPTY = "必填字段为空"
ISSUE_FILL_COLOR = "FFC7CE"


def open_sheets(path: str) -> list:
    """打开 xlsx/xlsm/csv，返回工作表列表；.xls 抛 ValueError 说明不能读。"""
    return _open_workbook(path)


def sheet_names(sheets: list) -> list:
    return [ws.title for ws in sheets]


def find_sheet(sheets: list, name: str | None):
    """按名字找工作表；找不到返回第一张，避免配置里的旧名字把窗口卡住。"""
    for ws in sheets:
        if name and ws.title == name:
            return ws
    return sheets[0] if sheets else None


def read_row(ws, row: int, max_column: int | None = None) -> list:
    """读一整行为文本列表，下标 0 对应第 1 列。"""
    last = ws.max_column if max_column is None else min(ws.max_column, max_column)
    return [_cell_text(ws.cell(row=row, column=c).value)
            for c in range(1, last + 1)]


def guess_header_row(ws, scan: int = 15) -> int | None:
    """前 scan 行里第一个含「财政编号」或「资产编号」的行；没有返回 None。"""
    for r in range(1, min(max(1, scan), ws.max_row) + 1):
        cols = _map_columns(read_row(ws, r))
        if any(f in cols for f in REQUIRED_ANY):
            return r
    return None


def has_code_column(ws, header_row: int) -> bool:
    """表头行里是否有财政编号/资产编号列——主读取流程的最低要求。"""
    cols = _map_columns(read_row(ws, header_row))
    return any(f in cols for f in REQUIRED_ANY)


def resolve_initial_header_row(ws, configured: int = 0,
                               scan: int = 15) -> tuple:
    """校验配置表头行；不可用时回退到自动识别结果。

    返回 ``(表头行, 是否回退)``。配置行如果没有列名，或没有编号表头，
    说明它很可能只是数据行，不能直接沿用。
    """
    try:
        configured = int(configured or 0)
    except (TypeError, ValueError):
        configured = 0
    configured_ok = (1 <= configured <= ws.max_row
                     and has_code_column(ws, configured))
    if configured_ok:
        return configured, False
    guessed = guess_header_row(ws, scan)
    if guessed:
        return guessed, bool(configured and guessed != configured)
    if 1 <= configured <= ws.max_row:
        return configured, False
    return 0, False


def header_columns(ws, header_row: int) -> list:
    """把表头行转成 [{'index': 列号, 'label': 显示名}]。

    空表头跳过；重名列按「列名#2」区分，保证勾选和问题记录能对上具体列。
    表头行越界或整行没有列名时抛 ValueError，让界面给出明确错误而不是静默继续。
    """
    if header_row < 1 or header_row > ws.max_row:
        raise ValueError(
            f"表头行 {header_row} 超出工作表范围（共 {ws.max_row} 行）。")
    out, used = [], set()
    names = read_row(ws, header_row, MAX_PREVIEW_COLUMNS)
    reverse_keys = {col: key for key, col in _map_columns(names).items()}
    # 与预览限宽一致，忽略表尾孤立格式单元格撑出来的远列。
    for index, name in enumerate(names, 1):
        if not name:
            continue
        label, n = name, 1
        while label in used:
            n += 1
            label = f"{name}#{n}"
        used.add(label)
        out.append({"index": index, "label": label,
                    "key": reverse_keys.get(index)})
    if not out:
        raise ValueError(f"第 {header_row} 行没有列名，请选择真正的表头行。")
    return out


def preview_grid(ws, limit: int = MAX_PREVIEW_ROWS) -> dict:
    """前 limit 行的原始数据（不跳过任何行），带 Excel 行号。

    列数限到 MAX_PREVIEW_COLUMNS，避免表尾空格式把界面撑出上万个列。
    """
    last = min(max(1, limit), ws.max_row)
    width = min(ws.max_column, MAX_PREVIEW_COLUMNS)
    return {
        "max_column": width,
        "clipped": ws.max_column > width,
        "rows": [(r, read_row(ws, r, width)) for r in range(1, last + 1)],
    }


def preview_page(ws, page: int = 1, page_size=30,
                 max_columns: int = MAX_PREVIEW_COLUMNS) -> dict:
    """按页读取预览数据；``page_size=None`` 表示全部行。"""
    total = max(0, ws.max_row)
    width = min(ws.max_column, max_columns)
    if page_size in (None, 0, "", "全部"):
        size, pages, page = total or 1, 1, 1
        start, end = 1, total
    else:
        size = max(1, int(page_size))
        pages = max(1, (total + size - 1) // size)
        try:
            page = int(page)
        except (TypeError, ValueError):
            page = 1
        page = max(1, min(pages, page))
        start = (page - 1) * size + 1
        end = min(total, start + size - 1)
    rows = [(r, read_row(ws, r, width))
            for r in range(start, end + 1)] if total else []
    return {
        "max_column": width,
        "clipped": ws.max_column > width,
        "rows": rows,
        "page": page,
        "pages": pages,
        "page_size": size,
        "total_rows": total,
        "start_row": start if rows else 0,
        "end_row": end if rows else 0,
    }


def data_region_end(ws, header_row: int) -> int:
    """数据区最后一行：最后一个「财政编号/资产编号」非空的行。

    这是识别表尾的保守办法：数据行至少有一个编号，而「制表人」「备注」
    「合计」这类表尾行通常两个编号都为空。识别不出来（表头没有编号列）
    时返回 ``ws.max_row``，保持原行为，绝不强行排除可能是真实数据的行。
    """
    header_row = int(header_row)
    try:
        columns = header_columns(ws, header_row)
    except ValueError:
        return ws.max_row
    key_indexes = [c["index"] for c in columns
                   if c.get("key") in ("cz", "zc")]
    if not key_indexes:
        return ws.max_row
    for row in range(ws.max_row, header_row, -1):
        for index in key_indexes:
            if _cell_text(ws.cell(row=row, column=index).value):
                return row
    return header_row


def validate_required(ws, header_row: int, skip_rows: int,
                      columns: list, data_end: int | None = None) -> dict:
    """扫描表头之后的数据，逐条记录勾选字段的空值。

    ``columns`` 只用到 index/label；为空表示没有必填要求，只统计行数。
    「数据行数」只算扫描范围内至少有一个非空单元格的行，表尾空行不虚增统计。
    同一行多个字段为空会分别生成一条记录；两条编号都为空的行同样参与校验。

    只读表头里实际有名字的列（外加勾选列），不按 max_column 全宽扫，
    这样表尾有散落格式列时也不会拖慢校验。

    扫描范围止于 ``data_region_end``（数据区最后一行）：表尾/说明/合计行
    不参与必填校验，也不会被误报成问题行。``data_end`` 可显式指定以复现
    旧口径。
    """
    header_cols = header_columns(ws, header_row)    # 先校验表头，错误直接抛出
    start = header_row + 1 + max(0, int(skip_rows or 0))
    if data_end is None:
        last_row = data_region_end(ws, header_row)
    else:
        last_row = max(0, min(int(data_end), ws.max_row))
    if last_row < start - 1:
        last_row = start - 1
    by_index = {c["index"]: c["label"] for c in columns or []}
    probe = sorted({c["index"] for c in header_cols} | set(by_index))
    issues, data_rows = [], 0
    for r in range(start, last_row + 1):
        values = {i: _cell_text(ws.cell(row=r, column=i).value) for i in probe}
        if not any(values.values()):
            continue
        data_rows += 1
        for index, label in by_index.items():
            if not values.get(index, ""):
                issues.append({"row": r, "field": label,
                               "value": values.get(index, ""),
                               "reason": REASON_EMPTY})
    return {
        "data_rows": data_rows,
        "issue_rows": len({i["row"] for i in issues}),
        "issue_count": len(issues),
        "issues": issues,
        "start_row": start,
        "end_row": last_row,
        "footer_rows": max(0, ws.max_row - last_row),
    }


def filter_valid_rows(rows: list, issues: list) -> tuple:
    """按问题行号过滤数据，返回 (合格行, 被排除行号集合)。"""
    excluded = {int(it["row"]) for it in issues or []}
    kept = [r for r in rows or [] if r.get("row") not in excluded]
    return kept, excluded


def paginate_issues(issues: list, page: int = 1, page_size=100) -> dict:
    """校验问题分页；``page_size=None`` 表示全部。"""
    total = len(issues or [])
    if page_size in (None, 0, "", "全部"):
        size, pages, page = total or 1, 1, 1
        start, end = 0, total
    else:
        size = max(1, int(page_size))
        pages = max(1, (total + size - 1) // size)
        try:
            page = int(page)
        except (TypeError, ValueError):
            page = 1
        page = max(1, min(pages, page))
        start = (page - 1) * size
        end = min(total, start + size)
    return {
        "items": list(issues or [])[start:end],
        "page": page,
        "pages": pages,
        "total": total,
        "page_size": size,
    }


def _safe_sheet_title(name: str) -> str:
    """清理 Excel 不允许的工作表字符，并限制为 31 个字符。"""
    return re.sub(r"[\\/*?:\[\]]", "_", name or "问题数据")[:31] or "问题数据"


def _copy_csv_sheet_as_workbook(source_path: str, sheet_name: str):
    """把 CSV 转成可导出的工作簿，避免因为 CSV 没有工作表而无法写说明页。"""
    from openpyxl import Workbook
    sheets = open_sheets(source_path)
    source = find_sheet(sheets, sheet_name)
    if source is None:
        raise ValueError(f"找不到工作表：{sheet_name}")
    wb = Workbook()
    ws = wb.active
    ws.title = _safe_sheet_title(sheet_name)
    for row in range(1, source.max_row + 1):
        for column in range(1, source.max_column + 1):
            ws.cell(row=row, column=column,
                    value=source.cell(row=row, column=column).value)
    return wb, ws


def _load_export_workbook(source_path: str, sheet_name: str):
    """载入原表并只保留目标工作表；CSV 则转换成一个新的工作表。"""
    ext = os.path.splitext(source_path)[1].lower()
    if ext == ".csv":
        return _copy_csv_sheet_as_workbook(source_path, sheet_name)
    from openpyxl import load_workbook
    wb = load_workbook(source_path)
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"找不到工作表：{sheet_name}")
    for ws in list(wb.worksheets):
        if ws.title != sheet_name:
            wb.remove(ws)
    return wb, wb[sheet_name]


def _insert_column(ws, index: int = 1) -> None:
    """插列并手工迁移合并单元格。

    openpyxl 的 ``insert_cols`` 只移动单元格值，不会同步迁移合并范围：
    合并区留在原列时，锚点值会被搬到右边，保存后再打开就被 Excel 丢弃。
    """
    merges = list(ws.merged_cells.ranges)
    for merged in merges:
        ws.unmerge_cells(str(merged))
    ws.insert_cols(index)
    for merged in merges:
        min_col, max_col = merged.min_col, merged.max_col
        if min_col >= index:
            min_col += 1
        if max_col >= index:
            max_col += 1
        ws.merge_cells(start_row=merged.min_row, start_column=min_col,
                       end_row=merged.max_row, end_column=max_col)


def _snapshot_rows(ws, rows, width: int) -> dict:
    """把若干行连同值、样式、行高等抄到内存，稍后按新行号写回。"""
    snap = {}
    for row in rows:
        cells = []
        for column in range(1, width + 1):
            cell = ws.cell(row=row, column=column)
            cells.append((cell.value, copy(cell._style)))
        dim = ws.row_dimensions[row]
        snap[row] = (cells, dim.height, dim.hidden)
    return snap


def _write_row(ws, target: int, cells: list, height, hidden, width: int) -> None:
    for column in range(1, width + 1):
        cell = ws.cell(row=target, column=column)
        value, style = cells[column - 1]
        cell.value = value
        cell._style = copy(style)
    dim = ws.row_dimensions[target]
    dim.height = height
    dim.hidden = hidden


def _compact_data_region(ws, header_row: int, keep_rows, data_end=None) -> dict:
    """只压缩「数据区」：保留指定行，表尾/页脚/说明行原样留在底部。

    旧实现把表头以下所有非保留行统统删掉，连「制表人」「备注」「合计」
    一起删除（P2-6）。这里改成：
    1. 数据区 = 表头下一行 .. ``data_end``（默认按编号列识别）；
    2. 只把保留行搬到表头下方，其余数据行丢弃；
    3. 数据区以下的表尾行按原顺序、原样式、原行高接到保留行之后；
    4. 合并单元格按新行号重建，列宽、纸张设置等不动。

    返回 ``{原行号: 新行号}``，供调用方定位插入的辅助列。
    """
    header_row = int(header_row)
    last_row = ws.max_row
    if data_end is None:
        end = data_region_end(ws, header_row)
    else:
        end = max(header_row, min(int(data_end), last_row))
    keep = sorted({int(r) for r in keep_rows or ()
                   if header_row < int(r) <= end})
    if not keep:
        return {}

    width = ws.max_column
    footer = list(range(end + 1, last_row + 1))
    snap = _snapshot_rows(ws, keep + footer, width)
    merges = [m for m in list(ws.merged_cells.ranges)
              if m.min_row > header_row]
    for merged in merges:
        ws.unmerge_cells(str(merged))

    mapping = {src: header_row + 1 + index
               for index, src in enumerate(keep)}
    footer_start = header_row + 1 + len(keep)
    for index, src in enumerate(footer):
        mapping[src] = footer_start + index

    # 目标行号始终不大于源行号，按目标顺序写回不会覆盖未抄出的数据。
    for src, target in sorted(mapping.items(), key=lambda item: item[1]):
        cells, height, hidden = snap[src]
        _write_row(ws, target, cells, height, hidden, width)

    new_last = header_row + len(keep) + len(footer)
    if last_row > new_last:
        ws.delete_rows(new_last + 1, last_row - new_last)
        for row in range(new_last + 1, last_row + 1):
            ws.row_dimensions.pop(row, None)

    ref = ws.auto_filter.ref
    if ref:
        from openpyxl.utils import get_column_letter, range_boundaries
        min_col, min_row, max_col, orig_max_row = range_boundaries(ref)
        # 原筛选只框住表头时保持原样，不擅自把范围扩到数据区；
        # 数据区筛选范围只到最后一个保留的数据行，不含表尾。
        if orig_max_row > min_row:
            data_last = header_row + len(keep)
            ws.auto_filter.ref = (
                f"{get_column_letter(min_col)}{min_row}:"
                f"{get_column_letter(max_col)}{max(data_last, min_row)}")

    for merged in merges:
        rows = list(range(merged.min_row, merged.max_row + 1))
        if any(row not in mapping for row in rows):
            continue
        new_rows = [mapping[row] for row in rows]
        if new_rows != list(range(new_rows[0], new_rows[-1] + 1)):
            continue
        ws.merge_cells(start_row=new_rows[0], start_column=merged.min_col,
                       end_row=new_rows[-1], end_column=merged.max_col)
    return mapping


def _delete_unkept_rows(ws, header_row: int, issue_rows: set,
                        data_end=None):
    """只删除数据区内校验通过的行；表尾/说明行原样保留。"""
    _compact_data_region(ws, header_row, issue_rows, data_end)


def _highlight_issue_cells(ws, header_row: int, issue_rows: list,
                           issues: list, column_indexes: dict):
    """给校验失败的具体单元格加浅红底色，不整行染色。"""
    from openpyxl.styles import PatternFill

    fill = PatternFill("solid", fgColor=ISSUE_FILL_COLOR)
    output_rows = {
        row: header_row + 1 + index
        for index, row in enumerate(issue_rows)
    }
    for issue in issues or []:
        source_column = column_indexes.get(issue.get("field"))
        output_row = output_rows.get(int(issue["row"]))
        if not source_column or not output_row:
            continue
        # 首列插入“原始 Excel 行号”后，原字段整体右移一列。
        ws.cell(row=output_row, column=source_column + 1).fill = fill


def _add_issue_description(wb, source_path: str, sheet_name: str,
                           header_row: int, issue_rows: list, issues: list,
                           summary: dict | None, required_fields: list):
    """在工作簿第一张表写明来源、统计口径和原始行号位置。"""
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    base = "问题数据说明"
    title = base
    n = 1
    while title in wb.sheetnames:
        n += 1
        title = f"{base}{n}"
    desc = wb.create_sheet(title, 0)
    desc.sheet_view.showGridLines = False
    desc.merge_cells("A1:D1")
    desc["A1"] = "问题数据导出说明"
    desc["A1"].font = Font(name="微软雅黑", size=16, bold=True, color="FFFFFF")
    desc["A1"].fill = PatternFill("solid", fgColor="C00000")
    desc["A1"].alignment = Alignment(horizontal="center", vertical="center")
    desc.row_dimensions[1].height = 30

    summary = summary or {}
    issue_counts = Counter((it.get("field") or "未命名字段")
                           for it in issues or [])
    detail_rows = [
        ("原始文件", os.path.basename(source_path)),
        ("来源工作表", sheet_name),
        ("导出时间", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("表头行", header_row),
        ("扫描数据范围",
         f"{summary.get('start_row', '')}–{summary.get('end_row', '')}"),
        ("扫描数据行数", summary.get("data_rows", "")),
        ("问题行数", len(issue_rows)),
        ("问题条数", len(issues or [])),
        ("必填字段", "、".join(required_fields or []) or "未选择"),
        ("筛选规则", "只保留必填字段存在空值的问题行，校验通过的数据行已删除。"),
        ("异常标记", "数据工作表中浅红色底色的单元格，"
                     "表示该单元格未通过本次必填校验。"),
        ("行号说明",
         "下方工作表的首列“原始 Excel 行号”对应原文件中的真实行号。"),
        ("原文件说明", "原始文件未被修改；本文件是单独生成的问题数据副本。"),
    ]
    for row, (label, value) in enumerate(detail_rows, 3):
        desc.cell(row, 1, label).font = Font(name="微软雅黑", bold=True)
        desc.cell(row, 1).fill = PatternFill("solid", fgColor="FCE4D6")
        desc.merge_cells(start_row=row, start_column=2,
                         end_row=row, end_column=4)
        cell = desc.cell(row, 2, value)
        cell.alignment = Alignment(wrap_text=True, vertical="top")

    start = 3 + len(detail_rows) + 1
    desc.cell(start, 1, "字段问题统计").font = Font(
        name="微软雅黑", size=12, bold=True)
    desc.cell(start + 1, 1, "字段名")
    desc.cell(start + 1, 2, "问题条数")
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for cell in desc[start + 1][:2]:
        cell.font = Font(name="微软雅黑", bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4472C4")
        cell.border = border
    for row, (field, count) in enumerate(issue_counts.items(), start + 2):
        desc.cell(row, 1, field).border = border
        desc.cell(row, 2, count).border = border

    desc.column_dimensions["A"].width = 20
    desc.column_dimensions["B"].width = 28
    desc.column_dimensions["C"].width = 20
    desc.column_dimensions["D"].width = 20
    desc.freeze_panes = "A3"


def export_issue_workbook(output_path: str, source_path: str, sheet_name: str,
                          header_row: int, issues: list,
                          summary: dict | None = None,
                          required_fields: list | None = None) -> int:
    """导出问题数据工作簿，第一个工作表为说明，后续保留原表问题行。

    这是「导入校验」窗口的问题数据导出，会插入原始行号列并重建说明页。
    「打印后未审核通过标签」副本走 export_unapproved_rows_workbook，
    那条路径要求保持原表列结构与版式，两者不要混用。
    """
    if os.path.splitext(output_path)[1].lower() != ".xlsx":
        raise ValueError("问题数据必须导出为 .xlsx 文件。")
    if os.path.abspath(output_path) == os.path.abspath(source_path):
        raise ValueError("导出文件不能覆盖原始文件，请换一个文件名。")
    issue_rows = sorted({int(it["row"]) for it in issues or []})
    if not issue_rows:
        raise ValueError("当前没有可导出的问题行。")
    if not 1 <= int(header_row) < 1048576:
        raise ValueError(f"表头行无效：{header_row}")

    from openpyxl.styles import Alignment
    from openpyxl.utils import get_column_letter
    wb, ws = _load_export_workbook(source_path, sheet_name)
    if int(header_row) > ws.max_row:
        raise ValueError(f"表头行 {header_row} 超出工作表范围。")
    column_indexes = {
        column["label"]: column["index"]
        for column in header_columns(ws, int(header_row))
    }
    # 表尾/说明行不算问题行：只导出数据区内的问题行，表尾原样留在副本底部。
    end_row = data_region_end(ws, int(header_row))
    issue_rows = [row for row in issue_rows if int(header_row) < row <= end_row]
    if not issue_rows:
        raise ValueError("当前没有可导出的问题行。")
    kept = set(issue_rows)
    issues = [it for it in (issues or []) if int(it["row"]) in kept]
    _delete_unkept_rows(ws, int(header_row), kept, data_end=end_row)

    _insert_column(ws, 1)
    header = ws.cell(row=header_row, column=1)
    original_header = ws.cell(row=header_row, column=2)
    if original_header.has_style:
        header._style = copy(original_header._style)
    header.value = "原始 Excel 行号"
    for current_row, original_row in enumerate(issue_rows, header_row + 1):
        cell = ws.cell(row=current_row, column=1, value=original_row)
        source_cell = ws.cell(row=current_row, column=2)
        if source_cell.has_style:
            cell._style = copy(source_cell._style)
        cell.alignment = Alignment(horizontal="center", vertical="center")

    _highlight_issue_cells(ws, int(header_row), issue_rows, issues,
                           column_indexes)
    ws.column_dimensions["A"].width = 18
    ws.freeze_panes = f"A{header_row + 1}"
    ws.auto_filter.ref = (
        f"A{header_row}:{get_column_letter(ws.max_column)}"
        f"{header_row + len(issue_rows)}")
    _add_issue_description(wb, source_path, sheet_name, header_row,
                           issue_rows, issues, summary, required_fields or [])
    wb.active = 0
    wb.save(output_path)
    return len(issue_rows)


# ---------------------------------------------------------------- 打印后副本 --
# 打印（或生成 PDF）成功后，把本次因审核未通过而实际跳过的行复制成原版格式的
# 工作簿副本，交人工处理。与上面的问题数据导出不同：这里**不插入行号列**，
# 保持原表列结构，另加一张「原始行号对照」表。

UNAPPROVED_SUFFIX = "标签未审核通过"
UNAPPROVED_MAP_SHEET = "原始行号对照"
# Windows 文件名非法字符 + 控制字符；冒号也顺带挡掉盘符误用。
_INVALID_FILENAME = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
DEFAULT_UNAPPROVED_REASON = "标签样式或版式审核未通过"


def sanitize_filename_part(text: str) -> str:
    """过滤 Windows 非法字符，去掉首尾空白和结尾的点（Windows 不允许）。"""
    cleaned = _INVALID_FILENAME.sub("_", str(text or ""))
    cleaned = cleaned.strip().rstrip(". ").strip()
    return cleaned or "未命名"


def unapproved_export_path(source_path: str, now=None,
                           suffix: str = UNAPPROVED_SUFFIX) -> str:
    """生成不覆盖历史的副本路径：原文件主名 + suffix.xlsx，同目录。

    - 基名空闲：直接使用熟悉基名，便于人工查找；
    - 基名已存在：追加 ``_YYYYMMDD-HHMMSS``；同一秒仍冲突再追加 ``_2``、``_3``；
    - 任何情况下都不等于原始文件路径。
    """
    folder = os.path.dirname(os.path.abspath(source_path))
    base = os.path.splitext(os.path.basename(source_path))[0]
    stem = sanitize_filename_part(base) + sanitize_filename_part(suffix)
    source_abs = os.path.abspath(source_path)

    def taken(path: str) -> bool:
        return os.path.exists(path) or os.path.abspath(path) == source_abs

    candidate = os.path.join(folder, stem + ".xlsx")
    if not taken(candidate):
        return candidate
    stamp = (now or datetime.now()).strftime("%Y%m%d-%H%M%S")
    candidate = os.path.join(folder, f"{stem}_{stamp}.xlsx")
    index = 1
    while taken(candidate):
        index += 1
        candidate = os.path.join(folder, f"{stem}_{stamp}_{index}.xlsx")
    return candidate


def _normalize_unapproved_rows(problem_rows: list) -> list:
    """按原始行号合并去重问题行，返回按行号升序的记录列表。"""
    merged, order = {}, []
    for item in problem_rows or []:
        item = item or {}
        try:
            row = int(item.get("row") or 0)
        except (TypeError, ValueError):
            continue
        if row <= 0:
            continue
        text = _cell_text(item.get("issues")) or DEFAULT_UNAPPROVED_REASON
        entry = merged.get(row)
        if entry is None:
            entry = {
                "row": row,
                "cz": _cell_text(item.get("cz")),
                "zc": _cell_text(item.get("zc")),
                "name": _cell_text(item.get("name")),
                "issues": [],
            }
            merged[row] = entry
            order.append(row)
        if text not in entry["issues"]:
            entry["issues"].append(text)
    return [dict(merged[row], issues="；".join(merged[row]["issues"]))
            for row in sorted(order)]


def _load_full_workbook(source_path: str, sheet_name: str):
    """载入原表并保留全部工作表；CSV 则转成一个新的工作表。"""
    ext = os.path.splitext(source_path)[1].lower()
    if ext == ".csv":
        return _copy_csv_sheet_as_workbook(source_path, sheet_name)
    from openpyxl import load_workbook
    wb = load_workbook(source_path)
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"找不到工作表：{sheet_name}")
    return wb, wb[sheet_name]


def _filter_data_rows(ws, header_row: int, keep_rows: list,
                      data_end=None) -> dict:
    """只保留指定数据行，表头及表尾/说明行原样不动。

    用「逐格搬到表头下方」代替直接 ``delete_rows``：openpyxl 删行不会迁移
    行高和合并单元格，搬移能保住保留行的样式、行高与合并范围。
    数据区以外的行（表尾、制表人、备注、合计）不参与筛选，也不会被删除。
    """
    return _compact_data_region(ws, header_row, keep_rows, data_end)


def _add_unapproved_map_sheet(wb, rows: list) -> None:
    """新增「原始行号对照」表：行号、两个编号、名称和审核问题。"""
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    title = UNAPPROVED_MAP_SHEET
    n = 1
    while title in wb.sheetnames:
        n += 1
        title = f"{UNAPPROVED_MAP_SHEET}{n}"
    ws = wb.create_sheet(title)
    headers = ["原始 Excel 行号", "财政编号", "资产编号", "资产名称", "审核问题"]
    widths = [16, 20, 24, 28, 46]
    ws.append(headers)
    for row in rows:
        ws.append([row["row"], row["cz"], row["zc"], row["name"], row["issues"]])
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for cell in ws[1]:
        cell.font = Font(name="微软雅黑", bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="C00000")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    for line in ws.iter_rows(min_row=2):
        for cell in line:
            cell.border = border
            cell.alignment = Alignment(
                vertical="top", wrap_text=cell.column == len(headers))
    for index, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(index)].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:E{ws.max_row}"


def _fit_column_widths(ws) -> None:
    """CSV 转出来的表没有列宽信息，按内容粗略设置，便于人工查看。"""
    from openpyxl.utils import get_column_letter
    for column in range(1, min(ws.max_column, 60) + 1):
        longest = 0
        for row in range(1, ws.max_row + 1):
            text = _cell_text(ws.cell(row=row, column=column).value)
            longest = max(longest, min(len(text), 60))
        if longest:
            ws.column_dimensions[get_column_letter(column)].width = \
                min(60, max(8, longest + 2))


def export_unapproved_rows_workbook(output_path: str, source_path: str,
                                    sheet_name: str, header_row: int,
                                    problem_rows: list) -> dict:
    """生成「标签未审核通过」副本，返回 ``{'path': 绝对路径, 'count': 行数}``。

    ``problem_rows`` 每项含 ``row/cz/zc/name/issues``，同号自动合并去重。
    没有可导出的行时返回 count=0 且不写文件。
    """
    if os.path.splitext(output_path)[1].lower() != ".xlsx":
        raise ValueError("未审核通过标签副本必须保存为 .xlsx 文件。")
    if os.path.abspath(output_path) == os.path.abspath(source_path):
        raise ValueError("导出文件不能覆盖原始文件，请换一个文件名。")
    if os.path.exists(output_path):
        # 唯一文件名由 unapproved_export_path 负责；这里再兜底，绝不静默覆盖旧副本。
        raise ValueError("目标副本已存在，为避免覆盖历史记录请换一个文件名。")
    rows = _normalize_unapproved_rows(problem_rows)
    if not rows:
        return {"path": "", "count": 0}
    header_row = int(header_row or 0)
    if not 1 <= header_row < 1048576:
        raise ValueError(f"表头行无效：{header_row}")

    wb, ws = _load_full_workbook(source_path, sheet_name)
    if header_row > ws.max_row:
        raise ValueError(f"表头行 {header_row} 超出工作表范围。")
    header_columns(ws, header_row)                 # 表头不合法直接抛错
    # 行号越界、落在表头及以上或表尾的编号都不是数据行（文件已被改过）。
    end_row = data_region_end(ws, header_row)
    rows = [row for row in rows if header_row < row["row"] <= end_row]
    if not rows:
        return {"path": "", "count": 0}
    _filter_data_rows(ws, header_row, [r["row"] for r in rows],
                      data_end=end_row)
    if os.path.splitext(source_path)[1].lower() == ".csv":
        _fit_column_widths(ws)
    _add_unapproved_map_sheet(wb, rows)
    wb.save(output_path)
    return {"path": os.path.abspath(output_path), "count": len(rows)}

PROBLEM_ANALYSIS_HEADER = "问题分析"


def _unhide_all_rows(workbook) -> None:
    """取消导出表所有工作表的隐藏行，避免原表隐藏行状态带进结果。"""
    for sheet in workbook.worksheets:
        for dim in sheet.row_dimensions.values():
            dim.hidden = False
            dim.collapsed = False


def export_problem_rows_with_analysis_workbook(
        output_path: str, source_path: str, sheet_name: str, header_row: int,
        problem_rows: list, analysis_header: str = PROBLEM_ANALYSIS_HEADER
) -> dict:
    """导出问题数据：保留原表模板/样式，只留问题行并追加「问题分析」列。

    与 ``export_unapproved_rows_workbook`` 不同：不新增「原始行号对照」表，
    而是在原表最后一个字段后新增一列，填写每行资产不能生成标签的原因。
    返回 ``{'path': 绝对路径, 'count': 行数}``；没有可导出行时 count=0。
    """
    from copy import copy as _copy
    from openpyxl.styles import Alignment
    from openpyxl.utils import get_column_letter

    if os.path.splitext(output_path)[1].lower() != ".xlsx":
        raise ValueError("问题数据表格必须保存为 .xlsx 文件。")
    if os.path.abspath(output_path) == os.path.abspath(source_path):
        raise ValueError("导出文件不能覆盖原始文件，请换一个文件名。")
    if os.path.exists(output_path):
        raise ValueError("目标文件已存在，为避免覆盖历史记录请换一个文件名。")
    rows = _normalize_unapproved_rows(problem_rows)
    if not rows or not str(analysis_header or "").strip():
        return {"path": "", "count": 0}
    header_row = int(header_row or 0)
    if not 1 <= header_row < 1048576:
        raise ValueError(f"表头行无效：{header_row}")

    wb, ws = _load_full_workbook(source_path, sheet_name)
    if header_row > ws.max_row:
        raise ValueError(f"表头行 {header_row} 超出工作表范围。")
    header_columns(ws, header_row)                 # 表头不合法直接抛错
    end_row = data_region_end(ws, header_row)
    rows = [row for row in rows if header_row < row["row"] <= end_row]
    if not rows:
        return {"path": "", "count": 0}
    _filter_data_rows(ws, header_row, [r["row"] for r in rows],
                      data_end=end_row)
    if os.path.splitext(source_path)[1].lower() == ".csv":
        _fit_column_widths(ws)

    # 在原表最后一列后追加「问题分析」列，表头/单元格样式沿用原表。
    analysis_col = ws.max_column + 1
    header_cell = ws.cell(row=header_row, column=analysis_col,
                          value=str(analysis_header).strip())
    prev_header = ws.cell(row=header_row, column=analysis_col - 1)
    if prev_header.has_style:
        header_cell._style = _copy(prev_header._style)
    header_cell.alignment = Alignment(
        horizontal="center", vertical="center", wrap_text=True)
    for offset, row in enumerate(rows, 1):
        excel_row = header_row + offset
        cell = ws.cell(row=excel_row, column=analysis_col,
                       value=row["issues"])
        prev_cell = ws.cell(row=excel_row, column=analysis_col - 1)
        if prev_cell.has_style:
            cell._style = _copy(prev_cell._style)
        cell.alignment = Alignment(vertical="top", wrap_text=True)
    ws.column_dimensions[get_column_letter(analysis_col)].width = 60
    _unhide_all_rows(wb)
    wb.save(output_path)
    return {"path": os.path.abspath(output_path), "count": len(rows)}
