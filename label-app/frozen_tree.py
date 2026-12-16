# -*- coding: utf-8 -*-
"""共享冻结表格组件：左侧冻结区 + 右侧滚动区，表头带冻结按钮和列宽拖拽。

设计要点
--------
- 两个 ``ttk.Treeview``（冻结区 / 滚动区）共用一份行的显示数据，
  行数、行高、选中、焦点、双击和纵向滚动全部同步；业务状态仍由调用方持有，
  组件只缓存「当前这一屏行的显示值」，不复制业务数据。
- 表头由组件自绘（不再是 Treeview 原生表头）：字段名固定左对齐，列内右侧有
  一个 18×18 的窗格图标按钮，点击在「冻结 / 解冻」之间切换；图标只用线条和
  色块绘制，不显示任何文字；图标右缘与列宽手柄保留 6px 间距，表头右边缘
  7px 是可拖动的列宽手柄。
- 冻结列按原字段相对顺序排在左侧，解冻后回到原字段顺序；冻结/解冻只重排
  显示，不清空选择、不换页、不重新过滤。
- 列宽记录在组件内（按列 id），刷新、翻页、切换页大小后保持。

本模块只做表格显示与交互，不含任何筛选、导入、审核或打印业务判断。
"""
from __future__ import annotations

import tkinter as tk
from contextlib import contextmanager
from tkinter import font as tkfont
from tkinter import ttk

import ui_theme
import ui_controls
from ui_tooltip import attach_tooltip

HEADER_HEIGHT = 34        # 表头条高度：与 34px 控件规格一致
CHIP_SIZE = 18            # 表头冻结图标：18×18 窗格图形，不含文字
CHIP_GAP = 4              # 字段名与图标之间的最小间距
CHIP_RIGHT_GAP = 6        # 图标右缘与列宽手柄之间的固定间距
CELL_PAD_X = 6
GRIP_LINE = 2             # 列宽手柄分隔线的宽度
GRIP_PX = 7               # 表头右边缘可拖动列宽的宽度
MIN_COLUMN_WIDTH = 24
MAX_COLUMN_WIDTH = 900


# --------------------------------------------------------------- 纯逻辑 ----
class Column:
    """一列的显示定义；与业务无关，只描述表头文字、宽度和伸缩。"""

    __slots__ = ("id", "heading", "width", "anchor", "stretch", "minwidth")

    def __init__(self, cid, heading="", width=120, anchor="w",
                 stretch=False, minwidth=MIN_COLUMN_WIDTH):
        self.id = str(cid)
        self.heading = str(heading)
        self.width = int(width)
        self.anchor = anchor
        self.stretch = bool(stretch)
        self.minwidth = int(minwidth)

    def copy(self) -> "Column":
        return Column(self.id, self.heading, self.width, self.anchor,
                      self.stretch, self.minwidth)


def normalize_columns(columns) -> list[Column]:
    """接受 Column 或 (id, 表头, 宽度[, 对齐[, 伸缩]]) 元组。"""
    result: list[Column] = []
    for item in columns or ():
        if isinstance(item, Column):
            result.append(item.copy())
            continue
        seq = list(item)
        cid, heading, width = seq[0], seq[1], seq[2]
        anchor = seq[3] if len(seq) > 3 else "w"
        stretch = seq[4] if len(seq) > 4 else False
        result.append(Column(cid, heading, width, anchor, stretch))
    return result


def freeze_order(ids, frozen) -> tuple[list[str], list[str]]:
    """冻结列按原相对顺序排前，其余列按原相对顺序排后。"""
    ids = list(ids)
    frozen = set(frozen or ())
    front = [cid for cid in ids if cid in frozen]
    back = [cid for cid in ids if cid not in frozen]
    return front, back


def clamp_width(value: int, minimum: int,
                maximum: int = MAX_COLUMN_WIDTH) -> int:
    return max(int(minimum), min(int(maximum), int(value)))


# ------------------------------------------------------------- 冻结图标 ----
class _FreezeChip(tk.Canvas):
    """表头冻结图标：18×18 窗格图形，不显示任何文字。

    未冻结画灰色窗格线；已冻结改用砖红窗格线 + 砖红浅底，
    状态一眼可辨。悬停 / 按下只换底板色，不改变图形位置。
    """

    def __init__(self, master, command=None):
        super().__init__(master, width=CHIP_SIZE, height=CHIP_SIZE, bd=0,
                         highlightthickness=0, background=ui_theme.SUNKEN,
                         cursor="hand2", takefocus=0)
        self._command = command
        self._frozen = False
        self._hover = False
        self._pressed = False
        self.bind("<Enter>", self._on_enter, add="+")
        self.bind("<Leave>", self._on_leave, add="+")
        self.bind("<ButtonPress-1>", self._on_press, add="+")
        self.bind("<ButtonRelease-1>", self._on_release, add="+")
        self._draw()

    @property
    def frozen(self) -> bool:
        return self._frozen

    def set_frozen(self, flag: bool):
        flag = bool(flag)
        if flag != self._frozen:
            self._frozen = flag
            self._draw()

    def _on_enter(self, _event=None):
        self._hover = True
        self._draw()

    def _on_leave(self, _event=None):
        self._hover = False
        self._pressed = False
        self._draw()

    def _on_press(self, _event=None):
        self._pressed = True
        self._draw()

    def _on_release(self, event=None):
        pressed, self._pressed = self._pressed, False
        inside = bool(event is not None
                      and 0 <= int(event.x) < CHIP_SIZE
                      and 0 <= int(event.y) < CHIP_SIZE)
        self._hover = inside
        self._draw()
        if pressed and inside and callable(self._command):
            self._command()

    def _draw(self):
        self.delete("all")
        if self._pressed:
            bg = ui_theme.SELECT_BG
        elif self._hover:
            bg = ui_theme.SELECT_ACTIVE
        else:
            bg = ui_theme.SUNKEN
        self.configure(background=bg)

        line = ui_theme.BRICK if self._frozen else ui_theme.INK_MUTED
        pane_fill = ui_theme.BRICK_TINT if self._frozen else ""
        left, top, right, bottom = 2, 3, 15, 14
        split_x, split_y = 6, 6
        self.create_rectangle(left, top, right, bottom, fill=pane_fill,
                              outline=line, tags="pane")
        self.create_line(left + 1, split_y, right - 1, split_y, fill=line,
                         tags="grid")
        self.create_line(split_x, top + 1, split_x, bottom - 1, fill=line,
                         tags="grid")


# ------------------------------------------------------------- 表头单元 ----
class _HeaderCell(tk.Frame):
    """一个表头单元格：左对齐字段名 + 列内右对齐冻结图标 + 右侧列宽手柄。"""

    def __init__(self, master, owner: "FrozenTreeview", column: Column):
        super().__init__(master, background=ui_theme.SUNKEN, bd=0,
                         highlightthickness=0)
        self.owner = owner
        self.cid = column.id
        self.column = column
        self._width = int(column.width)

        self.label = ttk.Label(self, text=column.heading, style="Head.TLabel",
                               anchor="w", borderwidth=0)
        self.chip = _FreezeChip(self, command=self._toggle)
        self.grip = tk.Frame(self, width=1, background=ui_theme.BORDER_STRONG,
                             bd=0, highlightthickness=0)
        self.bottom = tk.Frame(self, height=1, background=ui_theme.BORDER_STRONG,
                               bd=0, highlightthickness=0)

        for widget in (self, self.label):
            widget.bind("<ButtonPress-1>", self._on_press)
            widget.bind("<B1-Motion>", self._on_motion)
            widget.bind("<ButtonRelease-1>", self._on_release)
            widget.bind("<Motion>", self._on_hover)

    # -- 冻结按钮 --
    def _toggle(self):
        self.owner.toggle_freeze(self.cid)

    def refresh(self, frozen: bool):
        """按冻结状态刷新图标与悬浮说明；图标不带任何文字。"""
        self.chip.set_frozen(frozen)
        name = self.column.heading or self.column.id
        tip = (f"「{name}」已冻结：固定在表格左侧，横向滚动时保持可见。"
               f"点击解冻，这一列回到原字段顺序。"
               if frozen else
               f"冻结「{name}」列：点击后固定在表格左侧，"
               f"横向滚动时这一列保持可见；可同时冻结多列。")
        attach_tooltip(self.chip, tip, wraplength=260)
        holder = getattr(self.chip, "_hover_tip", None)
        if holder is not None:
            holder.text = tip

    # -- 几何 --
    def resize(self, width: int):
        self._width = int(width)
        self.place_configure(width=self._width, height=HEADER_HEIGHT)
        # 冻结图标在列内右对齐，固定在列宽手柄左侧 6px 处；
        # 字段名可用宽度止于图标左侧 4px，不压住图标或列宽手柄。
        chip_x = max(CELL_PAD_X,
                     self._width - GRIP_LINE - CHIP_RIGHT_GAP - CHIP_SIZE)
        text_room = max(0, chip_x - CELL_PAD_X - CHIP_GAP)
        self.label.place(x=CELL_PAD_X, y=1, width=text_room,
                         height=HEADER_HEIGHT - 3)
        self.chip.place(x=chip_x,
                        y=(HEADER_HEIGHT - CHIP_SIZE) // 2,
                        width=CHIP_SIZE, height=CHIP_SIZE)
        self.grip.place(x=max(0, self._width - GRIP_LINE), y=0,
                        width=GRIP_LINE, relheight=1.0)
        self.bottom.place(x=0, y=HEADER_HEIGHT - 1, width=self._width, height=1)

    # -- 列宽拖拽 --
    def _on_press(self, event):
        if event.x < self._width - GRIP_PX:
            return None
        self.owner.begin_column_drag(self.cid, self._width, event.x_root)
        return "break"

    def _on_motion(self, event):
        if self.owner.is_column_dragging():
            self.owner.drag_column(event.x_root)
            return "break"
        return self._on_hover(event)

    def _on_release(self, event):
        if self.owner.is_column_dragging():
            self.owner.end_column_drag(event.x_root)
            return "break"
        return None

    def _on_hover(self, event):
        near = event.x >= self._width - GRIP_PX
        cursor = "sb_h_double_arrow" if near else ""
        if str(self.cget("cursor")) != cursor:
            self.configure(cursor=cursor)
        return None


# ------------------------------------------------------------- 组件本体 ----
class FrozenTreeview(tk.Frame):
    """双 Treeview 冻结表格；对外暴露与 Treeview 同名的常用方法。"""

    def __init__(self, master, columns=(), *, height=8, selectmode="browse",
                 show_hscroll=True, freeze_enabled=True,
                 on_layout_change=None):
        super().__init__(master, background=ui_theme.SUNKEN, bd=0,
                         highlightthickness=0)
        self._layout_change_cb = on_layout_change
        self._columns: list[Column] = []
        self._frozen: set[str] = set()
        self._base_widths: dict[str, int] = {}
        self._display: dict[str, int] = {}
        self._index_map: dict[str, int] = {}
        self._rows: dict[str, tuple] = {}      # iid -> (values, tags)
        self._row_order: list[str] = []
        self._seq = 0
        self._guard = 0
        self._mirror: dict = {}
        self._suppress = False
        self._select_cb = None
        self._double_cb = None
        self._active = None
        self._drag = None
        self._pending_layout = False
        self._inset = 0
        self._freeze_enabled = bool(freeze_enabled)
        self._show_hscroll = bool(show_hscroll)
        self._cells: dict[str, _HeaderCell] = {}

        self._font_head = tkfont.Font(root=self, family=ui_theme.FONT_FAMILY,
                                      size=11, weight="bold")

        self._hdr_left = tk.Frame(self, background=ui_theme.SUNKEN, bd=0,
                                  highlightthickness=0, height=HEADER_HEIGHT)
        self._hdr_left.grid_propagate(False)
        self._hdr_canvas = tk.Canvas(self, background=ui_theme.SUNKEN, bd=0,
                                     highlightthickness=0, height=HEADER_HEIGHT,
                                     highlightbackground=ui_theme.SUNKEN)
        self._hdr_inner = tk.Frame(self._hdr_canvas, background=ui_theme.SUNKEN,
                                   bd=0, highlightthickness=0,
                                   height=HEADER_HEIGHT)
        self._hdr_window = self._hdr_canvas.create_window(
            (0, 0), window=self._hdr_inner, anchor="nw", height=HEADER_HEIGHT)

        self._left_box = tk.Frame(self, background=ui_theme.SURFACE, bd=0,
                                  highlightthickness=0)
        self._left_box.pack_propagate(False)
        self._left = ttk.Treeview(self._left_box, columns=(), show="",
                                  height=height, selectmode=selectmode)
        self._left.pack(fill="both", expand=True)
        self._right = ttk.Treeview(self, columns=(), show="", height=height,
                                   selectmode=selectmode)

        self._vsb = ttk.Scrollbar(self, orient="vertical",
                                  command=self._right.yview)
        self._hsb = ttk.Scrollbar(self, orient="horizontal",
                                  command=self._xscroll)

        self._hdr_left.grid(row=0, column=0, sticky="nsew")
        self._hdr_canvas.grid(row=0, column=1, sticky="nsew")
        self._left_box.grid(row=1, column=0, sticky="nsew")
        self._right.grid(row=1, column=1, sticky="nsew")
        self.grid_rowconfigure(1, weight=1)
        self.grid_columnconfigure(1, weight=1)

        # 滚动条默认隐藏，只在鼠标进入表格且确实溢出时覆盖在右 / 下边缘；
        # 不再用 grid 常驻占掉 12px，因此不会挤压列宽或表格高度。
        # 悬停范围包含冻结区与表头，鼠标在左半边也能唤出右侧滚动条。
        hover = (self._left, self._left_box, self._hdr_left, self._hdr_canvas)
        self._vsb_binder = ui_controls.AutoHideScrollbarBinder(
            self._right, self._vsb, anchor=self._right, hover=hover)
        self._hsb_binder = (ui_controls.AutoHideScrollbarBinder(
            self._right, self._hsb, anchor=self._right, hover=hover)
            if self._show_hscroll else None)

        self._right.configure(yscrollcommand=self._on_right_scroll,
                              xscrollcommand=self._on_right_xscroll)
        self._left.configure(yscrollcommand=self._on_left_scroll)
        self._bind_events()
        self.set_columns(columns)

    # ------------------------------------------------------------ 事件 ----
    def _bind_events(self):
        for tree in (self._left, self._right):
            tree.bind("<<TreeviewSelect>>", self._on_select, add="+")
            tree.bind("<ButtonPress-1>", self._on_click, add="+")
            tree.bind("<Double-1>", self._on_double, add="+")
            tree.bind("<FocusIn>", self._on_focus_in, add="+")
        self._right.bind("<Configure>", self._on_configure, add="+")

    @contextmanager
    def _sync(self):
        self._guard += 1
        try:
            yield
        finally:
            self._guard -= 1

    def _on_click(self, event):
        self._active = event.widget

    def _on_focus_in(self, event):
        self._active = event.widget

    def _on_configure(self, _event=None):
        if self._pending_layout:
            return
        self._pending_layout = True
        self.after_idle(self._layout_idle)

    def _layout_idle(self):
        self._pending_layout = False
        self._apply_layout()

    # -- 纵向滚动同步 --
    def _on_right_scroll(self, first, last):
        self._vsb.set(first, last)
        if self._guard:
            return
        with self._sync():
            self._left.yview_moveto(first)

    def _on_left_scroll(self, first, last):
        if self._guard:
            return
        with self._sync():
            self._right.yview_moveto(first)

    # -- 横向滚动 --
    def _right_ids(self) -> list[str]:
        _front, back = freeze_order([c.id for c in self._columns],
                                    self._frozen)
        return back

    def _shift_header(self, first: float):
        """按像素偏移平移右侧表头，与 Treeview 的内容滚动量严格一致。"""
        total = sum(self._display.get(cid, 0) for cid in self._right_ids())
        try:
            self._hdr_canvas.coords(self._hdr_window,
                                    self._content_inset() - float(first) * total,
                                    0)
        except tk.TclError:
            pass

    def _content_inset(self) -> int:
        """Treeview 内容区相对控件左上角的内缩量（clam 主题下为 2px）。

        只在未横向滚动时测量一次并缓存；滚动后 bbox 会给出负值，不能再采信。
        """
        if self._inset:
            return self._inset
        for tree in (self._right, self._left):
            columns = tuple(tree.cget("columns"))
            if not columns or not self._row_order:
                continue
            try:
                box = tree.bbox(self._row_order[0], columns[0])
            except tk.TclError:
                box = None
            if box and int(box[0]) >= 0:
                self._inset = int(box[0])
                return self._inset
        return 2

    def _on_right_xscroll(self, first, last):
        self._hsb.set(first, last)
        self._shift_header(first)

    def _xscroll(self, *args):
        self._right.xview(*args)

    # -- 选择 / 焦点 / 双击 --
    def _on_select(self, event):
        widget = event.widget
        selection = tuple(widget.selection())
        # Tk 的 <<TreeviewSelect>> 是排队投递的，同步过去的选择会在稍后
        # 再回来一次；用镜像标记吃掉这一份，保证业务回调只收到一次。
        mirrored = self._mirror.pop(widget, None)
        if mirrored is not None and mirrored == selection:
            return
        if self._guard or self._suppress:
            return
        self._active = widget
        other = self._right if widget is self._left else self._left
        with self._sync():
            self._apply_selection(other, selection)
        if self._select_cb is not None:
            self._select_cb(event)

    def _on_double(self, event):
        tree = event.widget
        iid = tree.identify_row(event.y)
        if not iid:
            return None
        with self._sync():
            for target in (self._left, self._right):
                if target.exists(iid):
                    target.selection_set(iid)
                    target.focus(iid)
                    target.see(iid)
        if self._double_cb is not None:
            self._double_cb(iid)
        return None

    # ------------------------------------------------------------ 列 ----
    def set_columns(self, columns, reset_widths=False):
        """设置列定义；已有列保留用户拖动过的宽度和冻结状态。

        列宽/冻结都按列 id 记录（业务侧用稳定字段 key，如 ``f_model``）。
        暂时不显示的列不清掉记录：重新显示时宽度和冻结状态自动恢复。
        """
        self._columns = normalize_columns(columns)
        if reset_widths:
            widths = {}
            self._frozen.clear()
        else:
            widths = dict(self._base_widths)
        for column in self._columns:
            widths.setdefault(column.id, column.width)
        self._base_widths = widths
        self._index_map = {column.id: pos
                           for pos, column in enumerate(self._columns)}
        self._rebuild()

    def heading(self, cid, text=None):
        column = self._column(cid)
        if column is None:
            return None
        if text is None:
            return column.heading
        column.heading = str(text)
        cell = self._cells.get(str(cid))
        if cell is not None:
            cell.label.configure(text=column.heading)
            cell.refresh(str(cid) in self._frozen)
        self._apply_layout()
        return None

    def column(self, cid, **kwargs):
        column = self._column(cid)
        if column is None:
            return None
        if not kwargs:
            return {"width": self._display.get(column.id, column.width),
                    "anchor": column.anchor, "stretch": column.stretch,
                    "minwidth": column.minwidth}
        if kwargs.get("width") is not None:
            self._base_widths[column.id] = clamp_width(
                int(kwargs["width"]), MIN_COLUMN_WIDTH)
        if kwargs.get("anchor") is not None:
            column.anchor = kwargs["anchor"]
        if kwargs.get("stretch") is not None:
            column.stretch = bool(kwargs["stretch"])
        self._apply_layout()
        return None

    def _column(self, cid) -> Column | None:
        for column in self._columns:
            if column.id == str(cid):
                return column
        return None

    # -- 冻结 --
    def is_frozen(self, cid) -> bool:
        return str(cid) in self._frozen

    def frozen_columns(self) -> tuple[str, ...]:
        front, _back = freeze_order([c.id for c in self._columns], self._frozen)
        return tuple(front)

    def toggle_freeze(self, cid):
        """切换一列的冻结状态；不动选择、页码和业务数据。"""
        cid = str(cid)
        if not self._freeze_enabled or self._column(cid) is None:
            return False
        tree = self._active or self._right
        selection = tuple(tree.selection())
        focus = tree.focus()
        position = self._right.yview()[0]
        if cid in self._frozen:
            self._frozen.discard(cid)
        else:
            self._frozen.add(cid)
        self._rebuild()
        self._restore_state(selection, focus, position)
        self._notify_layout_change()
        return True

    def layout_state(self) -> dict:
        """导出用户调整过的列宽与冻结列（按稳定列 id 记录）。"""
        return {
            "widths": {str(cid): int(width)
                       for cid, width in self._base_widths.items()},
            "frozen": list(self.frozen_columns()),
        }

    def apply_layout_state(self, state: dict | None):
        """恢复上次的列宽与冻结列；缺省或非法的项自动忽略。"""
        state = state if isinstance(state, dict) else {}
        known = {c.id for c in self._columns}
        for cid, width in (state.get("widths") or {}).items():
            try:
                width = int(width)
            except (TypeError, ValueError):
                continue
            cid = str(cid)
            if cid in known:
                self._base_widths[cid] = clamp_width(
                    width, MIN_COLUMN_WIDTH)
        if self._freeze_enabled:
            frozen = {str(c) for c in (state.get("frozen") or [])
                      if str(c) in known}
            if frozen != self._frozen:
                self._frozen = frozen
        self._rebuild()
        return True

    def _notify_layout_change(self):
        if self._layout_change_cb is not None:
            try:
                self._layout_change_cb()
            except Exception:
                pass

    # ------------------------------------------------------------ 行 ----
    def insert(self, parent="", index="end", iid=None, values=(), tags=()):
        if iid is None:
            self._seq += 1
            iid = f"I{self._seq:03d}"
        iid = str(iid)
        self._rows[iid] = (tuple(values), tuple(tags))
        if index in ("end", tk.END):
            self._row_order.append(iid)
        else:
            self._row_order.insert(int(index), iid)
        self._insert_display(iid)
        self.refresh_scrollbars()
        return iid

    def delete(self, *items):
        for iid in items:
            iid = str(iid)
            if iid not in self._rows:
                continue
            self._rows.pop(iid, None)
            if iid in self._row_order:
                self._row_order.remove(iid)
            for tree in (self._left, self._right):
                if tree.exists(iid):
                    tree.delete(iid)
        self.refresh_scrollbars()

    def get_children(self, item=""):
        return tuple(self._row_order)

    def exists(self, iid) -> bool:
        return str(iid) in self._rows

    def item(self, iid, **kwargs):
        iid = str(iid)
        if iid not in self._rows:
            return {} if not kwargs else None
        values, tags = self._rows[iid]
        if not kwargs:
            return {"values": list(values), "tags": list(tags)}
        if "values" in kwargs:
            values = tuple(kwargs.pop("values"))
        if "tags" in kwargs:
            tags = tuple(kwargs.pop("tags") or ())
        self._rows[iid] = (values, tags)
        for tree in (self._left, self._right):
            if tree.exists(iid):
                tree.delete(iid)
        self._insert_display(iid)
        return None

    def tag_configure(self, name, **kwargs):
        for tree in (self._left, self._right):
            tree.tag_configure(name, **kwargs)

    # ------------------------------------------------------------ 选择 ----
    def selection(self):
        """两侧选中项一致；取并集以兼容某一侧暂时没有列的情况。"""
        found = list(self._right.selection())
        for iid in self._left.selection():
            if iid not in found:
                found.append(iid)
        return tuple(found)

    def selection_set(self, items):
        """与 Treeview 一致：既可传单个 iid，也可传多个。"""
        if isinstance(items, str):
            items = [items]
        items = [str(i) for i in items if str(i) in self._rows]
        with self._sync():
            for tree in (self._left, self._right):
                self._apply_selection(tree, items)

    def selection_remove(self, items):
        if isinstance(items, str):
            items = [items]
        items = {str(i) for i in items}
        with self._sync():
            for tree in (self._left, self._right):
                keep = [i for i in tree.selection() if i not in items]
                self._apply_selection(tree, keep)

    def _apply_selection(self, tree, items):
        items = tuple(i for i in items if tree.exists(i))
        if tuple(tree.selection()) == items:
            return
        self._mirror[tree] = items
        if items:
            tree.selection_set(items)
        else:
            tree.selection_remove(tree.selection())

    def focus(self, iid=None):
        if iid is None:
            return self._right.focus() or self._left.focus()
        iid = str(iid)
        if iid not in self._rows:
            return None
        with self._sync():
            for tree in (self._left, self._right):
                if tree.exists(iid):
                    tree.focus(iid)
        return None

    def see(self, iid):
        iid = str(iid)
        if iid not in self._rows:
            return
        with self._sync():
            for tree in (self._left, self._right):
                if tree.exists(iid):
                    tree.see(iid)

    def yview(self, *args):
        return self._right.yview(*args)

    def yview_moveto(self, fraction):
        self._right.yview_moveto(fraction)

    def yview_scroll(self, number, what):
        self._right.yview_scroll(number, what)

    def xview(self, *args):
        return self._right.xview(*args)

    def xview_moveto(self, fraction):
        self._right.xview_moveto(fraction)

    def bind(self, sequence=None, func=None, add=None):  # noqa: A003
        if sequence == "<<TreeviewSelect>>":
            self._select_cb = func
            return None
        if sequence in ("<Double-1>", "<Double-Button-1>"):
            self._double_cb = func
            return None
        for tree in (self._left, self._right):
            tree.bind(sequence, func, add)
        return None

    # --------------------------------------------------------- 内部重建 ----
    def _split_values(self, values):
        front, back = freeze_order([c.id for c in self._columns], self._frozen)
        total = len(values)
        left = [values[self._index_map[cid]] if self._index_map[cid] < total
                else "" for cid in front]
        right = [values[self._index_map[cid]] if self._index_map[cid] < total
                 else "" for cid in back]
        return front, back, left, right

    def _insert_display(self, iid):
        values, tags = self._rows[iid]
        front, back, left, right = self._split_values(values)
        if front:
            self._left.insert("", "end", iid=iid, values=left, tags=tags)
        if back:
            self._right.insert("", "end", iid=iid, values=right, tags=tags)

    def _rebuild(self):
        """按当前列定义和冻结集合重建表头与两棵树；保留行数据与列宽。"""
        self._suppress = True
        try:
            for cell in self._cells.values():
                cell.destroy()
            self._cells = {}
            front, back = freeze_order([c.id for c in self._columns],
                                       self._frozen)
            self._left.configure(columns=tuple(front))
            self._right.configure(columns=tuple(back))
            for cid in front:
                self._cells[cid] = _HeaderCell(self._hdr_left, self,
                                               self._column(cid))
            for cid in back:
                self._cells[cid] = _HeaderCell(self._hdr_inner, self,
                                               self._column(cid))
            for iid in list(self._row_order):
                for tree in (self._left, self._right):
                    if tree.exists(iid):
                        tree.delete(iid)
            for iid in self._row_order:
                if iid in self._rows:
                    self._insert_display(iid)
            self._update_visibility(front, back)
            for cid, cell in self._cells.items():
                cell.refresh(cid in self._frozen)
            self._apply_layout()
        finally:
            self._suppress = False

    def _update_visibility(self, front, back):
        if front:
            self._hdr_left.grid()
            self._left_box.grid()
        else:
            self._hdr_left.grid_remove()
            self._left_box.grid_remove()
        if back:
            self._right.grid()
            self._hdr_canvas.grid()
        else:
            self._right.grid_remove()
            self._hdr_canvas.grid_remove()
        # 覆盖式滚动条不再参与 grid，显隐由 binder 按溢出与鼠标位置决定。
        self.refresh_scrollbars()

    def refresh_scrollbars(self):
        """行数或列宽变化后立即重算滚动条溢出，不必等轮询。"""
        if getattr(self, "_vsb_binder", None) is not None:
            self._vsb_binder.refresh()
        if getattr(self, "_hsb_binder", None) is not None:
            self._hsb_binder.refresh()

    def _restore_state(self, selection, focus, position):
        with self._sync():
            if selection:
                for tree in (self._left, self._right):
                    self._apply_selection(tree, selection)
            if focus:
                for tree in (self._left, self._right):
                    if tree.exists(focus):
                        tree.focus(focus)
            self._right.yview_moveto(position)
            self._left.yview_moveto(position)

    # ------------------------------------------------------------ 布局 ----
    def min_width(self, column: Column) -> int:
        """最小列宽：字段名完整显示 + 冻结图标 + 右侧间距 + 拖动手柄。"""
        text = self._font_head.measure(column.heading or column.id)
        need = (CELL_PAD_X + text + CHIP_GAP + CHIP_SIZE
                + CHIP_RIGHT_GAP + GRIP_LINE)
        return max(column.minwidth, MIN_COLUMN_WIDTH, need)

    def display_widths(self) -> dict[str, int]:
        return dict(self._display)

    def _apply_layout(self):
        if not self._columns:
            return
        front, back = freeze_order([c.id for c in self._columns], self._frozen)
        widths: dict[str, int] = {}
        for cid in front + back:
            column = self._column(cid)
            base = self._base_widths.get(cid, column.width)
            widths[cid] = clamp_width(max(base, self.min_width(column)),
                                      MIN_COLUMN_WIDTH)
        # 右侧剩余宽度分给声明为 stretch 的列，保持纸面表格铺满
        available = self._right.winfo_width()
        total = sum(widths[cid] for cid in back)
        stretch = [cid for cid in back if self._column(cid).stretch]
        if back and stretch and available > total + 4:
            extra = (available - total - 4) // len(stretch)
            for cid in stretch:
                widths[cid] += extra
        self._display = dict(widths)
        left_total = sum(widths[cid] for cid in front)

        for cid in front:
            self._left.column(cid, width=widths[cid], stretch=False,
                              anchor=self._column(cid).anchor)
        for cid in back:
            self._right.column(cid, width=widths[cid], stretch=False,
                               anchor=self._column(cid).anchor)
        inset = self._content_inset()

        offset = 0
        for cid in front:
            cell = self._cells.get(cid)
            if cell is not None:
                cell.place(x=inset + offset, y=0, width=widths[cid],
                           height=HEADER_HEIGHT)
                cell.resize(widths[cid])
                cell.refresh(cid in self._frozen)
            offset += widths[cid]
        self._left_box.configure(width=max(1, inset + left_total))
        self._hdr_left.configure(width=max(1, inset + left_total))

        offset = 0
        for cid in back:
            cell = self._cells.get(cid)
            if cell is not None:
                cell.place(x=offset, y=0, width=widths[cid],
                           height=HEADER_HEIGHT)
                cell.resize(widths[cid])
                cell.refresh(cid in self._frozen)
            offset += widths[cid]
        try:
            self._hdr_inner.configure(width=max(1, inset + offset))
            self._hdr_canvas.itemconfigure(self._hdr_window,
                                           width=max(1, inset + offset),
                                           height=HEADER_HEIGHT)
            self._hdr_canvas.configure(scrollregion=(0, 0, inset + offset,
                                                     HEADER_HEIGHT))
        except tk.TclError:
            pass
        if back:
            self._shift_header(self._right.xview()[0])
        self.refresh_scrollbars()

    # -------------------------------------------------------- 列宽拖拽 ----
    def begin_column_drag(self, cid, start_width, root_x):
        self._drag = {"cid": str(cid), "start_width": int(start_width),
                      "root_x": int(root_x)}
        self.configure(cursor="sb_h_double_arrow")

    def is_column_dragging(self) -> bool:
        return self._drag is not None

    def drag_column(self, root_x):
        if not self._drag:
            return
        column = self._column(self._drag["cid"])
        if column is None:
            return
        delta = int(root_x) - self._drag["root_x"]
        minimum = self.min_width(column)
        width = clamp_width(self._drag["start_width"] + delta, minimum)
        self._base_widths[column.id] = width
        self._apply_layout()

    def end_column_drag(self, root_x=None):
        if not self._drag:
            return
        if root_x is not None:
            self.drag_column(root_x)
        self._drag = None
        self.configure(cursor="")
        self._notify_layout_change()

    # ------------------------------------------------------------ 其它 ----
    @property
    def tooltip_targets(self):
        """悬停说明同时覆盖冻结区和滚动区。"""
        return [self._left, self._right]

    def inner_trees(self):
        return self._left, self._right

    def header_cell(self, cid) -> _HeaderCell | None:
        return self._cells.get(str(cid))

    def set_header_visible(self, visible: bool):
        if visible:
            self._hdr_left.grid()
            self._hdr_canvas.grid()
        else:
            self._hdr_left.grid_remove()
            self._hdr_canvas.grid_remove()
