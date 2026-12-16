# -*- coding: utf-8 -*-
"""把标签位图以 ZPL 原始指令发送到斑马/得实一类 ZPL 固件标签机。

为什么不走 Windows 驱动排版：
  标签纸型通常不是驱动默认纸型，Windows GDI 光栅化会有 1~2mm 累积偏移。
  直接发 ^GFA 整幅位图，宽度、高度和坐标都由模板决定。

已验证机型：DASCOM DL-210Z（203dpi，驱动内部标识 DL_DESK_ZPL_203DPI，USB 口）

用法：
    from label_renderer import LabelRenderer
    from zpl_printer import render_at_printer_dpi, to_zpl, send_raw, print_labels

    # 最省事：直接按打印机 dpi 渲染并发出去
    print_labels([item1, item2], printer="DASCOM DL-210Z")
"""
from __future__ import annotations

import ctypes
from ctypes import wintypes

DEFAULT_PRINTER = "DASCOM DL-210Z"
DPI = 203                       # 该类机型常见分辨率
DARKNESS = 16                   # ^MD 浓度：二维码模块密，加浓更实（0~30）
SPEED = 3                       # ^PR 速度 ips：慢打更清晰


def native_renderer(renderer, dpi: int = DPI, _cache: dict | None = None):
    """保证渲染器按打印机原生 dpi 出图，返回可直接发送的渲染器。

    LabelRenderer 用于预览/审核时通常是 300dpi；若直接把它画的位图交给
    ``to_zpl``，^GFA 点阵会按打印机自身 203dpi 落纸，物理尺寸被放大
    300/203≈1.48 倍，60×40mm 标签就会被裁切。这里按同一份模板重建
    打印机 dpi 的渲染器（保留单行覆盖模板、机构名与字体），不修改调用方
    传入的原渲染器。单次打印内按模板签名缓存，上千行不会重复构造。
    """
    if renderer is None:
        return None
    src_dpi = getattr(renderer, "dpi", None)
    template = getattr(renderer, "template", None)
    if src_dpi is None or template is None or int(src_dpi) == int(dpi):
        return renderer
    import json
    try:
        sig = json.dumps(template, ensure_ascii=False, sort_keys=True,
                         default=str)
    except (TypeError, ValueError):
        sig = str(id(template))
    key = (sig, int(dpi), getattr(renderer, "org", None),
           getattr(renderer, "font_path", None))
    cache = _cache if _cache is not None else {}
    cached = cache.get(key)
    if cached is not None:
        return cached
    from label_renderer import LabelRenderer
    native = LabelRenderer(
        dpi=dpi,
        org=getattr(renderer, "org", None),
        font_path=getattr(renderer, "font_path", None),
        template=template)
    cache[key] = native
    return native


def render_at_printer_dpi(items, dpi: int = DPI, org: str = None,
                          template: dict | None = None):
    """按打印机原生 dpi 渲染，返回 [(item, Image)]。

    必须按打印机 dpi 原生渲染，不能拿 300dpi 图降采样：
    降采样会把中文细笔画和二维码模块边缘插值糊掉。
    """
    from label_renderer import LabelRenderer, ORG_DEFAULT
    r = LabelRenderer(dpi=dpi, org=org or ORG_DEFAULT, template=template)
    return [(it, r.render(it)) for it in items]


def to_zpl(img, darkness: int = DARKNESS, speed: int = SPEED,
           autocal: bool = True) -> bytes:
    """PIL 图 -> ZPL 字节流。黑点记为 1，白点记为 0（^GFA 约定）。"""
    bw = img.convert("L").point(lambda v: 0 if v < 128 else 255).convert("1")
    w, h = bw.size
    bpr = (w + 7) // 8
    inv = bytes(b ^ 0xFF for b in bw.tobytes())
    total = bpr * h
    zpl = (f"^XA\n"
           f"^PW{w}\n"
           f"^LL{h}\n"
           f"^LH0,0\n"
           f"^MD{darkness}\n"
           f"^PR{speed}\n"
           + ("^MNA\n" if autocal else "") +      # 自动测纸，需标签之间有间隙
           f"^FO0,0^GFA,{total},{total},{bpr},{inv.hex().upper()}\n"
           f"^XZ\n")
    return zpl.encode("ascii")


class DOC_INFO_1(ctypes.Structure):
    _fields_ = [("pDocName", wintypes.LPWSTR),
                ("pOutputFile", wintypes.LPWSTR),
                ("pDatatype", wintypes.LPWSTR)]


def send_raw(printer: str, data: bytes, doc: str = "资产标签") -> int:
    """以 RAW 数据类型把字节流直接写进打印队列，返回写入字节数。"""
    sp = ctypes.WinDLL("winspool.drv")
    sp.OpenPrinterW.argtypes = [wintypes.LPWSTR, ctypes.POINTER(wintypes.HANDLE),
                                ctypes.c_void_p]
    sp.StartDocPrinterW.argtypes = [wintypes.HANDLE, wintypes.DWORD,
                                    ctypes.POINTER(DOC_INFO_1)]
    sp.StartPagePrinter.argtypes = [wintypes.HANDLE]
    sp.WritePrinter.argtypes = [wintypes.HANDLE, ctypes.c_void_p, wintypes.DWORD,
                                ctypes.POINTER(wintypes.DWORD)]
    sp.EndPagePrinter.argtypes = [wintypes.HANDLE]
    sp.EndDocPrinter.argtypes = [wintypes.HANDLE]
    sp.ClosePrinter.argtypes = [wintypes.HANDLE]

    h = wintypes.HANDLE()
    if not sp.OpenPrinterW(printer, ctypes.byref(h), None):
        raise OSError(f"无法打开打印机：{printer}")
    try:
        di = DOC_INFO_1(doc, None, "RAW")
        if sp.StartDocPrinterW(h, 1, ctypes.byref(di)) == 0:
            raise OSError("StartDocPrinter 失败")
        try:
            sp.StartPagePrinter(h)
            n = wintypes.DWORD()
            buf = ctypes.create_string_buffer(data, len(data))
            if not sp.WritePrinter(h, buf, len(data), ctypes.byref(n)):
                raise OSError("WritePrinter 失败")
            sp.EndPagePrinter(h)
            return n.value
        finally:
            sp.EndDocPrinter(h)
    finally:
        sp.ClosePrinter(h)


def list_printers() -> list:
    """枚举本机已安装打印机（读注册表，不需要 pywin32）。"""
    import winreg
    key = r"SYSTEM\CurrentControlSet\Control\Print\Printers"
    out = []
    try:
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, key) as k:
            for i in range(winreg.QueryInfoKey(k)[0]):
                name = winreg.EnumKey(k, i)
                if name.startswith(","):
                    continue
                out.append(name)
    except OSError:
        pass
    return sorted(out)


def print_labels(items, printer: str = DEFAULT_PRINTER, dpi: int = DPI,
                 org: str = None, guard: bool = True, gap_s: float = 2.0,
                 on_progress=None, should_stop=None,
                 template: dict | None = None, renderer=None,
                 renderer_for_item=None) -> list:
    """主力入口：逐张 渲染 -> 校验 -> 发送。guard=True 时任一校验失败即中止。

    参数：
      on_progress(done, total, item, record)  每张发完回调一次，用于更新界面
      should_stop() -> bool                   返回 True 时停止后续发送（可中途取消）

    返回 [{'index','cz','zc','bytes','verify'}]，便于前端展示发送结果。
    注意：渲染是逐张做的，不会一次性把所有图读进内存——整批 1254 台也不会爆。
    """
    import time
    from label_renderer import LabelRenderer, ORG_DEFAULT, verify as verify_img

    native_cache = {}
    r = (native_renderer(renderer, dpi, native_cache) if renderer is not None
         else LabelRenderer(dpi=dpi, org=org or ORG_DEFAULT, template=template))
    total = len(items)
    results = []
    for i, it in enumerate(items, 1):
        if should_stop and should_stop():
            break
        item_renderer = renderer_for_item(it) if renderer_for_item else r
        # 无论调用方传进来的是 300dpi 预览/审核渲染器，还是单行覆盖渲染器，
        # 真正画 ^GFA 点阵前都统一转成打印机原生 dpi。
        item_renderer = native_renderer(item_renderer, dpi, native_cache)
        img = item_renderer.render(it)
        v = {}
        if guard:
            v = verify_img(img, item_renderer.qr_payload(it))
            if not v.get("skipped") and not v.get("ok"):
                raise RuntimeError(
                    f"第{i}张校验失败（财政编号 {it['cz']}）："
                    f"原始解码={v.get('ok_raw')} 劣化模拟={v.get('ok_degraded')} "
                    f"字段={v.get('fields')}/{v.get('required_fields', 0)}，"
                    "已中止，未发送")
        data = to_zpl(img)
        n = send_raw(printer, data, f"标签-{i}")
        rec = {"index": i, "cz": it["cz"], "zc": it.get("zc", ""),
               "bytes": n, "verify": v}
        results.append(rec)
        if on_progress:
            on_progress(i, total, it, rec)
        if i < total and gap_s:
            time.sleep(gap_s)
    return results
