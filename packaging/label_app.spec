# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller 打包脚本：资产标签打印工具（onedir，免 Python 运行环境）。

构建：
    python -m PyInstaller packaging/label_app.spec --noconfirm \
        --distpath dist --workpath build/work

产物：dist/资产标签打印工具/资产标签打印工具.exe
选 onedir 不选 onefile：onefile 每次启动要把 30MB 解到临时目录，冷启动要多等 2 秒，
而这个工具现场盘点时会反复开关。
"""
import os
import sys

ROOT = os.path.dirname(os.path.abspath(SPECPATH))
KIT = os.path.join(ROOT, "label-kit")
APP = os.path.join(ROOT, "label-app")

a = Analysis(
    [os.path.join(APP, "app.py")],
    pathex=[KIT, APP],
    binaries=[],
    datas=[(os.path.join(APP, "help-images"), "help-images"),
           (os.path.join(APP, "label_icon.png"), "."),
           (os.path.join(APP, "label_icon.ico"), "."),
           (os.path.join(ROOT, "docs",
                         "资产标签打印工具_使用说明_v1.0.6.html"), "docs"),
           (os.path.join(ROOT, "docs",
                         "资产标签打印工具_使用说明_v1.0.6.pdf"), "docs")],
    hiddenimports=[
                   "app", "filter_config", "filter_engine",
                   "filter_layout", "frozen_tree", "import_check",
                   "import_dialog", "label_audit", "layout_audit_dialog",
                   "pinyin", "template_dialog", "ui_controls",
                   "ui_theme", "ui_tooltip", "label_renderer",
                   "label_template", "pdf_writer", "zpl_printer",
                   "atomic_io",
    ],
    hookspath=[],
    runtime_hooks=[],
    excludes=[
        "numpy", "pandas", "matplotlib", "scipy", "IPython",
        "pytest", "setuptools", "pip", "test", "unittest",
    ],
    noarchive=False,
)

# 去掉 PyInstaller 自带、与系统同名的运行库/转发桩：
#   api-ms-win-*.dll（Windows 10/11 由系统 API Set 提供）
#   ucrtbase.dll、vcruntime140*.dll（Windows 10/11 系统或 VC++ 运行库自带）
# 实测在装有 360 的机器上，其主动防御会拦截安装器写入这些系统同名 DLL，
# 导致 Inno Setup 报 "MoveFile 失败: 错误代码 5"，整包安装回滚；去掉后可正常安装与运行。
_SYSTEM_DLL_PREFIXES = ("api-ms-win-",)
_SYSTEM_DLL_NAMES = {"ucrtbase.dll", "vcruntime140.dll", "vcruntime140_1.dll"}


def _keep_binary(entry):
    name = os.path.basename(entry[0]).lower()
    return (not name.startswith(_SYSTEM_DLL_PREFIXES)
            and name not in _SYSTEM_DLL_NAMES)


a.binaries = [b for b in a.binaries if _keep_binary(b)]

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="资产标签打印工具",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,                      # 桌面工具，不要黑框
    disable_windowed_traceback=False,   # 崩溃时给出提示而不是静默退出
    icon=os.path.join(APP, "label_icon.ico"),
    version=os.path.join(SPECPATH, "version_info.txt"),
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name="资产标签打印工具",
)
