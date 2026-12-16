# -*- mode: python ; coding: utf-8 -*-
"""单文件 exe（免安装）：双击即用，不带安装程序。

构建：
    python -m PyInstaller packaging/label_app_onefile.spec --noconfirm \
        --distpath dist/portable --workpath build/work_onefile

产物：dist/portable/资产标签打印工具_单文件版.exe（约 30MB）

代价：单文件每次启动要把内容解到 %TEMP%\_MEIxxxx 再运行，冷启动比目录版多 1~2 秒，
且解包目录会被杀软重点盯。日常用装安装包，这个版本用于临时借电脑或拷 U 盘。
"""
import os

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
                         "资产标签打印工具_使用说明_v1.0.4.html"), "docs"),
           (os.path.join(ROOT, "docs",
                         "资产标签打印工具_使用说明_v1.0.4.pdf"), "docs")],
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
    a.binaries,
    a.datas,
    [],
    name="资产标签打印工具_单文件版",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    icon=os.path.join(APP, "label_icon.ico"),
    version=os.path.join(SPECPATH, "version_info.txt"),
)
