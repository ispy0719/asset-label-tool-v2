# 固定资产标签打印工具

![selftest](https://github.com/ispy0719/asset-label-tool/actions/workflows/selftest.yml/badge.svg)

医院固定资产盘点用：把资产台账 Excel 读进来，按科室 / 地点 / 状态等条件筛出设备，
生成 60×40mm 标签（信息区 + 二维码），用 203dpi 桌面标签机（ZPL 固件）直接打印。

二维码里装的是**全部 7 个字段**（机构 / 科室 / 名称 / 型号 / 入账日期 / 财政编号 / 资产编号），
不是只有编号，手机扫出来就是一张可核对的卡片。

## 目录

```
label-kit/     标签渲染与打印内核（无界面，可被脚本调用）
  label_renderer.py   版式渲染、字段清洗、读表、二维码解码校验
  zpl_printer.py      原始 ZPL 直发（^GFA 整幅位图），不走 Windows 驱动排版
  DESIGN.md           版式规范与硬约束（改版式前必读）
label-app/     桌面工具（tkinter）
  app.py              选表 → 筛选 → 预览 → 打印 / 导出 PNG
  pinyin.py           拼音首字母（零依赖，GB2312 查表）
  启动标签打印工具.bat 双击启动（优先用带 tkinter 的 pythonw）
scripts/       一次性脚本：拆行、限宽测试、二维码列写入、批量核对等
```

## 环境

- Python 3.13，依赖：`pillow` `qrcode` `openpyxl` `zxing-cpp`
- 界面需要 tkinter（Windows 官方安装包自带）
- 打印走 `winspool.drv`（ctypes 直调），不需要装驱动做排版，但驱动本身要装好

```bash
pip install pillow qrcode openpyxl zxing-cpp
python label-app/app.py                 # 开界面
python label-app/app.py --selftest      # 无界面自检：读表 + 渲染 + 扫码校验
```

## 打包成 exe / 安装包

目标机器**不用装 Python**。需要 PyInstaller 与 Inno Setup 6（仅打包机需要）：

```bash
python -m pip install pyinstaller

# 目录版 + 安装包
python -m PyInstaller packaging/label_app.spec --noconfirm --distpath dist --workpath build/work
"%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe" packaging\setup.iss

# 单文件版（免安装）
python -m PyInstaller packaging/label_app_onefile.spec --noconfirm \
    --distpath dist/portable --workpath build/work_onefile
```

**v1.0.7 变更（2026-12-17）**：修复重开恢复上次导入时模板被自动排版覆盖的问题——保存的模板修改（拖动坐标、字号、二维码位置等）恢复后原样保留；表格列宽、冻结列与筛选栏收起状态也随会话一起恢复。

**v1.0.6 变更（2026-12-17）**：重新打开自动恢复上次导入的文件时显示加载进度条与提示；恢复期间点「选择 Excel 文件…」确认导入新文件，会自动停止恢复并改用新文件，迟到的旧恢复结果不会覆盖新导入。

**v1.0.5 变更（2026-12-16）**：关闭重开自动恢复上次导入的 Excel 文件、导入选项、筛选条件、搜索词、单列模板覆盖、打印机和校验开关等设置（存 `session.json`）；只有通过「选择 Excel 文件…」导入新文件或拖入新文件并确认后才清空筛选设置重头开始。

**v1.0.4 变更（2026-12-16）**：新增动态筛选、标签模板编辑与审核排版、全量审核、问题副本与主键异常处理等（详见 `docs/` 使用说明 v1.0.4）；打包产物过滤 `api-ms-win-*` / `ucrtbase` / `vcruntime140*` 等系统同名 DLL，修复装有 360 的机器上安装器报 MoveFile 错误 5 的问题。

**v1.0.3 变更（2026-12-10）**：标签上的「购置」改为「入账日期」（二维码字段同步）；
筛选栏新增第一位的「归属」多选框，支持级联与拼音首字母联想。全院非信息类设备也能筛。

**v1.0.2 变更（2026-12-09）**：标签机构名改为「上海市黄浦区香山中医医院（黄家路院区）」，
二维码里的医院字段同步；去掉「入账日期」下方的横线，页眉下方那条保留。

产物：

| 文件 | 大小 | 说明 |
|---|---|---|
| `dist/资产标签打印工具_v1.0.3_安装包.exe` | 16MB | 装到本机，带快捷方式与卸载项 |
| `dist/资产标签打印工具_绿色版_v1.0.3.zip` | 21MB | 解压即用，不写注册表、不建快捷方式 |
| `dist/资产标签打印工具/` | 45MB | 免安装目录版，整个目录拷走可用 |
| `dist/portable/资产标签打印工具_单文件版.exe` | 21MB | 单个文件，双击即用；冷启动约 1.8s（每次要解包到临时目录） |

- 三个产物已发布到 GitHub Release：<https://github.com/ispy0719/asset-label-tool/releases/tag/v1.0.3>
  （附件改用英文名 `AssetLabelTool_v1.0.3_Setup/Green/Portable`，因为 GitHub 会把中文文件名替换成下划线）
- 默认装到**当前用户**的 `%LOCALAPPDATA%\Programs\资产标签打印工具`，不需要管理员权限；
  向导里可改成「为所有用户安装」，那时才要 UAC
- 打印机设置、上次打开的目录写到 `%APPDATA%\AssetLabel\config.json`（装在 Program Files 也能保存）
- 目标机器仍需装好标签机驱动（ZPL 固件那台），程序只负责发原始 ZPL，不做驱动排版
- 现场排查：`资产标签打印工具.exe --selftest [某个表.xlsx]`，结果写到 `%TEMP%\assetlabel_selftest.txt`

## 安装失败怎么处理

医院电脑上常见两类拦截，都不是程序 bug：

**① `MoveFile 失败：错误代码 5（拒绝访问）`**
安装要覆盖 `_internal\xxx.dll` 时发现该文件**已被占用或只读**，说明这个目录里
有上一次装剩的文件，或旧版程序还在跑。

**② `IPersistFile::Save 失败：错误代码 0x80070005（拒绝访问）`**
创建 `.lnk` 快捷方式被拒。典型原因：加密/防泄漏软件（绿盾、奇安信天擎等）hook 了
COM 的 `IPersistFile::Save`，或者用户目录被"华为电脑管家搬家"挪到 D 盘
（`D:\HuaweiMoveData\Users\...`）后继承了错误 ACL。

处理顺序：

1. 任务管理器里结束所有 `资产标签打印工具` 进程（绿色版残留也要结束）
2. 删掉半装的目录：`%LOCALAPPDATA%\Programs\资产标签打印工具`
3. 用 **v1.0.3** 安装。自 v1.0.1 起快捷方式改成脚本创建，**创建失败只写日志、不再中断安装**
4. 若仍失败，在安装向导的目录页把路径改成普通目录，例如 `D:\资产标签打印工具`，
   绕开被搬家的 AppData
5. 实在装不上，直接用绿色版 zip：解压到任意可写目录，双击 exe 即可，不碰注册表和快捷方式

这套容错行为有实测证据：人为在桌面放一个同名目录让 `.lnk` 写不进去，
安装仍然 `exit=0`、文件齐全、装完的程序 `--selftest` 1254 台 0 问题。

## 三个不能动的硬约束

1. 二维码边长按模块数动态算，**最小 18.5mm**（全字段方案 65~85 模块，13.5mm 打出来扫不出）
2. 24 位财政编号**必须拆两行 12+12**（单行会缩到 2.9mm，主次关系崩塌）
3. 打印必须**按打印机 dpi 原生渲染**，不能 300dpi 降采样（细笔画和二维码模块会糊）

细节见 `label-kit/DESIGN.md` 第三、六节。

## 验收闸门

任何版式改动后都要过：目标 dpi 位图直接解码 + 高斯 0.7 / 阈值 150 劣化模拟解码
+ 7 字段完整 + 全表溢出 0 + 四边 2mm 出血检查。

`scripts/ci_check.py` 把其中能自动化的部分固化下来了：现造一张 4 行小表（含超长型号、
只有资产编号、两编号全空三种边界），跑读表 → 渲染 → 扫码，CI 每次 push 都会执行。

```bash
python scripts/ci_check.py        # 全过退出码 0
```

## 说明

- 仓库内不含任何资产台账数据、截图或导出文件（见 `.gitignore`）
- 标签上的机构名写全称为「上海市黄浦区香山中医医院（黄家路院区）」；安装包发布者写「…… 信息科」
