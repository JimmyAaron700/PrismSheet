# -*- mode: python ; coding: utf-8 -*-
"""PrismSheet 的可复现 PyInstaller 配置。

直接构建（无需执行 PowerShell 脚本）：
    .venv\\Scripts\\python.exe -m PyInstaller --noconfirm --clean PrismSheet.spec

默认在 dist/PrismSheet/ 生成无控制台的目录版程序；设置 PRISMSHEET_CONSOLE=1 可保留控制台用于排错。
"""

import os
import runpy
from pathlib import Path

from PyInstaller.utils.hooks import collect_submodules
from PyInstaller.utils.win32 import versioninfo as vi

# SPECPATH 是本 spec 所在目录；源码、图标与 PyInstaller 的 build/dist 路径分开处理。
ROOT = Path(SPECPATH).resolve()
app_version = runpy.run_path(str(ROOT / "version.py"))["APP_VERSION"]
version_tuple = (*map(int, app_version.split(".")), 0)
win_version = vi.VSVersionInfo(
    ffi=vi.FixedFileInfo(filevers=version_tuple, prodvers=version_tuple, mask=0x3f,
                         flags=0, OS=0x40004, fileType=1, subtype=0, date=(0, 0)),
    kids=[
        vi.StringFileInfo([vi.StringTable("080404b0", [
            vi.StringStruct("FileDescription", "PrismSheet 本地 Excel 批处理工具"),
            vi.StringStruct("FileVersion", app_version),
            vi.StringStruct("OriginalFilename", "PrismSheet.exe"),
            vi.StringStruct("ProductName", "PrismSheet"),
            vi.StringStruct("ProductVersion", app_version),
        ])]),
        vi.VarFileInfo([vi.VarStruct("Translation", [0x0804, 1200])]),
    ],
)
MAIN = ROOT / "main.py"
ICON = ROOT / "assets" / "icon.ico"
# 从项目根目录调用时，PyInstaller 分别写入 build/ 与 dist/。

if not MAIN.is_file():
    raise FileNotFoundError(f"找不到程序入口：{MAIN}")
if not ICON.is_file():
    raise FileNotFoundError(f"找不到应用图标：{ICON}；请先运行 scripts/make_icon.py")

# xlrd 在 core 中按文件格式惰性导入；openpyxl 也有内部动态导入。
hiddenimports = sorted(set(
    ["pandas", "openpyxl", "openpyxl.cell._writer", "xlrd"]
    + collect_submodules("openpyxl")
    + collect_submodules("xlrd")
))

# 仅保留 Qt Widgets 所需组件，避免将未使用的 Qt/科学计算/测试框架打进 exe。
excludes = [
    # Qt WebEngine / QML / Quick
    "PySide6.QtWebEngine", "PySide6.QtWebEngineCore",
    "PySide6.QtWebEngineWidgets", "PySide6.QtWebEngineQuick",
    "PySide6.QtWebChannel", "PySide6.QtWebSockets", "PySide6.QtWebView",
    "PySide6.QtQml", "PySide6.QtQmlCore", "PySide6.QtQmlModels",
    "PySide6.QtQmlWorkerScript", "PySide6.QtQuick", "PySide6.QtQuick3D",
    "PySide6.QtQuick3DAssetImport", "PySide6.QtQuick3DAssetUtils",
    "PySide6.QtQuick3DEffects", "PySide6.QtQuick3DGlslParser",
    "PySide6.QtQuick3DHelpers", "PySide6.QtQuick3DParticleEffects",
    "PySide6.QtQuick3DParticles", "PySide6.QtQuick3DRuntimeRender",
    "PySide6.QtQuick3DSpatialAudio", "PySide6.QtQuick3DUtils",
    "PySide6.QtQuickControls2", "PySide6.QtQuickDialogs2",
    "PySide6.QtQuickLayouts", "PySide6.QtQuickParticles",
    "PySide6.QtQuickShapes", "PySide6.QtQuickTemplates2",
    "PySide6.QtQuickTest", "PySide6.QtQuickWidgets",
    # Qt 3D
    "PySide6.Qt3DAnimation", "PySide6.Qt3DCore", "PySide6.Qt3DExtras",
    "PySide6.Qt3DInput", "PySide6.Qt3DLogic", "PySide6.Qt3DRender",
    # 其它与本应用无关的 Qt 模块
    "PySide6.QtMultimedia", "PySide6.QtMultimediaWidgets",
    "PySide6.QtSpatialAudio", "PySide6.QtCharts", "PySide6.QtGraphs",
    "PySide6.QtDataVisualization", "PySide6.QtVirtualKeyboard",
    "PySide6.QtPdf", "PySide6.QtPdfWidgets", "PySide6.QtRemoteObjects",
    "PySide6.QtScxml", "PySide6.QtSensors", "PySide6.QtSerialPort",
    "PySide6.QtLocation", "PySide6.QtPositioning", "PySide6.QtBluetooth",
    "PySide6.QtNfc", "PySide6.QtSql", "PySide6.QtTest",
    "PySide6.QtDesigner", "PySide6.QtHelp", "PySide6.QtHttpServer",
    "PySide6.QtAsyncio", "PySide6.QtTextToSpeech",
    # 可选科学计算、绘图与测试依赖（pandas 会正常按“未安装”处理）
    "tkinter", "_tkinter", "matplotlib", "scipy", "pytest", "_pytest",
    "IPython", "jupyter", "notebook", "PyInstaller",
]

a = Analysis(
    [str(MAIN)],
    pathex=[str(ROOT)],
    binaries=[],
    # 同时嵌入 PE 图标资源与运行时文件，供 ui.theme.resource_path() 加载窗口图标。
    datas=[(str(ICON), "assets")],
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=excludes,
    noarchive=False,
    optimize=0,
)

# PySide6 的插件 hook 会按 QtGui 的能力额外收集 PDF/QML/Quick 等 DLL，
# 仅 exclude Python 模块不足以移除这些二进制，因此再按部署目标名过滤。
excluded_qt_dll_prefixes = tuple(
    # 模块名 QtQml 对应 DLL 名 Qt6Qml.dll，而不是 Qt6QtQml.dll。
    "qt6" + module.rsplit(".", 1)[-1][2:].lower()
    for module in excludes
    if module.startswith("PySide6.Qt")
)
excluded_qt_plugins = {
    "pyside6/plugins/imageformats/qpdf.dll",
    "pyside6/plugins/platforminputcontexts/qtvirtualkeyboardplugin.dll",
}

def keep_qt_artifact(entry):
    destination = entry[0].replace("\\", "/").lower()
    filename = destination.rsplit("/", 1)[-1]
    if filename.startswith(excluded_qt_dll_prefixes):
        return False
    if destination in excluded_qt_plugins or destination.startswith("pyside6/qml/"):
        return False
    return True

a.binaries = [entry for entry in a.binaries if keep_qt_artifact(entry)]
a.datas = [entry for entry in a.datas if keep_qt_artifact(entry)]

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="PrismSheet",
    version=win_version,
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,  # 减少误报与 DLL 兼容性问题；不用 UPX 换取不确定的体积收益
    upx_exclude=[],
    runtime_tmpdir=None,
    console=os.environ.get("PRISMSHEET_CONSOLE") == "1",
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=[str(ICON)],
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name="PrismSheet",
)
