# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller 打包配置。

用法（在仓库根目录）：
    pyinstaller vision_backfill.spec --noconfirm --distpath dist --workpath build
或：
    python tools/build.py
"""

from PyInstaller.utils.hooks import collect_all

datas = [("assets/app.ico", ".")]
binaries = []
hiddenimports = []

# pypinyin 的词库与 xlrd 的动态导入必须整体收集，否则打包后会缺库
for package in ("pypinyin", "xlrd"):
    pkg_datas, pkg_binaries, pkg_hidden = collect_all(package)
    datas += pkg_datas
    binaries += pkg_binaries
    hiddenimports += pkg_hidden

a = Analysis(
    ["src/vision_backfill.py"],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="视力数据回填工具",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon="assets/app.ico",
)
