# -*- mode: python ; coding: utf-8 -*-

# PyInstaller ya incluye hooks para openpyxl y tkinterdnd2, asi que
# dejamos el spec simple y reproducible para Windows.
icon_file = "assets/app-icon.ico"

a = Analysis(
    ["MergeMasterSheets.py"],
    pathex=[],
    binaries=[],
    datas=[
        (icon_file, "assets"),
        ("assets/app-icon.png", "assets"),
    ],
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="MergeMasterSheets",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    icon=icon_file,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name="MergeMasterSheets",
)
