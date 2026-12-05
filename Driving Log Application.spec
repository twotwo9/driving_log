# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['main.py'],
    pathex=['config', 'data', 'core', 'ui'],
    binaries=[],
    datas=[('car.ico', '.')],
    hiddenimports=['PIL._tkinter_finder', 'win32com.client', 'pythoncom', 'pywintypes', 'ui_report', 'ui_report_settings', 'logsheet_config', 'logsheet_util', 'logsheet_read', 'logsheet_out', 'logsheet_run', 'logsheet_console', 'report_control', 'report_titlebar', 'env_store', 'ui_env_tab'],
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
    name='Driving Log Application',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=['car.ico'],
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='Driving Log Application',
)
