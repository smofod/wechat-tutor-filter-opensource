# -*- mode: python ; coding: utf-8 -*-
import os

# 微信同步脚本所在目录（打包时一起带上，exe 运行时从 _MEIPASS/wechat-export 加载）
# 默认取项目内的 wechat-export；需要外部目录时用环境变量 WX_EXPORT_DIR 覆盖
WX_EXPORT = os.environ.get("WX_EXPORT_DIR") or os.path.join(
    os.path.dirname(os.path.abspath(SPEC)), "wechat-export"
)

wx_scripts = []
for _name in ("wcdb_key_tool_windows.py", "export_jiajiao.py"):
    _src = os.path.join(WX_EXPORT, _name)
    if os.path.exists(_src):
        wx_scripts.append((_src, "wechat-export"))

a = Analysis(
    ['app.py'],
    pathex=[],
    binaries=[],
    datas=wx_scripts,
    hiddenimports=[
        'cities_data',
        'filter_engine',
        'parser',
        'storage',
        'notifier',
        'wechat_sync',
        'xlsx_exporter',
        'zstandard',
        # wcdb_key_tool_windows.py / export_jiajiao.py 是运行时动态加载的，
        # PyInstaller 静态分析看不到它们的 import，这里补齐。
        'hmac',
        'glob',
        'struct',
        'shutil',
        'logging',
        'argparse',
        'sqlite3',
        'hashlib',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['playwright', 'wechatauto', 'uiautomation', 'comtypes', 'matplotlib', 'numpy', 'scipy', 'pandas'],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='微信家教筛选器',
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
    icon='app_icon.ico',
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='微信家教筛选器',
)
