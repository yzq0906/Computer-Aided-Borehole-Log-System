# -*- mode: python ; coding: utf-8 -*-
a = Analysis(
    ['main.py'],
    pathex=['.'],
    binaries=[],
    datas=[
        ('template', 'template'),
        ('assets/icon.ico', 'assets'),
    ],
    hiddenimports=[
        'xlrd', 'openpyxl', 'PIL',
        'borecol.mapgis', 'borecol.mapgis_tmpl', 'borecol.prims',
        'borecol.excel_io', 'borecol.chart', 'borecol.render', 'borecol.ui',
        'borecol.updater',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['matplotlib', 'numpy', 'ezdxf', 'pandas'],
    noarchive=False,
)
pyz = PYZ(a.pure)
exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='钻孔柱状图计算机辅助成图系统',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    icon='assets/icon.ico',
)
