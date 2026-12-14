# -*- mode: python ; coding: utf-8 -*-
# 钻孔柱状图计算机辅助成图系统：在原软件界面内增加水文绘功能区。
# 核心成图、数据读写、数据检查与更新逻辑保持原样。
import os

from PyInstaller.utils.win32.versioninfo import (
    VSVersionInfo, FixedFileInfo, StringFileInfo, StringTable,
    StringStruct, VarFileInfo, VarStruct)

BASE = os.path.dirname(os.path.abspath(SPEC))

# 右键属性 → 详细信息：作者、版本、产品名等
version_info = VSVersionInfo(
    ffi=FixedFileInfo(
        filevers=(2, 7, 0, 0), prodvers=(2, 7, 0, 0),
        mask=0x3f, flags=0x0, OS=0x40004, fileType=0x1,
        subtype=0x0, date=(0, 0)),
    kids=[
        StringFileInfo([
            StringTable('080404B0', [
                StringStruct('CompanyName', '杨了个羊'),
                StringStruct('FileDescription', '钻孔柱状图计算机辅助成图系统'),
                StringStruct('FileVersion', '2.7.0.0'),
                StringStruct('InternalName', 'BoreholeLogSystem'),
                StringStruct('LegalCopyright', '杨了个羊'),
                StringStruct('OriginalFilename', '钻孔柱状图计算机辅助成图系统.exe'),
                StringStruct('ProductName', '钻孔柱状图计算机辅助成图系统'),
                StringStruct('ProductVersion', '2.7.0.0'),
                StringStruct('Authors', '杨了个羊'),
                StringStruct('Comments', '微信 YZQ09061219'),
            ])
        ]),
        VarFileInfo([VarStruct('Translation', [2052, 1200])]),
    ])

a = Analysis(
    [os.path.join(BASE, 'main.py')],
    pathex=[BASE],
    binaries=[],
    datas=[
        (os.path.join(BASE, 'template'), 'template'),
        (os.path.join(BASE, 'assets', 'icon.ico'), 'assets'),
        (os.path.join(BASE, 'assets', 'app.ico'), 'assets'),
        (os.path.join(BASE, 'assets', 'app.png'), 'assets'),
        (os.path.join(BASE, 'assets', '水文柱状图_使用说明书.pdf'), 'assets'),
        (os.path.join(BASE, 'hydrocol'), 'hydrocol'),
    ],
    hiddenimports=[
        'xlrd', 'openpyxl', 'PIL',
        'borecol.mapgis', 'borecol.mapgis_tmpl', 'borecol.prims',
        'borecol.excel_io', 'borecol.headers', 'borecol.chart', 'borecol.render',
        'borecol.ui', 'borecol.updater',
        'hydrocol.helpdoc', 'hydrocol.excel_io', 'hydrocol.layout',
        'hydrocol.model', 'hydrocol.patterns', 'hydrocol.prims',
        'hydrocol.render_dxf', 'hydrocol.render_mapgis',
        'hydrocol.render_raster', 'hydrocol.syslib',
        'hydrocol.theme', 'hydrocol.license_client', 'hydrocol.ui',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['pandas', 'matplotlib', 'numpy.f2py', 'numpy.testing', 'numpy.matlib'],
    noarchive=False,
    optimize=0,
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
    manifest=os.path.join(BASE, 'app.manifest'),
    icon=os.path.join(BASE, 'assets', 'icon.ico'),
    version=version_info,
)
