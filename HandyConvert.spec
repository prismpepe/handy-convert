# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_data_files
from PyInstaller.utils.hooks import collect_submodules

datas = [('ui.html', '.'), ('THIRD_PARTY_NOTICES.md', '.')]
hiddenimports = []
datas += collect_data_files('handy_core')
datas += collect_data_files('pdfminer')
datas += collect_data_files('pptx')
datas += collect_data_files('docx')
datas += collect_data_files('mammoth')
datas += collect_data_files('openpyxl')
hiddenimports += collect_submodules('handy_core')


a = Analysis(
    ['handy_convert.py'],
    pathex=['../HandyCore'],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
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
    a.binaries,
    a.datas,
    [],
    name='HandyConvert',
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
)
