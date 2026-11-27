# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_submodules

hiddenimports = ['win32com.client', 'pythoncom', 'win32timezone', 'dia_chi_moi']
hiddenimports += collect_submodules('docx')


a = Analysis(
    ['in_phieu.py'],
    pathex=['../RPA', '.'],
    binaries=[],
    datas=[('E:/ Vin-phòng khám/repo-final/Prototype/In_Phieu/Mau', 'Mau'), ('E:/ Vin-phòng khám/repo-final/mapping địa chỉ/du-lieu/tat-ca.csv', 'du-lieu')],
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
    name='In_Phieu',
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
