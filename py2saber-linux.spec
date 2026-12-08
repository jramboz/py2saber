# -*- mode: python ; coding: utf-8 -*-

a = Analysis(
    ['py2saber/py2saber.py'],
    pathex=[],
    binaries=[],
    datas=[
        ('py2saber/OpenCore_OEM', 'OpenCore_OEM'),
    ],
    hiddenimports=[],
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
    name='py2saber',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=True,
)