# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['P0019-WSGust2.1.py'],
    pathex=[],
    binaries=[],
    datas=[('banana_gui.png', '.')],
    hiddenimports=[
        'zlib',
        'numpy.random._bounded_integers',
        'numpy.random._common',
        'numpy.random._pickle',
    ],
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
    name='P0019-WSGust2.1',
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
