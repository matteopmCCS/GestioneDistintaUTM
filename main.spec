# -*- mode: python ; coding: utf-8 -*-

import sys

standalone = '--onedir' not in sys.argv[1:]

a = Analysis(
    ['main.py'],
    pathex=[],
    binaries=[],
    datas=[],
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    # Queste librerie opzionali non sono usate dal flusso e appesantiscono
    # l'eseguibile e la scansione dei binari.
    excludes=['numpy', 'pandas', 'matplotlib', 'scipy', 'lxml'],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries if standalone else [],
    a.datas if standalone else [],
    [],
    name='GeneratoreDistinta_UTM',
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
    exclude_binaries=not standalone,
)

if not standalone:
    app = COLLECT(exe, a.binaries, a.datas, name='GeneratoreDistinta')
