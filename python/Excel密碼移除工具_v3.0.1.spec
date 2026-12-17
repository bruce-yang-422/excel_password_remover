# -*- mode: python ; coding: utf-8 -*-

from pathlib import Path


shared_assets = Path(SPECPATH).resolve().parent / 'assets'

a = Analysis(
    ['scripts/excel_password_remover.py'],
    pathex=[],
    binaries=[],
    # shops_master.json 需要可獨立更新，因此放在 EXE 旁的 mapping 目錄，不內嵌到 EXE。
    datas=[('scripts/UnRAR.exe', '.')],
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
    a.binaries,
    a.datas,
    [],
    name='Excel密碼移除工具_v3.0.1',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=[str(shared_assets / 'Excel_Password_Remover_logo.ico')],
)
