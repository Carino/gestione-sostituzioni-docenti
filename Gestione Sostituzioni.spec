# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_all

datas = [('alberghiero.png', '.'), ('alberghiero.ico', '.'), ('manuale_utente.html', '.')]
binaries = []
hiddenimports = ['xlrd', 'pandas', 'PySide6.QtCore', 'PySide6.QtGui', 'PySide6.QtWidgets']
tmp_ret = collect_all('gestione_sostituzioni')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
tmp_ret = collect_all('docx')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
tmp_ret = collect_all('lxml')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
tmp_ret = collect_all('openpyxl')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]


a = Analysis(
    ['main.py'],
    pathex=[],
    binaries=binaries,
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
    [],
    exclude_binaries=True,
    name='Gestione Sostituzioni',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch='arm64',
    codesign_identity=None,
    entitlements_file=None,
    icon=['app_icon.icns'],
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='Gestione Sostituzioni',
)
app = BUNDLE(
    coll,
    name='Gestione Sostituzioni.app',
    icon='app_icon.icns',
    bundle_identifier='it.gestionesostituzioni.app',
    version='4.2.0',
    info_plist={
        'CFBundleName': 'Gestione Sostituzioni',
        'CFBundleDisplayName': 'Gestione Sostituzioni v4.2',
        'CFBundleShortVersionString': '4.2.0',
        'CFBundleVersion': '4.2.0',
        'NSHighResolutionCapable': True,
    },
)
