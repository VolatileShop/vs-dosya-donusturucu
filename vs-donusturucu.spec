# -*- mode: python ; coding: utf-8 -*-
# PyInstaller spec: VS Dosya Dönüştürücü (tek exe)

a = Analysis(
    ['app.py'],
    pathex=[],
    binaries=[],
    datas=[('assets/logo.ico', 'assets')],
    hiddenimports=[
        'tkinterdnd2',
        'win32com.client',
        'PIL',
        'pymupdf',
        'fitz',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['numpy', 'scipy', 'pandas', 'matplotlib', 'test', 'unittest',
              'xmlrpc', 'pydoc_data'],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='VS Dosya Dönüştürücü',
    debug=False,
    strip=False,
    upx=False,
    console=False,
    icon='assets/logo.ico',
)
