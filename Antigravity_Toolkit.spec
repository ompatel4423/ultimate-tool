# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_all

datas = [
    ('C:/Anti Gravity/unified_toolkit/web/templates', 'web/templates'),
    ('C:/Anti Gravity/unified_toolkit/web/static', 'web/static'),
    ('C:/Anti Gravity/unified_toolkit/sample_data', 'sample_data')
]
binaries = []
hiddenimports = [
    'fitz', 'pymupdf', 'docx', 'xlsxwriter', 'pandas', 'openpyxl',
    'pypdf', 'PyPDF2', 'pdfplumber', 'rapidocr_onnxruntime',
    'webview', 'bottle', 'pythonnet', 'clr_loader', 'webview.platforms.winforms'
]

for pkg in ['rapidocr_onnxruntime', 'pdfplumber', 'openpyxl', 'pypdf', 'PIL', 'docx', 'xlsxwriter', 'pymupdf', 'webview', 'pythonnet', 'clr_loader']:
    try:
        tmp_ret = collect_all(pkg)
        datas += tmp_ret[0]
        binaries += tmp_ret[1]
        hiddenimports += tmp_ret[2]
    except Exception:
        pass

a = Analysis(
    ['C:/Anti Gravity/unified_toolkit/run_toolkit.py'],
    pathex=['C:/Anti Gravity/unified_toolkit'],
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
    name='Ultimate_Toolkit',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,  # Native Windows Desktop Application Mode (NO terminal window)
    icon='C:/Anti Gravity/unified_toolkit/app.ico',
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='Ultimate_Toolkit',
)
