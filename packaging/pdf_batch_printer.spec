# -*- mode: python ; coding: utf-8 -*-
"""在仓库根目录执行：
    pyinstaller --noconfirm packaging/pdf_batch_printer.spec
"""
import os
from PyInstaller.utils.hooks import collect_all

ROOT = os.path.abspath(os.getcwd())
ASSETS = os.path.join(ROOT, 'assets')
ICON = os.path.join(ASSETS, 'app_icon.ico')
ICON_PNG = os.path.join(ASSETS, 'app_icon.png')
WECHAT_QR = os.path.join(ASSETS, 'wechat_qr.png')
VERSION_FILE = os.path.join(ROOT, 'packaging', 'version_v252.txt')

datas = [(ICON, '.'), (ICON_PNG, '.'), (WECHAT_QR, '.')]
binaries = []
hiddenimports = [
    'win32print', 'win32ui', 'win32gui', 'win32process', 'win32com.client', 'win32service',
    'win32timezone', 'win32clipboard', 'lxml', 'lxml.etree',
    'PIL', 'PIL.Image', 'PIL.ImageFile', 'PIL.PngImagePlugin',
    'PIL.JpegImagePlugin', 'PIL.BmpImagePlugin', 'PIL.ImageOps',
]
for package in ('tkinterdnd2', 'pypdfium2', 'pypdfium2_raw'):
    package_data = collect_all(package)
    datas += package_data[0]
    binaries += package_data[1]
    hiddenimports += package_data[2]

a = Analysis(
    [os.path.join(ROOT, 'pdf_batch_printer.py')],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['fitz', 'pymupdf', 'pymupdf4llm', 'numpy', 'pandas', 'matplotlib', 'scipy', 'onnxruntime'],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz, a.scripts, a.binaries, a.datas, [],
    name='PDFPPT批量打印助手_v2.5.2_20261112',
    debug=False, bootloader_ignore_signals=False, strip=False, upx=True,
    upx_exclude=[], runtime_tmpdir=None, console=False,
    disable_windowed_traceback=False, argv_emulation=False,
    target_arch=None, codesign_identity=None, entitlements_file=None,
    icon=ICON, version=VERSION_FILE,
)
