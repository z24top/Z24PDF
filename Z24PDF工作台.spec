# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['z24_pdf.py'],
    pathex=[],
    binaries=[],
    datas=[('z24.ico', '.')],
    hiddenimports=['pythoncom', 'win32com.client', 'win32com.client.dynamic', 'i18n',
                   'redact', 'pypdfium2', 'pypdfium2._helpers', 'img2pdf', 'pikepdf'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['onnxruntime', 'numpy', 'networkx', 'pymupdf_layout', 'pymupdf4llm', 'yaml', 'tabulate', 'psutil', 'flatbuffers', 'google.protobuf'],
    noarchive=False,
    optimize=0,
)
# 去掉用不到的软件 OpenGL、MuPDF 开发库、AVIF 插件和布局识别模型
a.binaries = [b for b in a.binaries if not any(
    k in b[0].lower() for k in ('opengl32sw.dll', 'mupdf-devel', '_avif'))]
a.datas = [d for d in a.datas if not any(
    k in d[0].lower() for k in ('pymupdf/layout', 'pymupdf\\layout', '.onnx'))]

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='Z24PDF工作台',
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
    icon=['z24.ico'],
)
