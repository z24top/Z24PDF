# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['z24_pdf.py'],
    pathex=[],
    binaries=[],
    datas=[('z24.ico', '.')],
    hiddenimports=['pythoncom', 'win32com.client', 'win32com.client.dynamic', 'i18n',
                   'redact', 'winreg'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['onnxruntime', 'numpy', 'networkx', 'pymupdf_layout', 'pymupdf4llm', 'yaml', 'tabulate', 'psutil', 'flatbuffers', 'google.protobuf'],
    noarchive=False,
    optimize=0,
)
# 去掉用不到的软件 OpenGL、MuPDF 开发库（头文件 + 4MB 静态库）、AVIF 插件、
# pywin32 的可选 GUI 模块（程序只用 Word COM，不建 win32ui 窗口）、
# 以及网络状态插件。保留 qico/qjpeg 等图片插件：QIcon 加载 z24.ico 需要它们。
# 同时检查二进制条目的目标名与源路径，避免 hook 注入的路径形式绕过过滤。
def _drop(entry, keys):
    return any(k in ' '.join(str(x).lower() for x in entry[:2]) for k in keys)

_bin_drop = ('opengl32sw.dll', 'mupdf-devel', '_avif', 'pythonwin', 'win32ui',
             'qnetworklistmanager')
a.binaries = [b for b in a.binaries if not _drop(b, _bin_drop)]
a.datas = [d for d in a.datas if not _drop(
    d, ('pymupdf/layout', 'pymupdf\\layout', '.onnx', 'mupdf-devel'))]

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
