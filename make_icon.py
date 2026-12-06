# -*- coding: utf-8 -*-
"""从 z24.svg 生成多尺寸 ICO（构建时使用，不随 exe 分发）。"""
from pathlib import Path

from PIL import Image, ImageFilter
from PySide6.QtCore import QByteArray, Qt
from PySide6.QtGui import QGuiApplication, QImage, QPainter
from PySide6.QtSvg import QSvgRenderer

HERE = Path(__file__).resolve().parent
app = QGuiApplication([])
renderer = QSvgRenderer(QByteArray((HERE / 'z24.svg').read_bytes()))

sizes = [16, 24, 32, 48, 64, 128, 256]
images = []
for s in sizes:
    # 8 倍超采样后 Lanczos 缩小，避免小尺寸下文字和线条糊掉
    big = s * 8
    qimg = QImage(big, big, QImage.Format_ARGB32)
    qimg.fill(Qt.transparent)
    painter = QPainter(qimg)
    renderer.render(painter)
    painter.end()
    try:
        im = Image.fromqimage(qimg).convert('RGBA')
    except AttributeError:
        im = Image.frombytes('RGBA', (big, big), bytes(qimg.constBits())).convert('RGBA')
    small = im.resize((s, s), Image.LANCZOS)
    # 锐化补偿缩放造成的半透明边缘，让小尺寸线条和文字保持利落
    small = small.filter(ImageFilter.UnsharpMask(radius=0.6, percent=200, threshold=1))
    images.append(small)

# 手动写入 ICO：PIL 的 ICO 保存在这里只会保留第一个尺寸，
# 导致 Windows 把 16px 图放大显示而发糊。
import io
import struct

pngs = []
for im in images:
    buf = io.BytesIO()
    im.save(buf, format='PNG')
    pngs.append(buf.getvalue())

header = struct.pack('<HHH', 0, 1, len(pngs))
offset = 6 + 16 * len(pngs)
entries = b''
for im, png in zip(images, pngs):
    s = im.width
    entries += struct.pack('<BBBBHHII', s % 256, s % 256, 0, 0, 1, 32, len(png), offset)
    offset += len(png)
(HERE / 'z24.ico').write_bytes(header + entries + b''.join(pngs))
images[-1].save(HERE / 'z24_preview.png')

# 多尺寸预览：浅灰底上并排显示，方便检查小尺寸清晰度
sheet = Image.new('RGBA', (700, 330), (225, 225, 225, 255))
x = 10
for im in images:
    sheet.alpha_composite(im, (x + (100 - im.width) // 2, 30 + (256 - im.height) // 2))
    x += 100
sheet.convert('RGB').save(HERE / 'z24_sizes.png')
print('icon generated:', HERE / 'z24.ico')
