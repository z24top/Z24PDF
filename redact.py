# -*- coding: utf-8 -*-
"""永久涂黑（Redact）：栅格化目标页并在像素层覆盖敏感区域，底层文字真正移除。

技术栈：pypdfium2 渲染 → PIL 画黑框 → img2pdf 生成干净 PDF 页 → pikepdf 替换原页。
仅栅格化需要涂黑的页，其余页保持原始矢量与文本层。
"""
import io

import pypdfium2 as pdfium
import img2pdf
import pikepdf
from PIL import Image, ImageDraw


# 渲染倍率：3 倍 ≈ 216 DPI，兼顾清晰度与体积
RENDER_SCALE = 3.0


def redact_pages(src_path, page_boxes, out_path):
    """将指定页按给定矩形永久涂黑。

    src_path: 源 PDF 路径
    page_boxes: {页索引(int): [ (x0, y0, x1, y1), ... ]}，坐标为 PDF 点（左上原点）
    out_path: 输出 PDF 路径
    返回涂黑的页数。
    """
    if not page_boxes:
        raise ValueError('no page to redact')
    if any(not boxes for boxes in page_boxes.values()):
        raise ValueError('empty box list')

    # 一次性打开源 PDF，逐页渲染涂黑
    pdf = pdfium.PdfDocument(src_path)
    try:
        prepared = []
        for index in sorted(page_boxes):
            page = pdf[index]
            width_pt, height_pt = page.get_size()
            bitmap = page.render(scale=RENDER_SCALE)
            img = bitmap.to_pil().convert('RGB')
            draw = ImageDraw.Draw(img)
            for (x0, y0, x1, y1) in page_boxes[index]:
                # 先把坐标夹在页面范围内，再换算到像素；外扩 1px 防止边缘残留
                lx0 = max(0.0, min(float(x0), width_pt))
                ly0 = max(0.0, min(float(y0), height_pt))
                lx1 = max(0.0, min(float(x1), width_pt))
                ly1 = max(0.0, min(float(y1), height_pt))
                if lx1 <= lx0 or ly1 <= ly0:
                    continue
                px0 = int(lx0 * RENDER_SCALE) - 1
                py0 = int(ly0 * RENDER_SCALE) - 1
                px1 = int(lx1 * RENDER_SCALE) + 1
                py1 = int(ly1 * RENDER_SCALE) + 1
                draw.rectangle([px0, py0, px1, py1], fill=(0, 0, 0))
            buf = io.BytesIO()
            img.save(buf, format='PNG')
            buf.seek(0)
            # img2pdf 用固定 DPI 保持页面物理尺寸与原页一致
            dpi = 72.0 * RENDER_SCALE
            layout = img2pdf.get_fixed_dpi_layout_fun((dpi, dpi))
            new_page_bytes = img2pdf.convert(buf.getvalue(), layout_fun=layout)
            prepared.append((index, new_page_bytes))
    finally:
        pdf.close()

    # pikepdf 替换目标页；新页重新打开以对接命名空间
    with pikepdf.open(src_path) as original:
        if max(i for i, _ in prepared) >= len(original.pages):
            raise IndexError('page index out of range')
        for index, data in prepared:
            with pikepdf.open(io.BytesIO(data)) as replacement:
                original.pages[index] = replacement.pages[0]
        original.save(out_path)
    return len(prepared)
