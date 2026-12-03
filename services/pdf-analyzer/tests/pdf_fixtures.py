"""用 PyMuPDF 现场生成真实 PDF，避免把二进制 fixture 提交进仓库。

为什么不用 mock：分析逻辑的对象是真实 PDF 几何，mock 出来的 bbox 无法证明代码正确。
"""

from __future__ import annotations

import base64
from pathlib import Path

try:
    import pymupdf as mupdf
except ImportError:  # pragma: no cover
    import fitz as mupdf


A4 = (595.276, 841.89)  # A4 点尺寸，与 Word 默认 A4 一致


def _new_page(doc, size=A4):
    return doc.new_page(width=size[0], height=size[1])


def make_text_pdf(path: Path, pages: int = 3, margin: float = 72.0, lines: int = 20) -> Path:
    """生成普通多页文本 PDF：每页 20 行，正文区从 margin 到 pageHeight-margin。"""
    doc = mupdf.open()
    width, height = A4
    for p in range(pages):
        page = _new_page(doc)
        y = margin + 12
        for i in range(lines):
            page.insert_text((margin, y), f"Page {p + 1} line {i + 1} sample body text", fontsize=11)
            y += 26
    doc.save(str(path))
    doc.close()
    return path


def make_header_footer_pdf(path: Path, pages: int = 3, margin: float = 72.0) -> Path:
    """带运行页眉与页码页脚的 PDF，用于验证页眉页脚分离。"""
    doc = mupdf.open()
    width, height = A4
    for p in range(pages):
        page = _new_page(doc)
        page.insert_text((margin, 40), "WordAgent 论文模板 · 第一章", fontsize=9)
        page.insert_text((width / 2 - 6, height - 30), f"- {p + 1} -", fontsize=9)
        y = margin + 12
        for i in range(18):
            page.insert_text((margin, y), f"Body paragraph {i + 1} of page {p + 1}", fontsize=11)
            y += 30
    doc.save(str(path))
    doc.close()
    return path


def make_big_blank_pdf(path: Path, pages: int = 3) -> Path:
    """第二页正文只占上半页，制造显著底部留白（用于异常留白分类）。"""
    doc = mupdf.open()
    width, height = A4
    for p in range(pages):
        page = _new_page(doc)
        count = 5 if p == 1 else 18
        y = 84
        for i in range(count):
            page.insert_text((72, y), f"Content line {i + 1} on page {p + 1}", fontsize=11)
            y += 26
    doc.save(str(path))
    doc.close()
    return path


def make_short_then_new_page_pdf(path: Path) -> Path:
    """三页文档：中间页最后一行明显短且留白大，下一页从顶部开始——模拟段落分页属性。

    为什么需要前后都是满页：正文区域是整篇文档聚合推断的，
    只有存在"满页"参照时，中间页的留白才是可度量的异常。
    """
    doc = mupdf.open()
    for p in range(3):
        page = _new_page(doc)
        if p == 1:
            # 中间页：8 行正文 + 一行很短的结尾，制造底部大留白
            y = 84
            for i in range(8):
                page.insert_text((72, y), f"Short page line {i + 1} with normal width text", fontsize=11)
                y += 26
            page.insert_text((72, y), "short", fontsize=11)
        else:
            y = 84
            for i in range(20):
                page.insert_text((72, y), f"Full page {p + 1} line {i + 1} with normal width text", fontsize=11)
                y += 26
    doc.save(str(path))
    doc.close()
    return path


def make_table_pdf(path: Path) -> Path:
    """画一个带边框的表格，验证表格边框识别。"""
    doc = mupdf.open()
    width, height = A4
    page = _new_page(doc)
    page.insert_text((72, 84), "Table below", fontsize=11)
    x0, y0, cell_w, cell_h = 72.0, 100.0, 150.0, 28.0
    rows, cols = 4, 3
    for r in range(rows + 1):
        y = y0 + r * cell_h
        page.draw_line(mupdf.Point(x0, y), mupdf.Point(x0 + cols * cell_w, y), width=0.8)
    for c in range(cols + 1):
        x = x0 + c * cell_w
        page.draw_line(mupdf.Point(x, y0), mupdf.Point(x, y0 + rows * cell_h), width=0.8)
    for r in range(rows):
        for c in range(cols):
            page.insert_text((x0 + c * cell_w + 6, y0 + r * cell_h + 18), f"r{r}c{c}", fontsize=10)
    doc.save(str(path))
    doc.close()
    return path


def make_image_pdf(path: Path) -> Path:
    """插入一张位图，验证 imageBlocks。"""
    doc = mupdf.open()
    page = _new_page(doc)
    page.insert_text((72, 84), "Figure below", fontsize=11)
    pix = mupdf.Pixmap(mupdf.csRGB, mupdf.IRect(0, 0, 40, 40), 0)
    pix.clear_with(200)
    page.insert_image(mupdf.Rect(72, 100, 232, 260), pixmap=pix)
    doc.save(str(path))
    doc.close()
    return path


def to_base64(path: Path) -> str:
    return base64.b64encode(path.read_bytes()).decode("ascii")
