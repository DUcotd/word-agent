"""PDF 版面分析核心：页尺寸、页边距、正文区域、块分类、页眉页脚、占用率、异常留白分类。

为什么不用 docx 直接读 w:sectPr：本服务只拿到 PDF（Word 原生导出或 Office.js 导出），
不解析 OOXML；因此页边距与正文区域是**从 PDF 几何反推**的，属于启发式结果，
已在 README 中标注为"待与 Word PageSetup 交叉验证"。
"""

from __future__ import annotations

import math
from typing import Any, Iterable, Sequence

try:  # PyMuPDF >= 1.24 推荐包名 pymupdf，旧版为 fitz
    import pymupdf as _mupdf  # type: ignore
except ImportError:  # pragma: no cover - 兼容旧环境
    import fitz as _mupdf  # type: ignore


# ---------------------------------------------------------------------------
# 常量
# ---------------------------------------------------------------------------

#: 判定"页眉/页脚带"的页面高度比例上限/下限。
HEADER_BAND_RATIO = 0.12
FOOTER_BAND_RATIO = 0.88

#: 判定"异常留白"的默认阈值：留白高度 / 正文区域高度。
DEFAULT_BLANK_RATIO = 0.15

#: 细长图形视为表格边框线的最大厚度（pt）。
BORDER_MAX_THICKNESS = 3.0

#: 边框线的最短长度（pt），过滤掉项目符号等小图形。
BORDER_MIN_LENGTH = 15.0

#: 覆盖率高斯网格分辨率（每边格数）。
COVERAGE_GRID = 120

#: 单个文本块返回的最大字符数，避免响应体过大。
MAX_BLOCK_CHARS = 4000


class PdfError(RuntimeError):
    """PDF 无法打开或解析。"""


# ---------------------------------------------------------------------------
# 基础几何工具
# ---------------------------------------------------------------------------


def _rect_tuple(r: Any) -> list[float]:
    """把 PyMuPDF 的 Rect（或 dict 模式下的四元组）统一转成 [x0, y0, x1, y1]。"""
    if hasattr(r, "x0"):
        return [round(float(r.x0), 2), round(float(r.y0), 2), round(float(r.x1), 2), round(float(r.y1), 2)]
    seq = list(r)
    if len(seq) != 4:
        raise ValueError(f"无法识别的矩形: {r!r}")
    return [round(float(v), 2) for v in seq]


def _intersect(a: Sequence[float], b: Sequence[float]) -> tuple[float, float, float, float] | None:
    x0 = max(a[0], b[0])
    y0 = max(a[1], b[1])
    x1 = min(a[2], b[2])
    y1 = min(a[3], b[3])
    if x1 <= x0 or y1 <= y0:
        return None
    return (x0, y0, x1, y1)


def _area(r: Sequence[float]) -> float:
    return max(0.0, r[2] - r[0]) * max(0.0, r[3] - r[1])


def _overlaps(a: Sequence[float], b: Sequence[float], pad: float = 0.0) -> bool:
    return _intersect(
        (a[0] - pad, a[1] - pad, a[2] + pad, a[3] + pad),
        (b[0], b[1], b[2], b[3]),
    ) is not None


# ---------------------------------------------------------------------------
# 单页块提取
# ---------------------------------------------------------------------------


def _extract_text_blocks(page: Any) -> list[dict[str, Any]]:
    """提取文本块，并按行计算字号与行宽，供留白分类使用。"""
    out: list[dict[str, Any]] = []
    data = page.get_text("dict")
    for block in data.get("blocks", []):
        if block.get("type") != 0:
            continue
        lines = block.get("lines", [])
        if not lines:
            continue
        texts: list[str] = []
        sizes: list[float] = []
        line_boxes: list[list[float]] = []
        for line in lines:
            spans = line.get("spans", [])
            line_text = "".join(span.get("text", "") for span in spans)
            if line_text.strip():
                texts.append(line_text)
            for span in spans:
                if span.get("text", "").strip():
                    sizes.append(round(float(span.get("size", 0.0)), 2))
            line_boxes.append(_rect_tuple(line.get("bbox")))
        text = "\n".join(texts).strip()
        if not text:
            continue
        bbox = _rect_tuple(block.get("bbox"))
        out.append(
            {
                "bbox": bbox,
                "text": text[:MAX_BLOCK_CHARS],
                "textTruncated": len(text) > MAX_BLOCK_CHARS,
                "lineCount": len(line_boxes),
                "fontSize": _median(sizes) if sizes else 0.0,
                "lastLineWidth": round(line_boxes[-1][2] - line_boxes[-1][0], 2) if line_boxes else 0.0,
                "firstLineWidth": round(line_boxes[0][2] - line_boxes[0][0], 2) if line_boxes else 0.0,
            }
        )
    return out


def _extract_image_blocks(page: Any) -> list[dict[str, Any]]:
    """图片块：type==1 的 dict block 就是实际绘制的图片位置。"""
    out: list[dict[str, Any]] = []
    for block in page.get_text("dict").get("blocks", []):
        if block.get("type") != 1:
            continue
        out.append(
            {
                "bbox": _rect_tuple(block.get("bbox")),
                "width": int(block.get("width", 0)),
                "height": int(block.get("height", 0)),
                "ext": block.get("ext", ""),
            }
        )
    return out


def _extract_drawing_blocks(page: Any) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """矢量图形块与表格边框线。

    为什么从 drawings 里挑细长矩形：PyMuPDF 没有"表格"概念，
    但 Word 导出的表格边框一定是水平/垂直的细长路径，这是 PDF 层面最可靠的信号。
    """
    drawings: list[dict[str, Any]] = []
    h_lines: list[list[float]] = []
    v_lines: list[list[float]] = []
    for d in page.get_drawings():
        rect = d.get("rect")
        if rect is None:
            continue
        box = _rect_tuple(rect)
        w = box[2] - box[0]
        h = box[3] - box[1]
        if w <= 0.5 and h <= 0.5:
            continue  # 退化为点，无信息量
        drawings.append({"bbox": box, "type": d.get("type", ""), "fill": d.get("fill") is not None})
        if h <= BORDER_MAX_THICKNESS and w >= BORDER_MIN_LENGTH:
            h_lines.append(box)
        elif w <= BORDER_MAX_THICKNESS and h >= BORDER_MIN_LENGTH:
            v_lines.append(box)
    return drawings, _cluster_table_borders(h_lines, v_lines)


#: 同一表格内相邻边框线的最大间距（pt）。Word 表格行高一般 < 100pt。
TABLE_LINE_GAP = 120.0

#: 两条边框线在延伸方向上必须重叠的最小比例，避免把左右并排的两张表并成一张。
TABLE_OVERLAP_RATIO = 0.5


def _extent_overlap(a: Sequence[float], b: Sequence[float], axis: int) -> float:
    """计算两条线段在某个轴上的重叠比例（0..1）。"""
    a0, a1 = a[axis], a[axis + 2]
    b0, b1 = b[axis], b[axis + 2]
    span = min(a1 - a0, b1 - b0)
    if span <= 0:
        return 0.0
    inter = min(a1, b1) - max(a0, b0)
    if inter <= 0:
        return 0.0
    return inter / span


def _group_parallel_lines(lines: list[list[float]], horizontal: bool) -> list[list[list[float]]]:
    """把同方向的边框线按"延伸方向重叠 + 垂直间距"分组。

    为什么不能只靠 bbox 相交：表格的横线彼此平行、从不重叠，
    必须按延伸方向的重叠与行距来判断它们属于同一张表。
    """
    groups: list[list[list[float]]] = []
    for line in sorted(lines, key=lambda b: b[1] if horizontal else b[0]):
        axis = 0 if horizontal else 1  # 延伸方向：横线沿 x，竖线沿 y
        cross = 1 if horizontal else 0  # 垂直方向
        placed = False
        for group in groups:
            ref = group[-1]
            if _extent_overlap(ref, line, axis) < TABLE_OVERLAP_RATIO:
                continue
            gap = abs(line[cross] - ref[cross])
            if gap <= TABLE_LINE_GAP:
                group.append(line)
                placed = True
                break
        if not placed:
            groups.append([line])
    return groups


def _union_bbox(boxes: list[list[float]]) -> list[float]:
    return [
        min(b[0] for b in boxes),
        min(b[1] for b in boxes),
        max(b[2] for b in boxes),
        max(b[3] for b in boxes),
    ]


def _cluster_table_borders(h_lines: list[list[float]], v_lines: list[list[float]]) -> list[dict[str, Any]]:
    """把横竖边框线聚成表格区域。

    判定依据（PDF 层面可得的最强信号）：
    至少 2 条同向且互相平行、延伸方向重叠的边框线，并且存在交叉方向的边框线围出封闭区域。
    只有横线或只有竖线时视为分隔线/表格片段，单独返回 lowConfidence 标记，不当作完整表格。
    """
    h_groups = [g for g in _group_parallel_lines(h_lines, horizontal=True) if len(g) >= 2]
    v_groups = [g for g in _group_parallel_lines(v_lines, horizontal=False) if len(g) >= 2]

    tables: list[dict[str, Any]] = []
    for hg in h_groups:
        hbox = _union_bbox(hg)
        matched_v = [vg for vg in v_groups if _overlaps(_union_bbox(vg), hbox, pad=2.0)]
        if matched_v:
            boxes = list(hg)
            for vg in matched_v:
                boxes.extend(vg)
            v_lines_count = sum(len(vg) for vg in matched_v)
            tables.append(
                {
                    "bbox": [round(v, 2) for v in _union_bbox(boxes)],
                    "lines": len(hg) + v_lines_count,
                    "hLines": len(hg),
                    "vLines": v_lines_count,
                    "lowConfidence": False,
                }
            )
        else:
            tables.append(
                {
                    "bbox": [round(v, 2) for v in hbox],
                    "lines": len(hg),
                    "hLines": len(hg),
                    "vLines": 0,
                    "lowConfidence": True,
                }
            )

    # 无横线但有成组竖线：可能是只有竖线的三线表片段
    for vg in v_groups:
        vbox = _union_bbox(vg)
        if not any(_overlaps(t["bbox"], vbox, pad=2.0) for t in tables):
            tables.append(
                {
                    "bbox": [round(v, 2) for v in vbox],
                    "lines": len(vg),
                    "hLines": 0,
                    "vLines": len(vg),
                    "lowConfidence": True,
                }
            )
    return tables


def _median(values: Iterable[float]) -> float:
    seq = sorted(v for v in values if v is not None)
    if not seq:
        return 0.0
    mid = len(seq) // 2
    if len(seq) % 2 == 1:
        return round(seq[mid], 2)
    return round((seq[mid - 1] + seq[mid]) / 2.0, 2)


# ---------------------------------------------------------------------------
# 页眉 / 页脚分离
# ---------------------------------------------------------------------------


def _page_snapshot(page: Any, index: int) -> dict[str, Any]:
    drawings, borders = _extract_drawing_blocks(page)
    return {
        "index": index,
        "rect": page.rect,
        "width": round(float(page.rect.width), 2),
        "height": round(float(page.rect.height), 2),
        "textBlocks": _extract_text_blocks(page),
        "imageBlocks": _extract_image_blocks(page),
        "drawingBlocks": drawings,
        "tableBorders": borders,
    }


def _repeated_texts(pages: list[dict[str, Any]], band: str) -> set[str]:
    """跨页重复出现的文本视为页眉/页脚（运行页眉最可靠的特征）。"""
    counter: dict[str, int] = {}
    for p in pages:
        seen: set[str] = set()
        for b in p[band]:
            key = _normalize_band_text(b["text"])
            if key:
                seen.add(key)
        for key in seen:
            counter[key] = counter.get(key, 0) + 1
    threshold = max(2, int(math.ceil(len(pages) * 0.5)))
    return {k for k, v in counter.items() if v >= threshold}


def _normalize_band_text(text: str) -> str:
    """把页脚里的纯页码归一成占位符，便于识别"第 X 页"这类运行页脚。"""
    stripped = text.strip()
    if not stripped:
        return ""
    digits = sum(ch.isdigit() for ch in stripped)
    if digits and digits / max(1, len(stripped)) > 0.5:
        return "<page-number>"
    return stripped


def _split_header_footer(page: dict[str, Any], repeated_header: set[str], repeated_footer: set[str]) -> dict[str, Any]:
    """分离页眉页脚块与正文块。

    判定顺序：位置带（上 12% / 下 12%）+ 跨页重复文本；两者任一满足且该块与正文有明显空隙即归入页眉页脚。
    """
    height = page["height"]
    header_limit = height * HEADER_BAND_RATIO
    footer_limit = height * FOOTER_BAND_RATIO

    header: list[dict[str, Any]] = []
    footer: list[dict[str, Any]] = []
    body: list[dict[str, Any]] = []

    for b in page["textBlocks"]:
        box = b["bbox"]
        key = _normalize_band_text(b["text"])
        if box[3] <= header_limit and (key in repeated_header or box[3] <= header_limit * 0.8):
            header.append(b)
        elif box[1] >= footer_limit and (key in repeated_footer or box[1] >= footer_limit + (height - footer_limit) * 0.2):
            footer.append(b)
        else:
            body.append(b)

    # 图片/矢量若落在页眉页脚带内同样归入，避免占用率被抬高
    header_imgs = [b for b in page["imageBlocks"] if b["bbox"][3] <= header_limit]
    footer_imgs = [b for b in page["imageBlocks"] if b["bbox"][1] >= footer_limit]
    body_imgs = [b for b in page["imageBlocks"] if b not in header_imgs and b not in footer_imgs]

    return {
        "header": header,
        "footer": footer,
        "body": body,
        "headerImages": header_imgs,
        "footerImages": footer_imgs,
        "bodyImages": body_imgs,
    }


def _band_bbox(blocks: list[dict[str, Any]]) -> list[float] | None:
    if not blocks:
        return None
    return [
        round(min(b["bbox"][0] for b in blocks), 2),
        round(min(b["bbox"][1] for b in blocks), 2),
        round(max(b["bbox"][2] for b in blocks), 2),
        round(max(b["bbox"][3] for b in blocks), 2),
    ]


def _band_text(blocks: list[dict[str, Any]]) -> str:
    return "\n".join(b["text"] for b in blocks).strip()


# ---------------------------------------------------------------------------
# 正文区域与页边距
# ---------------------------------------------------------------------------


def _infer_content_area(pages: list[dict[str, Any]]) -> dict[str, Any]:
    """从全文档正文块的外接矩形反推页边距与正文区域。

    为什么取全文档而非单页：单页留白页没有正文块，取单页会得到荒谬的边距；
    全文档聚合后每页共用同一套边距，这与 Word 的 sectPr 语义一致（同一节内边距相同）。
    """
    boxes: list[list[float]] = []
    for p in pages:
        for b in p["body"]:
            boxes.append(b["bbox"])
        for b in p["bodyImages"]:
            boxes.append(b["bbox"])
        for b in p["drawingBlocks"]:
            boxes.append(b["bbox"])
    if not boxes:
        # 整份文档没有可测内容：退化为 1 英寸标准边距
        w = pages[0]["width"]
        h = pages[0]["height"]
        return {
            "margins": {"top": 72.0, "right": 72.0, "bottom": 72.0, "left": 72.0},
            "marginConfidence": {"top": "assumed", "left": "assumed", "right": "assumed", "bottom": "assumed"},
            "contentArea": {"x0": 72.0, "y0": 72.0, "x1": round(w - 72.0, 2), "y1": round(h - 72.0, 2)},
            "source": "default-no-content",
        }

    x0 = min(b[0] for b in boxes)
    y0 = min(b[1] for b in boxes)
    x1 = max(b[2] for b in boxes)
    y1 = max(b[3] for b in boxes)
    # 用最宽/最高的页面作为基准，避免混合纸张尺寸时边距算负
    w = max(p["width"] for p in pages)
    h = max(p["height"] for p in pages)
    # 诚实标注可信度：左/上边距由内容最小外接边给出，是**可靠下界**（真实边距 ≥ 该值）；
    # 右/下边距由内容最大外接边反推，若文档没有满行内容就会高估，只能算**上界**。
    return {
        "margins": {
            "top": round(y0, 2),
            "right": round(max(0.0, w - x1), 2),
            "bottom": round(max(0.0, h - y1), 2),
            "left": round(x0, 2),
        },
        "marginConfidence": {
            "top": "lower-bound",
            "left": "lower-bound",
            "right": "upper-bound",
            "bottom": "upper-bound",
        },
        "contentArea": {"x0": round(x0, 2), "y0": round(y0, 2), "x1": round(x1, 2), "y1": round(y1, 2)},
        "source": "inferred-from-pdf-geometry",
    }


# ---------------------------------------------------------------------------
# 占用率
# ---------------------------------------------------------------------------


def _coverage(boxes: list[list[float]], area: Sequence[float]) -> float:
    """用栅格法估算正文区域被覆盖的比例（栅格法天然处理块重叠）。"""
    if _area(area) <= 0:
        return 0.0
    cells = COVERAGE_GRID
    cw = (area[2] - area[0]) / cells
    ch = (area[3] - area[1]) / cells
    if cw <= 0 or ch <= 0:
        return 0.0
    grid = bytearray(cells * cells)
    for box in boxes:
        inter = _intersect(box, area)
        if inter is None:
            continue
        c0 = max(0, int((inter[0] - area[0]) / cw))
        c1 = min(cells - 1, int((inter[2] - area[0]) / cw))
        r0 = max(0, int((inter[1] - area[1]) / ch))
        r1 = min(cells - 1, int((inter[3] - area[1]) / ch))
        for r in range(r0, r1 + 1):
            base = r * cells
            for c in range(c0, c1 + 1):
                grid[base + c] = 1
    covered = sum(grid)
    return round(covered / (cells * cells), 4)


# ---------------------------------------------------------------------------
# 异常留白分类
# ---------------------------------------------------------------------------


def _classify_blank(
    page: dict[str, Any],
    prev_page: dict[str, Any] | None,
    next_page: dict[str, Any] | None,
    content_area: dict[str, float],
    body_boxes: list[list[float]],
    blank_ratio: float,
    page_count: int,
) -> dict[str, Any]:
    """对页面底部留白做归因分类。

    诚实说明：PDF 只能观察到"结果"，观察不到"原因"。这里把可观察证据分级：
    - 强证据：整页空白、纸张尺寸变化、表格边框触底并在下一页续排、浮动对象落在留白区；
    - 弱证据（残差推断）：paragraph-pagebreak / style-inheritance 二者仅凭 PDF 无法区分，
      只能给出低置信度推断，必须由 Word 侧（COM/docx 属性）确认。
    """
    top = content_area["y0"]
    bottom = content_area["y1"]
    height = max(1.0, bottom - top)

    if body_boxes:
        body_bottom = max(b[3] for b in body_boxes)
        body_top = min(b[1] for b in body_boxes)
    else:
        body_bottom = top
        body_top = bottom

    bottom_gap = round(max(0.0, bottom - body_bottom), 2)
    top_gap = round(max(0.0, body_top - top), 2)
    gap_ratio = bottom_gap / height
    signals: list[str] = []

    def result(kind: str, confidence: float, reason: str) -> dict[str, Any]:
        return {
            "bottomGapPt": bottom_gap,
            "topGapPt": top_gap,
            "classification": kind,
            "reason": reason,
            "confidence": confidence,
            "signals": signals,
        }

    # 1) 整页无正文内容
    if not body_boxes:
        if page["index"] == 1 and page_count > 1:
            signals.append("first-page-no-body")
            return result("whitelisted", 0.6, "首页无正文块，按封面/标题页留白处理")
        if page["index"] == page_count:
            signals.append("last-page-empty")
            return result("whitelisted", 0.6, "文档末页无正文块，按末页留白处理")
        if prev_page and next_page and (prev_page["width"], prev_page["height"]) != (next_page["width"], next_page["height"]):
            signals.append("adjacent-pages-different-size")
            return result("section-break", 0.55, "整页空白且相邻页纸张尺寸不同，推断由分节符产生")
        signals.append("empty-page")
        return result("paragraph-pagebreak", 0.35, "整页空白；PDF 无法区分显式分页符与分节符，需 Word 侧确认")

    # 2) 留白不显著
    if gap_ratio < blank_ratio:
        return result("normal", 0.9, f"底部留白占正文区高度 {gap_ratio:.1%}，低于阈值 {blank_ratio:.0%}")

    # 3) 合理留白白名单
    if page["index"] == page_count:
        signals.append("last-page")
        return result("whitelisted", 0.7, "文档末页留白属于合理留白")
    if page["index"] == 1 and page_count > 1 and _coverage(body_boxes, [content_area["x0"], top, content_area["x1"], bottom]) < 0.3:
        signals.append("cover-page")
        return result("whitelisted", 0.65, "首页占用率低于 30%，按封面留白处理")

    # 4) 分节符：本页与下一页纸张尺寸/宽度不同
    if next_page and (abs(next_page["width"] - page["width"]) > 1.0 or abs(next_page["height"] - page["height"]) > 1.0):
        signals.append("next-page-different-size")
        return result("section-break", 0.6, "下一页纸张尺寸不同，留白由分节符引起")

    # 5) 表格行跨页：本页表格边框触底，且下一页顶部有表格边框
    gap_top_y = body_bottom
    bottom_borders = [b for b in page["tableBorders"] if b["bbox"][3] >= gap_top_y - 3.0]
    next_top_borders: list[dict[str, Any]] = []
    if next_page:
        next_top_borders = [b for b in next_page["tableBorders"] if b["bbox"][1] <= content_area["y0"] + height * 0.25]
    if bottom_borders and next_top_borders:
        signals.append("table-border-at-gap-top")
        signals.append("table-border-on-next-page-top")
        return result("table-row-split", 0.55, "留白紧接表格下边框，下一页顶部继续出现表格边框，推断为表格行跨页")

    # 6) 浮动对象：留白区内存在图片/矢量块
    gap_box = [content_area["x0"], body_bottom, content_area["x1"], bottom]
    floating = [b for b in page["bodyImages"] if _overlaps(b["bbox"], gap_box)]
    floating += [b for b in page["drawingBlocks"] if _overlaps(b["bbox"], gap_box) and not b.get("fill")]
    if floating:
        signals.append("object-in-blank-area")
        return result("floating-object", 0.5, "留白区内存在图片或矢量对象，推断为浮动对象占位")

    # 7) 弱证据残差：段落分页属性 vs 样式继承
    last_body = max(page["body"], key=lambda b: b["bbox"][3])
    content_width = max(1.0, content_area["x1"] - content_area["x0"])
    short_last_line = last_body.get("lastLineWidth", 0.0) < content_width * 0.6
    next_starts_at_top = False
    if next_page and next_page["body"]:
        first_next = min(next_page["body"], key=lambda b: b["bbox"][1])
        next_starts_at_top = first_next["bbox"][1] - content_area["y0"] <= 3.0

    if short_last_line and next_starts_at_top:
        signals.append("paragraph-ends-short")
        signals.append("next-page-starts-at-content-top")
        return result(
            "paragraph-pagebreak",
            0.45,
            "本页最后一行明显短于正文宽度且下一页从正文区顶部开始，推断为段落分页属性（分页符/段前分页）",
        )

    signals.append("residual-gap-no-strong-signal")
    return result(
        "style-inheritance",
        0.3,
        "无强证据；残差推断为段落间距/样式继承导致的留白。PDF 层面无法确认，需 Word 侧读取段落属性",
    )


# ---------------------------------------------------------------------------
# 对外接口
# ---------------------------------------------------------------------------


def open_document(path: str) -> Any:
    """打开 PDF；失败时抛出 PdfError，由 HTTP 层转成 PdfUnreadable。"""
    try:
        doc = _mupdf.open(path)
    except Exception as exc:  # PyMuPDF 抛出的异常类型随版本变化，统一包装
        raise PdfError(f"无法打开 PDF: {exc}") from exc
    if doc.needs_pass:
        doc.close()
        raise PdfError("PDF 已加密，需要密码")
    if doc.page_count == 0:
        doc.close()
        raise PdfError("PDF 没有页面")
    return doc


def analyze_pdf(path: str, options: dict[str, Any] | None = None) -> dict[str, Any]:
    """分析整份 PDF，返回契约第 2 节 /analyze 的响应体。"""
    options = options or {}
    blank_ratio = float(options.get("blankThresholdRatio", DEFAULT_BLANK_RATIO))
    include_text = bool(options.get("includeText", True))
    max_pages = options.get("maxPages")
    page_from = int(options.get("fromPage", 1) or 1)
    page_to = int(options.get("toPage", 0) or 0)

    doc = open_document(path)
    try:
        total = doc.page_count
        last = min(total, page_to) if page_to else total
        if max_pages:
            last = min(last, page_from - 1 + int(max_pages))
        pages: list[dict[str, Any]] = []
        for i in range(page_from - 1, last):
            pages.append(_page_snapshot(doc[i], i + 1))
    finally:
        doc.close()

    if not pages:
        raise PdfError("指定页范围为空")

    # 页眉页脚判定需要跨页统计，先收集候选带内的文本
    band_pages = [
        {
            "header": [b for b in p["textBlocks"] if b["bbox"][3] <= p["height"] * HEADER_BAND_RATIO],
            "footer": [b for b in p["textBlocks"] if b["bbox"][1] >= p["height"] * FOOTER_BAND_RATIO],
        }
        for p in pages
    ]
    repeated_header = _repeated_texts(band_pages, "header")
    repeated_footer = _repeated_texts(band_pages, "footer")

    split = [_split_header_footer(p, repeated_header, repeated_footer) for p in pages]
    area_info = _infer_content_area(
        [
            {
                "body": s["body"],
                "bodyImages": s["bodyImages"],
                "drawingBlocks": p["drawingBlocks"],
                "width": p["width"],
                "height": p["height"],
            }
            for p, s in zip(pages, split)
        ]
    )
    content_area = area_info["contentArea"]
    margins = area_info["margins"]

    # 把"原始页几何"与"页眉页脚分离结果"合并，分类函数只需一个页面字典
    merged = [dict(p, **sp) for p, sp in zip(pages, split)]

    out_pages: list[dict[str, Any]] = []
    for idx, (page, sp) in enumerate(zip(pages, split)):
        body_boxes = [b["bbox"] for b in sp["body"]]
        body_boxes += [b["bbox"] for b in sp["bodyImages"]]
        body_boxes += [b["bbox"] for b in page["drawingBlocks"]]

        coverage = _coverage(body_boxes, [content_area["x0"], content_area["y0"], content_area["x1"], content_area["y1"]])
        blank = _classify_blank(
            merged[idx],
            merged[idx - 1] if idx > 0 else None,
            merged[idx + 1] if idx + 1 < len(merged) else None,
            content_area,
            body_boxes,
            blank_ratio,
            len(pages),
        )

        text_blocks = []
        for b in sp["body"]:
            item = {"bbox": b["bbox"], "fontSize": b["fontSize"], "lineCount": b["lineCount"]}
            if include_text:
                item["text"] = b["text"]
                item["textTruncated"] = b["textTruncated"]
            text_blocks.append(item)

        out_pages.append(
            {
                "index": page["index"],
                "width": page["width"],
                "height": page["height"],
                "margins": margins,
                "contentArea": content_area,
                "textBlocks": text_blocks,
                "imageBlocks": [{"bbox": b["bbox"]} for b in sp["bodyImages"]],
                "drawingBlocks": [{"bbox": b["bbox"], "type": b.get("type", "")} for b in page["drawingBlocks"]],
                "tableBorders": [{"bbox": b["bbox"], "lines": b["lines"]} for b in page["tableBorders"]],
                "header": _band_block(sp["header"] + sp["headerImages"], include_text),
                "footer": _band_block(sp["footer"] + sp["footerImages"], include_text),
                "coverage": coverage,
                "blankSpace": blank,
            }
        )

    return {
        "ok": True,
        # pageCount 保持"本次分析的页数"的原义（已有调用方依赖它）。
        "pageCount": len(out_pages),
        # 文档总页数。**必须单独给**：只传 pageCount 会让调用方把
        # "分析了 10 页"当成"文档只有 10 页"，进而得出"全文没问题"的错误结论。
        "documentPageCount": total,
        "analyzedPageCount": len(out_pages),
        "analyzedRange": {"from": out_pages[0]["index"], "to": out_pages[-1]["index"]},
        "pages": out_pages,
        "documentContentArea": content_area,
        "documentMargins": margins,
        "marginConfidence": area_info["marginConfidence"],
        "marginSource": area_info["source"],
        "textIncluded": include_text,
    }


def _band_block(blocks: list[dict[str, Any]], include_text: bool) -> dict[str, Any] | None:
    if not blocks:
        return None
    bbox = _band_bbox(blocks)
    payload: dict[str, Any] = {"bbox": bbox}
    if include_text:
        payload["text"] = _band_text([b for b in blocks if "text" in b])
    return payload


# ---------------------------------------------------------------------------
# 视觉 diff
# ---------------------------------------------------------------------------


def _page_signature(page: dict[str, Any]) -> dict[str, Any]:
    """单页的轻量签名，供 diff 使用（不返回完整文本）。"""
    blocks = [{"bbox": b["bbox"], "text": b["text"]} for b in page["textBlocks"]]
    body_boxes = [b["bbox"] for b in page["textBlocks"]] + [b["bbox"] for b in page["imageBlocks"]]
    return {
        "index": page["index"],
        "width": page["width"],
        "height": page["height"],
        "blocks": blocks,
        "objects": [{"bbox": b["bbox"]} for b in page["imageBlocks"]] + [{"bbox": b["bbox"]} for b in page["drawingBlocks"]],
        "contentBottom": max((b[3] for b in body_boxes), default=0.0),
        "contentTop": min((b[1] for b in body_boxes), default=page["height"]),
    }


def diff_pdf(before_path: str, after_path: str, options: dict[str, Any] | None = None) -> dict[str, Any]:
    """比较修复前后两份 PDF：页数、文本块位移、留白高度、对象位移。"""
    options = options or {}
    before = analyze_pdf(before_path, options)
    after = analyze_pdf(after_path, options)

    before_pages = [_page_signature(p) for p in before["pages"]]
    after_pages = [_page_signature(p) for p in after["pages"]]

    # 留白高度必须用**同一基准**度量：两份文档各自的正文区底边会随内容多少变化，
    # 直接相减会把"内容变少"误判成"留白没变"。这里取两份正文区的并集作为共同基准。
    shared_bottom = max(before["documentContentArea"]["y1"], after["documentContentArea"]["y1"])

    changed: list[dict[str, Any]] = []
    common = min(len(before_pages), len(after_pages))
    for i in range(common):
        bp = before_pages[i]
        ap = after_pages[i]
        shifts = _match_block_shifts(bp["blocks"], ap["blocks"])
        object_moves = _match_block_shifts(bp["objects"], ap["objects"])
        blank_before = round(max(0.0, shared_bottom - bp["contentBottom"]), 2)
        blank_after = round(max(0.0, shared_bottom - ap["contentBottom"]), 2)
        if shifts or object_moves or abs(blank_before - blank_after) > 0.5:
            changed.append(
                {
                    "index": bp["index"],
                    "textBlockShifts": shifts,
                    "blankHeightBefore": blank_before,
                    "blankHeightAfter": blank_after,
                    "objectMoves": object_moves,
                }
            )

    return {
        "ok": True,
        "pageCountBefore": len(before_pages),
        "pageCountAfter": len(after_pages),
        "changedPages": changed,
        "contentAreaBefore": before["documentContentArea"],
        "contentAreaAfter": after["documentContentArea"],
        "blankReferenceBottom": round(shared_bottom, 2),
    }


def _match_block_shifts(before: list[dict[str, Any]], after: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """按文本精确匹配 + 位置最近匹配，输出位置变化。"""
    used: set[int] = set()
    shifts: list[dict[str, Any]] = []
    for b in before:
        match_index = None
        for j, a in enumerate(after):
            if j in used:
                continue
            if b.get("text") and a.get("text") and b["text"] == a["text"]:
                match_index = j
                break
        if match_index is None:
            # 退化为几何最近邻
            best = None
            for j, a in enumerate(after):
                if j in used:
                    continue
                d = abs(a["bbox"][1] - b["bbox"][1]) + abs(a["bbox"][0] - b["bbox"][0])
                if best is None or d < best[0]:
                    best = (d, j)
            if best and best[0] <= 40.0:
                match_index = best[1]
        if match_index is None:
            continue
        used.add(match_index)
        a = after[match_index]
        if any(abs(x - y) > 0.5 for x, y in zip(b["bbox"], a["bbox"])):
            shifts.append({"before": b["bbox"], "after": a["bbox"]})
    return shifts


def pymupdf_version() -> str:
    """PyMuPDF 包版本。"""
    value = getattr(_mupdf, "__version__", None)
    if isinstance(value, str) and value:
        return value
    try:
        ver = _mupdf.version  # type: ignore[attr-defined]
        if isinstance(ver, (tuple, list)):
            parts = [str(v) for v in ver if v is not None]
            if parts:
                return ".".join(parts[:2])
    except Exception:
        pass
    return "unknown"


def mupdf_version() -> str:
    """底层 MuPDF 库版本（用于报告渲染引擎差异）。

    PyMuPDF 的 version 是 VersionBind 元组，尾部可能带 None（未绑定字段），需要过滤。
    """
    try:
        ver = _mupdf.version  # type: ignore[attr-defined]
        if isinstance(ver, (tuple, list)):
            parts = [str(v) for v in ver if v is not None]
            return ".".join(parts) if parts else "unknown"
        if isinstance(ver, str):
            return ver
    except Exception:
        pass
    return "unknown"
