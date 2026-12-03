"""PDF 分析核心逻辑测试（真实 PDF 几何）。"""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from pdf_analyzer.analyze import (
    DEFAULT_BLANK_RATIO,
    analyze_pdf,
    diff_pdf,
    mupdf_version,
    pymupdf_version,
)

from .pdf_fixtures import (
    A4,
    make_big_blank_pdf,
    make_header_footer_pdf,
    make_image_pdf,
    make_short_then_new_page_pdf,
    make_table_pdf,
    make_text_pdf,
)


class AnalyzeTestCase(unittest.TestCase):
    """所有用例都在临时目录里生成真实 PDF。"""

    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.tmp = Path(self._tmp.name)

    def tearDown(self) -> None:
        self._tmp.cleanup()

    # -- 基础指标 ---------------------------------------------------------

    def test_page_size_and_count(self) -> None:
        path = make_text_pdf(self.tmp / "text.pdf", pages=3)
        result = analyze_pdf(str(path))
        self.assertTrue(result["ok"])
        self.assertEqual(result["pageCount"], 3)
        first = result["pages"][0]
        self.assertAlmostEqual(first["width"], A4[0], places=1)
        self.assertAlmostEqual(first["height"], A4[1], places=1)

    def test_margins_inferred_from_geometry(self) -> None:
        path = make_text_pdf(self.tmp / "text.pdf", pages=2, margin=90.0)
        result = analyze_pdf(str(path))
        margins = result["documentMargins"]
        # 文本基线在 margin+12，bbox 顶部会略高于基线，允许 12pt 容差
        self.assertAlmostEqual(margins["left"], 90.0, delta=1.0)
        self.assertAlmostEqual(margins["top"], 90.0, delta=14.0)
        self.assertEqual(result["marginSource"], "inferred-from-pdf-geometry")
        area = result["documentContentArea"]
        self.assertLess(area["x0"], area["x1"])
        self.assertLess(area["y0"], area["y1"])

    def test_text_blocks_have_bbox_and_text(self) -> None:
        path = make_text_pdf(self.tmp / "text.pdf", pages=1, lines=5)
        result = analyze_pdf(str(path))
        blocks = result["pages"][0]["textBlocks"]
        self.assertGreaterEqual(len(blocks), 1)
        joined = " ".join(b.get("text", "") for b in blocks)
        self.assertIn("line 1", joined)
        for block in blocks:
            self.assertEqual(len(block["bbox"]), 4)

    def test_text_can_be_excluded(self) -> None:
        path = make_text_pdf(self.tmp / "text.pdf", pages=1, lines=3)
        result = analyze_pdf(str(path), {"includeText": False})
        self.assertFalse(result["textIncluded"])
        for block in result["pages"][0]["textBlocks"]:
            self.assertNotIn("text", block)

    def test_coverage_between_zero_and_one(self) -> None:
        path = make_text_pdf(self.tmp / "text.pdf", pages=2)
        result = analyze_pdf(str(path))
        for page in result["pages"]:
            self.assertGreaterEqual(page["coverage"], 0.0)
            self.assertLessEqual(page["coverage"], 1.0)
        # 满页文本应当有可观覆盖率
        self.assertGreater(result["pages"][0]["coverage"], 0.15)

    # -- 页眉页脚 ---------------------------------------------------------

    def test_header_footer_split(self) -> None:
        path = make_header_footer_pdf(self.tmp / "hf.pdf", pages=3)
        result = analyze_pdf(str(path))
        page = result["pages"][0]
        self.assertIsNotNone(page["header"], "应识别出页眉")
        self.assertIsNotNone(page["footer"], "应识别出页脚")
        self.assertIn("WordAgent", page["header"]["text"])
        self.assertLess(page["header"]["bbox"][3], page["height"] * 0.12)
        self.assertGreater(page["footer"]["bbox"][1], page["height"] * 0.88)

    def test_no_header_when_absent(self) -> None:
        path = make_text_pdf(self.tmp / "plain.pdf", pages=2)
        result = analyze_pdf(str(path))
        # 正文块从页边距开始，不应被误判为页眉
        self.assertIsNone(result["pages"][0]["header"])

    # -- 表格 / 图片 ------------------------------------------------------

    def test_table_borders_detected(self) -> None:
        path = make_table_pdf(self.tmp / "table.pdf")
        result = analyze_pdf(str(path))
        borders = result["pages"][0]["tableBorders"]
        self.assertGreaterEqual(len(borders), 1, "应聚出至少一个表格区域")
        box = borders[0]["bbox"]
        self.assertGreater(box[2] - box[0], 300)
        self.assertGreater(box[3] - box[1], 80)

    def test_image_blocks_detected(self) -> None:
        path = make_image_pdf(self.tmp / "image.pdf")
        result = analyze_pdf(str(path))
        images = result["pages"][0]["imageBlocks"]
        self.assertGreaterEqual(len(images), 1)
        box = images[0]["bbox"]
        self.assertAlmostEqual(box[0], 72.0, delta=2.0)

    # -- 留白分类 ---------------------------------------------------------

    def test_blank_classification_fields(self) -> None:
        path = make_text_pdf(self.tmp / "text.pdf", pages=2)
        result = analyze_pdf(str(path))
        blank = result["pages"][0]["blankSpace"]
        for key in ("bottomGapPt", "topGapPt", "classification", "reason", "confidence", "signals"):
            self.assertIn(key, blank)
        self.assertGreaterEqual(blank["bottomGapPt"], 0.0)
        self.assertGreaterEqual(blank["confidence"], 0.0)
        self.assertLessEqual(blank["confidence"], 1.0)

    def test_short_page_flagged_as_anomaly(self) -> None:
        path = make_big_blank_pdf(self.tmp / "blank.pdf", pages=3)
        result = analyze_pdf(str(path))
        page2 = result["pages"][1]
        self.assertGreater(page2["blankSpace"]["bottomGapPt"], 200.0)
        self.assertNotEqual(page2["blankSpace"]["classification"], "normal")

    def test_paragraph_pagebreak_signal(self) -> None:
        path = make_short_then_new_page_pdf(self.tmp / "pb.pdf")
        result = analyze_pdf(str(path))
        # 中间页是短页，两侧都是满页，因此留白可度量
        blank = result["pages"][1]["blankSpace"]
        self.assertGreater(blank["bottomGapPt"], 100.0)
        self.assertNotEqual(blank["classification"], "normal")
        self.assertIn("paragraph-ends-short", blank["signals"])

    def test_last_page_is_whitelisted(self) -> None:
        path = make_big_blank_pdf(self.tmp / "blank.pdf", pages=3)
        result = analyze_pdf(str(path))
        last = result["pages"][-1]
        if last["blankSpace"]["bottomGapPt"] / 700.0 >= DEFAULT_BLANK_RATIO:
            self.assertEqual(last["blankSpace"]["classification"], "whitelisted")

    def test_blank_threshold_option(self) -> None:
        path = make_big_blank_pdf(self.tmp / "blank.pdf", pages=3)
        strict = analyze_pdf(str(path), {"blankThresholdRatio": 0.01})
        loose = analyze_pdf(str(path), {"blankThresholdRatio": 0.95})
        strict_non_normal = sum(1 for p in strict["pages"] if p["blankSpace"]["classification"] != "normal")
        loose_non_normal = sum(1 for p in loose["pages"] if p["blankSpace"]["classification"] != "normal")
        self.assertGreaterEqual(strict_non_normal, loose_non_normal)

    # -- 分页范围 ---------------------------------------------------------

    def test_page_range(self) -> None:
        path = make_text_pdf(self.tmp / "text.pdf", pages=4)
        result = analyze_pdf(str(path), {"fromPage": 2, "toPage": 3})
        self.assertEqual(result["pageCount"], 2)
        self.assertEqual([p["index"] for p in result["pages"]], [2, 3])

    def test_reports_document_page_count_separately(self) -> None:
        # 只给 pageCount 会让调用方把"分析了 2 页"当成"文档只有 2 页"，
        # 进而得出"全文没有异常留白"的错误结论。
        path = make_text_pdf(self.tmp / "text.pdf", pages=4)
        result = analyze_pdf(str(path), {"fromPage": 2, "toPage": 3})
        self.assertEqual(result["documentPageCount"], 4)
        self.assertEqual(result["analyzedPageCount"], 2)
        self.assertEqual(result["analyzedRange"], {"from": 2, "to": 3})

    def test_max_pages_does_not_shrink_document_page_count(self) -> None:
        path = make_text_pdf(self.tmp / "text.pdf", pages=10)
        result = analyze_pdf(str(path), {"maxPages": 3})
        self.assertEqual(result["documentPageCount"], 10)
        self.assertEqual(result["analyzedPageCount"], 3)
        self.assertEqual(result["pageCount"], 3)

    # -- diff -------------------------------------------------------------

    def test_diff_detects_blank_change(self) -> None:
        before = make_big_blank_pdf(self.tmp / "before.pdf", pages=3)
        after = make_text_pdf(self.tmp / "after.pdf", pages=3)
        result = diff_pdf(str(before), str(after))
        self.assertTrue(result["ok"])
        self.assertEqual(result["pageCountBefore"], 3)
        self.assertEqual(result["pageCountAfter"], 3)
        self.assertGreaterEqual(len(result["changedPages"]), 1)
        changed = result["changedPages"][0]
        for key in ("index", "textBlockShifts", "blankHeightBefore", "blankHeightAfter", "objectMoves"):
            self.assertIn(key, changed)

    def test_diff_identical_is_empty(self) -> None:
        path = make_text_pdf(self.tmp / "same.pdf", pages=2)
        result = diff_pdf(str(path), str(path))
        self.assertEqual(result["changedPages"], [])

    def test_diff_detects_blank_height_change_same_layout(self) -> None:
        """同一版式下只减少行数：留白高度必须被判为变化（用共同基准度量）。"""
        full = make_text_pdf(self.tmp / "full.pdf", pages=2, lines=20)
        sparse = make_text_pdf(self.tmp / "sparse.pdf", pages=2, lines=8)
        result = diff_pdf(str(full), str(sparse))
        self.assertGreaterEqual(len(result["changedPages"]), 1)
        page = result["changedPages"][0]
        self.assertGreater(page["blankHeightAfter"] - page["blankHeightBefore"], 100.0)
        self.assertIn("blankReferenceBottom", result)

    def test_diff_page_count_change(self) -> None:
        before = make_text_pdf(self.tmp / "b.pdf", pages=2)
        after = make_text_pdf(self.tmp / "a.pdf", pages=3)
        result = diff_pdf(str(before), str(after))
        self.assertEqual(result["pageCountBefore"], 2)
        self.assertEqual(result["pageCountAfter"], 3)

    # -- 版本信息 ---------------------------------------------------------

    def test_versions_reported(self) -> None:
        self.assertNotEqual(pymupdf_version(), "unknown")
        self.assertNotEqual(mupdf_version(), "unknown")


if __name__ == "__main__":
    unittest.main()
