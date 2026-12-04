"""上传临时文件的清理。

为什么单独一个文件：这些用例关心的是"文档正文的明文副本会不会留在磁盘上"，
与 HTTP 鉴权/路径守卫是两件事，混在一起会让失败原因难以定位。
"""

from __future__ import annotations

import base64
import os
import time
import unittest
from pathlib import Path

from pdf_analyzer import server as server_module
from pdf_analyzer.paths import export_dir, state_dir
from pdf_analyzer.server import PdfAnalyzerService, sweep_stale_uploads


#: 一个结构最小、PyMuPDF 打不开的 PDF。用它是因为我们只关心"文件有没有被删"，
#: 不关心分析是否成功——失败路径同样必须清理。
MINIMAL_PDF = (
    b"%PDF-1.4\n"
    b"1 0 obj<</Type/Catalog/Pages 2 0 R>>endobj\n"
    b"2 0 obj<</Type/Pages/Kids[3 0 R]/Count 1>>endobj\n"
    b"3 0 obj<</Type/Page/Parent 2 0 R/MediaBox[0 0 200 200]>>endobj\n"
    b"trailer<</Root 1 0 R>>\n%%EOF\n"
)


class UploadCleanupTestCase(unittest.TestCase):
    def setUp(self) -> None:
        self.service = PdfAnalyzerService("token", (), state_dir())
        self.dir = export_dir()
        self._before = {p.name for p in self.dir.glob("upload_*")}

    def tearDown(self) -> None:
        for path in self.dir.glob("upload_*"):
            if path.name not in self._before:
                path.unlink(missing_ok=True)

    def _uploads(self) -> set[str]:
        return {p.name for p in self.dir.glob("upload_*")}

    def test_uploaded_base64_is_deleted_after_analysis(self) -> None:
        """分析结束后不留明文副本——无论成功还是失败。"""
        payload = {"base64": base64.b64encode(MINIMAL_PDF).decode("ascii")}
        try:
            self.service.analyze(payload)
        except Exception:
            # 玩具 PDF 打不开是预期的；关键是 finally 里的清理必须执行。
            pass
        self.assertEqual(self._uploads(), self._before)

    def test_caller_supplied_path_is_never_deleted(self) -> None:
        """调用方传来的 path 属于用户自己的文件，删了就是破坏用户数据。"""
        target = self.dir / "user-document.pdf"
        target.write_bytes(MINIMAL_PDF)
        try:
            try:
                self.service.analyze({"path": str(target)})
            except Exception:
                pass
            self.assertTrue(target.exists())
        finally:
            target.unlink(missing_ok=True)

    def test_sweep_removes_only_stale_uploads(self) -> None:
        stale = self.dir / f"{server_module.UPLOAD_PREFIX}stale{server_module.UPLOAD_SUFFIX}"
        stale.write_bytes(MINIMAL_PDF)
        old = time.time() - server_module.UPLOAD_MAX_AGE_SECONDS - 60
        os.utime(stale, (old, old))

        fresh = self.dir / f"{server_module.UPLOAD_PREFIX}fresh{server_module.UPLOAD_SUFFIX}"
        fresh.write_bytes(MINIMAL_PDF)

        unrelated = self.dir / "notes.txt"
        unrelated.write_text("不是上传文件", encoding="utf-8")

        try:
            removed = sweep_stale_uploads()
            self.assertGreaterEqual(removed, 1)
            self.assertFalse(stale.exists())
            self.assertTrue(fresh.exists())
            self.assertTrue(unrelated.exists())
        finally:
            fresh.unlink(missing_ok=True)
            unrelated.unlink(missing_ok=True)


if __name__ == "__main__":
    unittest.main()
