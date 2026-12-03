"""路径守卫与安全工具单元测试。"""

from __future__ import annotations

import os
import tempfile
import unittest
from pathlib import Path

from pdf_analyzer.errors import PathNotAllowed
from pdf_analyzer.paths import allowed_roots, resolve_pdf_path, state_dir
from pdf_analyzer.security import (
    NonceCache,
    origin_allowed,
    timestamp_fresh,
    token_matches,
)

from .pdf_fixtures import make_text_pdf


class PathGuardTestCase(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.tmp = Path(self._tmp.name)

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_state_dir_exists(self) -> None:
        path = state_dir()
        self.assertTrue(path.is_dir())
        self.assertEqual(path.name, "WordAgent")

    def test_allowed_roots_contains_temp(self) -> None:
        roots = allowed_roots()
        self.assertTrue(any(os.path.normcase(str(r)) == os.path.normcase(os.environ.get("TEMP", "")) for r in roots))

    def test_extra_root_allows_custom_dir(self) -> None:
        pdf = make_text_pdf(self.tmp / "a.pdf", pages=1)
        resolved = resolve_pdf_path(str(pdf), (str(self.tmp),))
        self.assertEqual(resolved.suffix.lower(), ".pdf")

    def test_sibling_of_allowed_root_rejected(self) -> None:
        """同前缀兄弟目录不能被误判为位于允许目录内（分段比较的回归测试）。"""
        sibling = Path(os.environ.get("TEMP", str(self.tmp)) + "2")
        try:
            sibling.mkdir(parents=True, exist_ok=True)
            pdf = make_text_pdf(sibling / "a.pdf", pages=1)
        except OSError:
            self.skipTest("无法创建 TEMP 的兄弟目录")
        try:
            with self.assertRaises(PathNotAllowed):
                resolve_pdf_path(str(pdf))
        finally:
            try:
                pdf.unlink()
                sibling.rmdir()
            except OSError:
                pass

    def test_file_inside_temp_allowed(self) -> None:
        pdf = make_text_pdf(Path(os.environ.get("TEMP", str(self.tmp))) / "guard_ok.pdf", pages=1)
        try:
            resolved = resolve_pdf_path(str(pdf))
            self.assertTrue(resolved.is_file())
        finally:
            pdf.unlink(missing_ok=True)

    def test_unc_rejected(self) -> None:
        with self.assertRaises(PathNotAllowed):
            resolve_pdf_path(r"\\\\server\\share\\a.pdf")

    def test_nonexistent_rejected(self) -> None:
        with self.assertRaises(PathNotAllowed):
            resolve_pdf_path(str(self.tmp / "missing.pdf"), (str(self.tmp),))

    def test_directory_rejected(self) -> None:
        with self.assertRaises(PathNotAllowed):
            resolve_pdf_path(str(self.tmp), (str(self.tmp),))


class SecurityTestCase(unittest.TestCase):
    def test_origin_whitelist(self) -> None:
        from pdf_analyzer.security import ALLOWED_ORIGIN_PREFIXES

        self.assertTrue(origin_allowed("https://localhost:3000", ALLOWED_ORIGIN_PREFIXES))
        self.assertTrue(origin_allowed("http://127.0.0.1:8080", ALLOWED_ORIGIN_PREFIXES))
        self.assertFalse(origin_allowed("https://evil.com", ALLOWED_ORIGIN_PREFIXES))
        self.assertFalse(origin_allowed(None, ALLOWED_ORIGIN_PREFIXES))
        self.assertFalse(origin_allowed("", ALLOWED_ORIGIN_PREFIXES))

    def test_token_compare(self) -> None:
        self.assertTrue(token_matches("abc", "abc"))
        self.assertFalse(token_matches("abc", "abd"))
        self.assertFalse(token_matches("abc", None))

    def test_timestamp_window(self) -> None:
        now = 1_700_000_000_000
        ok, _ = timestamp_fresh(str(now - 1000), 60_000, now)
        self.assertTrue(ok)
        bad, reason = timestamp_fresh(str(now - 120_000), 60_000, now)
        self.assertFalse(bad)
        self.assertIn("偏差", reason)
        missing, _ = timestamp_fresh(None, 60_000, now)
        self.assertFalse(missing)

    def test_nonce_cache(self) -> None:
        cache = NonceCache(ttl_seconds=60)
        self.assertTrue(cache.check_and_add("n1", now=1000.0))
        self.assertFalse(cache.check_and_add("n1", now=1000.0))
        self.assertTrue(cache.check_and_add("n2", now=1001.0))
        # 过期后可再次使用（窗口外不视为重放）
        self.assertTrue(cache.check_and_add("n1", now=1100.0))


if __name__ == "__main__":
    unittest.main()
