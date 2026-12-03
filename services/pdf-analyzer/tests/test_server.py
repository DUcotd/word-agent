"""HTTP 层测试：鉴权、Origin、重放、路径守卫、错误码。

用真实启动的 ThreadingHTTPServer（随机端口）走 http.client，不 mock 网络层。
"""

from __future__ import annotations

import json
import tempfile
import threading
import time
import unittest
import uuid
from http.client import HTTPConnection
from pathlib import Path

from pdf_analyzer.server import create_server
from pdf_analyzer.paths import state_dir

from .pdf_fixtures import make_text_pdf, to_base64


class ServerTestCase(unittest.TestCase):
    """每个用例启动一次真实服务。"""

    @classmethod
    def setUpClass(cls) -> None:
        cls.httpd, cls.service, cls.state = create_server("127.0.0.1", 0, token="test-token-fixed")
        cls.port = cls.httpd.server_address[1]
        cls.thread = threading.Thread(target=cls.httpd.serve_forever, daemon=True)
        cls.thread.start()
        cls._tmp = tempfile.TemporaryDirectory()
        cls.tmp = Path(cls._tmp.name)

    @classmethod
    def tearDownClass(cls) -> None:
        cls.httpd.shutdown()
        cls.httpd.server_close()
        cls._tmp.cleanup()

    # -- 工具 -------------------------------------------------------------

    def request(
        self,
        method: str,
        path: str,
        body: dict | None = None,
        headers: dict | None = None,
        omit: tuple[str, ...] = (),
    ) -> tuple[int, dict]:
        conn = HTTPConnection("127.0.0.1", self.port, timeout=30)
        payload = None
        if body is not None:
            payload = json.dumps(body).encode("utf-8")
        all_headers = {
            "Origin": "https://localhost:3000",
            "X-WAI-Token": "test-token-fixed",
            "X-WAI-Timestamp": str(int(time.time() * 1000)),
            "X-WAI-Nonce": uuid.uuid4().hex,
            "Content-Type": "application/json",
        }
        if headers:
            all_headers.update(headers)
        for key in omit:
            all_headers.pop(key, None)
        conn.request(method, path, body=payload, headers=all_headers)
        response = conn.getresponse()
        raw = response.read()
        conn.close()
        try:
            data = json.loads(raw.decode("utf-8")) if raw else {}
        except json.JSONDecodeError:
            data = {"_raw": raw.decode("utf-8", "replace")}
        return response.status, data

    # -- health -----------------------------------------------------------

    def test_health_ok_without_auth(self) -> None:
        status, data = self.request("GET", "/health", omit=("X-WAI-Token", "Origin"))
        self.assertEqual(status, 200)
        self.assertTrue(data["ok"])
        self.assertEqual(data["version"], "0.1.0")
        self.assertIn("pymupdfVersion", data)
        self.assertNotEqual(data["pymupdfVersion"], "unknown")

    def test_unknown_route_404(self) -> None:
        status, data = self.request("GET", "/nope")
        self.assertEqual(status, 404)
        self.assertEqual(data["code"], "NotFound")

    # -- 鉴权 -------------------------------------------------------------

    def test_missing_token_rejected(self) -> None:
        status, data = self.request("POST", "/analyze", {"path": "x"}, omit=("X-WAI-Token",))
        self.assertEqual(status, 401)
        self.assertEqual(data["code"], "Unauthorized")

    def test_wrong_token_rejected(self) -> None:
        status, data = self.request("POST", "/analyze", {"path": "x"}, {"X-WAI-Token": "wrong"})
        self.assertEqual(status, 401)

    def test_bad_origin_rejected(self) -> None:
        status, data = self.request("POST", "/analyze", {"path": "x"}, {"Origin": "https://evil.example.com"})
        self.assertEqual(status, 401)
        self.assertIn("Origin", data["message"])

    def test_missing_origin_rejected(self) -> None:
        status, _ = self.request("POST", "/analyze", {"path": "x"}, omit=("Origin",))
        self.assertEqual(status, 401)

    def test_stale_timestamp_rejected(self) -> None:
        old = str(int(time.time() * 1000) - 120_000)
        status, data = self.request("POST", "/analyze", {"path": "x"}, {"X-WAI-Timestamp": old})
        self.assertEqual(status, 401)
        self.assertIn("Timestamp", data["message"])

    def test_nonce_replay_rejected(self) -> None:
        nonce = uuid.uuid4().hex
        path = make_text_pdf(self.tmp / "replay.pdf", pages=1)
        body = {"path": str(path)}
        first_status, _ = self.request("POST", "/analyze", body, {"X-WAI-Nonce": nonce})
        second_status, data = self.request("POST", "/analyze", body, {"X-WAI-Nonce": nonce})
        self.assertEqual(first_status, 200)
        self.assertEqual(second_status, 401)
        self.assertIn("nonce", data["message"].lower())

    # -- 路径守卫 ---------------------------------------------------------

    def test_path_outside_temp_rejected(self) -> None:
        status, data = self.request("POST", "/analyze", {"path": "C:\\\\Windows\\\\notepad.exe"})
        self.assertEqual(status, 403)
        self.assertEqual(data["code"], "PathNotAllowed")

    def test_relative_path_rejected(self) -> None:
        status, data = self.request("POST", "/analyze", {"path": "relative.pdf"})
        self.assertEqual(status, 403)

    def test_non_pdf_extension_rejected(self) -> None:
        target = Path(state_dir()) / "tmp" / "fake.txt"
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text("not a pdf", encoding="utf-8")
        status, data = self.request("POST", "/analyze", {"path": str(target)})
        self.assertEqual(status, 403)
        self.assertIn("pdf", data["message"].lower())

    def test_missing_body_rejected(self) -> None:
        status, data = self.request("POST", "/analyze", {})
        self.assertEqual(status, 400)
        self.assertEqual(data["code"], "InvalidRequest")

    # -- 真实分析 ---------------------------------------------------------

    def test_analyze_real_pdf(self) -> None:
        path = make_text_pdf(Path(state_dir()) / "tmp" / "ok.pdf", pages=2)
        status, data = self.request("POST", "/analyze", {"path": str(path)})
        self.assertEqual(status, 200)
        self.assertEqual(data["pageCount"], 2)
        self.assertTrue(data["ok"])

    def test_analyze_base64(self) -> None:
        path = make_text_pdf(self.tmp / "b64.pdf", pages=1)
        status, data = self.request("POST", "/analyze", {"base64": to_base64(path)})
        self.assertEqual(status, 200)
        self.assertEqual(data["pageCount"], 1)

    def test_analyze_bad_base64(self) -> None:
        status, data = self.request("POST", "/analyze", {"base64": "!!!notbase64!!!"})
        self.assertEqual(status, 400)
        self.assertEqual(data["code"], "InvalidRequest")

    def test_analyze_corrupt_pdf(self) -> None:
        target = Path(state_dir()) / "tmp" / "corrupt.pdf"
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(b"%PDF-1.7 garbage")
        status, data = self.request("POST", "/analyze", {"path": str(target)})
        self.assertEqual(status, 422)
        self.assertEqual(data["code"], "PdfUnreadable")

    # -- diff -------------------------------------------------------------

    def test_diff_real_pdfs(self) -> None:
        before = make_text_pdf(Path(state_dir()) / "tmp" / "d1.pdf", pages=2)
        after = make_text_pdf(Path(state_dir()) / "tmp" / "d2.pdf", pages=3)
        status, data = self.request("POST", "/diff", {"beforePath": str(before), "afterPath": str(after)})
        self.assertEqual(status, 200)
        self.assertEqual(data["pageCountBefore"], 2)
        self.assertEqual(data["pageCountAfter"], 3)

    def test_diff_missing_field(self) -> None:
        status, data = self.request("POST", "/diff", {"beforePath": "x"})
        self.assertEqual(status, 400)
        self.assertEqual(data["code"], "InvalidRequest")

    # -- CORS -------------------------------------------------------------

    def test_options_preflight_allowed(self) -> None:
        conn = HTTPConnection("127.0.0.1", self.port, timeout=10)
        conn.request("OPTIONS", "/analyze", headers={"Origin": "https://localhost:3000"})
        response = conn.getresponse()
        response.read()
        self.assertEqual(response.status, 204)
        self.assertEqual(response.getheader("Access-Control-Allow-Origin"), "https://localhost:3000")
        conn.close()

    def test_options_preflight_rejected(self) -> None:
        conn = HTTPConnection("127.0.0.1", self.port, timeout=10)
        conn.request("OPTIONS", "/analyze", headers={"Origin": "https://evil.example.com"})
        response = conn.getresponse()
        response.read()
        self.assertEqual(response.status, 403)
        conn.close()


if __name__ == "__main__":
    unittest.main()
