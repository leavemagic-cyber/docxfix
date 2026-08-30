from __future__ import annotations

import hashlib
import json
import tempfile
import threading
import unittest
import urllib.error
import urllib.request
import zipfile
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

from docxfix.webapp import DocxFixServer, RequestHandler, SessionStore, run_server


def _fixture(path: Path) -> None:
    document = Document()
    document.add_paragraph("測試封面")
    document.add_paragraph("摘要")
    document.add_paragraph("　　這是完全合成而且足夠長的摘要測試文字。")
    document.add_paragraph("一、 本文開始")
    table = document.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "欄位"
    table.cell(0, 1).text = "內容"
    table.cell(1, 0).text = "1"
    table.cell(1, 1).text = "合成資料"
    document.save(path)


class WebAppTests(unittest.TestCase):
    def test_server_refuses_non_loopback_bind(self) -> None:
        with self.assertRaisesRegex(ValueError, "only binds"):
            run_server("0.0.0.0", open_browser=False)

    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory()
        self.root = Path(self.temporary.name)
        self.source = self.root / "介面測試.docx"
        _fixture(self.source)
        self.before_hash = hashlib.sha256(self.source.read_bytes()).hexdigest()
        self.server = DocxFixServer(("127.0.0.1", 0), RequestHandler)
        self.server.store = SessionStore(self.root / "sessions")
        self.server.store.root.mkdir()
        self.thread = threading.Thread(target=self.server.serve_forever, daemon=True)
        self.thread.start()
        self.base_url = f"http://127.0.0.1:{self.server.server_port}"

    def tearDown(self) -> None:
        self.server.shutdown()
        self.server.server_close()
        self.thread.join(timeout=3)
        self.temporary.cleanup()

    def _json_request(
        self, route: str, payload: dict[str, object]
    ) -> tuple[dict[str, object], dict[str, str]]:
        request = urllib.request.Request(
            f"{self.base_url}{route}",
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(request) as response:
            return json.loads(response.read()), dict(response.headers)

    def test_home_and_end_to_end_local_api(self) -> None:
        with urllib.request.urlopen(f"{self.base_url}/") as response:
            html = response.read().decode("utf-8")
            self.assertIn("把土法排版，修回真正的 Word 結構", html)
            self.assertIn('id="toggleSchemes"', html)
            self.assertIn('id="schemeFileInput"', html)
            self.assertIn("更換題號", html)
            self.assertIn("default-src 'self'", response.headers["Content-Security-Policy"])

        with urllib.request.urlopen(f"{self.base_url}/assets/docxfix-icon.png") as response:
            icon = response.read()
            self.assertEqual(response.headers["Content-Type"], "image/png")
            self.assertTrue(icon.startswith(b"\x89PNG\r\n\x1a\n"))

        scan_request = urllib.request.Request(
            f"{self.base_url}/api/scan?filename=sample.docx&scheme=tw-common",
            data=self.source.read_bytes(),
            headers={"Content-Type": "application/octet-stream"},
            method="POST",
        )
        with urllib.request.urlopen(scan_request) as response:
            scan_payload = json.loads(response.read())
        token = scan_payload["token"]
        report = scan_payload["report"]
        self.assertEqual(report["scheme"], "tw-common")
        self.assertTrue(report["paragraphs"])
        selected = [item["id"] for item in report["candidates"] if item["selected_by_default"]]

        fixed, _ = self._json_request(
            "/api/fix",
            {
                "token": token,
                "scheme": "tw-common",
                "candidateIds": selected,
                "toc": {"enabled": False},
                "pagination": {
                    "enabled": True,
                    "mode": "continuous",
                    "format": "lowerRoman",
                    "start": 3,
                },
                "tables": {
                    "enabled": True,
                    "repeatHeaderRows": 1,
                    "rowPolicy": "allow_split",
                },
            },
        )
        self.assertTrue(fixed["downloadUrl"].startswith("/api/download/"))
        self.assertTrue(fixed["reportUrl"].startswith("/api/report/"))
        self.assertEqual(fixed["report"]["input_path"], "sample.docx")
        self.assertEqual(fixed["report"]["summary"]["numbering_converted"], 1)
        with urllib.request.urlopen(f"{self.base_url}{fixed['downloadUrl']}") as response:
            output = response.read()
            disposition = response.headers["Content-Disposition"]
        self.assertIn("sample-fixed.docx", disposition)
        output_path = self.root / "download.docx"
        output_path.write_bytes(output)
        self.assertTrue(zipfile.is_zipfile(output_path))
        fixed_document = Document(output_path)
        page_type = fixed_document.sections[0]._sectPr.find(qn("w:pgNumType"))
        self.assertEqual(page_type.get(qn("w:fmt")), "lowerRoman")
        self.assertEqual(hashlib.sha256(self.source.read_bytes()).hexdigest(), self.before_hash)

        with urllib.request.urlopen(f"{self.base_url}{fixed['reportUrl']}") as response:
            repair_report = json.loads(response.read())
            report_disposition = response.headers["Content-Disposition"]
        self.assertIn("sample-docxfix-report.json", report_disposition)
        self.assertEqual(repair_report["output_path"], "sample-fixed.docx")
        self.assertEqual(repair_report["applied_changes"][0]["status"], "applied")

    def test_validates_and_uses_custom_numbering_rule_pack(self) -> None:
        with urllib.request.urlopen(f"{self.base_url}/api/schemes") as response:
            schemes = json.loads(response.read())["schemes"]
        built_in = next(item for item in schemes if item["id"] == "tw-common")
        custom = built_in["definition"]
        custom["id"] = "team-outline"
        validated, _ = self._json_request(
            "/api/schemes/validate",
            {"scheme": "custom", "schemeDefinition": custom},
        )
        self.assertEqual(validated["scheme"]["id"], "team-outline")
        self.assertEqual(validated["scheme"]["preview"], built_in["preview"])

        scan_request = urllib.request.Request(
            f"{self.base_url}/api/scan?filename=sample.docx&scheme=auto",
            data=self.source.read_bytes(),
            headers={"Content-Type": "application/octet-stream"},
            method="POST",
        )
        with urllib.request.urlopen(scan_request) as response:
            token = json.loads(response.read())["token"]

        rescanned, _ = self._json_request(
            "/api/rescan",
            {"token": token, "scheme": "custom", "schemeDefinition": custom},
        )
        self.assertEqual(rescanned["report"]["scheme"], "team-outline")
        selected = [
            item["id"] for item in rescanned["report"]["candidates"] if item["selected_by_default"]
        ]
        fixed, _ = self._json_request(
            "/api/fix",
            {
                "token": token,
                "scheme": "team-outline",
                "schemeDefinition": custom,
                "candidateIds": selected,
                "toc": {"enabled": False},
                "pagination": {"enabled": False},
                "tables": {"enabled": False},
            },
        )
        self.assertEqual(fixed["report"]["scheme"], "team-outline")
        self.assertTrue(fixed["report"]["applied_candidate_ids"])

    def test_rejects_non_local_host_header(self) -> None:
        request = urllib.request.Request(
            f"{self.base_url}/api/schemes",
            headers={"Host": "outside.example"},
        )
        with self.assertRaises(urllib.error.HTTPError) as caught:
            urllib.request.urlopen(request)
        self.assertEqual(caught.exception.code, 403)

    def test_rejects_cross_origin_post(self) -> None:
        request = urllib.request.Request(
            f"{self.base_url}/api/rescan",
            data=b"{}",
            headers={"Content-Type": "application/json", "Origin": "https://outside.example"},
            method="POST",
        )
        with self.assertRaises(urllib.error.HTTPError) as caught:
            urllib.request.urlopen(request)
        self.assertEqual(caught.exception.code, 403)


if __name__ == "__main__":
    unittest.main()
