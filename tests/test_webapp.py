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
    def test_editor_is_default_home_and_all_assets_are_local(self) -> None:
        for route, expected in (
            ("/", "改這一段"),
            ("/editor.js", "/api/editor/preview"),
            ("/editor.css", ".work-grid"),
        ):
            with urllib.request.urlopen(f"{self.base_url}{route}") as response:
                content = response.read().decode("utf-8")
                self.assertIn(expected, content)
                self.assertIn("default-src 'self'", response.headers["Content-Security-Policy"])

    def test_editor_preview_save_and_download_both_formats(self) -> None:
        from test_editing import docx_fixture, odt_fixture

        from docxfix.editing import PackageEditor

        for suffix, fixture in (("docx", docx_fixture), ("odt", odt_fixture)):
            source = self.root / f"editable.{suffix}"
            fixture(source)
            request = urllib.request.Request(
                f"{self.base_url}/api/editor/open?filename=editable.{suffix}&target=moda",
                data=source.read_bytes(),
                method="POST",
            )
            with urllib.request.urlopen(request) as response:
                opened = json.loads(response.read())
            self.assertEqual(opened["report"]["kind"], suffix)
            self.assertEqual(opened["report"]["compatibility"]["target"], "moda")
            payload = {
                "token": opened["token"],
                "target": "moda",
                "operations": [
                    {
                        "ids": ["1"],
                        "level": 4,
                        "counter": "restart",
                        "marker": {"format": "lowerLetter", "template": "{n}."},
                    },
                ],
            }
            preview, _ = self._json_request("/api/editor/preview", payload)
            self.assertEqual(preview["report"]["paragraphs"][1]["marker"], "a.")
            self.assertEqual(preview["report"]["paragraphs"][1]["level"], 4)
            self.assertIsNone(self.server.store.get(opened["token"]).output)
            with self.assertRaises(urllib.error.HTTPError) as stale:
                self._json_request("/api/editor/save", {**payload, "previewHash": "stale"})
            self.assertEqual(stale.exception.code, 400)
            saved, _ = self._json_request(
                "/api/editor/save",
                {
                    **payload,
                    "previewHash": preview["previewHash"],
                },
            )
            with urllib.request.urlopen(self.base_url + saved["downloadUrl"]) as response:
                output = self.root / f"edited.{suffix}"
                output.write_bytes(response.read())
                self.assertIn(f"editable-fixed.{suffix}", response.headers["Content-Disposition"])
            self.assertEqual(PackageEditor(output).paragraphs()[1]["marker"], "a.")
            with urllib.request.urlopen(self.base_url + saved["reportUrl"]) as response:
                report = json.loads(response.read())
                self.assertFalse(report["integrity"]["render_verified"])
                self.assertTrue(report["integrity"]["preserved_parts"])
            undo, _ = self._json_request(
                "/api/editor/preview",
                {
                    "token": opened["token"],
                    "operations": [],
                    "target": "word",
                },
            )
            self.assertEqual(undo["report"]["paragraphs"], opened["report"]["paragraphs"])

    def test_editor_previews_link_changes_even_when_visible_numbers_stay_the_same(self) -> None:
        from test_editing import docx_fixture, odt_fixture

        from docxfix.editing import PackageEditor

        for suffix, fixture in (("docx", docx_fixture), ("odt", odt_fixture)):
            source = self.root / f"independent.{suffix}"
            fixture(source)
            editor = PackageEditor(source)
            editor.apply(
                [
                    {
                        "ids": ["0", "1"],
                        "level": 1,
                        "counter": "restart",
                        "marker": {"format": "decimal", "template": "{n}."},
                    },
                    {"ids": ["1"], "counter": "start", "start": 2},
                ]
            )
            independent = self.root / f"ready.{suffix}"
            editor.save(independent)
            request = urllib.request.Request(
                f"{self.base_url}/api/editor/open?filename=independent.{suffix}",
                data=independent.read_bytes(),
                method="POST",
            )
            with urllib.request.urlopen(request) as response:
                opened = json.loads(response.read())
            preview, _ = self._json_request(
                "/api/editor/preview",
                {
                    "token": opened["token"],
                    "operations": [{"ids": ["1"], "counter": "link", "continue_from": "0"}],
                },
            )
            changed = next(item for item in preview["changes"] if item["id"] == "1")
            self.assertEqual(changed["before"]["marker"], "2.")
            self.assertEqual(changed["after"]["marker"], "2.")
            self.assertNotEqual(changed["before"]["group"], changed["after"]["group"])
            self.assertEqual(preview["report"]["paragraphs"][0]["group"], changed["after"]["group"])

    def test_editor_malformed_upload_returns_error_and_removes_temporary_file(self) -> None:
        request = urllib.request.Request(
            f"{self.base_url}/api/editor/open?filename=broken.odt",
            data=b"not an odt",
            method="POST",
        )
        with self.assertRaises(urllib.error.HTTPError) as invalid:
            urllib.request.urlopen(request)
        self.assertEqual(invalid.exception.code, 400)
        self.assertEqual(list(self.server.store.root.iterdir()), [])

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
        with urllib.request.urlopen(f"{self.base_url}/repair") as response:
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
