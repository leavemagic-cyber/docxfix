from __future__ import annotations

import io
import json
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path

from docx import Document

from docxfix.cli import main
from docxfix.schemes import get_scheme


class CliTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory()
        self.root = Path(self.temporary.name)

    def tearDown(self) -> None:
        self.temporary.cleanup()

    def test_exports_and_imports_numbering_rule_pack(self) -> None:
        exported = self.root / "english-legal.json"
        with redirect_stdout(io.StringIO()):
            self.assertEqual(
                main(["schemes", "--export", "en-legal", "--output", str(exported)]),
                0,
            )
        payload = json.loads(exported.read_text(encoding="utf-8"))
        self.assertEqual(payload["schema"], "docxfix-numbering-scheme/v1")
        self.assertEqual(payload["id"], "en-legal")

        payload["id"] = "team-contract"
        custom = self.root / "team-contract.json"
        custom.write_text(json.dumps(payload), encoding="utf-8")
        source = self.root / "contract.docx"
        document = Document()
        document.add_paragraph("I. Scope")
        document.add_paragraph("A. Definitions")
        document.save(source)

        output = io.StringIO()
        with redirect_stdout(output):
            self.assertEqual(
                main(["scan", str(source), "--scheme-file", str(custom)]),
                0,
            )
        report = json.loads(output.getvalue())
        self.assertEqual(report["scheme"], "team-contract")
        self.assertEqual([item["level"] for item in report["candidates"]], [0, 1])

        fixed = self.root / "contract-fixed.docx"
        evidence = self.root / "contract-report.json"
        with redirect_stdout(io.StringIO()):
            self.assertEqual(
                main(
                    [
                        "fix",
                        str(source),
                        "--scheme-file",
                        str(custom),
                        "--output",
                        str(fixed),
                        "--report",
                        str(evidence),
                    ]
                ),
                0,
            )
        repair = json.loads(evidence.read_text(encoding="utf-8"))
        self.assertEqual(repair["summary"]["numbering_converted"], 2)
        self.assertEqual(repair["applied_changes"][0]["before"], "I. Scope")
        self.assertEqual(repair["applied_changes"][0]["after"], "Scope")

    def test_export_refuses_to_overwrite_existing_rule_pack(self) -> None:
        target = self.root / "existing.json"
        target.write_text("keep", encoding="utf-8")
        with self.assertRaises(FileExistsError), redirect_stdout(io.StringIO()):
            main(["schemes", "--export", get_scheme("decimal").id, "-o", str(target)])
        self.assertEqual(target.read_text(encoding="utf-8"), "keep")

    def test_existing_report_prevents_partial_fixed_copy(self) -> None:
        source = self.root / "source.docx"
        Document().save(source)
        report = self.root / "existing.json"
        report.write_text("keep", encoding="utf-8")

        with self.assertRaises(FileExistsError), redirect_stdout(io.StringIO()):
            main(["fix", str(source), "--report", str(report)])

        self.assertFalse((self.root / "source-fixed.docx").exists())
        self.assertEqual(report.read_text(encoding="utf-8"), "keep")

    def test_bilingual_json_reconfigures_legacy_windows_stdout(self) -> None:
        raw = io.BytesIO()
        legacy_stdout = io.TextIOWrapper(raw, encoding="cp950")
        with redirect_stdout(legacy_stdout):
            self.assertEqual(main(["schemes", "--export", "tw-common"]), 0)
        legacy_stdout.flush()

        payload = json.loads(raw.getvalue().decode("utf-8"))
        self.assertIn("〇", payload["levels"][0]["marker_pattern"])


if __name__ == "__main__":
    unittest.main()
