"""Exercise edited synthetic documents in an installed LibreOffice renderer.

Development-only check; LibreOffice and pypdf are not application dependencies.
Run: uv run --with pypdf python scripts/verify_office_roundtrip.py
"""

from __future__ import annotations

import json
import shutil
import subprocess
import sys
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from pypdf import PdfReader

from docxfix.editing import NS, PackageEditor, element, xml_bytes

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tests"))
from test_editing import docx_fixture, odt_fixture  # noqa: E402


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    office = shutil.which("soffice") or r"C:\Program Files\LibreOffice\program\soffice.com"
    if not Path(office).is_file():
        raise SystemExit("Install LibreOffice to run this optional renderer check")
    folder = ROOT / "build" / "office-qa"
    folder.mkdir(parents=True, exist_ok=True)
    results = []
    profile = (folder / "isolated-profile").as_uri()
    version = subprocess.run([office, "--version"], capture_output=True, text=True, timeout=30)
    for suffix, fixture in (("docx", docx_fixture), ("odt", odt_fixture)):
        source = folder / f"original.{suffix}"
        target = folder / f"edited-{suffix}.{suffix}"
        fixture(source)
        editor = PackageEditor(source)
        editor.apply(
            [
                {
                    "ids": ["1"],
                    "level": 4,
                    "counter": "restart",
                    "marker": {"format": "lowerLetter", "template": "{n}."},
                }
            ]
        )
        if target.exists():
            target.unlink()
        integrity = editor.save(target)
        target.with_suffix(".pdf").unlink(missing_ok=True)
        output = subprocess.run(
            [
                office,
                f"-env:UserInstallation={profile}",
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                str(folder),
                str(target),
            ],
            capture_output=True,
            text=True,
            timeout=60,
        )
        pdf = target.with_suffix(".pdf")
        if output.returncode or not pdf.is_file():
            raise RuntimeError(f"LibreOffice render failed: {output.stdout} {output.stderr}")
        reader = PdfReader(pdf)
        text = "\n".join(page.extract_text() for page in reader.pages)
        if "a." not in text:
            raise AssertionError(f"Expected selected marker in {pdf}: {text!r}")
        if suffix == "odt" and not any(
            value in text for value in ("2.Original 2", "2. Original 2")
        ):
            raise AssertionError(f"Remaining ODT list must continue at 2: {text!r}")
        results.append(
            {
                "format": suffix,
                "pages": len(reader.pages),
                "pdf_text": text,
                "package_integrity": integrity,
            }
        )
    cases = [
        ("taiwaneseCounting", "{n}、", 10, "十、"),
        ("ideographLegalTraditional", "{n}、", 12, "壹拾貳、"),
        ("ideographTraditional", "{n}、", 2, "乙、"),
        ("decimalFullWidth", "({n})", 12, "(１２)"),
        ("upperLetter", "{n}.", 27, "AA."),
        ("lowerRoman", "({n})", 4, "(iv)"),
        ("decimal", "Exhibit {n}:", 9, "Exhibit 9:"),
        ("decimal", "Exhibit {n}:", 10, "Exhibit 10:"),
    ]
    for suffix, fixture in (("docx", docx_fixture), ("odt", odt_fixture)):
        source = folder / f"marker-source.{suffix}"
        fixture(source)
        if suffix == "docx":
            document = Document()
            for index in range(len(cases)):
                document.add_paragraph(f"Marker example {index}")
            document.save(source)
        else:
            editor = PackageEditor(source)
            body = editor.root.find("office:body/office:text", NS)
            body.clear()
            for index in range(len(cases)):
                paragraph = element("text:p")
                paragraph.text = f"Marker example {index}"
                body.append(paragraph)
            parts = editor.parts.copy()
            parts["content.xml"] = xml_bytes(editor.root)
            with ZipFile(source, "w") as archive:
                for entry in editor.entries:
                    archive.writestr(entry, parts[entry.filename])
        editor = PackageEditor(source)
        for index, (fmt, template, start, _) in enumerate(cases):
            editor.apply(
                [
                    {
                        "ids": [str(index)],
                        "level": index % 4 + 1,
                        "marker": {"format": fmt, "template": template},
                        "counter": "start",
                        "start": start,
                        **({"language": "zh-TW"} if fmt == "decimalFullWidth" else {}),
                    }
                ]
            )
        target = folder / f"markers-{suffix}.{suffix}"
        target.unlink(missing_ok=True)
        editor.save(target)
        target.with_suffix(".pdf").unlink(missing_ok=True)
        rendered = subprocess.run(
            [
                office,
                f"-env:UserInstallation={profile}",
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                str(folder),
                str(target),
            ],
            capture_output=True,
            text=True,
            timeout=60,
        )
        pdf = target.with_suffix(".pdf")
        if rendered.returncode or not pdf.is_file():
            raise RuntimeError(f"Marker render failed: {rendered.stdout} {rendered.stderr}")
        text = "\n".join(page.extract_text() for page in PdfReader(pdf).pages)
        differences = []
        for fmt, _, _, expected in cases:
            if expected not in text:
                known = suffix == "docx" and fmt == "decimalFullWidth" and "(12)" in text
                if known:
                    issues = editor.compatibility("libreoffice")["issues"]
                    if not any(issue["code"] == "fullwidth-numbering" for issue in issues):
                        raise AssertionError("Known full-width discrepancy must be disclosed")
                differences.append({"expected": expected, "format": fmt, "disclosed": known})
        results.append(
            {
                "format": suffix,
                "marker_cases": len(cases),
                "pdf_text": text,
                "render_differences": differences,
            }
        )
    (folder / "results.json").write_text(
        json.dumps(
            {"renderer": version.stdout.strip(), "results": results}, ensure_ascii=False, indent=2
        ),
        encoding="utf-8",
    )
    print(
        json.dumps(
            {
                "renderer": version.stdout.strip(),
                "documents_rendered": len(results),
                "render_differences": [
                    difference
                    for result in results
                    for difference in result.get("render_differences", [])
                ],
            },
            ensure_ascii=True,
        )
    )
    if any(
        not difference["disclosed"]
        for result in results
        for difference in result.get("render_differences", [])
    ):
        raise AssertionError("Unexpected renderer differences; inspect results.json")


if __name__ == "__main__":
    main()
