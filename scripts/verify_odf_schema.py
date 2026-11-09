"""Validate synthetic ODT outputs against the official ODF 1.3 schema."""

from __future__ import annotations

import hashlib
import json
from pathlib import Path
from urllib.request import urlopen
from zipfile import ZipFile

from lxml import etree as ET

ROOT = Path(__file__).resolve().parents[1]
URL = "https://docs.oasis-open.org/office/OpenDocument/v1.3/os/schemas/OpenDocument-v1.3-schema.rng"


def main():
    folder = ROOT / "build" / "office-qa"
    folder.mkdir(parents=True, exist_ok=True)
    schema = folder / "OpenDocument-v1.3-schema.rng"
    if not schema.exists():
        with urlopen(URL, timeout=30) as response:
            schema.write_bytes(response.read())
    validator = ET.RelaxNG(ET.parse(str(schema)))
    results = []
    for name in ("edited-odt.odt", "markers-odt.odt"):
        with ZipFile(folder / name) as archive:
            for part in ("content.xml", "styles.xml"):
                document = ET.fromstring(archive.read(part))
                validator.assertValid(document)
                results.append(f"{name}:{part}")
    result = {
        "schema_url": URL,
        "schema_sha256": hashlib.sha256(schema.read_bytes()).hexdigest(),
        "validated": results,
    }
    (folder / "schema-results.json").write_text(json.dumps(result, indent=2), encoding="utf-8")
    print(json.dumps(result))


if __name__ == "__main__":
    main()
