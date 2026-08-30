"""Public scan and format API for DocxFix."""

from __future__ import annotations

import hashlib
import os
import tempfile
import zipfile
from collections.abc import Iterable
from dataclasses import asdict, dataclass, field
from pathlib import Path

from docx import Document

from docxfix.detect import Candidate, ParagraphSnapshot, detect_candidates
from docxfix.ooxml import (
    add_numbering_definition,
    apply_numbering,
    insert_toc_before,
    remove_prefix_from_runs,
    set_first_line_chars,
    set_outline_level,
)
from docxfix.schemes import NumberingScheme
from docxfix.sections import (
    PageNumberOptions,
    ThesisPageNumberOptions,
    apply_continuous_page_numbers,
    apply_thesis_page_numbers,
)
from docxfix.tables import TableRepairOptions, repair_tables, scan_tables


@dataclass(frozen=True, slots=True)
class TocOptions:
    before_paragraph: int
    title: str = "目錄"
    depth: int = 5


@dataclass(frozen=True, slots=True)
class PaginationOptions:
    front_matter_starts_at: int
    body_starts_at: int
    numbering: ThesisPageNumberOptions = field(default_factory=ThesisPageNumberOptions)


@dataclass(frozen=True, slots=True)
class ContinuousPaginationOptions:
    numbering: PageNumberOptions = field(default_factory=PageNumberOptions)


@dataclass(frozen=True, slots=True)
class FormatOptions:
    scheme: str | NumberingScheme = "auto"
    selected_candidate_ids: frozenset[str] | None = None
    toc: TocOptions | None = None
    pagination: PaginationOptions | ContinuousPaginationOptions | None = None
    tables: TableRepairOptions | None = None


@dataclass(frozen=True, slots=True)
class ScanReport:
    input_path: str
    scheme: str
    paragraph_count: int
    section_count: int
    paragraphs: tuple[dict[str, object], ...]
    candidates: tuple[Candidate, ...]
    tables: tuple[dict[str, object], ...]

    def to_dict(self) -> dict[str, object]:
        return {
            "input_path": self.input_path,
            "scheme": self.scheme,
            "paragraph_count": self.paragraph_count,
            "section_count": self.section_count,
            "paragraphs": list(self.paragraphs),
            "candidates": [candidate.to_dict() for candidate in self.candidates],
            "tables": list(self.tables),
        }


@dataclass(frozen=True, slots=True)
class FormatReport:
    input_path: str
    output_path: str
    input_sha256: str
    output_sha256: str
    scheme: str
    applied_candidate_ids: tuple[str, ...]
    skipped_candidate_ids: tuple[str, ...]
    applied_changes: tuple[dict[str, object], ...]
    skipped_changes: tuple[dict[str, object], ...]
    table_repairs: tuple[dict[str, object], ...]
    toc_added: bool
    pagination_added: bool
    summary: dict[str, object]

    def to_dict(self) -> dict[str, object]:
        return asdict(self)


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def _validate_input(path: Path) -> None:
    if path.suffix.casefold() != ".docx":
        raise ValueError("DocxFix currently accepts .docx files")
    if not path.is_file():
        raise FileNotFoundError(path)
    if not zipfile.is_zipfile(path):
        raise ValueError(f"Not a valid OOXML package: {path}")


def _snapshots(document) -> tuple[ParagraphSnapshot, ...]:
    return tuple(
        ParagraphSnapshot(paragraph.text, paragraph.style.name if paragraph.style else "")
        for paragraph in document.paragraphs
    )


def scan_document(
    input_path: str | os.PathLike[str], scheme: str | NumberingScheme = "auto"
) -> ScanReport:
    """Inspect a document and return reversible layout candidates."""

    path = Path(input_path).expanduser().resolve()
    _validate_input(path)
    document = Document(path)
    detection = detect_candidates(_snapshots(document), scheme)
    return ScanReport(
        input_path=str(path),
        scheme=detection.scheme,
        paragraph_count=len(document.paragraphs),
        section_count=len(document.sections),
        paragraphs=tuple(
            {
                "index": index,
                "text": paragraph.text[:240],
                "style": paragraph.style.name if paragraph.style else "",
            }
            for index, paragraph in enumerate(document.paragraphs)
            if paragraph.text.strip()
        ),
        candidates=detection.candidates,
        tables=tuple(item.to_dict() for item in scan_tables(document)),
    )


def _selected(candidates: Iterable[Candidate], ids: frozenset[str] | None) -> list[Candidate]:
    if ids is None:
        return [candidate for candidate in candidates if candidate.selected_by_default]
    known = {candidate.id for candidate in candidates}
    unknown = ids - known
    if unknown:
        raise ValueError(f"Unknown candidate ids: {', '.join(sorted(unknown))}")
    return [candidate for candidate in candidates if candidate.id in ids]


def _change(candidate: Candidate, status: str, detail: str = "") -> dict[str, object]:
    return {
        "candidate_id": candidate.id,
        "paragraph_index": candidate.paragraph_index,
        "kind": candidate.kind,
        "before": candidate.source_text,
        "after": candidate.proposed_text,
        "confidence": candidate.confidence,
        "reason": candidate.reason,
        "status": status,
        "detail": detail,
    }


def _unique_output_path(input_path: Path) -> Path:
    candidate = input_path.with_name(f"{input_path.stem}-fixed.docx")
    counter = 2
    while candidate.exists():
        candidate = input_path.with_name(f"{input_path.stem}-fixed-{counter}.docx")
        counter += 1
    return candidate


def _validate_paragraph_index(index: int, paragraphs: list, label: str) -> None:
    if not 0 <= index < len(paragraphs):
        raise IndexError(f"{label} paragraph is out of range: {index}")


def _current_paragraph_index(document, anchor) -> int:
    for index, paragraph in enumerate(document.paragraphs):
        if paragraph._p is anchor._p:
            return index
    raise ValueError("paragraph anchor no longer belongs to the document")


def format_document(
    input_path: str | os.PathLike[str],
    output_path: str | os.PathLike[str] | None = None,
    options: FormatOptions | None = None,
) -> FormatReport:
    """Write a new repaired copy. The input file is never overwritten."""

    source = Path(input_path).expanduser().resolve()
    _validate_input(source)
    target = (
        Path(output_path).expanduser().resolve() if output_path else _unique_output_path(source)
    )
    if target == source:
        raise ValueError("The output path cannot overwrite the input document")
    if target.exists():
        raise FileExistsError(target)
    if target.suffix.casefold() != ".docx":
        raise ValueError("The output path must end in .docx")
    target.parent.mkdir(parents=True, exist_ok=True)

    resolved = options or FormatOptions()
    document = Document(source)
    paragraph_refs = list(document.paragraphs)
    detection = detect_candidates(_snapshots(document), resolved.scheme)
    selected = _selected(detection.candidates, resolved.selected_candidate_ids)
    scheme = detection.scheme_definition
    num_id = (
        add_numbering_definition(document, scheme)
        if any(candidate.kind == "outline" for candidate in selected)
        else None
    )

    applied: list[str] = []
    skipped: list[str] = []
    applied_changes: list[dict[str, object]] = []
    skipped_changes: list[dict[str, object]] = []
    for candidate in selected:
        paragraph = paragraph_refs[candidate.paragraph_index]
        if paragraph.text != candidate.source_text:
            skipped.append(candidate.id)
            skipped_changes.append(
                _change(candidate, "skipped", "The paragraph changed after it was scanned.")
            )
            continue
        if candidate.kind == "outline":
            if num_id is None or candidate.level is None:
                skipped.append(candidate.id)
                skipped_changes.append(
                    _change(candidate, "skipped", "A valid numbering level was not available.")
                )
                continue
            if not remove_prefix_from_runs(paragraph, candidate.consumed_prefix):
                skipped.append(candidate.id)
                skipped_changes.append(
                    _change(candidate, "skipped", "The exact typed marker no longer matched.")
                )
                continue
            apply_numbering(paragraph, num_id, candidate.level)
        elif candidate.kind == "outline_preserve":
            if candidate.level is None:
                skipped.append(candidate.id)
                skipped_changes.append(
                    _change(candidate, "skipped", "A valid outline level was not available.")
                )
                continue
            set_outline_level(paragraph, min(candidate.level, 8))
        else:
            if not remove_prefix_from_runs(paragraph, candidate.consumed_prefix):
                skipped.append(candidate.id)
                skipped_changes.append(
                    _change(candidate, "skipped", "The exact leading whitespace no longer matched.")
                )
                continue
            set_first_line_chars(paragraph)
        applied.append(candidate.id)
        applied_changes.append(_change(candidate, "applied"))

    table_reports = (
        tuple(report.to_dict() for report in repair_tables(document, resolved.tables))
        if resolved.tables
        else ()
    )

    if resolved.toc:
        _validate_paragraph_index(resolved.toc.before_paragraph, paragraph_refs, "TOC insertion")
        insert_toc_before(
            document,
            _current_paragraph_index(document, paragraph_refs[resolved.toc.before_paragraph]),
            title=resolved.toc.title,
            depth=resolved.toc.depth,
        )

    if isinstance(resolved.pagination, PaginationOptions):
        _validate_paragraph_index(
            resolved.pagination.front_matter_starts_at, paragraph_refs, "front matter"
        )
        _validate_paragraph_index(resolved.pagination.body_starts_at, paragraph_refs, "body")
        apply_thesis_page_numbers(
            document,
            paragraph_refs[resolved.pagination.front_matter_starts_at],
            paragraph_refs[resolved.pagination.body_starts_at],
            resolved.pagination.numbering,
        )
    elif isinstance(resolved.pagination, ContinuousPaginationOptions):
        apply_continuous_page_numbers(document, resolved.pagination.numbering)

    handle, temporary_name = tempfile.mkstemp(
        prefix=f".{target.stem}-", suffix=".docx", dir=target.parent
    )
    os.close(handle)
    temporary = Path(temporary_name)
    try:
        document.save(temporary)
        with zipfile.ZipFile(temporary) as package:
            corrupt_member = package.testzip()
        if corrupt_member:
            raise ValueError(f"Corrupt OOXML package member: {corrupt_member}")
        Document(temporary)
        os.replace(temporary, target)
    finally:
        temporary.unlink(missing_ok=True)

    summary: dict[str, object] = {
        "numbering_converted": sum(item["kind"] == "outline" for item in applied_changes),
        "indents_converted": sum(item["kind"] == "first_line_indent" for item in applied_changes),
        "structure_preserved": sum(item["kind"] == "outline_preserve" for item in applied_changes),
        "changes_skipped": len(skipped_changes),
        "tables_repaired": len(table_reports),
        "toc_added": resolved.toc is not None,
        "pagination_added": resolved.pagination is not None,
    }
    return FormatReport(
        input_path=str(source),
        output_path=str(target),
        input_sha256=_sha256(source),
        output_sha256=_sha256(target),
        scheme=detection.scheme,
        applied_candidate_ids=tuple(applied),
        skipped_candidate_ids=tuple(skipped),
        applied_changes=tuple(applied_changes),
        skipped_changes=tuple(skipped_changes),
        table_repairs=table_reports,
        toc_added=resolved.toc is not None,
        pagination_added=resolved.pagination is not None,
        summary=summary,
    )
