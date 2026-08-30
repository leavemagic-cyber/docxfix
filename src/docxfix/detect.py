"""Detect layout text that should be represented by Word paragraph settings."""

from __future__ import annotations

import re
from collections.abc import Sequence
from dataclasses import asdict, dataclass
from typing import Literal

from docxfix.schemes import ZH_FINANCIAL, ZH_STEMS, get_scheme

Kind = Literal["outline", "outline_preserve", "first_line_indent"]


@dataclass(frozen=True, slots=True)
class ParagraphSnapshot:
    """The small, stable portion of a paragraph needed for detection."""

    text: str
    style_name: str = ""


@dataclass(frozen=True, slots=True)
class Candidate:
    """A reversible layout transformation proposed for one paragraph."""

    id: str
    paragraph_index: int
    kind: Kind
    source_text: str
    proposed_text: str
    consumed_prefix: str
    confidence: float
    selected_by_default: bool
    reason: str
    level: int | None = None

    def to_dict(self) -> dict[str, object]:
        return asdict(self)


@dataclass(frozen=True, slots=True)
class DetectionResult:
    scheme: str
    candidates: tuple[Candidate, ...]


@dataclass(frozen=True, slots=True)
class _OutlineMatch:
    prefix: str
    body: str
    level: int


_TW_SIGNAL = re.compile(
    rf"^[ \t\u3000]*(?:[{ZH_FINANCIAL}]+、|[一二三四五六七八九十]+、|"
    rf"[（(][一二三四五六七八九十]+[）)]|\d+、|[（(]\d+[）)]|[{ZH_STEMS}]、)"
)
_FULLWIDTH_INDENT = re.compile(r"^(?P<prefix>\u3000{2})(?P<body>\S.*)$")
_ASCII_INDENT = re.compile(r"^(?P<prefix> {4,})(?P<body>\S.*)$")
_SENTENCE_END = re.compile(r"[。！？!?；;]$")
_LEGAL_ARTICLE = re.compile(
    r"^[ \t\u3000]*(?P<prefix>第\s*(?P<number>\d+)(?:-(?P<insert>\d+))?\s*條"
    r"[ \t\u3000]+)(?P<body>\S.*)$"
)
_LEGAL_STRUCTURE = re.compile(
    rf"^[ \t\u3000]*第\s*(?:\d+|[{ZH_FINANCIAL}一二三四五六七八九十百千]+)\s*"
    r"(?P<unit>編|章|節)[ \t\u3000]+\S"
)


def choose_scheme(paragraphs: Sequence[ParagraphSnapshot]) -> str:
    """Choose a conservative preset from unmistakable markers."""

    if any(_LEGAL_ARTICLE.match(item.text) for item in paragraphs):
        return "tw-law"
    if any(re.match(rf"^[ \t\u3000]*[{ZH_FINANCIAL}]+、", item.text) for item in paragraphs):
        return "tw-thesis"
    if any(_TW_SIGNAL.match(item.text) for item in paragraphs):
        return "tw-common"
    return "decimal"


def _legal_articles_are_safe_to_renumber(
    paragraphs: Sequence[ParagraphSnapshot],
) -> bool:
    """Only sequential `第1條...` labels are safe to replace with live numbering."""

    matches = [match for item in paragraphs if (match := _LEGAL_ARTICLE.match(item.text))]
    if not matches or any(match["insert"] for match in matches):
        return False
    numbers = [int(match["number"]) for match in matches]
    return numbers == list(range(1, len(numbers) + 1))


def _match_outline(text: str, scheme_id: str) -> _OutlineMatch | None:
    scheme = get_scheme(scheme_id)
    for level, definition in enumerate(scheme.levels):
        pattern = re.compile(
            rf"^(?P<prefix>[ \t\u3000]*(?P<marker>{definition.marker_pattern})"
            rf"[ \t\u3000]+)(?P<body>\S.*)$"
        )
        if match := pattern.match(text):
            return _OutlineMatch(match["prefix"], match["body"], level)
    return None


def _outline_confidence(snapshot: ParagraphSnapshot, match: _OutlineMatch) -> tuple[float, str]:
    body = match.body.strip()
    style_is_heading = snapshot.style_name.casefold().startswith("heading")
    if style_is_heading:
        return 0.99, "Existing heading style plus a recognized manual marker."
    if len(body) <= 80 and not _SENTENCE_END.search(body):
        return 0.95, "Short paragraph with an exact outline marker."
    if len(body) <= 120:
        return 0.78, "Recognized outline marker, but the paragraph may be body text."
    return 0.55, "Long numbered paragraph; review before converting it to a heading."


def detect_candidates(
    paragraphs: Sequence[ParagraphSnapshot], scheme: str = "auto"
) -> DetectionResult:
    """Find manual numbering and fake first-line indents without changing content."""

    resolved = choose_scheme(paragraphs) if scheme == "auto" else scheme
    get_scheme(resolved)
    candidates: list[Candidate] = []
    safe_legal_sequence = resolved != "tw-law" or _legal_articles_are_safe_to_renumber(paragraphs)

    for index, snapshot in enumerate(paragraphs):
        if not snapshot.text.strip():
            continue

        legal_match = _LEGAL_ARTICLE.match(snapshot.text) if resolved == "tw-law" else None
        if legal_match and not safe_legal_sequence:
            candidates.append(
                Candidate(
                    id=f"p{index}-outline-preserve",
                    paragraph_index=index,
                    kind="outline_preserve",
                    source_text=snapshot.text,
                    proposed_text=snapshot.text,
                    consumed_prefix="",
                    confidence=0.99,
                    selected_by_default=True,
                    reason=(
                        "Article labels are inserted or non-sequential; preserve their exact text "
                        "and only apply document structure."
                    ),
                    level=0,
                )
            )
            continue

        if resolved == "tw-law" and _LEGAL_STRUCTURE.match(snapshot.text):
            candidates.append(
                Candidate(
                    id=f"p{index}-outline-preserve",
                    paragraph_index=index,
                    kind="outline_preserve",
                    source_text=snapshot.text,
                    proposed_text=snapshot.text,
                    consumed_prefix="",
                    confidence=0.99,
                    selected_by_default=True,
                    reason=(
                        "Statute division labels are preserved and exposed as document structure."
                    ),
                    level=0,
                )
            )
            continue

        if outline := _match_outline(snapshot.text, resolved):
            confidence, reason = _outline_confidence(snapshot, outline)
            candidates.append(
                Candidate(
                    id=f"p{index}-outline",
                    paragraph_index=index,
                    kind="outline",
                    source_text=snapshot.text,
                    proposed_text=outline.body,
                    consumed_prefix=outline.prefix,
                    confidence=confidence,
                    selected_by_default=confidence >= 0.8,
                    reason=reason,
                    level=outline.level,
                )
            )
            continue

        indent_match = _FULLWIDTH_INDENT.match(snapshot.text)
        confidence = 0.95
        reason = "Two full-width spaces are a conventional fake first-line indent."
        if not indent_match:
            indent_match = _ASCII_INDENT.match(snapshot.text)
            confidence = 0.68
            reason = "Leading ASCII spaces may be intentional; review before converting."

        if indent_match and len(indent_match["body"].strip()) >= 12:
            candidates.append(
                Candidate(
                    id=f"p{index}-indent",
                    paragraph_index=index,
                    kind="first_line_indent",
                    source_text=snapshot.text,
                    proposed_text=indent_match["body"],
                    consumed_prefix=indent_match["prefix"],
                    confidence=confidence,
                    selected_by_default=confidence >= 0.8,
                    reason=reason,
                )
            )

    return DetectionResult(resolved, tuple(candidates))
