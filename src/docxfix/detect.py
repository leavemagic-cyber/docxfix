"""Detect layout text that should be represented by Word paragraph settings."""

from __future__ import annotations

import re
from collections.abc import Sequence
from dataclasses import asdict, dataclass
from typing import Literal

from docxfix.schemes import ZH_FINANCIAL, ZH_STEMS, NumberingScheme, get_scheme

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
    scheme_definition: NumberingScheme


@dataclass(frozen=True, slots=True)
class _OutlineMatch:
    prefix: str
    body: str
    level: int


_TW_SIGNAL = re.compile(
    rf"^[ \t\u3000]*(?:[{ZH_FINANCIAL}]+、|[一二三四五六七八九十]+、|"
    rf"[（(][一二三四五六七八九十]+[）)]|\d+、|[（(]\d+[）)]|[{ZH_STEMS}]、)"
)
_LEADING_LAYOUT_SPACE = re.compile(r"^(?P<prefix>[ \t\u3000]+)(?P<body>\S.*)$")
_CJK_START = re.compile(r"^[\u3400-\u9fff]")
_CJK_ANY = re.compile(r"[\u3400-\u9fff]")
_SENTENCE_END = re.compile(r"[。！？!?；;]$")
_LEGAL_ARTICLE = re.compile(
    r"^[ \t\u3000]*(?P<prefix>第\s*(?P<number>\d+)(?:-(?P<insert>\d+))?\s*條"
    r"[ \t\u3000]+)(?P<body>\S.*)$"
)
_LEGAL_STRUCTURE = re.compile(
    rf"^[ \t\u3000]*第\s*(?:\d+|[{ZH_FINANCIAL}一二三四五六七八九十百千]+)\s*"
    r"(?P<unit>編|章|節)[ \t\u3000]+\S"
)
_EN_LEGAL_SIGNAL = re.compile(
    r"^[ \t\u3000]*(?:[IVXLCDM]+[.．]|[A-Z][.．]|[a-z][.．]|[（(]\d+[）)])"
    r"[ \t\u3000]+\S"
)


def choose_scheme(paragraphs: Sequence[ParagraphSnapshot]) -> str:
    """Choose a conservative preset from unmistakable markers."""

    if any(_LEGAL_ARTICLE.match(item.text) for item in paragraphs):
        return "tw-law"
    if any(re.match(rf"^[ \t\u3000]*[{ZH_FINANCIAL}]+、", item.text) for item in paragraphs):
        return "tw-thesis"

    scheme_ids = ("tw-common", "en-legal", "decimal")
    scores: dict[str, tuple[int, int]] = {}
    for scheme_id in scheme_ids:
        levels = [
            match.level
            for item in paragraphs
            if (match := _match_outline(item.text, get_scheme(scheme_id)))
        ]
        scores[scheme_id] = (len(set(levels)), len(levels))

    best_score = max(scores.values())
    if best_score == (0, 0):
        return "decimal"
    winners = [scheme_id for scheme_id in scheme_ids if scores[scheme_id] == best_score]
    if len(winners) == 1:
        return winners[0]

    contains_cjk = any(_CJK_ANY.search(item.text) for item in paragraphs)
    if "tw-common" in winners and contains_cjk:
        return "tw-common"
    if "en-legal" in winners and any(_EN_LEGAL_SIGNAL.match(item.text) for item in paragraphs):
        return "en-legal"
    return winners[0]


def _legal_articles_are_safe_to_renumber(
    paragraphs: Sequence[ParagraphSnapshot],
) -> bool:
    """Only sequential `第1條...` labels are safe to replace with live numbering."""

    matches = [match for item in paragraphs if (match := _LEGAL_ARTICLE.match(item.text))]
    if not matches or any(match["insert"] for match in matches):
        return False
    numbers = [int(match["number"]) for match in matches]
    return numbers == list(range(1, len(numbers) + 1))


def _match_outline(text: str, scheme: NumberingScheme) -> _OutlineMatch | None:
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


def _indent_confidence(prefix: str, body: str) -> tuple[float, str] | None:
    width = prefix.count(" ") + prefix.count("\u3000") * 2 + prefix.count("\t") * 4
    if width < 2:
        return None
    if prefix.count("\u3000") >= 2:
        return 0.95, "Leading full-width spaces are a conventional fake first-line indent."
    if width >= 4 and _CJK_START.match(body):
        return 0.9, "Leading spaces before Chinese body text are a likely fake first-line indent."
    if width >= 4:
        return 0.68, "Leading spaces or tabs may be intentional; review before converting."
    return 0.55, "A short run of leading spaces may be intentional; review before converting."


def detect_candidates(
    paragraphs: Sequence[ParagraphSnapshot], scheme: str | NumberingScheme = "auto"
) -> DetectionResult:
    """Find manual numbering and fake first-line indents without changing content."""

    if isinstance(scheme, NumberingScheme):
        definition = scheme
    else:
        resolved = choose_scheme(paragraphs) if scheme == "auto" else scheme
        definition = get_scheme(resolved)
    resolved = definition.id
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

        if outline := _match_outline(snapshot.text, definition):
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

        indent_match = _LEADING_LAYOUT_SPACE.match(snapshot.text)
        indent_evidence = (
            _indent_confidence(indent_match["prefix"], indent_match["body"])
            if indent_match
            else None
        )
        if indent_match and indent_evidence and len(indent_match["body"].strip()) >= 12:
            confidence, reason = indent_evidence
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

    return DetectionResult(resolved, tuple(candidates), definition)
