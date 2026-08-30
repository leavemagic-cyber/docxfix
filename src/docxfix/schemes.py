"""Built-in numbering schemes for common Word document structures."""

from __future__ import annotations

import json
import re
from collections.abc import Mapping
from dataclasses import dataclass
from pathlib import Path

SCHEME_FILE_FORMAT = "docxfix-numbering-scheme/v1"

_ALLOWED_NUMBER_FORMATS = frozenset(
    {
        "decimal",
        "decimalFullWidth",
        "ideographLegalTraditional",
        "ideographTraditional",
        "lowerLetter",
        "lowerRoman",
        "taiwaneseCounting",
        "upperLetter",
        "upperRoman",
    }
)
_SCHEME_ID = re.compile(r"^[a-z0-9][a-z0-9._-]{0,63}$")

ZH_COMMON = "〇零一二三四五六七八九十百千"
ZH_FINANCIAL = "壹貳參肆伍陸柒捌玖拾佰仟"
ZH_STEMS = "甲乙丙丁戊己庚辛壬癸"


@dataclass(frozen=True, slots=True)
class LevelDefinition:
    """One OOXML numbering level and the manual marker it replaces."""

    number_format: str
    level_text: str
    sample: str
    marker_pattern: str

    def to_dict(self) -> dict[str, str]:
        return {
            "number_format": self.number_format,
            "level_text": self.level_text,
            "sample": self.sample,
            "marker_pattern": self.marker_pattern,
        }


@dataclass(frozen=True, slots=True)
class NumberingScheme:
    """A user-facing, reusable outline recipe."""

    id: str
    name_zh_tw: str
    name_en: str
    description_zh_tw: str
    description_en: str
    levels: tuple[LevelDefinition, ...]

    @property
    def preview(self) -> str:
        return " → ".join(level.sample for level in self.levels)

    def to_dict(self) -> dict[str, object]:
        return {
            "schema": SCHEME_FILE_FORMAT,
            "id": self.id,
            "name": {"zh-TW": self.name_zh_tw, "en": self.name_en},
            "description": {
                "zh-TW": self.description_zh_tw,
                "en": self.description_en,
            },
            "levels": [level.to_dict() for level in self.levels],
        }


def _level(number_format: str, level_text: str, sample: str, marker: str) -> LevelDefinition:
    return LevelDefinition(number_format, level_text, sample, marker)


_THESIS_LEVELS = (
    _level("ideographLegalTraditional", "%1、", "壹、", rf"[{ZH_FINANCIAL}]+、"),
    _level("taiwaneseCounting", "%2、", "一、", rf"[{ZH_COMMON}]+、"),
    _level(
        "taiwaneseCounting",
        "（%3）",
        "（一）",
        rf"[（(][{ZH_COMMON}]+[）)]",
    ),
    _level("decimal", "%4.", "1.", r"\d+[.．]"),
    _level("decimal", "（%5）", "（1）", r"[（(]\d+[）)]"),
)

SCHEMES: tuple[NumberingScheme, ...] = (
    NumberingScheme(
        id="tw-thesis",
        name_zh_tw="學位論文常用（五層）",
        name_en="Taiwan thesis (5 levels)",
        description_zh_tw="台灣學位論文與人文社科期刊常見順序。",
        description_en="A common five-level hierarchy for Taiwan theses.",
        levels=_THESIS_LEVELS,
    ),
    NumberingScheme(
        id="tw-thesis-extended",
        name_zh_tw="學位論文完整（九層）",
        name_en="Taiwan thesis (9 levels)",
        description_zh_tw="五層之後接續英文字母，適合層級很深的長篇論文。",
        description_en="The five-level thesis hierarchy extended with Latin letters.",
        levels=_THESIS_LEVELS
        + (
            _level("upperLetter", "%6.", "A.", r"[A-Z][.．]"),
            _level("upperLetter", "（%7）", "（A）", r"[（(][A-Z][）)]"),
            _level("lowerLetter", "%8.", "a.", r"[a-z][.．]"),
            _level("lowerLetter", "（%9）", "（a）", r"[（(][a-z][）)]"),
        ),
    ),
    NumberingScheme(
        id="tw-public",
        name_zh_tw="台灣公文（行政院四層）",
        name_en="Taiwan official document",
        description_zh_tw="依行政院文書處理手冊；括號半形、阿拉伯題號全形。",
        description_en=(
            "Executive Yuan hierarchy with half-width parentheses and full-width digits."
        ),
        levels=(
            _level("taiwaneseCounting", "%1、", "一、", rf"[{ZH_COMMON}]+、"),
            _level("taiwaneseCounting", "(%2)", "(一)", rf"[（(][{ZH_COMMON}]+[）)]"),
            _level("decimalFullWidth", "%3、", "１、", r"\d+、"),
            _level("decimalFullWidth", "(%4)", "(１)", r"[（(]\d+[）)]"),
        ),
    ),
    NumberingScheme(
        id="tw-common",
        name_zh_tw="繁中一般文件（全形括號）",
        name_en="Traditional Chinese general",
        description_zh_tw="常見全形括號與甲乙層級；是實用選項，不宣稱為公文標準。",
        description_en="A practical full-width hierarchy with an extra stem level.",
        levels=(
            _level("taiwaneseCounting", "%1、", "一、", rf"[{ZH_COMMON}]+、"),
            _level(
                "taiwaneseCounting",
                "（%2）",
                "（一）",
                rf"[（(][{ZH_COMMON}]+[）)]",
            ),
            _level("decimal", "%3、", "1、", r"\d+、"),
            _level("decimal", "（%4）", "（1）", r"[（(]\d+[）)]"),
            _level("ideographTraditional", "%5、", "甲、", rf"[{ZH_STEMS}]、"),
        ),
    ),
    NumberingScheme(
        id="tw-law",
        name_zh_tw="台灣法條",
        name_en="Taiwan statute articles",
        description_zh_tw="條、款、目及目以下層級；項不顯示號碼，另以首行縮排處理。",
        description_en=(
            "Articles, subparagraphs, items, and subitems; unnumbered paragraphs use "
            "first-line indentation."
        ),
        levels=(
            _level("decimal", "第%1條", "第1條", r"第\s*\d+\s*條"),
            _level("taiwaneseCounting", "%2、", "一、", rf"[{ZH_COMMON}]+、"),
            _level(
                "taiwaneseCounting",
                "（%3）",
                "（一）",
                rf"[（(][{ZH_COMMON}]+[）)]",
            ),
            _level("decimalFullWidth", "%4、", "１、", r"\d+、"),
        ),
    ),
    NumberingScheme(
        id="en-legal",
        name_zh_tw="英文法律文件（六層）",
        name_en="English legal outline (6 levels)",
        description_zh_tw="英文合約、政策與法律文件常見的原生多層題號。",
        description_en="A common native outline for English contracts, policies, and legal work.",
        levels=(
            _level("upperRoman", "%1.", "I.", r"[IVXLCDM]+[.．]"),
            _level("upperLetter", "%2.", "A.", r"[A-Z][.．]"),
            _level("decimal", "%3.", "1.", r"\d+[.．]"),
            _level("lowerLetter", "%4.", "a.", r"[a-z][.．]"),
            _level("decimal", "(%5)", "(1)", r"[（(]\d+[）)]"),
            _level("lowerLetter", "(%6)", "(a)", r"[（(][a-z][）)]"),
        ),
    ),
    NumberingScheme(
        id="decimal",
        name_zh_tw="數字章節",
        name_en="Decimal outline",
        description_zh_tw="適合英文、技術報告與採 1.1.1 章節的論文。",
        description_en="Decimal multilevel headings for English and technical documents.",
        levels=tuple(
            _level(
                "decimal",
                ".".join(f"%{part}" for part in range(1, depth + 2)),
                ".".join("1" for _ in range(depth + 1)),
                r"\d+" + r"\.\d+" * depth,
            )
            for depth in range(5)
        ),
    ),
)

_SCHEME_MAP = {scheme.id: scheme for scheme in SCHEMES}


def get_scheme(scheme_id: str) -> NumberingScheme:
    try:
        return _SCHEME_MAP[scheme_id]
    except KeyError as exc:
        choices = ", ".join(_SCHEME_MAP)
        raise ValueError(
            f"Unknown numbering scheme {scheme_id!r}; choose one of: {choices}"
        ) from exc


def list_schemes() -> tuple[NumberingScheme, ...]:
    return SCHEMES


def _string(value: object, label: str, *, maximum: int, required: bool = True) -> str:
    if not isinstance(value, str):
        if required:
            raise ValueError(f"{label} must be text")
        return ""
    result = value.strip()
    if required and not result:
        raise ValueError(f"{label} cannot be empty")
    if len(result) > maximum:
        raise ValueError(f"{label} cannot exceed {maximum} characters")
    return result


def _localized(
    payload: Mapping[str, object], label: str, *, maximum: int, required: bool
) -> tuple[str, str]:
    value = payload.get(label)
    if isinstance(value, str):
        text = _string(value, label, maximum=maximum, required=required)
        return text, text
    if not isinstance(value, Mapping):
        if required:
            raise ValueError(f"{label} must be text or a localized object")
        return "", ""
    zh = _string(value.get("zh-TW", ""), f"{label}.zh-TW", maximum=maximum, required=False)
    en = _string(value.get("en", ""), f"{label}.en", maximum=maximum, required=False)
    if required and not (zh or en):
        raise ValueError(f"{label} needs at least one language")
    return zh or en, en or zh


def scheme_from_dict(payload: Mapping[str, object]) -> NumberingScheme:
    """Validate and load one shareable numbering-rule pack."""

    if payload.get("schema") != SCHEME_FILE_FORMAT:
        raise ValueError(f"schema must be {SCHEME_FILE_FORMAT!r}")
    scheme_id = _string(payload.get("id"), "id", maximum=64)
    if not _SCHEME_ID.fullmatch(scheme_id):
        raise ValueError("id must use lowercase letters, digits, dots, dashes, or underscores")
    name_zh, name_en = _localized(payload, "name", maximum=80, required=True)
    description_zh, description_en = _localized(payload, "description", maximum=240, required=False)

    raw_levels = payload.get("levels")
    if not isinstance(raw_levels, list) or not 1 <= len(raw_levels) <= 9:
        raise ValueError("levels must contain between 1 and 9 items")
    levels: list[LevelDefinition] = []
    for index, raw_level in enumerate(raw_levels, start=1):
        if not isinstance(raw_level, Mapping):
            raise ValueError(f"levels[{index - 1}] must be an object")
        number_format = _string(
            raw_level.get("number_format"),
            f"levels[{index - 1}].number_format",
            maximum=48,
        )
        if number_format not in _ALLOWED_NUMBER_FORMATS:
            choices = ", ".join(sorted(_ALLOWED_NUMBER_FORMATS))
            raise ValueError(f"Unsupported number_format {number_format!r}; choose from: {choices}")
        level_text = _string(
            raw_level.get("level_text"),
            f"levels[{index - 1}].level_text",
            maximum=64,
        )
        placeholders = {int(item) for item in re.findall(r"%(\d+)", level_text)}
        if index not in placeholders or any(item < 1 or item > index for item in placeholders):
            raise ValueError(
                f"levels[{index - 1}].level_text must include %{index} and cannot reference "
                "a deeper level"
            )
        sample = _string(raw_level.get("sample"), f"levels[{index - 1}].sample", maximum=32)
        marker_pattern = _string(
            raw_level.get("marker_pattern"),
            f"levels[{index - 1}].marker_pattern",
            maximum=240,
        )
        if "(?P<" in marker_pattern:
            raise ValueError("marker_pattern cannot contain named capture groups")
        try:
            re.compile(marker_pattern)
        except re.error as exc:
            raise ValueError(f"Invalid marker_pattern at level {index}: {exc}") from exc
        levels.append(LevelDefinition(number_format, level_text, sample, marker_pattern))

    return NumberingScheme(
        id=scheme_id,
        name_zh_tw=name_zh,
        name_en=name_en,
        description_zh_tw=description_zh,
        description_en=description_en,
        levels=tuple(levels),
    )


def load_scheme(path: str | Path) -> NumberingScheme:
    """Load a validated numbering-rule pack from disk."""

    source = Path(path).expanduser().resolve()
    try:
        payload = json.loads(source.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise ValueError(f"Invalid JSON rule pack: {exc}") from exc
    if not isinstance(payload, dict):
        raise ValueError("A numbering-rule pack must be a JSON object")
    return scheme_from_dict(payload)
