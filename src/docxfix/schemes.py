"""Built-in numbering schemes for common Word document structures."""

from __future__ import annotations

from dataclasses import dataclass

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
        name_zh_tw="台灣公文（官方半形括號）",
        name_en="Taiwan official document",
        description_zh_tw="依行政院文書處理規則；括號使用半形。",
        description_en="Taiwan official-document hierarchy with half-width parentheses.",
        levels=(
            _level("taiwaneseCounting", "%1、", "一、", rf"[{ZH_COMMON}]+、"),
            _level("taiwaneseCounting", "(%2)", "(一)", rf"[（(][{ZH_COMMON}]+[）)]"),
            _level("decimal", "%3、", "1、", r"\d+、"),
            _level("decimal", "(%4)", "(1)", r"[（(]\d+[）)]"),
            _level("ideographTraditional", "%5、", "甲、", rf"[{ZH_STEMS}]、"),
        ),
    ),
    NumberingScheme(
        id="tw-common",
        name_zh_tw="繁中一般文件（全形括號）",
        name_en="Traditional Chinese general",
        description_zh_tw="與公文順序相同，但使用多數人熟悉的全形括號。",
        description_en="A familiar full-width variant for general Traditional Chinese documents.",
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
            _level("decimal", "%4、", "1、", r"\d+、"),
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
