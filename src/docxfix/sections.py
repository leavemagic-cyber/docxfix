"""Section and page-number helpers for cover/front-matter/body documents."""

from __future__ import annotations

import copy
import re
from dataclasses import dataclass
from typing import Literal

from docx.document import Document as DocumentObject
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from docxfix.ooxml import append_field

PageNumberFormat = Literal["decimal", "lowerRoman", "upperRoman"]
_RELATIONSHIP_ATTRIBUTES = tuple(qn(name) for name in ("r:id", "r:embed", "r:link"))


@dataclass(frozen=True, slots=True)
class PageNumberOptions:
    """Number style and first value for a continuous document."""

    number_format: PageNumberFormat = "decimal"
    start_at: int = 1

    def __post_init__(self) -> None:
        if self.number_format not in {"decimal", "lowerRoman", "upperRoman"}:
            raise ValueError("Unsupported page number format")
        if self.start_at < 1:
            raise ValueError("Page numbering must start at 1 or greater")


@dataclass(frozen=True, slots=True)
class ThesisPageNumberOptions:
    """The three user choices behind the thesis page-number wizard."""

    front_format: PageNumberFormat = "lowerRoman"
    body_format: PageNumberFormat = "decimal"
    restart_front_at: int = 1
    restart_body_at: int = 1

    def __post_init__(self) -> None:
        allowed = {"decimal", "lowerRoman", "upperRoman"}
        if self.front_format not in allowed or self.body_format not in allowed:
            raise ValueError("Unsupported page number format")
        if self.restart_front_at < 1 or self.restart_body_at < 1:
            raise ValueError("Page numbering must start at 1 or greater")


def _remove_references(sect_pr, tag: str) -> None:
    for element in list(sect_pr.findall(qn(tag))):
        sect_pr.remove(element)


def _next_section_properties(anchor: Paragraph):
    body = anchor._p.getparent()
    found_anchor = False
    for child in body:
        if child is anchor._p:
            found_anchor = True
        if not found_anchor:
            continue
        if child.tag == qn("w:p") and child.pPr is not None and child.pPr.sectPr is not None:
            return child.pPr.sectPr
        if child.tag == qn("w:sectPr"):
            return child
    raise ValueError("The document has no section properties")


def _insert_section_break_before(anchor: Paragraph) -> None:
    source = _next_section_properties(anchor)
    sect_pr = copy.deepcopy(source)
    _remove_references(sect_pr, "w:footerReference")
    section_type = sect_pr.find(qn("w:type"))
    if section_type is None:
        section_type = OxmlElement("w:type")
        successors = {
            qn(tag)
            for tag in (
                "w:pgSz",
                "w:pgMar",
                "w:paperSrc",
                "w:pgBorders",
                "w:lnNumType",
                "w:pgNumType",
                "w:cols",
                "w:sectPrChange",
            )
        }
        for index, child in enumerate(sect_pr):
            if child.tag in successors:
                sect_pr.insert(index, section_type)
                break
        else:
            sect_pr.append(section_type)
    section_type.set(qn("w:val"), "nextPage")

    break_paragraph = OxmlElement("w:p")
    p_pr = OxmlElement("w:pPr")
    p_pr.append(sect_pr)
    break_paragraph.append(p_pr)
    anchor._p.addprevious(break_paragraph)


def _copy_footer_content(source, target) -> None:
    for child in list(target):
        target.remove(child)
    for child in source:
        target.append(copy.deepcopy(child))
    if not list(target):
        target.append(OxmlElement("w:p"))


def _has_relationship_backed_content(element) -> bool:
    return any(
        any(attribute in node.attrib for attribute in _RELATIONSHIP_ATTRIBUTES)
        for node in element.iter()
    )


def _field_instruction(block) -> str:
    return "".join(text.text or "" for text in block.iter(qn("w:instrText")))


def _is_page_instruction(instruction: str) -> bool:
    return bool(re.search(r"(?:^|\s)PAGE(?:\s|$)", instruction.upper()))


def _remove_page_fields(footer) -> None:
    for paragraph in footer.paragraphs:
        p_element = paragraph._p
        for field in list(p_element.findall(qn("w:fldSimple"))):
            if _is_page_instruction(field.get(qn("w:instr"), "")):
                p_element.remove(field)

        children = list(p_element)
        depth = 0
        start: int | None = None
        for index, child in enumerate(children):
            starts = len(
                [
                    node
                    for node in child.iter(qn("w:fldChar"))
                    if node.get(qn("w:fldCharType")) == "begin"
                ]
            )
            ends = len(
                [
                    node
                    for node in child.iter(qn("w:fldChar"))
                    if node.get(qn("w:fldCharType")) == "end"
                ]
            )
            if starts and depth == 0:
                start = index
            depth += starts - ends
            if depth == 0 and start is not None:
                block = children[start : index + 1]
                if _is_page_instruction(" ".join(_field_instruction(item) for item in block)):
                    for item in block:
                        if item.getparent() is p_element:
                            p_element.remove(item)
                start = None


def _set_page_number_properties(section, number_format: PageNumberFormat, start: int) -> None:
    if start < 1:
        raise ValueError("page numbering must start at 1 or greater")
    sect_pr = section._sectPr
    for existing in list(sect_pr.findall(qn("w:pgNumType"))):
        sect_pr.remove(existing)
    pg_num_type = OxmlElement("w:pgNumType")
    pg_num_type.set(qn("w:fmt"), number_format)
    pg_num_type.set(qn("w:start"), str(start))
    successors = {qn(tag) for tag in ("w:cols", "w:formProt", "w:vAlign", "w:sectPrChange")}
    for index, child in enumerate(sect_pr):
        if child.tag in successors:
            sect_pr.insert(index, pg_num_type)
            break
    else:
        sect_pr.append(pg_num_type)


def _add_centered_page_field(footer) -> None:
    paragraph = next((item for item in footer.paragraphs if not item.text.strip()), None)
    if paragraph is None:
        paragraph = footer.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    append_field(paragraph, "PAGE", "1")


def apply_continuous_page_numbers(
    document: DocumentObject,
    options: PageNumberOptions | None = None,
) -> None:
    """Add one continuous page sequence while retaining other footer content."""

    if len(document.sections) != 1:
        raise ValueError(
            "Automatic continuous pagination currently requires a single-section source document"
        )
    if document.settings.odd_and_even_pages_header_footer:
        raise ValueError("Odd/even footer layouts are not supported by automatic pagination yet")
    resolved = options or PageNumberOptions()
    section = document.sections[0]
    section.different_first_page_header_footer = False
    _remove_page_fields(section.footer)
    _set_page_number_properties(section, resolved.number_format, resolved.start_at)
    _add_centered_page_field(section.footer)


def apply_thesis_page_numbers(
    document: DocumentObject,
    front_anchor: Paragraph,
    body_anchor: Paragraph,
    options: ThesisPageNumberOptions | None = None,
) -> None:
    """Create cover/front/body sections while retaining non-page footer content."""

    if len(document.sections) != 1:
        raise ValueError(
            "Automatic thesis pagination currently requires a single-section source document"
        )
    if document.settings.odd_and_even_pages_header_footer:
        raise ValueError("Odd/even footer layouts are not supported by automatic pagination yet")
    paragraphs = document.paragraphs
    positions = {paragraph._p: index for index, paragraph in enumerate(paragraphs)}
    if front_anchor._p not in positions or body_anchor._p not in positions:
        raise ValueError("page-number anchors must belong to this document")
    if not 0 < positions[front_anchor._p] < positions[body_anchor._p]:
        raise ValueError("front matter must start after the cover and before the body")

    resolved = options or ThesisPageNumberOptions()
    source_footer = document.sections[0].footer
    if _has_relationship_backed_content(source_footer._element):
        raise ValueError("Split pagination does not support images or hyperlinks in the footer yet")
    original_footer = copy.deepcopy(source_footer._element)
    _insert_section_break_before(body_anchor)
    _insert_section_break_before(front_anchor)
    sections = document.sections
    if len(sections) != 3:
        raise RuntimeError("expected exactly three sections after pagination setup")
    sections[1].different_first_page_header_footer = False
    sections[2].different_first_page_header_footer = False

    for index, section in enumerate(sections):
        footer = section.footer
        if index < 2:
            footer.is_linked_to_previous = False
            _copy_footer_content(original_footer, footer._element)
        _remove_page_fields(footer)

    _set_page_number_properties(sections[1], resolved.front_format, resolved.restart_front_at)
    _set_page_number_properties(sections[2], resolved.body_format, resolved.restart_body_at)
    _add_centered_page_field(sections[1].footer)
    _add_centered_page_field(sections[2].footer)
