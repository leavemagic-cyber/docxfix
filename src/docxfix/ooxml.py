"""Small OOXML primitives used by the deterministic formatting engine."""

from __future__ import annotations

import hashlib

from docx.document import Document as DocumentObject
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from docxfix.schemes import NumberingScheme


def _next_integer(elements, attribute: str) -> int:
    values = [int(value) for element in elements if (value := element.get(qn(attribute)))]
    return max(values, default=0) + 1


def _insert_before_first(parent, element, tag: str) -> None:
    for index, child in enumerate(parent):
        if child.tag == qn(tag):
            parent.insert(index, element)
            return
    parent.append(element)


def _child(tag: str, **attributes: str) -> OxmlElement:
    element = OxmlElement(tag)
    for name, value in attributes.items():
        element.set(qn(f"w:{name}"), value)
    return element


def add_numbering_definition(document: DocumentObject, scheme: NumberingScheme) -> int:
    """Add one real multilevel-list definition and return its concrete numId."""

    root = document.part.numbering_part.element
    abstract_id = _next_integer(root.findall(qn("w:abstractNum")), "w:abstractNumId")
    num_id = _next_integer(root.findall(qn("w:num")), "w:numId")

    abstract = OxmlElement("w:abstractNum")
    abstract.set(qn("w:abstractNumId"), str(abstract_id))
    digest = hashlib.sha256(scheme.id.encode("utf-8")).hexdigest()[:8].upper()
    abstract.append(_child("w:nsid", val=digest))
    abstract.append(_child("w:multiLevelType", val="hybridMultilevel"))
    abstract.append(_child("w:tmpl", val=digest))

    for level_index, definition in enumerate(scheme.levels):
        level = OxmlElement("w:lvl")
        level.set(qn("w:ilvl"), str(level_index))
        level.append(_child("w:start", val="1"))
        level.append(_child("w:numFmt", val=definition.number_format))
        level.append(_child("w:lvlText", val=definition.level_text))
        level.append(_child("w:lvlJc", val="left"))
        level.append(_child("w:suff", val="tab"))

        marker_width = 900 if definition.sample.startswith("第") else 540
        marker_position = level_index * 360
        text_position = marker_position + marker_width
        p_pr = OxmlElement("w:pPr")
        tabs = OxmlElement("w:tabs")
        tabs.append(_child("w:tab", val="num", pos=str(text_position)))
        p_pr.append(tabs)
        p_pr.append(
            _child(
                "w:ind",
                left=str(text_position),
                hanging=str(marker_width),
            )
        )
        level.append(p_pr)

        r_pr = OxmlElement("w:rPr")
        language = OxmlElement("w:lang")
        language.set(qn("w:eastAsia"), "zh-TW")
        if definition.number_format == "decimalFullWidth":
            language.set(qn("w:val"), "zh-TW")
        r_pr.append(language)
        level.append(r_pr)
        abstract.append(level)

    _insert_before_first(root, abstract, "w:num")
    concrete = OxmlElement("w:num")
    concrete.set(qn("w:numId"), str(num_id))
    concrete.append(_child("w:abstractNumId", val=str(abstract_id)))
    root.append(concrete)
    return num_id


def _replace_single_child(parent, tag: str, replacement: OxmlElement) -> None:
    for existing in list(parent.findall(qn(tag))):
        parent.remove(existing)
    parent.append(replacement)


def set_outline_level(paragraph: Paragraph, level: int) -> None:
    """Expose a paragraph to Word navigation and TOC fields without restyling it."""

    if not 0 <= level <= 8:
        raise ValueError("Word outline levels must be between 0 and 8")
    p_pr = paragraph._p.get_or_add_pPr()
    p_pr._remove_outlineLvl()
    p_pr.get_or_add_outlineLvl().set(qn("w:val"), str(level))


def apply_numbering(paragraph: Paragraph, num_id: int, level: int) -> None:
    """Attach a paragraph to a concrete Word multilevel list."""

    if level < 0:
        raise ValueError("numbering level cannot be negative")
    p_pr = paragraph._p.get_or_add_pPr()
    p_pr._remove_numPr()
    num_pr = p_pr.get_or_add_numPr()
    num_pr.get_or_add_ilvl().set(qn("w:val"), str(level))
    num_pr.get_or_add_numId().set(qn("w:val"), str(num_id))
    set_outline_level(paragraph, min(level, 8))


def remove_prefix_from_runs(paragraph: Paragraph, prefix: str) -> bool:
    """Remove an exact leading marker while preserving all remaining run formatting."""

    if not prefix:
        return True
    runs = list(paragraph.runs)
    if not "".join(run.text for run in runs).startswith(prefix):
        return False

    remaining = len(prefix)
    for run in runs:
        if remaining == 0:
            break
        # Run.text replaces the whole run, including drawings and field nodes.
        # Trim only the text-bearing children that actually form the prefix.
        for node in list(run._r):
            if remaining == 0:
                break
            if node.tag == qn("w:t"):
                value = node.text or ""
                consumed = min(remaining, len(value))
                node.text = value[consumed:]
                if node.text:
                    node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                else:
                    run._r.remove(node)
                remaining -= consumed
            elif node.tag in {qn("w:tab"), qn("w:cr")} or (
                node.tag == qn("w:br") and node.get(qn("w:type"), "textWrapping") == "textWrapping"
            ):
                run._r.remove(node)
                remaining -= 1
    return remaining == 0


def set_first_line_chars(paragraph: Paragraph, characters: int = 2) -> None:
    """Use Word's character-based first-line indent instead of typed spaces."""

    if characters < 0:
        raise ValueError("characters cannot be negative")
    p_pr = paragraph._p.get_or_add_pPr()
    indentation = p_pr.find(qn("w:ind"))
    if indentation is None:
        indentation = OxmlElement("w:ind")
        p_pr.append(indentation)
    indentation.attrib.pop(qn("w:firstLine"), None)
    indentation.attrib.pop(qn("w:hanging"), None)
    indentation.attrib.pop(qn("w:hangingChars"), None)
    indentation.set(qn("w:firstLineChars"), str(characters * 100))


def append_field(paragraph: Paragraph, instruction: str, placeholder: str = "") -> None:
    """Append a complex Word field and mark it dirty for refresh on open."""

    begin_run = OxmlElement("w:r")
    begin_run.append(_child("w:fldChar", fldCharType="begin", dirty="true"))
    instruction_run = OxmlElement("w:r")
    instruction_text = OxmlElement("w:instrText")
    instruction_text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    instruction_text.text = f" {instruction.strip()} "
    instruction_run.append(instruction_text)
    separate_run = OxmlElement("w:r")
    separate_run.append(_child("w:fldChar", fldCharType="separate"))
    paragraph._p.extend((begin_run, instruction_run, separate_run))
    if placeholder:
        result_run = OxmlElement("w:r")
        text = OxmlElement("w:t")
        text.text = placeholder
        result_run.append(text)
        paragraph._p.append(result_run)
    end_run = OxmlElement("w:r")
    end_run.append(_child("w:fldChar", fldCharType="end"))
    paragraph._p.append(end_run)


def request_field_update_on_open(document: DocumentObject) -> None:
    """Set the document-level flag Word uses to refresh dirty fields."""

    settings = document.settings.element
    _replace_single_child(settings, "w:updateFields", _child("w:updateFields", val="true"))


def insert_toc_before(
    document: DocumentObject,
    paragraph_index: int,
    *,
    title: str = "目錄",
    depth: int = 5,
) -> tuple[Paragraph, Paragraph]:
    """Insert a TOC title and field immediately before a selected paragraph."""

    if not 1 <= depth <= 9:
        raise ValueError("TOC depth must be between 1 and 9")
    paragraphs = document.paragraphs
    if not 0 <= paragraph_index < len(paragraphs):
        raise IndexError("TOC insertion paragraph is out of range")

    anchor = paragraphs[paragraph_index]._p
    title_element = OxmlElement("w:p")
    field_element = OxmlElement("w:p")
    anchor.addprevious(title_element)
    anchor.addprevious(field_element)
    parent = paragraphs[paragraph_index]._parent
    title_paragraph = Paragraph(title_element, parent)
    field_paragraph = Paragraph(field_element, parent)
    title_paragraph.add_run(title)
    append_field(
        field_paragraph,
        f'TOC \\o "1-{depth}" \\h \\z \\u',
        "開啟 Word 後會自動更新目錄",
    )
    request_field_update_on_open(document)
    return title_paragraph, field_paragraph
