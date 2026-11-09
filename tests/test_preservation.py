from __future__ import annotations

import base64
from io import BytesIO

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from docxfix.formatter import FormatOptions, format_document
from docxfix.ooxml import remove_prefix_from_runs

PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII="
)


def test_prefix_repair_retains_same_run_picture_fonts_fields_and_source(tmp_path):
    document = Document()
    paragraph = document.add_paragraph()
    run = paragraph.add_run("一、 測試內容")
    run.bold = True
    run.font.name = "Arial"
    run._r.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "標楷體")
    run.add_picture(BytesIO(PNG))
    field = OxmlElement("w:fldChar")
    field.set(qn("w:fldCharType"), "begin")
    run._r.append(field)
    bookmark = OxmlElement("w:bookmarkStart")
    bookmark.set(qn("w:id"), "7")
    bookmark.set(qn("w:name"), "kept")
    paragraph._p.insert(0, bookmark)
    source, target = tmp_path / "source.docx", tmp_path / "fixed.docx"
    document.save(source)
    original = source.read_bytes()
    report = format_document(source, target, FormatOptions(scheme="tw-common"))
    fixed = Document(target).paragraphs[0]
    assert len(report.applied_candidate_ids) == 1
    assert fixed.text == "測試內容"
    assert len(fixed._p.xpath(".//w:drawing")) == 1
    assert len(fixed._p.xpath(".//w:fldChar")) == 1
    assert fixed._p.xpath("./w:bookmarkStart")[0].get(qn("w:name")) == "kept"
    assert fixed.runs[0].bold is True
    assert fixed.runs[0].font.name == "Arial"
    assert fixed._p.xpath(".//w:rFonts")[0].get(qn("w:eastAsia")) == "標楷體"
    assert source.read_bytes() == original


def test_trim_multiple_runs_tabs_and_breaks_without_touching_other_children():
    paragraph = Document().add_paragraph()
    run = paragraph.add_run(" \t")
    drawing = OxmlElement("w:drawing")
    run._r.insert(0, drawing)
    paragraph.add_run("一、\n body").italic = True
    assert remove_prefix_from_runs(paragraph, " \t一、\n ")
    assert paragraph.text == "body"
    assert len(paragraph._p.xpath(".//w:drawing")) == 1
    assert paragraph.runs[1].italic is True
    before = paragraph._p.xml
    assert not remove_prefix_from_runs(paragraph, "missing")
    assert paragraph._p.xml == before
