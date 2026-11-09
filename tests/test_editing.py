from __future__ import annotations

from io import BytesIO
from zipfile import ZIP_DEFLATED, ZIP_STORED, ZipFile

import pytest
from docx import Document
from lxml import etree as ET
from test_preservation import PNG

from docxfix.editing import NS, PackageEditor, element, number_text, tag, xml_bytes
from docxfix.ooxml import add_numbering_definition, apply_numbering
from docxfix.schemes import get_scheme


def docx_fixture(path):
    document = Document()
    document.sections[0].header.paragraphs[0].text = "頁首原樣"
    num_id = add_numbering_definition(document, get_scheme("tw-common"))
    for text, depth in (("First", 0), ("Child A", 1), ("Child B", 1), ("Second", 0)):
        paragraph = document.add_paragraph(text)
        apply_numbering(paragraph, num_id, depth)
        paragraph.runs[0].bold = True
        paragraph.runs[0].font.name = "Arial"
    paragraph = document.add_paragraph("一、 手打題號")
    paragraph.runs[0].add_picture(BytesIO(PNG))
    document.add_table(rows=1, cols=1).cell(0, 0).text = "Table text"
    document.save(path)


def odt_fixture(path):
    root = ET.Element(tag("office:document-content"), nsmap=NS)
    root.set(tag("office:version"), "1.3")
    automatic = element("office:automatic-styles")
    style = element("text:list-style", style__name="OriginalList")
    for depth in range(1, 10):
        definition = element("text:list-level-style-number", text__level=depth)
        definition.set(tag("style:num-format"), "1")
        definition.set(tag("style:num-suffix"), ".")
        style.append(definition)
    automatic.append(style)
    root.append(automatic)
    body = element("office:body")
    text = element("office:text")
    root.append(body)
    body.append(text)
    lst = element("text:list")
    lst.set(tag("text:style-name"), "OriginalList")
    lst.set(tag("xml:id"), "OriginalSequence")
    text.append(lst)
    for number in range(3):
        item, paragraph = element("text:list-item"), element("text:p")
        paragraph.text = f"Original {number}"
        item.append(paragraph)
        lst.append(item)
    paragraph = element("text:p")
    paragraph.text = "一、 手打"
    span = element("text:span")
    span.text = "字型保留"
    span.set(tag("text:style-name"), "OriginalFont")
    paragraph.append(span)
    text.append(paragraph)
    manifest = ET.Element(tag("manifest:manifest"), nsmap={"manifest": NS["manifest"]})
    manifest.set(tag("manifest:version"), "1.3")
    for name, mime in (
        ("/", "application/vnd.oasis.opendocument.text"),
        ("content.xml", "text/xml"),
        ("Pictures/test.png", "image/png"),
        ("styles.xml", "text/xml"),
    ):
        entry = element("manifest:file-entry")
        entry.set(tag("manifest:full-path"), name)
        entry.set(tag("manifest:media-type"), mime)
        manifest.append(entry)
    styles = ET.Element(tag("office:document-styles"), nsmap=NS)
    styles.set(tag("office:version"), "1.3")
    with ZipFile(path, "w", ZIP_DEFLATED) as archive:
        archive.writestr(
            "mimetype", b"application/vnd.oasis.opendocument.text", compress_type=ZIP_STORED
        )
        archive.writestr("content.xml", xml_bytes(root))
        archive.writestr("styles.xml", xml_bytes(styles))
        archive.writestr("Pictures/test.png", PNG)
        archive.writestr("META-INF/manifest.xml", xml_bytes(manifest))


@pytest.fixture(params=["docx", "odt"])
def source(request, tmp_path):
    path = tmp_path / f"input.{request.param}"
    (docx_fixture if request.param == "docx" else odt_fixture)(path)
    return path


def test_local_change_preserves_unselected_styles_images_and_all_untouched_parts(source):
    editor = PackageEditor(source)
    original = source.read_bytes()
    before = editor.paragraphs()
    target_id = "1"
    run_styles = ET.tostring(editor.nodes[1].find(tag("w:r"))) if editor.kind == "docx" else None
    editor.apply(
        [
            {
                "ids": [target_id],
                "level": 4,
                "marker": {"format": "lowerLetter", "template": "{n}."},
                "counter": "restart",
            }
        ]
    )
    after = editor.paragraphs()
    assert after[1]["level"] == 4
    assert after[1]["marker"] == "a."
    assert after[0]["level"] == before[0]["level"]
    assert after[2]["level"] == before[2]["level"]
    assert after[2]["marker"] == ("（一）" if editor.kind == "docx" else "2.")
    if editor.kind == "docx":
        assert ET.tostring(editor.nodes[1].find(tag("w:r"))) == run_styles
    assert [p["text"] for p in before] == [p["text"] for p in after]
    target = source.with_name("result" + source.suffix)
    report = editor.save(target)
    assert not report["render_verified"]
    with ZipFile(source) as old, ZipFile(target) as new:
        for name in old.namelist():
            if name not in report["changed_parts"]:
                assert new.read(name) == old.read(name), name
    reopened = PackageEditor(target).paragraphs()
    assert reopened[1]["marker"] == "a."
    assert reopened[1]["level"] == 4
    assert source.read_bytes() == original


def test_level_and_marker_are_separate_and_toc_role_is_explicit(source):
    editor = PackageEditor(source)
    original_marker = editor.paragraphs()[1]["marker"]
    editor.apply([{"ids": ["1"], "level": 4}])
    assert editor.paragraphs()[1]["marker"] == original_marker
    assert editor.paragraphs()[1]["level"] == 4
    editor.apply([{"ids": ["1"], "marker": {"format": "upperLetter", "template": "({n})"}}])
    assert editor.paragraphs()[1]["level"] == 4
    editor.apply([{"ids": ["1"], "heading": "exclude"}])
    assert editor.paragraphs()[1]["heading"] is None
    editor.apply([{"ids": ["1"], "heading": "include"}])
    assert editor.paragraphs()[1]["heading"] == 4


def test_custom_marker_and_selected_sequence(source):
    editor = PackageEditor(source)
    editor.apply(
        [
            {
                "ids": ["0", "1"],
                "level": 3,
                "marker": {"format": "decimal", "template": "附件{n}："},
                "counter": "start",
                "start": 9,
            }
        ]
    )
    paragraphs = editor.paragraphs()
    assert [p["marker"] for p in paragraphs[:2]] == ["附件9：", "附件10："]
    assert paragraphs[2]["format"] != "lowerLetter"


def test_explicit_sequence_joins_adjacent_selection_from_different_original_lists(source):
    editor = PackageEditor(source)
    editor.apply(
        [{"ids": ["1"], "level": 4, "marker": {"format": "lowerLetter", "template": "{n}."}}]
    )
    editor.apply(
        [
            {
                "ids": ["1", "2"],
                "level": 3,
                "counter": "start",
                "start": 9,
                "marker": {"format": "decimal", "template": "Exhibit {n}:"},
            }
        ]
    )
    assert [p["marker"] for p in editor.paragraphs()[1:3]] == ["Exhibit 9:", "Exhibit 10:"]


def test_continue_from_explicit_paragraph(source):
    editor = PackageEditor(source)
    first_count = editor.paragraphs()[0]["counter"]
    editor.apply(
        [
            {
                "ids": ["2"],
                "level": 1,
                "counter": "continue",
                "continue_from": "0",
                "marker": {"format": "decimal", "template": "{n}."},
            }
        ]
    )
    assert editor.paragraphs()[2]["counter"] == first_count + 1


def test_linked_continuation_uses_real_native_list_counter(source):
    editor = PackageEditor(source)
    editor.apply([{"ids": ["3"], "counter": "link", "continue_from": "2"}])
    paragraphs = editor.paragraphs()
    assert paragraphs[3]["group"] == paragraphs[2]["group"]
    assert paragraphs[3]["level"] == paragraphs[2]["level"]
    assert paragraphs[3]["counter"] == paragraphs[2]["counter"] + 1
    target = source.with_name("linked" + source.suffix)
    editor.save(target)
    assert PackageEditor(target).paragraphs()[3]["counter"] == paragraphs[3]["counter"]


def test_font_choice_is_explicit_local_and_does_not_change_numbering(source):
    editor = PackageEditor(source)
    before = editor.paragraphs()
    editor.apply(
        [{"ids": ["1"], "fonts": {"eastAsia": "全字庫正楷體", "latin": "Times New Roman"}}]
    )
    after = editor.paragraphs()
    assert {"全字庫正楷體", "Times New Roman"} <= set(after[1]["fonts"])
    assert after[0] == before[0]
    assert after[2] == before[2]
    assert after[1]["level"] == before[1]["level"]
    assert after[1]["marker"] == before[1]["marker"]
    target = source.with_name("font-edit" + source.suffix)
    editor.save(target)
    assert {"全字庫正楷體", "Times New Roman"} <= set(
        PackageEditor(target).paragraphs()[1]["fonts"]
    )


def test_fullwidth_compatibility_requires_explicit_paragraph_language(source):
    editor = PackageEditor(source)
    editor.apply([{"ids": ["1"], "marker": {"format": "decimalFullWidth", "template": "({n})"}}])
    assert any(
        issue["code"] == "fullwidth-numbering" for issue in editor.compatibility("moda")["issues"]
    )
    original_other = editor.paragraphs()[0]
    editor.apply([{"ids": ["1"], "language": "zh-TW"}])
    assert "zh-TW" in editor.paragraphs()[1]["languages"]
    assert editor.paragraphs()[0] == original_other
    assert not any(
        issue["code"] == "fullwidth-numbering" for issue in editor.compatibility("moda")["issues"]
    )


def test_manual_prefix_trim_preserves_inline_content(source):
    editor = PackageEditor(source)
    index = "4" if editor.kind == "docx" else "3"
    editor.apply(
        [
            {
                "ids": [index],
                "remove_prefix": True,
                "level": 2,
                "marker": {"format": "decimal", "template": "{n})"},
            }
        ]
    )
    assert not editor.paragraphs()[int(index)]["text"].startswith("一、")
    if editor.kind == "docx":
        assert len(editor.nodes[int(index)].xpath(".//w:drawing", namespaces=NS)) == 1
    else:
        assert (
            editor.nodes[int(index)].find(tag("text:span")).get(tag("text:style-name"))
            == "OriginalFont"
        )


def test_compatibility_target_is_offline_and_fonts_are_not_silently_replaced(source):
    editor = PackageEditor(source)
    for destination in ("word", "google", "libreoffice", "moda"):
        report = editor.compatibility(destination)
        assert report["target"] == destination
        assert not report["render_verified"]
    with pytest.raises(ValueError, match="destination"):
        editor.compatibility("other")


@pytest.mark.parametrize(
    "operation",
    [
        {"ids": ["999"], "level": 1},
        {"ids": ["0"], "level": 0},
        {"ids": ["0"], "level": 10},
        {"ids": ["0"], "delta": 2},
        {"ids": ["0"], "marker": {"format": "decimal", "template": "static"}},
        {"ids": ["0"], "marker": {"format": "bullet", "template": "abc"}},
        {"ids": ["0"], "counter": "start", "start": 0},
        {"ids": ["0"], "counter": "continue", "continue_from": "2"},
    ],
)
def test_bad_edits_never_produce_output(source, operation):
    editor = PackageEditor(source)
    with pytest.raises(ValueError):
        editor.apply([operation])


def test_noop_package_members_are_byte_identical(source):
    editor = PackageEditor(source)
    target = source.with_name("noop" + source.suffix)
    editor.save(target)
    with ZipFile(source) as old, ZipFile(target) as new:
        assert {name: old.read(name) for name in old.namelist()} == {
            name: new.read(name) for name in new.namelist()
        }
    with pytest.raises(ValueError, match="original"):
        editor.save(source)
    with pytest.raises(ValueError, match="original"):
        editor.save(target)


def test_signed_packages_are_distinguished_from_signature_images(source):
    with ZipFile(source, "a") as archive:
        archive.writestr("Pictures/signature.png", PNG)
    editor = PackageEditor(source)
    editor.apply([{"ids": ["0"], "level": 2}])
    signed = (
        "_xmlsignatures/sig1.xml" if source.suffix == ".docx" else "META-INF/documentsignatures.xml"
    )
    with ZipFile(source, "a") as archive:
        archive.writestr(signed, b"<signature/>")
    with pytest.raises(ValueError, match="signature"):
        PackageEditor(source).apply([{"ids": ["0"], "level": 2}])


def test_odt_complex_item_refuses_numbering_change_without_deleting_content(tmp_path):
    source = tmp_path / "complex.odt"
    odt_fixture(source)
    editor = PackageEditor(source)
    item = editor.nodes[0].getparent()
    second = element("text:p")
    second.text = "Same numbered item, second paragraph"
    item.append(second)
    before = ET.tostring(editor.root)
    with pytest.raises(ValueError, match="multiple paragraphs"):
        editor.apply([{"ids": ["0"], "level": 2}])
    assert ET.tostring(editor.root) == before


def test_odt_list_anchor_and_continuations_survive_local_change(tmp_path):
    source = tmp_path / "anchors.odt"
    odt_fixture(source)
    editor = PackageEditor(source)
    editor.apply([{"ids": ["1"], "level": 4}])
    ids = editor.root.xpath(".//@xml:id", namespaces=NS)
    assert "OriginalSequence" in ids
    assert len(ids) == len(set(ids))
    for reference in editor.root.xpath(".//@text:continue-list", namespaces=NS):
        assert reference in ids


def test_subtree_preserves_relative_levels_and_other_roots(tmp_path):
    source = tmp_path / "input.docx"
    docx_fixture(source)
    editor = PackageEditor(source)
    editor.apply([{"ids": ["0"], "subtree": True, "delta": 1}])
    assert [p["level"] for p in editor.paragraphs()[:4]] == [2, 3, 3, 1]


@pytest.mark.parametrize(
    ("number", "fmt", "expected"),
    [
        (27, "lowerLetter", "aa"),
        (100, "decimalFullWidth", "１００"),
        (10, "taiwaneseCounting", "十"),
        (101, "taiwaneseCounting", "一百零一"),
        (10, "ideographLegalTraditional", "壹拾"),
        (4, "upperRoman", "IV"),
        (11, "ideographTraditional", None),
    ],
)
def test_number_labels(number, fmt, expected):
    assert number_text(number, fmt) == expected
