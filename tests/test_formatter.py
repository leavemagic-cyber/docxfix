from __future__ import annotations

import hashlib
import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches

from docxfix.formatter import (
    ContinuousPaginationOptions,
    FormatOptions,
    PaginationOptions,
    TocOptions,
    format_document,
    scan_document,
)
from docxfix.schemes import get_scheme, scheme_from_dict
from docxfix.sections import PageNumberOptions, ThesisPageNumberOptions
from docxfix.tables import TableRepairOptions


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _add_cant_split(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tr_pr.append(OxmlElement("w:cantSplit"))


def _make_fixture(path: Path) -> None:
    document = Document()
    document.add_paragraph("合成測試文件")
    document.add_paragraph("摘要")
    document.add_paragraph("　　這是一段足夠長的摘要正文，用來確認真正的首行縮排。")
    document.add_paragraph("    一、          研究背景")
    document.add_paragraph("（一） 問題意識")
    document.add_paragraph("1、 第一個問題")
    document.add_paragraph("（1） 問題細節")
    document.add_paragraph("甲、 補充說明")

    table = document.add_table(rows=1, cols=2)
    table.cell(0, 0).text = "欄位"
    table.cell(0, 1).text = "內容"
    for number in range(1, 41):
        cells = table.add_row().cells
        cells[0].text = str(number)
        cells[1].text = f"這是第 {number} 列的純合成測試內容。"
    for row in table.rows:
        _add_cant_split(row)
        row.height = Inches(0.2)
        row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.keep_with_next = True
    document.save(path)


class FormatterTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp_dir = tempfile.TemporaryDirectory()
        self.root = Path(self.temp_dir.name)
        self.source = self.root / "source.docx"
        _make_fixture(self.source)

    def tearDown(self) -> None:
        self.temp_dir.cleanup()

    def test_scan_reports_outline_indent_and_table_blockers(self) -> None:
        report = scan_document(self.source, "tw-common")
        self.assertEqual(report.paragraph_count, 8)
        self.assertEqual(len(report.candidates), 6)
        self.assertEqual(report.tables[0]["rows_preventing_split"], 41)
        self.assertEqual(report.tables[0]["exact_row_heights"], 41)
        self.assertTrue(report.tables[0]["may_block_pagination"])

    def test_custom_english_rule_pack_builds_native_word_numbering(self) -> None:
        source = self.root / "contract.docx"
        document = Document()
        for text in ("I. Scope", "A. Definitions", "1. Service", "a. Availability"):
            document.add_paragraph(text)
        document.save(source)
        payload = get_scheme("en-legal").to_dict()
        payload["id"] = "team-contract"

        target = self.root / "contract-fixed.docx"
        report = format_document(
            source,
            target,
            FormatOptions(scheme=scheme_from_dict(payload)),
        )

        fixed = Document(target)
        numbering_xml = fixed.part.numbering_part.element.xml
        for number_format in ("upperRoman", "upperLetter", "decimal", "lowerLetter"):
            self.assertIn(number_format, numbering_xml)
        self.assertEqual(
            [item.text for item in fixed.paragraphs],
            ["Scope", "Definitions", "Service", "Availability"],
        )
        self.assertEqual(report.scheme, "team-contract")
        self.assertEqual(report.summary["numbering_converted"], 4)

    def test_format_builds_new_copy_with_numbering_toc_pages_and_table_flow(self) -> None:
        before_hash = _sha256(self.source)
        target = self.root / "fixed.docx"
        report = format_document(
            self.source,
            target,
            FormatOptions(
                scheme="tw-common",
                toc=TocOptions(before_paragraph=3, depth=5),
                pagination=PaginationOptions(
                    front_matter_starts_at=1,
                    body_starts_at=3,
                    numbering=ThesisPageNumberOptions(
                        front_format="upperRoman",
                        restart_front_at=2,
                        restart_body_at=7,
                    ),
                ),
                tables=TableRepairOptions(
                    repeat_header_rows=1,
                    row_policy="allow_split",
                ),
            ),
        )

        self.assertEqual(_sha256(self.source), before_hash)
        self.assertNotEqual(report.input_sha256, report.output_sha256)
        self.assertFalse(report.skipped_candidate_ids)
        self.assertEqual(len(report.applied_changes), 6)
        self.assertFalse(report.skipped_changes)
        numbering_change = next(
            item for item in report.applied_changes if item["kind"] == "outline"
        )
        self.assertEqual(numbering_change["before"], "    一、          研究背景")
        self.assertEqual(numbering_change["after"], "研究背景")
        self.assertTrue(numbering_change["reason"])
        self.assertEqual(report.summary["numbering_converted"], 5)
        self.assertEqual(report.summary["indents_converted"], 1)
        self.assertEqual(report.summary["tables_repaired"], 1)
        self.assertTrue(report.toc_added)
        self.assertTrue(report.pagination_added)

        fixed = Document(target)
        self.assertEqual(len(fixed.sections), 3)
        texts = [paragraph.text for paragraph in fixed.paragraphs]
        self.assertIn("研究背景", texts)
        self.assertNotIn("    一、          研究背景", texts)
        self.assertIn("這是一段足夠長的摘要正文，用來確認真正的首行縮排。", texts)

        numbering_xml = fixed.part.numbering_part.element.xml
        self.assertIn("taiwaneseCounting", numbering_xml)
        self.assertIn("%1、", numbering_xml)
        document_xml = fixed.element.xml
        self.assertIn("TOC", document_xml)
        self.assertIn('w:firstLineChars="200"', document_xml)

        pg_num_types = [section._sectPr.find(qn("w:pgNumType")) for section in fixed.sections]
        self.assertIsNone(pg_num_types[0])
        self.assertEqual(pg_num_types[1].get(qn("w:fmt")), "upperRoman")
        self.assertEqual(pg_num_types[1].get(qn("w:start")), "2")
        self.assertEqual(pg_num_types[2].get(qn("w:fmt")), "decimal")
        self.assertEqual(pg_num_types[2].get(qn("w:start")), "7")
        self.assertNotIn(" PAGE ", fixed.sections[0].footer._element.xml)
        self.assertIn(" PAGE ", fixed.sections[1].footer._element.xml)
        self.assertIn(" PAGE ", fixed.sections[2].footer._element.xml)

        repaired_table = fixed.tables[0]
        first_tr_pr = repaired_table.rows[0]._tr.trPr
        self.assertIsNotNone(first_tr_pr.find(qn("w:tblHeader")))
        for row in repaired_table.rows:
            tr_pr = row._tr.trPr
            self.assertIsNone(tr_pr.find(qn("w:cantSplit")))
            height = tr_pr.find(qn("w:trHeight"))
            self.assertEqual(height.get(qn("w:hRule")), "atLeast")
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    p_pr = paragraph._p.pPr
                    self.assertIsNone(p_pr.find(qn("w:keepNext")))

    def test_continuous_page_numbers_are_user_selectable(self) -> None:
        target = self.root / "continuous.docx"
        report = format_document(
            self.source,
            target,
            FormatOptions(
                scheme="tw-common",
                selected_candidate_ids=frozenset(),
                pagination=ContinuousPaginationOptions(
                    PageNumberOptions(number_format="lowerRoman", start_at=3)
                ),
            ),
        )
        self.assertTrue(report.pagination_added)
        fixed = Document(target)
        self.assertEqual(len(fixed.sections), 1)
        page_type = fixed.sections[0]._sectPr.find(qn("w:pgNumType"))
        self.assertEqual(page_type.get(qn("w:fmt")), "lowerRoman")
        self.assertEqual(page_type.get(qn("w:start")), "3")
        self.assertIn(" PAGE ", fixed.sections[0].footer._element.xml)

    def test_split_page_numbers_refuse_relationship_backed_footers(self) -> None:
        source = Document(self.source)
        footer = source.sections[0].footer
        relationship_id = footer.part.relate_to(
            "https://example.com",
            RELATIONSHIP_TYPE.HYPERLINK,
            is_external=True,
        )
        hyperlink = OxmlElement("w:hyperlink")
        hyperlink.set(qn("r:id"), relationship_id)
        footer.paragraphs[0]._p.append(hyperlink)
        source.save(self.source)

        with self.assertRaisesRegex(ValueError, "images or hyperlinks"):
            format_document(
                self.source,
                self.root / "linked-footer.docx",
                FormatOptions(
                    selected_candidate_ids=frozenset(),
                    pagination=PaginationOptions(
                        front_matter_starts_at=1,
                        body_starts_at=3,
                    ),
                ),
            )

    def test_never_overwrites_input_or_existing_output(self) -> None:
        with self.assertRaises(ValueError):
            format_document(self.source, self.source)
        existing = self.root / "existing.docx"
        existing.write_bytes(b"sentinel")
        with self.assertRaises(FileExistsError):
            format_document(self.source, existing)


if __name__ == "__main__":
    unittest.main()
