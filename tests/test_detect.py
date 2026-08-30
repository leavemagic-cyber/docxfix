from __future__ import annotations

import unittest
from copy import deepcopy

from docxfix.detect import ParagraphSnapshot, detect_candidates
from docxfix.schemes import get_scheme, list_schemes, scheme_from_dict


class SchemeTests(unittest.TestCase):
    def test_required_presets_are_present(self) -> None:
        ids = {scheme.id for scheme in list_schemes()}
        self.assertTrue(
            {
                "tw-thesis",
                "tw-thesis-extended",
                "tw-public",
                "tw-common",
                "tw-law",
                "en-legal",
                "decimal",
            }
            <= ids
        )

    def test_taiwan_presets_have_expected_previews(self) -> None:
        self.assertEqual(get_scheme("tw-thesis").preview, "壹、 → 一、 → （一） → 1. → （1）")
        public = get_scheme("tw-public")
        self.assertEqual(public.preview, "一、 → (一) → １、 → (１)")
        self.assertEqual(
            [level.number_format for level in public.levels],
            ["taiwaneseCounting", "taiwaneseCounting", "decimalFullWidth", "decimalFullWidth"],
        )
        self.assertEqual(get_scheme("tw-common").preview, "一、 → （一） → 1、 → （1） → 甲、")
        law = get_scheme("tw-law")
        self.assertEqual(law.preview, "第1條 → 一、 → （一） → １、")
        self.assertEqual(law.levels[-1].number_format, "decimalFullWidth")
        self.assertEqual(get_scheme("en-legal").preview, "I. → A. → 1. → a. → (1) → (a)")

    def test_shareable_scheme_round_trip_is_validated(self) -> None:
        payload = get_scheme("en-legal").to_dict()
        payload["id"] = "team-contract"
        custom = scheme_from_dict(payload)
        self.assertEqual(custom.id, "team-contract")
        self.assertEqual(custom.preview, "I. → A. → 1. → a. → (1) → (a)")

        invalid = deepcopy(payload)
        invalid["levels"][1]["level_text"] = "%3."
        with self.assertRaisesRegex(ValueError, "must include %2"):
            scheme_from_dict(invalid)

        invalid = deepcopy(payload)
        invalid["levels"][0]["level_text"] = "%10."
        with self.assertRaisesRegex(ValueError, "cannot reference a deeper level"):
            scheme_from_dict(invalid)

        invalid = deepcopy(payload)
        invalid["levels"][0]["marker_pattern"] = "(?P<prefix>I\\.)"
        with self.assertRaisesRegex(ValueError, "named capture"):
            scheme_from_dict(invalid)


class DetectionTests(unittest.TestCase):
    def test_custom_scheme_drives_detection(self) -> None:
        payload = get_scheme("en-legal").to_dict()
        payload["id"] = "team-contract"
        result = detect_candidates(
            [ParagraphSnapshot("I. Scope"), ParagraphSnapshot("A. Definitions")],
            scheme=scheme_from_dict(payload),
        )
        self.assertEqual(result.scheme, "team-contract")
        self.assertEqual([item.level for item in result.candidates], [0, 1])

    def test_auto_detects_english_legal_outline(self) -> None:
        result = detect_candidates(
            [
                ParagraphSnapshot("I. Scope"),
                ParagraphSnapshot("A. Definitions"),
                ParagraphSnapshot("1. Service"),
                ParagraphSnapshot("a. Availability"),
                ParagraphSnapshot("(1) Exceptions"),
                ParagraphSnapshot("(a) Scheduled maintenance"),
            ]
        )
        self.assertEqual(result.scheme, "en-legal")
        self.assertEqual([item.level for item in result.candidates], list(range(6)))
        self.assertTrue(all(item.selected_by_default for item in result.candidates))

    def test_english_preset_does_not_steal_a_multilevel_chinese_document(self) -> None:
        result = detect_candidates(
            [
                ParagraphSnapshot("    一、          研究背景"),
                ParagraphSnapshot("（一）      問題意識"),
                ParagraphSnapshot("1、 使用空白鍵排版"),
                ParagraphSnapshot("（1） 換電腦後容易跑掉"),
                ParagraphSnapshot("甲、 合成補充說明"),
            ]
        )
        self.assertEqual(result.scheme, "tw-common")
        self.assertEqual([item.level for item in result.candidates], list(range(5)))

    def test_ambiguous_parenthesized_digit_uses_body_language(self) -> None:
        chinese = detect_candidates([ParagraphSnapshot("（1） 中文項目")])
        english = detect_candidates([ParagraphSnapshot("(1) English item")])
        self.assertEqual(chinese.scheme, "tw-common")
        self.assertEqual(english.scheme, "en-legal")

    def test_auto_detects_thesis_and_levels(self) -> None:
        result = detect_candidates(
            [
                ParagraphSnapshot("壹、 研究背景"),
                ParagraphSnapshot("一、 問題意識"),
                ParagraphSnapshot("（一） 研究問題"),
                ParagraphSnapshot("1. 第一項"),
                ParagraphSnapshot("（1） 細節"),
            ]
        )
        self.assertEqual(result.scheme, "tw-thesis")
        self.assertEqual([item.level for item in result.candidates], [0, 1, 2, 3, 4])
        self.assertTrue(all(item.selected_by_default for item in result.candidates))

    def test_sequential_articles_are_safe_for_live_numbering(self) -> None:
        result = detect_candidates(
            [
                ParagraphSnapshot("第1條 立法目的"),
                ParagraphSnapshot("一、 適用範圍"),
                ParagraphSnapshot("（一） 中央機關"),
                ParagraphSnapshot("1、 第一細目"),
                ParagraphSnapshot("第2條 主管機關"),
            ]
        )
        self.assertEqual(result.scheme, "tw-law")
        articles = [item for item in result.candidates if item.source_text.startswith("第")]
        self.assertEqual([item.kind for item in articles], ["outline", "outline"])

    def test_inserted_or_nonsequential_articles_are_preserved(self) -> None:
        result = detect_candidates(
            [
                ParagraphSnapshot("第1條 立法目的"),
                ParagraphSnapshot("第1-1條 特別規定"),
                ParagraphSnapshot("第3條 主管機關"),
            ]
        )
        self.assertEqual(result.scheme, "tw-law")
        self.assertEqual(
            [item.kind for item in result.candidates],
            ["outline_preserve", "outline_preserve", "outline_preserve"],
        )
        self.assertEqual(
            [item.proposed_text for item in result.candidates],
            ["第1條 立法目的", "第1-1條 特別規定", "第3條 主管機關"],
        )

    def test_law_divisions_are_exposed_without_rewriting_text(self) -> None:
        result = detect_candidates(
            [ParagraphSnapshot("第一章 總則"), ParagraphSnapshot("第1條 目的")],
            scheme="tw-law",
        )
        self.assertEqual(result.candidates[0].kind, "outline_preserve")
        self.assertEqual(result.candidates[0].source_text, result.candidates[0].proposed_text)

    def test_two_fullwidth_spaces_become_real_first_line_indent(self) -> None:
        result = detect_candidates(
            [ParagraphSnapshot("　　這是一段足夠長的正文，用來確認首行縮排偵測。")],
            scheme="tw-common",
        )
        self.assertEqual(len(result.candidates), 1)
        candidate = result.candidates[0]
        self.assertEqual(candidate.kind, "first_line_indent")
        self.assertEqual(candidate.proposed_text, "這是一段足夠長的正文，用來確認首行縮排偵測。")
        self.assertTrue(candidate.selected_by_default)

    def test_numbering_conversion_consumes_spacebar_alignment(self) -> None:
        result = detect_candidates(
            [ParagraphSnapshot("    一、          研究背景")],
            scheme="tw-common",
        )
        candidate = result.candidates[0]
        self.assertEqual(candidate.kind, "outline")
        self.assertEqual(candidate.consumed_prefix, "    一、          ")
        self.assertEqual(candidate.proposed_text, "研究背景")

    def test_chinese_ascii_indent_is_safe_but_sentence_spaces_are_preserved(self) -> None:
        result = detect_candidates(
            [
                ParagraphSnapshot("    這是使用空白鍵假裝縮排，而且長度足夠的中文正文。"),
                ParagraphSnapshot("這是  句子裡原本就有的空白，不應自動刪除。"),
            ],
            scheme="tw-common",
        )
        self.assertEqual(len(result.candidates), 1)
        self.assertTrue(result.candidates[0].selected_by_default)
        self.assertEqual(
            result.candidates[0].proposed_text, "這是使用空白鍵假裝縮排，而且長度足夠的中文正文。"
        )


if __name__ == "__main__":
    unittest.main()
