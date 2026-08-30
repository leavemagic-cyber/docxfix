# DocxFix handoff

Updated: 2026-08-30

## Objective

Build and publish a lightweight, bilingual `.docx` layout fixer whose default
Traditional Chinese outline is `一、 → （一） → 1、 → （1） → 甲、`.

The first public slice covers four recurring Word pain points:

1. Real multilevel numbering for Taiwan thesis, official-document, general,
   decimal, and statute/article layouts.
2. Optional TOC plus cover/front-matter/body page-number separation.
3. Statute articles: `第1條 → 項（unnumbered）→ 一、 → （一） → 1、`, while
   preserving inserted article labels such as `第1-1條`.
4. Table pagination repair: natural cross-page flow, repeated header rows, and
   an explicit keep-row-together choice.

## Product boundary

- Layout only; never rewrite document meaning.
- Original file is never overwritten.
- Core formatting is deterministic and offline; no model download.
- Traditional Chinese one-click flow is the default; English is also supported.
- Ambiguous paragraphs stay unchanged unless the user explicitly selects them.
- Tables that merely look similar are never merged without confirmation.
- Non-sequential and inserted statute article labels are preserved, not blindly
  renumbered.

## Current state

- Core scan/format API and CLI implemented.
- Presets implemented for Taiwan thesis, official documents, general Traditional
  Chinese, statutes, and decimal outlines.
- TOC fields, three-section thesis pagination, safe first-line indentation, and
  table-pagination repair implemented.
- Ten synthetic behavior tests pass; Ruff and package builds pass.
- No user documents have been opened or used for testing.
- Local UI, rendered DOCX QA, release assets, and public repository remain
  pending.

## Verified commands

- `python -m unittest discover -s tests -v` — 10 tests passed.
- `ruff check .` and `ruff format --check .` — passed.
- `uv build` — source distribution and wheel built.

## Verification boundary

Synthetic `.docx` fixtures will be used for automated tests. Microsoft Word and
LibreOffice rendering, if available, must be reported separately from OOXML tests.
