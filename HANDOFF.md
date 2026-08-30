# DocxFix handoff

Updated: 2026-08-31

## Active v0.2 differentiation slice

Owner instruction: adjust the released repository now after current competitor
research showed that generic one-click Word formatting is already a populated
category.

This slice keeps the existing local-only and non-overwrite boundaries, while
moving the product toward auditable Word structure repair:

1. Add a built-in English legal outline and keep native Word numbering as the
   product's primary distinction.
2. Add validated, shareable JSON numbering-rule packs with import/export paths
   in both the CLI and local interface.
3. Expose a downloadable repair report that records what changed and why.
4. Reposition the bilingual README and interface honestly; do not claim that
   DocxFix is the first Word formatter.

ODT, PPTX, generic font cleanup, and broad document beautification remain out
of scope for this slice.

### v0.2 implementation milestone

- `f9e2c75` adds the validated rule-pack core, English legal preset, custom
  scheme detection/formatting, and behavior tests.
- `66074a6` adds CLI and local-API import/export/validation paths.
- `bb0fc77` adds the bilingual rule-pack controls and new structure-repair
  positioning to the local interface.
- `f5d0f38` adds per-change repair evidence and JSON downloads in both the CLI
  and local interface.
- The focused and full synthetic test suite currently passes with 24 tests;
  release-path, browser, package-content, and reviewer-role verification remain
  open before tagging `v0.2.0`.

## Objective

Build and publish a lightweight, bilingual `.docx` layout fixer for people who
used spaces and manually typed numbers to make Word look aligned. The product
must be obvious to use, deterministic, local-only, and always write a new copy.

Auto detection is a convenience, never a lock-in. Both numbering and page
numbers must always retain visible user choices.

## Implemented product slice

- Three-step Traditional Chinese and English local browser interface.
- Modern responsive visual system with a dedicated DocxFix icon shared by the
  page, favicon, closed screen, and Windows executable.
- Numbering choices: Auto, Keep current numbering, Taiwan thesis, Taiwan
  official document, Traditional Chinese general, Taiwan statute, English
  legal, decimal, and an imported custom rule pack.
- Validated bilingual JSON numbering-rule packs can be exported, imported,
  previewed, and shared from both the CLI and local interface.
- Every repair can produce a JSON evidence report with per-change before/after
  text, reason, confidence, skipped changes, and summary counts.
- Official Taiwan public-document preset corrected to the Executive Yuan's
  four levels: `一、 → (一) → １、 → (１)`.
- Taiwan statute structure: `第1條 → 項（unnumbered）→ 一、 → （一） → １、`.
  Inserted or nonsequential article labels such as `第1-1條` are preserved.
- Clear spacebar alignment before and after a manual marker is removed when the
  marker is converted to real Word numbering.
- Clear Chinese fake first-line indents are converted to paragraph settings;
  ambiguous whitespace remains review-only and interior spaces are untouched.
- Optional Word TOC structure.
- Page-number choices: preserve, one continuous sequence, or custom
  cover/front-matter/body sections. Roman/Arabic style and starting values are
  user-selectable.
- Table pagination repair: natural cross-page flow, repeated header rows, and
  removal of exact-height and keep-together traps.
- Source hashes, atomic output, OOXML ZIP validation, and reopen validation.
- Windows one-file build and release workflows.

## Product and safety boundaries

- Layout only; never rewrite document meaning.
- Source file is never overwritten.
- No cloud service, AI model, telemetry, or user document in the repository.
- Server binds only to `127.0.0.1` or `localhost`, rejects foreign Host/Origin
  requests, and deletes temporary sessions on shutdown.
- Automatic pagination currently accepts only a one-section source and rejects
  odd/even footer layouts rather than partially changing them. Split pagination
  also rejects footer images or hyperlinks until relationships can be copied
  safely.
- Normal paragraphs and tables are in scope; text boxes are not.
- ODT is deferred until the Word path is stable. PPTX requires a separate
  engine and is intentionally not represented as a checkbox.

## Current verification

- `uv run ruff check .` — PASS.
- `uv run ruff format --check .` — PASS.
- `uv run pytest -q` — 18 synthetic behavior tests passed.
- `node --check src/docxfix/web/app.js` — PASS.
- `uv build` — source distribution and wheel built; the wheel contains both
  icon files, all three web assets, and `docxfix/__main__.py`.
- Browser visual checks covered the default desktop viewport and a 390 px
  mobile viewport. The loaded settings workspace, custom split-page controls,
  and primary action had zero horizontal overflow; console errors were empty.
- The v0.1.0 browser end-to-end baseline covered upload, custom numbering,
  continuous and split pagination, repair, and download; its automated
  accessibility scan returned zero violations. The v0.1.1 visual slice reran
  upload and settings interactions with empty console errors, but did not rerun
  that full automated accessibility scan.
- A custom split-page run produced OOXML page settings
  `[(None, None), ('upperRoman', '2'), ('decimal', '7')]`.
- Microsoft Word 16 exported the synthetic repaired fixture to a seven-page
  PDF. Visual inspection showed an unnumbered cover, Roman front matter,
  restarted Arabic body numbers, working TOC content, and repeated table
  headers across pages.
- Microsoft Word 16 separately rendered the corrected official-document preset;
  visual inspection confirmed `一、 → (一) → １、 → (１)` and showed that an
  unrelated `甲、` marker remained untouched.
- The packaged Windows app passed upload → scan → continuous lower-Roman page
  numbering from 3 → table repair → download → ZIP validation. The smoke test
  also verified the exact public-document preset and unchanged source hash.
- The packaged executable exposed the new icon through its Windows PE resource;
  extraction returned the expected 32 px DocxFix icon, and the source ICO
  contains 16, 24, 32, 48, 64, 128, and 256 px sizes.
- The document-skill LibreOffice renderer was unavailable on this machine; that
  path is UNVERIFIED and is not counted as a pass.

## Release state

- Public repository: <https://github.com/leavemagic-cyber/docxfix>
- Current release: <https://github.com/leavemagic-cyber/docxfix/releases/tag/v0.1.1>
- Tag `v0.1.1` points to commit `5b633a47edcc954904c784c10dc02847358c3185`.
- Main CI run `33323323050` and tag CI run `33323377216` passed on Windows
  and Ubuntu with Python 3.11 and 3.13.
- Release run `33323377208` rebuilt and smoke-tested the Windows app before
  publishing `DocxFix-windows-x64.exe` (14,694,921 bytes) and
  `SHA256SUMS.txt`.
- Executable SHA-256:
  `23f306b49c545a50c6e03c45c44f63b872ab2dbfad4df8f6e759c464ed770b09`.
  The public release was downloaded again; its checksum matched, and the
  downloaded executable exposed the expected 32 px DocxFix icon.
- Repository is public with Issues and Discussions enabled, wiki disabled,
  relevant topics applied, and private vulnerability reporting enabled.
