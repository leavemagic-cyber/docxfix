# DocxFix handoff

Updated: 2026-08-31

## Objective

Build and publish a lightweight, bilingual `.docx` layout fixer for people who
used spaces and manually typed numbers to make Word look aligned. The product
must be obvious to use, deterministic, local-only, and always write a new copy.

Auto detection is a convenience, never a lock-in. Both numbering and page
numbers must always retain visible user choices.

## Implemented product slice

- Three-step Traditional Chinese and English local browser interface.
- Numbering choices: Auto, Keep current numbering, Taiwan thesis, Taiwan
  official document, Traditional Chinese general, Taiwan statute, and decimal.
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
- `uv build` — source distribution and wheel built; the wheel contains the
  three web assets and `docxfix/__main__.py`.
- Browser end-to-end test — upload, custom numbering choice, continuous and
  split pagination controls, repair, and download passed; console errors were
  empty and automated accessibility scan returned zero violations.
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
- The document-skill LibreOffice renderer was unavailable on this machine; that
  path is UNVERIFIED and is not counted as a pass.

## Release state

- Public repository: <https://github.com/leavemagic-cyber/docxfix>
- Release: <https://github.com/leavemagic-cyber/docxfix/releases/tag/v0.1.0>
- Tag `v0.1.0` points to commit `e35c83bc66788142ce78707894ddd85fcf9e430d`.
- Main CI run `33321713085` and tag CI run `33321757801` passed on Windows and
  Ubuntu with Python 3.11 and 3.13.
- Release run `33321757785` rebuilt and smoke-tested the Windows app before
  publishing `DocxFix-windows-x64.exe` (14,509,585 bytes) and
  `SHA256SUMS.txt`.
- Executable SHA-256:
  `d434e9be2b852c9e63b68fd9e72fbdb9f23858a93c42a6b7f20ebca5b86337f2`.
  The downloaded checksum text was compared with GitHub's executable asset
  digest and matched.
- Repository is public with Issues and Discussions enabled, wiki disabled,
  relevant topics applied, and private vulnerability reporting enabled.
