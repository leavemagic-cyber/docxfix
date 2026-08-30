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
- The initial milestone passed 24 tests; the completed 29-test release-path,
  browser, package-content, and reviewer-role evidence is recorded below.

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

- `uv run ruff check .`, `uv run ruff format --check .`, and
  `node --check src/docxfix/web/app.js` — PASS.
- `uv run pytest -q` — 29 synthetic behavior tests passed.
- `uv build` produced `docxfix-0.2.0.tar.gz` and the `0.2.0` wheel; the wheel
  contains both icon files, all three web assets, and `docxfix/__main__.py`.
- CLI end-to-end verification exported and reimported `en-legal`, detected all
  six levels, wrote a repaired DOCX and JSON report, preserved the source hash,
  reopened the output, and confirmed native `upperRoman`, `upperLetter`,
  `decimal`, and `lowerLetter` numbering in OOXML.
- Browser end-to-end verification covered upload, corrected Traditional Chinese
  auto-detection, rule-pack import, repair, DOCX download, repair-report
  download, and the English UI. A 390 px viewport had no horizontal overflow;
  rule cards and report actions remained visible; console errors were empty.
- Browser counterexamples confirmed that reimporting a built-in ID creates only
  one explicit custom card, and that its custom name cannot leak into a later
  document's automatic built-in detection. The in-app browser did not expose a
  download event for the client-side Blob rule export; the button produced no
  console error, while CLI rule export and browser rule import were directly
  verified.
- Reviewer-role counterexamples rejected wrong schemas, more than nine levels,
  unknown formats, invalid regular expressions, and `%10` placeholders. An
  existing CLI report target now fails before creating a partial DOCX.
- One final reviewer-role round returned zero behavioral defects after the
  repairs above.
- A custom split-page run produced OOXML page settings
  `[(None, None), ('upperRoman', '2'), ('decimal', '7')]`.
- Microsoft Word 16 exported the synthetic repaired fixture to a seven-page
  PDF. Visual inspection showed an unnumbered cover, Roman front matter,
  restarted Arabic body numbers, working TOC content, and repeated table
  headers across pages.
- Microsoft Word 16 separately rendered the corrected official-document preset;
  visual inspection confirmed `一、 → (一) → １、 → (１)` and showed that an
  unrelated `甲、` marker remained untouched.
- The locally rebuilt Windows app passed upload → scan → continuous lower-Roman
  page numbering from 3 → table repair → DOCX and report downloads → ZIP
  validation → clean shutdown. The smoke test also verified the public-document
  and English legal presets, sanitized report paths, recorded numbering changes,
  and an unchanged source hash.
- The local Windows executable is 14,747,197 bytes with SHA-256
  `0bbf11cbc9b9c67d136aeb3a10a12534dc3bb8202ad42d17705cdb113c2d4819`;
  its extracted Windows icon is 32 x 32 px.
- The document-skill LibreOffice renderer was unavailable on this machine; that
  path is UNVERIFIED and is not counted as a pass.

## Release state

- Public repository: <https://github.com/leavemagic-cyber/docxfix>
- Current release: <https://github.com/leavemagic-cyber/docxfix/releases/tag/v0.2.0>
- Tag `v0.2.0` points to commit
  `d58c232c6921eac108c37d443b188bba73a24e54`.
- Main CI run `33329452646` and tag CI run `33329551350` passed on Windows
  and Ubuntu with Python 3.11 and 3.13.
- Release run `33329551510` rebuilt and smoke-tested the Windows app before
  publishing `DocxFix-windows-x64.exe` (14,704,350 bytes) and
  `SHA256SUMS.txt`.
- Executable SHA-256:
  `eeb48c93ca4c9ee961a3322ffa510f8fdd040d00fbaf469c18f94857bb9ccb77`.
  The public release was downloaded again; its checksum matched, its associated
  DocxFix icon was 32 x 32 px, and the packaged upload -> scan -> repair ->
  DOCX/report download smoke path passed.
- Windows Authenticode reports the executable as `NotSigned`. Both READMEs warn
  that the alpha download may therefore show an unknown-publisher prompt.
- Repository is public with Issues and Discussions enabled, wiki disabled,
  relevant topics applied, and private vulnerability reporting enabled.
