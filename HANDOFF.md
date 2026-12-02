# DocxFix handoff

Updated: 2026-11-09

## Latest owner closeout, 2026-12-02

Owner:「你先收尾，但是不要封存」;「Word、MODA 的個別實測<之後測」.
Do not archive this thread or resume testing automatically. Tests must run on
cloud compute when resumed (owner named Kaggle), not the local machine.
Reuse accepted validation for the unchanged v0.3.0a1. No product code or release
changed in this closeout. Google synthetic conversion exposed CJK->decimal list
drift; this is a limited finding, not general compatibility acceptance.
Exact release/receipt checks, deferred scope and resource inventory:
[2026-12-02 closeout](docs/verification/CLOSEOUT_20261202.md).
No new social posts and no push authorized/performed in this closeout.

## Current implementation, 2026-11-09 (alpha published)

Owner: 「可以！開工」. Implementation is authorized for the agreed offline editor,
including MODA ODF/LibreOffice and native ODT. Earlier "no implementation" notes
below describe the research stage and are superseded by this section.

- Fixed same-run image deletion in ooxml.remove_prefix_from_runs; only text,
  tabs and line-break nodes forming the exact prefix are trimmed. Regression
  covers drawings, fields, bookmarks, Latin/CJK fonts, bold and source bytes.
- Added editing.PackageEditor: DOCX/ODT native package editing, per-selection
  level/marker/counter/TOC role, optional subtree, manual-prefix removal,
  explicit Chinese/Latin font changes. Untouched ZIP members are byte-checked
  before source-preserving output. No HTML-to-DOCX reconstruction or upload.
- Added /api/editor/open, preview and save. Save requires matching preview hash;
  supports both formats and correct downloadable suffix/MIME. UI stores edit
  history and replays against original for undo/redo.
- New default offline interface: editor.html/js/css, bilingual, document text,
  searchable/foldable outline, local selection, custom markers, explicit
  continuation target and before/after including downstream numbering changes.
  Previous automatic TOC/page/table UI remains at /repair (DOCX only).
- Compatibility targets Word, Google Docs, LibreOffice and MODA. This is a
  structural risk check, NOT rendering parity. Fonts preserved by default;
  selected explicit font replacement does not install or bundle fonts.
- 85 full-suite tests passed (9.33s); Ruff all-project lint and format checks,
  JS syntax and real isolated headless Edge interaction passed. UI evidence:
  build/ui-qa/results.json and docs/assets/docxfix-editor-{en,zh}.png.
- Native linked continuation and independent next-number starts are separate.
  Reviewer self-review caught same-visible-number list reconnection omitted
  from preview; API and UI now compare list group/format/template as well as
  visible text, with regression covering unchanged 2. in both DOCX and ODT.
- Installed LibreOffice 26.2.5.2 was actually used with an isolated temporary
  profile via scripts/verify_office_roundtrip.py. DOCX and ODT synthetic output
  rendered to PDF; marker a. at level 4 appeared. Reading output exposed ODT
  source-sequence incorrectly restarting at 1; fixed redirection and added a
  remaining-list marker assertion; rerender passed. Details build/office-qa/
  (ignored, synthetic only). This is limited rendering evidence, not Word,
  Google Docs or MODA-specific verification. pypdf only optional QA dependency.
- Final renderer run: four documents, no extracted-text differences against
  expected markers. Includes Chinese counting/legal/stems, alphabetic/Roman,
  explicit zh-TW fullwidth and custom 9 -> 10. Official ODF 1.3 RNG validates
  content.xml and styles.xml for both edited and marker ODT fixtures. Schema
  SHA256: 40bad03efdbb02825230d357da0aa6ac679934c5bf56c6281752c0c24d58e4e6.
- README and bilingual alpha release notes state actual renderer scope and
  complex-list/font limitations. New version: 0.3.0a1. Release workflow detects
  alpha/beta/RC tags as prereleases; README links explicitly to the alpha tag.
- Windows build + packaged DOCX/ODT editor and legacy smoke passed. First smoke failed
  only at an arrow literal in a UTF-8 no-BOM script under PowerShell 5.1;
  ASCII source plus explicit U+2192 fixed the comparison without changing the
  expected value. Final local EXE size 14,807,896 bytes; SHA256
  4146c399ac6f4569603447b5922f48708537cbcecf73de51df12177fe1dcbc1d.
  Build/smoke own processes exited; browser QA server and isolated browser closed.
  Git reports LF-to-CRLF normalization warnings; diff --check has no errors.

Published v0.3.0a1 as a GitHub prerelease from b4708794585a3676caac787c558d7ea96fefda91:
https://github.com/leavemagic-cyber/docxfix/releases/tag/v0.3.0a1
CI42571740211 passed Windows/Linux and Python3.11/3.13 (all four jobs).
Release42571844159 passed build/packaged smoke and uploaded two assets.
Downloaded the public EXE and SHA256SUMS, matched both asset digest and checksum,
then ran packaged DOCX/ODT + legacy smoke successfully. Public EXE:15,197,958 bytes,
SHA256 2b670b4a99cffea4067f607523fb2d5a5b4f10331fbc3728fbe0243ca95b46e5.
Moved that verified public binary into dist/ (replacing our local build) so the
local deliverable matches the release; no redundant downloaded EXE retained.
Release is public, not a draft, explicitly prerelease; bilingual notes read back.
Reviewer-role self-review and the above actual artifact checks are complete.
Complex ODT multi-paragraph items/list headers currently reject changes; no
silent flattening. No new social-platform posts this iteration; historical
publication records below do not establish current platform state.

## Fidelity assessment and cross-editor proposal, 2026-11-09

Owner additionally instructs: 「另外補充，還有台灣公務體系喜歡用的開源也納入」.
Include MODA ODF Application Tools (formerly NDC ODF, based on LibreOffice),
LibreOffice Writer and native ODT workflows as explicit project targets.
This supersedes treating ODT as merely an optional future possibility below;
delivery may be staged, but do not silently drop ODT or force all files through
ODT -> DOCX -> ODT conversion. Existing shipped code is DOCX-only, not newly
compatible just because this scope is recorded. Test MODA independently from
generic LibreOffice. Government fonts/rare characters need explicit fixtures:
標楷體, western text/digits, 全字庫正宋體/正楷體, rare names/custom glyphs.
Do not infer one mandatory government style or silently substitute fonts.
Official sources checked:
https://www.nlsc.gov.tw/cp.aspx?n=15757
https://odf.moda.gov.tw/QA/public/document/19

Owner asks: 「這樣確定格式、字型等不會因為我們離線版而跑掉？」
Then: 「補充！現在還有開源用的word、Google 版的word，這些轉檔很容易階層、標號、格式、字型都跑掉，我覺得可以考慮納入，你認為呢？」

Current version cannot be advertised as lossless. Confirmed a content-loss
defect at src/docxfix/ooxml.py:133: assigning run.text replaces non-text children
of a rewritten run, including its drawing. A synthetic document containing
`一、 測試內容`, bold Arial and a 1x1 PNG in the SAME run was processed through
format_document with FormatOptions(scheme="tw-common"). Saved/reopened output:
applied_count=1; drawing count 1 -> 0; body text retained; bold=True and
font.name=Arial retained. Thus a few retained formatting properties do not
prove complete fidelity. No fix applied yet. A first fixture without a space
after the marker applied zero changes; it was not a valid transformation test.
TemporaryDirectory fixtures were cleaned; no user documents were accessed.

Recommended extension (discussion, not shipped): offline compatibility check
with user-selected destination Word / LibreOffice Writer / Google Docs. Inspect
native numbering, local restarts, level/heading separation, indents, fonts and
section/page numbering. Offer explicit repairs and before/after comparison.
First handle DOCX exported from these tools; ODT import/export is a separate
future scope. Google Docs target means local checking of downloaded DOCX, not
automatic upload of private documents or a proven Google renderer simulation.
Preserve original file; repair only selected properties. A converted file alone
cannot reliably reconstruct lost original hierarchy/fonts; comparison with an
original is required for restoration claims. Missing target fonts cannot be
solved merely by retaining font names, and replacements require user choice.
Need actual editor-specific round-trip tests before claiming compatibility.

Evidence read:
- https://support.microsoft.com/en-au/word/differences-between-the-opendocument-text-odt-format-and-the-word-docx-format
  documents partial/unsupported ODT features and formatting differences.
- https://support.google.com/docs/answer/9406611?hl=en distinguishes editing
  Office files directly from converting to native Google Docs; test separately.
- https://blog.documentfoundation.org/blog/2020/09/08/libreoffice-tt-replacing-microsoft-fonts/
  explains missing-font substitution and visual impact (dated 2020).
- https://python-docx.readthedocs.io/en/latest/api/text.html documents that
  assigning Run.text replaces existing contents while retaining run formatting.
- https://github.com/UseJunior/safe-docx found as another fidelity/comparison
  reference. Only repository landing page inspected; no reuse decision or
  runtime validation. Earlier editor/library comparisons remain applicable.

## Current direction: local paragraph numbering editor

This supersedes the earlier proposal for a public browser-first application.
Owner wants local document handling and independent, selection-scoped changes
to paragraph level and marker appearance. Do not turn a local change into a
document-wide scheme update. Preserve both English and Traditional Chinese.

Owner's latest instruction:
「可以增加！我們一次處理掉類似痛點，另外先到GitHub 看看有沒有人已經解決，懂？」

### GitHub investigation, 2026-11-09

Research inspected upstream documentation, selected core tests, issue bodies,
issue state, and licenses. No upstream editor was installed or smoke-tested.
No new product behavior has been implemented in this investigation.

- `eigenpal/docx-editor`: core tests cover moving list levels with paragraph
  indents and restarting lists on shared definitions, including save/reopen.
  Its root LICENSE is Apache-2.0 with exclusions: `packages/editor-api/`,
  `packages/pro/`, `packages/docx-to-pdf/`, and `packages/telemetry/` use separate
  evaluation terms. The editor-api license does not permit production use or
  redistribution without a separate commercial agreement. Assess free core
  individually; do not bundle the whole API based on the root license.
  Sources: https://github.com/eigenpal/docx-editor/blob/main/LICENSE and
  https://github.com/eigenpal/docx-editor/blob/main/packages/editor-api/LICENSE.md
  Tests read: `packages/core/src/editor/__tests__/list-level-own-indent.test.ts`
  and `packages/core/src/editor/__tests__/list-shared-abstract-restart.test.ts`.
  Issues #1842 and #1847 were CLOSED when checked; closure alone is not a local
  reproduction or proof of Word parity.
- `dolanmiu/docx`: MIT; upstream numbering documentation supports independent
  paragraph level/reference/instance and list continuation/restart. Useful as
  a numbering implementation reference, not evidence of a complete existing
  document editor or lossless arbitrary DOCX rewriting.
  https://github.com/dolanmiu/docx/discussions/1304
- `superdoc/docx-editor`: AGPL-3.0 repository, self-hostable DOCX editor;
  upstream says its editor does not need its own server. A larger alternative
  to assess if a complete editing surface is required, not an automatic drop-in
  dependency for the existing MIT Python tool. Chinese numbering issue #3918
  is CLOSED (2026-08-19); do not describe it as an unresolved current defect.
  https://github.com/superdoc/docx-editor and its issue #3918.
- `python-openxml/python-docx`: existing pinned dependency is 1.2.0. Its
  longstanding issue #25 remains OPEN, but that alone does not prove a missing
  capability in every version. Existing DocxFix already writes numbering XML.
  https://github.com/python-openxml/python-docx/issues/25

### Required behavior and implementation order

1. Per-selection level and marker changes, independently configurable. Moving
   from level 2 to 3 may use the target marker or preserve the current marker.
2. Keep unrelated list definitions and paragraph appearance intact. Highlight
   dependent number changes; do not promise every displayed number elsewhere
   remains unchanged when an earlier item is removed from its sequence.
3. Choose continuation target, restart, or explicit starting value.
4. Optional subtree move retaining relative levels; selection-only stays clear.
5. New marker styles through a simple UI: standard sequences with custom text,
   fixed symbols, and explicit custom sequences. Arbitrary custom-sequence
   live numbering in Word is UNVERIFIED; do not implement it as static text
   while advertising automatic numbering.
6. Keep list depth separate from heading/TOC inclusion; preserve font and
   paragraph appearance unless that exact property is being changed.
7. Show affected paragraphs and downstream counter changes before applying;
   provide undo and source-preserving output. Include existing native lists,
   plain unnumbered paragraphs, and hand-typed markers in acceptance cases.

Current owner-selected scope: improve the existing standalone OFFLINE tool.
Owner: 「我們沒有要做成本機word工作列，那個應該有授權等很多麻煩事，目前離線版要怎麼方便處理，這個才是我覺得可以做的，懂？」
The previous native-Word toolbar recommendation is superseded. Do not build
an add-in or reopen that architectural choice. Licensing concern is the
owner's stated concern, not a verified finding that all Word integration
requires extra licensing. Keep the current local engine, and make locating,
selecting and changing paragraphs convenient inside the standalone interface.
Proposed UI: searchable, collapsible document outline with adjacent text for
context; select one or several paragraphs, then edit level, marker and counter
separately. Preview the affected region and save one repaired copy after the
user finishes several edits. Do not present an approximate outline as an exact
Word page rendering. No new implementation has been verified yet.

### Coverage correction after owner challenge

Owner: 「網路痛點，你確定已經都納入並解決？另外你已經確認目前方案已經是最佳？」

Answer supported by current evidence: no. This is a representative pain-point
inventory, not an exhaustive internet census, and none of the new behavior is
implemented or resolved. Additional cases found on 2026-11-09:

- Marker grows from 9 to 10/100 or z to aa, changes width, and text jumps to
  the next tab stop. Include wrapped-line and mixed full-width/CJK alignment.
  https://www.reddit.com/r/MicrosoftWord/comments/ik53el/
- Copy/paste across files changes the list sequence unexpectedly.
  https://www.reddit.com/r/MicrosoftWord/comments/icopmw/
- Lists inside tables unexpectedly continue across cells/tables or lose
  alignment when restarted. User report, not proof of a Word numeric limit:
  https://learn.microsoft.com/en-us/answers/questions/5528115/word-365-numbered-list-restart-at-1-stopped-workin
- Cross references with deleted numbered headings and tracked changes require
  explicit preservation/validation; do not silently accept revisions or delete
  bookmarks as a numbering repair.
  https://learn.microsoft.com/en-us/answers/questions/4800540/cross-references-to-deleted-heading-%28with-track-ch
- Enter versus Shift+Enter and multiple paragraphs under one numbered item
  need separate behavior; do not split each visual line into a new item.

Official API checks establish primitives, not end-to-end correctness:
`ListFormat.ApplyListTemplateWithLevel` takes ContinuePreviousList, ApplyTo and
ApplyLevel; `WdListApplyTo` includes Selection; `UndoRecord` supports custom
undo operations. `ListLevelNumber` describes the FIRST paragraph in a range,
so do not assume setting it alone handles every selected paragraph.
https://learn.microsoft.com/en-us/office/vba/api/word.listformat.applylisttemplatewithlevel
https://learn.microsoft.com/en-us/office/vba/api/word.wdlistapplyto
https://learn.microsoft.com/en-us/office/vba/api/word.listformat.listlevelnumber

Next implementation checks stay within the standalone offline tool: selection,
local level/marker isolation, counters, table lists, CJK/double-digit alignment,
TOC/bookmarks/references, undo, and save/reopen. Judge convenience and document
preservation together. The native Word API notes above are research history,
not the active product route.

Previous v0.2 release details below are historical evidence dated 2026-08-31.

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
