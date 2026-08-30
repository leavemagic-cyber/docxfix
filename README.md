# DocxFix

[![CI](https://github.com/leavemagic-cyber/docxfix/actions/workflows/ci.yml/badge.svg)](https://github.com/leavemagic-cyber/docxfix/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-087f70.svg)](LICENSE)

**Turn manual Word hacks into real structure. No Word expertise, no cloud.**

[繁體中文](README.zh-TW.md)

![DocxFix local structure-repair interface](docs/assets/docxfix-ui.png)

If you lined up headings with the spacebar, typed every number by hand, or gave
up trying to separate cover and body page numbers, DocxFix repairs the hidden
structure underneath the page.

It converts visual hacks into native Word numbering, indents, sections, fields,
and table settings while keeping the original file untouched. Auto detect is the
default, never a lock-in: numbering and page numbers always have a visible manual
choice, and every run can include a machine-readable repair report.

> **Alpha:** use the repaired copy as a draft and review it before submission.

## Three steps

1. Drop in a `.docx` file.
2. Keep the detected settings or change them.
3. Click **Fix and download a copy**.

Everything runs through `127.0.0.1` on your own computer. The document is not
sent to a server, no AI model is downloaded, and the source file is never
overwritten.

## Windows: double-click and use it

Download `DocxFix-windows-x64.exe` from the
[latest release](https://github.com/leavemagic-cyber/docxfix/releases/latest),
then double-click it. Your browser opens the local interface. Use **Close** in
the top-right corner when finished so nothing remains running in the background.

The alpha executable is not code-signed yet, so Windows may show an unknown
publisher warning. A SHA-256 file is attached to every release.

## What it fixes

- **Manual numbering and spacebar alignment** → real multilevel Word numbering
  with real hanging indents and tabs.
- **Fake paragraph indents** → real first-line indentation. Clear Chinese
  spacebar hacks are automatic; ambiguous cases stay optional.
- **Numbering choice** → Auto, Keep current numbering, Taiwan thesis, Taiwan
  official document, Traditional Chinese general, Taiwan statute, English legal,
  decimal, or an imported rule pack.
- **Shareable rule packs** → export any built-in hierarchy to JSON, edit it, validate
  it, and reuse it from the local interface or CLI.
- **Page-number choice** → Keep as is, one continuous sequence, or custom
  cover/front-matter/body sections. Number style and starting value are yours.
- **Table of contents** → optional Word TOC structure that can be updated later.
- **Tables stuck on one page** → natural cross-page flow, repeated header rows,
  and removal of fixed-height pagination traps.
- **Repair evidence** → download JSON showing each selected change, its before/after
  text, confidence, reason, and anything deliberately skipped.

The built-in Taiwan presets and their source rationale are documented in
[Numbering references](docs/NUMBERING_REFERENCES.md). The portable JSON format is
documented in [Custom numbering rule packs](docs/CUSTOM_RULE_PACKS.md).

## Why another Word tool?

The open-source Word formatting category already has capable projects. For example,
[Word-Formatter-Pro](https://github.com/cwyalpha/Word-Formatter-Pro) and
[docformat-gui](https://github.com/KaguraNanaga/docformat-gui) cover broad document
cleanup, while [thesis-typeset](https://github.com/153lsr/thesis-typeset) targets
configurable thesis formatting. DocxFix deliberately takes a narrower path:

- repair manually faked layout into native Word structure;
- let the user inspect and select proposed changes before applying them;
- make numbering hierarchies portable across languages and organizations; and
- produce a repair report instead of asking the user to trust a black box.

It is not a universal school-template engine, a writing assistant, or an AI document
beautifier.

## Safety rules

- Always writes a new `*-fixed.docx` copy.
- Does not rewrite wording.
- Selects only high-confidence changes by default and shows the exact paragraphs
  before applying them.
- Preserves inserted or non-sequential statute labels such as `第1-1條`.
- Never guesses that two similar tables should be merged.
- Rejects non-local browser origins and deletes its temporary session when the
  local app closes.

## Current limits

- `.docx` only. ODT is planned after the Word path is stable.
- Automatic page-number setup currently requires a single-section input and
  refuses odd/even footer layouts. Custom split pagination also refuses footer
  images or hyperlinks until their relationships can be copied safely.
- It repairs normal document paragraphs and tables, not text boxes or every
  publisher-specific template rule.
- A TOC is a Word field; open the result in Word and update fields if Word has
  not refreshed it automatically.
- PPTX is intentionally separate: slide overflow and object alignment need a
  different engine, not a misleading checkbox.

## Python and CLI

```powershell
python -m pip install "git+https://github.com/leavemagic-cyber/docxfix.git"
docxfix
```

Running `docxfix` opens the same local interface. The deterministic CLI is also
available:

```powershell
docxfix scan report.docx
docxfix schemes --export en-legal --output my-outline.json
docxfix fix report.docx --scheme-file my-outline.json --repair-tables --report repair.json
docxfix fix thesis.docx --front-start 4 --body-start 12 --front-format lowerRoman
docxfix fix report.docx --continuous-page-numbers --page-format decimal --page-start 1
```

## Development

```powershell
python -m pip install -e ".[dev]"
pytest -q
ruff check .
ruff format --check .
```

All test documents are synthetic. No user document is included in this repo.

MIT licensed.
