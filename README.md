# DocxFix

**Prettier for messy Word documents — with Taiwan-ready numbering.**

[繁體中文](README.zh-TW.md)

DocxFix turns typed spaces and manual labels into real Word layout: multilevel
numbering, TOC structure, thesis page numbers, and tables that continue across
pages. It runs locally, uses no AI model, and always writes a new copy.

> Status: early alpha. The deterministic core and CLI work; the one-click local
> interface is under construction.

## What it fixes

- Taiwan thesis presets, including `壹、 → 一、 → （一） → 1. → （1）`.
- Taiwan official-document and Traditional Chinese presets.
- Taiwan statute articles, while preserving inserted labels such as `第1-1條`.
- Optional TOC fields and cover/front-matter/body page numbering.
- Cross-page tables, repeated header rows, and fixed-height pagination traps.
- Typed full-width spaces converted to real first-line indentation.

## Safety by default

- Never overwrites the source file.
- Changes only high-confidence candidates unless you select more.
- Does not rewrite wording or send the document anywhere.
- Refuses to auto-renumber inserted or non-sequential statute articles.

## Core CLI

```powershell
docxfix scan report.docx
docxfix fix report.docx --scheme tw-common --repair-tables
```

Run `docxfix fix --help` for TOC and thesis pagination options.

## Roadmap

- One-click bilingual local interface and Windows executable.
- Visual before/after review.
- ODT adapter after the Word workflow is stable.

PPTX is intentionally outside the first release: slide repair has different
layout problems and deserves its own engine rather than a shallow checkbox.

## Development

```powershell
python -m unittest discover -s tests -v
ruff check .
ruff format --check .
```

MIT licensed.
