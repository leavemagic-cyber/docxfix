# Contributing to DocxFix

Thanks for helping make Word formatting less painful.

## Good first contributions

- Add a synthetic fixture for a layout pattern DocxFix misses.
- Improve Traditional Chinese or English interface wording.
- Document an institution-specific numbering rule with a public source.
- Reproduce a Word rendering problem without including a private document.

## Before opening a pull request

```powershell
python -m pip install -e ".[dev]"
ruff check .
ruff format --check .
pytest -q
```

Keep changes narrow and add a behavior test when formatting logic changes.
Never commit real theses, official documents, personal data, or confidential
files. Build the smallest synthetic `.docx` that demonstrates the issue.

## Product boundaries

- The source document must never be overwritten.
- Ambiguous edits must remain optional.
- Layout repair must not rewrite the author's meaning.
- A preset may be called official only when its exact hierarchy has a current,
  public, authoritative source.
