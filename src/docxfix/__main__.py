"""Allow ``python -m docxfix`` to open the local interface."""

from docxfix.cli import main

if __name__ == "__main__":
    raise SystemExit(main())
