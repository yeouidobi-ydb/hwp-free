"""Convert Hancom documents and read Word-rendered AI packs."""
import sys

sys.dont_write_bytecode = True
from hwp_docx_ai.cli import main

if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    raise SystemExit(main())
