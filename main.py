"""Frozen entry point.

PyInstaller runs its entry script as a plain script, so this file uses absolute
imports; the package itself keeps using relative imports.
"""

import sys

from excel_to_pdf.__main__ import main

if __name__ == "__main__":
    sys.exit(main())
