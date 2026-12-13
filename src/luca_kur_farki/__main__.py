"""Modül olarak çalıştırma giriş noktası: python -m luca_kur_farki."""

from __future__ import annotations

import sys

from luca_kur_farki.cli import main

if __name__ == "__main__":
    sys.exit(main())
