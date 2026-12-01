"""Windows interface for Scientific Scraper."""
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
for _folder in ("Positions websites", "Professors"):
    if str(ROOT / _folder) not in sys.path:
        sys.path.insert(0, str(ROOT / _folder))
