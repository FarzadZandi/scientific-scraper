"""Cache folders: 'auto' lives outside OneDrive and an old in-folder cache is moved there once."""
import os, sys, tempfile, shutil
from pathlib import Path
HERE = Path(__file__).resolve().parent
tmp = Path(tempfile.mkdtemp())
home = tmp / "home"
home.mkdir()
os.environ["HOME"] = str(home)          # Path.home() on Linux and macOS
os.environ["USERPROFILE"] = str(home)   # Path.home() on Windows
sys.path.insert(0, str(HERE.parent / "Positions websites"))
sys.path.insert(0, str(HERE.parent / "Professors"))
from position_scraper.http import resolve_cache_dir as r1
from professor_finder.config import resolve_cache_dir as r2
for r, tool in ((r1, "positions"), (r2, "professors")):
    base = tmp / f"tool_{tool}"
    (base / "cache" / "http").mkdir(parents=True)
    (base / "cache" / "http" / "x.json").write_text("{}")
    p, note = r("cache", base, tool)
    assert p == base / "cache" and not note
    p, note = r("auto", base, tool)
    assert p == home / ".scientific_scraper" / "cache" / tool, p
    assert (p / "http" / "x.json").exists() and not (base / "cache").exists() and "Moved" in note, note
    (base / "cache").mkdir()            # an old folder appears again: the new one wins, nothing moves
    p2, note2 = r("auto", base, tool)
    assert p2 == p and not note2 and (base / "cache").exists()
    p3, _ = r(str(tmp / "abs"), base, tool)
    assert p3 == tmp / "abs"
shutil.rmtree(tmp, ignore_errors=True)
print("cache dir ok")
