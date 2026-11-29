"""Run every test script with the current Python and report. Offline: all web traffic is faked.
The summary is also written to tests/last_run.txt."""
import subprocess, sys
from datetime import datetime
from pathlib import Path
HERE = Path(__file__).resolve().parent
failed, lines = [], [f"Test run {datetime.now():%Y-%m-%d %H:%M}, Python {sys.version.split()[0]}"]
for path in sorted(HERE.glob("test_*.py")):
    t = path.name
    r = subprocess.run([sys.executable, "-X", "utf8", str(path)], capture_output=True, text=True, encoding="utf-8",
                       errors="replace")
    out = (r.stdout + r.stderr).strip()
    lines.append(f"=== {t}: {'ok' if r.returncode == 0 else 'FAILED'}")
    lines.extend(out.splitlines()[-2:] if r.returncode == 0 else out.splitlines()[-40:])
    if r.returncode != 0:
        failed.append(t)
lines.append("ALL TESTS PASSED" if not failed else f"FAILED: {', '.join(failed)}")
text = "\n".join(lines)
sys.stdout.reconfigure(errors="backslashreplace")
print(text)
(HERE / "last_run.txt").write_text(text + "\n", encoding="utf-8")
sys.exit(1 if failed else 0)
