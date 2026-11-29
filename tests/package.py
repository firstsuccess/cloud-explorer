
"""Build and verify a deployment archive from an explicit allowlist."""
import re
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

ROOT = Path(__file__).resolve().parents[1]
FILES = (
    "index.html", "sign-in.html", "sign-in.js", "app.js", "graph.js", "auth.js", "auth.html", "auth-return.js", "i18n.js", "config.js",
    "style.css", "counter.js", "vendor/msal-browser.min.js", "vendor/MSAL-LICENSE",
)
TARGET = ROOT / "Monja-Cloud-Explorer-1.0.10.zip"

if not re.search(r"\bclientId:\s*''", (ROOT / "config.js").read_text(encoding="utf-8")):
    raise SystemExit("Package a clean config.js with an empty clientId.")

with ZipFile(TARGET, "w", compression=ZIP_DEFLATED) as archive:
    for name in FILES:
        archive.write(ROOT / name, name)
with ZipFile(TARGET) as archive:
    if set(archive.namelist()) != set(FILES) or archive.testzip() is not None:
        raise SystemExit("Archive verification failed.")
print(f"{TARGET.name} verified ({len(FILES)} files, {TARGET.stat().st_size:,} bytes)")

