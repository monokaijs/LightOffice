"""Package the static editors and their WorkOS update manifest."""
import argparse
import hashlib
import json
from pathlib import Path
import re
import zipfile


root = Path(__file__).resolve().parents[1]
parser = argparse.ArgumentParser(description=__doc__)
parser.add_argument("--version", default=json.loads((root / "package.json").read_text())["version"])
version = parser.parse_args().version.removeprefix("v")
if not re.fullmatch(r"(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)", version):
    parser.error("Use a three-part release version such as 1.0.0.")

site = root / "dist"
apps = {ext: f"{app}/workos.html" for ext, app in (("docx", "docs"), ("xlsx", "sheets"), ("pptx", "slides"))}
previews = {ext: entry.replace("workos.html", "preview.html") for ext, entry in apps.items()}
for entry in (*apps.values(), *previews.values()):
    if not (site / entry).is_file():
        parser.error(f"Build the site first. Missing {entry}")

release = root / "release"
release.mkdir(exist_ok=True)
archive = release / "LightOffice-v1.zip"
manifest = {"version": version, "bridge": 1, "apps": apps, "previews": previews}
def encode(value):
    return (json.dumps(value, indent=2) + "\n").encode()

with zipfile.ZipFile(archive, "w") as pack:
    def add(path, data):
        info = zipfile.ZipInfo("site/" + path, (2026, 1, 1, 0, 0, 0))
        pack.writestr(info, data, compress_type=zipfile.ZIP_DEFLATED)
    add("lightoffice.json", encode(manifest))
    for path in sorted(site.rglob("*")):
        if path.is_file():
            add(path.relative_to(site).as_posix(), path.read_bytes())

manifest["archive"] = {"name": archive.name, "size": archive.stat().st_size,
                       "sha256": hashlib.sha256(archive.read_bytes()).hexdigest()}
(release / "lightoffice.json").write_bytes(encode(manifest))
print(f"Built {archive} and lightoffice.json for v{version}")
