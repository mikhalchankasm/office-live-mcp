"""Prepare the WinGet manifests. Never run setup."""
import argparse
import hashlib
import json
import subprocess
import tempfile
import time
from datetime import datetime, timezone
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.request import urlopen

if __package__:
    from . import release
else:
    import release

PACKAGE = "mikhalchankasm.OfficeLiveMCP"
TEMPLATES = Path(__file__).resolve().parents[1] / "packaging/winget"
SCHEMAS = ("https://raw.githubusercontent.com/microsoft/winget-cli/"
           "3cd30920bb9b603bf350f92ec8578a9be9d68543/schemas/JSON/manifests/v1.28.0")


def load_schema(kind):
    for attempt in range(3):
        try:
            with urlopen(f"{SCHEMAS}/manifest.{kind}.1.28.0.json", timeout=30) as response:
                return json.load(response)
        except (URLError, TimeoutError, ConnectionError) as exc:
            if attempt == 2 or (isinstance(exc, HTTPError) and exc.code not in (408, 429, 500, 502, 503, 504)):
                raise
            time.sleep(2 ** attempt)


def validate_schemas(directory):
    # Windows runners may not have App Installer. No schema dependencies in the server.
    import jsonschema
    import yaml

    for path in directory.glob("*.yaml"):
        data = yaml.safe_load(path.read_text(encoding="utf8"))
        kind = data["ManifestType"]
        release.require(kind in {"version", "installer", "defaultLocale", "locale"}, "unexpected schema")
        schema = load_schema(kind)
        # PyYAML decodes ReleaseDate as datetime.date.
        jsonschema.validate(json.loads(json.dumps(data, default=str)), schema)


def manifests(target, day, digest):
    for suffix in ("", ".installer", ".locale.en-US", ".locale.ru-RU"):
        filename = PACKAGE + suffix + ".yaml"
        template = (TEMPLATES / (filename + ".in")).read_text(encoding="utf8")
        yield filename, template.replace("PACKAGE_VERSION", target).replace("RELEASE_DATE", day.isoformat()).replace("SETUP_SHA256", digest)


def prepare(setup, output, day, validate, tag=None):
    name = setup.name
    target = name.removeprefix("office-live-mcp-").removesuffix("-setup.exe")
    expected = (*release.version(target), 0)
    release.require(name == f"office-live-mcp-{target}-setup.exe", "unexpected installer name")
    release.require(not tag or tag == "v" + target, "tag/version mismatch")
    release.require(release.file_version(setup) == expected, "setup VersionInfo mismatch")
    digest = hashlib.sha256(setup.read_bytes()).hexdigest().upper()
    parent = output / "manifests/m/mikhalchankasm/OfficeLiveMCP"
    destination = parent / target
    release.require(not destination.exists(), f"already exists: {destination}")
    parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=parent) as tmp:
        folder = Path(tmp) / target
        folder.mkdir()
        for filename, manifest in manifests(target, day, digest):
            (folder / filename).write_text(manifest, encoding="utf8", newline="\n")
        validate(folder)
        folder.rename(destination)
    print(f"{destination}  SHA256 {digest}")
    return destination


def native(directory):
    subprocess.run(["winget", "validate", "--manifest", str(directory)], check=True)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("setup", type=Path)
    parser.add_argument("--output", type=Path, default=Path("artifacts/winget"))
    parser.add_argument("--schemas", action="store_true", help="CI: validate against pinned Microsoft schemas instead of local winget")
    parser.add_argument("--tag")
    parser.add_argument("--date", type=datetime.fromisoformat, default=datetime.now(timezone.utc))
    args = parser.parse_args()
    prepare(args.setup, args.output, args.date.date(), validate_schemas if args.schemas else native, args.tag)
