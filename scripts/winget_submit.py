"""Read-only gates for WinGet Create. No publication credential is needed here."""
import argparse
import hashlib
import json
import os
import re
import subprocess
import tempfile
import time
from datetime import date
from pathlib import Path
from urllib.parse import urlencode
from urllib.request import urlopen

if __package__:
    from . import winget
else:
    import winget

require = winget.release.require
REPO = "mikhalchankasm/office-live-mcp"
UPSTREAM = "microsoft/winget-pkgs"
PACKAGE_PATH = "manifests/m/mikhalchankasm/OfficeLiveMCP"


def api(endpoint):
    return json.loads(subprocess.check_output(["gh", "api", endpoint], timeout=60))


def release_info(run_id):
    require(re.fullmatch("[1-9][0-9]*", run_id), "expected the numeric CI run ID")
    # The dispatch step may still be finishing as the new workflow starts.
    for _ in range(12):
        run = api(f"repos/{REPO}/actions/runs/{run_id}")
        require(run["event"] == "push" and run["path"] == ".github/workflows/checks.yml"
                and run["head_repository"]["full_name"] == REPO, "not an official CI push")
        if run["status"] == "completed":
            break
        time.sleep(5)
    require(run["status"] == "completed" and run["conclusion"] == "success", "CI has not succeeded")
    tag = run["head_branch"]
    require(tag.startswith("v"), "expected a version tag")
    winget.release.version(tag[1:])
    commit = api(f"repos/{REPO}/commits/{tag}")
    require(commit["sha"] == run["head_sha"], "tag moved since CI")
    release = api(f"repos/{REPO}/releases/tags/{tag}")
    require(release["tag_name"] == tag and not release["draft"] and not release["prerelease"]
            and release["published_at"], "not a published stable release")
    name = f"office-live-mcp-{tag[1:]}-setup.exe"
    assets = [a for a in release["assets"] if a["name"] == name]
    url = f"https://github.com/{REPO}/releases/download/{tag}/{name}"
    require(len(assets) == 1 and assets[0]["state"] == "uploaded" and assets[0]["browser_download_url"] == url,
            "unexpected release assets")
    digest = hashlib.sha256()
    with urlopen(url, timeout=90) as response:
        for block in iter(lambda: response.read(1024 * 1024), b""):
            digest.update(block)
    require(assets[0]["digest"] == "sha256:" + digest.hexdigest(), "release digest mismatch")
    return tag[1:], digest.hexdigest().upper()


def verify(directory, version, digest):
    # Reject extra files and edits outside the version, UTC build date and verified digest.
    installer = directory / (winget.PACKAGE + ".installer.yaml")
    match = re.search(r"(?m)^ReleaseDate: (\d{4}-\d{2}-\d{2})$", installer.read_text(encoding="utf8"))
    require(match, "missing release date")
    expected = dict(winget.manifests(version, date.fromisoformat(match[1]), digest))
    require({p.name for p in directory.iterdir()} == expected.keys(), "unexpected manifest files")
    for name, text in expected.items():
        require((directory / name).read_text(encoding="utf8") == text, f"manifest mismatch: {name}")


def duplicate(version):
    # A failed API request or missing package must not look like an empty result.
    versions = api(f"repos/{UPSTREAM}/contents/{PACKAGE_PATH}")
    require(isinstance(versions, list) and 0 < len(versions) < 1000, "incomplete package listing")
    if any(item["name"] == version for item in versions):
        return "already published"
    query = urlencode({"q": f'repo:{UPSTREAM} is:pr is:open in:title "{winget.PACKAGE}"', "per_page": 100})
    result = api(f"search/issues?{query}")
    require(not result["incomplete_results"] and result["total_count"] == len(result["items"]), "incomplete PR search")
    for item in result["items"]:
        if re.search(rf"(?<![\d.]){re.escape(version)}(?![\d.])", item["title"]):
            return f"already proposed in {UPSTREAM}#{int(item['number'])}"
    return ""


def check(run_id, output):
    version, digest = release_info(run_id)
    print(f"Verified {winget.PACKAGE} {version} SHA256 {digest}")
    with tempfile.TemporaryDirectory() as temp:
        subprocess.run(["gh", "run", "download", run_id, "--repo", REPO, "--name", "winget-manifests",
                        "--dir", temp], check=True, timeout=120)
        source = Path(temp) / PACKAGE_PATH / version
        verify(source, version, digest)
        output.mkdir()
        for path in source.iterdir():
            (output / path.name).write_bytes(path.read_bytes())
    reason = duplicate(version)
    status = f"{winget.PACKAGE} {version}: {reason or 'ready for submission'}"
    print(status)
    if os.environ.get("GITHUB_STEP_SUMMARY"):
        with open(os.environ["GITHUB_STEP_SUMMARY"], "a", encoding="utf8") as stream:
            print(status, file=stream)
    return not reason


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("run_id")
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    if check(args.run_id, args.output) and os.environ.get("GITHUB_OUTPUT"):
        with open(os.environ["GITHUB_OUTPUT"], "a", encoding="utf8") as stream:
            print("ready=true", file=stream)
