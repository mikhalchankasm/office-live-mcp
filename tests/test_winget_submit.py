"""Exercise the publication gates without GitHub writes, token access or running setup."""
import hashlib
import io
import json
import sys
from datetime import date
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock
from urllib.error import HTTPError

import pytest

from scripts import winget, winget_submit as submit

ROOT = Path(__file__).resolve().parents[1]
STOP = winget.release.Stop


@pytest.fixture
def published(monkeypatch):
    data = b"published setup"
    digest = hashlib.sha256(data).hexdigest()
    name = "office-live-mcp-1.2.3-setup.exe"
    run = {"status": "completed", "conclusion": "success", "path": ".github/workflows/checks.yml",
           "event": "push", "head_repository": {"full_name": submit.REPO}, "head_sha": "abc", "head_branch": "v1.2.3"}
    asset = {"name": name, "state": "uploaded", "digest": "sha256:" + digest,
             "browser_download_url": f"https://github.com/{submit.REPO}/releases/download/v1.2.3/{name}"}
    release = {"tag_name": "v1.2.3", "draft": False, "prerelease": False, "published_at": "2027-01-01", "assets": [asset]}
    versions = [{"name": "1.2.2"}]
    search = {"incomplete_results": False, "total_count": 0, "items": []}

    def fake_api(path):
        if path.startswith("search/issues?"):
            return search
        return {f"repos/{submit.REPO}/actions/runs/42": run, f"repos/{submit.REPO}/commits/v1.2.3": {"sha": "abc"},
                f"repos/{submit.REPO}/releases/tags/v1.2.3": release, f"repos/{submit.UPSTREAM}/contents/{submit.PACKAGE_PATH}": versions}[path]

    def download(args, **kwargs):
        assert args[:-1] == ["gh", "run", "download", "42", "--repo", submit.REPO, "--name", "winget-manifests", "--dir"]
        target = Path(args[-1]) / submit.PACKAGE_PATH / "1.2.3"
        target.mkdir(parents=True)
        for filename, text in winget.manifests("1.2.3", date(2027, 1, 1), digest.upper()):
            (target / filename).write_text(text, encoding="utf8")

    monkeypatch.delenv("GITHUB_STEP_SUMMARY", raising=False)
    monkeypatch.setattr(submit, "api", fake_api)
    monkeypatch.setattr(submit, "urlopen", lambda *args, **kwargs: io.BytesIO(data))
    monkeypatch.setattr(submit.subprocess, "run", download)
    return run, release, asset, versions, search


def test_new_release_then_community_pr_then_published(published, tmp_path):
    _, _, _, versions, search = published
    search.update(total_count=1, items=[{"number": 7, "title": "mikhalchankasm.OfficeLiveMCP version 1.2.30"}])
    assert submit.check("42", tmp_path / "new")
    assert len(list((tmp_path / "new").glob("*.yaml"))) == 4
    search["items"][0]["title"] = "New version: mikhalchankasm.OfficeLiveMCP version 1.2.3"
    assert not submit.check("42", tmp_path / "duplicate")
    search["incomplete_results"] = True
    with pytest.raises(STOP, match="incomplete PR"):
        submit.check("42", tmp_path / "incomplete")
    versions.append({"name": "1.2.3"})
    assert not submit.check("42", tmp_path / "published")


@pytest.mark.parametrize("obj,key,value", [
    (0, "event", "pull_request"), (0, "head_repository", {"full_name": "other/repo"}),
    (0, "head_branch", "main"), (0, "head_branch", "v1.2.3-rc"), (0, "head_sha", "wrong"),
    (0, "conclusion", "failure"), (1, "draft", True), (1, "prerelease", True),
    (2, "browser_download_url", "https://example.invalid/setup.exe"), (2, "digest", "sha256:incorrect"),
])
def test_untrusted_source(published, obj, key, value):
    published[obj][key] = value
    with pytest.raises(STOP):
        submit.release_info("42")


def test_block_modified_or_extra_files(published, tmp_path):
    target = tmp_path / "manifests"
    assert submit.check("42", target)
    digest = published[2]["digest"].split(":")[1].upper()
    (target / f"{winget.PACKAGE}.installer.yaml").write_text("ReleaseDate: 2027-01-01\n")
    with pytest.raises(STOP, match="manifest mismatch"):
        submit.verify(target, "1.2.3", digest)
    (target / "extra.yaml").touch()
    with pytest.raises(STOP, match="unexpected manifest"):
        submit.verify(target, "1.2.3", digest)


def test_workflow_boundaries():
    ci = (ROOT / ".github/workflows/checks.yml").read_text(encoding="utf8")
    dispatch = ci.split("\n  winget-submit:", 1)[1]
    assert "needs: package" in dispatch and "github.event_name == 'push'" in dispatch
    assert "refs/tags/v" in dispatch and "gh workflow run winget-submit.yml" in dispatch
    assert '--ref main -f run_id="$GITHUB_RUN_ID" -f dry_run=false' in dispatch
    workflow = (ROOT / ".github/workflows/winget-submit.yml").read_text(encoding="utf8")
    before, submit_step = workflow.split("      - name: Submit the verified directory once")
    assert "github.ref == 'refs/heads/main'" in before and "default: true" in before
    assert "WINGET_CREATE_GITHUB_TOKEN" not in ci + before
    assert "steps.gate.outputs.ready == 'true' && github.event.inputs.dry_run == 'false'" in submit_step
    assert "secrets.WINGET_CREATE_GITHUB_TOKEN" in submit_step and "--token" not in workflow
    assert submit_step.count(" submit ") == 1 and "--no-open" in submit_step


def test_temporary_outage_does_not_skip_schema_checks(tmp_path, monkeypatch):
    for kind in ("locale", "installer", "defaultLocale", "version"):
        (tmp_path / f"{kind}.yaml").write_text(json.dumps({"ManifestType": kind}))
    monkeypatch.setitem(sys.modules, "yaml", SimpleNamespace(safe_load=json.loads))
    validate = Mock()
    monkeypatch.setitem(sys.modules, "jsonschema", SimpleNamespace(validate=validate))
    error = HTTPError("url", 503, "busy", None, None)
    fetch = Mock(side_effect=[error] + [io.BytesIO(b"{}") for _ in range(8)])
    monkeypatch.setattr(winget, "urlopen", fetch)
    monkeypatch.setattr(winget.time, "sleep", Mock())
    winget.validate_schemas(tmp_path)
    assert fetch.call_count == 5 and validate.call_count == 4

    def reject(data, schema):
        if data["ManifestType"] == "installer":
            raise ValueError("bad installer")

    validate.side_effect = reject
    with pytest.raises(ValueError, match="bad installer"):
        winget.validate_schemas(tmp_path)


@pytest.mark.parametrize("code,count", [(404, 1), (503, 3)])
def test_permanent_failure_is_closed(monkeypatch, code, count):
    fetch = Mock(side_effect=HTTPError("url", code, "failed", None, None))
    monkeypatch.setattr(winget, "urlopen", fetch)
    monkeypatch.setattr(winget.time, "sleep", Mock())
    with pytest.raises(HTTPError):
        winget.load_schema("installer")
    assert fetch.call_count == count
