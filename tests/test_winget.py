import hashlib
from datetime import date

import pytest

from scripts import winget


def test_update(tmp_path, monkeypatch):
    setup = tmp_path / "office-live-mcp-1.2.3-setup.exe"
    setup.write_bytes(b"published")
    monkeypatch.setattr(winget.release, "file_version", lambda _: (1, 2, 3, 0))
    args = setup, tmp_path, date(2026, 1, 2)
    calls = []
    with pytest.raises(winget.release.Stop, match="tag"):
        winget.prepare(*args, calls.append, "v1.2.4")

    def reject(folder):
        raise ValueError("invalid")

    with pytest.raises(ValueError, match="invalid"):
        winget.prepare(*args, reject)
    assert not list(tmp_path.rglob("*.yaml"))
    result = winget.prepare(*args, calls.append, "v1.2.3")
    assert len(calls) == 1
    assert result == tmp_path / "manifests/m/mikhalchankasm/OfficeLiveMCP/1.2.3"
    files = list(result.glob("*.yaml"))
    assert len(files) == 4
    for path in files:
        text = path.read_text(encoding="utf8")
        assert "ManifestVersion: 1.28.0" in text and "PackageVersion: 1.2.3" in text
        assert "PackageIdentifier: mikhalchankasm.OfficeLiveMCP" in text
    installer = (result / (winget.PACKAGE + ".installer.yaml")).read_text(encoding="utf8")
    assert "InstallerSha256: " + hashlib.sha256(b"published").hexdigest().upper() in installer
    assert "/releases/download/v1.2.3/" + setup.name in installer and "ReleaseDate: 2026-01-02" in installer
    with pytest.raises(winget.release.Stop, match="exists"):
        winget.prepare(*args, calls.append)
    monkeypatch.setattr(winget.release, "file_version", lambda _: (1, 2, 4, 0))
    with pytest.raises(winget.release.Stop, match="VersionInfo"):
        winget.prepare(*args, calls.append)
