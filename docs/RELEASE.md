# Release gate

A release is a squash-merged `chore(release): X.Y.Z` PR plus the tag `vX.Y.Z` on it; CI (`checks.yml`, tag build)
builds setup.exe and the zip and creates the GitHub release with generated notes. `scripts/release.py` runs the
steps below: it prints the plan by default, `--execute` runs it and stops at the first failure, `--from-step N`
resumes; every step writes its log under `artifacts/release/<tag>/` (git-ignored).

Use `python scripts/release.py X.Y.Z --summary "One-line summary"` to plan; add `--execute` to run and
`--verify-assets` to download assets, record SHA256 and read VersionInfo without launching executables.
Resume with the same options and `--from-step N`: completed steps must match the current branch, PR and SHAs.
An incomplete mutating step requires manual reconciliation of its log and evidence before continuing.

## 0. Preconditions

- `git fetch`: the version is not taken — another computer may have released meanwhile.
- `main` CI is green; every PR in the batch merged; `## Unreleased` in `CHANGELOG.md` lists them.
- Open Issues labelled for this release are closed or moved.

## 1. Release candidate (L2 + L3)

- `python packaging/build.py` on the candidate SHA; packaged tests green.
- Full live suite in the owner's window (`scripts/live_run.py` once #25 lands); targeted probes of the batch included.
  Any failure: fix in a PR, new candidate, rerun only the affected tests plus the smoke set. A failure that also
  happens on the previous release's code (A/B run from `git archive`) is environment: record it in an Issue, it does
  not block the release.

## 2. Tech-debt sweep

- Review the batch's changed areas; `ruff`, skipped/xfail tests, files over 60 KB, TODOs added in the batch.
- Each finding: fixed in the batch, or a `tech-debt` Issue.

## 3. Version PR

Performed by `scripts/release.py`.

- Branch `rel-X.Y.Z`: version in `pyproject.toml` and `office_live/__init__.py`; `## Unreleased` → `## X.Y.Z — date`
  with a one-line summary; tool count in README/DETAILS if it changed.
- PR `chore(release): X.Y.Z`, green CI, squash merge.

## 4. Tag and publish

Performed by `scripts/release.py`.

- `git tag -a vX.Y.Z <merge SHA> -m "Office Live MCP X.Y.Z"`, push the tag; wait for the tag CI run.
- The release has `office-live-mcp-X.Y.Z-setup.exe` and `office-live-mcp-X.Y.Z-win64.zip`; their VersionInfo is X.Y.Z.

## 5. After the release

- Owner: installs or updates and accepts it live — the only owner step.
- Check the separate Submit to WinGet run for a PR or a duplicate. Microsoft reviews and publishes the catalog entry.
- Delete merged branches, prune worktrees, archive executor reports in `docs/dev/`.

### WinGet

The official tag CI uploads `winget-manifests` and publishes the release. A separate job
dispatches [Submit to WinGet](../.github/workflows/winget-submit.yml) on `main` using the numeric tag CI run ID.
An explicit dispatch works even though the release is created with `GITHUB_TOKEN`.
The release script waits for dispatch. Check both runs and track Microsoft review separately.

The submission workflow verifies the successful CI push, tag commit, stable release, setup URL,
downloaded SHA-256 against GitHub and all four files against the templates. The tag build has
already checked VersionInfo and Microsoft's pinned 1.28.0 schemas. A published version or an open
PR with the package and version in its title skips submission. Review the upstream PR if another
publisher won the race. WinGet Create validates the manifests and opens the PR through the token
owner's fork. Only the submission step receives the credential.

#### One-time owner setup

1. [Create a classic PAT](https://github.com/settings/tokens/new) with only `public_repo`.
   This scope covers public repositories accessible to the account. Choose an expiry and rotate
   before it lapses. See [Microsoft's token instructions](https://github.com/microsoft/winget-create/blob/main/doc/token.md).
2. Add `WINGET_CREATE_GITHUB_TOKEN` to [Actions repository secrets](https://github.com/mikhalchankasm/office-live-mcp/settings/secrets/actions/new).
   Never pass the token as a workflow input or command-line argument.
3. In Actions → Submit to WinGet → Run workflow, select `main` and the **tag CI run ID**.
   Leave verification only enabled for a rehearsal. Run `52131191556` for v0.7.0 should
   report `already published` while its artifact is retained. Dry runs do not test token permissions.

#### Recovery

If the secret is missing or expired, replace it and rerun only the submission workflow.
First check for an existing upstream PR. Use the original tag CI ID and turn off verification-only
mode for a real retry. No rebuild or new release is needed. If the artifact has expired, templates
have changed, or any checks fail, stop and reconcile the evidence before any submission.

To regenerate locally from the published binary, run
`python scripts/winget.py dist/office-live-mcp-X.Y.Z-setup.exe --tag vX.Y.Z --date YYYY-MM-DD`
with the release date. This runs native validation and writes under `artifacts/winget/manifests/`.
Use a fresh `--output DIR` for a second run. Existing versions are never overwritten.
