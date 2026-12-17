# CI/CD Pipeline

Numbered workflows share the ezplog conventions. `03` is a directly dispatched
workflow, not a reusable workflow: it is the only OIDC upload implementation.

```text
00-install-deps  <- dependency cache primer
01-ci            <- lint / types / security / OS x Python tests
02-tag-sync      <- CI -> tag decision -> dispatch 03 (separate run)
03-publish       <- validate/build -> optional upload -> call 04
04-docs          <- versioned / unreleased / preview docs
```

## Modes

| Mode | 02 | 03 | 04 |
| --- | --- | --- | --- |
| create | CI, create immutable version tag, dispatch 03 on that tag | Verify tag/commit, quality gate, build, OIDC upload | Version + latest, only after successful upload |
| skip | Version tag exists; call 04 directly | Not dispatched | Unreleased snapshot |
| preview | Off-main dispatch; CI, no tag, dispatch 03 on source ref | Quality gate and build; no upload | Build only, no push |

`03` also supports direct manual dispatch with `create` or `preview` (default).
The optional `version` and `expected_sha` inputs let `02` assert that the run
uses the version and commit it validated. If the source branch moves before
GitHub creates a preview run, validation fails instead of building other code.
Every dispatch runs `poe check-ci`, including automated dispatches: an input
claiming CI already passed cannot bypass the gate.

## Separate workflow runs

A tag pushed by `GITHUB_TOKEN` does not trigger a tag-push workflow.
`workflow_dispatch` is an exception to that loop protection: `02` uses its
built-in, temporary `GITHUB_TOKEN` with job-scoped `actions: write` to dispatch
`03`. No PAT or repository token secret is needed.

Dispatch is asynchronous. A green `02` on create/preview means CI passed and
GitHub accepted the dispatch, not that publication succeeded. Inspect **03 ·
Publish** on the dispatched ref for build, upload and downstream docs results.
`02` does not wait or deploy release/preview docs; `03` owns that ordering.

## Recovery and immutable tags

Version `pyproject.toml` is unchanged by CI. `vX.Y.Z` is created once and never
moved; only the floating `vX-latest` alias moves on release.
A rerun of `02` after tag creation takes the `skip` path even if upload failed.
Recover by running **03 · Publish** from **tag `vX.Y.Z`**, with `tag_action=create`.
The workflow rejects release mode from a branch, a version mismatch or a
commit different from the tag's commit. `skip-existing` supports partial-upload
recovery. Release docs run only after successful upload; rerunning recovery
also retries docs if publication had already completed.

GitHub executes the workflow definition stored at the selected ref. Old tags
retain their old pipeline; this architecture applies to tags containing this
change. Never move an old release tag to retrofit its workflow.

## Trusted Publishing and attestations

The sole publisher for new releases and recovery is:

| Owner | Repository | Workflow | Environment |
| --- | --- | --- | --- |
| neuraaak | ezxl | `03-publish.yml` | `pypi` |

Keep this publisher registered in PyPI. The publisher for `02-tag-sync.yml`
is unused by the new pipeline; retain it if recovery of older releases still
requires the older workflow. This change does not edit registry settings.
The GitHub `pypi` environment must allow version tags (and its reviewer rules
still apply). `id-token: write` is confined to the upload job, which explicitly
enables PEP 740 attestations. No `secrets: inherit` or PyPI token is needed.
Check wheel and sdist provenance on PyPI and verify downloaded files with
`pypi-attestations verify pypi <distribution-file>`. Preview does not exercise
registry acceptance, and `skip-existing` does not add attestations retroactively.

## Local checks

```sh
uv run --frozen --no-build poe check-ci
uv run --frozen --no-build poe build
uv run --frozen --no-build twine check dist/*
uv run --frozen --no-build poe docs-build
```

`check-ci` excludes live Excel tests and uses the Linux coverage policy.
Tag creation, dispatch, PyPI upload and docs deployment are remote operations.

## Supported test environments

The test matrix covers Python 3.13, 3.14 and 3.15 on Ubuntu and Windows.
Like ezplog, it installs the locked `dev` group with `--no-build` and runs
the standard Poe executor. Dependency source builds are disabled throughout
the workflows; documentation deployment reuses its environment with `--no-sync`.
Security scanning installs the same frozen lockfile on both OSes, so the
Windows audit includes `pywin32`, `pywinauto` and their platform dependencies.
The Windows test jobs retain the 85% coverage gate.


Manual recovery runs `poe check-ci` before building: the same quality checks
as `poe check`, with the non-Excel test subset and Linux coverage policy.
Windows runners are pinned to `windows-2025`, and each matrix cell uploads
its own coverage artifact, matching ezplog's conventions.


## Zensical documentation

Like ezplog, Zensical reads the existing `mkdocs.yml`. Search and section
indexes are built in; mkdocstrings renders the API. `poe docs-coverage`
generates `docs/coverage/report/`, embedded by coverage.md. The git-sourced
Zensical fork of mike is locked in the separate `deploy` group and installed
only by the docs deployment job (without `--no-build`). The cache primer
excludes that group; later mike commands use `--no-sync`. PR builds and all
create/skip/preview semantics stay the same.


The `skip` path publishes the current `main` documentation as `unreleased`.
It replaces that snapshot on every deployment; numbered releases and `latest`
are preserved. After a successful deployment it removes the legacy `dev`
version from mike, so the selector has only one unreleased entry. This cleanup
is idempotent and never runs on `preview`.
