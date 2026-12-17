# CI/CD Pipeline

Numbered reusable workflows, one responsibility each, numbered by dependency
order. The number sorts them in the file tree and documents the cascade.

```text
00-install-deps  ← primes the uv cache (keyed on uv.lock)
01-ci            ← lint ∥ type-check ∥ security → test matrix; the quality gate
                   (the matrix runs Ubuntu + Windows; security gates the
                    workflow, not the matrix)
02-tag-sync      ← orchestrator: CI gate → tag_action → build via 03 → top-level upload → 04
03-publish       ← reusable build; top-level manual recovery upload (OIDC)
04-docs          ← build always; deploy latest / dev / none by tag_action
```

## The three-state `tag_action`

`02-tag-sync` does **not** bump the version — a human writes it in
`pyproject.toml`. On each run it derives one signal, `tag_action`:

| `tag_action` | When                                        | Tag                           | Build / publish       | 04 Docs                   |
| ------------ | ------------------------------------------- | ----------------------------- | --------------------- | ------------------------- |
| `create`     | push to `main`, `vX.Y.Z` doesn't exist yet  | create `vX.Y.Z` + `vX-latest` | upload (OIDC)         | deploy `X.Y.Z` + `latest` |
| `skip`       | push to `main`, `vX.Y.Z` already exists     | none                          | **not called**        | deploy `dev` alias        |
| `preview`    | `workflow_dispatch` off a non-`main` branch | none                          | build only, no upload | build only, no push       |

`create` is **release mode**; `skip` and `preview` are **validation mode**
(nothing mutating is uploaded). `preview` exercises the whole job graph from a
branch before it ever runs for real on `main`.

## Tag immutability

- **`vX.Y.Z`** — created **once, never force-pushed**. Re-running `02` on the
  same version yields `tag_action=skip` (the gate finds the tag). This is the
  reproducibility guarantee.
- **`vX-latest`** — floating major alias, force-pushed to the latest **release**
  only (on `create`), never on every commit.

## Recovering a failed upload

If `02` created `vX.Y.Z` but its PyPI upload failed, publish again by
dispatching `03 · Publish` **from the tag**, never from a branch:

1. Actions → **03 · Publish** → **Run workflow**.
2. In **Use workflow from**, pick the tag `vX.Y.Z` (Tags tab).
3. Set `tag_action` to `create`.

On `create`, `03` checks that the commit it builds is the one `vX.Y.Z` points
to, and fails otherwise: a run dispatched from `main` after newer commits
landed would build them under the old version number. `skip-existing` makes
the replay safe if part of the release did reach PyPI. If the `pypi`
environment restricts which refs may deploy, it must allow the `v*` tags.

## Why a single orchestrator (`02`)

A tag pushed by `GITHUB_TOKEN` does **not** trigger another workflow (loop
protection). So `02-tag-sync` calls `03` and `04` directly via `uses:` rather
than relying on a `push: tags` event that would never fire.

## Gating is keyed on inputs, not `github.event_name`

In a reusable workflow the `github` context is **inherited from the caller**, so
`github.event_name` inside `03`/`04` is the caller's event (`push`), never
`workflow_call`. Publish/deploy steps therefore gate on `tag_action`. The manual upload in
`03` additionally requires its own workflow name and a dispatch event, so a
reusable call (including a manual `02` run) cannot upload twice.

## No `secrets: inherit`

The cascade passes typed `with:` inputs only and relies on **OIDC**
(`id-token: write`) for PyPI trusted publishing — there is no token to pass.

## Local equivalents

Every CI step runs a **poe task** from `[tool.poe.tasks]`, so the local
command and the CI command are the same string:

```bash
# 01-ci quality gate
uv run poe check            # format-check → lint → typecheck → imports → test
uv run poe security         # bandit + pip-audit
uv run poe test-ci          # what CI runs: deselects `excel`, coverage gate on

# 03-publish build
uv run poe build
uv run twine check dist/*

# 04-docs build
uv run poe docs-coverage
uv run poe graph
uv run mike deploy <version> latest   # add --push to deploy
```

The release workflows are intentionally not run locally: tag creation, PyPI
publication and documentation deployment are remote side effects.

## The `excel` marker

Tests marked `excel` drive a live Excel instance over COM: they need Windows and
an Excel installation, so every CI job deselects them (`poe test-ci`,
`poe docs-coverage`) and the COM/GUI modules they cover are omitted from the
coverage gate. Run them locally on Windows with `uv run poe test`.


## PyPI publisher identities and attestations

PyPA recommends keeping the OIDC upload job outside reusable workflows.
The automated upload is a top-level job in `02-tag-sync.yml`; recovery is a
top-level job in `03-publish.yml`. Both explicitly enable PEP 740 attestations,
use the `pypi` environment, and serialize uploads through `pypi-upload`.
The reusable call to `03` only builds and validates the tagged commit; its
upload job checks the caller workflow name as well as `tag_action=create`
and direct dispatch, including when `02` itself was dispatched manually.

Before merging a release, verify these two Trusted Publishers on the
[PyPI project publishing settings](https://pypi.org/manage/project/ezxl/settings/publishing/):

| Owner | Repository | Workflow | Environment | Path |
| --- | --- | --- | --- | --- |
| neuraaak | ezxl | `02-tag-sync.yml` | `pypi` | Automated release |
| neuraaak | ezxl | `03-publish.yml` | `pypi` | Manual recovery from `vX.Y.Z` |

Registry configuration cannot be inferred from repository YAML. Keep both
publishers; the workflow filename and environment must match exactly.
After the first release, check the provenance links for **both** wheel and
sdist on PyPI, then verify each downloaded distribution with
`pypi-attestations verify pypi <distribution-file>`. A preview does not obtain
PyPI upload credentials or prove registry acceptance. Existing files skipped
by `skip-existing` do not acquire missing attestations retroactively.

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
