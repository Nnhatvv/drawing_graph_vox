# Drawing Graph VOX — Development and Release Policy

Effective from application version `v1.13.0`.

## 1. Commits

Use Conventional Commits for ordinary development commits:
- `feat(scope): description` — new functionality.
- `fix(scope): description` — bug fixes.
- `refactor:`, `perf:`, `docs:`, `style:`, `test:`, `ci:`, `chore:` as appropriate.
- Use `BREAKING CHANGE:` or the Conventional Commits `!` marker for incompatible changes.

Do not assign a new application version to every development commit.
Preserve existing Git history; do not rewrite old commit messages or force-push main.

## 2. Semantic Versioning

Use `MAJOR.MINOR.PATCH` and a lowercase `v` prefix for Git tags.

- PATCH: backward-compatible bug fixes (e.g. v1.13.1).
- MINOR: backward-compatible new functionality (e.g. v1.14.0).
- MAJOR: backward-incompatible changes (e.g. v2.0.0).

Documentation, tests and CI-only changes do not automatically require an application version bump.
Determine the version from the complete set of changes since the previous release.

## 3. Official releases

For each official release:
1. Review and test the changes; disclose any unverified behavior.
2. Synchronize the application version in README and the web UI.
3. Use a versioned release merge commit title, e.g. `v1.13.1 - Fix SPEC plotting`.
4. Create the corresponding Git tag on the released main commit.
5. Publish a GitHub Release with a changelog.
6. Verify deployment and report its status.

Do not move or reuse published release tags. Preserve the existing application version when making documentation-only changes.

## 4. Hugging Face deployment

GitHub is the source of truth. The target Space is `duongduong12/drawing_graph_vox`.

The agreed target policy is automatic deployment of official SemVer Git tags, rather than every push to main. Deploy the exact tagged commit. Use GitHub Actions and the repository secret `HF_TOKEN`. Never commit credentials or expose them in logs. Avoid force-pushing the Space; investigate divergent history before deployment.

## 5. Implementation status at policy adoption

- Application version: v1.13.0 (documented in README and release merge commit).
- Existing GitHub Actions workflow: deploys on main pushes and manual dispatch.
- Tag-triggered deployment, Git tag / GitHub Release for v1.13.0, and web UI version display are agreed but not yet implemented or verified.

This document records the agreed policy; it does not itself implement those pending changes.
