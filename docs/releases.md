# Releasing ShowDocx

A release is a tag. Everything else, from the checks to the draft GitHub release, runs from `.github/workflows/release.yml`.

## Checklist

1. **Pick the version.** Bump `version` in `package.json` (and `package-lock.json`, for example with `npm version <x.y.z> --no-git-tag-version`). Follow semantic versioning.
2. **Write the CHANGELOG.** In `CHANGELOG.md`, rename `## [Unreleased]` to `## [x.y.z] - YYYY-MM-DD`, add a fresh empty `## [Unreleased]` above it, and update the link definitions at the end of the file (`[Unreleased]` compares against the new tag, and the new version gets a compare link against the previous one).
3. **Verify locally.**
   - `npm run verify:changelog` checks that the heading and the link exist.
   - `npm run verify:notices` checks `THIRD-PARTY-NOTICES.md` (run `npm run generate:notices` if it is stale).
   - `npm run package` runs the whole verification suite and produces the VSIX. Delete the VSIX afterwards; it is not committed.
4. **Commit and merge** to `main`, then tag the merge commit:

   ```bash
   git tag vx.y.z
   git push origin vx.y.z
   ```

5. **Watch the workflow.** It checks that the tag is `v<version>` and that the CHANGELOG documents it, runs CI on Linux, Windows and macOS (including VS Code 1.85.0 and Restricted Mode), builds the VSIX, attests its build provenance, and creates a **draft** GitHub release whose body is the CHANGELOG section.
6. **Publish the draft** on GitHub after reading it through.

## Stores

The workflow publishes to a store only when that store's token is configured as a repository secret. Without a secret the step is skipped, and the draft release is still created.

| Secret      | Publishes to                         | Tool                  |
| ----------- | ------------------------------------ | --------------------- |
| `VSCE_PAT`  | Visual Studio Marketplace            | `vsce publish`        |
| `OVSX_PAT`  | Open VSX (VSCodium, Gitpod, Theia)   | `ovsx publish`        |

Until the secrets exist, publish by hand from the verified VSIX attached to the draft release: `npx vsce publish --packagePath show-docx-x.y.z.vsix`. Publishing is irreversible for a given version number, so only add the secrets once the checklist above feels routine.

Both stores are given exactly the VSIX that the provenance attestation covers. Verify a download with `gh attestation verify show-docx-x.y.z.vsix --repo showdocx/show-docx` or against the attached `.sha256`.

## Pre-releases

Push the tag `vx.y.z-pre` for a pre-release (the `-pre` suffix only selects the channel; `package.json` keeps `x.y.z`, because the Marketplace rejects semver pre-release versions). The VSIX is then packaged and published with `--pre-release`, and the GitHub release is marked as a pre-release. Follow the [Marketplace recommendation](https://code.visualstudio.com/api/working-with-extensions/publishing-extension#prerelease-extensions) and use a different `x.y.z` for pre-releases than for stable releases (for instance an odd minor version for pre-releases), because both channels share one version space. Users opt in from the extension's page with **Switch to Pre-Release Version**.

## Dependency overrides

`package.json` pins two transitive dependencies through `overrides`. Revisit them whenever the parent dependency is updated.

- **`diff` 8.0.3** and **`serialize-javascript` 7.0.5** replace older major versions that `mocha` asks for and that carry known advisories (a major jump, so retest `npm run test:unit` after changing them). Both are development-only. Remove an override when `mocha` ships with a fixed version of its own, and check that `npm ls <name>` still resolves to a single copy.
- **`@xmldom/xmldom` is bundled twice** on purpose: ShowDocx uses 0.9.x directly, while `mammoth` requires 0.8.x. Forcing `mammoth` onto 0.9 was tried and breaks it (`parseFromString` rejects the missing MIME type in 0.9), so the duplication (about 100 KB in `dist/extension.js`) stays until `mammoth` supports 0.9.
- **`dompurify`** is a runtime dependency with a floor of `^3.4.17`, the release with the security fixes ShowDocx relies on for sanitizing exported HTML.
