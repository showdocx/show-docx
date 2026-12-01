# Contributing to ShowDocx

## Requirements

- Node.js 22 or newer (see `.nvmrc`; `engines.node` enforces it, and `@vscode/vsce` 4 requires it). The extension itself targets Node 18, the runtime of VS Code 1.85, which is why `@types/node` stays on 18.x
- npm
- Visual Studio Code 1.85 or newer
- Chromium installed through Playwright

## Setup

```bash
npm ci
npx playwright install chromium
```

The fixtures the tests read are committed, so there is nothing to generate before the first run. Press `F5` in VS Code to launch the Extension Development Host. A dev container (`.devcontainer/`) installs Node 22, Xvfb and the browser dependencies for you.

## Before a Pull Request

1. Keep changes focused and add fixtures or tests for behavior changes.
2. Keep extension-host code Node-compatible and webview code browser-compatible.
3. Run `npm run verify`. Besides lint, types and the unit tests, it runs the Extension Host tests twice — once trusted, once in Restricted Mode — and the webview tests.
   - `npm run test:integration:minimum` runs the Extension Host tests on VS Code 1.85.0, the oldest release `engines` allows. It downloads that release once; CI runs it on every push.
   - `SHOWDOCX_TEST_GREP=<pattern>` runs only the matching Extension Host tests.
   - The Extension Host tests run on the VS Code release downloaded into `.vscode-test/` on every platform, so a local run matches CI. Set `SHOWDOCX_USE_LOCAL_VSCODE=1` to use the VS Code installed on Windows instead; expect version differences.
   - `npm run test:coverage` prints unit-test coverage and fails below the thresholds in `.c8rc.json`. Stack traces point at `src/` through source maps.
4. Run `npm run package` when changing packaging, metadata, or build behavior.

Do not commit generated `dist`, `dist-test`, `coverage`, test report, or VSIX files. `npm run clean` removes the generated directories.

## Architecture

The extension is two bundles that never share a runtime, built separately by `esbuild.mjs`.

- **Extension host** (`src/`, Node). `extension.ts` registers everything. `docxEditorProvider.ts` is the custom editor: it reads and watches the file (`docxLoader.ts`, `docxDocument.ts`, `watchFile.ts`), checks size and ZIP signatures, and sends the bytes to the webview in chunks.
- **Webview** (`webview-src/`, Chromium). `main.ts` renders the document with `docx-preview` (Visual) or `mammoth` (Text) and owns the toolbar, outline, comments, search and zoom. It only talks to the host through `postMessage`.
- **`src/text/`** holds the dependency-light parsers that read a package without rendering it: document properties and facts, headings, comments and tracked changes, and the plain text the other layers share. They run in the host and in unit tests, and the webview tests reuse them to stand in for the host.
- **LM layer** (`src/lm/`). `readDocxTool.ts` registers the `showdocx_readDocx` language model tool and `chatParticipant.ts` the `@docx` participant. `readDocxInput.ts` validates what a model asks for; `lmBoundary.ts` and `chatPrompt.ts` bound what is returned. They call no model and make no network request.
- **Diff layer** (`src/diff/`). `git.ts` runs `git` for a revision of the file, `diffProvider.ts` serves each side's text through the `showdocx-diff` scheme, and `compareWithHead.ts` implements the compare commands.
- `src/search/` (workspace search) and `src/mirror/` (Markdown mirrors) build on the same text layer; `shared/` holds code used by both bundles.

## Message protocol

The host and the webview exchange plain messages with a `type` field; transfers carry a `transferId` so a reply about an older render is ignored.

- Host to webview: the shapes are `IncomingMessage` in `webview-src/types.ts`. A document arrives as `document`, or as `documentStart`, `documentChunk` and `documentEnd` when it is large. `documentDetails` carries the properties and structure read from the package, and the rest are commands (`zoomIn`, `toggleMode`, `search`, `requestExportHtml`, ...) and notices (`settingsChanged`, `hostError`).
- Webview to host: `ready` asks for the document, then `retry`, `documentStats`, `persistState`, the export and copy requests, `openExternal`, `searchWorkspaceFor` and `error`. They are handled in `DocxEditorProvider.onMessage` and typed by `WebviewMessage` in `src/docxEditorProvider.ts`.

Adding a message means changing both sides, and the webview harness described below if the webview needs the host's answer.

## Fixtures

`test/fixtures/*.docx` and `test/workspace/` are committed and shared by every suite. `npm run generate:fixtures` (`scripts/generate-fixtures.mjs`) rebuilds them with the `docx` library; run it only when you change that script or add a fixture, and commit the result. Regenerating churns every binary, so a scenario only one webview test needs is built at test time in `test/webview/documents.mjs` instead.

## Webview tests

`scripts/webview-harness.html` stands in for the webview VS Code builds: it applies the same Content Security Policy, defines `acquireVsCodeApi`, serves a fixture as the host would, and records what the webview posts in `window.__showDocxTest`. `scripts/serve-webview.mjs` is the static server for it. `npm run serve:webview` starts it on port 4173 (set `PORT` to change it), so you can open `http://127.0.0.1:4173/scripts/webview-harness.html` after `npm run build`. Query parameters pick the `fixture`, `mode`, `theme` and `vscodeTheme`.

The Playwright specs in `test/webview/` start that server themselves (`playwright.config.mjs`). They need `dist/` and `dist-test/` from `npm run build` and `npm run compile-tests`, which `npm run test:webview` runs first. `test/webview/hostDetails.mjs` answers the harness with the extension host's own parser from `dist-test`, and `harness.spec.mjs` checks the harness against the real provider so the two cannot drift apart.

## Scripts

`verify` builds and compiles the tests once and then runs every suite against that build. `npm run package` runs `verify`, builds the VSIX and then checks its contents against the final `dist/`; `npm run package:vsix` skips the test suites (CI and the release workflow use it after their own test jobs). The package contents are checked after packaging, so a stray or oversized file fails the run.

## Formatting

`.editorconfig` sets the style (UTF-8, LF, two spaces, final newline) and ESLint (`npm run lint`) is the only enforced check; there is no separate formatter, and format-on-save is off in `.vscode/settings.json`. `.gitattributes` has `* text=auto` and marks binary files; it deliberately sets no `eol=lf` rule, because that would make existing working-tree files with CRLF show as modified. Files you create are LF through `.editorconfig`, and git normalises line endings when you commit.

## Dependencies

- Dependabot groups related updates: `@typescript-eslint/parser` and `@typescript-eslint/eslint-plugin` always move together and must stay on one version. `@types/node` ignores major updates until `engines.vscode` is raised.
- `package.json` `overrides` pin `diff` and `serialize-javascript` (development-only, pulled in by `mocha`). `@xmldom/xmldom` is bundled twice, 0.9.x for ShowDocx and 0.8.x inside `mammoth`; forcing `mammoth` onto 0.9 breaks it. `dompurify` has a `^3.4.17` floor for its security fixes. Why each exists and when to drop it is in [docs/releases.md](docs/releases.md#dependency-overrides).

## Releasing

See [docs/releases.md](docs/releases.md).

## README images

`media/banner.jpg` is rendered from `media/banner.svg`: run `node scripts/serve-webview.mjs`, open `http://127.0.0.1:4173/scripts/render-assets.html` in a 1200 x 360 viewport and screenshot it. The images are kept out of the VSIX (`.vscodeignore`); vsce points the README at the repository.
