<p align="center">
  <img src="media/banner.jpg" alt="ShowDocx — read, search and diff Word documents in Visual Studio Code" width="900">
</p>

<p align="center">
  Open and read Word documents — <code>.docx</code>, <code>.docm</code>, <code>.dotx</code>, <code>.dotm</code> — directly in Visual Studio Code with page-accurate and semantic views.
</p>

<p align="center">
  <a href="https://github.com/showdocx/show-docx/actions/workflows/ci.yml"><img src="https://github.com/showdocx/show-docx/actions/workflows/ci.yml/badge.svg" alt="CI"></a>
  <a href="https://marketplace.visualstudio.com/items?itemName=showdocx.show-docx"><img src="https://img.shields.io/visual-studio-marketplace/v/showdocx.show-docx?label=VS%20Marketplace" alt="Visual Studio Marketplace version"></a>
  <a href="https://marketplace.visualstudio.com/items?itemName=showdocx.show-docx"><img src="https://img.shields.io/visual-studio-marketplace/i/showdocx.show-docx" alt="Visual Studio Marketplace installs"></a>
  <a href="https://github.com/showdocx/show-docx/releases"><img src="https://img.shields.io/github/v/release/showdocx/show-docx?display_name=tag" alt="Latest release"></a>
  <a href="https://github.com/showdocx/show-docx/blob/main/LICENSE"><img src="https://img.shields.io/badge/license-MIT-blue.svg" alt="MIT License"></a>
</p>

## Getting started

1. Install ShowDocx, then open any `.docx`, `.docm`, `.dotx` or `.dotm` file. It opens in the viewer with no further setup.
2. Press `Ctrl/Cmd + F` to search the document, or open the **Outline** from the toolbar.
3. Right-click a document in the Explorer and choose **Compare with HEAD** to see what changed since the last commit.
4. Run **ShowDocx: Search in Word Documents** from the Command Palette to search every document in the workspace.

## What it does

VS Code cannot open a Word document, and git cannot diff one. ShowDocx answers both, without the document leaving your machine.

<p align="center">
  <img src="media/viewer-preview.png" alt="A Word document rendered page-accurately in Visual Studio Code, with its outline in a sidebar" width="900">
</p>

### The three things nothing else does

- **Diff a document against git.** Right-click a `.docx` and choose **Compare with HEAD**. Git reports Word files as `Binary files differ` and the diff editor cannot open one, so both revisions are converted to readable text and shown in VS Code's own diff editor. The text is shaped so that a one-word edit is one changed line, rather than a full rewrite every time Word re-saves the file.
- **Search inside every document at once.** VS Code's own search skips these files because they are binary. **Search in Word Documents** looks inside all of them, shows the line each match is on, and opens the document with the term already in its find bar.
- **Let an agent read a document.** ShowDocx registers a language model tool, so Copilot agent mode — or anything using the same API — reads `spec.docx` instead of giving up on a ZIP archive. `@docx` answers questions about the document you have open. ShowDocx calls no model and makes no network request: the model is the one your own chat is already using.

### Reading

- **Visual mode** renders the Word page layout — headers, footers, tables, images, footnotes and page sizing — with `docx-preview`. Pages break where the document declares them and where Word last laid them out; nothing is repaginated.
- **Text mode** converts the document to clean, theme-aware semantic HTML with `mammoth`.
- **Page themes** — paper, sepia or dark. Most VS Code users run a dark theme, and an 80-page white page does not have to be the only option.
- **Fit to width, fit to page**, held against the panel as you resize it, plus zoom from 25% to 400% by toolbar, keyboard or `Ctrl/Cmd` + wheel.
- **A page indicator** showing which page is on screen, and a prompt to jump to another.
- **Where you left off** — mode, zoom, page theme and reading position, remembered per document across sessions.

<p align="center">
  <img src="media/page-theme-dark.png" alt="The same document with the dark page theme, which inverts the page but not its artwork" width="900">
</p>

### Finding things

- **In-document search** (`Ctrl/Cmd + F`) with live highlighting and match navigation, matching phrases that span bold, italic or any other formatting change.
- **An outline** built from the heading styles the document declares — so it is right for documents whose styles are not named in English, and does not invent entries from styles that merely sound like headings.
- **Comments and tracked changes** with their authors and dates, read from the document's own parts, so the list is the same in Visual and Text mode — including the text a deletion removed.
- **Document properties** — title, author, who last modified it, dates and revision. Questions a contract raises constantly, and which take several clicks to answer in Word itself.
- **Counts in the status bar**: pages, words and an estimated reading time.
- **A right-click menu on a selection**: copy it, find it here, or find it across every document.

### Getting things out

- **Copy to the clipboard** as Markdown or plain text, in one click. Most of the time the content is wanted in an issue or a message, not in a file.
- **Export** sanitized HTML, Markdown, or printable HTML that opens your browser's **Save as PDF**. The printable file carries the page layout — breaks, headers, footers, tables and embedded images — rather than a reflowed text view.
- **Extract images** to a folder, so a diagram can go straight into a README.
- **Markdown mirrors**, optional and never created without being asked, so `git diff` and pull requests can read what changed in a document.

### How it behaves

- **Four Word formats**: `.docx`, `.docm`, `.dotx` and `.dotm`. All four are the same OOXML package; a macro is never executed.
- **Automatic reload** when the file changes on disk, without disturbing where you are reading.
- **Hidden tabs are released** rather than holding their rendered pages in memory for something nobody is looking at.
- **Large documents** are transferred to the viewer in 1 MB chunks.
- **Theme support** across light, dark, high-contrast and forced-color modes.
- **A sandboxed webview** with a strict Content Security Policy, nonce-protected scripts, restricted external links and sanitized output.

## Usage

1. Open any `.docx`, `.docm`, `.dotx` or `.dotm` file. ShowDocx is registered as the default custom editor for all four; they are the same OOXML package, and a macro is never executed.
2. Use **Visual** for the Word-like page layout or **Text** for a clean reading view.
3. Press `Ctrl/Cmd + F` to search within the document.
4. Open the **Outline** or **Comments** sidebars from the toolbar to navigate structure and reviews.
5. Use the toolbar or `Ctrl/Cmd` + `+`, `-`, and `0` to control zoom.
6. Export the document as **HTML** or **MD** (Markdown) from the toolbar or Command Palette. **PDF** saves printable HTML of the page layout and opens it in your browser, where **Print → Save as PDF** produces the file. It prints the pages you see in Visual mode, whichever mode you started the export from.

To choose ShowDocx explicitly, right-click a `.docx` file and select **Open with ShowDocx**.

### Searching across documents

Run **ShowDocx: Search in Word Documents** from the Command Palette and type. Matches from every Word document in the workspace appear as you type, with the line they were found on; choosing one opens the document with the term already in its search bar.

Text is read straight out of each document's XML and cached against the file's modification time, so the first search reads the files and later ones are immediate. Headers and footers are searched too — that is where a document number or title usually lives. Field codes and text removed by a tracked change are not, because neither is text the reader sees.

The API that would put these results in VS Code's own search panel is still proposed, so this is a separate command for now.

### Markdown mirrors

Comparing revisions inside the editor is one problem; `git diff` in a terminal and a pull request on GitHub are another, and both see a Word document as `Binary files differ`. **ShowDocx: Write Markdown Mirrors** writes a `.md` copy of each document, meant to be committed alongside it, so those tools can read what changed.

ShowDocx **never creates a mirror on its own.** Creating them is the command above, which says how many and where before writing anything. Setting `showDocx.markdownMirror` to `onChange` keeps mirrors that already exist up to date when their documents change, including unopened documents in the workspace after startup; it will not add new files. `showDocx.markdownMirrorDirectory` puts them somewhere other than beside the document, inside the workspace folder.

Each mirror opens with a comment naming the document it came from, so nobody meeting one in a review has to guess — and ShowDocx only ever replaces a file that opens with that comment. A hand-written `guide.md` beside `guide.docx` is left alone, and two documents whose mirrors would share a name are both skipped rather than overwriting each other. An empty `.md` file counts as a request for a mirror. Unreadable targets are skipped rather than treated as missing, and ownership and path containment are checked again just before writing. Local symbolic links must resolve inside the workspace folder (or the document's parent folder outside a workspace); virtual/remote providers are accessed only through VS Code's filesystem API, and paths exposing symbolic links are refused there. In a restricted workspace mirrors are not refreshed, and the workspace's own mirror and export settings are ignored.

### Comparing revisions

Right-click a `.docx` in the Explorer and choose **Compare with HEAD** or **Compare with Revision...**, or run either command from the editor title bar or the Command Palette. In the Source Control view, right-click a changed Word document and open the **ShowDocx** submenu for the same two comparisons and **Open with ShowDocx**; the submenu appears on every file git reports, because VS Code gives that menu no way to tell file types apart, and it declines anything that is not a Word document. **Compare with Revision...** lists the commits that touched the document so you can pick any earlier commit to compare against the working tree. Both sides open in VS Code's diff editor as text, and the **Open with ShowDocx** button in the diff editor's title bar takes you back to the preview of the document shown on the right.

To compare two documents on disk without git, select two Word files in the Explorer and choose **Compare Selected Documents**, or right-click the first and choose **Select for Compare** and then right-click the second and choose **Compare with Selected**. Both sides are watched on disk and refresh live as either file changes.

The text is shaped for diffing rather than for reading: one line per paragraph and per table row, ordered list items all written `1.`, and embedded images reduced to a short digest of their bytes with their type and size, as in `![Logo](docx-image:1a2b3c4d5e6f "image/png, 12.4 KB")`. A table row too wide to read on one line puts each cell on a line of its own, so the edited cell stands out without scrolling sideways. This shape is the diff editor's alone: Markdown export, mirrors and the language model tool keep one line per row and the full digest. Word rewrites the whole package on every save, so without that normalization each revision would read as a full rewrite. A one-word edit shows up as one changed line.

Comparing with git requires `git` on the `PATH` (or the `git.path` setting) and a trusted workspace; comparing two local documents on disk does not run `git` and works in restricted workspaces too. Deletions in tracked changes are not shown, for the same reason Text mode does not show them.

### Letting an agent read a document

An AI agent running in your editor cannot read a `.docx`: opening one returns a ZIP archive. ShowDocx registers a `showdocx_readDocx` language model tool that returns the document as Markdown, so the agent can read `spec.docx` the way it reads any other file. Reference it in a prompt as `#docx`.

**ShowDocx calls no model.** Your own agent, on your own subscription, asks this extension for text it already knows how to produce. There is no API key, no cost and no outbound request — the privacy guarantee below holds exactly as written.

Only Word documents (`.docx`, `.docm`, `.dotx`, `.dotm`) inside the open workspace can be read, and a link that leads outside the workspace is not followed. A model's arguments can be steered by whatever it has read, so the tool treats a path as a request rather than a permission.

The tool needs VS Code 1.95 or later. ShowDocx still declares support from 1.85, detects the API at runtime, and simply does not register the tool where it is absent.

### Asking about a document in chat

Type `@docx` in the chat panel and ask about the document you have open: "summarize this", "what does clause 4 say", "turn this spec into a task list". With nothing after the mention, it summarizes.

The model is the one your chat is already using — ShowDocx never picks a vendor and never calls a model itself. The document is converted to Markdown and sent as part of your own request, and the participant is told to answer only from it and to say when the document does not contain the answer. A long document is cut at a line boundary and the answer says so, rather than the request failing.

Like the tool above, the chat API is newer than the supported floor, so the participant is simply absent on an older editor.

## Remote and virtual workspaces

ShowDocx needs no copy of Microsoft Word on any machine: documents are parsed and rendered in JavaScript, inside the extension host and the sandboxed webview. What changes in a remote or virtual workspace is where the bytes are.

- **Remote SSH, Dev Containers and Codespaces.** The extension runs on the remote host and reads the document there through VS Code's filesystem API, so no local copy is needed. Opening, both rendering modes, workspace search, comments, properties and chat work as they do locally. **Compare with HEAD** and **Compare with Revision...** need `git` on the remote host and a trusted workspace, and they compare against the remote checkout. Exports, extracted images and Markdown mirrors are written to the remote filesystem, so commit mirrors from that checkout. PDF export saves printable HTML on the remote and opens it for printing; if your browser cannot reach the remote path, open the saved file from the Explorer and print it yourself.
- **Virtual workspaces** (for example GitHub Repositories). Reading and rendering go through VS Code's filesystem API, so they work wherever the provider allows reads, and workspace search, comments, properties and chat work the same way. Git comparisons are unavailable because they need files on local disk. Exports, image extraction and Markdown mirrors need a provider that allows writes; the GitHub Repositories provider is read-only. Automatic reload and mirror refreshes need a provider that reports file changes. The `#docx` language model tool can read documents from local workspace folders only.

The log records which path failed, and **ShowDocx: Show Log** opens it. See [Troubleshooting](#troubleshooting) for the common cases.

## Commands

| Command | Purpose |
| --- | --- |
| `ShowDocx: Open with ShowDocx` | Open the selected Word document, or the document behind a ShowDocx diff, in the ShowDocx viewer |
| `ShowDocx: Compare with HEAD` | Compare the document with its committed revision in the diff editor |
| `ShowDocx: Compare with Revision...` | Pick an earlier commit of the document and compare it with the working tree |
| `ShowDocx: Compare Selected Documents` | Compare two Word documents selected in the Explorer |
| `ShowDocx: Select for Compare` | Mark a Word document as the left side of a comparison |
| `ShowDocx: Compare with Selected` | Compare a Word document with the one marked by **Select for Compare** |
| `ShowDocx: Find in Document` | Open in-document search bar (`Ctrl/Cmd + F`) |
| `ShowDocx: Search in Word Documents` | Search inside every Word document in the workspace |
| `ShowDocx: Show Document Properties` | Open the properties sidebar |
| `ShowDocx: Extract Images` | Write every image in the document to a folder |
| `ShowDocx: Write Markdown Mirrors` | Write a committable `.md` copy of every Word document in the workspace |
| `ShowDocx: Export as HTML` | Export sanitized semantic HTML |
| `ShowDocx: Export as Markdown` | Export clean Markdown document (`.md`) |
| `ShowDocx: Copy as Markdown` | Put the document on the clipboard as Markdown |
| `ShowDocx: Copy as Plain Text` | Put the document on the clipboard with no markup |
| `ShowDocx: Print to PDF (via Browser)` | Save printable HTML and open your browser's print dialog (`Ctrl/Cmd + Alt + P`) |
| `ShowDocx: Zoom In` | Increase zoom by 10% |
| `ShowDocx: Zoom Out` | Decrease zoom by 10% |
| `ShowDocx: Reset Zoom` | Reset zoom to 100% |
| `ShowDocx: Fit Page to Width` | Scale the page to the panel width, and hold it as the panel is resized |
| `ShowDocx: Fit Whole Page` | Scale so a whole page is visible |
| `ShowDocx: Toggle Visual/Text Mode` | Switch rendering engines |
| `ShowDocx: Change Page Theme` | Cycle the Visual-mode page between paper, sepia, and dark |
| `ShowDocx: Show Log` | Open the ShowDocx log channel for diagnosing a failure |

## Settings

| Setting | Default | Description |
| --- | --- | --- |
| `showDocx.defaultMode` | `visual` | Initial `visual` or `text` rendering mode |
| `showDocx.defaultZoom` | `100` | Initial zoom level from 25 to 400 |
| `showDocx.defaultPageTheme` | `paper` | Page background in Visual mode: `paper`, `sepia` or `dark`. Text mode follows the editor theme |
| `showDocx.maxFileSizeMb` | `100` | Maximum file size accepted by the viewer, from 1 to 500. The workspace value is ignored in Restricted Mode |
| `showDocx.autoReload` | `true` | Reload when the DOCX changes on disk. Can be set per workspace folder |
| `showDocx.retainHiddenTabs` | `false` | Keep a document rendered while its tab is hidden. Instant return, at the cost of memory; takes effect after the window reloads. The workspace value is ignored in Restricted Mode |
| `showDocx.exportLocation` | `ask` | `ask` opens a save dialog; `alongside` writes next to the document without asking, and refuses a link there that leads out of the document's folder. Can be set per workspace folder; the workspace value is ignored in Restricted Mode |
| `showDocx.markdownMirror` | `off` | `onChange` rewrites mirrors that already exist when their document changes; never creates one. Can be set per workspace folder. Mirrors are not refreshed in Restricted Mode |
| `showDocx.markdownMirrorDirectory` | `""` | Folder for mirrors, relative to the workspace folder; empty writes beside each document. Must stay inside the workspace. Can be set per workspace folder; the workspace value is ignored in Restricted Mode |

To keep malformed or hostile documents from exhausting memory, converted text is
limited to 4 MiB. Tables are limited to 10,000 rows, 1,000 columns, and 100,000
rendered cells; tracked-change metadata is limited to 10,000 revisions and 1 MiB
of text. ShowDocx marks any truncated result with a safety-limit notice.

## Installation

Install [ShowDocx from the Visual Studio Marketplace](https://marketplace.visualstudio.com/items?itemName=showdocx.show-docx), search for `ShowDocx` in the VS Code Extensions view, or run:

```bash
code --install-extension showdocx.show-docx
```

For manual or offline installation, download the `.vsix` file for the version
you want (`show-docx-<version>.vsix`) from the
[latest GitHub release](https://github.com/showdocx/show-docx/releases/latest), then run:

```bash
code --install-extension show-docx-<version>.vsix
```

You can also use **Extensions: Install from VSIX...** from the VS Code Command Palette.

VSCodium, Gitpod and other editors that use [Open VSX](https://open-vsx.org/) can install ShowDocx from there once it is published to that registry. Early builds of larger changes may appear as a Marketplace pre-release: choose **Switch to Pre-Release Version** on the extension's page to try one, and switch back to return to stable releases.

## Development

```bash
npm ci
npx playwright install chromium
npm run generate:fixtures
npm run verify
npm run package
```

Use Node.js 20.19 or newer (`.nvmrc`); a dev container is provided in `.devcontainer/`.

Press `F5` in VS Code to start the Extension Development Host and open `test/workspace/simple.docx`.

## Verification

```bash
npm run verify
```

`verify` runs linting, TypeScript checks, unit tests, VS Code Extension Host tests, and Chromium webview tests. Integration tests download a VS Code test runtime on first use. Linux environments require Xvfb.

## Architecture

ShowDocx is a `CustomReadonlyEditorProvider`. The extension host reads and watches the DOCX binary, validates size and ZIP signatures, then transfers the document to a sandboxed webview. The browser bundle selects `docx-preview` or `mammoth`, keeps rendered modes cached, and persists UI state through the VS Code webview state API.

The extension and webview are independently bundled by esbuild for Node 18 and Chromium 114, matching the minimum VS Code 1.85 runtime declared in `engines`.

The pinned `docx-preview` compatibility changes are stored as a versioned `patch-package` patch, so local and CI builds use the same renderer code.

## Privacy

Documents are processed entirely on your machine inside the VS Code extension host and sandboxed webview. ShowDocx does not upload document contents, include telemetry, or contact an external service. External links are opened only after an explicit click, and not at all while the workspace is untrusted.

## Known Limitations

- `.doc` binary files are not supported. No reliable pure-JavaScript reader exists for the legacy format, and half-working output is worse than none.
- Markdown output — exported, copied, or read by an agent — replaces an embedded image with a short placeholder rather than inlining megabytes of base64.
- Text mode shows tracked changes as accepted: `mammoth` drops deletions and inlines insertions. The viewer says so in its rendering notes; the comments sidebar lists what was removed, and Visual mode shows the markup in place.
- Comments and tracked insertions can be followed to their place in the document in both Visual and Text mode. Tracked deletions can be followed in Visual mode only, because Text mode shows tracked changes as accepted and does not render deleted text on the page.
- Search matches at most 2000 results per query, shown as `2000+`. Workspace search shows at most 300 matches, and at most 20 per document.
- Table of contents, bookmarks, advanced Word fields, and some hyperlinks are limited by the open-source rendering engines.
- Visual mode prioritizes page fidelity, but highly complex Word layouts may differ from Microsoft Word.
- Pages break where the document declares them and where Word recorded a page beginning when it last saved the file. ShowDocx does not repaginate, so a document saved by a tool that records no page breaks shows its explicit breaks only; the status bar then takes the page count Word stored, when there is one.
- HTML export is semantic and intentionally does not reproduce the exact page layout; the PDF export does.
- If Visual mode cannot render a document at all, the PDF export falls back to the semantic text view rather than failing.
- **Compare with HEAD** and **Compare with Revision...** follow committed renames (`git log --follow`) and staged renames (`git mv`), reading earlier revisions under their pre-rename path; an unstaged rename in the working tree that git has not been told about has no revision under the new name yet.
- Password-protected or encrypted documents are not supported.

## Troubleshooting

Start with **ShowDocx: Show Log** from the Command Palette. It opens the ShowDocx output channel, which records the document, the operation and the underlying error; notifications deliberately stay short. If you report a problem, include the relevant log lines in the [bug report](https://github.com/showdocx/show-docx/issues/new?template=bug_report.yml) rather than only a screenshot of the notification.

| Symptom | Likely cause | What to do |
| --- | --- | --- |
| The viewer stays blank, or says the file is empty, corrupted or not a valid DOCX | The file is a legacy `.doc`, a password-protected or encrypted document, or a damaged ZIP | Save it as an unencrypted `.docx` in Word or LibreOffice and reopen it. `.doc` is not supported |
| Visual mode fails, or the layout differs from Word | The layout uses features `docx-preview` does not reproduce | Switch to **Text** mode for the content, or export HTML. The log names the rendering failure |
| **Compare with HEAD** says it could not run `git` | `git` is not on the `PATH` seen by VS Code, or the document is outside a trusted workspace folder | Install `git` (on the remote host in a remote window) or set `git.path`. Open the document's folder as a trusted workspace |
| PDF export does not open a browser | The printable HTML was written on a remote machine, or no default browser is registered | Open the saved `.html` file from the Explorer and use **Print → Save as PDF**. In a remote window, download it first if the browser cannot reach the remote path |
| A document is refused as too large | It is above `showDocx.maxFileSizeMb` (100 MB by default, 500 MB maximum) | Raise the setting if the machine has memory for it; otherwise split the document. The log gives the actual size |
| Changes on disk do not appear, or mirrors are stale | `showDocx.autoReload` is off, the provider does not report file changes, or the workspace is restricted | Turn `autoReload` on. Mirrors are only refreshed for files ShowDocx wrote, and never in a restricted workspace; run **ShowDocx: Write Markdown Mirrors** again |

If none of these explains it, open a [bug report](https://github.com/showdocx/show-docx/issues/new?template=bug_report.yml) with the ShowDocx version, VS Code version, operating system and log. [SUPPORT.md](SUPPORT.md) lists the other places to ask.

## Publishing

Tags matching the package version, such as `v1.2.0`, run the full verification suite, check that `CHANGELOG.md` documents the version, package a VSIX, attest its build provenance, generate a SHA-256 checksum, and create a draft GitHub release whose notes are the changelog section. `vx.y.z-pre` tags publish a pre-release. The steps are in [docs/releases.md](docs/releases.md).

Stable releases are also published under the `showdocx` publisher on the
[Visual Studio Marketplace](https://marketplace.visualstudio.com/items?itemName=showdocx.show-docx). The workflow publishes to the Marketplace and Open VSX when the `VSCE_PAT` and `OVSX_PAT` repository secrets are set, and skips those steps otherwise; until they are, Marketplace publishing is a separate manual step.

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md) for development setup and the checks a pull request should pass. For usage questions and troubleshooting, see [SUPPORT.md](SUPPORT.md).

This project follows the [Code of Conduct](CODE_OF_CONDUCT.md).

Security issues should be reported according to [SECURITY.md](SECURITY.md).

## Third-party licences

ShowDocx bundles `docx-preview`, `mammoth`, `JSZip`, `DOMPurify`, `yauzl` and the
VS Code codicons, along with their dependencies. All are under permissive licences, and
each notice is reproduced in [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md),
generated from what the bundles actually contain.

The codicons are by Microsoft under CC-BY-4.0.

## License

[MIT](LICENSE)
