# Changelog

All notable changes to ShowDocx are documented in this file.

## [Unreleased]

## [1.3.0] - 2026-12-01

### Added

- **Compare with Revision...** picks an earlier commit of a document and compares it with the working tree, from the Explorer, the editor title bar or the Command Palette. Both it and **Compare with HEAD** follow committed renames (`git log --follow`) and staged renames (`git mv`).
- **Compare two documents without git.** Select two Word files in the Explorer and choose **Compare Selected Documents**, or use **Select for Compare** on one and **Compare with Selected** on the other. This does not run `git` and works in restricted workspaces.
- **Source Control menu.** Right-clicking a changed Word document in the Source Control view offers a ShowDocx submenu with **Open with ShowDocx**, **Compare with HEAD** and **Compare with Revision...**. **Open with ShowDocx** is also available on a ShowDocx diff tab.
- **Virtual workspaces.** ShowDocx declares limited support: opening, rendering, workspace search, comments, properties and chat work wherever the filesystem provider allows reads. The README documents what changes in remote and virtual workspaces, and has a new Troubleshooting section.
- **Viewer.** The outline can be filtered and follows the reading position; search has **Match Case** and **Whole Word** options, `F3` navigation, a clear button and feedback when nothing matches; the comments panel filters open, resolved and tracked-change entries and can copy them; the context menu copies a table as Markdown or TSV, or the whole document as Markdown; trackpad zoom keeps the reading position.
- **Language model tool.** `showdocx_readDocx` describes all four document types (`.docx`, `.docm`, `.dotx`, `.dotm`) and takes an `includeAnnotations` option that appends reviewer comments and tracked changes (on by default).

### Security

- **More settings are ignored from an untrusted workspace.** `showDocx.maxFileSizeMb` and `showDocx.retainHiddenTabs` join the restricted settings, so a repository's own `.vscode/settings.json` cannot raise the size limit or keep hidden documents rendered in Restricted Mode.

### Changed

- **Activation.** ShowDocx no longer activates on startup; it activates when the workspace contains a Word document, when a ShowDocx diff is opened, or when its language model tool is called.
- **Settings scopes.** Every setting declares a scope. `showDocx.autoReload`, `showDocx.exportLocation`, `showDocx.markdownMirror` and `showDocx.markdownMirrorDirectory` can be set per workspace folder; the others apply to the window.
- **Accessibility and themes.** The toolbar, outline, comments panel and context menu have ARIA roles and full keyboard navigation, honour reduced motion, and are styled for light and high-contrast themes.
- **Marketplace listing.** A new description, the `AI` and `Chat` categories, more keywords, and Marketplace Q&A.
- **Smaller VSIX.** The three README images (about 258 KB) are no longer packaged; the Marketplace page still shows them from the repository. `npm run verify:package-files` now allows only `media/icon.png` and enforces size limits.
- **Dependencies.** `dompurify` requires `^3.4.17`; `@types/node` is aligned with the Node 18 runtime of VS Code 1.85 (`^18.19`); `@typescript-eslint/parser` and `eslint-plugin` are on one version; ESLint 10, `@vscode/vsce` 4 and Mocha 11.8 are used for development. `@xmldom/xmldom` is still bundled twice (0.9 for ShowDocx, 0.8 inside `mammoth`, which does not work with 0.9); the reason for each `overrides` entry is documented in `docs/releases.md`.
- **Build and release tooling.** `npm run verify` builds once instead of five times; `npm run package` checks the package contents after the final build; CI uploads Playwright traces, screenshots and Extension Host logs when a job fails. The release workflow runs the full CI matrix, requires a matching CHANGELOG section, uses it as the release notes, attests build provenance, and publishes to the Marketplace and Open VSX only when their tokens are configured. Local VS Code is used for tests only with `SHOWDOCX_USE_LOCAL_VSCODE=1`.
- **Developer environment.** Development and CI use Node 22, which `@vscode/vsce` 4 requires. Added `.nvmrc`, `engines.node`, a dev container, `.editorconfig`, `.gitattributes`, recommended extensions, a working esbuild problem matcher for the watch task, a `clean` script, and unit-test coverage with `c8` (`npm run test:coverage`). The redundant `onCustomEditor` activation event was removed.

## [1.2.4] - 2026-10-17

### Changed

- **XML parser and DOM error handling updated.** Bumped `@xmldom/xmldom` from 0.8.15 to 0.9.12. Updated error handling semantics in `documentFacts` to use `onError` and added null-safety guards for DOM level specifications (`localName: string | null`).
- **Mammoth converter upgraded.** Bumped `mammoth` from 1.12.0 to 1.13.0, incorporating upstream DOCX parsing and formatting improvements.
- **Node type definitions and dependency management.** Updated `@types/node` to 26.6.5. Configured Dependabot ignore policies to pin `docx-preview` to our security-patched 0.3.7 release and restrict `mocha` to 11.x until minimum VS Code engine requirements are advanced.

## [1.2.3] - 2026-10-17

### Security

- **Streaming ZIP expansion and uncompressed size limits.** Unpacking a DOCX previously relied on JSZip reading whole files into memory, allowing a small crafted archive (ZIP bomb) to consume gigabytes of heap memory. ShowDocx now streams archive entries using `yauzl`, checking declared sizes and enforcing dynamic uncompressed size budgets before decompressing. Archives exceeding limits are rejected immediately.

- **Print to PDF and HTML exports enforce a strict Content Security Policy.** Exported standalone HTML documents now include a restrictive CSP (`default-src 'none'; img-src data:; font-src data:; style-src 'unsafe-inline'; script-src 'none'; form-action 'none'`). Document styles, numbering texts, and font family names are safely escaped against CSS and markup injection, external style URLs are stripped, and DOMPurify disallows form elements. Active search highlights are unwrapped prior to export.

- **Hidden text is excluded from text conversions and model tools.** Word's hidden run properties (`w:vanish`, `w:specVanish`) were previously preserved in mammoth and plain text outputs even when hidden in Visual mode. Text extraction pipelines now resolve ECMA-376 style inheritance and filter hidden runs before conversion. The `@docx` chat participant and language model tools frame document contents with an explicit untrusted data boundary.

- **Markdown mirrors enforce physical containment against symlink traversal.** Configured mirror directory paths are resolved to their canonical physical path, validating up to 40 symlink hops to prevent escaping the workspace boundary via external or dangling symbolic links.

- **Media extraction validates image signatures and sanitizes filenames.** `word/media` package entries now undergo magic byte verification for supported raster formats (PNG, JPEG, GIF, WEBP, BMP, TIFF, EMF, WMF) and SVG sanitization. Extracted filenames are scrubbed of NTFS Alternate Data Streams (`:`) and filesystem-reserved characters. Hash collisions in image deduplication are disambiguated through byte-by-byte comparison.

### Fixed

- **Single-pass XML scanning replaces quadratic revision and structure parsing.** Scanning nested insertions and deletions previously exhibited quadratic O(n²) behavior on deeply nested structures. A dedicated forward scanner (`xmlScanner`) parses tags in a single pass with explicit depth and size limits, eliminating extension host freezes on large revision histories.

- **Table dimensions and recursion are bounded against out-of-memory errors.** Unbounded `w:gridSpan` declarations previously pushed millions of empty cells, causing memory exhaustion and call stack overflows on large tables. Tables are now bounded to 10,000 rows, 1,000 columns, and 100,000 cells with safe iterative calculations.

- **Markdown mirror `onChange` updates watch the workspace.** Mirrors are now refreshed across the entire workspace via a global file watcher even when documents are not active in an editor tab. Overlapping updates are serialized through a ticketed write queue to prevent race conditions.

- **Visual rendering failure falls back transiently without persisting.** When Visual mode encounters an unrenderable element, the viewer falls back to Text mode transiently for the active session and displays an explanatory warning, without overwriting the user's saved Visual preference for future loads.

- **Document search distinguishes paragraph and block boundaries.** In-webview text searches now insert separators at block element boundaries, preventing inadvertent matches across adjacent headings or paragraphs.

- **Comments and revisions panel DOM lookups are indexed in O(1).** Comment and revision anchor elements are indexed once per render rather than queried per card, eliminating UI thread stalls on documents with thousands of annotations.

- **Workspace search respects `files.exclude` and `search.exclude`.** File discovery merges user and standard exclusion settings (`node_modules`, `.git`, `.venv`, `vendor`), and the search text cache now avoids retaining oversized individual documents.

## [1.2.2] - 2026-10-15

### Security

- **Links in a document are decided by ShowDocx alone.** VS Code's webview host also listens for link clicks, and opened `http`, `https`, `mailto` and `vscode` links itself, whatever ShowDocx decided — so in a restricted workspace a link could still be followed, and in a trusted one an `https` link opened twice. The viewer now stops every link click before the host sees it. Visual mode also drops any `href` that is neither a fragment nor an external link, as Text mode already did, and HTML a document embeds (`altChunk`) is rendered in a sandboxed frame.

- **Mirrors stay inside the workspace, and a repository's own settings cannot move them.** `showDocx.markdownMirrorDirectory` resolved `..`, so a repository's `.vscode/settings.json` could point mirror refreshes at a file outside the workspace. An absolute path or one containing `..` is now refused, and `showDocx.markdownMirror`, `showDocx.markdownMirrorDirectory` and `showDocx.exportLocation` are declared restricted, so Restricted Mode ignores a workspace's values for them. Mirrors are not refreshed at all in a restricted workspace.

- **Only a revision name reaches git as one.** The revision in a comparison's URI went to `git show` unchecked, so a crafted `showdocx-diff:` URI could pass git an option instead. A revision must now start with a letter or digit and hold nothing but what revision names are written with, and is refused before git runs. **Compare with HEAD** also no longer runs git in a restricted workspace, as VS Code's own Git extension does not.

- **The `readDocx` tool follows links before it decides a document is in the workspace.** The boundary was checked on the path as written, so a link inside the workspace to a document outside it was read. Links are now resolved, for the document and for the workspace folders, before the check.

- **Two bundled libraries are updated past new advisories.** `@xmldom/xmldom`, which parses every document's XML through mammoth, goes from 0.8.13 to 0.8.15 (a high-severity advisory: name injection and quadratic-time parsing), and DOMPurify, which sanitizes the Text view, from 3.4.14 to 3.4.17.

### Fixed

- **A Markdown mirror only replaces a file ShowDocx wrote.** Any `.md` with the expected name counted as a mirror, so with `markdownMirror: onChange` a hand-written `guide.md` beside `guide.docx` was overwritten on the document's next change, and **Write Markdown Mirrors** did the same. A file is now a mirror only when its first line says ShowDocx generated it from that document (an empty file still counts, as a request for one). Two documents whose mirrors would be the same file — `x.docx` beside `x.docm`, or two `spec.docx` with a mirror directory set — are both skipped and reported, where the last one used to win silently. The header now names the document by its path in the workspace, so existing mirrors of documents in subfolders change once on their next refresh. ([#62](https://github.com/showdocx/show-docx/issues/62))

- **Search works in Turkish text.** Lowercasing `İ` produces two characters where there was one, so every `İ` before a match moved the highlight one character to the right — searching "hedef" in a line starting "İSTANBUL İZMİR" highlighted "kelim" — and a match could vanish altogether. `istanbul` did not find `İSTANBUL`, nor `ırmak` `IRMAK`. Both searches now fold `I`, `ı`, `İ` and `i` together and map every match back to where it really is; the workspace search's snippets were off by the same amount. ([#63](https://github.com/showdocx/show-docx/issues/63))

- **The comments and changes panel lists what was actually changed.** Word marks an inserted or deleted paragraph mark — splitting or joining paragraphs with tracking on — with a self-closing `<w:ins/>` or `<w:del/>`, and the panel read it as the start of a change: untouched text up to the next revision was listed as deleted or inserted, under the wrong author, and the real change after it disappeared. Text one reviewer inserted and another deleted is now listed as both. Cards follow their own comment or change rather than the nth one on the page, so one annotation rendered differently no longer sends every later card to the wrong place, and an author such as "Smith & Jones" is no longer shown as `Smith &amp; Jones`. ([#64](https://github.com/showdocx/show-docx/issues/64))

- **Text boxes are counted and found once.** Word stores a text box twice — as DrawingML and again as a VML fallback for older readers — and both copies were read, so every word in a text box was counted twice in the status bar and matched twice by the workspace search. The word count also leaves headers and footers out now, as Word's does. ([#69](https://github.com/showdocx/show-docx/issues/69))

- **Properties, outline and comments no longer go blank for a large document.** What ShowDocx reads out of the package is read while the document is being sent, and for a document over 1 MB — sent in chunks — it could arrive first and be cleared the moment the document did. It now says which version it belongs to, and waits for that version; a slow read of an older version that finishes last is ignored rather than replacing the facts of the one on screen. ([#65](https://github.com/showdocx/show-docx/issues/65))

- **Renders no longer overlap.** A reload while a render was running, or an export while switching mode, started a second render into the same page, and the slower, older one could be what stayed on screen. Renders and exports now run one after another, and a render the reader has switched away from no longer takes over the screen when it finishes. ([#71](https://github.com/showdocx/show-docx/issues/71))

- **A document whose name has brackets or braces reloads when it changes.** The file name was used as a glob, so `Rapor [v2].docx` meant "Rapor v.docx or Rapor 2.docx" and `notes{1}.docx` meant something else again: changes to the file itself never arrived, and auto-reload, an open comparison and its mirror silently stayed stale. Such a name is now watched through its folder, and only its own changes are acted on. ([#66](https://github.com/showdocx/show-docx/issues/66))

- **`showDocx.autoReload` applies to documents that are already open.** It was read once, when a document opened, so turning it off left open documents reloading and turning it on left them stale until they were reopened. Turned back on, an open document also catches up on any change it missed while it was off. ([#76](https://github.com/showdocx/show-docx/issues/76))

- **Markdown says what the document says.** The text was written into the Markdown as it was, so a paragraph beginning with "#" became a heading, "2\*3\*4" came out with an italic 3, "List<String>" vanished as an HTML tag and "[draft](notes)" turned into a link. Exports, the clipboard, the `readDocx` tool, `@docx` and mirrors now escape what Markdown would read as syntax — and only that: prose, `file_names`, "2 < 3" and "AT&T" are unchanged. A link whose target has spaces or parentheses is written so it no longer breaks, and code is written literally. Committed mirrors change once, where their documents hold such characters. ([#67](https://github.com/showdocx/show-docx/issues/67))

- **Pages are where Word put them.** Visual mode broke pages only at explicit page and section breaks, so a forty-page document without manual breaks was one long page — the page indicator said "1 / 1" and the status bar "1 page". It now also follows the page beginnings Word records each time it saves. A paragraph Word moved to a new page moves whole instead of leaving an empty copy behind; the second half of a list item split across pages is not numbered again; a continuous section stays on its page, where every section used to start a new one. For a document written by a tool that records no page breaks, the status bar takes the larger of the pages rendered and the count Word stored. ([#68](https://github.com/showdocx/show-docx/issues/68))

- **Shapes in a group are drawn where they belong.** Every shape in a grouped drawing was placed at the group's top-left corner, so a diagram of text boxes and shapes collapsed into one overlapping heap. Each is now positioned and sized from the group's own coordinates, and nested groups are followed to a bounded depth. ([#75](https://github.com/showdocx/show-docx/issues/75))

- **The workspace search keeps to the viewer's size limit.** It read every Word file in the workspace whole, however large, including ones nobody had opened, and kept the text of all of them. A file above `showDocx.maxFileSizeMb` is now skipped without being read, and reported with the unreadable ones; the text kept between searches is bounded, dropping what was searched least recently. ([#70](https://github.com/showdocx/show-docx/issues/70))

- **Extract Images asks before replacing a file.** Extracting a document twice, or two documents with the same name, into one folder silently overwrote the images already there. When a name is taken it now offers to replace them or to keep both, giving the new images numbered names. ([#72](https://github.com/showdocx/show-docx/issues/72))

### Changed

- **The tests hold the viewer to the real thing.** Every suite passed while each of the problems above was present, so the gaps were closed rather than only the bugs. The webview harness runs under the webview's own Content Security Policy, stands in for VS Code's own link handling, and is checked to match the real webview's policy and markup; it is given a document's details by the host's own parser instead of a description written by hand. Two Extension Host tests open documents in a real webview and wait for them to render. A separate run opens the workspace untrusted, which `@vscode/test-electron` never does, to test Restricted Mode, and CI also runs the Extension Host tests on VS Code 1.85.0, the oldest release `engines` allows. A webview test that only passes on retry now fails the CI run. ([#74](https://github.com/showdocx/show-docx/issues/74))

- **Less work to open a document.** The document reaches the viewer as bytes rather than base64 — a third less to send, and nothing to encode or decode — and the extension host unzips it once, where it used to unzip it three times to read its properties, structure and word count. Text mode checks for tracked changes alongside the conversion instead of before it, and the in-document search maps its matches in one pass over the page rather than comparing every match with every piece of text on each keystroke. ([#73](https://github.com/showdocx/show-docx/issues/73))

- **The workflows pin every action to a commit.** The release workflow can write to the repository and its releases, and ran actions by tag, which can be moved. Every action is now pinned to a full commit hash, Dependabot keeps the pins current, and checkout no longer leaves the token in the git configuration. ([#77](https://github.com/showdocx/show-docx/issues/77))

## [1.2.1] - 2026-09-01

### Fixed

- The extension's own Runtime Status page reported an error: a menu entry pointed at `showDocx.searchFor`, which was never declared in `contributes.commands`. The entry existed to hide that command from the Command Palette, which an undeclared command is never in — so it was both invalid and unnecessary. Nothing behaved differently; the command is registered at runtime and the workspace search calls it as before. A test now checks that every command a menu or keybinding points at is declared, which is what would have caught this before 1.2.0 shipped.

## [1.2.0] - 2026-09-01

### Added

- **Third-party notices.** ShowDocx bundles twenty-five libraries, all under permissive licences, and each of those licences asks that its notice travels with the copies. `THIRD-PARTY-NOTICES.md` now ships in the extension, generated from what the bundles actually contain rather than from what happens to be installed. The LICENSE also names its copyright holder, where it previously said only "contributors".

- **Compare a DOCX with its committed revision in the diff editor.** Right-click a `.docx` and choose **Compare with HEAD**, or run it from the editor title bar or the Command Palette. Git reports a DOCX as `Binary files differ` and the diff editor cannot open one, so both revisions are converted to readable text and served to the normal diff editor through a virtual read-only `showdocx-diff` document. ([#35](https://github.com/showdocx/show-docx/issues/35))

  The text is normalized for diffing: one line per paragraph and per table row, ordered items all written `1.` so inserting one does not renumber the rest, and embedded images reduced to a digest of their bytes. Word rewrites the whole package on every save, so without this a one-word edit reads as a full rewrite; with it, it is one changed line.

  This is the first feature that needs mammoth in the extension host, which grows `dist/extension.js` from 19 KB to 577 KB. Lazy-loading it is tracked in #30.

- **Search inside every Word document in the workspace.** VS Code's own search skips these files because they are binary, so a folder of forty specifications could not answer "which one mentions this clause?" without opening each by hand. Matches appear as you type, with the line they were found on; choosing one opens the document with the term already in its search bar. Text is cached against each file's modification time, so only the first search reads the files. ([#43](https://github.com/showdocx/show-docx/issues/43))

  Headers and footers are searched, because that is where a document number or title usually lives. Field codes and text removed by a tracked change are not: neither is text the reader sees.

- **AI agents in your editor can read `.docx` files.** ShowDocx registers a `showdocx_readDocx` language model tool that returns a document as Markdown, so Copilot agent mode — or anything using the same API — reads `spec.docx` instead of giving up on a ZIP archive. Reference it in a prompt as `#docx`. ([#36](https://github.com/showdocx/show-docx/issues/36))

  ShowDocx calls no model and makes no outbound request: the user's own agent asks this extension for text. Only `.docx` files inside the open workspace can be read, because a model's arguments can be steered by whatever it has read.

  The API needs VS Code 1.95, and `engines` stays at `^1.85.0`. The API is detected at runtime and the tool is simply not registered where it is absent.

- **An `@docx` chat participant.** Ask about the Word document you have open — "summarize this contract", "what does clause 4 say" — in the chat panel the editor already has. ShowDocx calls no model: it hands the document to the model your own chat is already using, so this costs nothing and sends nothing anywhere ShowDocx chose. The participant is told to answer only from the document and to say when the document does not contain the answer; a document too long to fit is cut at a line boundary and the answer says so. ([#47](https://github.com/showdocx/show-docx/issues/47))

- **Page themes for Visual mode: paper, sepia and dark.** The page background was hardcoded white, which is a poor answer for the majority of users who run a dark editor. Cycle it from the toolbar or set `showDocx.defaultPageTheme`. Dark inverts the rendered page and rotates the hue back, so colours stay recognizable; images, SVG and video are inverted a second time and keep their own colours. Printing and the PDF export are unaffected — they print what the document says. ([#37](https://github.com/showdocx/show-docx/issues/37))

- **Reading position, mode, zoom and page theme are remembered per document, across sessions.** They were kept only while the editor stayed open, which is fine for a short document and useless for the long specification this viewer is for. The 100 most recently opened documents are remembered. ([#38](https://github.com/showdocx/show-docx/issues/38))

- **Copy the document to the clipboard as Markdown or plain text**, from the toolbar or the Command Palette. Getting the content into an issue or a message was an export, a save dialog, a location, opening the file, selecting all, copying, and deleting the file. ([#39](https://github.com/showdocx/show-docx/issues/39))

- **`.docm`, `.dotx` and `.dotm` open alongside `.docx`.** All four are the same OOXML package, and corporate repositories are full of templates and forms. A macro is never executed: ShowDocx reads the document parts and never opens `vbaProject.bin`. ([#40](https://github.com/showdocx/show-docx/issues/40))

- **Fit to width and fit to page**, plus `Ctrl/Cmd` + wheel for continuous zoom. A fit is a mode rather than a one-shot action: resizing the panel refits the page instead of leaving it at the width the panel used to be. ([#41](https://github.com/showdocx/show-docx/issues/41))

- **`showDocx.exportLocation`**, which can write an export next to the document instead of asking every time. Anyone converting the same documents repeatedly was filling in an identical save dialog with no decision behind it. Writing over an existing file still asks first. ([#42](https://github.com/showdocx/show-docx/issues/42))

- **A document properties sidebar** — title, author, who last modified it, created and modified dates, revision, and what produced the file. A property the document does not state is left out rather than shown blank. ([#49](https://github.com/showdocx/show-docx/issues/49))

- **Pages, words and reading time in the status bar** while a document is open, and clicking it opens the properties. The page count is the pages the viewer actually rendered, falling back to what Word recorded — which is absent from documents written by anything else. ([#51](https://github.com/showdocx/show-docx/issues/51))

- **Extract Images**, which writes every picture in a document to a folder. The pictures are already stored in the package as ordinary files, so they are copied rather than decoded, and a picture stored twice is written once. ([#50](https://github.com/showdocx/show-docx/issues/50))

- **A page indicator** in Visual mode — which page is on screen, updated as you scroll, and a prompt to jump to another. Hidden in Text mode, which has no pages, rather than showing a number that means nothing there. ([#52](https://github.com/showdocx/show-docx/issues/52))

- **A right-click menu on selected text**: copy it, find it in this document, or find it in every Word document in the workspace. Every entry is a shortcut into something the viewer already did; "where else does this appear?" no longer means retyping the phrase into the find bar. With nothing selected the editor's own menu is left alone. ([#53](https://github.com/showdocx/show-docx/issues/53))

- **Markdown mirrors**, for reading document changes outside the editor. `git diff` and a pull request on GitHub both see a Word document as `Binary files differ`; a committed `.md` copy makes them readable. **ShowDocx: Write Markdown Mirrors** creates them, saying how many and where first, and `showDocx.markdownMirror: onChange` keeps existing ones current. ShowDocx never creates a mirror on its own — a viewer that quietly adds files to a repository is not one to trust. ([#48](https://github.com/showdocx/show-docx/issues/48))

### Changed

- The comments sidebar reads the document's own comments and tracked changes instead of walking the rendered page. It was empty in Text mode, which the README listed as a limitation but which reads as a bug — reviewing comments is often the reason a document is opened at all. Cards now carry the real author and date, say when a comment is resolved or is a reply, and show the text a deletion removed, which Text mode drops entirely. Following a card to its place still needs Visual mode, which is the only mode that renders anchors. ([#45](https://github.com/showdocx/show-docx/issues/45))

- The outline is built from the heading styles the document declares rather than from CSS class names containing "heading" or "title". The old guess both invented entries — a caption or a table-of-contents style counted — and missed real headings in documents whose styles are not named in English. Levels come from `w:outlineLvl`, from the canonical style name Word stores in English, or from the style a heading is based on. ([#46](https://github.com/showdocx/show-docx/issues/46))

- A hidden tab no longer keeps its document and rendered page in memory. `retainContextWhenHidden` was set on every panel, so memory grew with each open document for content nobody was looking at — VS Code's own documentation calls that overhead high. Returning to a tab now re-renders it, measured at about 190ms for a document of 4,000 paragraphs, and the reading position is restored either way. `showDocx.retainHiddenTabs` turns the old behaviour back on. ([#13](https://github.com/showdocx/show-docx/issues/13))

- Markdown now comes from one converter, whichever way it is asked for — exported, copied, or read by an agent. The export used mammoth's Markdown writer, which flattens a table into one paragraph per cell and escapes ordinary punctuation, so the same document had two different Markdown answers. Tables keep their rows now, and a hyphen stays a hyphen. Embedded images become a short placeholder rather than inlined base64.

### Fixed

- The viewer fills the height of the editor. The app shell declared three grid rows for four children, of which only two are ever in flow — the warnings panel is hidden until there is a warning, and the search bar is positioned outside the flow — so the document area took its content height and left the rest of the editor empty. A short document in Text mode showed this as a half-empty window with a sidebar that stopped partway down.

- The document is centred in the editor again. The viewport is a flex item and had no `flex` of its own, so it sized itself to a single page: on any window wider than one page the document sat against the left edge with the rest of the editor empty.

- Zooming past the width of the editor no longer puts the left margin of the page out of reach. Zoom scaled the page with a transform, which paints at a new size without changing the layout box, so the page overflowed equally in both directions and scrolling could not reach what had gone off to the left. It scales the layout box now, so every zoom level stays fully reachable.

- Reloading a document after it changes on disk no longer resets the reader's mode and zoom to the configured defaults. Word rewrites a file several times during one save, so this could throw away the view mid-read.

- Export as PDF now prints the page layout it renders on screen. It built the printable file from the semantic text view, so page breaks, headers, footers and page geometry were all discarded by the one command whose whole purpose is reproducing them. Starting the export from Text mode renders the page layout for it, and a document Visual mode cannot render still falls back to the text view. ([#34](https://github.com/showdocx/show-docx/issues/34))

- Visual mode uses the viewer's own page styling again. Its rules were written for the `docx` class `docx-preview` uses by default, but the renderer is configured with `showdocx-visual`, so none of them ever matched — including the print rule that breaks a page between sections.

## [1.1.1] - 2026-08-31

### Fixed

- Restored the `engines.vscode` range to `^1.85.0`. v1.1.0 raised it to `^1.93.0` with nothing requiring it, which hid the release from everyone on VS Code 1.85-1.92; they now receive it.
- The webview no longer hangs on "Receiving document..." when a chunked transfer loses a chunk or stalls. Failed transfers show the error state and its retry button.
- The comments sidebar shows one card per annotation with the real reviewer name, instead of a card per popover fragment attributed to "Reviewer".
- Changing any ShowDocx setting no longer resets the zoom level and render mode of every open document.
- The warning shown when Visual mode falls back to Text mode is no longer discarded before it is displayed.
- Search now matches phrases that span bold, italic or any other formatting change, instead of stopping at each run boundary.
- Search no longer reports matches inside content hidden from the reader, such as comment popovers.
- Search is debounced and capped at 2000 matches, so typing in a long document no longer blocks the UI on every keystroke.
- Text mode says when a document contains tracked changes, which mammoth renders as accepted.
- Ctrl/Cmd+P belongs to VS Code Quick Open again. Export as PDF is on Ctrl/Cmd+Alt+P and is rebindable.
- Command palette entries no longer show a doubled "ShowDocx: ShowDocx:" prefix.

### Changed

- macOS Extension Host tests run for real again. They had been failing since VS Code 1.110 renamed the macOS binary, hidden behind `continue-on-error`.
- In a restricted workspace ShowDocx no longer opens links a document points to, which is the restriction its `untrustedWorkspaces: limited` declaration had always claimed. Trust the workspace to enable them.

### Added

- A ShowDocx log channel and a **ShowDocx: Show Log** command. Error notifications now offer **Show Log**, and full diagnostic detail is written there rather than only to the webview console.

## [1.1.0] - 2026-08-23

### Added

- **In-Document Search**: Press `Ctrl/Cmd + F` or click the search button in the toolbar to find text, highlight matches, and navigate results in real-time.
- **Table of Contents / Outline Panel**: Collapsible outline sidebar that detects headings (`Title`, `Subtitle`, `Heading 1-6`) and jumps directly to sections.
- **Comments and Tracked Changes Sidebar**: Dedicated viewer panel for document notes, deletions, and insertions with reviewer counts.
- **Markdown & PDF Export**: Export clean Markdown (`.md`) via mammoth or print/save as PDF with print-optimized styles.
- New toolbar actions for Markdown, PDF, and sidebars, along with full VS Code keybinding and command contributions.

## [1.0.1] - 2026-06-17

### Fixed

- Declared support for VS Code Restricted Mode using the official `untrustedWorkspaces` manifest capability.

## [1.0.0] - 2026-06-11

### Added

- High-fidelity Visual mode powered by `docx-preview`.
- Theme-aware Text mode powered by `mammoth`.
- Sanitized standalone HTML export.
- Zoom controls from 25% to 400% with keyboard shortcuts.
- Persistent mode, zoom, and scroll state.
- Automatic reload when the source DOCX changes.
- Chunked transfer for large documents and a configurable 100 MB default limit.
- Loading progress, rendering warnings, retry UI, and user-friendly error states.
- Strict webview Content Security Policy and restricted external-link handling.
- Unit and VS Code Extension Host integration tests with generated DOCX fixtures.
- Cross-platform CI, VSIX packaging, and tag-based release workflows.
- Browser-level coverage for rendering, mode switching, zoom, export, printing, and chunked transfers.
- Validated automatic reloads that preserve the last valid preview when a file becomes unavailable or invalid.
- Public releases on GitHub and the Visual Studio Marketplace.

[Unreleased]: https://github.com/showdocx/show-docx/compare/v1.3.0...HEAD
[1.3.0]: https://github.com/showdocx/show-docx/compare/v1.2.4...v1.3.0
[1.2.4]: https://github.com/showdocx/show-docx/compare/v1.2.3...v1.2.4
[1.2.3]: https://github.com/showdocx/show-docx/compare/v1.2.2...v1.2.3
[1.2.2]: https://github.com/showdocx/show-docx/compare/v1.2.1...v1.2.2
[1.2.1]: https://github.com/showdocx/show-docx/compare/v1.2.0...v1.2.1
[1.2.0]: https://github.com/showdocx/show-docx/compare/v1.1.1...v1.2.0
[1.1.1]: https://github.com/showdocx/show-docx/compare/v1.1.0...v1.1.1
[1.1.0]: https://github.com/showdocx/show-docx/compare/v1.0.0...v1.1.0
[1.0.1]: https://github.com/showdocx/show-docx/releases
[1.0.0]: https://github.com/showdocx/show-docx/releases/tag/v1.0.0
