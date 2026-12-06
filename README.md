# dsh-document-io

An independent DSH plugin that adds PDF, DOCX, PPTX, XLSX, binary DOC/XLS/PPT and EPUB/AZW3/MOBI ebooks to unified `read` and `export`. Ordinary text/image calls delegate to the installed tools. `read_image` remains an earlier-call compatibility entry; new calls should use `read(..., view="image")`. Host packages are peers; the package contains no user configuration, credentials, model weights or second DSH runtime.

Development preview **0.11.3** for DSH **0.2.2-rc.5**, Node 22.19+, PDFium via `@embedpdf/engine-runtime` **3.4.0**. Another DSH release requires compatibility review. [Host registry compatibility](docs/known-limitations.md)

Node handles PDF, XLSX, ebooks, DOCX and PPTX. A single-slide text read opens the selected slide and its associated parts. The Word reader interprets OMML, EQ fields, MathType, Equation Editor and AxMath objects in DOCX. BMP previews are decoded in TypeScript, and WMF/EMF rasterization uses system GDI+ through an optional platform package on Windows x64 and ARM64. Binary DOC field inventory, bookmark preparation and original-story recovery run in the supervised Node Office worker. For XLS and PPT, Node validates the binary container and DSH Office (`ctx.officeKit`) normalizes it to OOXML. The shared Office service also supplies layout PDFs, worksheet grids and spreadsheet recalculation. Node PDFium renders physical PDF pages.

## Install in a DSH profile

Enable the profile's shared `office-kit` service for Office layout conversion, worksheet grids, formula recalculation and legacy Office normalization. Native XLSX, DOCX and PPTX text reads use the structured readers.

Install the same plugin package through DSH on each target machine. The package manager selects the matching Sharp and PDFium dependencies, and the host supplies OfficeKit. Sharp is loaded when an operation needs to inspect or encode an image. If its native library is unavailable, the plugin can still read document text, including PDF text through PDFium.
Build and verify the local package from a clean source checkout. The pack command prints the tarball path. Use that path with the native DSH plugin manager for the intended profile.

```powershell
npm run release -- pack
npm run test:install -- <tarball>
dsh plugin --profile document-dev add <tarball>
```

Create `document-dev` from an appropriate shipped DSH template before installing. Keep credentials and profile settings in DSH home. A production install should use the tarball recorded in the release manifest with its full source commit and SHA-256. Use the same tarball for local installation and any future npm publication. [Release procedure](docs/release.md)

Add `dsh-document-io` to the chosen profile's bundle list. The bundle inserts one `document-io` row. Settings are a separate patch, leaving all other plugin settings intact:

```yaml
- id: document-io
  config:
    maxInputBytes: 104857600
    maxDocumentPages: 200
    pdfTextTimeoutMs: 120000
```

Cache storage follows the calling session workspace. Set Office engine, font and conversion options on the shared `office-kit` service. Restart the target profile after changing dependencies or fonts so the service publishes a fresh generation. A missing service or capability produces an explicit backend error on the Office operation that needs it.

## Use

```text
read(file_path="report.pdf", offset=1, limit=200)
read(file_path="report.pdf", view="image", page=2)
read(file_path="report.pdf", view="text", page=2)
read(file_path="report.pdf", pattern="quarterly results", limit=20)
read(file_path="notes.docx")
read(file_path="notes.docx", view="outline")
read(file_path="book.epub", offset=1, limit=120)
read(file_path="book.azw3")
read(file_path="book.mobi")
read(file_path="slides.pptx", view="image", page=2)
read(file_path="budget.xlsx", sheet="预算", range="B3:F30", offset=1, limit=100)
read(file_path="archive.xls", sheet="Data", range="A1:D20")
read(file_path="archive.doc")
read(file_path="archive.ppt")
read(file_path="budget.xlsx", view="image", page=2)
read(file_path="budget.xlsx", view="image", sheet="预算", range="B3:F30")
export(file_path="report.pdf", format="markdown")
export(file_path="report.pdf", format="png", pages="1,3-5", output_dir="outputs/report-pages")
export(file_path="budget.xlsx", format="json", sheet="预算", range="A1:F30")
export(file_path="budget.xlsx", format="csv", sheet="预算", range="A1:F30")
export(file_path="book.epub", format="markdown")
```

### Ebooks

Native `.epub`, `.azw3` and `.mobi` reads use a Node worker. EPUB follows the package spine; MOBI6 follows its text/pagebreak sequence, and AZW3/KF8 follows reconstructed chapters. The reader preserves metadata, chapter source HTML, ruby readings, CSS evidence, lists, text and tables. Returned `docio://` references provide fixed line-window continuation, chapter navigation, embedded image attachments, extracted JSON and the reading source map. Image leaves support PNG export; selected table resources support CSV/TSV.

Ebook readings use `[note: …]` or `[note]` blocks for annotations, `_{…}` and `^{…}` for scripts, and `[small: …]` for local smaller-type runs. An `[image 3 "alt"]` occurrence uses `body/figures/3/image.png` under the resource root when its image is available. Chapter evidence carries the original CSS and markup. Offline HTML export preserves independent chapter DOM/CSS, internal links, original raster images and embedded fonts. Scripts and external resource loading are disabled, and missing source dependencies are recorded in `export-manifest.json`. PNG attachments normalize embedded assets; animated originals retain their full bytes in HTML export while image reads show their first frame. Reflowable ebooks have no fixed physical page selection. DRM-protected books are rejected. IDPF/Adobe font obfuscation is accepted only for declared font resources and reported separately. MathML keeps source markup and an explicitly unverified mathematical text projection. For supported document filenames, the host checks the source content before it selects a runtime.

Ebook dependencies use compatible version ranges in `package.json`; `package-lock.json` records the tested installation. Parser identity includes the installed implementations and read policy. An incompatible MOBI/KF8 raw-text adapter fails explicitly. Input, archive expansion, records, structure, output and execution time are bounded; the worker's V8 heap limit is not an operating-system RSS limit. See [ebook implementation](docs/modules/ebooks.md) for current behavior and limits.

`view` accepts `auto`, `text`, `image` and `outline`. Auto returns document reading text with actionable references, ordinary text as text, and ordinary images/image leaves as actual image blocks. Linked image pixels are not included in a text result. Reading an ordinary image as text does not start OCR. Positive `offset`/`limit` apply only to the selected text view; image calls reject them. `page` is a physical PDF page or source slide, not a text line or worksheet index. It excludes `sheet`/`range`. DOCX page-text mapping is unavailable; use its page image instead.

`pattern` searches the selected document reading for a literal phrase, folding case and compatibility character variants. It can match across one adjacent line break. `view="outline"` lists unit starts and headings available in the reading projection. PDF outlines list physical pages, and heading coverage in styled documents depends on the source styles. Read at a result's line number with the same path and selectors to see surrounding text. To continue search or outline, keep the original selectors and search pattern or view and use the footer's next offset and versioned `window.next.file_path`.

PDF `read` without `page` completes PDFium native extraction of every physical page in one task before returning its requested line window. Even `limit=1` waits for the complete result. Any valid first offset reads the same fixed text. The result is sealed with known total lines and complete processing coverage. `window.next` reads the cached text. Follow that complete call, including its `docio://` path. Page, byte or time budget failures reject the whole task. `pdfTextTimeoutMs` defaults to 120,000 ms and is also bounded by the total call deadline. Explicit `page` text reads complete only that selected page.

Each physical page begins with a generated `[page n]` marker, including covers, blank pages and pages without native text. This number matches `read(file_path="report.pdf", view="image", page=n)` and can differ from printed numbering. Original strings are retained separately; the reading projection escapes source lines that resemble reserved page markers and records generated/source provenance. Structured `pageSpans` and context identify the current page even when a window starts within its text. Host byte clipping preserves at least one complete line and its page context, or returns a budget error.

Raw page data follows PDFium's text order inside the physical page and applicable clip bounds. Character indices recover glyphs omitted by the range-text API where possible. Diagnostics flag uncertain Unicode mappings. In-page invisible OCR text remains readable. The reading view keeps the body line order and uses glyph positions to reorder a horizontal Chinese line when its glyphs share a baseline and form a continuous row. The source map records the affected raw character ranges. The reading view separates explicitly identified marginal text when supported by geometry, and decodes private-use characters when the source font and a locked symbol map support the mapping. It normalizes line breaks, expands tabs to four-column stops, escapes control characters and wraps long lines. A visual-only notice identifies a page with no usable native text. Use the physical page image to verify suspect extraction, tables, formulas, diagrams and layout. Page rendering runs independently. Complete processing describes extraction coverage, and the reading diagnostics report known text-layer losses.

The PDF reading projection can recover private-use characters from font-specific encoding tables or an embedded font program. For Identity-H/V CIDFontType2 fonts it follows the source character code through CIDToGIDMap to the glyph’s Unicode cmap entries or PostScript name. Embedded Type 1 encodings can supply a glyph name directly. DOCX resolves the declared embedded face for text, symbols, list markers and Office Math. Known symbol encodings include Webdings, Wingdings, Symbol and Zapf Dingbats. When mappings disagree, the reader selects the highest-ranked text and reports a `SYMBOL_PUA_CONFLICT` warning. Diagnostics preserve the original code point, the selected rule and competing readings. Characters with no usable mapping appear as `[U+XXXX]`. [Evidence ranking](docs/modules/math-readability.md#字体绑定符号)

Returned `docio://` leaves may be read or exported directly without another open/mount call. Their URI already selects the resource, so additional page/sheet/range selectors are rejected. Sheet names are exact, including spaces/case. Closed A1 rectangles and single cells are accepted; whole columns, named ranges and cross-sheet selections are not. Workbook reads use source-addressed records such as `A3="Header" B3=11{=A1*2} C3=FALSE`. Formula values come from saved caches. The workbook mount stores the catalog and resolves individual sheet and range readings lazily at canonical paths such as `sheets/s1/reading.txt` and `sheets/s1/ranges/A1-B2/reading.txt`; compact cell-record views use the sibling `grid.txt`. Range endpoints are uppercase and a single cell is represented as `A1-A1`. Full IR is available at the selection's `raw.json`, with `data.json`, `index.txt`, `diagnostics.txt` and `source-map.json` retaining audit and source evidence. Long cells show a recovery path such as `sheets/s1/cells/K17.json`, which can be read beneath the document root URI. Worksheet and range JSON are resolved from the frozen workbook on demand. For XLSX selections with formulas, the formula legend links to the selected leaf's `recalculated/` route. Reading that route recalculates a private copy and publishes a frozen result; export reads an already-published result. Original formulas and saved caches remain in cell details. Failures return an explicit error; document content is passed to the recalculation engine without a safety preflight. Subsequent reads of the returned URI reuse that result, including after service restart. The source workbook is never written back. Hidden sheets can be read explicitly. XLS values come from a labelled normalized XLSX artifact and can differ from original binary caches.

DOCX structural locations have unknown page count. PPT/PPTX image reads and PNG exports select source slides, including hidden slides. The converter receives a private copy when hidden slides need to be included in the layout PDF. The renderer verifies the page count against the source slide order. XLSX/XLS print-view calls require `page`, meaning the physical page of the generated print PDF. Engine-rendered values can differ from saved caches. The engine follows the workbook's saved print and visibility settings. Image calls save durable attachments and require an image-capable route. Worksheet region images are enabled by default on compatible runtimes. Set `enableWorksheetRangeImages: false` to disable them. An exact `sheet` and `range` can inspect a hidden or very hidden sheet and reveal hidden rows and columns inside the selection. The returned evidence records the source visibility.

Worksheet range images use the active DSH OfficeKit provider's `renderImages` capability when `enableWorksheetRangeImages` is enabled. The provider selects its platform engine. Both exact `sheet` and closed `range` are required and exclude `page`. The image route is `sheets/sN/ranges/A1-B2/image.png`, with uppercase normalized endpoints and a single cell represented as `A1-A1`. Evidence identifies the selected A1 range, PNG dimensions and render resolution. Distinct render materializations can be addressed under `renders/N/image.png`. Each request is limited to one image. Reduce the range if it exceeds that budget.

PDF native text has a single public representation, `pdf-document-text-v1`; there is no `detail` or `detailed` parameter. PPTX reads slide text, native tables, grouped text grids, supported charts and SmartArt directly from the package. Speaker notes, comments and slide furniture retain their own content layers. Word layout page readings use the text layer of the rendered PDF. Word reads use a source-anchored WordGraph and a shared projector for reading, local objects and exports. Symbols are decoded with explicit font evidence; formulas are admitted per source object. Uninterpreted content remains at its source position with issue and recovery resources. Views do not summarize, describe images, or edit Office files. Ordinary text mutation tools reject document extensions and binary-document aliases.

### Document addresses

All formats use filename aliases, such as `docio://report.pdf/pages/1/reading.txt`, `docio://slides.pptx/slides/1/figures/1/image.png`, and `docio://notes.docx/body/paragraphs/3/reading.txt`. The alias identifies the filesystem provider's target and execution world within the workspace. PDF aliases also use the session's source scope. Files with the same name are distinguished by their parent directory or a number. Unicode names remain visible. Spaces, URI delimiters and `!'()*` use percent encoding. Direct text and image reads use the same alias without selection or representation qualifiers. PDF page images and source-slide images use `pages/N/image.png` and `slides/N/image.png`. Worksheet selections resolve beneath canonical `sheets/sN/` routes. PDF page evidence uses `pages/1/source-map.json` and `pages/1/data.json`. Whole-document structure uses root `source-map.json` and `data.json`.

Document reads use a 16,384-byte default body target (`documentReadBytes`). Set `limit` for an explicit line count. The footer gives the next offset and versioned next path, or the selected reading's total line count at the end. A header identifies the resource root. Follow a relative marker by appending its path to that root.

With resource root `docio://slides.pptx/`, the figure marker `[figure slides/2/figures/1/image.png]` opens with `read(file_path="docio://slides.pptx/slides/2/figures/1/image.png", view="image")`. The full text of slide 2 is available at `docio://slides.pptx/slides/2/reading.txt`.

A top-level URI such as `docio://report.pdf/pages/1/reading.txt` opens the current page after the host reauthorizes the source. Continue the same reading with the returned `window.next.file_path` and `offset`; the path keeps the current alias address until a source-byte change is observed, then pins the selected version and line numbers.

Stable document mounts provide access to readings and their related evidence. Each public alias records incrementing integer content versions. Before the first observed source-byte change, default read addresses stay unversioned and omit `source.versionRoot`; explicit `/versions/N/` reads are pinned and include `source.versionRoot`. After the alias first observes a source-byte change, default reads return pinned version addresses such as `docio://report.pdf/versions/2/pages/1/image.png`. Explicit `/versions/N/` paths always select the saved version. `source.version` reports the integer version. After versioning begins, `source.versionRoot` is present on pinned reads, and `resourceUri` and `window.next.file_path` identify the selected version. The pageable `docio://report.pdf/versions` listing shows committed versions, their callable roots, and which version is current. It reads the authorized alias index without parsing document contents and does not consume a pending notice. Earlier versions remain readable with their saved content and line numbering when the source is still authorized. After a previously registered source's bytes change, the first successful read of the new current version puts `(Note: The document content has changed.)` on the first line of `<content>`, followed by `(List versions with file_path="docio://.../versions". Append /N to that URI to read version N.)` once for that alias. Later observed changes show the notice without repeating that guidance. Long aliases use their displayed URI in the guidance. Text, search, outline, and image reads share the notice, including `read(view="image")` and `read_image`; it is recorded per alias and observed change, survives restart, and is not consumed by exports, historical-version reads, or failed reads. Initial registration and recipe-only changes do not produce the notice. Continuation uses `offset` and the path in `window.next.file_path`.

### Word source resources

For Word, read `index.txt` for stories/objects, `issues.txt` for the complete ledger, and `source-map.json` for source provenance. `layout/index.txt` discovers actual rendered pages without requiring an unknown page number; `layout/pages/1/image.png` returns pixels. Append a body marker path to the resource root. For example, `[image body/pictures/1/image.png]` opens a saved image and `[drawing not rendered body/opaque/1/recovery.txt]` opens drawing evidence. Short textboxes and notes appear inline, such as `[textbox: A]` and `[footnote 5: Source citation]`. Other notes link to their own reading, such as `[footnote 5 footnotes/5/reading.txt]`. Saved previews are offered for validated images. Layout is renderer evidence with unknown source-object page mapping and unverified visual fidelity. Font and field-evaluation warnings accompany images and exports.

Word's `review/reading.txt` view labels excluded text from the source graph. `review/changes.json` gives its source properties and object paths. A body marker such as `[hidden body/texts/2/data.json]` opens the corresponding source evidence. DOC retains an original binary inventory and normalized OOXML provenance. `normalization/report.json` is available when normalization fails. Note and comment URIs use the source definition's `w:id`.

Text, Markdown, HTML and JSON exports that include restored original DOC equations carry `original-field-bindings.json`. It records the selected equations' original field identities, bookmark boundaries, normalized locations and source hashes, without private preparation paths. Local exports include only their selected objects' bindings. This source-position evidence does not establish mathematical correctness or overall conversion fidelity; unmapped original fields remain outside these bindings.

The Word reading thread converts Office Math (OMML) into LaTeX and exposes the source XML and a recursive text reading. It interprets supported EQ fields directly from their instructions and character styles. The same thread decodes MathType and Equation Editor objects from Equation Native streams and AxMath objects from Contents streams. Equation resources expose `latex.txt` for supported formulas. Partial readings mark unsupported structures and retain source diagnostics and any saved preview. The LaTeX fragments target amsmath, amssymb and unicode-math with a Unicode TeX engine. [Word equation resources](docs/modules/word-source-graph.md)

For model image reads, DocIO submits verified, uncropped PNG, JPEG, WebP and GIF objects to the DSH attachment service with their original bytes and MIME type when the service accepts the format. DSH validates and normalizes the attachment and prepares the image for the selected model. The stored attachment and the provider request can consequently have a different format, size or frame count. A slide or Word picture with a document crop is rendered to its visible area. Rendered PDF pages and worksheet views are delivered as encoded images. An explicit PNG export writes PNG bytes independently of the model route.

### Export files

`export` accepts `file_path`, required `format` (`text`, `markdown`, `html`, `json`, `csv`, `tsv`, `png`, or `source` for native Word paths and original/source.xml resources), optional `output_dir`, `pages`, `sheet`, `range` and `include_assets`. It works without a prior read. Each call creates one new directory bundle. The result includes `bundle.directory`, `bundle.manifestPath`, a bounded payload file list and coverage/alerts; `manifest.json` records selection, representation, hashes and missing assets. `payloadBytes` excludes the manifest; `totalBytes` and `fileCount` include it. The manifest is the completion record. Directory publication itself is not claimed to be atomic. The tool returns neither full exported content nor model attachments, so PNG export does not require an image-capable model route.

Text exports preserve selected reading content without the tool envelope and displayed line numbers; Word exports expand bounded cell previews, retain source diagnostics and include an export source map. Native PDF text/portable export completes all physical pages unless pages are selected; `pages` or a returned page URI can select physical PDF pages. Word ordinary JSON is `word-reading-v1` with directly consumable `text`, block semantics and audit-file links; explicit JSON resource exports retain the selected source evidence. PDF JSON is `pdf-native-text-v1`, with each page's original `text` excluding generated markers. Text preserves page markers, Markdown uses a safe text fence and HTML an escaped `<pre>`; `reading.txt`, `page-index.json` and `source-map.json` describe the projection. PDF `include_assets` defaults to false; explicitly included page images are evidence, not semantic figure extraction. PDF native text provides no table structure for CSV/TSV. Word Markdown/HTML preserve headings, list markers and tables, with saved previews at their source positions. Text/Markdown/HTML localize generated references into `assets/` and `evidence/`. Move the whole directory to retain those references. `include_assets` applies to text/markdown/html/json; Word text and Markdown/HTML default to true, while JSON and other text formats default to false. `assets.json` records copied files and unavailable sources; failed previews remain visible diagnostics. Word source maps declare their text carrier with `textFile/textField`; HTML/Markdown include `reading.txt` for those coordinates. Every Word format includes issues and coverage sidecars.

CSV/TSV export requires exactly one available worksheet/range or a returned table resource URI. It preserves stored values with proper delimiter quoting and includes `semantics.json` for formulas/caches, precision and merged-cell semantics. It never recalculates formulas or rewrites strings beginning with formula characters; spreadsheet applications may interpret such strings on opening.

PNG document exports require explicit `pages`, such as `"1,3-5"` or `"all"`. Image leaves already select their image. Enabled worksheet-grid exports require both `sheet` and `range`, exclude `pages`, and retain the existing one-image capability limits. Resolution is deployment-controlled; configured pixel/byte limits may reduce actual dimensions. PNG bytes come directly from rendering, before attachment normalization. The public tool has no per-call `dpi` or `overwrite` option.

An omitted `output_dir` creates `.agents/docio/export/<document>-<unique-id>/` in the calling DSH session workspace. Relative output directories use that workspace; absolute directories are accepted subject to write policy. An explicit directory must not exist; bundles never merge into or overwrite it. Source documents and private cache/resource paths cannot be replaced. Required-artifact failures do not return successful bundles; incomplete leftovers are reported if owned cleanup cannot finish. Export currently requires the tested local DSH filesystem provider. Unsupported provider compositions fail explicitly because the host has no public binary-write API.

## Diagnostics and boundaries

```powershell
docio doctor
```

Run `docio doctor` from the installed package. It extracts text from a generated binary DOC, reads sample presentations and workbook formulas, and exercises PDF text extraction and rendering. On Windows x64 and ARM64 it checks metafile pixels. Office layout, normalization and recalculation are checked inside the target DSH Host.

The Node workers receive an allowlist of environment variables and read snapshots and artifacts under the supervised job directory.

Legacy input inspection identifies the Office container and reports recoverable container defects. Word content, OLE objects, controls, VBA storage and external resource records do not trigger a docio content-policy rejection. Actual container/record parsing failures, encryption and resource-budget failures remain explicit errors; the original source and available reading fallbacks remain traceable.

Some applications tolerate incomplete padding in a legacy CFB container. For version 3 only, document-io can prepare a conversion copy after proving the complete FAT/DIFAT, directory, MiniFAT and live-stream allocation graph is intact and uniquely owned. Missing bytes must fall strictly after the declared end of the final stream, in an otherwise intact terminal sector. Only that unused padding is appended as zero bytes; source bytes and every declared stream remain unchanged. Metadata truncation, missing live bytes, cyclic/shared chains, undeclared allocations and unproven layouts are refused. Results report the padding repair, and internal manifests retain separate source/prepared hashes. The prepared copy must still pass every normal resource check.

Workbook packages sometimes retain unused relationship entries after a sheet or producer extension is removed. An absent workbook-level worksheet or nonstandard extension target is tolerated with a warning only when its relationship ID is not referenced anywhere in `workbook.xml`. Referenced missing targets, required implicit relationships such as styles/shared strings/themes, root package relationships, external resources and paths escaping the package remain subject to their existing checks. The original ZIP and worksheet data are not rewritten.

Rejection categories are separate from conversion bugs: malformed required package structure, configured input/page/cell/byte/time limits, unsupported active resources and unverified legacy object structures have explicit boundaries. An arbitrary parser crash, inconsistent output or unknown backend error is not considered an expected limitation merely because a tool returned an error. Known fixed backend diagnostics are translated into safe, specific explanations; unknown native messages are withheld instead of exposing document text or private paths.

`DOCUMENT_BACKEND_UNAVAILABLE` requires dependency or renderer setup; `DOCUMENT_PAGE_REQUIRED` asks for a page; `DOCUMENT_SOURCE_CHANGED`/`DOCUMENT_RESOURCE_SOURCE_CHANGED` or `DOCUMENT_BACKEND_CHANGED` requires a fresh representation; `DOCUMENT_PROCESS_ISOLATION_UNAVAILABLE` explains the Office restriction. Resource diagnostics use `retryClass` to distinguish `after-capacity` (wait for the current work) from `changed-request` (change selection or use a provided recovery route); do not blindly repeat a blocked/no-progress continuation. Errors do not return successful empty documents. Partial/timed-out parser conversions retire their worker before queued work can reuse it. Caller cancellation takes precedence over late results.

## Cache, upgrade and uninstall

The plugin loads the compiled ESM entry from `dist/index.js`. Text readings preserve literal characters such as `&`, `<`, `>` and source entity text. Model output uses numbered lines inside a native read envelope, with display controls escaped. HTML and Markdown exports apply their own markup encoding.

The plugin uses the calling session's absolute workspace. Under `.agents/docio/`, `cache/host-<pid>-<random>/` holds temporary jobs, `resources-v7/` holds registered aliases, private content versions, source snapshots and frozen leaves, and `export/` holds default export bundles. Unloading the plugin removes its temporary cache. After a restart, the host reauthorizes the source before opening a registered resource. Removing the registry invalidates its aliases and evidence URIs. Export bundles are independent files, and DSH manages saved attachments.

Disable or remove the `document-io` row and bundle, restart the target profile, then remove its dependency. Original inherited tools recover. Restore only the backed-up plugin-owned configuration entries.

Before publishing, review the packaged files and licenses of distributed dependencies. Rerun the exact-version compatibility and backend tests and validate the live UI and model.

## Standalone development

In a source checkout of this plugin, `npm ci --ignore-scripts` installs the declared host peers and exact-version test dependencies. Node source lives in `src/**/*.ts`, with `strict` and `noUncheckedIndexedAccess`, ES2022 and NodeNext ESM. Source imports retain `.js` extensions so emitted imports resolve normally. Build output includes JavaScript, declarations and the JSON contract files in `dist/`.

```powershell
npm run typecheck
npm run build
npm test
npm run test:package
# Or run the combined Node validation:
npm run check
```

`typecheck` also compiles domain contract examples with invalid variants marked by `@ts-expect-error`. `build` aliases `build:prod`: TypeScript checks and declarations plus esbuild 0.28.2 bundle/minify of first-party Host and CLI code, with third-party packages external. It writes a standalone package to `.local/production/package` and a hashed build inventory, bundle metafile and source maps alongside it. Maps stay outside the tarball. `build:dev` emits modular ESM and source maps into `dist`. `dev` watches TypeScript and JSON contracts. `npm test` and `test:unit` rebuild development modules before testing. `test:build` checks production construction from an isolated checkout without development output. The runtime package contains compiled JavaScript and declarations, JSON schemas, symbol tables, the DSH patch, README and license notices.

For a local corpus, run `npm run build:dev`, then `npm run test:corpus -- --input <directory> --workspace <workspace> --output <audit-directory>`. This uses the installed DSH `0.2.2-rc.5` runtime or an explicit `DSH_RUNTIME_ROOT`. The audit exercises unified `read`, exact continuation calls, text/Markdown/HTML/JSON/PNG export and workbook selection and range images. A full run selects `pages="all"` unless `--image-pages` chooses a subset. `--smoke` selects an 80-line root window, at most one continuation, PDF exports on page 1 and PNG page 1. Full continuation is capped at 512 windows and stops on repeated no progress. [Corpus modes](docs/modules/development-and-packaging.md#语料审计)

Audit JSON records source/code hashes, operation summaries, bundle hashes and unchanged-source checks; reading bodies are not copied into audit metadata. Policy refusals are classified separately from parser failures; other failures start as `unreviewed`. A timed-out structural parse blocks dependent serializers in that run. `--only PDF-001,DOC-001` selects IDs from a fixed inventory; `--resume` accepts v5 reports and replaces selected results while preserving each result's code fingerprint. Session attachments remain under DSH home; audit artifacts stay in the chosen workspace. Private corpus documents and generated reports must not be added to package fixtures. Synthetic contracts, backend integration, corpus smoke and runner parameter tests do not establish real external-model or Web UI end-to-end success; those checks must be reported separately.

For a document, `read_image` uses the same selection, evidence label and durable attachment as `read(view="image")`. The export result shows the destination, primary file when available, payload paths and manifest.
