# dsh-document-io

An independent DSH plugin that adds PDF, DOCX, PPTX, XLSX, binary DOC/XLS/PPT and EPUB/AZW3/MOBI ebooks to unified `read` and `export`. Ordinary text/image calls delegate to the installed tools. `read_image` remains an earlier-call compatibility entry; new calls should use `read(..., view="image")`. Host packages are peers; the package contains no user configuration, credentials, model weights or second DSH runtime.

Development preview **0.11.3** for DSH **0.2.2-rc.5**, Node 22.19+, PDFium via `@embedpdf/engine-runtime` **3.4.0**, CPython **3.12–3.14**, lxml **6.1.3** and python-pptx **1.0.2**. Python dependencies are frozen in `worker/uv.lock`. Another DSH release requires compatibility review. [Host registry compatibility](docs/known-limitations.md)

Native PDF, XLSX, ebook and DOCX reading run on Node. DOCX text, Office Math (OMML), EQ fields and their text exports work before Python setup. Reading embedded OLE objects or rendering a BMP, WMF or EMF preview uses the verified Python environment. Original PDF text and image reads, PNG exports, and text exports with optional page images work independently of Python setup and the shared Office service. One Node PDFium worker draws physical pages from original PDFs, Word layout PDFs, presentation layout PDFs and workbook print PDFs. The shared DSH Office service (`ctx.officeKit`) supplies the Office layout PDFs, draws selected worksheet grids and handles XLSX recalculation and legacy Office normalization. XLSX text, Markdown, HTML, JSON, CSV and TSV exports also work before Python setup.

## Prepare the profile environment

Use the `docio` executable supplied by the installed package. The CLI and DSH GUI share one initialization manager, state store and profile binding. The profile is the exact directory name under `<DSH_HOME>/profiles`; `--home` selects the DSH home root, and otherwise defaults to `DSH_HOME` or `~/.dsh`.

```powershell
docio status --profile document-dev
docio setup --profile document-dev --python C:/Python312/python.exe --uv C:/tools/uv.exe
docio setup --profile document-dev --python C:/Python312/python.exe --uv C:/tools/uv.exe --yes
```

`setup` first displays a plan and requires `--yes` to execute it. Both runtime sources require an explicit choice; omitted choices display discovered candidates. `--download-python` and `--download-uv` select private, verified upstream downloads instead of existing paths. These flags permit only the downloads included in the plan; downloading starts only with `--yes`. `--proxy URL` and `--offline` configure the preparation operation. `status` reads local state without installing resources. `--advanced` includes local paths in CLI output; credentials in URLs are omitted.

Preparation installs the locked production Python dependencies into an owned, versioned private environment and binds it to the selected profile after verification. Existing Python and uv executables are source choices, and libraries are installed in the private environment. PDF text and page image readiness is checked by a separate Node process. Ctrl+C explicitly cancels preparation and waits for the owned operation to finish before exit. `scripts/setup.py` prints the migration instructions and exits.

Enable the profile's shared `office-kit` service for Office layout conversion, worksheet grids, formula recalculation and legacy Office normalization. Native XLSX, DOCX and PPTX text reads use the structured readers.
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

The verified profile binding supplies the Python worker interpreter. Initialization records the selected Python and uv sources. Cache storage follows the calling session workspace. Set Office engine, font and conversion options on the shared `office-kit` service. Restart the target profile after changing dependencies or fonts so the service publishes a fresh generation. A missing service or capability produces an explicit backend error on the Office operation that needs it.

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

Native `.epub`, `.azw3` and `.mobi` reads use a Node worker without a Python setup binding. EPUB follows the package spine; MOBI6 follows its text/pagebreak sequence, and AZW3/KF8 follows reconstructed chapters. The reader preserves metadata, chapter source HTML, ruby readings, CSS evidence, lists, text and tables. Returned `docio://` references provide fixed line-window continuation, chapter navigation, embedded image attachments, extracted JSON and the reading source map. Image leaves support PNG export; selected table resources support CSV/TSV.

Ebook readings use `[note: …]` or `[note]` blocks for annotations, `_{…}` and `^{…}` for scripts, and `[small: …]` for local smaller-type runs. An `[image 3 "alt"]` occurrence uses `body/figures/3/image.png` under the resource root when its image is available. Chapter evidence carries the original CSS and markup. Offline HTML export preserves independent chapter DOM/CSS, internal links, original raster images and embedded fonts. Scripts and external resource loading are disabled, and missing source dependencies are recorded in `export-manifest.json`. PNG attachments normalize embedded assets; animated originals retain their full bytes in HTML export while image reads show their first frame. Reflowable ebooks have no fixed physical page selection. DRM-protected books are rejected. IDPF/Adobe font obfuscation is accepted only for declared font resources and reported separately. MathML keeps source markup and an explicitly unverified mathematical text projection. For supported document filenames, the host checks the source content before it selects a runtime.

Ebook dependencies use compatible version ranges in `package.json`; `package-lock.json` records the tested installation. Parser identity includes the installed implementations and read policy. An incompatible MOBI/KF8 raw-text adapter fails explicitly. Input, archive expansion, records, structure, output and execution time are bounded; the worker's V8 heap limit is not an operating-system RSS limit. See [ebook implementation](docs/modules/ebooks.md) for current behavior and limits.

`view` accepts `auto`, `text`, `image` and `outline`. Auto returns document reading text with actionable references, ordinary text as text, and ordinary images/image leaves as actual image blocks. Linked image pixels are not included in a text result. Reading an ordinary image as text does not start OCR. Positive `offset`/`limit` apply only to the selected text view; image calls reject them. `page` is a physical PDF page or source slide, not a text line or worksheet index. It excludes `sheet`/`range`. DOCX page-text mapping is unavailable; use its page image instead.

`pattern` searches the selected document reading for a literal phrase, folding case and compatibility character variants. It can match across one adjacent line break. `view="outline"` lists unit starts and headings available in the reading projection. PDF outlines list physical pages, and heading coverage in styled documents depends on the source styles. Read at a result's line number with the same path and selectors to see surrounding text. To continue search or outline, keep the original selectors and search pattern or view and use the footer's next offset. The canonical result also carries the revision cursor.

PDF `read` without `page` completes PDFium native extraction of every physical page in one task before returning its requested line window. Even `limit=1` waits for the complete result. Any valid first offset reads the same fixed text. The result is sealed with known total lines and complete processing coverage. `window.next` reads the cached text. Follow that complete call, including its `docio://` path. Page, byte or time budget failures reject the whole task. `pdfTextTimeoutMs` defaults to 120,000 ms and is also bounded by the total call deadline. Explicit `page` text reads complete only that selected page.

Each physical page begins with a generated `[page n]` marker, including covers, blank pages and pages without native text. This number matches `read(file_path="report.pdf", view="image", page=n)` and can differ from printed numbering. Original strings are retained separately; the reading projection escapes source lines that resemble reserved page markers and records generated/source provenance. Structured `pageSpans` and context identify the current page even when a window starts within its text. Host byte clipping preserves at least one complete line and its page context, or returns a budget error.

Raw page data follows PDFium's text order inside the physical page and applicable clip bounds. Character indices recover glyphs omitted by the range-text API where possible. Diagnostics flag uncertain Unicode mappings. In-page invisible OCR text remains readable. The reading view keeps the body line order and uses glyph positions to reorder a horizontal Chinese line when its glyphs share a baseline and form a continuous row. The source map records the affected raw character ranges. The reading view separates explicitly identified marginal text when supported by geometry, and decodes private-use characters when the source font and a locked symbol map support the mapping. It normalizes line breaks, expands tabs to four-column stops, escapes control characters and wraps long lines. A visual-only notice identifies a page with no usable native text. Use the physical page image to verify suspect extraction, tables, formulas, diagrams and layout. Page rendering runs independently. Complete processing describes extraction coverage, and the reading diagnostics report known text-layer losses.

When native text contains private-use characters (PUA), the reading projection can decode them through the same locked Symbol/Wingdings tables used by Word. Admission requires exact whole-page span-text alignment, an allowlisted declared font and matching font evidence; embedded font names are checked when available. Raw strings remain unchanged. Diagnostics and source maps retain the original codepoint, UTF-16 source offset, font identity and mapping table version/hash. Unknown fonts, ambiguous evidence and unmapped glyph fragments remain literal PUA with image guidance. This character mapping does not reconstruct formulas or independently verify glyph appearance.

Returned `docio://` leaves may be read or exported directly without another open/mount call. Their URI already selects the resource, so additional page/sheet/range selectors are rejected. Sheet names are exact, including spaces/case. Closed A1 rectangles and single cells are accepted; whole columns, named ranges and cross-sheet selections are not. Workbook reads use source-addressed records such as `A3="Header" B3=11{=A1*2} C3=FALSE`. Formula values come from saved caches. Long cells show a recovery path such as `sheets/s1/cells/K17.json`, which can be read beneath the document root URI. Worksheet and range JSON are resolved from the frozen workbook on demand. For XLSX selections with formulas, the formula legend shows the relative `?recalculate=true` route. The query recalculates a private copy and returns a frozen `recalculated/` resource. Original formulas and saved caches remain in cell details. Failures return an explicit error; document content is passed to the recalculation engine without a safety preflight. Subsequent reads of the returned URI reuse that result, including after service restart. The source workbook is never written back. Hidden sheets can be read explicitly. XLS values come from a labelled normalized XLSX artifact and can differ from original binary caches.

DOCX structural locations have unknown page count. PPT/PPTX image reads and PNG exports select source slides, including hidden slides. The converter receives a private copy when hidden slides need to be included in the layout PDF. The renderer verifies the page count against the source slide order. XLSX/XLS print-view calls require `page`, meaning the physical page of the generated print PDF. Engine-rendered values can differ from saved caches. The engine follows the workbook's saved print and visibility settings. Image calls save durable attachments and require an image-capable route. Worksheet region images are enabled by default on compatible runtimes. Set `enableWorksheetRangeImages: false` to disable them. An exact `sheet` and `range` can inspect a hidden or very hidden sheet and reveal hidden rows and columns inside the selection. The returned evidence records the source visibility.

Worksheet range images require the shared Office provider's image capability and a Windows or Linux x64 DSH Host running stable Node 24.15.0 or later. Both exact `sheet` and closed `range` are required and exclude `page`. Evidence identifies the selected A1 range, PNG dimensions and render resolution. Each request is limited to one image. Reduce the range if it exceeds that budget.

PDF native text has a single public representation, `pdf-document-text-v1`; there is no `detail` or `detailed` parameter. PPTX reads slide text, native tables, grouped text grids, supported charts and SmartArt directly from the package. Speaker notes, comments and slide furniture retain their own content layers. Word layout page readings use the text layer of the rendered PDF. Word reads use a source-anchored WordGraph and a shared projector for reading, local objects and exports. Symbols are decoded with explicit font evidence; formulas are admitted per source object. Uninterpreted content remains at its source position with issue and recovery resources. Views do not summarize, describe images, or edit Office files. Ordinary text mutation tools reject document extensions and binary-document aliases.

### Word source resources

All formats use filename aliases, such as `docio://report.pdf/pages/1/reading.txt`, `docio://slides.pptx/slides/1/figures/1/image.png`, and `docio://notes.docx/body/paragraphs/3/reading.txt`. Unicode names remain visible; spaces, URI delimiters and `!'()*` are percent-encoded, so a docio URI contains no parenthesis. Workbook selections and independent image representations have descriptive alias qualifiers; collisions use a parent directory or numeric suffix. PDF page evidence uses `pages/1/source-map.json` and `pages/1/data.json`; whole-document structure uses root `source-map.json` and `data.json`. Non-Word aliases retain their frozen selection and source revision. Follow the returned URI to select that representation.

For Word, read `index.txt` for stories/objects, `issues.txt` for the complete ledger, and `source-map.json` for source provenance. `layout/index.txt` discovers actual rendered pages without requiring an unknown page number; `layout/pages/1/image.png` returns pixels. Append a body marker path to the resource root. For example, `[image body/pictures/1/preview.png]` opens a saved image and `[drawing not rendered body/opaque/1/recovery.txt]` opens drawing evidence. Short textboxes and notes appear inline, such as `[textbox: A]` and `[footnote 5: Source citation]`. Other notes link to their own reading, such as `[footnote 5 footnotes/5/reading.txt]`. Saved previews are offered for validated images. Layout is renderer evidence with unknown source-object page mapping and unverified visual fidelity. Font and field-evaluation warnings accompany images and exports.

Word's `review/reading.txt` view labels excluded text from the source graph. `review/changes.json` gives its source properties and object paths. A body marker such as `[hidden body/texts/2/data.json]` opens the corresponding source evidence.

Document reads use a 16,384-byte default body target (`documentReadBytes`). Set `limit` for an explicit line count. The footer gives the next offset and cursor, or the selected reading's total line count at the end. A header identifies the resource root. Follow a relative marker by appending its path to that root.

With resource root `docio://slides.pptx/`, the figure marker `[figure slides/2/figures/1/image.png]` opens with `read(file_path="docio://slides.pptx/slides/2/figures/1/image.png", view="image")`. The full text of slide 2 is available at `docio://slides.pptx/slides/2/reading.txt`.

Every text window of every format returns a `cursor` revision token, also inside `window.next`. Pass it unchanged with the next `offset`, either on the original path or on the docio URI; when the file or its reading changed, the read fails with `DOCUMENT_RESOURCE_SOURCE_CHANGED` instead of returning shifted lines. Bare Word aliases select current content after provider authorization. Storage uses `resources-v7`; earlier plugin resource stores and Word URI/cache representations are not migrated. DOC retains an original binary inventory and normalized OOXML provenance; `normalization/report.json` is available when normalization fails. Source w:id values in note/comment URIs identify definitions, not printed note numbers.

Text, Markdown, HTML and JSON exports that include restored original DOC equations carry `original-field-bindings.json`. It records the selected equations' original field identities, bookmark boundaries, normalized locations and source hashes, without private preparation paths. Local exports include only their selected objects' bindings. This source-position evidence does not establish mathematical correctness or overall conversion fidelity; unmapped original fields remain outside these bindings.

The Word reading thread converts Office Math (OMML) into LaTeX and exposes the source XML and a recursive text reading. It interprets supported EQ fields directly from their instructions and character styles. The Python worker decodes supported MathType and Equation Editor objects from their saved Equation Native streams. Equation resources expose `latex.txt` for supported formulas. Partial readings mark unsupported structures and retain source diagnostics and any saved preview. The LaTeX fragments target amsmath, amssymb and unicode-math with a Unicode TeX engine. [Word equation resources](docs/modules/word-source-graph.md)

Presentation figures use the slide's embedded image part and cropping information. The parser writes PNG files and a manifest that identifies each occurrence, including repeated images. The host validates each image before publishing its resource. If the picture cannot be extracted within the configured budgets, its reading marker points to the slide image when available.

### Export files

`export` accepts `file_path`, required `format` (`text`, `markdown`, `html`, `json`, `csv`, `tsv`, `png`, or `source` for native Word paths and original/source.xml resources), optional `output_dir`, `pages`, `sheet`, `range` and `include_assets`. It works without a prior read. Each call creates one new directory bundle. The result includes `bundle.directory`, `bundle.manifestPath`, a bounded payload file list and coverage/alerts; `manifest.json` records selection, representation, hashes and missing assets. `payloadBytes` excludes the manifest; `totalBytes` and `fileCount` include it. The manifest is the completion record. Directory publication itself is not claimed to be atomic. The tool returns neither full exported content nor model attachments, so PNG export does not require an image-capable model route.

Text exports preserve selected reading content without the tool envelope and displayed line numbers; Word exports expand bounded cell previews, retain source diagnostics and include an export source map. Native PDF text/portable export completes all physical pages unless pages are selected; `pages` or a returned page URI can select physical PDF pages. Word ordinary JSON is `word-reading-v1` with directly consumable `text`, block semantics and audit-file links; explicit JSON resource exports retain the selected source evidence. PDF JSON is `pdf-native-text-v1`, with each page's original `text` excluding generated markers. Text preserves page markers, Markdown uses a safe text fence and HTML an escaped `<pre>`; `reading.txt`, `page-index.json` and `source-map.json` describe the projection. PDF `include_assets` defaults to false; explicitly included page images are evidence, not semantic figure extraction. PDF native text provides no table structure for CSV/TSV. Word Markdown/HTML preserve headings, list markers and tables, with saved previews at their source positions. Text/Markdown/HTML localize generated references into `assets/` and `evidence/`. Move the whole directory to retain those references. `include_assets` applies to text/markdown/html/json; Word text and Markdown/HTML default to true, while JSON and other text formats default to false. `assets.json` records copied files and unavailable sources; failed previews remain visible diagnostics. Word source maps declare their text carrier with `textFile/textField`; HTML/Markdown include `reading.txt` for those coordinates. Every Word format includes issues and coverage sidecars.

CSV/TSV export requires exactly one available worksheet/range or a returned table resource URI. It preserves stored values with proper delimiter quoting and includes `semantics.json` for formulas/caches, precision and merged-cell semantics. It never recalculates formulas or rewrites strings beginning with formula characters; spreadsheet applications may interpret such strings on opening.

PNG document exports require explicit `pages`, such as `"1,3-5"` or `"all"`. Image leaves already select their image. Enabled worksheet-grid exports require both `sheet` and `range`, exclude `pages`, and retain the existing one-image capability limits. Resolution is deployment-controlled; configured pixel/byte limits may reduce actual dimensions. PNG bytes come directly from rendering, before attachment normalization. The public tool has no per-call `dpi` or `overwrite` option.

An omitted `output_dir` creates `.agents/docio/export/<document>-<unique-id>/` in the calling DSH session workspace. Relative output directories use that workspace; absolute directories are accepted subject to write policy. An explicit directory must not exist; bundles never merge into or overwrite it. Source documents and private cache/resource paths cannot be replaced. Required-artifact failures do not return successful bundles; incomplete leftovers are reported if owned cleanup cannot finish. Export currently requires the tested local DSH filesystem provider. Unsupported provider compositions fail explicitly because the host has no public binary-write API.

## Diagnostics and boundaries

```powershell
docio doctor --profile document-dev
```

Run doctor from an installed package with DSH peers available. Use `--profile NAME` to select the same private binding as the GUI and `--home PATH` to select its DSH home root. Doctor reports `pdfText` and `pdfRender` through Node PDFium, structured and workbook backends, and synthetic workbook and PDF checks. With no verified Python binding, doctor still runs the Node checks and reports setup requirements for Python capabilities. The Office section identifies capabilities to check inside the target DSH Host. The report describes the CLI runtime and any selected private environment.

Runtime model downloads and remote services are disabled. Worker environment variables are allowlisted; Python networking/DNS is denied. Office conversion receives a read-only snapshot with original document content. Docio performs no document security preflight or active-content sanitization and needs no trusted-input opt-in; users are responsible for the safety of their documents. Format identification, resource budgets, source freshness, cancellation and output validation still apply. Native libraries run without an OS sandbox. Synthetic region/backend checks do not establish live Web UI, real model delivery or font-refresh fidelity.

Legacy input inspection identifies the Office container and reports recoverable container defects. Word content, OLE objects, controls, VBA storage and external resource records do not trigger a docio content-policy rejection. Actual container/record parsing failures, encryption and resource-budget failures remain explicit errors; the original source and available reading fallbacks remain traceable.

Some applications tolerate incomplete padding in a legacy CFB container. For version 3 only, document-io can prepare a conversion copy after proving the complete FAT/DIFAT, directory, MiniFAT and live-stream allocation graph is intact and uniquely owned. Missing bytes must fall strictly after the declared end of the final stream, in an otherwise intact terminal sector. Only that unused padding is appended as zero bytes; source bytes and every declared stream remain unchanged. Metadata truncation, missing live bytes, cyclic/shared chains, undeclared allocations and unproven layouts are refused. Results report the padding repair, and internal manifests retain separate source/prepared hashes. The prepared copy must still pass every normal resource check.

Workbook packages sometimes retain unused relationship entries after a sheet or producer extension is removed. An absent workbook-level worksheet or nonstandard extension target is tolerated with a warning only when its relationship ID is not referenced anywhere in `workbook.xml`. Referenced missing targets, required implicit relationships such as styles/shared strings/themes, root package relationships, external resources and paths escaping the package remain subject to their existing checks. The original ZIP and worksheet data are not rewritten.

Rejection categories are separate from conversion bugs: malformed required package structure, configured input/page/cell/byte/time limits, unsupported active resources and unverified legacy object structures have explicit boundaries. An arbitrary parser crash, inconsistent output or unknown backend error is not considered an expected limitation merely because a tool returned an error. Known fixed backend diagnostics are translated into safe, specific explanations; unknown native messages are withheld instead of exposing document text or private paths.

`DOCUMENT_BACKEND_UNAVAILABLE` requires dependency or renderer setup; `DOCUMENT_PAGE_REQUIRED` asks for a page; `DOCUMENT_SOURCE_CHANGED`/`DOCUMENT_RESOURCE_SOURCE_CHANGED` or `DOCUMENT_BACKEND_CHANGED` requires a fresh representation; `DOCUMENT_PROCESS_ISOLATION_UNAVAILABLE` explains the Office restriction. Resource diagnostics use `retryClass` to distinguish `after-capacity` (wait for the current work) from `changed-request` (change selection or use a provided recovery route); do not blindly repeat a blocked/no-progress continuation. Errors do not return successful empty documents. Partial/timed-out parser conversions retire their worker before queued work can reuse it. Caller cancellation takes precedence over late results.

## Cache, upgrade and uninstall

Version 0.5.0 moves the Node implementation to strict TypeScript and loads the compiled ESM entry from `dist/index.js`. It keeps the shared validated grid defaults and frozen reading recipe. Reading text preserves literal characters such as `&`, `<`, `>` and source entity text; model output uses numbered lines inside a native read envelope, with display controls escaped. HTML/Markdown exports apply their own markup encoding. Text resource URIs from an older reading recipe return `DOCUMENT_RESOURCE_RECIPE_CHANGED`; read the original source path again to obtain the current representation. Existing exported files and saved image attachments remain independent.

Workspace files live under `<session-workspace>/.agents/docio/`: disposable inference/snapshot jobs in `cache/host-<pid>-<random>/`, durable registered revisions, source snapshots, frozen leaves and root journals in `resources/`, and default exports in `export/`. An absolute session workspace is required; the plugin never substitutes its installation directory or process cwd. Unload removes the owned disposable cache namespace, while published resources and exports survive. Resource retention is currently explicit workspace storage, not cache LRU eviction; deleting it invalidates its old URIs. Restarted calls reauthorize the source, scope and execution world before resolving an existing URI. Old URIs never rebind silently to changed source bytes or parser/render recipes. Exports are independent copies; editing them never modifies sources or cached results. Private Python environments and DSH session/attachment stores retain their existing locations.

Disable or remove the `document-io` row and bundle, restart the target profile, then remove its dependency. Original inherited tools recover. Delete the isolated Python environment only if no other profile uses it. Restore only the backed-up plugin-owned configuration entries.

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

`typecheck` also compiles domain contract examples with invalid variants marked by `@ts-expect-error`. `build` aliases `build:prod`: TypeScript checks and declarations plus esbuild 0.28.2 bundle/minify of first-party Host and CLI code, with third-party packages external. It writes a standalone package to `.local/production/package` and a hashed build inventory, bundle metafile and source maps alongside it. Maps stay outside the tarball. `build:dev` emits modular ESM and source maps into `dist`. `dev` watches TypeScript and JSON contracts. `npm test` and `test:unit` rebuild development modules before testing. `test:build` checks production construction from an isolated checkout without development output. `test:python` uses `DSH_DOCUMENT_PYTHON` when supplied; otherwise it uses `uv run --project worker --frozen --group dev` to run the locked worker development environment. The package whitelist includes only emitted JavaScript/declarations/schemas, the Python worker and locks, setup/doctor fixtures and the setup/status/doctor executable, the bundle patch, README and license. It excludes TypeScript source, tests, development docs, build scripts, models, environments and private files.

Run `uv sync --project worker --frozen --group dev` and `npm run test:python` for Python validation. To enable native-host integration, set `DSH_DOCUMENT_PYTHON` and `DSH_DOCUMENT_TEST_FIXTURES`. Generate synthetic fixtures with `scripts/generate-fixtures.py`. Missing integration prerequisites are reported as skips. [Development checks](docs/modules/development-and-packaging.md#验证入口)

For a local corpus, run `npm run build:dev`, then `npm run test:corpus -- --input <directory> --workspace <workspace> --output <audit-directory> --python <interpreter>`. This uses the installed DSH `0.2.2-rc.5` runtime or an explicit `DSH_RUNTIME_ROOT`. The audit exercises unified `read`, exact continuation calls, text/Markdown/HTML/JSON/PNG export and workbook selection and range images. A full run selects `pages="all"` unless `--image-pages` chooses a subset. `--smoke` selects an 80-line root window, at most one continuation, PDF exports on page 1 and PNG page 1. Full continuation is capped at 512 windows and stops on repeated no progress. [Corpus modes](docs/modules/development-and-packaging.md#语料审计)

Audit JSON records source/code hashes, operation summaries, bundle hashes and unchanged-source checks; reading bodies are not copied into audit metadata. Policy refusals are classified separately from parser failures; other failures start as `unreviewed`. A timed-out structural parse blocks dependent serializers in that run. `--only PDF-001,DOC-001` selects IDs from a fixed inventory; `--resume` accepts v5 reports and replaces selected results while preserving each result's code fingerprint. Session attachments remain under DSH home; audit artifacts stay in the chosen workspace. Private corpus documents and generated reports must not be added to package fixtures. Synthetic contracts, backend integration, corpus smoke and runner parameter tests do not establish real external-model or Web UI end-to-end success; those checks must be reported separately.

For a document, `read_image` uses the same selection, evidence label and durable attachment as `read(view="image")`. The export result shows the destination, primary file when available, payload paths and manifest.
