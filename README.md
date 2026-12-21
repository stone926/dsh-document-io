# dsh-document-io

English | [中文](README-zh.md)

A DeepSeek Harness (DSH) plugin that adds structured document reading, page/region rendering, search/outline navigation, and portable file export for PDF, Office documents, and ebooks through the `read`, `read_image`, and `export` tools, which share one resource query syntax.

A query starts with paths, globs, `{a,b}` enumeration or exact `docio://` URIs, applies stages with `|`, and collects branches in written order with `;`; parentheses scope branches. Plain UTF-8 files and documents share this entry point and a grouped `docio-view` window. Text files use the DSH filesystem for decoding and record the version used by guarded edits. Ordinary images and rendered document images use `read_image`.

- **Version**: `0.14.0` (for DSH `0.3.0-rc.3`, Node `>=22.19.0`, PDFium via `@embedpdf/engine-runtime` `3.4.0`). See [Host Registry Compatibility](docs/known-limitations.md).
- **Zero hidden runtime**: Host packages are declared as peer dependencies; no bundled credentials, model weights, or second DSH runtime.

## Supported Formats

| Format | Native Text, Search & Outline (`read`) | Image Rendering (`read_image`) | Portable Export (`export`) | Backend |
| --- | --- | --- | --- | --- |
| **PDF** | Whole-document or `pages` native text and `outline`, layout/panel/ruled-table projection, PUA & font-encoding recovery | Single, multi-page (`pages`), or whole-document rasterization with per-call `dpi` (24–600) | `text`, `markdown`, `html`, `json`, `png`, `pdf` (`pages` page copy), `original` | Built-in Node PDFium |
| **DOCX** | Source-anchored WordGraph, tables, headers/footnotes/comments, OMML / EQ / MTEF / AxMath formulas, embedded images, `outline` | Images (`figures/1`), isolated drawings (`drawings/1`), single/multi-page or whole-document Office layout pages (`pages`, `dpi`) | `text`, `markdown`, `html`, `json`, `csv`/`tsv` (tables), `png`, `original`, `xml`, `pdf`, `docx`, `odt` | Built-in Node worker (+ optional `officeKit` for layout/conversion) |
| **DOC** | Native Word text pieces, list levels, tables, revisions, saved fields, notes, text boxes & formulas | Saved pictures, source schematics (`drawings/1`) and single/multi-page Office layout pages | Same as DOCX | Node worker + optional `officeKit` |
| **PPTX** | Text from the deck or selected slides, tables, charts, SmartArt, notes, embedded Office docs, OLE math and `outline` | Single, multi-slide, or whole-deck source slide images (`pages`, `dpi`, including hidden slides) & embedded figures | `text`, `markdown`, `html`, `json`, `csv`/`tsv` (tables), `png`, `original`, `pdf`, `pptx`, `odp` | Built-in Node worker (+ optional `officeKit` for slide images/conversion) |
| **PPT** | Native slide order, text, notes, shape tables, pictures, animations, sound clips, embedded documents & equations | Source slide images (`pages`, `dpi`) & embedded figures | Same as PPTX | Node worker, `officeKit` for slide images and conversion |
| **XLSX** | Sparse cell records, cached values, formulas, merges, comments, drawings, hidden sheets, on-demand recalculation (`recalc` stage or `recalculated/` route), `outline` | A1 areas, worksheet used areas, `range *`, all visible sheets (omit selectors), or print pages (`pages`, `dpi`) | `text`, `markdown`, `html`, `json`, `csv`, `tsv`, `png`, `original`, `pdf`, `xlsx`, `ods` (supports `recalc`) | Built-in Node worker (+ optional `officeKit` for area images, conversion & recalculation) |
| **XLS** | Native BIFF5/BIFF8 sheets, cells, stored formulas and caches, merges, notes, drawing anchors, images, chart series, rules, hidden sheets | Worksheet areas & print pages | Same as XLSX | Node worker, `officeKit` for rendering and recalculation |
| **EPUB / AZW3 / MOBI** | Spine/chapter text, metadata, ruby readings, CSS/style evidence, nested tables, notes, embedded images, `outline` | Embedded images (`figures/1`) | `text`, `markdown`, `html` (offline), `json`, `csv`/`tsv` (tables), `png` (image leaves), `original` | Built-in Node worker (non-DRM) |

> Sharp is loaded on demand when image inspection or encoding is needed. Without Sharp, document text reading (including PDF via PDFium) continues to work.

## Key Features

- **One query syntax for all three tools**: after paths, globs, `{a,b}` or `docio://` URIs, stages run in order: `recalc`, `visible` (default)/`hidden`/`all`, `outline`, `pages`, `range`, `lines`, `rg`. `;` collects ordered branches and a group on the right of `|` expands per input: `a.docx | outline; b.docx | all` gives two independent presentations, `a.docx b.docx | (outline; all)` gives an outline and a full reading for each file.
- **Search, outline and context**: `rg` is a case-sensitive RE2 regex by default. `-F` selects literal matching, `-i` ignores case, `-Fi` sets both, and `--raw` disables NFKC and layout-join enhancement. `-A N`, `-B N` and `-C N` add surrounding lines, while `--field value|formula|comment|link` restricts workbook fields or document comments and links. `outline | rg` searches projected outline entries; `-A`/`-B`/`-C` expand over adjacent selected entries.
- **Stable `docio://` Addressing & Version History**:
  - Documents mount under readable filename aliases such as `docio://report.pdf/`. Resolve relative paths against the versioned `Base` shown in a reading.
  - Content changes increment integer versions automatically, surface a one-time change notice on the next read, and keep prior snapshots accessible via `docio://<alias>/versions` and `docio://<alias>/versions/N/…`.
- **Ordered grouped views with resumable windows**: a public `read` always returns `docio-view`: `groups` keep each source, stage, local line numbers, mode and search conditions, and `lines` reference their group. `window.next` is `{"resume":"…"}` or `null`, echoed once by `Next:`. Opaque, replayable cursor tokens bind the workspace, session, canonical query, frozen source identities and versions in an in-process store holding 256 entries with a 30-minute idle TTL.
- **Source-Anchored Fidelity & Evidence**: Preserves original coordinates, formula expressions and saved caches, font/symbol mappings, and structured diagnostics (`issues.txt`, `meta/report.json`, `meta/source-map.json`, `meta/ir.json`). Ordinary text editing tools are prevented from corrupting binary documents.
- **Single-file, directory and batch `export`**: `query` plus `format` selects the export. One exact source with one task keeps the single-file/directory inference, e.g. `output="report.pdf"` or `output="spec.md/"`. Globs, braces, multiple paths, branches, multi-area `range` and `range *` always write a new batch directory with entries such as `0001-report/` and a root `manifest.json` recording sources, versions, presentations, selections, files and status. Main artifacts stay separate from media-only `assets` and opt-in `evidence`; `outline` exports the complete outline for text, markdown, html and json.
- **Full UI-Driven Configuration**: Every budget, timeout, rendering, worker, and cache parameter is declared in the plugin's `Config` schema with descriptions and validation, so users can inspect and adjust all limits directly in the DSH UI.

## Installation & Configuration

Build and verify the package from a clean checkout, then add the tarball to your DSH profile:

```powershell
npm run release -- pack
npm run test:install -- <tarball>
dsh plugin --profile <profile-name> add <tarball>
```

Enable the shared `office-kit` service in the same DSH profile if you need Office format exports, Word/spreadsheet layout PDFs, slide/worksheet-range rendering, or explicit workbook recalculation. Ordinary DOC, PPT and XLS reads use the installed plugin directly.

In Desktop or Web, enable the plugin and open **Plugins → Installed → dsh-document-io**. Choose **Configure** at the top right or select the **dsh-document-io ›** component below the README to open a separate settings page.

- General covers reading recovery, resolution, worksheet images and read windows. Search across all categories by label, description or configuration key.
- Edits across categories share one draft. **Save** applies them to new requests. Leaving the page discards unsaved edits.
- **Customized** lists explicit overrides and pending edits. Reset removes overrides to restore inherited values or plugin defaults. Save to apply a reset.
- The form can display sizes and durations in different units. The underlying profile uses integer bytes and milliseconds, and MiB for memory fields ending in `Mb`.

A profile patch can also supply these settings.

```yaml
- id: document-io
  config:
    recoveryMode: strict           # Heuristic mode also covers glyphs, PDF layout, slide connections, cross-box search and outline excerpts
    maxInputBytes: 268435456       # 256 MiB source file limit
    maxDocumentPages: 2000         # Whole-document page/slide limit
    maxNestingDepth: 256           # XML/HTML/CSS/diagram/PDF structure nesting depth limit
    maxEmbeddedDepth: 4            # Recursive embedded Office depth (0 disables)
    renderDpi: 144                 # 24–2400 DPI
    workerMemoryLimitMb: 0         # 0 = automatic from artifact budgets
```

Workspace storage is isolated under `.agents/docio/` inside the calling session workspace (`cache/` for temporary jobs and LRU cache, `resources/` for registered mounts and version snapshots, `export/` for default export bundles). Query resume cursors live only in plugin process memory and are not written to the workspace.

## Usage Examples

All three tools start with `query`, e.g. `read(query="report.pdf")`. Default reads (`visible`) keep visible text clean; when hidden content exists (hidden slides/shapes, hidden Excel sheets/rows/columns, Word hidden text/drawings/revisions, non-scan invisible PDF text/closed OCG layers/hidden forms, or static hidden ebook blocks), the header discloses a summary and you can append `hidden` or `all` (e.g. `report.pdf | all | rg risk`), or read `docio://<alias>/hidden` and `docio://<alias>/all` directly. For a page with graphics, the response can suggest `read_image` with the relevant page numbers.

`pages` and `lines` share inclusive 1-based ranges: `pages -8` selects the first eight positions, `lines 40-` runs from 40 to the end, and `1,4-6,10-` combines ranges in source order. `read`, `read_image` and page-based exports use `pages 1-` to select every page or slide, subject to each tool’s limits. `lines 1-` uses continuous document line numbers. Each selected page, worksheet or rectangle has its own line numbers. `limit` applies across the response. Word page selections use the Office layout text layer. In a grouped result, resolve relative `Source` paths against the printed `base`. A single root reading uses the printed `root` directly. To continue, pass the JSON object after `Next:` (for example `{"resume":"…"}`) to `read`; omitting `limit` inherits the previous window’s setting; an explicit value on a resume changes only that window’s delivery size (not its start position) and becomes the setting inherited by later windows that omit `limit`. The same cursor can be replayed for the same position; advancing produces a new cursor. A changed source version asks you to repeat the original query. Plain text reads the current file; restart the query if edits have shifted the lines. Default PDF reads of 300 pages or more split the first window by page with page-local line numbers and versioned addresses; the threshold and window size are configurable.

Programmatic reads always return `docio-view`: `path` (a source summary), `query` (the canonical query), `mode`, a top-level `find` only when every group shares it, `groups`, `lines` with `group` indexes, `notes`, `hints` and `window`. Each line has a group-local `number`, `text` and `role` (`body`, `hit`, `context`, `outline`). Each group records `file_path`, `totalLines`, `hints`, `mode`, `find`, `outline`, `source`, `query` (stages only) and, on failure, `error`. The top-level `source` is omitted for multi-source windows and `path` joins source summaries with `; `. `window.stop` is `end`, `window`, `limit` or `cap`; `window.next` is `{"resume":"…"}` or `null`. Pass a non-null `window.next` directly to `tools.read`; an explicit `limit` is preserved. Native `read_image` returns individual images. In a program, a multi-image selection yields one labeled overview whose `panels` keep the original image addresses; request individual pages or smaller areas for detail.

`rg` is case-sensitive by default and uses RE2JS leftmost-longest matching. `-F` switches to a literal search, `-i` ignores case, and `-Fi` (or `-iF`) canonicalizes to `-Fi`; `--raw` disables NFKC normalization, layout-control cleanup, soft line joining and reading-variant matching. A regex can match line breaks across up to 16 consecutive selected lines within a joinable block. `-A N` and `-B N` add context on one side, `-C N` adds the same amount on both; `N` is 0 through `readLimit`, and `-C` cannot be combined with a one-sided flag. `--field` restricts matching to `value`, `formula`, `comment` or `link`; by default all searchable fields are covered. PDF, Word and presentation `comment` and `link` searches target `comments.txt` and `links.txt`. `outline` and `--field` are mutually exclusive.

The `range` stage accepts sheet names, A1 references, rows, columns and multiple whitespace-separated areas. `"'Q 1'!B:F"` selects columns B through F on Q 1. Quote a sheet named A1 as `"'A1'"`. A worksheet URI or a workbook with a single visible worksheet permits an unqualified address. `range *` is used alone and enumerates every ordinary worksheet, including hidden ones and skipping chartsheets; `read` and `read_image` deliver one group per sheet, and `export` splits each sheet into its own task. `read_image` and `export` use the same `range` syntax. PDF and Word also expose `bookmarks.txt` and `forms.txt`; the PDF structure is in `meta/ir.json`.

`read_image` accepts `query` and an optional `dpi` (24–600). One query can merge several sources or selections, delivered in query order. With multiple sources, `sources` lists them all, `source` is the first, and a program overview’s `panels` record each original image address and label. An ordinary image file must be the only source in a call: several ordinary images, or an ordinary image mixed with rendered document images, are rejected. Any failing branch, out-of-range page, unmatched glob or over-limit result rejects the whole batch without saving attachments. `read_image` does not accept content layers, `recalc`, `outline`, `lines` or `rg`; a text-layer URI such as `pages/1/reading.txt` maps to the sibling `image.png` at the same version, while content-layer addresses such as `hidden/` and `all/` are not rendered. Excel `pages` are print pages, `range` selects worksheet areas, an omitted selector renders the used areas of visible worksheets, and `range *` delivers one image per worksheet.

`export` uses `query` plus `format`. One exact source with a single task keeps `output` inference: `output="report.pdf"` is a file, `output="pages"` or `output="spec.md/"` is a directory, and omitting `output` manages a path under `.agents/docio/export/`. Globs, braces, multiple paths, branches, multi-area `range` or `range *` use a new batch directory (even when only one source or task matches). Each entry lives in a subdirectory such as `0001-<stem>/`; the root `manifest.json` records the canonical query, task sources, versions, presentations, selections, main files and relative file lists, and the receipt has `delivery: "batch"`. In a batch, `assets` and `evidence` accept only booleans and stay inside each entry directory; single-task delivery keeps the file/directory path forms. `outline` exports the complete outline with no window truncation or navigation hints, only for `text`, `markdown`, `html` and `json`, and cannot enable `assets`. `recalc` recalculates workbooks, `hidden`/`all` select content layers, and `pages` copies selected physical PDF pages or drives presentation extraction and PNG rendering. `original` saves source or media bytes, and `xml` exports Word object XML. `dpi` (24–600) on `format="png"` does not require an image-capable model route.

The document root opens `reading.txt`. Document tables use `tables/N` or a page-local path such as `slides/3/tables/1`. Use `read` for the table and `read_image` on the same path for an available crop. Each worksheet or selected Excel range has a `reading.txt` resource. The human-readable `index.txt` lists units and sub-resources, and `issues.txt` groups gaps with follow-up actions. Addresses such as `tables/1`, `figures/1`, `stories/headers/1` and `sheets/Q1%20Sales/ranges/A1:B5` select their default leaves. A numeric sheet segment selects the 1-based ordinal when it exists. For a numeric sheet name, use `range '2025'`. Object evidence uses `meta/`, for example `meta/slides/1/tables/1/record.json`.

PDF attachments are listed in `embedded/index.txt`. Follow the returned URI to read an embedded Office document, PDF or Unicode text attachment. For pictures on page 3, open `pages/3/figures/index.txt` and pass an image URI to `read_image`. The PNG uses the source pixel dimensions. Page rendering includes clipping, masks and overlays.

To export chart series, pass the table or chart URI shown next to the chart to `export` with `format="csv"` or `format="tsv"`. The file contains the series labels and values, including empty data points.

Embedded audio and video have their own paths, including `media/1.mp3` in DOCX, `slides/3/media/1.mp4` in PPTX and `slides/76/media/1.wav` for a stored sound in PPT. For the full inventory, read `media/index.txt`. Use `read` on a media URI to inspect the source file reference. Pass the same URI to `export` with `format="original"` to save the packaged bytes. Direct audio and video input depends on the model adapter. The index groups repeated references to the same media part.

```text
# Text files, page/line windows, search flags and outline
read(query="src/index.ts | lines 1-8,25,40-")
read(query="notes.md | lines 1-60 | rg -Fi -C 2 'C++'")
read(query="report.pdf | pages 2,5-7 | rg -i -C 2 'revenue|profit'")
read(query="notes.docx | pages 2- | lines -8")
read(query="budget.xlsx | range January!B2:F18 February!B:F | rg --field formula '^=SUM'")
read(query="budget.xlsx | range *")
read(query="report.pdf | rg --raw 'Q[1-4]'")
read(query="contract.docx | rg -Fi --field comment 'indemnity'")

# Outline and outline search
read(query="notes.docx | outline")
read(query="report.pdf | outline | rg -i risk")

# Path expansion, ordered branches and shared stages
read(query="reports/{q1,q2,q3}.pdf | pages 1-3")
read(query="reports/*.docx | outline")
read(query="a.docx | outline; b.docx | all")
read(query="a.docx b.docx | hidden")
read(query="(a.pdf | pages 1-3; b.pdf | pages 5) | rg -Fi risk")

# Whole readings and continuation from the previous Next
read(query="report.pdf", limit=200)
read(query="report.pdf | pages 1-", limit=80)
read(query="notes.docx")
read(query="book.epub", limit=120)
read(resume="<resume token from the previous Next>")

# Versioned addresses and selections
read(query="docio://report.pdf/versions")
read(query="docio://budget.xlsx/sheets/1/ranges/A1-D20/reading.txt")
read(query="budget.xlsx | range Summary!B3:F30", limit=100)

# Single pages, multi-page ranges, whole documents, embedded figures, worksheet areas and multi-source image batches
read_image(query="report.pdf | pages 1-3", dpi=144)
read_image(query="slides.pptx")
read_image(query="docio://slides.pptx/versions/1/slides/2/figures/1")
read_image(query="budget.xlsx | range Summary")
read_image(query="budget.xlsx | range Summary!B3:F30")
read_image(query="report.pdf | pages 1; slides.pptx | pages 2")

# Single files, directories, batches, converted files, selected-page PDFs, recalculated workbooks and complete outlines
export(query="notes.docx", format="pdf", output="deliverables/notes.pdf")
export(query="notes.docx", format="markdown", output="docs/notes.md", assets="docs/notes-assets")
export(query="report.pdf | pages 2,5-7", format="pdf", output="outputs/excerpt.pdf")
export(query="report.pdf | pages 1,3-5", format="png", dpi=144, output="outputs/pages")
export(query="budget.xlsx | recalc", format="xlsx", output="outputs/budget-recalc.xlsx")
export(query="budget.xlsx | range Summary!A1:F30", format="csv", output="outputs/summary.csv")
export(query="budget.xlsx | recalc | range Sheet1!A1:B1 Sheet2!A1", format="csv", output="outputs/cells/")
export(query="budget.xlsx | all | range *", format="csv", output="outputs/sheets/")
export(query="notes.docx | outline; report.pdf | outline", format="markdown", output="outputs/outline")
export(query="reports/{q1,q2}.docx | all", format="markdown", output="outputs/reports/")
export(query="book.epub", format="html", output="outputs/book-html", evidence=true)
```

## Development

Run the full standalone check suite (typecheck, production build check, unit tests, and package acceptance test):

```powershell
npm ci --ignore-scripts
npm run check
```

## Documentation

- [Architecture & Module Map](docs/architecture.md) — Current implementation overview and module index
- [Design Principles & Decisions](docs/design.md) — Product/code design rationale and architectural trade-offs
- [Module Reference](docs/modules/host-contracts.md) — Detailed factual specs under `docs/modules/`
- [Known Limitations](docs/known-limitations.md) — Host registry compatibility notes
