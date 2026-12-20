# dsh-document-io

English | [中文](README-zh.md)

A DeepSeek Harness (DSH) plugin that adds structured document reading, page/region rendering, search/outline navigation, and portable file export for PDF, Office documents, and ebooks through the `read`, `read_image`, and `export` tools.

UTF-8 files and documents share the `read` text view and window pipeline. Text files use the DSH filesystem for decoding and record the version used by guarded edits. Ordinary images and rendered document images use `read_image`.

- **Version**: `0.14.0` (for DSH `0.3.0-rc.3`, Node `>=22.19.0`, PDFium via `@embedpdf/engine-runtime` `3.4.0`). See [Host Registry Compatibility](docs/known-limitations.md).
- **Zero hidden runtime**: Host packages are declared as peer dependencies; no bundled credentials, model weights, or second DSH runtime.

## Supported Formats

| Format | Native Text & Search/Outline (`read`) | Image Rendering (`read_image`) | Portable Export (`export`) | Backend |
| --- | --- | --- | --- | --- |
| **PDF** | Native text from the whole document or selected pages, layout/panel/ruled-table projection, PUA & font-encoding recovery | Single, multi-page (`pages`), or whole-document rasterization with per-call `dpi` (24–600) | `text`, `markdown`, `html`, `json`, `png`, `pdf` (page selection), `original` | Built-in Node PDFium |
| **DOCX** | Source-anchored WordGraph, tables, headers/footnotes/comments, OMML / EQ / MTEF / AxMath formulas, embedded images | Images (`figures/1`), isolated drawings (`drawings/1`), single/multi-page or whole-document Office layout pages (`pages`, `dpi`) | `text`, `markdown`, `html`, `json`, `csv`/`tsv` (tables), `png`, `original`, `xml`, `pdf`, `docx`, `odt` | Built-in Node worker (+ optional `officeKit` for layout/conversion) |
| **DOC** | Native Word text pieces, list levels, tables, revisions, saved fields, notes, text boxes & formulas | Saved pictures, source schematics (`drawings/1`) and single/multi-page Office layout pages | Same as DOCX | Node worker + optional `officeKit` |
| **PPTX** | Text from the deck or selected slides, tables, charts, SmartArt, notes, embedded Office docs & OLE math | Single, multi-slide, or whole-deck source slide images (`pages`, `dpi`, including hidden slides) & embedded figures | `text`, `markdown`, `html`, `json`, `csv`/`tsv` (tables), `png`, `original`, `pdf`, `pptx`, `odp` | Built-in Node worker (+ optional `officeKit` for slide images/conversion) |
| **PPT** | Native slide order, text, notes, shape tables, pictures, animations, sound clips, embedded documents & equations | Source slide images (`pages`, `dpi`) & embedded figures | Same as PPTX | Node worker, `officeKit` for slide images and conversion |
| **XLSX** | Sparse cell records, cached values, formulas, merges, comments, drawings, hidden sheets, on-demand recalculation (`recalculated/`) | A1 area, worksheet used area, or `*` (`range`), all visible sheets (omit selectors), or print pages (`pages`, `dpi`) | `text`, `markdown`, `html`, `json`, `csv`, `tsv`, `png`, `original`, `pdf`, `xlsx`, `ods` (supports `recalculate=true`) | Built-in Node worker (+ optional `officeKit` for area images, conversion & recalculation) |
| **XLS** | Native BIFF5/BIFF8 sheets, cells, stored formulas and caches, merges, notes, drawing anchors, images, chart series, rules, hidden sheets | Worksheet areas & print pages | Same as XLSX | Node worker, `officeKit` for rendering and recalculation |
| **EPUB / AZW3 / MOBI** | Spine/chapter text, metadata, ruby readings, CSS/style evidence, nested tables, notes, embedded images | Embedded images (`figures/1`) | `text`, `markdown`, `html` (offline), `json`, `csv`/`tsv` (tables), `png` (image leaves), `original` | Built-in Node worker (non-DRM) |

> Sharp is loaded on demand when image inspection or encoding is needed. Without Sharp, document text reading (including PDF via PDFium) continues to work.

## Key Features

- **Unified `read` interface** with `lines`, literal or RE2 search via `find`, surrounding lines via `context`, and `view="outline"`.
- **Stable `docio://` Addressing & Version History**:
  - Documents mount under readable filename aliases such as `docio://report.pdf/`. Resolve relative paths against the versioned `Base` shown in a reading.
  - Content changes increment integer versions automatically, surface a one-time change notice on the next read, and keep prior snapshots accessible via `docio://<alias>/versions` and `docio://<alias>/versions/N/…`.
- **Source-Anchored Fidelity & Evidence**: Preserves original coordinates, formula expressions and saved caches, font/symbol mappings, and structured diagnostics (`issues.txt`, `meta/report.json`, `meta/source-map.json`, `meta/ir.json`). Ordinary text editing tools are prevented from corrupting binary documents.
- **Clean Single-File & Directory `export`**: Supports single-file direct delivery (`output="report.pdf"`) or clean multi-file directories (`output="slides"` / `output="spec.md/"`) with physically separated `assets` (media only) and opt-in `evidence` (`manifest.json`, `assets.json`, and source sidecars), without requiring an image-capable model route for PNG exports.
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

Workspace storage is isolated under `.agents/docio/` inside the calling session workspace (`cache/` for temporary jobs and LRU cache, `resources/` for registered mounts and version snapshots, `export/` for default export bundles).

## Usage Examples

Open the original file directly, e.g. `read(file_path="report.pdf")`. Default reads (`content="visible"`) keep visible text clean; when hidden content exists (hidden slides/shapes, hidden Excel sheets/rows/columns, Word hidden text/drawings/revisions, non-scan invisible PDF text/closed OCG layers/hidden forms, or static hidden ebook blocks), the header discloses a summary and you can pass `content="hidden"` (or `docio://<alias>/hidden`) or `content="all"` (or `docio://<alias>/all`) to `read` or `export`. For a page with graphics, the response can suggest `read_image` with the relevant page numbers.

`pages` and `lines` share inclusive 1-based ranges. `-8` selects the first eight positions, `40-` runs from 40 to the end, and `1,4-6,10-` combines ranges in source order. `pages="1-"` selects every page or slide for `read`, `read_image` and page-based exports, subject to each tool’s limits. Default PDF reads of 300 pages or more use page-local windows of up to two pages, with a versioned continuation. Use `lines="1-"` for continuous document line numbers. The threshold and window size are configurable. Each selected page, worksheet or rectangle has its own line numbers. `limit` applies across the response. Word page selections use the Office layout text layer. In a grouped result, resolve relative `Source` paths against the printed `base`. A single root reading uses the printed `root` directly. To continue, pass the JSON object after `Next:` to `read`. Plain text resumes at the saved line in the current file. Restart the query if edits have shifted the lines.

Programmatic reads always expose `result.lines`, `result.notes` and `result.window.next`. Each line has a local `number`, `text` and `role`. When present, `line.group` indexes `result.groups` from zero; `line.cell` is the first matching cell on the line. Pass a non-null `window.next` directly to `tools.read`; the original explicit `limit` is preserved. Native `read_image` returns individual images. In a program, a multi-image selection yields one labeled overview. Request individual pages or smaller areas for detail.

Default readings can show a line reference for identical speaker notes on different slides or a run of visual-only PDF page markers. The first copy appears in full. Use `lines="26-30"` to expand a referenced range, or `lines="1-"` for an expanded reading from the start. Searches and explicit page selections use the original lines.

A `find` string performs case-insensitive literal search. `{"regex":"…"}` is case-sensitive by default, with `(?i)` for case-insensitive matches. `normalize: true` applies NFKC and layout recovery to the subject. Regex can match line breaks across up to 16 consecutive selected lines within a joinable block. `context` accepts a non-negative integer count of surrounding lines before and after each match.

`range` accepts sheet names, A1 references, rows, columns or a list of these (`export` accepts a single sheet or area string). `"'Q 1'!B:F"` selects columns B through F on Q 1. Quote a sheet named A1 as `"'A1'"`. A worksheet URI or a workbook with a single visible worksheet permits an unqualified address. In `read` and `read_image`, `range="*"` selects all worksheets including hidden ones. Excel `find.field` selects `value`, `formula`, `comment` or `link`. PDF, Word and presentations expose `comment` and `link` searches on `comments.txt` and `links.txt`. PDF and Word also expose `bookmarks.txt` and `forms.txt`. The PDF structure is in `meta/ir.json`. Use `read_image` with optional `pages`, `range` and `dpi` (24–600) to inspect rendered pages, figures or worksheet areas.

The document root opens `reading.txt`. Document tables use `tables/N` or a page-local path such as `slides/3/tables/1`. Use `read` for the table and `read_image` on the same path for an available crop. Each worksheet or selected Excel range has a `reading.txt` resource. The human-readable `index.txt` lists units and sub-resources, and `issues.txt` groups gaps with follow-up actions. Addresses such as `tables/1`, `figures/1`, `stories/headers/1` and `sheets/Q1%20Sales/ranges/A1:B5` select their default leaves. A numeric sheet segment selects the 1-based ordinal when it exists. For a numeric sheet name, use `range="'2025'"`. Object evidence uses `meta/`, for example `meta/slides/1/tables/1/record.json`.

PDF attachments are listed in `embedded/index.txt`. Follow the returned URI to read an embedded Office document, PDF or Unicode text attachment. For pictures on page 3, open `pages/3/figures/index.txt` and pass an image URI to `read_image`. The PNG uses the source pixel dimensions. Page rendering includes clipping, masks and overlays.

To export chart series, pass the table or chart URI shown next to the chart to `export` with `format="csv"` or `format="tsv"`. The file contains the series labels and values, including empty data points.

Embedded audio and video have their own paths, including `media/1.mp3` in DOCX, `slides/3/media/1.mp4` in PPTX and `slides/76/media/1.wav` for a stored sound in PPT. For the full inventory, read `media/index.txt`. Use `read` on a media URI to inspect the source file reference. Pass the same URI to `export` with `format="original"` to save the packaged bytes. Direct audio and video input depends on the model adapter. The index groups repeated references to the same media part.

```text
# Text files, selected pages and worksheet ranges
read(file_path="src/index.ts", lines="1-8,25,40-")
read(file_path="notes.md", find="C++", context=2)
read(file_path="report.pdf", pages="2,5-7", find={"regex":"revenue|profit","normalize":true}, context=2)
read(file_path="notes.docx", pages="2-", lines="-8")
read(file_path="budget.xlsx", range=["January!B2:F18","February!B:F"], find={"regex":"^=SUM","field":"formula"})
read(file_path="budget.xlsx", range="*")

# Read document text and continue with the returned Next arguments
read(file_path="report.pdf", limit=200)
read(file_path="report.pdf", view="text", pages="2")
read(file_path="notes.docx")
read(file_path="book.epub", limit=120)

# Search and outline navigation
read(file_path="report.pdf", find="quarterly results", limit=20)
read(file_path="notes.docx", view="outline")

# Inspect single pages, multi-page ranges, whole short documents, embedded figures, and worksheet areas
read_image(file_path="report.pdf", dpi=144, pages="1-3")
read_image(file_path="slides.pptx")
read_image(file_path="docio://slides.pptx/versions/1/slides/2/figures/1")
read_image(file_path="budget.xlsx", range="Summary")
read_image(file_path="budget.xlsx", range="Summary!B3:F30")

# Read specific workbook sheets/ranges and inspect document versions
read(file_path="budget.xlsx", range="Summary!B3:F30", limit=100)
read(file_path="docio://report.pdf/versions")

# Export single files, clean directories, converted Office/PDF files, and recalculated workbooks
export(file_path="notes.docx", format="pdf", output="deliverables/notes.pdf")
export(file_path="notes.docx", format="markdown", output="docs/notes.md", assets="docs/notes-assets")
export(file_path="report.pdf", format="pdf", pages="2,5-7", output="outputs/excerpt.pdf")
export(file_path="report.pdf", format="png", pages="1,3-5", dpi=144, output="outputs/pages")
export(file_path="budget.xlsx", format="xlsx", recalculate=true, output="outputs/budget-recalc.xlsx")
export(file_path="budget.xlsx", format="csv", range="Summary!A1:F30", output="outputs/summary.csv")
export(file_path="book.epub", format="html", output="outputs/book-html", evidence=true)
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
