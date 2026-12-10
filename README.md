# dsh-document-io

English | [中文](README-zh.md)

A DeepSeek Harness (DSH) plugin that adds structured document reading, page/region rendering, search/outline navigation, and portable file export for PDF, Office documents, and ebooks through the unified `read` and `export` tools.

Ordinary text and image files continue to delegate to the installed host tools. `read_image` remains supported for compatibility with existing calls; prefer `read(..., view="image")` for new calls.

- **Version**: `0.11.3` (for DSH `0.2.2-rc.5`, Node `>=22.19.0`, PDFium via `@embedpdf/engine-runtime` `3.4.0`). See [Host Registry Compatibility](docs/known-limitations.md).
- **Zero hidden runtime**: Host packages are declared as peer dependencies; no bundled credentials, model weights, or second DSH runtime.

## Supported Formats

| Format | Native Text & Search/Outline | Image Rendering (`view="image"`) | Portable Export (`export`) | Backend |
| --- | --- | --- | --- | --- |
| **PDF** | Full-document or single-page (`pages="N"`) native text, layout/panel/ruled-table projection, PUA & font-encoding recovery | Single, multi-page (`pages`), or whole-document rasterization with per-call `dpi` | `text`, `markdown`, `html`, `json`, `png`, `original` | Built-in Node PDFium |
| **DOCX** | Source-anchored WordGraph, tables, headers/footnotes/comments, OMML / EQ / MTEF / AxMath formulas, embedded images | Embedded images (`docio://…/image.png`), single/multi-page or whole-document Office layout pages (`pages`, `dpi`) | `text`, `markdown`, `html`, `json`, `csv`/`tsv` (tables), `png`, `original`, `xml`, `pdf`, `docx`, `odt` | Built-in Node worker (+ optional `officeKit` for layout/conversion) |
| **DOC** | Normalized via `officeKit` with field-bookmark recovery, or static binary-story fallback | Embedded/cached pictures & single/multi-page Office layout pages | Same as DOCX | Node worker + optional `officeKit` |
| **PPTX** | Whole-deck or single-slide (`pages="N"`) text, tables, charts, SmartArt, notes, embedded Office docs & OLE math | Single, multi-slide, or whole-deck source slide images (`pages`, `dpi`, including hidden slides) & embedded figures | `text`, `markdown`, `html`, `json`, `csv`/`tsv` (tables), `png`, `original`, `pdf`, `pptx`, `odp` | Built-in Node worker (+ optional `officeKit` for slide images/conversion) |
| **PPT** | Container-validated & normalized via `officeKit`, cross-checked against original binary text/OLE evidence | Source slide images (`pages`, `dpi`) & embedded figures | Same as PPTX | Node worker + `officeKit` |
| **XLSX** | Sparse cell records, cached values, formulas, merges, comments, drawings, hidden sheets, on-demand recalculation (`recalculated/`) | Exact range (`sheet` + `range`), worksheet used area (`sheet`), all visible sheets (omit selectors), or print pages (`pages`, `dpi`) | `text`, `markdown`, `html`, `json`, `csv`, `tsv`, `png`, `original`, `pdf`, `xlsx`, `ods` (supports `recalculate=true`) | Built-in Node worker (+ optional `officeKit` for area images, conversion & recalculation) |
| **XLS** | Container-validated & normalized via `officeKit` | Worksheet areas & print pages | Same as XLSX | Node worker + `officeKit` |
| **EPUB / AZW3 / MOBI** | Spine/chapter text, metadata, ruby readings, CSS/style evidence, nested tables, notes, embedded images | Embedded images (`docio://…/image.png`) | `text`, `markdown`, `html` (offline), `json`, `csv`/`tsv` (tables), `png` (image leaves), `original` | Built-in Node worker (non-DRM) |

> Sharp is loaded on demand when image inspection or encoding is needed. Without Sharp, document text reading (including PDF via PDFium) continues to work.

## Key Features

- **Unified `read` Interface**: Supports `view="auto" | "text" | "image" | "outline"`, literal `pattern` search (with case/NFKC folding, cross-line matching, and ruby/soft-hyphen awareness), and bounded `offset`/`limit` continuation windows.
- **Stable `docio://` Addressing & Version History**:
  - Documents mount under readable filename aliases (e.g. `docio://report.pdf/reading.txt`, `docio://slides.pptx/slides/2/figures/1/image.png`, `docio://budget.xlsx/sheets/s1/ranges/A1-D20/reading.txt`).
  - Content changes increment integer versions automatically, surface a one-time change notice on the next read, and keep prior snapshots accessible via `docio://<alias>/versions` and `docio://<alias>/versions/N/…`.
- **Source-Anchored Fidelity & Evidence**: Preserves original coordinates, formula expressions and saved caches, font/symbol mappings, and structured diagnostics (`diagnostics.txt`, `issues.txt`, `source-map.json`, `data.json`). Ordinary text editing tools are prevented from corrupting binary documents.
- **Clean Single-File & Directory `export`**: Supports single-file direct delivery (`output="report.pdf"`) or clean multi-file directories (`output="slides"` / `output="spec.md/"`) with physically separated `assets` (media only) and opt-in `evidence` (`manifest.json`, `assets.json`, and source sidecars), without requiring an image-capable model route for PNG exports.
- **Full UI-Driven Configuration**: Every budget, timeout, rendering, worker, and cache parameter is declared in the plugin's `Config` schema with descriptions and validation, so users can inspect and adjust all limits directly in the DSH UI.

## Installation & Configuration

Build and verify the package from a clean checkout, then add the tarball to your DSH profile:

```powershell
npm run release -- pack
npm run test:install -- <tarball>
dsh plugin --profile <profile-name> add <tarball>
```

Enable the shared `office-kit` service in the same DSH profile if you need legacy Office normalization (`.doc`/`.xls`/`.ppt`), Word/spreadsheet layout PDFs, slide/worksheet-range rendering, or XLSX recalculation.

All settings can be modified in the DSH UI or via a profile config patch:

```yaml
- id: document-io
  config:
    recoveryMode: strict           # Set to heuristic to infer unresolved characters. Guesses can differ from the image
    maxInputBytes: 268435456       # 256 MiB source file limit
    maxDocumentPages: 2000         # Whole-document page/slide limit
    maxXmlDepth: 256               # XML/HTML/CSS nesting depth limit
    maxEmbeddedDepth: 4            # Recursive embedded Office depth (0 disables)
    enableWorksheetRangeImages: true
    renderDpi: 144                 # 24–2400 DPI
    workerMemoryLimitMb: 0         # 0 = automatic from artifact budgets
```

Workspace storage is isolated under `.agents/docio/` inside the calling session workspace (`cache/` for temporary jobs and LRU cache, `resources-v7/` for registered mounts and version snapshots, `export/` for default export bundles).

## Usage Examples

```text
# Read document text (bounded window) and continue with returned offset / URI
read(file_path="report.pdf", offset=1, limit=200)
read(file_path="report.pdf", view="text", pages="2")
read(file_path="notes.docx")
read(file_path="book.epub", offset=1, limit=120)

# Search and outline navigation
read(file_path="report.pdf", pattern="quarterly results", limit=20)
read(file_path="notes.docx", view="outline")

# Inspect single pages, multi-page ranges, whole short documents, embedded figures, and worksheet areas
read(file_path="report.pdf", view="image", pages="1-3", dpi=144)
read(file_path="slides.pptx", view="image")
read(file_path="docio://slides.pptx/slides/2/figures/1/image.png", view="image")
read(file_path="budget.xlsx", view="image", sheet="Summary")
read(file_path="budget.xlsx", view="image", sheet="Summary", range="B3:F30")

# Read specific workbook sheets/ranges and inspect document versions
read(file_path="budget.xlsx", sheet="Summary", range="B3:F30", offset=1, limit=100)
read(file_path="docio://report.pdf/versions")

# Export single files, clean directories, converted Office/PDF files, and recalculated workbooks
export(file_path="notes.docx", format="pdf", output="deliverables/notes.pdf")
export(file_path="notes.docx", format="markdown", output="docs/notes.md", assets="docs/notes-assets")
export(file_path="report.pdf", format="png", pages="1,3-5", dpi=144, output="outputs/pages")
export(file_path="budget.xlsx", format="xlsx", recalculate=true, output="outputs/budget-recalc.xlsx")
export(file_path="budget.xlsx", format="csv", sheet="Summary", range="A1:F30", output="outputs/summary.csv")
export(file_path="book.epub", format="html", output="outputs/book-html", evidence=true)
```

## Diagnostics & Development

Verify built-in readers and platform rendering backends:

```powershell
docio doctor
```

Run the full standalone check suite (comment lint, typecheck, production build check, unit tests, and package acceptance test):

```powershell
npm ci --ignore-scripts
npm run check
```

## Documentation

- [Architecture & Module Map](docs/architecture.md) — Current implementation overview and module index
- [Design Principles & Decisions](docs/design.md) — Product/code design rationale and architectural trade-offs
- [Module Reference](docs/modules/host-contracts.md) — Detailed factual specs under `docs/modules/`
- [Known Limitations](docs/known-limitations.md) — Host registry compatibility notes
