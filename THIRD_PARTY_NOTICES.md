# Third-party notices

The npm tarball distributes docio Host and diagnostic code, declarations, JSON contracts and symbol tables. JavaScript dependencies
(including string-width) and DSH host peers are acquired separately and retain their own
licenses. esbuild is a development tool; its generated name-preservation helper
is emitted under esbuild's MIT license (Copyright (c) 2020 Evan Wallace). The
source maps and bundler input inventory are kept in the release archive.
The mapping tables described below are third-party derived data actually
distributed in the plugin, regardless of external dependency settings.

The optional Windows metafile bindings `@koromix/koffi-win32-arm64` and
`@koromix/koffi-win32-x64` are separately installed MIT-licensed Koffi prebuilds.
Their upstream project is https://koffi.dev/.

## Text search

Regular expression views use the separately installed `re2js` package (MIT).
Its license is distributed with the package.

## Spreadsheet parsing

The Node workbook reader uses the separately installed XML parser `saxes` (ISC)
and its dependency `xmlchars` (MIT). Their notices are distributed with those packages.

## Electronic book parsing

The external JavaScript dependencies `@lingo-reader/mobi-parser`,
`@lingo-reader/shared`, `fflate` and `parse5` are MIT-licensed and retain their
upstream notices in the separately installed packages. The bounded HUFF/CDIC
preflight in `src/ebook-mobi.ts` follows the decoding algorithm in
`@lingo-reader/mobi-parser` (hhk-png/lingo-reader), whose MOBI implementation
derives from `foliate-js/mobi.js` by John Factotum, also under the MIT license.
Upstream projects: https://github.com/hhk-png/lingo-reader and
https://github.com/johnfactotum/foliate-js.

MIT License

Copyright (c) 2024 hhk-png

Copyright (c) 2022 John Factotum

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.

`src/assets/symbol-maps.json`, shared by Word, PPTX and PDF font-bound decoding, contains a fixed Symbol byte-to-Unicode table derived
from ReportLab 4.4.10 `SymbolEncoding` and the Adobe Glyph List mapping shipped
with that version. Named technical bracket and integral fragments use their
Unicode U+239B–U+23AE character assignments; unassigned private-use glyphs remain unresolved. It also contains
fixed Wingdings, Wingdings 2 and Wingdings 3 byte-to-Unicode tables transcribed
from the Unicode Consortium documents L2/2011/11247 (WG2 N4115) and L2/12-368
(WG2 N4384); every target code point was verified against the Unicode Character
Database before locking.

The Monotype Sorts table records the Unicode equivalents for two characters identified by byte position in the font chart. [SAS/GRAPH 9.2 Reference, Second Edition, figure 11.2](https://support.sas.com/documentation/cdl/en/graphref/63022/PDF/default/graphref.pdf#page=193)

## PDFium

PDF source declaration parsing uses the separately installed MIT-licensed
`@cantoo/pdf-lib` package to read PDF objects and references.

PDF text extraction and physical page rendering use the separately installed
`@embedpdf/engine-runtime` 3.4.0 loader and its native platform or WebAssembly
runtime package. EmbedPDF licenses these packages under Apache-2.0 and ships
their license files with the loader and binary packages. The runtime is an
independent fork of Google's PDFium project. The upstream PDFium license and
component notices apply to the underlying code.

[EmbedPDF licensing](https://github.com/embedpdf/embed-pdf-viewer/blob/v3.4.0/LICENSING.md)
· [Upstream PDFium license](https://pdfium.googlesource.com/pdfium/+/refs/heads/main/LICENSE)

## ReportLab

Copyright (c) 2000-2024, ReportLab Inc. All rights reserved.

Redistribution and use in source and binary forms, with or without modification,
are permitted provided that the following conditions are met:

* Redistributions of source code must retain the above copyright notice,
  this list of conditions and the following disclaimer.
* Redistributions in binary form must reproduce the above copyright notice,
  this list of conditions and the following disclaimer in the documentation
  and/or other materials provided with the distribution.
* Neither the name of the company nor the names of its contributors may be
  used to endorse or promote products derived from this software without
  specific prior written permission.

THIS SOFTWARE IS PROVIDED BY THE COPYRIGHT HOLDERS AND CONTRIBUTORS "AS IS" AND
ANY EXPRESS OR IMPLIED WARRANTIES, INCLUDING, BUT NOT LIMITED TO, THE IMPLIED
WARRANTIES OF MERCHANTABILITY AND FITNESS FOR A PARTICULAR PURPOSE ARE DISCLAIMED.
IN NO EVENT SHALL THE OFFICERS OR CONTRIBUTORS BE LIABLE FOR ANY DIRECT, INDIRECT,
INCIDENTAL, SPECIAL, EXEMPLARY, OR CONSEQUENTIAL DAMAGES (INCLUDING, BUT NOT LIMITED
TO, PROCUREMENT OF SUBSTITUTE GOODS OR SERVICES; LOSS OF USE, DATA, OR PROFITS;
OR BUSINESS INTERRUPTION) HOWEVER CAUSED AND ON ANY THEORY OF LIABILITY, WHETHER
IN CONTRACT, STRICT LIABILITY, OR TORT (INCLUDING NEGLIGENCE OR OTHERWISE) ARISING
IN ANY WAY OUT OF THE USE OF THIS SOFTWARE, EVEN IF ADVISED OF THE POSSIBILITY OF
SUCH DAMAGE.

## Adobe Glyph List

`src/assets/adobe-glyph-list.json` transcribes the mappings in Adobe Glyph List
2.0. The asset records the pinned source and its SHA-256 digest.
[Adobe Glyph List upstream source](https://github.com/adobe-type-tools/agl-aglfn/blob/4036a9ca80a62f64f9de4f7321a9a045ad0ecfd6/glyphlist.txt)

The glyph indexes used for standard `post` names follow the
[Apple TrueType Reference Manual](https://developer.apple.com/fonts/TrueType-Reference-Manual/RM06/Chap6post.html).

Copyright 2002-2019 Adobe (http://www.adobe.com/).

Redistribution and use in source and binary forms, with or without modification,
are permitted provided that the following conditions are met:

Redistributions of source code must retain the above copyright notice, this list
of conditions and the following disclaimer.

Redistributions in binary form must reproduce the above copyright notice, this
list of conditions and the following disclaimer in the documentation and/or
other materials provided with the distribution.

Neither the name of Adobe nor the names of its contributors may be used to
endorse or promote products derived from this software without specific prior
written permission.

THIS SOFTWARE IS PROVIDED BY THE COPYRIGHT HOLDERS AND CONTRIBUTORS "AS IS" AND
ANY EXPRESS OR IMPLIED WARRANTIES, INCLUDING, BUT NOT LIMITED TO, THE IMPLIED
WARRANTIES OF MERCHANTABILITY AND FITNESS FOR A PARTICULAR PURPOSE ARE DISCLAIMED.
IN NO EVENT SHALL THE COPYRIGHT HOLDER OR CONTRIBUTORS BE LIABLE FOR ANY DIRECT,
INDIRECT, INCIDENTAL, SPECIAL, EXEMPLARY, OR CONSEQUENTIAL DAMAGES (INCLUDING,
BUT NOT LIMITED TO, PROCUREMENT OF SUBSTITUTE GOODS OR SERVICES; LOSS OF USE,
DATA, OR PROFITS; OR BUSINESS INTERRUPTION) HOWEVER CAUSED AND ON ANY THEORY OF
LIABILITY, WHETHER IN CONTRACT, STRICT LIABILITY, OR TORT (INCLUDING NEGLIGENCE
OR OTHERWISE) ARISING IN ANY WAY OUT OF THE USE OF THIS SOFTWARE, EVEN IF ADVISED
OF THE POSSIBILITY OF SUCH DAMAGE.

## Archived symbol encodings

The Webdings byte mappings follow section 7 of [WG2 N4384](https://www.unicode.org/wg2/docs/n4384.pdf).
The Zapf Dingbats encoding and the historical Adobe private-use byte positions for Symbol and Zapf Dingbats come from the Unicode Consortium’s archived [symbol.txt](https://www.unicode.org/Public/MAPPINGS/VENDORS/ADOBE/symbol.txt) and [zdingbat.txt](https://www.unicode.org/Public/MAPPINGS/VENDORS/ADOBE/zdingbat.txt), version 1.0 (2011-07-12). The fourteen updated ornament assignments follow the [Apple Dingbats mapping](https://www.unicode.org/Public/MAPPINGS/VENDORS/APPLE/DINGBATS.TXT) (© 1994–2002, 2005 Apple Computer, Inc.).

Copyright (c) 1991-2011 Unicode, Inc. All Rights reserved.

This file is provided as-is by Unicode, Inc. (The Unicode Consortium). No
claims are made as to fitness for any particular purpose. No warranties of
any kind are expressed or implied. The recipient agrees to determine
applicability of information provided. If this file has been provided on
magnetic media by Unicode, Inc., the sole remedy for any claim will be
exchange of defective media within 90 days of receipt.

Unicode, Inc. hereby grants the right to freely use the information
supplied in this file in the creation of products supporting the
Unicode Standard, and to make copies of this file in any form for
internal or external distribution as long as this notice remains
attached.

## Unicode Wingdings mapping data

The Wingdings-family byte tables in `src/assets/symbol-maps.json` transcribe mapping
data published by the Unicode Consortium in L2/2011/11247 (WG2 N4115,
"Proposal to add Wingdings and Webdings Symbols", Michel Suignard) and the
section 7 source-reference mapping of L2/12-368 (WG2 N4384, "Status of encoding
of Wingdings and Webdings Symbols").

Copyright (c) 1991-2025 Unicode, Inc. Use, reproduction, and distribution of the
transcribed data is permitted under the Unicode Terms of Use
(https://www.unicode.org/copyright.html). "Unicode" is a trademark of Unicode,
Inc. in the United States and other countries. No font files are redistributed
with this plugin.

## esbuild generated runtime helpers

MIT License

Copyright (c) 2020 Evan Wallace

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
