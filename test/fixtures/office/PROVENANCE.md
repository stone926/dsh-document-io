# Legacy Office test fixtures

These publicly distributed Apache POI test samples are pinned to commit
`ae62bb5116b9aee19ebd5834e3a82066132c9f7f` and were fetched on 2026-10-06.
They contain generic test text and data, never user documents. The upstream
Apache license and NOTICE are retained in this directory.

| Local file | Upstream path | SHA-256 | Expected semantic content |
|---|---|---|---|
| simple.doc | test-data/document/simple.doc | 4876e828e62d490fa188c7c4e47013e2e0dfdf02f5903dfd374bc0d2b2049ca1 | “This is a simple file created with Word 97-SR2.” |
| SimpleWithFormula.xls | test-data/spreadsheet/SimpleWithFormula.xls | 73a99975b9ad250669bd49ffe2223ed50df8324775acfbc612740d38827913c9 | Workbook cells and at least one stored formula |
| basic_test_ppt_file.ppt | test-data/slideshow/basic_test_ppt_file.ppt | e8fd4c38ad72ce3735acbca0b60dd5870fb60f819c169e3947d166f4f1bcc79d | Two slides, “This is a test title”, notes |

All three have the CFB signature and the respective WordDocument,
Workbook, or PowerPoint Document stream. They are not renamed OOXML.
The fetch does not imply arbitrary upstream samples are safe: macro,
embedded-object, encrypted, and external-link samples are excluded.

Source: https://github.com/apache/poi/tree/ae62bb5116b9aee19ebd5834e3a82066132c9f7f/test-data

To reproduce, fetch the three paths above from
`https://raw.githubusercontent.com/apache/poi/ae62bb5116b9aee19ebd5834e3a82066132c9f7f/`,
then verify the listed SHA-256 hashes. LICENSE.apache-poi and NOTICE.apache-poi
come from the same commit's `legal/LICENSE` and `legal/NOTICE`.

Opt-in native test: set `DSH_DOCUMENT_OFFICE_REAL=1` and run the repository's
`npm run test:plugins`, which mounts the existing audited DSH installation
in a temporary checkout. It does not install or upgrade a host runtime.
