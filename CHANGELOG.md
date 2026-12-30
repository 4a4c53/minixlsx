# Changelog

All notable changes to minixlsx are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Added

- Every error minixlsx throws has a stable `code` (`ZIP_CORRUPT`, `XML_MALFORMED`,
  `CELL_INVALID`, `SHEET_NAME`, `LIMIT_EXCEEDED`, …), so callers no longer need to match
  messages. New exports: `MinixlsxError`, `isMinixlsxError(err, code?)` and the
  `ErrorCode` type. The README lists every code.
- `TypeError` and `RangeError` errors keep their class and also pass
  `err instanceof MinixlsxError`. When minixlsx wraps another error, it keeps it in `cause`.
- `Workbook.removeSheet(nameOrIndex)` and `Workbook.renameSheet(nameOrIndex, newName)`.
  Both take a name (case-insensitive) or a 0-based index, return the sheet and throw a
  `RangeError` when no sheet matches. The new name follows the same rules as `addSheet()`.
  Formulas that mention the sheet are not rewritten.

### Changed

- Errors that were plain `Error` are now `MinixlsxError`, so their `name` is
  `MinixlsxError` and they have an enumerable `code`. `instanceof Error` still holds and
  messages are unchanged.
- A sheet-name error from `read()` now passes `isSheetNameError()`, with its `rule`, and
  keeps the original error in `cause`.

### Fixed

- `addSheet()` without a name picks the first free `HojaN` name instead
  of one taken by a sheet still in the workbook, which could happen after `removeSheet()`.

## [0.6.0] - 2026-12-29

This release hardens `read()` against hand-crafted files. Files that read wrongly
or slowly without an error now read correctly or throw an `Error` that names the
cell and the sheet. A sheet, styles or shared-strings part that the workbook
declares but the file lacks now makes `read()` throw instead of reading as empty.

### Security

- A `>` or `/>` inside an attribute value no longer ends the tag when reading. A
  hand-crafted file could use it to make `read()` drop a cell's value without an error.
- An attribute value can no longer pose as another attribute: in
  `<c x=' r="C1"' r="A1">` the cell is read at `A1`, not `C1`.
- Number format codes longer than 255 characters, the most Excel allows, are not
  analysed, and their cells read as plain numbers. A long malformed code such as
  `[[[[…` made reading take time quadratic in its length: 1.5 s for 40,000 characters.

### Changed

- `read()` throws when a sheet's part is missing from the file, or when the workbook
  declares a styles or shared-strings part that is not there. A missing sheet used to
  read as an empty sheet, and missing styles turned dates into plain numbers, with no
  error.

### Fixed

- A cell whose number is not finite (`<v>abc</v>`, `<v>1e999</v>`), whose date cannot
  be read, or whose column is past `XFD` throws an `Error` that names the cell and the
  sheet. It used to throw a `TypeError` or `RangeError` meant for writing, with no cell.

## [0.5.0] - 2026-12-29

This release makes large sheets faster to write and read, adds a `compressionLevel`
option, and fixes the published types for TypeScript projects that use
`"moduleResolution": "node"`. The compiled files moved from `dist/src/` to `dist/`:
imports of `minixlsx` are unaffected, but code that reached into
`minixlsx/dist/src/…` directly needs the new path.

### Added

- `toBuffer()` and `writeFile()` take a `compressionLevel` option, from 0 (no
  compression) to 9. The default stays at 6. Level 1 writes a million-row sheet about
  25% faster for a file about 11% larger. Any other value throws a `RangeError`.
- The `WriteOptions` type for that option is exported from the package.

### Changed

- Writing and reading large sheets is faster. Cells are stored grouped by row and the
  ZIP checksum uses Node's native `crc32` when available (Node 22.2 and later). With a
  million rows and five columns, building the sheet is about 2.4× faster, `toBuffer()`
  1.6×, `read()` 1.7× and `toObjects()` 2×, and writing peaks at about 30% less memory.
  The written files are byte for byte the same.

- The compiled files are published at the root of `dist/` (`dist/index.js`) instead of
  `dist/src/`. Imports of `minixlsx` are unaffected; only code that reached into
  `minixlsx/dist/src/…` directly needs the new path.

### Fixed

- The published type declarations resolve under every TypeScript `moduleResolution`
  mode. With `"node"` (`node10`) the whole API used to be typed as `any`, because the
  `.d.ts` files imported each other through the package's private `#minixlsx/*` alias.

## [0.4.0] - 2026-12-15

This release fixes reading and API bugs found after 0.3.0. None of them is a security
issue. Some fixes change documented behaviour, listed under "Changed": check them if
your code relies on `rowCount`/`colCount`, repeated headers in `toObjects()`, the case
of sheet names, or dates before 1900.

### Added

- `isSheetNameError()` and the `SheetNameError` and `SheetNameRule` types are exported
  from the package.

### Fixed

- Files whose elements carry a namespace prefix (`<x:row>`, written by Open XML SDK and
  other .NET tools) are read normally. They used to come back as an empty sheet with no
  error.
- Shared formulas are reconstructed in their dependent cells, so `sheet.formula()`
  returns the full formula for every cell of a dragged range instead of `null`. Relative
  references are shifted, absolute references, string literals and sheet names are kept,
  whole-column (`A:A`) and whole-row (`1:1`) ranges are shifted, structured table
  references such as `Table1[[#This Row],[Col1]]` are left untouched, and a reference
  that falls off the grid becomes `#REF!`.
- A `<row>` without an `r` attribute takes its number from its first numbered cell, so
  its cells land in the row their references name. It used to be numbered after the
  previous row, ignoring the cell references.
- `isSheetNameError()` recognises only errors created by minixlsx. Any `Error` with a
  `rule` property used to pass.
- Members marked `@internal`, such as `Sheet._cells`, no longer appear in the published
  `.d.ts` files.

### Changed

- `read()` rejects more corrupt files with a descriptive error that names the sheet: a
  `<row r>` that is not a valid row number (it used to report `fila NaN`), a cell whose
  `r` belongs to another row, and a shared-string index past the end of the table (it
  used to read as `null`).
- `rowCount` and `colCount` shrink when the outermost cell is cleared. They used to only
  grow. Rows appended with `addRow()` keep their place even when empty, so the next
  `addRow()` still lands below them. The bounds are recalculated lazily, so clearing a
  sheet from the end stays linear.
- `toObjects()` suffixes repeated headers (`_2`, `_3`, …, skipping names already used
  by other columns). A repeated header used to overwrite the earlier column silently.
- `Workbook.sheet(name)` ignores case, like Excel and like the uniqueness check in
  `addSheet()`.
- Writing a `Date` before 1899-12-30 throws a `RangeError` that names the cell, both for
  plain values and for cached formula values. Excel shows those dates as `#####`.
  Reading negative serials, which LibreOffice writes, is still accepted.

## [0.3.0] - 2026-12-15

This release hardens `read()` against malicious or corrupt `.xlsx` files. Upgrade if
your application reads files that come from users or other third parties.

### Security

- The XML parser no longer uses backtracking regular expressions. Unclosed tags
  made parsing quadratic (ReDoS): about 220 ms for 86 KB, and roughly an hour of CPU
  for 10 MB. A linear scanner replaces them, and an unclosed tag now throws
  `XML malformado: falta </tag>`.
- `toRows()` and `toObjects()` no longer allocate the full dense range blindly. A
  single cell at `XFD1048576` used to request about 17 billion entries. The new
  `maxCells` option (default 20 million) throws a descriptive `RangeError` instead.
- Decompression now has a total budget across all ZIP entries, not only a
  per-entry limit, and the limit is enforced on zlib's real output rather than on
  the declared size. `read()` exposes it as `ReadOptions.maxDecompressedSize`. XML
  parts larger than `MAX_PART_SIZE` (256 MiB) fail with a clear message.
- XML entities are decoded in a single pass, so `&#38;lt;` is the literal text
  `&lt;`, and references outside Unicode throw a descriptive error instead of a raw
  `RangeError`.
- A `__proto__` header in `toObjects()` becomes an own property and no longer
  touches the object's prototype.

### Added

- `ReadOptions.maxDecompressedSize` and the `maxCells` option for `toRows()` and
  `toObjects()`.
- New exports: `ReadOptions`, `InvalidSheetNamesMode`, `DenseOptions`,
  `DEFAULT_MAX_CELLS`, `MAX_PART_SIZE`, `MAX_ENTRY_SIZE`, `MAX_TOTAL_SIZE`,
  `MAX_ROWS` and `MAX_COLS`.
- README section "Hardening against untrusted files".

### Fixed

- An empty `<v/>` (openpyxl writes it for formula cells without a cached value) is
  read as `null` instead of `0`.
- A cached `Date` value on a formula cell is written to the file. It used to be
  dropped silently, so the cell read back as `null`.
- A leading `=` in a formula is stripped, so `'=SUM(A1)'` and `'SUM(A1)'` are
  equivalent and Excel no longer asks to repair the file. A formula that is only
  `=` throws a `TypeError`.

### Changed

- `toRows()` visits only populated cells and is about four times faster.
- The README documents the lossy conversions on read-modify-write (error cells and
  ISO `t="d"` dates).

## [0.2.0] - 2026-08-12

Versions 0.2.0 and earlier were published before this changelog existed. See the
`v0.2.0` and `v0.1.1` tags for their contents.

[Unreleased]: https://github.com/4a4c53/minixlsx/compare/v0.6.0...HEAD
[0.6.0]: https://github.com/4a4c53/minixlsx/compare/v0.5.0...v0.6.0
[0.5.0]: https://github.com/4a4c53/minixlsx/compare/v0.4.0...v0.5.0
[0.4.0]: https://github.com/4a4c53/minixlsx/compare/v0.3.0...v0.4.0
[0.3.0]: https://github.com/4a4c53/minixlsx/compare/v0.2.0...v0.3.0
[0.2.0]: https://github.com/4a4c53/minixlsx/compare/v0.1.1...v0.2.0
