# Changelog

All notable changes to minixlsx are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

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

[Unreleased]: https://github.com/4a4c53/minixlsx/compare/v0.3.0...HEAD
[0.3.0]: https://github.com/4a4c53/minixlsx/compare/v0.2.0...v0.3.0
[0.2.0]: https://github.com/4a4c53/minixlsx/compare/v0.1.1...v0.2.0
