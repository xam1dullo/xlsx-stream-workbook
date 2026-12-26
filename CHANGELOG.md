# Changelog

All notable changes to `xlsx-stream-workbook` are documented in this file.

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [2.0.0] - 2026-12-26

### Breaking Changes

- **Native Excel booleans**: `boolean` cell values now emit native boolean cells (`t="b"`, `<v>1</v>` / `<v>0</v>`) instead of inline strings (`"true"` / `"false"`).
- **Raw intermediate `.bin` streams**: Each sheet now streams into a raw compressed (or uncompressed, at level `0`) `.bin` intermediate file rather than an intermediate `.xlsx` archive. `getTempFiles()` now returns `.bin` paths.
- **Empty header array omits header row**: Passing `headers: []` to `addSheet` or `addSheetFromIterator` now omits the header row and starts data at row 1, matching `headers: null`, instead of emitting an empty row 1.

### Added

- **Zero runtime dependencies**: Rebuilt on Node.js built-ins only (`zlib`, `fs`, `crypto`, `worker_threads`).
- **O(1)-RAM streaming merge**: `save()` generates OOXML package parts on the fly and streams pre-compressed `.bin` worksheet payloads straight from disk into the final archive with zero decompression or recompression.
- **ZIP64 support**: Full ZIP64 local/central headers and end-of-central-directory records for archives exceeding 4 GiB or 65,535 entries.
- **Atomic file saves**: `save()` writes to a sibling temporary file and atomically renames it into place, creating missing parent directories automatically.
- **ECMA-376 `ST_Xstring` escaping & whitespace fidelity**: Illegal XML 1.0 control characters are encoded as `_xHHHH_`, literal `_xHHHH_` sequences are self-escaped as `_x005F_xHHHH_`, and leading/trailing whitespace or line breaks emit `xml:space="preserve"`.
- **Excel 1900/9999 date serials**: `Date` values convert to Excel 1900 date serial numbers with built-in short date formatting (`s="1"`), rejecting dates before `1900-01-01` or after `9999-12-31` with `RangeError`.
- **TypeScript surface expansion**: Exported `CellValue` and `SheetOptions`, added `readonly` array support, and typed `headers: null`.
- **Native ESM verification**: Added `.mjs` round-trip and import interop tests alongside CommonJS coverage.

### Fixed

- Eliminated stream deadlock when write errors occur under backpressure.
- Fixed `null` slot crash and inaccurate `sheetCount` when parallel sheet additions fail.
- Rejected `Invalid Date`, non-`Date` prototypes, unpaired UTF-16 surrogates, strings exceeding 32,767 characters, and non-array rows at the call site with sheet, row, and column context.
- Prevented intermediate file collisions across custom `tempDir` reuse and `worker_threads` by isolating file names with PID, `threadId`, instance counter, and random bytes.
- Hardened workbook lifecycle state transitions against concurrent `addSheet`, `save`, and `cleanup` races.
- Prevented `ENAMETOOLONG` when creating sibling temporary files for long output paths during atomic `save()`.

### Removed

- Removed `xlsx-write-stream` and `jszip` from runtime `dependencies`, eliminating 58 transitive packages (`jszip` remains a `devDependency` solely for round-trip archive verification in `test/`).

## [1.1.0] - 2026-09-28

### Added

- Hand-written TypeScript definitions (`index.d.ts`), verified on every `npm test` run against `types/consumer.ts` under `typescript@~7.0.0` without requiring `@types/node`.
- GitHub Actions CI matrix across Node.js 18, 20, 22, and 24 running typecheck, tests, and `npm pack --dry-run`.
- Brand identity system (`brand/`) and embedded SVG architecture and lifecycle diagrams (`docs/diagrams/`).

### Changed

- Modularized `lib/` into three focused modules: `StreamingWorkbook.js`, `sheet-writer.js`, and `archive.js`.
- Tightened `package.json#files` to ship only the runtime surface and embedded README assets.

### Fixed

- Fixed CommonJS and ESM default import interop so both named and default imports resolve to `StreamingWorkbook`.
- Hardened parallel `addSheet` calls against corrupting the merged archive.
- Fixed `compressionLevel: 0` to store entries without compression.
- Rejected `NaN` and `Infinity` cell values with `TypeError` instead of emitting invalid numeric XML.

## [1.0.0] - 2025-11-27

### Added

- Initial streaming multi-sheet `.xlsx` writer (`addSheet`, `addSheetWithSections`, `addSheetFromIterator`, `save`, `saveAsBuffer`, `getSheets`, `getTempFiles`, `cleanup`).

[Unreleased]: https://github.com/xam1dullo/xlsx-stream-workbook/commits/main
[2.0.0]: https://github.com/xam1dullo/xlsx-stream-workbook/pull/23
[1.1.0]: https://github.com/xam1dullo/xlsx-stream-workbook/compare/97b5dfe...4c3c847
[1.0.0]: https://github.com/xam1dullo/xlsx-stream-workbook/commit/97b5dfe
